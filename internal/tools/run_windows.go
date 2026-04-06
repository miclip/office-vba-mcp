//go:build windows

package tools

import (
	"fmt"
	"path/filepath"
	"strings"
	"syscall"
	"unicode/utf16"
	"unsafe"
)

// COM constants
const (
	coinitApartmentThreaded = 0x2
	dispMethod              = 0x1
	vtBSTR                  = 8
	localeSystemDefault     = 0
)

// GUID represents a COM GUID.
type guid struct {
	Data1 uint32
	Data2 uint16
	Data3 uint16
	Data4 [8]byte
}

var (
	iidNull     = guid{}
	iidIDispatch = guid{0x00020400, 0x0000, 0x0000, [8]byte{0xC0, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x46}}
)

// DISPPARAMS for IDispatch.Invoke
type dispParams struct {
	rgvarg            uintptr
	rgdispidNamedArgs uintptr
	cArgs             uint32
	cNamedArgs        uint32
}

// variant is a simplified COM VARIANT.
type variant struct {
	vt   uint16
	_    [6]byte
	val  uintptr
	_pad [8]byte
}

// iDispatch wraps the COM IDispatch interface vtable.
type iDispatchVtbl struct {
	QueryInterface   uintptr
	AddRef           uintptr
	Release          uintptr
	GetTypeInfoCount uintptr
	GetTypeInfo      uintptr
	GetIDsOfNames    uintptr
	Invoke           uintptr
}

type iDispatch struct {
	vtbl *iDispatchVtbl
}

// Windows DLLs
var (
	ole32    = syscall.NewLazyDLL("ole32.dll")
	oleaut32 = syscall.NewLazyDLL("oleaut32.dll")

	procCoInitializeEx = ole32.NewProc("CoInitializeEx")
	procCoUninitialize = ole32.NewProc("CoUninitialize")
	procCLSIDFromProgID = ole32.NewProc("CLSIDFromProgID")
	procGetActiveObject = oleaut32.NewProc("GetActiveObject")
	procSysAllocString  = oleaut32.NewProc("SysAllocString")
	procSysFreeString   = oleaut32.NewProc("SysFreeString")
)

// runMacro executes a VBA macro via COM automation on Windows.
func runMacro(app officeApp, filePath string, macroName string) (string, error) {
	absPath, err := filepath.Abs(filePath)
	if err != nil {
		return "", fmt.Errorf("resolving path: %w", err)
	}
	_ = absPath

	progID, err := progIDForApp(app)
	if err != nil {
		return "", err
	}

	// Initialize COM
	hr, _, _ := procCoInitializeEx.Call(0, coinitApartmentThreaded)
	if hr != 0 && hr != 1 { // S_OK or S_FALSE (already initialized)
		return "", fmt.Errorf("CoInitializeEx failed: HRESULT 0x%08X", hr)
	}
	defer procCoUninitialize.Call()

	// Get CLSID from ProgID
	progIDPtr, _ := syscall.UTF16PtrFromString(progID)
	var clsid guid
	hr, _, _ = procCLSIDFromProgID.Call(
		uintptr(unsafe.Pointer(progIDPtr)),
		uintptr(unsafe.Pointer(&clsid)),
	)
	if hr != 0 {
		return "", fmt.Errorf("CLSIDFromProgID(%s) failed: HRESULT 0x%08X", progID, hr)
	}

	// GetActiveObject — get the running instance
	var unk uintptr
	hr, _, _ = procGetActiveObject.Call(
		uintptr(unsafe.Pointer(&clsid)),
		0,
		uintptr(unsafe.Pointer(&unk)),
	)
	if hr != 0 {
		return "", fmt.Errorf("%s is not running — open the file in %s first", filepath.Base(filePath), app)
	}
	defer syscall.SyscallN(*(*uintptr)(unsafe.Pointer(*(*uintptr)(unsafe.Pointer(unk)) + 2*unsafe.Sizeof(uintptr(0)))), unk) // unk->Release()

	// QueryInterface for IDispatch
	var disp *iDispatch
	iunkVtbl := *(*uintptr)(unsafe.Pointer(unk))
	qiProc := *(*uintptr)(unsafe.Pointer(iunkVtbl)) // vtbl[0] = QueryInterface
	hr, _, _ = syscall.SyscallN(qiProc,
		unk,
		uintptr(unsafe.Pointer(&iidIDispatch)),
		uintptr(unsafe.Pointer(&disp)),
	)
	if hr != 0 {
		return "", fmt.Errorf("QueryInterface(IDispatch) failed: HRESULT 0x%08X", hr)
	}
	defer syscall.SyscallN(disp.vtbl.Release, uintptr(unsafe.Pointer(disp)))

	// GetIDsOfNames for "Run"
	runName, _ := syscall.UTF16PtrFromString("Run")
	var dispid int32
	hr, _, _ = syscall.SyscallN(disp.vtbl.GetIDsOfNames,
		uintptr(unsafe.Pointer(disp)),
		uintptr(unsafe.Pointer(&iidNull)),
		uintptr(unsafe.Pointer(&runName)),
		1,
		localeSystemDefault,
		uintptr(unsafe.Pointer(&dispid)),
	)
	if hr != 0 {
		return "", fmt.Errorf("GetIDsOfNames(Run) failed: HRESULT 0x%08X", hr)
	}

	// Build VARIANT arg for the macro name
	macroNamePtr, _ := syscall.UTF16PtrFromString(macroName)
	bstr, _, _ := procSysAllocString.Call(uintptr(unsafe.Pointer(macroNamePtr)))
	defer procSysFreeString.Call(bstr)

	arg := variant{vt: vtBSTR, val: bstr}
	params := dispParams{
		rgvarg: uintptr(unsafe.Pointer(&arg)),
		cArgs:  1,
	}

	// Invoke Application.Run(macroName)
	var result variant
	hr, _, _ = syscall.SyscallN(disp.vtbl.Invoke,
		uintptr(unsafe.Pointer(disp)),
		uintptr(dispid),
		uintptr(unsafe.Pointer(&iidNull)),
		localeSystemDefault,
		dispMethod,
		uintptr(unsafe.Pointer(&params)),
		uintptr(unsafe.Pointer(&result)),
		0, // excepInfo
		0, // argErr
	)
	if hr != 0 {
		return "", fmt.Errorf("Application.Run(%q) failed: HRESULT 0x%08X", macroName, hr)
	}

	// Extract string result if any
	if result.vt == vtBSTR && result.val != 0 {
		s := bstrToString(result.val)
		procSysFreeString.Call(result.val)
		return s, nil
	}

	return "", nil
}

// progIDForApp returns the COM ProgID for an Office application.
func progIDForApp(app officeApp) (string, error) {
	switch app {
	case appExcel:
		return "Excel.Application", nil
	case appWord:
		return "Word.Application", nil
	case appPowerPoint:
		return "PowerPoint.Application", nil
	default:
		return "", fmt.Errorf("unsupported application: %s", app)
	}
}

func bstrToString(bstr uintptr) string {
	if bstr == 0 {
		return ""
	}
	// BSTR length is stored as uint32 at bstr-4
	length := *(*uint32)(unsafe.Pointer(bstr - 4))
	if length == 0 {
		return ""
	}
	chars := int(length / 2)
	u16 := make([]uint16, chars)
	for i := range chars {
		u16[i] = *(*uint16)(unsafe.Pointer(bstr + uintptr(i)*2))
	}
	return strings.TrimRight(string(utf16.Decode(u16)), "\x00")
}
