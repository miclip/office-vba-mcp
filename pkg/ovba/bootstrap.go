package ovba

import (
	"fmt"
	"strings"

	"github.com/miclip/excel-vba-mcp/pkg/cfb"
)

// BootstrapModule describes a module to include in a new VBA project.
type BootstrapModule struct {
	Name       string
	SourceCode string
	Type       ModuleType // ModuleStandard or ModuleDocument
}

// BootstrapProject creates a complete vbaProject.bin by starting from a
// known-good template (extracted from a real Office file) and replacing
// module source code using WriteProject. This ensures the CFB structure,
// P-code headers, dir stream references, and _VBA_PROJECT performance
// cache are all valid — the host application recompiles P-code from the
// new source on first open.
func BootstrapProject(modules []BootstrapModule) ([]byte, error) {
	if len(modules) == 0 {
		return nil, fmt.Errorf("ovba: at least one module is required")
	}

	// Open the embedded template vbaProject.bin
	f, err := cfb.Open(templateVBAProjectBin())
	if err != nil {
		return nil, fmt.Errorf("ovba: opening template CFB: %w", err)
	}

	// Read the template project
	proj, err := ReadProject(f)
	if err != nil {
		return nil, fmt.Errorf("ovba: reading template project: %w", err)
	}

	// Build source updates: map template module names to new source code
	sourceUpdates := make(map[string]string)

	// Map user modules to template modules by type
	for _, mod := range modules {
		source := mod.SourceCode
		if source == "" {
			source = buildModuleAttributes(mod.Name, mod.Type)
		} else if !strings.HasPrefix(source, "Attribute ") {
			source = buildModuleAttributes(mod.Name, mod.Type) + source
		}

		// Find a matching template module to update
		targetName := findTemplateModule(proj, mod.Type, sourceUpdates)
		if targetName != "" {
			sourceUpdates[targetName] = source
		}
	}

	// For any template modules not updated, set minimal source
	for _, tm := range proj.Modules {
		if _, updated := sourceUpdates[tm.Name]; !updated {
			sourceUpdates[tm.Name] = buildModuleAttributes(tm.Name, tm.Type)
		}
	}

	// Write the updated sources
	if err := WriteProject(f, proj, sourceUpdates); err != nil {
		return nil, fmt.Errorf("ovba: writing project: %w", err)
	}

	return f.Bytes()
}

// findTemplateModule finds a template module of the given type that hasn't
// been assigned yet. Returns the module name or "" if none available.
func findTemplateModule(proj *Project, modType ModuleType, used map[string]string) string {
	for _, m := range proj.Modules {
		if m.Type == modType {
			if _, taken := used[m.Name]; !taken {
				return m.Name
			}
		}
	}
	// For standard modules, use "Module1" from template
	if modType == ModuleStandard {
		for _, m := range proj.Modules {
			if m.Type == ModuleStandard {
				return m.Name
			}
		}
	}
	return ""
}

// buildDirStream constructs the raw (uncompressed) dir stream bytes.
func buildDirStream(modules []BootstrapModule) []byte {
	var b []byte

	// PROJECTSYSKIND
	b = appendRecord(b, RecordSysKind, uint32ToBytes(0x00000001)) // Win32
	// PROJECTLCID
	b = appendRecord(b, RecordLCID, uint32ToBytes(0x00000409)) // en-US
	// PROJECTLCIDINVOKE
	b = appendRecord(b, RecordLCIDInvoke, uint32ToBytes(0x00000409))
	// PROJECTCODEPAGE
	b = appendRecord(b, RecordCodePage, uint16ToBytes(0x04E4)) // 1252 Windows Latin 1
	// PROJECTNAME
	b = appendRecord(b, RecordName, []byte("VBAProject"))
	// PROJECTDOCSTRING
	b = appendRecord(b, RecordDocString, []byte{})
	b = appendRecord(b, RecordDocStringUnicode, []byte{})
	// PROJECTHELPFILE
	b = appendRecord(b, RecordHelpFile1, []byte{})
	b = appendRecord(b, RecordHelpFile2, []byte{})
	// PROJECTHELPCONTEXT
	b = appendRecord(b, RecordHelpContext, uint32ToBytes(0))
	// PROJECTLIBFLAGS
	b = appendRecord(b, RecordLibFlags, uint32ToBytes(0))
	// PROJECTVERSION: ID(2) + Size(4, value=4) + MajorVersion(4) + MinorVersion(2)
	b = append(b, uint16ToBytes(RecordVersion)...)
	b = append(b, uint32ToBytes(4)...)           // reserved size = 4
	b = append(b, uint32ToBytes(0x01660001)...)   // major version
	b = append(b, uint16ToBytes(0x000E)...)       // minor version
	// PROJECTCONSTANTS
	b = appendRecord(b, RecordConstants, []byte{})
	b = appendRecord(b, RecordConstantsUnicode, []byte{})

	// PROJECTMODULES
	b = appendRecord(b, RecordModulesCount, uint16ToBytes(uint16(len(modules))))
	// PROJECTCOOKIE
	b = appendRecord(b, RecordModuleCookie, uint16ToBytes(0xFFFF))

	// Module records
	for _, mod := range modules {
		nameBytes := []byte(mod.Name)
		nameUTF16 := stringToUTF16LE(mod.Name)

		// MODULENAME
		b = appendRecord(b, RecordModuleName, nameBytes)
		// MODULENAMEUTF16
		b = appendRecord(b, RecordModuleNameUTF16, nameUTF16)
		// MODULESTREAMNAME
		b = appendRecord(b, RecordModuleStreamName, nameBytes)
		// MODULESTREAMNAMEUTF16
		b = appendRecord(b, RecordModuleStreamNameUTF16, nameUTF16)
		// MODULEDOCSTRING
		b = appendRecord(b, RecordModuleDocString, []byte{})
		b = appendRecord(b, RecordModuleDocStringUTF16, []byte{})
		// MODULEOFFSET
		b = appendRecord(b, RecordModuleOffset, uint32ToBytes(0))
		// MODULEHELPCONTEXT
		b = appendRecord(b, RecordModuleHelpContext, uint32ToBytes(0))
		// MODULECOOKIE
		b = appendRecord(b, RecordModuleCookie2, uint16ToBytes(0xFFFF))
		// MODULETYPE
		if mod.Type == ModuleDocument {
			b = appendRecord(b, RecordModuleTypeDocument, uint32ToBytes(0))
		} else {
			b = appendRecord(b, RecordModuleTypeProcedural, uint32ToBytes(0))
		}
		// MODULETERMINATOR
		b = appendRecord(b, RecordModuleTerminator, []byte{})
	}

	// PROJECTTERMINATOR
	b = appendRecord(b, RecordProjectTerminator, []byte{})

	return b
}

// buildModuleAttributes returns the VB Attribute header lines for a module.
func buildModuleAttributes(name string, modType ModuleType) string {
	var sb strings.Builder
	sb.WriteString(fmt.Sprintf("Attribute VB_Name = \"%s\"\r\n", name))
	if modType == ModuleDocument {
		// Document modules need these attributes for Office to recognize them
		sb.WriteString("Attribute VB_Base = \"0{FCFB3D2A-A0FA-1068-A738-08002B3371B5}\"\r\n")
		sb.WriteString("Attribute VB_GlobalNameSpace = False\r\n")
		sb.WriteString("Attribute VB_Creatable = False\r\n")
		sb.WriteString("Attribute VB_PredeclaredId = True\r\n")
		sb.WriteString("Attribute VB_Exposed = True\r\n")
		sb.WriteString("Attribute VB_TemplateDerived = False\r\n")
		sb.WriteString("Attribute VB_Customizable = True\r\n")
	}
	return sb.String()
}

// buildProjectStream creates the plain-text PROJECT stream content.
func buildProjectStream(modules []BootstrapModule) string {
	var sb strings.Builder

	sb.WriteString("ID=\"{00000000-0000-0000-0000-000000000000}\"\r\n")

	for _, mod := range modules {
		if mod.Type == ModuleDocument {
			sb.WriteString(fmt.Sprintf("Document=%s/&H00000000\r\n", mod.Name))
		} else {
			sb.WriteString(fmt.Sprintf("Module=%s\r\n", mod.Name))
		}
	}

	sb.WriteString("Name=\"VBAProject\"\r\n")
	sb.WriteString("HelpContextID=\"0\"\r\n")
	sb.WriteString("VersionCompatible32=\"393222000\"\r\n")

	sb.WriteString("\r\n[Host Extender Info]\r\n")
	sb.WriteString("&H00000001={3832D640-CF90-11CF-8E43-00A0C911005A};VBE;&H00000000\r\n")

	return sb.String()
}

// appendRecord appends a dir stream record: ID(2) + Size(4) + Data.
func appendRecord(b []byte, id uint16, data []byte) []byte {
	b = append(b, uint16ToBytes(id)...)
	b = append(b, uint32ToBytes(uint32(len(data)))...)
	b = append(b, data...)
	return b
}

func uint16ToBytes(v uint16) []byte {
	b := make([]byte, 2)
	le.PutUint16(b, v)
	return b
}

func uint32ToBytes(v uint32) []byte {
	b := make([]byte, 4)
	le.PutUint32(b, v)
	return b
}

func stringToUTF16LE(s string) []byte {
	runes := []rune(s)
	b := make([]byte, len(runes)*2)
	for i, r := range runes {
		le.PutUint16(b[i*2:], uint16(r))
	}
	return b
}
