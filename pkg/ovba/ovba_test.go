package ovba

import (
	"os"
	"path/filepath"
	"strings"
	"testing"

	"github.com/miclip/excel-vba-mcp/pkg/cfb"
	"github.com/miclip/excel-vba-mcp/pkg/vbahost"
)

func TestReadProjectFromMinimalXlsm(t *testing.T) {
	testdataDir := filepath.Join("..", "..", "testdata")
	xlsmPath := filepath.Join(testdataDir, "minimal.xlsm")

	vbaData, err := vbahost.ExtractVBAProject(xlsmPath)
	if err != nil {
		t.Fatalf("ExtractVBAProject: %v", err)
	}

	f, err := cfb.Open(vbaData)
	if err != nil {
		t.Fatalf("cfb.Open: %v", err)
	}

	proj, err := ReadProject(f)
	if err != nil {
		t.Fatalf("ReadProject: %v", err)
	}

	if len(proj.Modules) == 0 {
		t.Fatal("expected at least one module")
	}

	// Find Module1
	var module1 *Module
	for i := range proj.Modules {
		if proj.Modules[i].Name == "Module1" {
			module1 = &proj.Modules[i]
			break
		}
	}

	if module1 == nil {
		t.Fatal("Module1 not found in project")
	}

	if !strings.Contains(module1.SourceCode, "Sub Test()") {
		t.Errorf("Module1 source should contain 'Sub Test()', got:\n%s", module1.SourceCode)
	}

	// Log all modules found
	t.Logf("Found %d modules:", len(proj.Modules))
	for _, m := range proj.Modules {
		typeStr := "standard"
		if m.Type == ModuleDocument {
			typeStr = "document"
		}
		t.Logf("  %s (%s) offset=%d source_len=%d", m.Name, typeStr, m.Offset, len(m.SourceCode))
	}
}

func TestWriteProjectRoundTrip(t *testing.T) {
	testdataDir := filepath.Join("..", "..", "testdata")
	xlsmPath := filepath.Join(testdataDir, "minimal.xlsm")

	// Step 1: Extract vbaProject.bin
	vbaData, err := vbahost.ExtractVBAProject(xlsmPath)
	if err != nil {
		t.Fatalf("ExtractVBAProject: %v", err)
	}

	// Step 2: Open as CFB and read project
	f, err := cfb.Open(vbaData)
	if err != nil {
		t.Fatalf("cfb.Open: %v", err)
	}

	proj, err := ReadProject(f)
	if err != nil {
		t.Fatalf("ReadProject: %v", err)
	}

	// Remember all original module names for preservation check
	originalNames := make(map[string]bool)
	for _, m := range proj.Modules {
		originalNames[m.Name] = true
	}

	// Step 3: Verify Module1 exists and has original source
	var foundModule1 bool
	for _, m := range proj.Modules {
		if m.Name == "Module1" {
			foundModule1 = true
			if !strings.Contains(m.SourceCode, "Sub Test()") {
				t.Fatalf("Module1 should contain 'Sub Test()', got:\n%s", m.SourceCode)
			}
		}
	}
	if !foundModule1 {
		t.Fatal("Module1 not found")
	}

	// Step 4: Write new source for Module1
	newSource := "Sub NewMacro()\r\n    MsgBox \"updated\"\r\nEnd Sub\r\n"
	sourceUpdates := map[string]string{
		"Module1": newSource,
	}

	if err := WriteProject(f, proj, sourceUpdates); err != nil {
		t.Fatalf("WriteProject: %v", err)
	}

	// Step 5: Serialize CFB back to bytes
	cfbBytes, err := f.Bytes()
	if err != nil {
		t.Fatalf("Bytes: %v", err)
	}

	// Step 6: Re-read and verify
	f2, err := cfb.Open(cfbBytes)
	if err != nil {
		t.Fatalf("cfb.Open (re-read): %v", err)
	}

	proj2, err := ReadProject(f2)
	if err != nil {
		t.Fatalf("ReadProject (re-read): %v", err)
	}

	// Verify Module1 has new source
	var foundUpdated bool
	for _, m := range proj2.Modules {
		if m.Name == "Module1" {
			foundUpdated = true
			if !strings.Contains(m.SourceCode, "Sub NewMacro()") {
				t.Errorf("Module1 should contain new source 'Sub NewMacro()', got:\n%s", m.SourceCode)
			}
			if !strings.Contains(m.SourceCode, "MsgBox \"updated\"") {
				t.Errorf("Module1 should contain 'MsgBox \"updated\"', got:\n%s", m.SourceCode)
			}
			if strings.Contains(m.SourceCode, "Sub Test()") {
				t.Errorf("Module1 should NOT contain old source 'Sub Test()'")
			}
			// Verify MODULEOFFSET is 0
			if m.Offset != 0 {
				t.Errorf("Module1 offset should be 0, got %d", m.Offset)
			}
		}
	}
	if !foundUpdated {
		t.Fatal("Module1 not found in re-read project")
	}

	// Step 7: Verify all other modules are preserved
	rereadNames := make(map[string]bool)
	for _, m := range proj2.Modules {
		rereadNames[m.Name] = true
	}
	for name := range originalNames {
		if !rereadNames[name] {
			t.Errorf("Module %q was present originally but missing after write", name)
		}
	}

	// Verify _VBA_PROJECT has been invalidated (bytes 2-3 = 0xFF)
	vbaProj, err := f2.ReadStream("_VBA_PROJECT")
	if err != nil {
		t.Fatalf("reading _VBA_PROJECT: %v", err)
	}
	if len(vbaProj) >= 4 {
		if vbaProj[2] != 0xFF || vbaProj[3] != 0xFF {
			t.Errorf("_VBA_PROJECT version should be 0xFFFF, got %#02x%02x", vbaProj[2], vbaProj[3])
		}
	}

	t.Logf("Round-trip successful. %d modules preserved.", len(proj2.Modules))
	for _, m := range proj2.Modules {
		t.Logf("  %s: %d bytes of source", m.Name, len(m.SourceCode))
	}
}

func TestWriteProjectFullXlsmRoundTrip(t *testing.T) {
	testdataDir := filepath.Join("..", "..", "testdata")
	xlsmPath := filepath.Join(testdataDir, "minimal.xlsm")

	// Copy the test file to a temp location
	tmpDir := t.TempDir()
	tmpXlsm := filepath.Join(tmpDir, "test.xlsm")
	data, err := os.ReadFile(xlsmPath)
	if err != nil {
		t.Fatalf("reading test file: %v", err)
	}
	if err := os.WriteFile(tmpXlsm, data, 0644); err != nil {
		t.Fatalf("writing temp file: %v", err)
	}

	// Extract, modify, and replace
	vbaData, err := vbahost.ExtractVBAProject(tmpXlsm)
	if err != nil {
		t.Fatalf("ExtractVBAProject: %v", err)
	}

	f, err := cfb.Open(vbaData)
	if err != nil {
		t.Fatalf("cfb.Open: %v", err)
	}

	proj, err := ReadProject(f)
	if err != nil {
		t.Fatalf("ReadProject: %v", err)
	}

	newSource := "Sub Updated()\r\n    MsgBox \"full round trip\"\r\nEnd Sub\r\n"
	if err := WriteProject(f, proj, map[string]string{"Module1": newSource}); err != nil {
		t.Fatalf("WriteProject: %v", err)
	}

	cfbBytes, err := f.Bytes()
	if err != nil {
		t.Fatalf("Bytes: %v", err)
	}

	if err := vbahost.ReplaceVBAProject(tmpXlsm, cfbBytes); err != nil {
		t.Fatalf("ReplaceVBAProject: %v", err)
	}

	// Verify the .bak was created
	if _, err := os.Stat(tmpXlsm + ".bak"); os.IsNotExist(err) {
		t.Error("expected .bak file to be created")
	}

	// Re-extract and verify
	vbaData2, err := vbahost.ExtractVBAProject(tmpXlsm)
	if err != nil {
		t.Fatalf("ExtractVBAProject (re-read): %v", err)
	}

	f2, err := cfb.Open(vbaData2)
	if err != nil {
		t.Fatalf("cfb.Open (re-read): %v", err)
	}

	proj2, err := ReadProject(f2)
	if err != nil {
		t.Fatalf("ReadProject (re-read): %v", err)
	}

	for _, m := range proj2.Modules {
		if m.Name == "Module1" {
			if !strings.Contains(m.SourceCode, "Sub Updated()") {
				t.Errorf("Module1 should contain 'Sub Updated()', got:\n%s", m.SourceCode)
			}
			return
		}
	}
	t.Fatal("Module1 not found in re-read project")
}

func TestStripVBAttributes(t *testing.T) {
	source := `Attribute VB_Name = "ThisWorkbook"
Attribute VB_Creatable = False

Private Sub Workbook_Open()
    MsgBox "hello"
End Sub
`
	stripped := StripVBAttributes(source)
	if strings.Contains(stripped, "Attribute ") {
		t.Errorf("stripped source should not contain Attribute lines, got:\n%s", stripped)
	}
	if !strings.Contains(stripped, "Private Sub Workbook_Open()") {
		t.Errorf("stripped source should preserve code, got:\n%s", stripped)
	}
}

func TestExtractVBAttributes(t *testing.T) {
	source := `Attribute VB_Name = "ThisWorkbook"
Attribute VB_Creatable = False

Private Sub Workbook_Open()
    MsgBox "hello"
End Sub
`
	attrs := ExtractVBAttributes(source)
	if !strings.Contains(attrs, "Attribute VB_Name") {
		t.Errorf("should contain VB_Name attribute, got:\n%s", attrs)
	}
	if strings.Contains(attrs, "Private Sub") {
		t.Errorf("should not contain code, got:\n%s", attrs)
	}
}
