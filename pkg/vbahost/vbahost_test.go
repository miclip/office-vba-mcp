package vbahost

import (
	"archive/zip"
	"os"
	"path/filepath"
	"strings"
	"testing"
)

func TestVBAPathForExtension(t *testing.T) {
	tests := []struct {
		ext      string
		wantPath string
		wantOK   bool
	}{
		{".xlsm", "xl/vbaProject.bin", true},
		{".xlam", "xl/vbaProject.bin", true},
		{".XLSM", "xl/vbaProject.bin", true}, // case-insensitive
		{".docm", "word/vbaProject.bin", true},
		{".dotm", "word/vbaProject.bin", true},
		{".pptm", "ppt/vbaProject.bin", true},
		{".ppam", "ppt/vbaProject.bin", true},
		{".potm", "ppt/vbaProject.bin", true},
		{".xlsx", "", false}, // not macro-enabled
		{".txt", "", false},
	}

	for _, tc := range tests {
		t.Run(tc.ext, func(t *testing.T) {
			got, ok := VBAPathForExtension(tc.ext)
			if ok != tc.wantOK {
				t.Errorf("VBAPathForExtension(%q) ok = %v, want %v", tc.ext, ok, tc.wantOK)
			}
			if got != tc.wantPath {
				t.Errorf("VBAPathForExtension(%q) = %q, want %q", tc.ext, got, tc.wantPath)
			}
		})
	}
}

func TestResolveVBAPathKnownExtensions(t *testing.T) {
	tests := []struct {
		filename string
		wantPath string
	}{
		{"test.xlsm", "xl/vbaProject.bin"},
		{"test.xlam", "xl/vbaProject.bin"},
		{"test.docm", "word/vbaProject.bin"},
		{"test.dotm", "word/vbaProject.bin"},
		{"test.pptm", "ppt/vbaProject.bin"},
		{"test.ppam", "ppt/vbaProject.bin"},
		{"test.potm", "ppt/vbaProject.bin"},
	}

	for _, tc := range tests {
		t.Run(tc.filename, func(t *testing.T) {
			got, err := resolveVBAPath(tc.filename, nil)
			if err != nil {
				t.Fatalf("resolveVBAPath(%q): unexpected error: %v", tc.filename, err)
			}
			if got != tc.wantPath {
				t.Errorf("resolveVBAPath(%q) = %q, want %q", tc.filename, got, tc.wantPath)
			}
		})
	}
}

func TestResolveVBAPathFallbackScan(t *testing.T) {
	// Simulate an unknown extension with a ZIP containing vbaProject.bin
	// at an unusual path.
	fakeFiles := []*zip.File{
		{FileHeader: zip.FileHeader{Name: "content/data.xml"}},
		{FileHeader: zip.FileHeader{Name: "custom/vbaProject.bin"}},
	}

	got, err := resolveVBAPath("test.unknown", fakeFiles)
	if err != nil {
		t.Fatalf("resolveVBAPath with fallback: unexpected error: %v", err)
	}
	if got != "custom/vbaProject.bin" {
		t.Errorf("got %q, want %q", got, "custom/vbaProject.bin")
	}
}

func TestResolveVBAPathFallbackNotFound(t *testing.T) {
	fakeFiles := []*zip.File{
		{FileHeader: zip.FileHeader{Name: "content/data.xml"}},
	}

	_, err := resolveVBAPath("test.unknown", fakeFiles)
	if err == nil {
		t.Fatal("expected error for unknown extension with no vbaProject.bin")
	}
	if !strings.Contains(err.Error(), "unable to locate") {
		t.Errorf("error should mention unable to locate, got: %v", err)
	}
}

func TestResolveVBAPathAccessError(t *testing.T) {
	for _, ext := range []string{".accdb", ".mdb"} {
		t.Run(ext, func(t *testing.T) {
			_, err := resolveVBAPath("test"+ext, nil)
			if err == nil {
				t.Fatalf("expected error for %s", ext)
			}
			if !strings.Contains(err.Error(), "Access databases are not yet supported") {
				t.Errorf("expected Access error message, got: %v", err)
			}
		})
	}
}

func TestExtractVBAProjectAccessError(t *testing.T) {
	// Create a dummy file with .accdb extension
	tmp := filepath.Join(t.TempDir(), "test.accdb")
	if err := os.WriteFile(tmp, []byte("dummy"), 0644); err != nil {
		t.Fatal(err)
	}
	_, err := ExtractVBAProject(tmp)
	if err == nil {
		t.Fatal("expected error for .accdb file")
	}
	if !strings.Contains(err.Error(), "Access databases are not yet supported") {
		t.Errorf("expected Access error message, got: %v", err)
	}
}

func TestReplaceVBAProjectAccessError(t *testing.T) {
	tmp := filepath.Join(t.TempDir(), "test.mdb")
	if err := os.WriteFile(tmp, []byte("dummy"), 0644); err != nil {
		t.Fatal(err)
	}
	err := ReplaceVBAProject(tmp, []byte("data"))
	if err == nil {
		t.Fatal("expected error for .mdb file")
	}
	if !strings.Contains(err.Error(), "Access databases are not yet supported") {
		t.Errorf("expected Access error message, got: %v", err)
	}
}
