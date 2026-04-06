// Package vbahost implements ZIP-level operations for Office macro-enabled
// documents (.xlsm, .docm, .pptm, and related formats).
package vbahost

import (
	"archive/zip"
	"fmt"
	"io"
	"os"
	"os/exec"
	"path/filepath"
	"strings"
)

// vbaProjectPaths maps file-extension families to the ZIP-internal path where
// vbaProject.bin lives.
var vbaProjectPaths = map[string]string{
	".xlsm": "xl/vbaProject.bin",
	".xlam": "xl/vbaProject.bin",
	".docm": "word/vbaProject.bin",
	".dotm": "word/vbaProject.bin",
	".pptm": "ppt/vbaProject.bin",
	".ppam": "ppt/vbaProject.bin",
	".potm": "ppt/vbaProject.bin",
}

// unsupportedExts are file types that contain VBA but are not ZIP-based.
var unsupportedExts = map[string]string{
	".accdb": "Access databases are not yet supported. VBA in .accdb files requires parsing the Jet/ACE database format.",
	".mdb":   "Access databases are not yet supported. VBA in .mdb files requires parsing the Jet/ACE database format.",
}

// vbaProjectBinName is the leaf filename we scan for when the extension is
// not in the known map.
const vbaProjectBinName = "vbaProject.bin"

// resolveVBAPath returns the ZIP-internal path for vbaProject.bin based on
// the file extension. If the extension is unrecognized it scans the ZIP
// entries for any file named vbaProject.bin.
func resolveVBAPath(filePath string, zipFiles []*zip.File) (string, error) {
	ext := strings.ToLower(filepath.Ext(filePath))

	// Check for unsupported (non-ZIP) formats first.
	if msg, ok := unsupportedExts[ext]; ok {
		return "", fmt.Errorf("vbahost: %s", msg)
	}

	// Known extension → known path.
	if p, ok := vbaProjectPaths[ext]; ok {
		return p, nil
	}

	// Fallback: scan the ZIP for any vbaProject.bin.
	for _, f := range zipFiles {
		if filepath.Base(f.Name) == vbaProjectBinName {
			return f.Name, nil
		}
	}

	return "", fmt.Errorf("vbahost: unable to locate %s in %s (unrecognized extension %q)", vbaProjectBinName, filePath, ext)
}

// VBAPathForExtension returns the expected ZIP-internal path for a given file
// extension. It is exported for testing purposes. If the extension is
// unrecognized and no ZIP entries are provided, it returns an error.
func VBAPathForExtension(ext string) (string, bool) {
	ext = strings.ToLower(ext)
	p, ok := vbaProjectPaths[ext]
	return p, ok
}

// ExtractVBAProject reads vbaProject.bin from a macro-enabled Office ZIP archive.
func ExtractVBAProject(filePath string) ([]byte, error) {
	r, err := zip.OpenReader(filePath)
	if err != nil {
		// Provide a better message for unsupported formats that aren't ZIP.
		ext := strings.ToLower(filepath.Ext(filePath))
		if msg, ok := unsupportedExts[ext]; ok {
			return nil, fmt.Errorf("vbahost: %s", msg)
		}
		return nil, fmt.Errorf("vbahost: opening %s: %w", filePath, err)
	}
	defer r.Close()

	vbaPath, err := resolveVBAPath(filePath, r.File)
	if err != nil {
		return nil, err
	}

	for _, f := range r.File {
		if f.Name == vbaPath {
			rc, err := f.Open()
			if err != nil {
				return nil, fmt.Errorf("vbahost: opening %s in archive: %w", vbaPath, err)
			}
			defer rc.Close()
			data, err := io.ReadAll(rc)
			if err != nil {
				return nil, fmt.Errorf("vbahost: reading %s: %w", vbaPath, err)
			}
			return data, nil
		}
	}

	return nil, fmt.Errorf("vbahost: %s not found in %s", vbaPath, filePath)
}

// HasVBAProject checks whether the Office file already contains a vbaProject.bin.
func HasVBAProject(filePath string) bool {
	ext := strings.ToLower(filepath.Ext(filePath))
	if _, ok := unsupportedExts[ext]; ok {
		return false
	}
	r, err := zip.OpenReader(filePath)
	if err != nil {
		return false
	}
	defer r.Close()
	_, err = resolveVBAPath(filePath, r.File)
	if err != nil {
		return false
	}
	for _, f := range r.File {
		vbaPath, _ := resolveVBAPath(filePath, r.File)
		if f.Name == vbaPath {
			return true
		}
	}
	return false
}

// InjectVBAProject adds a vbaProject.bin into an Office file that doesn't have one.
// Updates [Content_Types].xml and the appropriate .rels file.
// Uses the system zip command for compatibility with Office applications.
func InjectVBAProject(filePath string, vbaProjectBin []byte) error {
	ext := strings.ToLower(filepath.Ext(filePath))
	if msg, ok := unsupportedExts[ext]; ok {
		return fmt.Errorf("vbahost: %s", msg)
	}

	vbaPath, ok := vbaProjectPaths[ext]
	if !ok {
		return fmt.Errorf("vbahost: unknown extension %q for VBA injection", ext)
	}

	partDir := vbaPath[:strings.LastIndex(vbaPath, "/")]
	relsPath := partDir + "/_rels/" + relsFileName(ext)
	contentType := "application/vnd.ms-office.vbaProject"

	// Create backup
	bakPath := filePath + ".bak"
	if _, err := os.Stat(bakPath); os.IsNotExist(err) {
		src, err := os.ReadFile(filePath)
		if err != nil {
			return fmt.Errorf("vbahost: reading original for backup: %w", err)
		}
		if err := os.WriteFile(bakPath, src, 0644); err != nil {
			return fmt.Errorf("vbahost: writing backup: %w", err)
		}
	}

	// Create a temp directory for the files we need to inject/update
	tmpDir, err := os.MkdirTemp("", "vbahost-inject-*")
	if err != nil {
		return fmt.Errorf("vbahost: creating temp dir: %w", err)
	}
	defer os.RemoveAll(tmpDir)

	// Write vbaProject.bin
	vbaDir := filepath.Join(tmpDir, filepath.Dir(vbaPath))
	if err := os.MkdirAll(vbaDir, 0755); err != nil {
		return err
	}
	if err := os.WriteFile(filepath.Join(tmpDir, vbaPath), vbaProjectBin, 0644); err != nil {
		return err
	}

	// Extract, patch, and write [Content_Types].xml
	r, err := zip.OpenReader(filePath)
	if err != nil {
		return fmt.Errorf("vbahost: opening %s: %w", filePath, err)
	}

	contentTypesData := extractZipEntryByName(r, "[Content_Types].xml")
	if contentTypesData != nil {
		patched := patchContentTypes(string(contentTypesData), vbaPath, contentType)
		if err := os.WriteFile(filepath.Join(tmpDir, "[Content_Types].xml"), []byte(patched), 0644); err != nil {
			return err
		}
	}

	relsData := extractZipEntryByName(r, relsPath)
	if relsData != nil {
		patched := patchRels(string(relsData), vbaPath, partDir)
		relsDir := filepath.Join(tmpDir, filepath.Dir(relsPath))
		os.MkdirAll(relsDir, 0755)
		if err := os.WriteFile(filepath.Join(tmpDir, relsPath), []byte(patched), 0644); err != nil {
			return err
		}
	} else {
		data := newRelsWithVBA(vbaPath, partDir)
		relsDir := filepath.Join(tmpDir, filepath.Dir(relsPath))
		os.MkdirAll(relsDir, 0755)
		if err := os.WriteFile(filepath.Join(tmpDir, relsPath), []byte(data), 0644); err != nil {
			return err
		}
	}
	r.Close()

	// Use system zip to update the archive
	absFilePath, err := filepath.Abs(filePath)
	if err != nil {
		return err
	}

	// Collect all files to add
	var filesToAdd []string
	filesToAdd = append(filesToAdd, vbaPath)
	filesToAdd = append(filesToAdd, "[Content_Types].xml")
	filesToAdd = append(filesToAdd, relsPath)

	cmd := exec.Command("zip", append([]string{"-u", absFilePath}, filesToAdd...)...)
	cmd.Dir = tmpDir
	output, err := cmd.CombinedOutput()
	if err != nil {
		return fmt.Errorf("vbahost: zip -u failed: %w: %s", err, output)
	}

	return nil
}

func extractZipEntryByName(r *zip.ReadCloser, name string) []byte {
	for _, f := range r.File {
		if f.Name == name {
			data, err := readZipEntry(f)
			if err != nil {
				return nil
			}
			return data
		}
	}
	return nil
}

func readZipEntry(f *zip.File) ([]byte, error) {
	rc, err := f.Open()
	if err != nil {
		return nil, err
	}
	defer rc.Close()
	return io.ReadAll(rc)
}

// relsFileName returns the main rels filename for an Office document type.
func relsFileName(ext string) string {
	switch ext {
	case ".xlsm", ".xlam":
		return "workbook.xml.rels"
	case ".docm", ".dotm":
		return "document.xml.rels"
	case ".pptm", ".ppam", ".potm":
		return "presentation.xml.rels"
	default:
		return "document.xml.rels"
	}
}

// patchContentTypes adds a content type Override for vbaProject.bin if not present.
func patchContentTypes(xml string, vbaPath string, contentType string) string {
	override := fmt.Sprintf(`<Override PartName="/%s" ContentType="%s"/>`, vbaPath, contentType)
	if strings.Contains(xml, "vbaProject") {
		return xml // already has it
	}
	// Insert before closing </Types>
	return strings.Replace(xml, "</Types>", override+"</Types>", 1)
}

// patchRels adds a relationship for vbaProject.bin if not present.
func patchRels(xml string, vbaPath string, partDir string) string {
	if strings.Contains(xml, "vbaProject") {
		return xml // already has it
	}
	rel := fmt.Sprintf(`<Relationship Id="rIdVBA" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/>`)
	return strings.Replace(xml, "</Relationships>", rel+"</Relationships>", 1)
}

// newRelsWithVBA creates a minimal .rels file containing just the vbaProject relationship.
func newRelsWithVBA(vbaPath string, partDir string) string {
	return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rIdVBA" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/>
</Relationships>`
}

// ReplaceVBAProject replaces vbaProject.bin inside a macro-enabled Office file.
// Creates a .bak backup before the first write, then uses system zip to update.
func ReplaceVBAProject(filePath string, vbaProjectBin []byte) error {
	ext := strings.ToLower(filepath.Ext(filePath))
	if msg, ok := unsupportedExts[ext]; ok {
		return fmt.Errorf("vbahost: %s", msg)
	}

	// Create .bak backup if it doesn't exist
	bakPath := filePath + ".bak"
	if _, err := os.Stat(bakPath); os.IsNotExist(err) {
		src, err := os.ReadFile(filePath)
		if err != nil {
			return fmt.Errorf("vbahost: reading original for backup: %w", err)
		}
		if err := os.WriteFile(bakPath, src, 0644); err != nil {
			return fmt.Errorf("vbahost: writing backup: %w", err)
		}
	}

	// Resolve the vbaProject.bin path
	r, err := zip.OpenReader(filePath)
	if err != nil {
		return fmt.Errorf("vbahost: opening %s: %w", filePath, err)
	}
	vbaPath, err := resolveVBAPath(filePath, r.File)
	r.Close()
	if err != nil {
		return err
	}

	// Write vbaProject.bin to a temp dir and use system zip to update
	tmpDir, err := os.MkdirTemp("", "vbahost-replace-*")
	if err != nil {
		return fmt.Errorf("vbahost: creating temp dir: %w", err)
	}
	defer os.RemoveAll(tmpDir)

	vbaDir := filepath.Join(tmpDir, filepath.Dir(vbaPath))
	if err := os.MkdirAll(vbaDir, 0755); err != nil {
		return err
	}
	if err := os.WriteFile(filepath.Join(tmpDir, vbaPath), vbaProjectBin, 0644); err != nil {
		return err
	}

	absFilePath, err := filepath.Abs(filePath)
	if err != nil {
		return err
	}

	cmd := exec.Command("zip", "-u", absFilePath, vbaPath)
	cmd.Dir = tmpDir
	output, err := cmd.CombinedOutput()
	if err != nil {
		return fmt.Errorf("vbahost: zip -u failed: %w: %s", err, output)
	}

	return nil
}
