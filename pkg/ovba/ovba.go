// Package ovba provides read/write operations for VBA projects stored in OLE CFB files.
package ovba

import (
	"fmt"
	"strings"

	"github.com/miclip/excel-vba-mcp/pkg/cfb"
)

// Module represents a single VBA module with its source code.
type Module struct {
	Name       string
	StreamName string
	Type       ModuleType
	SourceCode string
	Offset     uint32 // MODULEOFFSET: byte offset to compressed source in stream
}

// Project represents a complete VBA project read from a CFB file.
type Project struct {
	Modules []Module
	Dir     *DirStream
}

// ReadProject reads all VBA modules from a CFB file, decompressing their source.
func ReadProject(f *cfb.File) (*Project, error) {
	// Read and parse dir stream
	dirData, err := f.ReadStream("dir")
	if err != nil {
		return nil, fmt.Errorf("ovba: reading dir stream: %w", err)
	}

	ds, err := ParseDir(dirData)
	if err != nil {
		return nil, fmt.Errorf("ovba: parsing dir stream: %w", err)
	}

	proj := &Project{
		Dir: ds,
	}

	for _, dm := range ds.Modules {
		streamName := dm.StreamName
		if streamName == "" {
			streamName = dm.Name
		}

		streamData, err := f.ReadStream(streamName)
		if err != nil {
			return nil, fmt.Errorf("ovba: reading module stream %q: %w", streamName, err)
		}

		// The module stream is: [P-code bytes][compressed source]
		// MODULEOFFSET tells us where compressed source starts
		offset := dm.Offset
		if int(offset) > len(streamData) {
			offset = uint32(len(streamData))
		}

		compressedSrc := streamData[offset:]
		var source string
		if len(compressedSrc) > 0 {
			decompressed, err := Decompress(compressedSrc)
			if err != nil {
				return nil, fmt.Errorf("ovba: decompressing module %q: %w", dm.Name, err)
			}
			// Trim trailing null bytes (decompression padding from chunk alignment)
			for len(decompressed) > 0 && decompressed[len(decompressed)-1] == 0 {
				decompressed = decompressed[:len(decompressed)-1]
			}
			source = string(decompressed)
		}

		proj.Modules = append(proj.Modules, Module{
			Name:       dm.Name,
			StreamName: streamName,
			Type:       dm.Type,
			SourceCode: source,
			Offset:     dm.Offset,
		})
	}

	return proj, nil
}

// WriteProject writes modified modules back into a CFB file.
// sourceUpdates maps module name -> new VBA source code.
// The strategy:
//  1. For each updated module, set MODULEOFFSET to 0 (no P-code prefix) and write
//     only compressed source as the stream content.
//  2. Update MODULEOFFSET in dir stream for each modified module.
//  3. Reserialize and recompress the dir stream.
//  4. Invalidate _VBA_PROJECT by setting version bytes 2-3 to 0xFF 0xFF,
//     forcing Excel to recompile P-code from source on next open.
func WriteProject(f *cfb.File, proj *Project, sourceUpdates map[string]string) error {
	if len(sourceUpdates) == 0 {
		return nil
	}

	// Step 1 & 2: Update each modified module stream and its offset
	for name, newSource := range sourceUpdates {
		mod := findModule(proj, name)
		if mod == nil {
			return fmt.Errorf("ovba: module %q not found in project", name)
		}

		// Compress the new source
		compressed := Compress([]byte(newSource))

		// Set MODULEOFFSET to 0: compressed source starts at byte 0
		// (no P-code prefix -- Excel will recompile from source)
		streamName := mod.StreamName
		if streamName == "" {
			streamName = mod.Name
		}

		if err := f.WriteStream(streamName, compressed); err != nil {
			return fmt.Errorf("ovba: writing module stream %q: %w", streamName, err)
		}

		// Update offset in dir stream
		proj.Dir.UpdateModuleOffset(name, 0)
		mod.Offset = 0
		mod.SourceCode = newSource
	}

	// Step 3: Reserialize and recompress the dir stream
	dirCompressed := SerializeDir(proj.Dir)
	if err := f.WriteStream("dir", dirCompressed); err != nil {
		return fmt.Errorf("ovba: writing dir stream: %w", err)
	}

	// Step 4: Invalidate _VBA_PROJECT to force P-code recompile
	vbaProj, err := f.ReadStream("_VBA_PROJECT")
	if err != nil {
		return fmt.Errorf("ovba: reading _VBA_PROJECT: %w", err)
	}
	if len(vbaProj) >= 4 {
		// Set version bytes (bytes 2-3) to 0xFF 0xFF
		vbaProj[2] = 0xFF
		vbaProj[3] = 0xFF
	}
	if err := f.WriteStream("_VBA_PROJECT", vbaProj); err != nil {
		return fmt.Errorf("ovba: writing _VBA_PROJECT: %w", err)
	}

	return nil
}

// StripVBAttributes removes lines starting with "Attribute " from VBA source.
// These are metadata lines that Excel regenerates.
func StripVBAttributes(source string) string {
	lines := strings.Split(source, "\n")
	var result []string
	for _, line := range lines {
		trimmed := strings.TrimSpace(line)
		if strings.HasPrefix(trimmed, "Attribute ") {
			continue
		}
		result = append(result, line)
	}
	// Trim leading blank lines that remain after stripping attributes
	for len(result) > 0 && strings.TrimSpace(result[0]) == "" {
		result = result[1:]
	}
	return strings.Join(result, "\n")
}

// ExtractVBAttributes extracts "Attribute " lines from VBA source.
func ExtractVBAttributes(source string) string {
	lines := strings.Split(source, "\n")
	var attrs []string
	for _, line := range lines {
		trimmed := strings.TrimSpace(line)
		if strings.HasPrefix(trimmed, "Attribute ") {
			attrs = append(attrs, line)
		}
	}
	if len(attrs) == 0 {
		return ""
	}
	return strings.Join(attrs, "\n") + "\n"
}

func findModule(proj *Project, name string) *Module {
	for i := range proj.Modules {
		if proj.Modules[i].Name == name {
			return &proj.Modules[i]
		}
	}
	return nil
}
