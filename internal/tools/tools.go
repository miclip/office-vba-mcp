// Package tools implements the MCP tool handlers for VBA operations.
package tools

import (
	"context"
	"fmt"
	"os"
	"path/filepath"
	"strings"

	"github.com/mark3labs/mcp-go/mcp"
	"github.com/miclip/excel-vba-mcp/pkg/cfb"
	"github.com/miclip/excel-vba-mcp/pkg/ovba"
	"github.com/miclip/excel-vba-mcp/pkg/vbahost"
)

// getStringParam extracts a string parameter from the MCP request.
func getStringParam(req mcp.CallToolRequest, name string) string {
	args, ok := req.Params.Arguments.(map[string]interface{})
	if !ok {
		return ""
	}
	if v, ok := args[name]; ok {
		if s, ok := v.(string); ok {
			return s
		}
	}
	return ""
}

// textResult creates a simple text result for MCP responses.
func textResult(text string) *mcp.CallToolResult {
	return &mcp.CallToolResult{
		Content: []mcp.Content{
			mcp.TextContent{
				Type: "text",
				Text: text,
			},
		},
	}
}

// errorResult creates an error result for MCP responses.
func errorResult(format string, args ...any) *mcp.CallToolResult {
	return &mcp.CallToolResult{
		Content: []mcp.Content{
			mcp.TextContent{
				Type: "text",
				Text: fmt.Sprintf(format, args...),
			},
		},
		IsError: true,
	}
}

// readProject is a helper that extracts vbaProject.bin and reads the VBA project.
func readProject(workbookPath string) ([]byte, *cfb.File, *ovba.Project, error) {
	vbaData, err := vbahost.ExtractVBAProject(workbookPath)
	if err != nil {
		return nil, nil, nil, err
	}

	f, err := cfb.Open(vbaData)
	if err != nil {
		return nil, nil, nil, fmt.Errorf("opening CFB: %w", err)
	}

	proj, err := ovba.ReadProject(f)
	if err != nil {
		return nil, nil, nil, fmt.Errorf("reading VBA project: %w", err)
	}

	return vbaData, f, proj, nil
}

// HandleVBAList lists VBA modules and procedures in an Office file.
func HandleVBAList(ctx context.Context, req mcp.CallToolRequest) (*mcp.CallToolResult, error) {
	path := getStringParam(req, "file_path")
	if path == "" {
		return errorResult("file_path is required"), nil
	}

	_, _, proj, err := readProject(path)
	if err != nil {
		return errorResult("Error reading VBA project: %v", err), nil
	}

	var sb strings.Builder
	sb.WriteString(fmt.Sprintf("VBA Modules in %s:\n\n", filepath.Base(path)))

	for _, mod := range proj.Modules {
		typeStr := "standard"
		if mod.Type == ovba.ModuleDocument {
			typeStr = "document"
		}

		lines := strings.Count(mod.SourceCode, "\n")
		sb.WriteString(fmt.Sprintf("  %s (%s) - %d lines\n", mod.Name, typeStr, lines))

		// List procedures (Sub/Function declarations)
		for _, line := range strings.Split(mod.SourceCode, "\n") {
			trimmed := strings.TrimSpace(line)
			if isSubOrFunction(trimmed) {
				sb.WriteString(fmt.Sprintf("    %s\n", trimmed))
			}
		}
		sb.WriteString("\n")
	}

	return textResult(sb.String()), nil
}

func isSubOrFunction(line string) bool {
	lower := strings.ToLower(line)
	for _, prefix := range []string{"public sub ", "private sub ", "sub ", "public function ", "private function ", "function "} {
		if strings.HasPrefix(lower, prefix) {
			return true
		}
	}
	return false
}

// HandleVBARead extracts VBA source to .bas/.cls files.
func HandleVBARead(ctx context.Context, req mcp.CallToolRequest) (*mcp.CallToolResult, error) {
	path := getStringParam(req, "file_path")
	if path == "" {
		return errorResult("file_path is required"), nil
	}

	outputDir := getStringParam(req, "output_dir")
	if outputDir == "" {
		outputDir = filepath.Join(filepath.Dir(path), "vba_src")
	}

	moduleName := getStringParam(req, "module_name")

	_, _, proj, err := readProject(path)
	if err != nil {
		return errorResult("Error reading VBA project: %v", err), nil
	}

	if err := os.MkdirAll(outputDir, 0755); err != nil {
		return errorResult("Error creating output directory: %v", err), nil
	}

	var written []string
	for _, mod := range proj.Modules {
		if moduleName != "" && mod.Name != moduleName {
			continue
		}

		ext := ".bas"
		if mod.Type == ovba.ModuleDocument {
			ext = ".cls"
		}

		filename := mod.Name + ext
		outPath := filepath.Join(outputDir, filename)
		if err := os.WriteFile(outPath, []byte(mod.SourceCode), 0644); err != nil {
			return errorResult("Error writing %s: %v", filename, err), nil
		}
		written = append(written, filename)
	}

	return textResult(fmt.Sprintf("Extracted %d module(s) to %s:\n  %s",
		len(written), outputDir, strings.Join(written, "\n  "))), nil
}

// HandleVBAWrite pushes .bas/.cls files into an Office file.
func HandleVBAWrite(ctx context.Context, req mcp.CallToolRequest) (*mcp.CallToolResult, error) {
	path := getStringParam(req, "file_path")
	if path == "" {
		return errorResult("file_path is required"), nil
	}

	inputDir := getStringParam(req, "input_dir")
	if inputDir == "" {
		inputDir = filepath.Join(filepath.Dir(path), "vba_src")
	}

	// Step 1: Read source files from input_dir
	entries, err := os.ReadDir(inputDir)
	if err != nil {
		return errorResult("Error reading input directory %s: %v", inputDir, err), nil
	}

	sourceUpdates := make(map[string]string)
	for _, entry := range entries {
		name := entry.Name()
		ext := filepath.Ext(name)
		if ext != ".bas" && ext != ".cls" {
			continue
		}

		moduleName := strings.TrimSuffix(name, ext)
		data, err := os.ReadFile(filepath.Join(inputDir, name))
		if err != nil {
			return errorResult("Error reading %s: %v", name, err), nil
		}

		source := string(data)
		// Strip VB attributes from .cls files (Excel regenerates them)
		if ext == ".cls" {
			source = ovba.StripVBAttributes(source)
		}
		sourceUpdates[moduleName] = source
	}

	if len(sourceUpdates) == 0 {
		return errorResult("No .bas or .cls files found in %s", inputDir), nil
	}

	// Check if the file already has a VBA project
	if !vbahost.HasVBAProject(path) {
		// Bootstrap a new VBA project from scratch
		return bootstrapAndWrite(path, inputDir, sourceUpdates)
	}

	// Existing VBA project: extract, modify, replace
	_, f, proj, err := readProject(path)
	if err != nil {
		return errorResult("Error reading VBA project: %v", err), nil
	}

	// For .cls files, prepend original attributes
	for name, source := range sourceUpdates {
		mod := findModuleInProject(proj, name)
		if mod != nil && mod.Type == ovba.ModuleDocument {
			attrs := ovba.ExtractVBAttributes(mod.SourceCode)
			if attrs != "" {
				sourceUpdates[name] = attrs + source
			}
		}
	}

	if err := ovba.WriteProject(f, proj, sourceUpdates); err != nil {
		return errorResult("Error writing VBA project: %v", err), nil
	}

	cfbBytes, err := f.Bytes()
	if err != nil {
		return errorResult("Error serializing CFB: %v", err), nil
	}

	if err := vbahost.ReplaceVBAProject(path, cfbBytes); err != nil {
		return errorResult("Error replacing vbaProject.bin: %v", err), nil
	}

	var moduleNames []string
	for name := range sourceUpdates {
		moduleNames = append(moduleNames, name)
	}

	return textResult(fmt.Sprintf("Successfully wrote %d module(s) to %s:\n  %s",
		len(sourceUpdates), filepath.Base(path), strings.Join(moduleNames, "\n  "))), nil
}

// bootstrapAndWrite creates a VBA project from scratch and injects it into an Office file
// that has no existing vbaProject.bin.
func bootstrapAndWrite(path, inputDir string, sourceUpdates map[string]string) (*mcp.CallToolResult, error) {
	ext := strings.ToLower(filepath.Ext(path))

	// Read all source files and determine module types
	var modules []ovba.BootstrapModule
	for name, source := range sourceUpdates {
		modType := ovba.ModuleStandard
		// Check if this is a .cls file (document module)
		clsPath := filepath.Join(inputDir, name+".cls")
		if _, err := os.Stat(clsPath); err == nil {
			modType = ovba.ModuleDocument
		}
		modules = append(modules, ovba.BootstrapModule{
			Name:       name,
			SourceCode: source,
			Type:       modType,
		})
	}

	// Add default document module if not already provided
	docModName := defaultDocumentModule(ext)
	if docModName != "" {
		found := false
		for _, m := range modules {
			if m.Name == docModName {
				found = true
				break
			}
		}
		if !found {
			modules = append(modules, ovba.BootstrapModule{
				Name: docModName,
				Type: ovba.ModuleDocument,
			})
		}
	}

	vbaProjectBin, err := ovba.BootstrapProject(modules)
	if err != nil {
		return errorResult("Error bootstrapping VBA project: %v", err), nil
	}

	if err := vbahost.InjectVBAProject(path, vbaProjectBin); err != nil {
		return errorResult("Error injecting VBA project: %v", err), nil
	}

	var moduleNames []string
	for _, m := range modules {
		moduleNames = append(moduleNames, m.Name)
	}

	return textResult(fmt.Sprintf("Created new VBA project with %d module(s) in %s:\n  %s",
		len(modules), filepath.Base(path), strings.Join(moduleNames, "\n  "))), nil
}

// defaultDocumentModule returns the default document module name for an Office file type.
func defaultDocumentModule(ext string) string {
	switch ext {
	case ".xlsm", ".xlam":
		return "ThisWorkbook"
	case ".docm", ".dotm":
		return "ThisDocument"
	case ".pptm", ".ppam", ".potm":
		return "" // PowerPoint doesn't use a document module
	default:
		return ""
	}
}

func findModuleInProject(proj *ovba.Project, name string) *ovba.Module {
	for i := range proj.Modules {
		if proj.Modules[i].Name == name {
			return &proj.Modules[i]
		}
	}
	return nil
}

// HandleVBARun executes a named macro in an open Office document via AppleScript.
func HandleVBARun(ctx context.Context, req mcp.CallToolRequest) (*mcp.CallToolResult, error) {
	path := getStringParam(req, "file_path")
	macro := getStringParam(req, "macro_name")
	if path == "" || macro == "" {
		return errorResult("file_path and macro_name are required"), nil
	}

	ext := strings.ToLower(filepath.Ext(path))
	app, err := officeAppForExt(ext)
	if err != nil {
		return errorResult("%v", err), nil
	}

	output, err := runMacroAppleScript(app, path, macro)
	if err != nil {
		return errorResult("Error running macro %q in %s: %v", macro, app, err), nil
	}

	if output == "" {
		return textResult(fmt.Sprintf("Macro %q executed successfully in %s.", macro, app)), nil
	}
	return textResult(fmt.Sprintf("Macro %q executed in %s.\nOutput: %s", macro, app, output)), nil
}

// officeApp identifies which Office application to target.
type officeApp string

const (
	appExcel      officeApp = "Microsoft Excel"
	appWord       officeApp = "Microsoft Word"
	appPowerPoint officeApp = "Microsoft PowerPoint"
)

// officeAppForExt returns the Office application for a given file extension.
func officeAppForExt(ext string) (officeApp, error) {
	switch ext {
	case ".xlsm", ".xlam":
		return appExcel, nil
	case ".docm", ".dotm":
		return appWord, nil
	case ".pptm", ".ppam", ".potm":
		return appPowerPoint, nil
	case ".accdb", ".mdb":
		return "", fmt.Errorf("Access databases (.accdb/.mdb) use a different VBA storage format and are not supported for macro execution")
	default:
		return "", fmt.Errorf("unrecognized Office file extension %q — supported: .xlsm, .xlam, .docm, .dotm, .pptm, .ppam, .potm", ext)
	}
}
