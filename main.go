package main

import (
	"fmt"
	"os"

	"github.com/mark3labs/mcp-go/mcp"
	"github.com/mark3labs/mcp-go/server"
	"github.com/miclip/excel-vba-mcp/internal/tools"
)

var version = "dev"

func main() {
	s := server.NewMCPServer(
		"office-vba-mcp",
		version,
		server.WithToolCapabilities(true),
	)

	// Register tools
	s.AddTool(mcp.Tool{
		Name:        "vba_list",
		Description: "List VBA modules and their procedures in a Microsoft Office macro-enabled file (.xlsm, .xlam, .docm, .dotm, .pptm, .ppam, .potm).",
		InputSchema: mcp.ToolInputSchema{
			Type: "object",
			Properties: map[string]any{
				"file_path": map[string]any{
					"type":        "string",
					"description": "Path to a macro-enabled Office file (.xlsm, .xlam, .docm, .dotm, .pptm, .ppam, .potm)",
				},
			},
			Required: []string{"file_path"},
		},
	}, tools.HandleVBAList)

	s.AddTool(mcp.Tool{
		Name:        "vba_read",
		Description: "Extract VBA source code from a Microsoft Office macro-enabled file (.xlsm, .xlam, .docm, .dotm, .pptm, .ppam, .potm) to .bas/.cls text files on disk.",
		InputSchema: mcp.ToolInputSchema{
			Type: "object",
			Properties: map[string]any{
				"file_path": map[string]any{
					"type":        "string",
					"description": "Path to a macro-enabled Office file (.xlsm, .xlam, .docm, .dotm, .pptm, .ppam, .potm)",
				},
				"output_dir": map[string]any{
					"type":        "string",
					"description": "Directory to write extracted files. Default: vba_src/ next to the file",
				},
				"module_name": map[string]any{
					"type":        "string",
					"description": "Extract only this module (optional)",
				},
			},
			Required: []string{"file_path"},
		},
	}, tools.HandleVBARead)

	s.AddTool(mcp.Tool{
		Name:        "vba_write",
		Description: "Write .bas/.cls VBA source files into a Microsoft Office macro-enabled file (.xlsm, .xlam, .docm, .dotm, .pptm, .ppam, .potm). Works offline without the host application. Creates a backup (.bak) before modifying.",
		InputSchema: mcp.ToolInputSchema{
			Type: "object",
			Properties: map[string]any{
				"file_path": map[string]any{
					"type":        "string",
					"description": "Path to a macro-enabled Office file (.xlsm, .xlam, .docm, .dotm, .pptm, .ppam, .potm)",
				},
				"input_dir": map[string]any{
					"type":        "string",
					"description": "Directory containing .bas/.cls files. Default: vba_src/ next to the file",
				},
			},
			Required: []string{"file_path"},
		},
	}, tools.HandleVBAWrite)

	s.AddTool(mcp.Tool{
		Name:        "vba_run",
		Description: "Execute a named VBA macro in an open Microsoft Office document. Requires the host application (Excel, Word, or PowerPoint) to be running with the file open. Dispatches via AppleScript on macOS.",
		InputSchema: mcp.ToolInputSchema{
			Type: "object",
			Properties: map[string]any{
				"file_path": map[string]any{
					"type":        "string",
					"description": "Path to a macro-enabled Office file (.xlsm, .xlam, .docm, .dotm, .pptm, .ppam, .potm)",
				},
				"macro_name": map[string]any{
					"type":        "string",
					"description": "Name of the macro to execute",
				},
			},
			Required: []string{"file_path", "macro_name"},
		},
	}, tools.HandleVBARun)

	if err := server.ServeStdio(s); err != nil {
		fmt.Fprintf(os.Stderr, "server error: %v\n", err)
		os.Exit(1)
	}
}
