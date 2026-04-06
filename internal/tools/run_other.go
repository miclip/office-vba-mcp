//go:build !darwin

package tools

import (
	"fmt"
	"runtime"
)

// runMacroAppleScript is a stub for non-macOS platforms.
func runMacroAppleScript(app officeApp, filePath string, macroName string) (string, error) {
	return "", fmt.Errorf("vba_run is only supported on macOS (current platform: %s)", runtime.GOOS)
}
