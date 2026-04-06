//go:build !darwin && !windows

package tools

import (
	"fmt"
	"runtime"
)

// runMacro is a stub for unsupported platforms (Linux).
func runMacro(app officeApp, filePath string, macroName string) (string, error) {
	return "", fmt.Errorf("vba_run requires macOS or Windows (current platform: %s)", runtime.GOOS)
}
