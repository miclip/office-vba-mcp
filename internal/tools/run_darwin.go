//go:build darwin

package tools

import (
	"fmt"
	"os/exec"
	"path/filepath"
	"strings"
)

// runMacro executes a VBA macro via AppleScript on macOS, dispatching to the
// correct Office application based on the officeApp parameter.
func runMacro(app officeApp, filePath string, macroName string) (string, error) {
	absPath, err := filepath.Abs(filePath)
	if err != nil {
		return "", fmt.Errorf("resolving path: %w", err)
	}

	var script string
	switch app {
	case appExcel:
		script = fmt.Sprintf(`tell application "Microsoft Excel"
	run VB macro "%s"
end tell`, macroName)

	case appWord:
		script = fmt.Sprintf(`tell application "Microsoft Word"
	do Visual Basic "Application.Run \"%s\""
end tell`, macroName)

	case appPowerPoint:
		script = fmt.Sprintf(`tell application "Microsoft PowerPoint"
	set pptPath to POSIX file "%s"
	do Visual Basic "Application.Run \"%s\""
end tell`, absPath, macroName)

	default:
		return "", fmt.Errorf("unsupported application: %s", app)
	}

	cmd := exec.Command("osascript", "-e", script)
	out, err := cmd.CombinedOutput()
	output := strings.TrimSpace(string(out))
	if err != nil {
		if output != "" {
			return "", fmt.Errorf("%s — %s", err, output)
		}
		return "", err
	}
	return output, nil
}
