# Office VBA MCP Server

Read, write, and run VBA macros in Microsoft Office files — directly from Claude Code.

Works with Excel (.xlsm), Word (.docm), and PowerPoint (.pptm) on macOS and Windows. No Office installation required for reading and writing. Single binary, no dependencies.

## What It Does

| Tool | Description |
|------|-------------|
| `vba_list` | List all VBA modules and their procedures in an Office file |
| `vba_read` | Extract VBA source code to .bas/.cls text files on disk |
| `vba_write` | Write .bas/.cls files back into an Office file (creates VBA project if none exists) |
| `vba_run` | Run a macro in an open Office document (macOS and Windows, requires the app to be running) |

### Supported File Types

| Application | Extensions |
|-------------|------------|
| Excel | `.xlsm`, `.xlam` |
| Word | `.docm`, `.dotm` |
| PowerPoint | `.pptm`, `.ppam`, `.potm` |

## Install

### One-Line Install (Recommended)

**Mac / Linux:**

```bash
curl -fsSL https://raw.githubusercontent.com/miclip/office-vba-mcp/main/install.sh | bash
```

**Windows (PowerShell):**

```powershell
irm https://raw.githubusercontent.com/miclip/office-vba-mcp/main/install.ps1 | iex
```

This downloads the right binary for your platform, installs it, and configures Claude Code automatically. Restart Claude Code when done.

### Manual Install

If you prefer to do it yourself:

**1. Download** the latest release for your platform from the [Releases](../../releases) page:

| Platform | File |
|----------|------|
| Mac (Apple Silicon) | `office-vba-mcp-darwin-arm64` |
| Mac (Intel) | `office-vba-mcp-darwin-amd64` |
| Windows | `office-vba-mcp-windows-amd64.exe` |
| Linux | `office-vba-mcp-linux-amd64` |

**2. Make it executable** (Mac/Linux only):

```
chmod +x office-vba-mcp-darwin-arm64
mv office-vba-mcp-darwin-arm64 /usr/local/bin/office-vba-mcp
```

**3. Connect to Claude Code** — create `.mcp.json` in your project folder:

```json
{
  "mcpServers": {
    "office-vba": {
      "command": "/usr/local/bin/office-vba-mcp"
    }
  }
}
```

**4. Verify** — start Claude Code and ask:

> List the macros in MyWorkbook.xlsm

## Usage Examples

### Read VBA from a file

> Extract the VBA code from Report.xlsm

This creates a `vba_src/` folder next to your file with `.bas` and `.cls` files you can read and edit.

### Write VBA into a file

> Write the VBA code back into Report.xlsm

Claude reads the `.bas`/`.cls` files from `vba_src/` and pushes them into the Office file.

### Add VBA to a file that has none

> Add a macro to MyDocument.docm that shows a message box saying hello

The server automatically creates a VBA project from scratch if the file doesn't have one yet.

### Run a macro

> Run the DailySetup macro in Report.xlsm

Requires the file to be open in Excel/Word/PowerPoint. macOS only (uses AppleScript).

## Global Install (All Projects)

To make the server available in every project without a `.mcp.json` file, add it to your Claude Code user settings:

**Option A: Via Claude Code**

Run this in Claude Code:

```
/mcp
```

Then add a new server with:
- Name: `office-vba`
- Command: `/usr/local/bin/office-vba-mcp`

**Option B: Edit settings manually**

Add to `~/.claude/settings.json`:

```json
{
  "mcpServers": {
    "office-vba": {
      "command": "/usr/local/bin/office-vba-mcp"
    }
  }
}
```

## Building from Source

Requires [Go 1.22+](https://go.dev/dl/).

```
git clone <repo-url>
cd office-vba-mcp
go build -o office-vba-mcp .
```

### Cross-compile for all platforms

```
CGO_ENABLED=0 GOOS=darwin  GOARCH=arm64 go build -o dist/office-vba-mcp-darwin-arm64 .
CGO_ENABLED=0 GOOS=darwin  GOARCH=amd64 go build -o dist/office-vba-mcp-darwin-amd64 .
CGO_ENABLED=0 GOOS=windows GOARCH=amd64 go build -o dist/office-vba-mcp-windows-amd64.exe .
CGO_ENABLED=0 GOOS=linux   GOARCH=amd64 go build -o dist/office-vba-mcp-linux-amd64 .
```

### Run tests

```
go test ./...
```

## How It Works

The server manipulates VBA projects inside Office files without needing Office installed:

1. Office files (.xlsm, .docm, .pptm) are ZIP archives containing XML and a `vbaProject.bin` binary blob
2. `vbaProject.bin` is an OLE Compound Binary File (CFB) containing compressed VBA source code
3. The server extracts, decompresses, modifies, and recompresses the VBA source using pure Go — no COM, no AppleScript, no Python
4. When writing modified code back, it invalidates the P-code cache so Office recompiles from the new source on next open

### Limitations

- **Access (.accdb/.mdb)**: Not supported. Access stores VBA in a Jet/ACE database format, not a ZIP archive.
- **`vba_run`**: macOS and Windows only. Requires the Office application to be running with the file open. Uses AppleScript on macOS, COM automation on Windows.
- **Adding modules**: When writing to a file with no existing VBA, the server creates a project from a template. Module names from the template (ThisWorkbook, Sheet1, etc.) are preserved alongside your code.
- **Digital signatures**: Modifying VBA invalidates any existing code signatures.

## Troubleshooting

### "Could not open macro storage" in Word/PowerPoint

This means the VBA project binary is malformed. Try restoring from the `.bak` backup file (created automatically before each write) and retry.

### Macros don't appear after writing

Check your Office macro security settings:
- **Excel**: Preferences > Security & Privacy > Macro Security
- **Word**: Preferences > Security & Privacy > Macro Security

Set to "Disable all macros with notification" to get prompted when opening files with macros.

### "Connection closed" errors in Claude Code

The MCP server crashed. Restart it with `/mcp` in Claude Code. If persistent, run the binary directly to see error output:

```
echo '{}' | /usr/local/bin/office-vba-mcp
```

### Backup files

Every write operation creates a `.bak` file next to the original (e.g., `Report.xlsm.bak`). This is your safety net — if anything goes wrong, rename it back.
