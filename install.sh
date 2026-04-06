#!/bin/bash
# Office VBA MCP Server — Installer for macOS/Linux
# Installs the server binary and configures Claude Code to use it.
#
# Usage:
#   curl -fsSL <raw-url>/install.sh | bash
#   — or —
#   ./install.sh

set -euo pipefail

REPO="miclip/office-vba-mcp"
INSTALL_DIR="${HOME}/.local/bin"
BINARY_NAME="office-vba-mcp"
SETTINGS_FILE="${HOME}/.claude/settings.json"

# --- Detect platform ---
OS="$(uname -s | tr '[:upper:]' '[:lower:]')"
ARCH="$(uname -m)"

case "$ARCH" in
  x86_64|amd64) ARCH="amd64" ;;
  arm64|aarch64) ARCH="arm64" ;;
  *) echo "Error: Unsupported architecture: $ARCH"; exit 1 ;;
esac

case "$OS" in
  darwin|linux) ;;
  *) echo "Error: Unsupported OS: $OS (use install.ps1 for Windows)"; exit 1 ;;
esac

ASSET_NAME="${BINARY_NAME}-${OS}-${ARCH}"
echo "Detected platform: ${OS}/${ARCH}"

# --- Download latest release ---
echo "Fetching latest release..."

if command -v gh &>/dev/null; then
  DOWNLOAD_URL=$(gh release view --repo "$REPO" --json assets --jq ".assets[] | select(.name == \"${ASSET_NAME}\") | .url" 2>/dev/null || true)
fi

if [ -z "${DOWNLOAD_URL:-}" ]; then
  # Fallback: GitHub API
  DOWNLOAD_URL=$(curl -fsSL "https://api.github.com/repos/${REPO}/releases/latest" \
    | grep -o "\"browser_download_url\": *\"[^\"]*${ASSET_NAME}\"" \
    | head -1 \
    | cut -d'"' -f4 || true)
fi

if [ -z "${DOWNLOAD_URL:-}" ]; then
  echo ""
  echo "Could not find a release for ${ASSET_NAME}."
  echo ""
  echo "If this is a private repo or no releases exist yet, build from source:"
  echo "  git clone https://github.com/${REPO}.git"
  echo "  cd office-vba-mcp"
  echo "  go build -o ${INSTALL_DIR}/${BINARY_NAME} ."
  echo ""
  echo "Then re-run this script with --skip-download to just configure Claude Code."

  if [ "${1:-}" = "--skip-download" ]; then
    echo "Skipping download, configuring Claude Code only..."
  else
    # Try building from source if we're in the repo
    if [ -f "go.mod" ] && grep -q "office-vba-mcp\|excel-vba-mcp" go.mod 2>/dev/null; then
      echo ""
      echo "Found go.mod in current directory — building from source..."
      mkdir -p "$INSTALL_DIR"
      go build -o "${INSTALL_DIR}/${BINARY_NAME}" .
      echo "Built ${INSTALL_DIR}/${BINARY_NAME}"
    else
      exit 1
    fi
  fi
else
  mkdir -p "$INSTALL_DIR"
  echo "Downloading ${ASSET_NAME}..."
  curl -fsSL -o "${INSTALL_DIR}/${BINARY_NAME}" "$DOWNLOAD_URL"
  chmod +x "${INSTALL_DIR}/${BINARY_NAME}"
  echo "Installed to ${INSTALL_DIR}/${BINARY_NAME}"
fi

# --- Verify binary works ---
if "${INSTALL_DIR}/${BINARY_NAME}" --help &>/dev/null || true; then
  echo "Binary OK"
fi

# --- Configure Claude Code ---
BINARY_PATH="${INSTALL_DIR}/${BINARY_NAME}"

echo ""
echo "Configuring Claude Code..."

mkdir -p "$(dirname "$SETTINGS_FILE")"

if [ -f "$SETTINGS_FILE" ]; then
  # Check if already configured
  if grep -q "office-vba" "$SETTINGS_FILE" 2>/dev/null; then
    echo "Claude Code already has office-vba configured in ${SETTINGS_FILE}"
    echo "Done!"
    exit 0
  fi

  # Merge into existing settings using python (available on macOS/Linux)
  python3 -c "
import json, sys

path = '${SETTINGS_FILE}'
binary = '${BINARY_PATH}'

with open(path) as f:
    settings = json.load(f)

if 'mcpServers' not in settings:
    settings['mcpServers'] = {}

settings['mcpServers']['office-vba'] = {
    'command': binary,
    'args': []
}

with open(path, 'w') as f:
    json.dump(settings, f, indent=2)
    f.write('\n')

print(f'Added office-vba to {path}')
" 2>/dev/null || {
    echo ""
    echo "Could not update ${SETTINGS_FILE} automatically."
    echo "Add this to your settings manually:"
    echo ""
    echo "  \"mcpServers\": {"
    echo "    \"office-vba\": {"
    echo "      \"command\": \"${BINARY_PATH}\""
    echo "    }"
    echo "  }"
    exit 0
  }
else
  # Create new settings file
  cat > "$SETTINGS_FILE" << JSONEOF
{
  "mcpServers": {
    "office-vba": {
      "command": "${BINARY_PATH}",
      "args": []
    }
  }
}
JSONEOF
  echo "Created ${SETTINGS_FILE} with office-vba configured"
fi

# --- Add to PATH if needed ---
if ! echo "$PATH" | grep -q "${INSTALL_DIR}"; then
  echo ""
  echo "Note: ${INSTALL_DIR} is not in your PATH."
  echo "The server will still work with Claude Code (configured with full path)."
  echo "To add it to PATH, add this to your ~/.zshrc or ~/.bashrc:"
  echo ""
  echo "  export PATH=\"${INSTALL_DIR}:\$PATH\""
fi

echo ""
echo "Done! Restart Claude Code to start using the Office VBA tools."
echo "Try: \"List the macros in MyWorkbook.xlsm\""
