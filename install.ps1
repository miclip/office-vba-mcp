# Office VBA MCP Server — Installer for Windows
# Installs the server binary and configures Claude Code to use it.
#
# Usage (PowerShell):
#   irm <raw-url>/install.ps1 | iex
#   — or —
#   .\install.ps1

$ErrorActionPreference = "Stop"

$Repo = "miclip/office-vba-mcp"
$InstallDir = "$env:LOCALAPPDATA\office-vba-mcp"
$BinaryName = "office-vba-mcp.exe"
$SettingsFile = "$env:USERPROFILE\.claude\settings.json"

# --- Detect architecture ---
$Arch = if ([Environment]::Is64BitOperatingSystem) { "amd64" } else { "386" }
$AssetName = "office-vba-mcp-windows-${Arch}.exe"

Write-Host "Detected platform: windows/$Arch"

# --- Download latest release ---
Write-Host "Fetching latest release..."

$DownloadUrl = $null
try {
    $Release = Invoke-RestMethod -Uri "https://api.github.com/repos/$Repo/releases/latest" -Headers @{ "User-Agent" = "office-vba-installer" }
    $Asset = $Release.assets | Where-Object { $_.name -eq $AssetName } | Select-Object -First 1
    if ($Asset) {
        $DownloadUrl = $Asset.browser_download_url
    }
} catch {
    # API call failed
}

if (-not $DownloadUrl) {
    Write-Host ""
    Write-Host "Could not find a release for $AssetName."
    Write-Host ""
    Write-Host "If this is a private repo or no releases exist yet, build from source:"
    Write-Host "  git clone https://github.com/$Repo.git"
    Write-Host "  cd office-vba-mcp"
    Write-Host "  go build -o $InstallDir\$BinaryName ."
    Write-Host ""

    # Try building from source if we're in the repo
    if (Test-Path "go.mod") {
        $GoMod = Get-Content "go.mod" -Raw
        if ($GoMod -match "office-vba-mcp|excel-vba-mcp") {
            Write-Host "Found go.mod in current directory - building from source..."
            New-Item -ItemType Directory -Force -Path $InstallDir | Out-Null
            go build -o "$InstallDir\$BinaryName" .
            Write-Host "Built $InstallDir\$BinaryName"
        } else {
            exit 1
        }
    } else {
        exit 1
    }
} else {
    New-Item -ItemType Directory -Force -Path $InstallDir | Out-Null
    Write-Host "Downloading $AssetName..."
    Invoke-WebRequest -Uri $DownloadUrl -OutFile "$InstallDir\$BinaryName"
    Write-Host "Installed to $InstallDir\$BinaryName"
}

# --- Configure Claude Code ---
$BinaryPath = "$InstallDir\$BinaryName"

Write-Host ""
Write-Host "Configuring Claude Code..."

$SettingsDir = Split-Path $SettingsFile
if (-not (Test-Path $SettingsDir)) {
    New-Item -ItemType Directory -Force -Path $SettingsDir | Out-Null
}

if (Test-Path $SettingsFile) {
    $Content = Get-Content $SettingsFile -Raw

    if ($Content -match "office-vba") {
        Write-Host "Claude Code already has office-vba configured in $SettingsFile"
        Write-Host "Done!"
        exit 0
    }

    # Parse and update existing settings
    try {
        $Settings = $Content | ConvertFrom-Json

        if (-not $Settings.mcpServers) {
            $Settings | Add-Member -NotePropertyName "mcpServers" -NotePropertyValue ([PSCustomObject]@{})
        }

        $ServerConfig = [PSCustomObject]@{
            command = $BinaryPath.Replace('\', '/')
            args = @()
        }
        $Settings.mcpServers | Add-Member -NotePropertyName "office-vba" -NotePropertyValue $ServerConfig

        $Settings | ConvertTo-Json -Depth 10 | Set-Content $SettingsFile -Encoding UTF8
        Write-Host "Added office-vba to $SettingsFile"
    } catch {
        Write-Host ""
        Write-Host "Could not update $SettingsFile automatically."
        Write-Host "Add this to your settings manually:"
        Write-Host ""
        Write-Host "  `"mcpServers`": {"
        Write-Host "    `"office-vba`": {"
        Write-Host "      `"command`": `"$($BinaryPath.Replace('\', '/'))`""
        Write-Host "    }"
        Write-Host "  }"
    }
} else {
    # Create new settings
    $Settings = @{
        mcpServers = @{
            "office-vba" = @{
                command = $BinaryPath.Replace('\', '/')
                args = @()
            }
        }
    }
    $Settings | ConvertTo-Json -Depth 10 | Set-Content $SettingsFile -Encoding UTF8
    Write-Host "Created $SettingsFile with office-vba configured"
}

# --- Add to PATH if needed ---
$CurrentPath = [Environment]::GetEnvironmentVariable("PATH", "User")
if ($CurrentPath -notlike "*$InstallDir*") {
    Write-Host ""
    Write-Host "Note: $InstallDir is not in your PATH."
    Write-Host "The server will still work with Claude Code (configured with full path)."
    Write-Host ""
    $AddToPath = Read-Host "Add to PATH? (y/N)"
    if ($AddToPath -eq "y") {
        [Environment]::SetEnvironmentVariable("PATH", "$CurrentPath;$InstallDir", "User")
        Write-Host "Added to PATH. Restart your terminal to take effect."
    }
}

Write-Host ""
Write-Host "Done! Restart Claude Code to start using the Office VBA tools."
Write-Host 'Try: "List the macros in MyWorkbook.xlsm"'
