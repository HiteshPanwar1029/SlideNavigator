# ─────────────────────────────────────────────────────────────────────────────
#  register-host.ps1
#  Registers the SlideNavigator AI Native Messaging Host in the Windows Registry
#  so that Edge (and Chrome) can locate the executable when the Office.js add-in
#  calls chrome.runtime.sendNativeMessage("com.slidenavigator.host", ...).
#
#  USAGE (run as the current user — no admin required for HKCU):
#    .\register-host.ps1 -HostExePath "C:\path\to\SlideNavigatorHost.exe"
#
#  The script writes to HKCU (current user only).  For machine-wide registration
#  (all users), use HKLM instead — that requires Administrator privileges.
#
#  Reference:
#    https://developer.chrome.com/docs/extensions/develop/concepts/native-messaging
# ─────────────────────────────────────────────────────────────────────────────

param(
    [Parameter(Mandatory = $true)]
    [string]$HostExePath
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

# ── Constants ─────────────────────────────────────────────────────────────────
$HostName       = "com.slidenavigator.host"
$ManifestDir    = "$env:LOCALAPPDATA\SlideNavigatorBridge"
$ManifestPath   = "$ManifestDir\host-manifest.json"

# ── Validate exe path ─────────────────────────────────────────────────────────
if (-not (Test-Path $HostExePath)) {
    Write-Error "Executable not found: $HostExePath"
    exit 1
}
$HostExeAbsolute = (Resolve-Path $HostExePath).Path

# ── Write the Native Messaging manifest JSON ──────────────────────────────────
#  This file tells Edge/Chrome:
#    • what the host is named
#    • where the executable lives
#    • which extension IDs are allowed to talk to it
#
#  IMPORTANT: Replace the allowed_origins value with the actual Edge extension
#  ID of your Office.js add-in relay extension once you have one.
#  Format:  "chrome-extension://<extension-id>/"

New-Item -ItemType Directory -Force -Path $ManifestDir | Out-Null

$manifest = @{
    name             = $HostName
    description      = "SlideNavigator AI — PowerPoint Native Messaging Host"
    path             = $HostExeAbsolute
    type             = "stdio"
    allowed_origins  = @(
        # Replace with your actual extension ID after publishing to Edge Add-ons.
        # For local development with an unpacked extension, find the ID at
        # edge://extensions/ and add it here, then re-run this script.
        "chrome-extension://YOUR_EXTENSION_ID_HERE/"
    )
} | ConvertTo-Json -Depth 3

$manifest | Set-Content -Path $ManifestPath -Encoding UTF8
Write-Host "Manifest written to: $ManifestPath"

# ── Register in Windows Registry (HKCU — no admin required) ──────────────────
#  Edge Native Messaging key path:
#    HKCU\Software\Microsoft\Edge\NativeMessagingHosts\<host-name>
#  Chrome Native Messaging key path:
#    HKCU\Software\Google\Chrome\NativeMessagingHosts\<host-name>

$edgeKey   = "HKCU:\Software\Microsoft\Edge\NativeMessagingHosts\$HostName"
$chromeKey = "HKCU:\Software\Google\Chrome\NativeMessagingHosts\$HostName"

foreach ($regKey in @($edgeKey, $chromeKey)) {
    if (-not (Test-Path $regKey)) {
        New-Item -Path $regKey -Force | Out-Null
    }
    Set-ItemProperty -Path $regKey -Name "(Default)" -Value $ManifestPath
    Write-Host "Registry entry written: $regKey"
}

Write-Host ""
Write-Host "Registration complete."
Write-Host "Host name : $HostName"
Write-Host "Executable: $HostExeAbsolute"
Write-Host "Manifest  : $ManifestPath"
Write-Host ""
Write-Host "NEXT STEP: Update allowed_origins in the manifest with your Edge"
Write-Host "           extension ID, then re-run this script."
