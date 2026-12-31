$ErrorActionPreference = 'Stop'
Set-Location -LiteralPath $PSScriptRoot
dotnet publish bridge-win -c Debug -r win-x64 --self-contained false -o bridge-win/publish
if ($LASTEXITCODE -ne 0) { throw 'dotnet publish failed' }
$env:POWERPOINT_LIVE_BRIDGE = (Resolve-Path 'bridge-win/publish/PowerPointComBridge.exe').Path
Push-Location src-tauri
try {
    cargo run --locked
    if ($LASTEXITCODE -ne 0) { throw 'cargo run failed' }
} finally { Pop-Location }
