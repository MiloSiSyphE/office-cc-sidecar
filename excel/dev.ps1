[CmdletBinding()]
param()
. (Join-Path $PSScriptRoot 'scripts/common.ps1')
if (-not $WindowsHost) { throw 'Hot reload requires a Windows desktop.' }
Push-Location -LiteralPath $Root
try {
    Initialize-Sidecar
    Invoke-Checked $NpmExe @('run','tauri','--','dev','--target',$Target)
} finally {
    Pop-Location
}
