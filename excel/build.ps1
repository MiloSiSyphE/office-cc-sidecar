[CmdletBinding()]
param([switch]$ReuseNodeModules, [switch]$PortableOnly)
. (Join-Path $PSScriptRoot 'scripts/common.ps1')
. (Join-Path $PSScriptRoot 'scripts/package-portable.ps1')
Push-Location -LiteralPath $Root
$PriorCargoTarget = $env:CARGO_TARGET_DIR
try {
    $env:CARGO_TARGET_DIR = Join-Path $Root 'src-tauri/target'
    Initialize-Sidecar -CleanInstall:(-not $ReuseNodeModules)
    Invoke-Checked $NpmExe @('test')
    Invoke-Checked dotnet @('run','--project','bridge-win/checks/BridgeChecks.csproj','-c','Release')
    if ($WindowsHost) {
        Invoke-Checked cargo @('test','--workspace','--lib','--manifest-path','src-tauri/Cargo.toml','--target',$Target,'--locked')
    }
    $tauriArgs = @('run','tauri','--','build','--ci','--target',$Target)
    if ($PortableOnly) { $tauriArgs += '--no-bundle' }
    Invoke-Checked $NpmExe ($tauriArgs + @('--','--locked'))
    $artifacts = New-Item -ItemType Directory -Force -Path 'artifacts'
    $version = (Get-Content -Raw -LiteralPath 'src-tauri/tauri.conf.json' | ConvertFrom-Json).version
    $portable = New-PortableBundle -Version $version -OutputDirectory $artifacts.FullName
    Copy-Item -Force -LiteralPath $Published -Destination $artifacts.FullName
    $outputs = @($portable,(Join-Path $artifacts.FullName 'ExcelComBridge.exe'))
    if (-not $PortableOnly) {
        $installer = Join-Path $AppRelease "bundle/nsis/Excel CC Sidecar_$($version)_x64-setup.exe"
        if (-not (Test-Path -LiteralPath $installer) -or (Get-Item -LiteralPath $installer).Length -lt (Get-Item -LiteralPath $Sidecar).Length / 2) {
            throw "Missing or incomplete NSIS installer at $installer"
        }
        $setup = Join-Path $artifacts.FullName "Excel-CC-Sidecar-v$version-Windows-x64-setup.exe"
        Copy-Item -Force -LiteralPath $installer -Destination $setup
        $outputs += $setup
    }
    Get-FileHash -Algorithm SHA256 -LiteralPath $outputs | Format-List Path,Hash
} finally {
    $env:CARGO_TARGET_DIR = $PriorCargoTarget
    Pop-Location
}
