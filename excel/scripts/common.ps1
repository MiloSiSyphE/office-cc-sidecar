Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$WindowsHost = $env:OS -eq 'Windows_NT'
$Target = 'x86_64-pc-windows-msvc'
$NpmExe = if ($WindowsHost) { 'npm.cmd' } else { 'npm' }
$Root = Split-Path -Parent $PSScriptRoot
$Published = Join-Path $Root 'bridge-win/bin/Release/net8.0/win-x64/publish/ExcelComBridge.exe'
$Sidecar = Join-Path $Root "src-tauri/binaries/excel-com-bridge-$Target.exe"
$AppRelease = Join-Path $Root "src-tauri/target/$Target/release"

function Invoke-Checked([string]$Program, [string[]]$Arguments) {
    & $Program @Arguments
    if ($LASTEXITCODE -ne 0) { throw "$Program failed with exit code $LASTEXITCODE" }
}

function Initialize-Sidecar([switch]$CleanInstall) {
    foreach ($tool in @('node', $NpmExe, 'dotnet', 'cargo', 'rustc')) {
        if (-not (Get-Command $tool -ErrorAction SilentlyContinue)) {
            throw "Missing tool: $tool. See README.md for the required Windows toolchain."
        }
    }
    if ($WindowsHost -and (Get-Command rustup -ErrorAction SilentlyContinue)) {
        $installed = & rustup target list --installed
        if ($installed -notcontains $Target) { Invoke-Checked rustup @('target','add',$Target) }
    }
    if ($CleanInstall -or -not (Test-Path -LiteralPath 'node_modules/@tauri-apps/cli/tauri.js')) {
        Invoke-Checked $NpmExe @('ci','--no-audit','--no-fund')
    }
    Invoke-Checked dotnet @('publish','bridge-win/ExcelComBridge.csproj','-c','Release','-r','win-x64',
        '--self-contained','true','-p:PublishSingleFile=true','-p:IncludeNativeLibrariesForSelfExtract=true',
        '-p:PublishTrimmed=false','--nologo')
    if (-not (Test-Path -LiteralPath $Published -PathType Leaf)) { throw "Bridge missing: $Published" }
    New-Item -ItemType Directory -Force -Path 'src-tauri/binaries','src-tauri/resources' | Out-Null
    Copy-Item -Force -LiteralPath $Published -Destination $Sidecar
    Copy-Item -Force -LiteralPath 'AGENT_WORKFLOW_SPEC.md' -Destination 'src-tauri/resources/AGENT_WORKFLOW_SPEC.md'
    if ((Get-FileHash -LiteralPath $Published).Hash -ne (Get-FileHash -LiteralPath $Sidecar).Hash) {
        throw 'Bridge copy failed verification'
    }
    if ($WindowsHost) {
        Invoke-Checked node @('bridge-win/smoke.mjs',$Sidecar)
    } else {
        Write-Host 'Cross-build: exercising the protocol on the host CLR. Windows COM requires desktop validation.'
        Invoke-Checked dotnet @('build','bridge-win/ExcelComBridge.csproj','-c','Release','--nologo')
        Invoke-Checked node @('bridge-win/smoke.mjs','bridge-win/bin/Release/net8.0/ExcelComBridge.dll')
    }
}
