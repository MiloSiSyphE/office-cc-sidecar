#requires -Version 5.1
# Run on an interactive Windows desktop with desktop Excel. Do not interact
# with the two new Excel processes until this smoke test completes.
# powershell -NoProfile -STA -File .\scripts\anchor-smoke.ps1 -Bridge .\bin\ExcelComBridge.exe
[CmdletBinding()]
param([string]$Bridge=(Join-Path $PSScriptRoot '..\artifacts\ExcelComBridge.exe'))
Set-StrictMode -Version Latest
$ErrorActionPreference='Stop'
if ($env:OS -ne 'Windows_NT' -or [Threading.Thread]::CurrentThread.GetApartmentState() -ne 'STA') {
    throw 'Requires Windows desktop Excel and PowerShell -STA.'
}
. (Join-Path $PSScriptRoot 'anchor-helpers.ps1')
$Bridge=(Resolve-Path -LiteralPath $Bridge).ProviderPath
if (!('AnchorSmoke' -as [type])) {
    Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
public static class AnchorSmoke {
    [DllImport("user32.dll")]
    public static extern uint GetWindowThreadProcessId(IntPtr hwnd, out uint pid);
}
'@
}
function Assert-Anchor([bool]$Condition,[string]$Label) {
    if (!$Condition) { throw $Label }
}
function Release-AnchorCom($Value) {
    if ($null -ne $Value -and [Runtime.InteropServices.Marshal]::IsComObject($Value)) {
        [void][Runtime.InteropServices.Marshal]::ReleaseComObject($Value)
    }
}
function New-TestApplication {
    $previous=@(Get-Process -Name EXCEL -ErrorAction SilentlyContinue | ForEach-Object {$_.Id})
    $application=New-Object -ComObject Excel.Application
    [uint32]$processId=0
    [void][AnchorSmoke]::GetWindowThreadProcessId([IntPtr]([int64]$application.Hwnd),[ref]$processId)
    if (!$processId -or $previous -contains $processId -or $application.Workbooks.Count) {
        Release-AnchorCom $application
        throw 'Expected an isolated and empty Excel process. Refusing to use an existing one.'
    }
    $application.Visible=$true
    return [pscustomobject]@{ app=$application; processId=$processId; books=$application.Workbooks }
}
function New-TestBook($Instance,[string]$File,[string]$Marker) {
    $book=$Instance.books.Add(-4167)
    $sheet=$book.Worksheets.Item(1)
    $sheet.Name='Raw'
    $cell=$sheet.Range('A1')
    $cell.Value2=$Marker
    [void]$cell.Select()
    [void]$book.SaveAs($File,51)
    $window=$book.Windows.Item(1)
    $handle=[int64]$window.Hwnd -band 4294967295L
    Release-AnchorCom $window
    return [pscustomobject]@{ book=$book; sheet=$sheet; cell=$cell; handle=$handle; file=$File }
}
function Close-TestBook($Item) {
    if ($null -eq $Item) { return }
    [void]$Item.book.Close($false)
    Release-AnchorCom $Item.cell
    Release-AnchorCom $Item.sheet
    Release-AnchorCom $Item.book
}
function Send-AnchorPacket($Child,[hashtable]$Packet) {
    $json=ConvertTo-Json -InputObject $Packet -Depth 12 -Compress
    $bytes=[Text.Encoding]::UTF8.GetBytes($json+[char]10)
    $stream=$Child.StandardInput.BaseStream
    $stream.Write($bytes,0,$bytes.Length)
    $stream.Flush()
}
function Start-TestMcp([string]$Id,[string]$Pin='') {
    $client=Start-BindingProcess $Bridge '--mcp' $Id $Pin
    try {
        Send-AnchorPacket $client @{jsonrpc='2.0';id=0;method='initialize';params=@{
            protocolVersion='2025-06-18';capabilities=@{};clientInfo=@{name='anchor-smoke';version='1'}
        }}
        $null=Read-BindingPacket $client
        Send-AnchorPacket $client @{jsonrpc='2.0';method='notifications/initialized'}
        return $client
    } catch { Stop-BindingProcess $client; throw }
}
function Invoke-TestTool($Client,[string]$Name,[hashtable]$Params=@{},[switch]$ExpectRejection) {
    $script:seq++
    Send-AnchorPacket $Client @{jsonrpc='2.0';id=$script:seq;method='tools/call';params=@{name=$Name;arguments=$Params}}
    $reply=Read-BindingPacket $Client
    Assert-Anchor ($reply.id -eq $script:seq) 'Unexpected MCP response ID.'
    if ($ExpectRejection) {
        Assert-Anchor $reply.result.isError "An invalid binding was accepted by $Name."
        return
    }
    if ($reply.result.isError) { throw "$Name failed. $($reply.result.content[0].text)" }
    return ($reply.result.content[0].text | ConvertFrom-Json)
}
$script:seq=0
$root=Join-Path ([IO.Path]::GetTempPath()) ('SidecarAnchor-'+[Guid]::NewGuid().ToString('N'))
$null=New-Item -ItemType Directory -Path $root
$other=New-Item -ItemType Directory -Path (Join-Path $root 'other')
$one=$two=$a=$b=$twin=$reopened=$anchor=$fresh=$mcp=$watch=$null
try {
    $one=New-TestApplication
    $a=New-TestBook $one (Join-Path $root 'A.xlsx') 'first'
    $b=New-TestBook $one (Join-Path $root 'B.xlsx') 'second'
    $two=New-TestApplication
    $twin=New-TestBook $two (Join-Path $other.FullName 'A.xlsx') 'twin'
    $discovery=Start-BindingProcess $Bridge '--list-workbooks'
    try {
        $list=Read-BindingPacket $discovery
        foreach ($item in @($a,$b,$twin)) {
            $exact=@($list.workbooks | Where-Object {$_.path -eq $item.file -and [long]$_.targetHwnd -eq $item.handle})
            Assert-Anchor ($exact.Count -eq 1) 'Chooser lost a distinct workbook.'
        }
    } finally { Stop-BindingProcess $discovery }
    $anchor=Start-SmokeBinding $Bridge $a.handle $one.processId 'A.xlsx'
    $id=$anchor.report.bindingId
    Assert-Anchor ($anchor.report.path -eq $a.file) 'Name collision during anchor acquisition.'
    [void]$b.book.Activate()
    [void]$b.sheet.Range('D5').Select()
    $watch=Start-BindingProcess $Bridge '--watch' $id
    $preview=Read-BindingPacket $watch
    Assert-Anchor ($preview.event -eq 'selection_changed' -and $preview.bindingId -eq $id -and
        $preview.workbookId -eq $anchor.report.workbookId -and $preview.address -eq 'A1' -and
        $preview.preview[0][0] -eq 'first') 'The watcher read a different workbook.'
    $mcp=Start-TestMcp $id
    $ctx=Invoke-TestTool $mcp 'get_active_context'
    Assert-Anchor ($ctx.selection.bindingId -eq $id -and $ctx.selection.preview[0][0] -eq 'first') 'MCP lost the binding.'
    $read=Invoke-TestTool $mcp 'read_range' @{sheet='Raw';range='A1'}
    Assert-Anchor ($read.values[0][0] -eq 'first') 'Read returned B or the same-name twin.'
    $null=Invoke-TestTool $mcp 'write_range' @{sheet='Raw';start_cell='A1';values=,@('changed')}
    Assert-Anchor ($a.cell.Value2 -eq 'changed' -and $b.cell.Value2 -eq 'second' -and
        $twin.cell.Value2 -eq 'twin') 'Only the pinned workbook may change.'
    $retry=Start-BindingProcess $Bridge ('--retry-diagnosis '+$a.handle) $id
    try {
        Send-AnchorPacket $retry @{path=$a.file;excelPid=$one.processId}
        $report=Read-BindingPacket $retry
        Assert-Anchor ($report.path -eq $a.file -and $report.sheets -eq 1) 'Retry switched workbooks.'
    } finally { Stop-BindingProcess $retry }
    $save=Start-BindingProcess $Bridge ('--checkpoint "'+(Join-Path $root 'proof')+'"') $id
    try {
        $saved=Read-BindingPacket $save
        $copy=$one.books.Open($saved.path,0,$true)
        try { Assert-Anchor ($copy.Worksheets.Item(1).Range('A1').Value2 -eq 'changed') 'Saved the wrong workbook.' }
        finally { [void]$copy.Close($false); Release-AnchorCom $copy }
    } finally { Stop-BindingProcess $save }
    $pin=Join-Path $root 'wrong.txt'
    [IO.File]::WriteAllText($pin,[string]$b.handle)
    foreach ($key in @('',$id)) {
        $bad=Start-TestMcp $key $pin
        try { Invoke-TestTool $bad 'get_active_context' -ExpectRejection }
        finally { Stop-BindingProcess $bad }
    }
    Write-Host 'PASS A in the background, same-process B active, same-name A in another process, mismatched pins rejected.'
    Stop-BindingProcess $watch
    $watch=$null
    $original=$a.file
    Close-TestBook $a
    $a=$null
    $reopened=$one.books.Open($original,0,$false)
    $lost=Read-BindingPacket $anchor.process 15000
    Assert-Anchor ($lost.event -eq 'anchor_lost' -and $lost.bindingId -eq $id) 'Closing A did not invalidate the binding.'
    $fresh=Start-SmokeBinding $Bridge $b.handle $one.processId 'B.xlsx'
    Assert-Anchor ($fresh.report.bindingId -ne $id) 'New binding reused a stale ID.'
    Invoke-TestTool $mcp 'write_range' @{sheet='Raw';start_cell='A1';values=,@('late')} -ExpectRejection
    Assert-Anchor ($reopened.Worksheets.Item(1).Range('A1').Value2 -eq 'first' -and
        $b.cell.Value2 -eq 'second' -and $twin.cell.Value2 -eq 'twin') 'Stale request escaped into a replacement workbook.'
    [void]$b.book.SaveAs((Join-Path $root 'renamed.xlsx'),51)
    $lost=Read-BindingPacket $fresh.process 15000
    Assert-Anchor ($lost.event -eq 'anchor_lost') 'Save As did not invalidate the new binding.'
    Write-Host 'PASS close and reopen, late requests and Save As invalidation.'
} finally {
    foreach ($child in @($watch,$mcp)) { try { Stop-BindingProcess $child } catch { Write-Warning $_ } }
    foreach ($owner in @($anchor,$fresh)) {
        if ($owner) { try { Stop-BindingProcess $owner.process } catch { Write-Warning $_ } }
    }
    if ($reopened) { [void]$reopened.Close($false); Release-AnchorCom $reopened }
    foreach ($item in @($a,$b,$twin)) { Close-TestBook $item }
    foreach ($instance in @($one,$two)) {
        if ($instance) {
            if (!$instance.books.Count) { [void]$instance.app.Quit() }
            Release-AnchorCom $instance.books
            Release-AnchorCom $instance.app
        }
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
    [IO.Directory]::Delete($root,$true)
}
