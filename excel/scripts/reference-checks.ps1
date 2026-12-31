# Included only by excel-smoke.ps1 -IncludeReferences, inside its fresh,
# exclusive, disposable Excel instance. No macros or changes to user files.
function Invoke-ReferenceCheck([object[]]$Selections, [switch]$Locate) {
    $command = if ($Locate) { '--locate-reference' } else { '--check-references' }
    $reader = Start-ExcelBridge ($command + ' ' + [string]($hwnd -band 4294967295L))
    try {
        $request = ConvertTo-Json -InputObject @{selections=$Selections} -Compress -Depth 18
        $bytes = $utf8.GetBytes($request + [char]10)
        $stream = $reader.StandardInput.BaseStream
        $stream.Write($bytes, 0, $bytes.Length)
        $stream.Flush()
        $reader.StandardInput.Close()
        $packet = Read-BridgeJson $reader ($TimeoutSeconds * 1000) $command
        Assert-Smoke ($packet.results.Count -eq $Selections.Count) 'Missing reference result'
        return $packet
    } finally { Stop-ExcelBridge $reader }
}

function Test-MixedReferences {
    $root = [IO.Path]::Combine([IO.Path]::GetTempPath(), 'Sidecar refs '+[guid]::NewGuid().ToString('N'))
    $turn = (New-Item -ItemType Directory -Path (Join-Path $root '1')).FullName
    $r1 = $r2 = $union = $style = $src = $null
    try {
        [void]$reportSheet.Activate()
        $style = $objects.Item('NetChart')
        [void]$style.Activate()
        $template = (Invoke-ExcelTool 'get_active_context').selection
        [void]$frame.Activate()
        $destination = (Invoke-ExcelTool 'get_active_context').selection
        $series = $destination.object.series[0]
        $null = Invoke-ExcelTool 'worksheet_view' @{sheet='Report';action='goto';cell='A2'}
        $pivot = (Invoke-ExcelTool 'get_active_context').selection
        Assert-Smoke ($pivot.object.kind -eq 'pivotTable') 'Expected a pivot selection'

        [void]$sheet.Activate()
        $r1 = $sheet.Range('B2:B3')
        $r2 = $sheet.Range('D2:D3')
        $union = $excel.Union($r1,$r2)
        [void]$union.Select()
        $multi = (Invoke-ExcelTool 'get_active_context').selection
        Assert-Smoke ($multi.areas.Count -eq 2 -and $multi.areas[0].address -eq 'B2:B3' -and
            $multi.areas[1].address -eq 'D2:D3') 'Discontiguous ranges must be independently addressable'
        Assert-Smoke ($multi.areas[0].preview[0][0] -eq '12000') 'Wrong individual area preview'
        $all = @($multi.areas[0],$multi.areas[1],$pivot,$template,$destination)
        $status = Invoke-ReferenceCheck -Selections $all
        Assert-Smoke (@($status.results | Where-Object { $_.state -ne 'valid' }).Count -eq 0) 'A valid reference was not resolved'
        Assert-Smoke ($status.results[0].selection.preview[0][0] -eq '12000' -and
            $status.results[2].selection.object.id -eq $pivot.object.id -and
            $status.results[3].selection.object.id -eq $template.object.id -and
            $status.results[4].selection.object.id -eq $destination.object.id -and
            $status.results[4].selection.object.series[0].formula -eq $series.formula) 'Reference refresh lost live values or object bindings'
        $located = Invoke-ReferenceCheck -Selections @($destination) -Locate
        $seen = (Invoke-ExcelTool 'get_active_context').selection
        Assert-Smoke ($located.results[0].state -eq 'valid' -and $seen.object.id -eq $destination.object.id) 'Did not locate the original chart'
        [void]$sheet.Activate()
        [void]$r1.Select()
        $roles = @('source','source','source','style','target')
        $refs = @(for ($i=0; $i -lt $all.Count; $i++) {
            @{selection=$all[$i];role=$roles[$i];alias=''}
        })
        $payload = @{bindingId=$multi.bindingId;mode='auto';references=$refs;workbookId=$multi.workbookId}
        [IO.File]::WriteAllText((Join-Path $root 'current.txt'),'1',$utf8)
        [IO.File]::WriteAllText((Join-Path $turn 'sidecar-request.json'),(ConvertTo-Json $payload -Compress -Depth 18),$utf8)
        # A new MCP subprocess is intentional. The existing Excel window,
        # workbook, chart objects and selections stay in this controller.
        $mcp = Start-ExcelBridge '--mcp' -TurnRoot $root
        try {
            $null = Invoke-BridgeRequest 'initialize' @{
                protocolVersion='2025-06-18';capabilities=@{};clientInfo=@{name='reference-smoke';version='1'}
            }
            Send-BridgeMessage @{ jsonrpc='2.0';method='notifications/initialized' }
            $denied = Invoke-BridgeRequest 'tools/call' @{ name='get_active_context';arguments=@{} }
            Assert-Smoke ($denied.isError -and $denied.content[0].text.Contains('plan_task')) 'Required planning was skipped'
            $plan = Invoke-ExcelTool 'plan_task' @{mode='advanced';reason='Check bindings and update one chart.'
                dependencies=@('source','style','target','readback');roles=$roles;write_targets=@()}
            Assert-Smoke ($plan.mode -eq 'advanced') 'Advanced plan not accepted'
            $pinned = Invoke-ExcelTool 'get_active_context'
            Assert-Smoke ($pinned.references.Count -eq $all.Count -and
                !($pinned.PSObject.Properties.Name -contains 'selection')) 'Active selection leaked into pinned context'
            $protected = Invoke-BridgeRequest 'tools/call' @{ name='modify_chart';arguments=@{
                sheet='Report';chart_name='NetChart';title='Must never be written'
            } }
            Assert-Smoke ($protected.isError -and !(Test-Path -LiteralPath (Join-Path $turn 'before.xlsx'))) 'Style write must be blocked before snapshot'
            $changed = Invoke-ExcelTool 'modify_chart' @{sheet='Report';chart_name='SalesChart';title='Verified target'}
            $unchanged = Invoke-ExcelTool 'describe_chart' @{sheet='Report';chart_name='NetChart'}
            Assert-Smoke ($changed.chart.title -eq 'Verified target' -and $unchanged.chart.title -eq 'Net' -and
                $changed.chart.series[0].formula -eq $series.formula -and $changed.chart.series[0].points -eq $series.points -and
                (Test-Path -LiteralPath (Join-Path $turn 'snapshot.id'))) 'Target, source or snapshot mismatch'
            $src = $sheet.Range('B2')
            Assert-Smoke ($src.Value2 -eq 12000) 'Protected source changed'
            $style.Name = 'RenamedNetChart'
            try {
                $after = Invoke-ReferenceCheck -Selections $all
                Assert-Smoke ($after.results[3].state -eq 'invalid' -and @($after.results | Where-Object {
                    $_.state -ne 'valid'
                }).Count -eq 1) 'Wrong set of invalidated references'
                $blocked = Invoke-BridgeRequest 'tools/call' @{name='modify_chart';arguments=@{
                    sheet='Report';chart_name='SalesChart';title='Must not reach Excel'
                }}
                Assert-Smoke ($blocked.isError) 'Write allowed despite stale reference'
            } finally { $style.Name = 'NetChart' }
            $again = Invoke-ExcelTool 'describe_chart' @{sheet='Report';chart_name='SalesChart'}
            Assert-Smoke ($again.chart.title -eq 'Verified target') 'Unexpected fallback to a different object'
            Write-Host 'PASS identity, multi-area capture, locate, plan, protected sources, exact target, snapshot, stale reference'
        } finally { Stop-ExcelBridge $mcp }
    } finally {
        foreach($item in @($src,$union,$r2,$r1,$style)) { Release-ExcelObject $item }
        if (Test-Path -LiteralPath $root) { Remove-Item -LiteralPath $root -Force -Recurse }
    }
}
