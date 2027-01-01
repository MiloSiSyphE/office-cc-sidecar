# Shared by the Windows integration tests. Keep the binding's stdin open for
# as long as any of its clients can reach Excel.
function Set-SmokeHiddenSpan($Tab,[string]$Address,[bool]$Hidden) {
    if ($Address -match '^([1-9]\d*):([1-9]\d*)$') {
        $cells="A$($Matches[1]):A$($Matches[2])"
        $axis='EntireRow'
    } elseif ($Address -match '^([A-Z]+):([A-Z]+)$') {
        $cells="$($Matches[1])1:$($Matches[2])1"
        $axis='EntireColumn'
    } else { throw 'Expected a whole row or column span.' }
    $range=$span=$null
    try {
        $range=$Tab.Range($cells)
        $span=$range.$axis
        $flags=[Reflection.BindingFlags]'SetProperty, Public, Instance'
        $null=$span.GetType().InvokeMember('Hidden',$flags,$null,$span,[object[]]@($Hidden))
    } finally {
        foreach ($item in @($span,$range)) {
            if ($null -ne $item -and [Runtime.InteropServices.Marshal]::IsComObject($item)) {
                [void][Runtime.InteropServices.Marshal]::ReleaseComObject($item)
            }
        }
    }
}
function Start-BindingProcess([string]$Exe,[string]$Arguments,[string]$BindingId='',[string]$Pin='') {
    $info=[Diagnostics.ProcessStartInfo]::new($Exe,$Arguments)
    $info.UseShellExecute=$false
    $info.CreateNoWindow=$true
    $info.RedirectStandardInput=$true
    $info.RedirectStandardOutput=$true
    $info.StandardOutputEncoding=[Text.UTF8Encoding]::new($false)
    foreach ($key in @($info.EnvironmentVariables.Keys)) {
        if ($key -like 'EXCEL_SIDECAR_*') { $info.EnvironmentVariables.Remove($key) }
    }
    if ($BindingId) { $info.EnvironmentVariables['EXCEL_SIDECAR_BINDING_ID']=$BindingId }
    if ($Pin) { $info.EnvironmentVariables['EXCEL_SIDECAR_HWND_FILE']=$Pin }
    if ($Arguments -eq '--watch') { $info.EnvironmentVariables['EXCEL_SIDECAR_WATCH_PIPE']='1' }
    return [Diagnostics.Process]::Start($info)
}
function Read-BindingPacket($Child,[int]$Timeout=60000) {
    do {
        $line=$Child.StandardOutput.ReadLineAsync()
        if (!$line.Wait($Timeout)) {throw 'Binding test timed out waiting for a JSON packet.'}
        $content=$line.GetAwaiter().GetResult()
        if (!$content) {throw 'The binding process exited unexpectedly.'}
        $packet=$content | ConvertFrom-Json
        if ($packet.PSObject.Properties['error']) {throw "Bridge error: $($packet.error)"}
    } while ($packet.PSObject.Properties['progress'])
    return $packet
}
function Stop-BindingProcess($Child) {
    if ($null -eq $Child) {return}
    try {
        if (!$Child.HasExited) {
            $Child.StandardInput.Close()
            if (!$Child.WaitForExit(7000)) { $Child.Kill(); throw 'The binding process ignored stdin EOF.' }
        }
        if ($Child.ExitCode -ne 0) {throw "Unexpected bridge exit code $($Child.ExitCode)."}
    } finally { $Child.Dispose() }
}
function Start-SmokeBinding([string]$Exe,[long]$Handle,[uint32]$ExcelProcess,[string]$BookName) {
    $child=Start-BindingProcess $Exe ('--anchor ' + [string]($Handle -band 4294967295L))
    try {
        $packet=Read-BindingPacket $child
        if ($packet.event -ne 'anchored' -or $packet.bindingId -cnotmatch '^[a-f0-9]{32}$' -or
            $packet.workbookId -notmatch '^[a-f0-9]{64}$' -or $packet.excelPid -ne $ExcelProcess -or
            $packet.name -ne $BookName -or [long]$packet.targetHwnd -ne ($Handle -band 4294967295L)) {
            throw 'Binding reported an incorrect identity.'
        }
        return [pscustomobject]@{ process=$child; report=$packet }
    } catch {
        Stop-BindingProcess $child
        throw
    }
}
