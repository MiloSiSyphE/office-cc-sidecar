# Windows PowerShell 5.1. The fixed driver receives one UTF-8 JSON document.
$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'
# Avoid changing the console code page. The Windows host launches us without a window.
$utf8 = [Text.UTF8Encoding]::new($false)
$stdinReader = [IO.StreamReader]::new([Console]::OpenStandardInput(), $utf8)
$stdoutWriter = [IO.StreamWriter]::new([Console]::OpenStandardOutput(), $utf8)
$stderrWriter = [IO.StreamWriter]::new([Console]::OpenStandardError(), $utf8)
$stdoutWriter.AutoFlush = $true
$stderrWriter.AutoFlush = $true
try {
    $payload = ConvertFrom-Json -InputObject ($stdinReader.ReadToEnd())
    $block = [ScriptBlock]::Create([string]$payload.script)
    $ppt = [Runtime.InteropServices.Marshal]::GetActiveObject('PowerPoint.Application')
    $deck = $ppt.ActivePresentation
    function Assert-WorkingCopy {
        if (!$deck -or [int]$deck.ReadOnly -ne 0 -or
            ![string]::Equals([string]$deck.FullName, [string]$payload.path, [StringComparison]::OrdinalIgnoreCase) -or
            ![string]::Equals([string]$ppt.ActivePresentation.FullName, [string]$payload.path, [StringComparison]::OrdinalIgnoreCase)) {
            throw 'Active presentation is not the writable working copy.'
        }
    }
    Assert-WorkingCopy
    $cache = @{}
    function Get-Target($item) {
        $page = [int]$item.slideId
        if ($page -le 0) { throw 'Missing slideId' }
        if (!$cache.ContainsKey($page)) {
            $s = $deck.Slides.FindBySlideID($page)
            if (!$s -or [int]$s.SlideID -ne $page) { throw ('Unknown slide ID ' + $page) }
            $cache[$page] = @{ Slide = $s; Map = $null }
        }
        $entry = $cache[$page]
        if ($item.ids.Count -and $null -eq $entry.Map) {
            $entry.Map = @{}
            $all = $entry.Slide.Shapes
            $count = [int]$all.Count
            for ($i=1; $i -le $count; $i++) {
                $obj = $all.Item($i)
                $entry.Map[[int]$obj.Id] = $obj
            }
        }
        $picked = [Collections.Generic.List[object]]::new()
        foreach ($key in $item.ids) {
            $obj = $entry.Map[[int]$key]
            if ($null -eq $obj) { throw ('Unknown shape ID ' + $key + ' on slide ID ' + $page) }
            $picked.Add($obj)
        }
        [pscustomobject]@{ Slide = $entry.Slide; Shapes = $picked.ToArray() }
    }
    $target = Get-Target $payload.target
    $refs = @{}
    foreach ($item in $payload.refs) { $refs[[int]$item.refNo] = Get-Target $item }
    $rows = $payload.rows
    $slide = $target.Slide
    $shapes = $target.Shapes
    Assert-WorkingCopy
    $values = @(& $block | ForEach-Object {
        if ($null -ne $_ -and [Runtime.InteropServices.Marshal]::IsComObject($_)) {
            throw 'Return plain values only, not Office COM objects.'
        }
        $_
    })
    Assert-WorkingCopy
    $report = ConvertTo-Json -InputObject @{ output = $values } -Depth 6 -Compress
    $stdoutWriter.WriteLine($report)
} catch {
    $stderrWriter.WriteLine(('PowerShell COM: ' + $_.Exception.Message))
    exit 1
}
