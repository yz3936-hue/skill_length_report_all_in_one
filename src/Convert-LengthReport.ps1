# LengthReport v0.22 - offline HTML conversion verification; Windows PowerShell 5.1.
# Does not control Allegro, run Analyze, or expand Constraint Manager rows.
[CmdletBinding()]
param([string]$InputFolder = (Join-Path $PSScriptRoot 'input'),
      [string]$OutputFolder = (Join-Path $PSScriptRoot 'output'),
      [string]$ExpectedBoardName, [string]$OutputName, [switch]$RequireAll, [int]$ExpectedCount = 0, [switch]$RequireAnalysisResults,
      [string]$RoutingJobDirectory)
$ErrorActionPreference = 'Stop'
Set-StrictMode -Version 2
$temporary = $null; $exitCode = 0
$messages = New-Object 'System.Collections.Generic.List[string]'
function Log([string]$Message) {
    Write-Host $Message; $messages.Add($Message)
    $stage=$null
    if ($Message -match '^\[(\d+)/(\d+)\] Reading (.+)\.\.\.$') { $stage="正在讀取 HTML：第 $($Matches[1]) / $($Matches[2]) 頁`r`n$($Matches[3])" }
    elseif ($Message -eq 'Writing Excel workbook...') { $stage='正在寫入 Excel，請稍候。' }
    elseif ($Message -like 'Checking XLSX XML*') { $stage='Excel 已寫入，正在逐格驗證數值、顏色與縮排。' }
    elseif ($Message -like 'Full verification completed*') { $stage='逐格驗證已完成，正在準備存放 Excel。' }
    elseif ($Message -like 'Saved:*') { $stage='轉檔已完成，正在等待最終存放結果。' }
    elseif ($Message -like 'FAILED:*') { $stage=$Message }
    if ($stage) {
        try { [IO.File]::WriteAllText((Join-Path $OutputFolder 'progress.stage'),$stage,[Text.Encoding]::UTF8) }
        catch { } # Progress reporting must never change export success/failure.
    }
}
function Clean([string]$Text) { return ([regex]::Replace($Text, '\s+', ' ')).Trim() }
function Visible-CellText($Cell) {
    # Strip only HTML elements explicitly marked as hidden hierarchy prefixes.
    # Keep real hyphens, negative values and pin-pair delimiters untouched.
    $visible=$Cell.CloneNode($true)
    $hidden=@($visible.SelectNodes('.//*[contains(concat(" ",normalize-space(@class)," ")," hiddenPrefix ")]'))
    foreach ($node in $hidden) { [void]$node.ParentNode.RemoveChild($node) }
    return Clean $visible.InnerText
}
function Html-Color([string]$Value, [string]$Fallback) {
    $v=$Value.Trim().ToLowerInvariant()
    if (!$v -or $v -eq 'transparent') { return $Fallback }
    $named=@{white='FFFFFF';black='000000';red='FF0000';green='008000';blue='0000FF';yellow='FFFF00';gray='808080';grey='808080';cyan='00FFFF';magenta='FF00FF'}
    if ($named.ContainsKey($v)) { return 'FF'+$named[$v] }
    if ($v -match '^#([0-9a-f]{6})$') { return 'FF'+$Matches[1].ToUpperInvariant() }
    if ($v -match '^#([0-9a-f])([0-9a-f])([0-9a-f])$') { return ('FF'+$Matches[1]+$Matches[1]+$Matches[2]+$Matches[2]+$Matches[3]+$Matches[3]).ToUpperInvariant() }
    throw "Unsupported HTML color: $Value"
}
function Cell-Colors($Cell,[string]$DefaultFill) {
    # Cache immutable source styles. Only names have hierarchy prefix elements.
    $indent=0
    if ($Cell.FirstChild -is [Xml.XmlElement]) {
        foreach ($node in $Cell.ChildNodes) {
            if ($node -is [Xml.XmlElement] -and $node.GetAttribute('class') -match '(^|\s)hiddenPrefix(\s|$)') {
                $indent += [regex]::Matches($node.InnerText,'-{5}').Count
            }
        }
    }
    if ($indent -gt 250) { throw 'Unsupported CM hierarchy depth.' }
    $css=$Cell.GetAttribute('style');$bg=$Cell.GetAttribute('bgcolor')
    $key="$DefaultFill|$bg|$css|$indent"
    if ($script:sourceColorCache.ContainsKey($key)) { return $script:sourceColorCache[$key] }
    $fill=Html-Color $bg $DefaultFill
    $font='FF172B3A'
    foreach ($rule in $css.Split(';')) {
        # PowerShell operator works on Windows PowerShell 5.1 / .NET Framework.
        # String.Split(string[], int) exists only on newer .NET runtimes.
        $pair=$rule -split ':', 2
        if ($pair.Count -ne 2) { continue }
        switch ($pair[0].Trim().ToLowerInvariant()) {
            'background-color' { $fill=Html-Color $pair[1] $fill }
            'color' { $font=Html-Color $pair[1] $font }
        }
    }
    $result=[pscustomobject]@{Fill=$fill;Font=$font;PrefixLength=0;Indent=$indent}
    $script:sourceColorCache[$key]=$result
    return $result
}
function Read-Report([string]$Path) {
    $text = [IO.File]::ReadAllText($Path)
    $titleMatch = [regex]::Match($text, 'Worksheet Name\s*:\s*([^<]+)')
    $tableMatch = [regex]::Match($text, '(?s)<table\b.*?</table>')
    if (!$titleMatch.Success -or !$tableMatch.Success) { throw "Not a supported CM report: $Path" }
    $fullTitle = Clean $titleMatch.Groups[1].Value
    $title = $fullTitle.Split('\')[-1]
    $names = @{'Relative Propagation Delay'='Relative Delay';'Differential Pair'='Differential Pair';'Total Etch Length'='Total Etch Length';'Min/Max Propagation Delays'='MinMax Prop Delay'}
    # V22 constraint pages all end in "All Layers"; identify them by the full CM path only.
    $constraintNames = @{
        'Physical\Physical Constraint Set\All Layers\All Layers'='Phys CSet All Layers'
        'Physical\Net\All Layers\All Layers'='Phys Net All Layers'
        'Spacing\Spacing Constraint Set\All Layers\All Layers'='Spacing CSet All Layers'
        'Spacing\Net\All Layers\All Layers'='Spacing Net All Layers'
    }
    $constraint = $constraintNames.ContainsKey($fullTitle)
    if ($constraint) {
        $sheetName = $constraintNames[$fullTitle]
        $title = (($fullTitle.Split('\') | Select-Object -First 3) -join ' / ')
    } elseif ($names.ContainsKey($title)) { $sheetName = $names[$title] }
    else { throw "Unsupported worksheet: $fullTitle" }
    $settings = New-Object Xml.XmlReaderSettings
    $settings.DtdProcessing = [Xml.DtdProcessing]::Prohibit
    $settings.XmlResolver = $null
    $reader = [Xml.XmlReader]::Create(([IO.StringReader]::new($tableMatch.Value.Replace('&nbsp;', '&#160;'))), $settings)
    $doc = New-Object Xml.XmlDocument
    $doc.XmlResolver = $null
    try { $doc.Load($reader) } finally { $reader.Dispose() }
    $trs = @($doc.SelectNodes('/table/tr'))
    if ($trs.Count -lt 5) { throw "Missing CM data rows: $Path" }
    if ($constraint -and [regex]::IsMatch($tableMatch.Value,'class="[^"]*\btriangle-transposed-collapsed\b')) {
        throw "CM 列未全部展開：$title。請確認 Expand All Rows 已執行；未發布。"
    }
    $width = $trs[3].ChildNodes.Count
    $grid = @{}; $colorGrid=@{}
    for ($r=0; $r -lt 3; $r++) {
        $c=0
        foreach ($cell in $trs[$r].ChildNodes) {
            while ($grid.ContainsKey("$r,$c")) { $c++ }
            $rs=1; $cs=1
            if ($cell.HasAttribute('rowspan')) { $rs=[int]$cell.GetAttribute('rowspan') }
            if ($cell.HasAttribute('colspan')) { $cs=[int]$cell.GetAttribute('colspan') }
            if ($rs -lt 1 -or $rs -gt 3 -or $cs -lt 1 -or $c+$cs -gt $width -or $r+$rs -gt 3) { throw 'Unsupported header span.' }
            for ($dr=0;$dr -lt $rs;$dr++) { for ($dc=0;$dc -lt $cs;$dc++) {
                $grid["$($r+$dr),$($c+$dc)"] = Clean $cell.InnerText
                $colorGrid["$($r+$dr),$($c+$dc)"] = Cell-Colors $cell 'FFFFFFFF'
            }}
            $c += $cs
        }
    }
    $headers = New-Object 'System.Collections.Generic.List[string]'; $seen=@{}
    $headerColors=New-Object 'System.Collections.Generic.List[object]'
    for ($c=0;$c -lt $width;$c++) {
        $parts=New-Object 'System.Collections.Generic.List[string]'
        for ($r=0;$r -lt 3;$r++) {
            $v=$grid["$r,$c"]
            if ($v -and ($parts.Count -eq 0 -or $parts[$parts.Count-1] -ne $v)) { $parts.Add($v) }
        }
        $name=$parts -join ' / '
        if (!$seen.ContainsKey($name)) { $seen[$name]=0 }
        $seen[$name]++
        if ($seen[$name] -gt 1) { $name += " ($($seen[$name]))" }
        $headers.Add($name)
        # A flattened header retains any non-white source header color (e.g. Pin 1/2).
        $hc=[pscustomobject]@{Fill='FFFFFFFF';Font='FF172B3A'}
        for ($hr=0;$hr -lt 3;$hr++) {
            $candidate=$colorGrid["$hr,$c"]
            if ($candidate -and $candidate.Fill -ne 'FFFFFFFF') { $hc=$candidate }
        }
        $headerColors.Add($hc)
    }
    if ($constraint -and $fullTitle -like 'Spacing\*') {
        # Show All Columns must leave every Spacing column group open (recording 261203A hid SMD Pin To once).
        foreach ($group in 'Line To','Thru Pin To','SMD Pin To','Test Pin To','Thru Via To','BB Via To','Test Via To','Shape To','Bond Finger To','Hole To') {
            $n=0
            for ($c=0;$c -lt $width;$c++) { if ($grid["0,$c"] -ceq $group) { $n++ } }
            if ($n -lt 2) { throw "Spacing 欄位群組未完全展開或缺少：$group（$title）。請確認 Show All Columns；未發布。" }
        }
    }
    $rows=New-Object 'System.Collections.Generic.List[object]'
    $cellColors=New-Object 'System.Collections.Generic.List[object]'
    $stripe='FFFFFFFF'
    $stripeMatch=[regex]::Match($text,'(?is)tr\s*:\s*nth-child\(\s*even\s*\)\s*\{[^}]*background-color\s*:\s*([^;}]+)')
    if ($stripeMatch.Success) { $stripe=Html-Color $stripeMatch.Groups[1].Value 'FFFFFFFF' }
    $fast=[LRFast]::Parse($doc.SelectNodes('/table/tr'),$width,$stripe)
    $rows=$fast.Rows;$cellColors=$fast.CellColors
    if ($rows[0][0] -ne 'Dsn') { throw 'Missing top-level Dsn row.' }
    $date=Clean ([regex]::Match($text,'Date/Time\s*:\s*([^<]+)').Groups[1].Value)
    return [pscustomobject]@{File=[IO.Path]::GetFileName($Path);Title=$title;FullTitle=$fullTitle;Constraint=$constraint;Note=$null;Sheet=$sheetName;Headers=$headers;HeaderColors=$headerColors;Rows=$rows;CellColors=$cellColors;UniqueColors=$fast.Colors;Width=$width;Board=$rows[0][2];Date=$date}
}
try {
    if (!( 'LRFast' -as [type])) {
        $fastPath=Join-Path $PSScriptRoot 'LengthReport-Fast.cs'
        if ($PSVersionTable.PSVersion.Major -le 5) {
            Add-Type -Path $fastPath -ReferencedAssemblies @('System.dll','System.Core.dll','System.Xml.dll',[Management.Automation.PSObject].Assembly.Location)
        } else { Add-Type -Path $fastPath }
    }
    $script:sourceColorCache=@{}
    $totalClock=[Diagnostics.Stopwatch]::StartNew()
    Add-Type -AssemblyName System.IO.Compression
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    . (Join-Path $PSScriptRoot 'lengthreport_xlsx.ps1')
    New-Item -ItemType Directory -Path $OutputFolder -Force | Out-Null
    $OutputFolder=(Get-Item -LiteralPath $OutputFolder).FullName
    Log 'LengthReport v0.22 - offline HTML to XLSX; no Excel installation required.'
    Log 'HTML source supplied by native CM replay or manual export; analysis synchronization is not independently verified.'
    if (!(Test-Path -LiteralPath $InputFolder -PathType Container)) { throw "Input folder not found: $InputFolder" }
    $files=@(Get-ChildItem -LiteralPath $InputFolder -File | Where-Object { $_.Extension -in '.html','.htm' } | Sort-Object Name)
    if ($files.Count -eq 0) { throw 'Place exported CM HTML files in the input folder first.' }
    $reports=@();$page=0
    foreach ($file in $files) {
        $page++
        Log "[$page/$($files.Count)] Reading $($file.Name)..."
        $clock=[Diagnostics.Stopwatch]::StartNew()
        $reports+=Read-Report $file.FullName
        Log ("  Parsed in {0:0.0} s; elapsed {1:0.0} s." -f $clock.Elapsed.TotalSeconds,$totalClock.Elapsed.TotalSeconds)
    }
    $duplicate=@($reports | Group-Object Sheet | Where-Object Count -gt 1)
    if ($duplicate.Count) { throw 'Duplicate worksheet exports. Keep one HTML per worksheet in input.' }
    $boards=@($reports.Board | Select-Object -Unique)
    if ($boards.Count -ne 1) { throw 'Different board names found. Convert only one board at a time.' }
    if ($RequireAll -and $reports.Count -ne 4) { throw 'All four distinct supported worksheets are required.' }
    if ($ExpectedCount -gt 0 -and $reports.Count -ne $ExpectedCount) { throw "Expected $ExpectedCount selected worksheets, found $($reports.Count)." }
    if ($ExpectedBoardName) {
        foreach ($report in $reports) {
            $sourceBoard=($report.Board -replace '^-\s*','')
            if ($sourceBoard -cne $ExpectedBoardName) { throw "Exported board mismatch: expected $ExpectedBoardName, got $sourceBoard" }
        }
    }

    $allowDraft=$false
    $script:LengthReportBanner='LengthReport V22 | Blank stays blank. Routing and Analyze completion are not independently certified.'
    foreach ($report in $reports) {
        if ($report.Constraint) { $report.Note='LengthReport V22 | 約束設定值：CM 匯出當下的設定，未執行 Analyze；空白保留空白。' }
    }
    if ($RoutingJobDirectory) {
        if (!$ExpectedBoardName) { throw 'ExpectedBoardName is required for a routing snapshot.' }
        . (Join-Path $PSScriptRoot 'LengthReport-Routing.ps1')
        $routing=Read-LengthRouting $RoutingJobDirectory $ExpectedBoardName
        $approval=[IO.File]::ReadAllText((Join-Path $RoutingJobDirectory 'routing_decision.txt')).Trim()
        if ($approval -notin 'continue-strict','continue-draft') { throw 'Routing preflight was not approved.' }
        if (($approval -eq 'continue-draft') -ne ($routing.State -in 'incomplete','no-path')) { throw 'Routing decision does not match snapshot.' }
        $allowDraft=$approval -eq 'continue-draft'
        $script:LengthReportBanner=Get-LengthRoutingBanner $routing
        Log ("Routing snapshot: state=$($routing.State); total nets=$($routing.Nets); multi-branch nets=$($routing.Disconnected); paths=$($routing.Paths); draft approved=$allowDraft. This is not Analyze completion proof.")
        if ($allowDraft) {
            foreach ($report in $reports) { if (!$report.Constraint) { $report.Title='[草稿] '+$report.Title } }
            Log 'WARNING: Explicitly approved incomplete-routing draft; blank results remain blank and are not certified.'
        }
    }
    foreach ($report in $reports) { Log "$($report.File) -> $($report.Sheet): $($report.Rows.Count) data rows, $($report.Width) columns." }
    $summary=New-Object 'System.Collections.Generic.List[string]'
    foreach ($report in $reports) {
        if ($report.Sheet -ne 'Relative Delay') { continue }
        $eligible=0;$actual=0;$repp=0
        foreach ($row in $report.Rows) {
            if ($row[0] -eq 'RePP') { $repp++ }
            if ($row[0] -eq 'PPr' -and $row[8] -and $row[8] -ne 'TARGET') {
                $eligible++
                if ($row[9]) { $actual++ }
            }
        }
        $summary.Add("Relative Delay: constrained PPr=$eligible; nonblank Actual=$actual; RePP=$repp. Counts do not prove analysis freshness or hierarchy completeness.")
        if ($RequireAnalysisResults -and $eligible -ge 20 -and $actual -lt [Math]::Ceiling($eligible*0.1)) {
            $summary | Set-Content -LiteralPath (Join-Path $OutputFolder 'analysis_summary.txt') -Encoding UTF8
            $reason="Relative Delay 有 $eligible 筆設定約束的 PPr，但僅 $actual 筆 Actual 有內容。可能與尚未配線、未連通或分析未完成有關，不能僅憑空白判定原因。"
            if (!$allowDraft) { throw "來源結果缺值：$reason 已停止發布；請確認板檔配線狀態與 CM Analyze。這是異常檢查，不能作為分析完成證明。" }
            $summary.Add("WARNING: $reason 使用者已同意以配線未完成草稿發布；未證明缺值僅由配線造成。")
            Log ("WARNING: $reason Publishing only as an explicitly approved DRAFT.")
        }
    }
    $summary | Set-Content -LiteralPath (Join-Path $OutputFolder 'analysis_summary.txt') -Encoding UTF8
    $stamp=Get-Date -Format 'yyyyMMdd_HHmmss'
    $id=[Guid]::NewGuid().ToString('N')
    if ($OutputName) {
        if ([IO.Path]::GetFileName($OutputName) -cne $OutputName -or $OutputName.IndexOfAny([IO.Path]::GetInvalidFileNameChars()) -ge 0 -or [IO.Path]::GetExtension($OutputName) -ine '.xlsx') { throw 'OutputName must be a safe .xlsx filename, not a path.' }
        $target=Join-Path $OutputFolder $OutputName
        if ([IO.File]::Exists($target)) { throw 'Output already exists. Use a fresh run folder.' }
    } else {
        $target=Join-Path $OutputFolder ("LengthReport_${stamp}_"+$id.Substring(0,6)+'.xlsx')
    }
    $temporary=Join-Path $OutputFolder ('.lengthreport-'+$id+'.tmp')
    Log 'Writing Excel workbook...'
    $clock.Restart();Write-LengthWorkbook $reports $temporary
    Log ('Workbook written in {0:0.0} s.' -f $clock.Elapsed.TotalSeconds)
    Log 'Checking XLSX XML structure, every source cell and color, shared strings, filter ranges and frozen panes...'
    $clock.Restart();Test-LengthWorkbook $temporary $reports
    Log ('Full verification completed in {0:0.0} s.' -f $clock.Elapsed.TotalSeconds)
    # Publish only after ZIP creation, disposal and round-trip validation complete.
    [IO.File]::Move($temporary,$target)
    $temporary=$null
    Log "Saved: $target"
    Log ('Total conversion time: {0:0.0} s.' -f $totalClock.Elapsed.TotalSeconds)
    Log 'All written cells and colors verified against parsed HTML. Source completeness is not inferred.'
} catch {
    $exitCode=1
    Log "FAILED: $($_.Exception.Message)"
    Log ([string]$_.InvocationInfo.PositionMessage)
} finally {
    if ($temporary -and [IO.File]::Exists($temporary)) {
        try { [IO.File]::Delete($temporary) } catch { Write-Warning "Could not remove incomplete temporary file: $temporary" }
    }
    $logPath=Join-Path $OutputFolder 'conversion_log.txt'
    try { $messages | Set-Content -LiteralPath $logPath -Encoding UTF8 }
    catch {
        $logPath=Join-Path $PSScriptRoot 'conversion_error.log'
        try { $messages | Set-Content -LiteralPath $logPath -Encoding UTF8 }
        catch { Write-Warning 'Unable to write log file. Copy the console error text.' }
    }
}
exit $exitCode
