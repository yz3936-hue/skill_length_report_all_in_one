# XLSX writer for LengthReport v0.22, Windows PowerShell 5.1 / .NET Framework.
# Adapted from XYExcel v57: Escape-Xml, Add-ZipText, Text-Cell,
# shared-string pooling, numeric cell writing, frozen views, and staged ZIP output.
# The calling script owns report parsing and final publication.
$script:zip = $null
$script:sharedStringMap = New-Object 'System.Collections.Generic.Dictionary[string,int]' ([StringComparer]::Ordinal)
$script:sharedStrings = New-Object 'System.Collections.Generic.List[string]'
$script:sharedPrefixes = New-Object 'System.Collections.Generic.List[int]'
$script:sharedStringCount = 0
$script:sheetNs = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
$script:culture = [Globalization.CultureInfo]::InvariantCulture

function Escape-Xml([string]$Value) {
    [void][System.Xml.XmlConvert]::VerifyXmlChars($Value)
    return [System.Security.SecurityElement]::Escape($Value)
}
function Add-ZipText([string]$Name, [string]$Content) {
    $entry = $script:zip.CreateEntry($Name)
    $writer = New-Object System.IO.StreamWriter($entry.Open(), (New-Object System.Text.UTF8Encoding($false)))
    try { $writer.Write($Content) } finally { $writer.Dispose() }
}
function Text-Cell([string]$Address, [string]$Text, [int]$Style = 0, [int]$HiddenPrefixLength = 0) {
    if ([string]::IsNullOrEmpty($Text)) { return '<c r="' + $Address + '" s="' + $Style + '"/>' }
    [void][System.Xml.XmlConvert]::VerifyXmlChars($Text)
    $key="$HiddenPrefixLength`:$Text"
    if (-not $script:sharedStringMap.ContainsKey($key)) {
        $script:sharedStringMap.Add($key, $script:sharedStrings.Count)
        $script:sharedStrings.Add($Text)
        $script:sharedPrefixes.Add($HiddenPrefixLength)
    }
    $script:sharedStringCount++
    return '<c r="' + $Address + '" s="' + $Style + '" t="s"><v>' + $script:sharedStringMap[$key] + '</v></c>'
}
function Column-Name([int]$Index) {
    $value=$Index+1; $name=''
    while ($value -gt 0) {
        $name=([char](65+(($value-1)%26))).ToString()+$name
        $value=[int][Math]::Floor(($value-1)/26)
    }
    return $name
}
function Color-Style([int]$Base, $Colors, [int]$Indent = 0) {
    $key="$Base/$($Colors.Fill)/$($Colors.Font)/$Indent"
    if ($script:colorStyles.ContainsKey($key)) { return $script:colorStyles[$key] }
    $doc=$script:styleDoc; $root=$doc.DocumentElement
    $fonts=$root.SelectSingleNode('*[local-name()="fonts"]')
    $fills=$root.SelectSingleNode('*[local-name()="fills"]')
    $xfs=$root.SelectSingleNode('*[local-name()="cellXfs"]')
    $xf=$xfs.ChildNodes[$Base].CloneNode($true)
    $fontKey="$($xf.GetAttribute('fontId'))/$($Colors.Font)"
    if (!$script:colorFonts.ContainsKey($fontKey)) {
        $font=$fonts.ChildNodes[[int]$xf.GetAttribute('fontId')].CloneNode($true)
        $color=$font.SelectSingleNode('*[local-name()="color"]')
        if ($null -eq $color) { $color=$doc.CreateElement('color',$script:sheetNs);[void]$font.AppendChild($color) }
        $color.RemoveAll();$color.SetAttribute('rgb',$Colors.Font)
        $script:colorFonts[$fontKey]=$fonts.ChildNodes.Count
        [void]$fonts.AppendChild($font);$fonts.SetAttribute('count',[string]$fonts.ChildNodes.Count)
    }
    if (!$script:colorFills.ContainsKey($Colors.Fill)) {
        $fill=$doc.CreateElement('fill',$script:sheetNs)
        $pattern=$doc.CreateElement('patternFill',$script:sheetNs);$pattern.SetAttribute('patternType','solid')
        $fg=$doc.CreateElement('fgColor',$script:sheetNs);$fg.SetAttribute('rgb',$Colors.Fill)
        $bg=$doc.CreateElement('bgColor',$script:sheetNs);$bg.SetAttribute('indexed','64')
        [void]$pattern.AppendChild($fg);[void]$pattern.AppendChild($bg);[void]$fill.AppendChild($pattern)
        $script:colorFills[$Colors.Fill]=$fills.ChildNodes.Count
        [void]$fills.AppendChild($fill);$fills.SetAttribute('count',[string]$fills.ChildNodes.Count)
    }
    $xf.SetAttribute('fontId',[string]$script:colorFonts[$fontKey]);$xf.SetAttribute('applyFont','1')
    $xf.SetAttribute('fillId',[string]$script:colorFills[$Colors.Fill]);$xf.SetAttribute('applyFill','1')
    if ($Indent -gt 0) {
        $alignment=$xf.SelectSingleNode('*[local-name()="alignment"]')
        if ($null -eq $alignment) { $alignment=$doc.CreateElement('alignment',$script:sheetNs);[void]$xf.AppendChild($alignment) }
        $alignment.SetAttribute('horizontal','left');$alignment.SetAttribute('indent',[string]$Indent)
        $xf.SetAttribute('applyAlignment','1')
    }
    $id=$xfs.ChildNodes.Count;[void]$xfs.AppendChild($xf);$xfs.SetAttribute('count',[string]$xfs.ChildNodes.Count)
    $script:colorStyles[$key]=$id
    return $id
}
function Value-Cell([string]$Address, $Value, $Colors) {
    $base=0; if ($Value -is [double]) { $base=2 }
    $style=Color-Style $base $Colors $Colors.Indent
    if ($null -eq $Value) { return '<c r="' + $Address + '" s="' + $style + '"/>' }
    if ($Value -is [double]) {
        if ([double]::IsNaN($Value) -or [double]::IsInfinity($Value)) { throw "Non-finite number at $Address" }
        return '<c r="' + $Address + '" s="' + $style + '"><v>' + $Value.ToString('R',$script:culture) + '</v></c>'
    }
    # Shared-string cells remain literal even if the text begins with =, +, -, @.
    return Text-Cell $Address ([string]$Value) $style $Colors.PrefixLength
}
function Report-SourceLine($Report) {
    return "Source: $($Report.File) | $($Report.Date) | $($Report.Board -replace '^-\s*','')"
}
function Report-NoteLine($Report=$null) {
    if ($Report -and $Report.PSObject.Properties['Note'] -and $Report.Note) { return [string]$Report.Note }
    $v=Get-Variable -Name LengthReportBanner -Scope Script -ErrorAction SilentlyContinue
    if ($v -and $v.Value) { return [string]$v.Value }
    return 'LengthReport V22 | Blank stays blank. Analyze completion is not independently certified.'
}
function Write-LengthWorkbook($Reports, [string]$Temporary) {
    $script:sharedStringMap.Clear();$script:sharedStrings.Clear();$script:sharedPrefixes.Clear();$script:sharedStringCount=0
    $script:zip=[IO.Compression.ZipFile]::Open($Temporary,[IO.Compression.ZipArchiveMode]::Create)
    try {
        $types=New-Object Text.StringBuilder
        [void]$types.Append('<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/><Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>')
        $workbook=New-Object Text.StringBuilder
        [void]$workbook.Append('<workbook xmlns="'+$script:sheetNs+'" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><bookViews><workbookView activeTab="0" firstSheet="0"/></bookViews><sheets>')
        $rels=New-Object Text.StringBuilder
        [void]$rels.Append('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">')
        for ($i=0;$i -lt $Reports.Count;$i++) {
            $n=$i+1; $report=$Reports[$i]
            [void]$types.Append('<Override PartName="/xl/worksheets/sheet'+$n+'.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>')
            [void]$workbook.Append('<sheet name="'+(Escape-Xml $report.Sheet)+'" sheetId="'+$n+'" r:id="rId'+$n+'"/>')
            [void]$rels.Append('<Relationship Id="rId'+$n+'" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet'+$n+'.xml"/>')
        }
        [void]$types.Append('</Types>')
        [void]$workbook.Append('</sheets><calcPr calcId="122211"/></workbook>')
        $rid=$Reports.Count+1
        [void]$rels.Append('<Relationship Id="rId'+$rid+'" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>')
        $rid++
        [void]$rels.Append('<Relationship Id="rId'+$rid+'" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/></Relationships>')
        Add-ZipText '[Content_Types].xml' $types.ToString()
        Add-ZipText '_rels/.rels' '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>'
        Add-ZipText 'xl/workbook.xml' $workbook.ToString()
        Add-ZipText 'xl/_rels/workbook.xml.rels' $rels.ToString()
        $styles=@'
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<numFmts count="1"><numFmt numFmtId="164" formatCode="0.00###"/></numFmts>
<fonts count="4"><font><sz val="10"/><color rgb="FF172B3A"/><name val="Arial"/></font><font><b/><sz val="10"/><color rgb="FFFFFFFF"/><name val="Arial"/></font><font><b/><sz val="14"/><name val="Arial"/></font><font><sz val="10"/><color rgb="FF566673"/><name val="Arial"/></font></fonts>
<fills count="4"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF24445C"/><bgColor indexed="64"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FFF0F5F8"/><bgColor indexed="64"/></patternFill></fill></fills>
<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
<cellXfs count="7">
<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf>
<xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>
<xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
<xf numFmtId="0" fontId="2" fillId="0" borderId="0" xfId="0" applyFont="1"><alignment vertical="center"/></xf>
<xf numFmtId="0" fontId="3" fillId="0" borderId="0" xfId="0" applyFont="1"><alignment vertical="center"/></xf>
<xf numFmtId="0" fontId="0" fillId="3" borderId="0" xfId="0" applyFill="1" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf>
<xf numFmtId="164" fontId="0" fillId="3" borderId="0" xfId="0" applyFill="1" applyNumberFormat="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles><dxfs count="0"/><tableStyles count="0" defaultTableStyle="TableStyleMedium2" defaultPivotStyle="PivotStyleLight16"/>
</styleSheet>
'@
        $script:styleDoc=New-Object Xml.XmlDocument
        $script:styleDoc.LoadXml($styles)
        $script:colorStyles=@{};$script:colorFonts=@{};$script:colorFills=@{}
        for ($i=0;$i -lt $Reports.Count;$i++) {
            $report=$Reports[$i];$n=$i+1;$last=$report.Rows.Count+5;$lastCol=Column-Name ($report.Width-1)
            $widths=[LRFast]::Widths($report.Rows,[string[]]$report.Headers,$report.Width)
            foreach ($co in $report.UniqueColors.Values) {
                [void](Color-Style 0 $co $co.Indent)
                [void](Color-Style 2 $co $co.Indent)
            }
            $sheet=New-Object Text.StringBuilder
            [void]$sheet.Append('<worksheet xmlns="'+$script:sheetNs+'"><dimension ref="A1:'+$lastCol+$last+'"/><sheetViews><sheetView showGridLines="0" workbookViewId="0"')
            if ($i -eq 0) { [void]$sheet.Append(' tabSelected="1"') }
            [void]$sheet.Append('><pane xSplit="3" ySplit="5" topLeftCell="D6" activePane="bottomRight" state="frozen"/><selection pane="topRight" activeCell="D1" sqref="D1"/><selection pane="bottomLeft" activeCell="A6" sqref="A6"/><selection pane="bottomRight" activeCell="D6" sqref="D6"/></sheetView></sheetViews><sheetFormatPr defaultRowHeight="20"/><cols>')
            for ($c=0;$c -lt $report.Width;$c++) { [void]$sheet.Append('<col min="'+($c+1)+'" max="'+($c+1)+'" width="'+$widths[$c].ToString('0.##',$script:culture)+'" customWidth="1"/>') }
            [void]$sheet.Append('</cols><sheetData><row r="1" ht="26" customHeight="1">'+(Text-Cell 'A1' $report.Title 3)+'</row>')
            [void]$sheet.Append('<row r="2" ht="20" customHeight="1">'+(Text-Cell 'A2' (Report-SourceLine $report) 4)+'</row>')
            [void]$sheet.Append('<row r="3" ht="20" customHeight="1">'+(Text-Cell 'A3' (Report-NoteLine $report) 4)+'</row><row r="4" ht="12" customHeight="1"/><row r="5" ht="76" customHeight="1">')
            for ($c=0;$c -lt $report.Width;$c++) { [void]$sheet.Append((Text-Cell ((Column-Name $c)+'5') $report.Headers[$c] (Color-Style 1 $report.HeaderColors[$c]))) }
            [void]$sheet.Append('</row>')
            $script:sharedStringCount += [LRFast]::AppendRows($sheet,$report.Rows,$report.CellColors,$report.Width,$widths,$script:colorStyles,$script:sharedStringMap,$script:sharedStrings,$script:sharedPrefixes)
            [void]$sheet.Append('</sheetData><autoFilter ref="A5:'+$lastCol+$last+'"/><pageMargins left="0.3" right="0.3" top="0.5" bottom="0.5" header="0.2" footer="0.2"/></worksheet>')
            Add-ZipText ('xl/worksheets/sheet'+$n+'.xml') $sheet.ToString()
        }
        Add-ZipText 'xl/styles.xml' $script:styleDoc.OuterXml
        $sst=New-Object Text.StringBuilder
        [void]$sst.Append('<sst xmlns="'+$script:sheetNs+'" count="'+$script:sharedStringCount+'" uniqueCount="'+$script:sharedStrings.Count+'">')
        for ($si=0;$si -lt $script:sharedStrings.Count;$si++) {
            $sharedText=$script:sharedStrings[$si];$prefix=$script:sharedPrefixes[$si]
            if ($prefix -gt 0) {
                [void]$sst.Append('<si><r><rPr><color rgb="FFFFFFFF"/></rPr><t xml:space="preserve">'+(Escape-Xml $sharedText.Substring(0,$prefix))+'</t></r><r><t xml:space="preserve">'+(Escape-Xml $sharedText.Substring($prefix))+'</t></r></si>')
            } else { [void]$sst.Append('<si><t xml:space="preserve">'+(Escape-Xml $sharedText)+'</t></si>') }
        }
        [void]$sst.Append('</sst>')
        Add-ZipText 'xl/sharedStrings.xml' $sst.ToString()
    } finally { $script:zip.Dispose();$script:zip=$null }
}

function Read-ZipXml($Archive,[string]$Name) {
    $entry=$Archive.GetEntry($Name)
    if ($null -eq $entry) { throw "XLSX entry missing: $Name" }
    $stream=$entry.Open()
    $settings=New-Object Xml.XmlReaderSettings
    $settings.DtdProcessing=[Xml.DtdProcessing]::Prohibit;$settings.XmlResolver=$null
    $reader=[Xml.XmlReader]::Create($stream,$settings)
    try { $doc=New-Object Xml.XmlDocument;$doc.XmlResolver=$null;$doc.Load($reader);return ,$doc }
    finally { $reader.Dispose();$stream.Dispose() }
}
function Assert-XlsxValue($Cell,$Expected,$Shared,[string]$Location) {
    if ($null -eq $Cell) { throw "Missing cell: $Location" }
    if ($Cell.Item('f',$script:sheetNs)) { throw "Unexpected formula: $Location" }
    $v=$Cell.Item('v',$script:sheetNs)
    if ($null -eq $Expected) {
        if ($null -ne $v -or $Cell.HasAttribute('t')) { throw "Blank changed: $Location" }
    } elseif ($Expected -is [double]) {
        if ($null -eq $v -or $Cell.HasAttribute('t')) { throw "Numeric type changed: $Location" }
        $actual=[double]::Parse($v.InnerText,$script:culture)
        if ($actual -ne $Expected) { throw "Numeric value changed: $Location" }
    } else {
        if ($null -eq $v -or $Cell.GetAttribute('t') -cne 's') { throw "Text type changed: $Location" }
        $index=[int]$v.InnerText
        if ($index -lt 0 -or $index -ge $Shared.Count -or $Shared[$index] -cne [string]$Expected) { throw "Text changed: $Location" }
    }
}
function Test-LengthWorkbook([string]$Path,$Reports) {
    $archive=[IO.Compression.ZipFile]::OpenRead($Path)
    try {
        # Parsing every part also rejects malformed XML and DTDs.
        $parts=@{}
        foreach ($entry in $archive.Entries) {
            if ($entry.FullName -match '\.(xml|rels)$') { $parts[$entry.FullName]=Read-ZipXml $archive $entry.FullName }
        }
        $workbook=$parts['xl/workbook.xml']
        $styleDoc=$parts['xl/styles.xml']
        $styleRoot=$styleDoc.DocumentElement
        $testXfs=$styleRoot.SelectSingleNode('*[local-name()="cellXfs"]')
        $testFonts=$styleRoot.SelectSingleNode('*[local-name()="fonts"]')
        $testFills=$styleRoot.SelectSingleNode('*[local-name()="fills"]')
        $testColors=New-Object 'System.Collections.Generic.List[object]'
        foreach ($xf in $testXfs.ChildNodes) {
            $font=$testFonts.ChildNodes[[int]$xf.GetAttribute('fontId')].SelectSingleNode('*[local-name()="color"]')
            $fill=$testFills.ChildNodes[[int]$xf.GetAttribute('fillId')].SelectSingleNode('*/*[local-name()="fgColor"]')
            $fc='';$bc=''
            if ($font) { $fc=$font.GetAttribute('rgb') };if ($fill) { $bc=$fill.GetAttribute('rgb') }
            $alignment=$xf.SelectSingleNode('*[local-name()="alignment"]')
            $indent=0
            if ($alignment -and $alignment.HasAttribute('indent')) { $indent=[int]$alignment.GetAttribute('indent') }
            $testColors.Add([pscustomobject]@{Fill=$bc;Font=$fc;Indent=$indent})
        }
        $sheets=@($workbook.SelectNodes('/*[local-name()="workbook"]/*[local-name()="sheets"]/*'))
        if ($sheets.Count -ne $Reports.Count) { throw 'XLSX sheet count mismatch.' }
        $sst=$parts['xl/sharedStrings.xml']
        $shared=New-Object 'System.Collections.Generic.List[string]'
        foreach ($si in $sst.DocumentElement.ChildNodes) { $shared.Add($si.InnerText) }
        if ([int]$sst.DocumentElement.GetAttribute('uniqueCount') -ne $shared.Count) { throw 'Shared-string count mismatch.' }
        $references=0
        for ($i=0;$i -lt $Reports.Count;$i++) {
            $report=$Reports[$i];$n=$i+1
            if ($sheets[$i].GetAttribute('name') -cne $report.Sheet) { throw 'XLSX sheet name mismatch.' }
            $doc=$parts['xl/worksheets/sheet'+$n+'.xml']
            $allCells=@($doc.SelectNodes('//*[local-name()="sheetData"]/*[local-name()="row"]/*[local-name()="c"]'))
            $cells=New-Object 'System.Collections.Generic.Dictionary[string,object]' ([StringComparer]::Ordinal)
            foreach ($cell in $allCells) {
                $cells.Add($cell.GetAttribute('r'),$cell)
                if ($cell.GetAttribute('t') -ceq 's') { $references++ }
            }
            if ($cells.Count -ne 3+($report.Rows.Count+1)*$report.Width) { throw "Unexpected cell count: $($report.Sheet)" }
            Assert-XlsxValue $cells['A1'] $report.Title $shared ($report.Sheet+'!A1')
            Assert-XlsxValue $cells['A2'] (Report-SourceLine $report) $shared ($report.Sheet+'!A2')
            Assert-XlsxValue $cells['A3'] (Report-NoteLine $report) $shared ($report.Sheet+'!A3')
            for ($c=0;$c -lt $report.Width;$c++) {
                $address=(Column-Name $c)+'5'
                Assert-XlsxValue $cells[$address] $report.Headers[$c] $shared ($report.Sheet+'!'+$address)
                $actualColor=$testColors[[int]$cells[$address].GetAttribute('s')]
                $expectedColor=$report.HeaderColors[$c]
                if ($actualColor.Fill -cne $expectedColor.Fill -or $actualColor.Font -cne $expectedColor.Font) { throw "Header color changed: $address" }
            }
            [LRFast]::VerifyRows($cells,$report.Rows,$report.CellColors,$testColors,$shared,$report.Width,$report.Sheet)
            $lastCol=Column-Name ($report.Width-1)
            $filter=$doc.SelectSingleNode('/*/*[local-name()="autoFilter"]')
            $pane=$doc.SelectSingleNode('//*[local-name()="pane"]')
            if ($null -eq $filter -or $filter.GetAttribute('ref') -cne ('A5:'+$lastCol+($report.Rows.Count+5))) { throw 'Filter range mismatch.' }
            if ($null -eq $pane -or $pane.GetAttribute('xSplit') -ne '3' -or $pane.GetAttribute('ySplit') -ne '5') { throw 'Frozen panes mismatch.' }
        }
        if ([int]$sst.DocumentElement.GetAttribute('count') -ne $references) { throw 'Shared-string reference count mismatch.' }
    } finally { $archive.Dispose() }
}
