[CmdletBinding()]
param([string]$SelectDirectory,[switch]$DefinitionsOnly)
# Parameter names must not collide with callers that dot-source this file (Publish uses $JobDirectory).
# Worksheet selection for LengthReport V22. Writes <job>\selection.txt:
#   line 1 = LRSELECT1, following lines = selected HTML names in fixed order.
# Cancel, close or any error writes "cancel". No CAD commands are issued here.
$script:LengthPages=@(
    [pscustomobject]@{File='01_MinMax.html';Kind='E';Label='Min/Max Propagation Delays';Identity='Min/Max Propagation Delays'}
    [pscustomobject]@{File='02_TotalEtch.html';Kind='E';Label='Total Etch Length';Identity='Total Etch Length'}
    [pscustomobject]@{File='03_DifferentialPair.html';Kind='E';Label='Differential Pair';Identity='Differential Pair'}
    [pscustomobject]@{File='04_RelativeDelay.html';Kind='E';Label='Relative Propagation Delay';Identity='Relative Propagation Delay'}
    [pscustomobject]@{File='05_PhysicalCSet.html';Kind='C';Label='Physical › Physical Constraint Set › All Layers';Identity='Physical\Physical Constraint Set\All Layers\All Layers'}
    [pscustomobject]@{File='06_PhysicalNet.html';Kind='C';Label='Physical › Net › All Layers';Identity='Physical\Net\All Layers\All Layers'}
    [pscustomobject]@{File='07_SpacingCSet.html';Kind='C';Label='Spacing › Spacing Constraint Set › All Layers';Identity='Spacing\Spacing Constraint Set\All Layers\All Layers'}
    [pscustomobject]@{File='08_SpacingNet.html';Kind='C';Label='Spacing › Net › All Layers';Identity='Spacing\Net\All Layers\All Layers'}
)
$script:LengthDefaultSelection=@('01_MinMax.html','02_TotalEtch.html','03_DifferentialPair.html','04_RelativeDelay.html')
function Get-LengthSelectionMemoryPath {
    $base=[Environment]::GetFolderPath('ApplicationData')
    if (!$base) { return $null }
    return Join-Path (Join-Path $base 'LengthReport') 'last_selection.txt'
}
function Read-LengthLastSelection {
    # Remembered choice is a convenience only; any problem falls back to the four length pages.
    try {
        $path=Get-LengthSelectionMemoryPath
        if ($path -and [IO.File]::Exists($path)) {
            $known=@($script:LengthPages | ForEach-Object { $_.File })
            $names=@([IO.File]::ReadAllLines($path) | ForEach-Object { $_.Trim() } | Where-Object { $_ -in $known })
            if ($names.Count) { return $names }
        }
    } catch { }
    return $script:LengthDefaultSelection
}
function Save-LengthLastSelection([string[]]$Names) {
    try {
        $path=Get-LengthSelectionMemoryPath
        if (!$path) { return }
        [void][IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($path))
        [IO.File]::WriteAllLines($path,$Names,[Text.Encoding]::ASCII)
    } catch { } # Remembering must never block an export.
}
function Write-LengthSelection([string]$Directory,[string[]]$Names) {
    $known=@($script:LengthPages | ForEach-Object { $_.File })
    $ordered=@($known | Where-Object { $_ -in $Names })
    if (!$ordered.Count) { throw 'No worksheet selected.' }
    [IO.File]::WriteAllLines((Join-Path $Directory 'selection.txt'),(@('LRSELECT1')+$ordered),[Text.Encoding]::ASCII)
}
function Read-LengthSelection([string]$Directory) {
    # Used by the publisher: returns the ordered page objects the user selected.
    $path=Join-Path $Directory 'selection.txt'
    $lines=@([IO.File]::ReadAllLines($path) | ForEach-Object { $_.Trim() } | Where-Object { $_ })
    if ($lines.Count -lt 2 -or $lines[0] -cne 'LRSELECT1') { throw 'Worksheet selection is missing or was cancelled.' }
    $names=@($lines | Select-Object -Skip 1)
    if (@($names | Select-Object -Unique).Count -ne $names.Count) { throw 'Duplicate worksheet in selection.' }
    $pages=@()
    foreach ($name in $names) {
        $page=@($script:LengthPages | Where-Object { $_.File -ceq $name })
        if ($page.Count -ne 1) { throw "Unknown worksheet in selection: $name" }
        $pages+=$page[0]
    }
    return $pages
}
function Show-LengthSelection([string[]]$Initial) {
    Add-Type -AssemblyName System.Windows.Forms
    Add-Type -AssemblyName System.Drawing
    [Windows.Forms.Application]::EnableVisualStyles()
    $font=New-Object Drawing.Font('Microsoft JhengHei UI',10)
    $bold=New-Object Drawing.Font('Microsoft JhengHei UI',10,[Drawing.FontStyle]::Bold)
    $form=New-Object Windows.Forms.Form
    $form.Text='線長表匯出－選擇要匯出的頁面'
    $form.Font=$font
    $form.FormBorderStyle='FixedDialog';$form.MaximizeBox=$false;$form.MinimizeBox=$false
    $form.StartPosition='CenterScreen';$form.TopMost=$true
    $form.ClientSize=New-Object Drawing.Size(560,470)
    $boxes=@{}
    $y=14
    $groups=@(
        @{Kind='E';Title='線長分析（Electrical，每頁 Analyze 一次）'},
        @{Kind='C';Title='約束設定值（Physical／Spacing，不需 Analyze）'}
    )
    foreach ($g in $groups) {
        $label=New-Object Windows.Forms.Label
        $label.Text=$g.Title;$label.Font=$bold;$label.AutoSize=$true
        $label.Location=New-Object Drawing.Point(16,$y)
        $form.Controls.Add($label);$y+=30
        foreach ($p in @($script:LengthPages | Where-Object { $_.Kind -eq $g.Kind })) {
            $box=New-Object Windows.Forms.CheckBox
            $box.Text=$p.Label;$box.AutoSize=$true
            $box.Location=New-Object Drawing.Point(34,$y)
            $box.Checked=($Initial -contains $p.File)
            $form.Controls.Add($box);$boxes[$p.File]=$box;$y+=28
        }
        $y+=10
    }
    $note=New-Object Windows.Forms.Label
    $note.Text='只勾約束設定頁時不會詢問配線狀態，也不會執行 Analyze。'+"`r`n"+'Spacing 頁會用 View › Show All Columns 展開全部欄位。'
    $note.AutoSize=$true;$note.ForeColor=[Drawing.Color]::DimGray
    $note.Location=New-Object Drawing.Point(16,$y)
    $form.Controls.Add($note);$y+=52
    $make={ param($text,$x,$w)
        $b=New-Object Windows.Forms.Button
        $b.Text=$text;$b.Size=New-Object Drawing.Size($w,32);$b.Location=New-Object Drawing.Point($x,$y)
        $form.Controls.Add($b);return $b }
    $all=& $make '全選' 16 80
    $none=& $make '全不選' 104 80
    $len=& $make '只選線長四頁' 192 120
    $ok=& $make '開始匯出' 352 96
    $cancel=& $make '取消' 456 88
    $all.Add_Click({ foreach ($b in $boxes.Values) { $b.Checked=$true } })
    $none.Add_Click({ foreach ($b in $boxes.Values) { $b.Checked=$false } })
    $len.Add_Click({ foreach ($k in $boxes.Keys) { $boxes[$k].Checked=($script:LengthDefaultSelection -contains $k) } })
    $ok.Add_Click({
        if (!@($boxes.Values | Where-Object { $_.Checked }).Count) {
            [void][Windows.Forms.MessageBox]::Show('請至少勾選一頁。','線長表匯出','OK','Warning')
            return
        }
        $form.DialogResult='OK';$form.Close()
    })
    $cancel.DialogResult='Cancel'
    $form.AcceptButton=$ok;$form.CancelButton=$cancel
    $form.ClientSize=New-Object Drawing.Size(560,($y+48))
    $result=$form.ShowDialog()
    if ($result -ne [Windows.Forms.DialogResult]::OK) { return $null }
    return @($script:LengthPages | Where-Object { $boxes[$_.File].Checked } | ForEach-Object { $_.File })
}
if ($DefinitionsOnly -or !$SelectDirectory) { return }
$ErrorActionPreference='Stop'
$selectionPath=Join-Path $SelectDirectory 'selection.txt'
try {
    $initial=Read-LengthLastSelection
    $chosen=Show-LengthSelection $initial
    if (!$chosen) {
        [IO.File]::WriteAllText($selectionPath,'cancel',[Text.Encoding]::ASCII)
        exit 0
    }
    Write-LengthSelection $SelectDirectory $chosen
    Save-LengthLastSelection $chosen
} catch {
    try { [IO.File]::WriteAllText($selectionPath,'cancel',[Text.Encoding]::ASCII) } catch { }
    try { [IO.File]::WriteAllText((Join-Path $SelectDirectory 'selection_error.txt'),$_.Exception.Message,[Text.Encoding]::UTF8) } catch { }
    exit 1
}
