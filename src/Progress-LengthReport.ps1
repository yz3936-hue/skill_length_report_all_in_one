[CmdletBinding()]
param([Parameter(Mandatory=$true)][string]$JobDirectory,[switch]$StateOnly)
# This observer never writes CAD commands or modifies publication state.
function Read-LengthProgressText([string]$Path) {
    try { if ([IO.File]::Exists($Path)) { return [IO.File]::ReadAllText($Path).Trim([char]0xFEFF).Trim() } }
    catch { } # Producer may be writing this small status file. Retry next tick.
    return ''
}
function Get-LengthProgress([string]$Directory) {
    $pub=Read-LengthProgressText (Join-Path $Directory 'publish.status')
    $replay=Read-LengthProgressText (Join-Path $Directory 'replay.status')
    $pubLines=@($pub -split '\r?\n');$replayLines=@($replay -split '\r?\n')
    $p=$pubLines[0];$r=$replayLines[0]
    $done=$false;$failed=$false;$title='Allegro 處理中';$detail='正在排程 Analyze、展開及 HTML 匯出。'
    if ($p -eq 'succeeded') {
        $done=$true;$title='成功匯出線長表'
        $saved=@($pubLines | Where-Object { $_ -like 'Saved: *' } | Select-Object -First 1)
        $detail='Excel 已存放完成。'
        if ($saved.Count) { $detail+="`r`n`r`n"+$saved[0].Substring(7) }
        $routing=@($pubLines | Where-Object { $_ -like 'Routing: *' } | Select-Object -First 1)
        if ($routing.Count) { $detail+="`r`n`r`n"+$routing[0].Substring(9) }
        if ($pub -match 'Routing: 草稿') { $title='草稿匯出完成（配線未完成）' }
    }
    elseif ($p -eq 'failed' -or $r -in 'failed','abandoned') {
        $done=$true;$failed=$true;$title='匯出未完成'
        if ($p -eq 'failed') { $detail=($pubLines | Select-Object -Skip 1) -join [Environment]::NewLine }
        else { $detail=($replayLines | Select-Object -Skip 1) -join [Environment]::NewLine }
        $detail+="`r`n`r`n診斷資料：$Directory"
    }
    elseif ($p -eq 'converting') {
        $title='Excel 轉檔與驗證'
        $detail=Read-LengthProgressText (Join-Path $Directory 'progress.stage')
        if (!$detail) { $detail='正在啟動轉檔，請稍候。' }
    }
    elseif ($p -eq 'validating') { $title='檢查輸出資料';$detail='正在檢查已選頁面的 HTML 與輸出位置。若同名，請留意覆蓋詢問視窗。' }
    elseif ([IO.File]::Exists((Join-Path $Directory 'replay.finished'))) { $title='準備轉檔';$detail='重播已到結尾，正在啟動來源檢查與 Excel 轉檔。' }
    else {
        $names=@()
        try {
            $sel=Join-Path $Directory 'selection.txt'
            if ([IO.File]::Exists($sel)) { $names=@([IO.File]::ReadAllLines($sel) | Select-Object -Skip 1 | Where-Object { $_.Trim() }) }
        } catch { }
        if (!$names.Count) { $names=@('01_MinMax.html','02_TotalEtch.html','03_DifferentialPair.html','04_RelativeDelay.html') }
        $count=0
        foreach ($name in $names) { if ([IO.File]::Exists((Join-Path $Directory ('html/'+$name)))) { $count++ } }
        $detail="已建立 HTML：$count / $($names.Count) 頁（檔案可能仍在寫入）。`r`nAllegro 正在處理分析、展開或匯出，無法取得內部分析百分比。"
    }
    return [pscustomobject]@{Title=$title;Detail=$detail;Done=$done;Failed=$failed}
}
if ($StateOnly) { return }
$ErrorActionPreference='Stop'
$timer=$null;$form=$null
try {
    $JobDirectory=(Get-Item -LiteralPath $JobDirectory -ErrorAction Stop).FullName
    Add-Type -AssemblyName System.Windows.Forms
    Add-Type -AssemblyName System.Drawing
    [Windows.Forms.Application]::EnableVisualStyles()
    # Show without taking focus from Allegro's native replay.
    Add-Type -ReferencedAssemblies @('System.dll','System.Windows.Forms.dll','System.Drawing.dll') -TypeDefinition @'
public class LRProgressForm : System.Windows.Forms.Form {
    protected override bool ShowWithoutActivation { get { return true; } }
}
'@
    $form=New-Object LRProgressForm
    $form.Text='線長表匯出進度';$form.ClientSize=New-Object Drawing.Size(540,310)
    $form.StartPosition='CenterScreen';$form.FormBorderStyle='FixedDialog'
    $form.MaximizeBox=$false;$form.MinimizeBox=$true
    $form.Font=New-Object Drawing.Font('Microsoft JhengHei',10)
    $heading=New-Object Windows.Forms.Label
    $heading.SetBounds(20,18,500,30);$heading.Text='正在啟動匯出…'
    $heading.Font=New-Object Drawing.Font('Microsoft JhengHei',12,[Drawing.FontStyle]::Bold)
    $form.Controls.Add($heading)
    $bar=New-Object Windows.Forms.ProgressBar
    $bar.SetBounds(20,56,500,22);$bar.Style='Marquee';$bar.MarqueeAnimationSpeed=35
    $form.Controls.Add($bar)
    $detail=New-Object Windows.Forms.TextBox
    $detail.SetBounds(20,92,500,116);$detail.Multiline=$true;$detail.ReadOnly=$true
    $detail.BorderStyle='None';$detail.ScrollBars='Vertical';$detail.TabStop=$false
    $detail.BackColor=$form.BackColor;$form.Controls.Add($detail)
    $elapsed=New-Object Windows.Forms.Label
    $elapsed.SetBounds(20,216,500,25);$form.Controls.Add($elapsed)
    $hint=New-Object Windows.Forms.Label
    $hint.SetBounds(20,251,390,45);$hint.Text='關閉此視窗不會取消匯出。請勿重複執行指令。'
    $form.Controls.Add($hint)
    $closeButton=New-Object Windows.Forms.Button
    $closeButton.SetBounds(430,255,90,30);$closeButton.Text='關閉'
    $closeButton.Add_Click({$form.Close()});$form.Controls.Add($closeButton)
    $clock=[Diagnostics.Stopwatch]::StartNew()
    $timer=New-Object Windows.Forms.Timer;$timer.Interval=500
    $timer.Add_Tick({
        try {
            $state=Get-LengthProgress $JobDirectory
            $heading.Text=$state.Title;$detail.Text=$state.Detail
            try { [IO.File]::WriteAllText((Join-Path $JobDirectory 'progress_ui.alive'),'alive') } catch { }
            $elapsed.Text=('本視窗已開啟 {0:00}:{1:00}　工作：{2}' -f [Math]::Floor($clock.Elapsed.TotalMinutes),$clock.Elapsed.Seconds,[IO.Path]::GetFileName($JobDirectory))
            if ($state.Done) {
                $bar.MarqueeAnimationSpeed=0;$bar.Style='Continuous'
                if ($state.Failed) { $bar.Value=0;$hint.Text='未完成。可複製上方錯誤訊息，按關閉結束。' }
                else { $bar.Value=100;$hint.Text='完成 100%。可複製上方檔案路徑，按關閉結束。' }
                $form.Text=$state.Title
                $form.Refresh()
                try {
                    $result='succeeded';if ($state.Failed) { $result='failed' }
                    [IO.File]::WriteAllText((Join-Path $JobDirectory 'progress_ui.result_shown'),$result)
                } catch { } # Publisher retains its ordinary notification fallback.
                $timer.Stop()
            }
        } catch { $detail.Text='狀態暫時無法讀取，稍後自動重試。此視窗不影響匯出。' }
    })
    $form.Add_Shown({$timer.Start()})
    [Windows.Forms.Application]::Run($form)
} catch {
    try { [IO.File]::AppendAllText((Join-Path $JobDirectory 'progress_ui.log'),[DateTime]::Now.ToString('s')+' '+$_.Exception.Message+[Environment]::NewLine,[Text.Encoding]::UTF8) } catch { }
} finally {
    try { [IO.File]::WriteAllText((Join-Path $JobDirectory 'progress_ui.closed'),'closed') } catch { }
    if ($timer) { $timer.Stop();$timer.Dispose() }
    if ($form) { $form.Dispose() }
}
