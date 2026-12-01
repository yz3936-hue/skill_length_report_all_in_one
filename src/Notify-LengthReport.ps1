[CmdletBinding()]
param([string]$Message,[switch]$Failure,[string]$LogPath)
$script:LengthNoticeLog=$LogPath
function Wait-LengthProgressResult([string]$Directory,[string]$Expected) {
    $ack=Join-Path $Directory 'progress_ui.result_shown'
    $alive=Join-Path $Directory 'progress_ui.alive'
    $closed=Join-Path $Directory 'progress_ui.closed'
    # A result acknowledgment, rather than process existence, suppresses duplicates.
    $clock=[Diagnostics.Stopwatch]::StartNew()
    do {
        try {
            if ([IO.File]::Exists($ack) -and [IO.File]::ReadAllText($ack).Trim() -ceq $Expected) {
                Write-LengthNoticeEvent "result displayed in progress window; state=$Expected"
                return $true
            }
            if ([IO.File]::Exists($closed) -or ![IO.File]::Exists($alive)) { return $false }
            if (([DateTime]::UtcNow-[IO.File]::GetLastWriteTimeUtc($alive)).TotalSeconds -gt 5) { return $false }
        } catch { return $false }
        Start-Sleep -Milliseconds 250
    } while ($clock.Elapsed.TotalSeconds -lt 3)
    return $false
}
function Write-LengthNoticeEvent([string]$Event) {
    $line=[DateTime]::Now.ToString('s')+' '+$Event
    if ($script:LengthNoticeLog) {
        try { [IO.File]::AppendAllText($script:LengthNoticeLog,$line+[Environment]::NewLine,[Text.Encoding]::UTF8) }
        catch { Write-Warning "Cannot write notification log: $($_.Exception.Message)" }
    }
    Write-Host $line
}
function Show-LengthMessage([string]$Text,[string]$Title='線長表匯出',[string]$Buttons='OK',[string]$Icon='Information',[string]$DefaultButton='Button1') {
    # Same five-argument Windows Forms call as XYExcel v57 Show-XYMessage.
    # Messages here are already Chinese, so no XYExcel translation table is needed.
    Add-Type -AssemblyName System.Windows.Forms
    return [Windows.Forms.MessageBox]::Show($Text,$Title,[Windows.Forms.MessageBoxButtons]$Buttons,[Windows.Forms.MessageBoxIcon]$Icon,[Windows.Forms.MessageBoxDefaultButton]$DefaultButton)
}
function Show-LengthNotice([string]$Text,[bool]$IsFailure=$false) {
    $icon='Information';$title='線長表匯出完成'
    if ($IsFailure) { $icon='Error';$title='線長表匯出失敗' }
    Write-LengthNoticeEvent "notice requested; failure=$IsFailure; Windows Forms standard MessageBox"
    try {
        $answer=Show-LengthMessage $Text $title 'OK' $icon 'Button1'
        if ($answer.ToString() -ne 'OK') { throw "Unexpected notification result: $answer" }
        Write-LengthNoticeEvent "notice acknowledged; result=$answer"
        return $true
    } catch {
        Write-LengthNoticeEvent ("notice failed: "+$_.Exception.Message)
        Write-Host $Text
        return $false
    }
}
function Show-LengthOverwriteQuestion([string]$Path) {
    $text="檔案已存在：`r`n$Path`r`n`r`n是否覆蓋？`r`n選擇「否」會在檔名主體後依序加 _A、_B……，草稿仍保留 _DRAFT 標示。"
    Write-LengthNoticeEvent 'overwrite question requested; Windows Forms; default=No'
    try {
        $answer=Show-LengthMessage $text '線長表－覆蓋確認' 'YesNo' 'Question' 'Button2'
        $value=$answer.ToString()
        if ($value -notin 'Yes','No') { throw "No overwrite choice received; result=$answer. Existing workbook was not replaced." }
        Write-LengthNoticeEvent "overwrite answer=$value"
        return $value -eq 'Yes'
    } catch {
        Write-LengthNoticeEvent ("overwrite question failed: "+$_.Exception.Message)
        throw
    }
}
if ($Message) {
    # Keep SKILL source ASCII; resolve filename/path diagnostics to Chinese here.
    if ($Message -ceq 'LR_INVALID_BOARD_NAME') {
        $Message="BRD 檔名含有目前不支援的字元。`r`n`r`n主檔名允許：英文字母 A–Z／a–z、數字 0–9、底線 _、連字號 -、中間半形空格（可連續）。`r`n例如：ABC Rev A.brd、ABC_5_0.brd。`r`n`r`n目前不支援句點 .、中文、括號或其他特殊字元；也不可有開頭、結尾空格或全形空格。`r`n副檔名 .brd 不計入主檔名。`r`n`r`n請另存符合規則的 BRD 後再執行。此次未開始分析或匯出。"
    } elseif ($Message -ceq 'LR_INVALID_PATH') {
        $Message="BRD 或工具的完整路徑含有不支援的字元。`r`n`r`n請移除路徑中的百分號 %、驚嘆號 !、雙引號及換行字元，再重新執行。`r`n此次未開始分析或匯出。"
    }
    $shown=Show-LengthNotice $Message ([bool]$Failure)
    if (!$shown) {
        try { [void](Read-Host 'Notification could not be displayed. Press Enter to close this window') }
        catch { Write-Warning 'Console input unavailable; see the notification log.' }
        exit 1
    }
}
