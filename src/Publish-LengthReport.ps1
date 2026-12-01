# Windows PowerShell 5.1. Only final XLSX goes in length; all work stays in the run folder.
[CmdletBinding()]
param([Parameter(Mandatory=$true)][string]$JobDirectory)
$ErrorActionPreference='Stop'
Set-StrictMode -Version 2.0
$exitCode=0;$mutex=$null;$ownsMutex=$false;$noticeReady=$false
function Write-Status([string]$State,[string]$Detail) {
    [IO.File]::WriteAllLines((Join-Path $JobDirectory 'publish.status'),@($State,$Detail),[Text.Encoding]::UTF8)
}
try {
    . (Join-Path $PSScriptRoot 'Notify-LengthReport.ps1') -LogPath (Join-Path $JobDirectory 'notification.log')
    $noticeReady=$true
    . (Join-Path $PSScriptRoot 'LengthReport-Files.ps1')
    $JobDirectory=(Get-Item -LiteralPath $JobDirectory).FullName
    Write-Status 'validating' 'Validating the four HTML exports.'
    $request=[IO.File]::ReadAllLines((Join-Path $JobDirectory 'request.txt'),[Text.Encoding]::Default)
    if ($request.Count -ne 3 -or $request[2] -notmatch '^\d+$') { throw '匯出請求格式不正確，請重新執行匯出。' }
    if ($request[1] -notmatch '^[A-Za-z0-9_-]+(?: +[A-Za-z0-9_-]+)*\z') { throw 'BRD 主檔名只允許英文字母、數字、底線 _、連字號 -、中間半形空格（可連續）；不支援句點、中文或其他特殊字元，也不可有開頭或結尾空格。副檔名 .brd 不計入主檔名。' }
    $marker=[IO.File]::ReadAllText((Join-Path $JobDirectory 'replay.finished')).Trim()
    if ($marker -cne $request[2]) { throw 'Replay marker does not match the request.' }
    . (Join-Path $PSScriptRoot 'LengthReport-Routing.ps1')
    $routing=Read-LengthRouting $JobDirectory $request[1]
    $approval=[IO.File]::ReadAllText((Join-Path $JobDirectory 'routing_decision.txt')).Trim()
    if ($approval -notin 'continue-strict','continue-draft') { throw 'Routing preflight was not approved.' }
    $draft=$approval -eq 'continue-draft'
    if ($draft -ne ($routing.State -in 'incomplete','no-path')) { throw 'Routing decision does not match snapshot.' }
    $routingWarning=Get-LengthRoutingBanner $routing
    $replaySeconds=((Get-Item -LiteralPath (Join-Path $JobDirectory 'replay.finished')).LastWriteTimeUtc-(Get-Item -LiteralPath (Join-Path $JobDirectory 'request.txt')).LastWriteTimeUtc).TotalSeconds
    [IO.File]::WriteAllText((Join-Path $JobDirectory 'stage_timing.txt'),("Native replay elapsed (includes queue, Analyze and HTML export; not independent completion proof): {0:0.0} s" -f $replaySeconds),[Text.Encoding]::UTF8)
    $htmlFolder=Join-Path $JobDirectory 'html'
    $expected=[ordered]@{
        '01_MinMax.html'='Min/Max Propagation Delays'
        '02_TotalEtch.html'='Total Etch Length'
        '03_DifferentialPair.html'='Differential Pair'
        '04_RelativeDelay.html'='Relative Propagation Delay'
    }
    $files=@(Get-ChildItem -LiteralPath $htmlFolder -File | Where-Object {$_.Extension -in '.htm','.html'})
    if ($files.Count -ne 4) { throw "Expected four HTML files, found $($files.Count)." }
    foreach ($entry in $expected.GetEnumerator()) {
        $path=Join-Path $htmlFolder $entry.Key
        $text=[IO.File]::ReadAllText($path)
        $match=[regex]::Match($text,'Worksheet Name\s*:\s*([^<]+)')
        if (!$match.Success) { throw "Worksheet identity missing: $($entry.Key)" }
        $title=$match.Groups[1].Value.Trim().Split('\')[-1]
        if ($title -cne $entry.Value) { throw "Wrong worksheet: $($entry.Key)" }
    }
    $boardFolder=[IO.Path]::GetDirectoryName($request[0])
    if (![IO.Path]::IsPathRooted($boardFolder) -or !(Test-Path -LiteralPath $request[0] -PathType Leaf)) { throw 'The original BRD path is unavailable.' }
    $outputFolder=Join-Path $boardFolder 'length'
    New-Item -ItemType Directory -Path $outputFolder -Force | Out-Null
    $sha=[Security.Cryptography.SHA256]::Create()
    try { $hash=[BitConverter]::ToString($sha.ComputeHash([Text.Encoding]::UTF8.GetBytes($outputFolder.ToUpperInvariant()))).Replace('-','') }
    finally { $sha.Dispose() }
    $mutex=New-Object Threading.Mutex($false,('LengthReport_'+$hash))
    try { $ownsMutex=$mutex.WaitOne(0) } catch [Threading.AbandonedMutexException] { $ownsMutex=$true }
    if (!$ownsMutex) { throw 'Another export is publishing into this length folder. Wait for it to finish, then retry.' }
    $choice=Select-LengthTarget $outputFolder $request[1] $draft
    Write-Status 'converting' ("Creating and verifying workbook; final destination: $($choice.Path)")
    $converter=Join-Path $PSScriptRoot 'Convert-LengthReport.ps1'
    $outputName=$request[1]+'_length.xlsx'
    $staged=Join-Path $JobDirectory $outputName
    $powerShell=Join-Path $PSHOME 'powershell.exe'
    if (!(Test-Path -LiteralPath $powerShell)) { $powerShell=Join-Path $PSHOME 'pwsh' }
    if (!(Test-Path -LiteralPath $powerShell -PathType Leaf)) { throw 'PowerShell executable not found.' }
    & $powerShell -NoLogo -NoProfile -ExecutionPolicy Bypass -File $converter -InputFolder $htmlFolder -OutputFolder $JobDirectory -ExpectedBoardName $request[1] -OutputName $outputName -RequireAll -RequireAnalysisResults -RoutingJobDirectory $JobDirectory
    if ($LASTEXITCODE -ne 0) {
        $log=Join-Path $JobDirectory 'conversion_log.txt'
        $reason=''
        if (Test-Path -LiteralPath $log) { $reason=([IO.File]::ReadAllLines($log) | Where-Object { $_ -like 'FAILED:*' } | Select-Object -Last 1) }
        throw "Excel 轉檔或來源結果檢查未通過。$reason`r`n請查看 conversion_log.txt 與 analysis_summary.txt。"
    }
    Publish-LengthFile $staged $choice
    Write-Status 'succeeded' ("Saved: $($choice.Path)`r`nRouting: $routingWarning`r`nAll source values, colors and indents verified. Analyze completion is not independently signaled.")
    Write-Host "Saved: $($choice.Path)"
    $mutex.ReleaseMutex();$ownsMutex=$false
    $shown=Wait-LengthProgressResult $JobDirectory 'succeeded'
    if (!$shown) { $shown=Show-LengthNotice ("成功匯出線長表。`r`n`r`n$($choice.Path)`r`n`r`n$routingWarning") $false }
    if (!$shown) {
        Write-Warning 'Excel was exported; result UI unavailable. See publish.status and notification.log.'
    }
} catch {
    $exitCode=1
    $failureReason=$_.Exception.Message
    $message=$failureReason+"`r`n"+$_.InvocationInfo.PositionMessage
    Write-Host "LengthReport failed: $message"
    try { Write-Status 'failed' $message } catch { Write-Warning 'Cannot write publish.status.' }
    if ($ownsMutex -and $mutex) { $mutex.ReleaseMutex();$ownsMutex=$false }
    if ($noticeReady) {
        $shown=Wait-LengthProgressResult $JobDirectory 'failed'
        if (!$shown) { $shown=Show-LengthNotice ("線長表匯出失敗。`r`n`r`n$failureReason`r`n`r`n診斷資料：$JobDirectory") $true }
        if (!$shown) {
            Write-Warning 'Result UI unavailable. See publish.status and notification.log.'
        }
    }
} finally {
    if ($ownsMutex -and $mutex) { $mutex.ReleaseMutex() }
    if ($mutex) { $mutex.Dispose() }
}
exit $exitCode
