[CmdletBinding()]
param([string]$RoutingDirectory,[switch]$RunRoutingPreflight)
function Read-LengthRouting([string]$Directory,[string]$ExpectedBoard) {
    $path=Join-Path $Directory 'routing_state.txt'
    $v=@([IO.File]::ReadAllLines($path))
    if ($v.Count -ne 6 -or $v[0] -cne 'LRROUTING1' -or $v[1] -cne $ExpectedBoard -or
        $v[2] -notin 'unknown','no-disconnected','incomplete','no-path') { throw 'Invalid routing snapshot or board mismatch.' }
    $counts=@()
    foreach ($s in $v[3..5]) {
        $n=0
        if (![int]::TryParse($s,[ref]$n)) { throw 'Invalid routing counts.' }
        $counts+= $n
    }
    if ($v[2] -eq 'unknown') {
        if (@($counts | Where-Object {$_ -ne -1}).Count) { throw 'Invalid unknown routing snapshot.' }
    } else {
        if ($counts[0] -le 0 -or $counts[1] -lt 0 -or $counts[1] -gt $counts[0] -or $counts[2] -lt 0) { throw 'Invalid routing counts.' }
        if (($v[2] -eq 'no-disconnected' -and $counts[1] -ne 0) -or
            ($v[2] -in 'incomplete','no-path' -and $counts[1] -le 0) -or
            ($v[2] -eq 'no-path' -and $counts[2] -ne 0) -or
            ($v[2] -eq 'incomplete' -and $counts[2] -eq 0)) { throw 'Inconsistent routing snapshot.' }
    }
    return [pscustomobject]@{State=$v[2];Nets=$counts[0];Disconnected=$counts[1];Paths=$counts[2];Board=$v[1]}
}
function Get-LengthRoutingBanner($Routing) {
    if ($Routing.State -in 'incomplete','no-path') {
        return "草稿：配線未完成／分析結果未確認；$($Routing.Disconnected) 個 Net 有多個連線分支。空白值保留，不代表零。"
    }
    if ($Routing.State -eq 'unknown') { return '警告：無法取得配線狀態；分析結果未確認，不代表配線已完成。' }
    return 'LengthReport V22 | 未偵測到多分支 Net；不代表 DRC、配線或分析已完整驗證。'
}
function Confirm-LengthRouting($r) {
        $decision='continue-strict'
        if ($r.State -ne 'no-disconnected') {
            if ($r.State -eq 'unknown') {
                $text="無法取得此板檔的配線狀態，不能判定是否已配線完成。`r`n`r`n是否繼續？原本缺值攔截仍啟用。"
            } else {
                $prefix='此板檔仍有未連通的 Net。'
                if ($r.State -eq 'no-path') { $prefix='此板檔仍有未連通的 Net，且未偵測到 Net 所屬 path 物件；可能尚未開始配線。' }
                $text=$prefix+"`r`n`r`nNet 總數：$($r.Nets)`r`n多分支 Net：$($r.Disconnected)`r`n`r`n是否仍要匯出草稿？`r`n草稿將標註配線未完成；即使 Relative Delay 缺值也可能發布，不代表 Analyze 已成功。`r`n不適合作為完整線長驗證報表。選「否」取消。"
            }
            $answer=Show-LengthMessage $text '線長表－配線狀態警告' 'YesNo' 'Warning' 'Button2'
            if ($answer.ToString() -ne 'Yes') { $decision='cancel' }
            elseif ($r.State -in 'incomplete','no-path') { $decision='continue-draft' }
        }
        return $decision
}
if ($RunRoutingPreflight) {
    $ErrorActionPreference='Stop'
    try {
        . (Join-Path $PSScriptRoot 'Notify-LengthReport.ps1') -LogPath (Join-Path $RoutingDirectory 'notification.log')
        $request=@([IO.File]::ReadAllLines((Join-Path $RoutingDirectory 'request.txt')))
        if ($request.Count -ne 3) { throw 'Invalid routing preflight request.' }
        $r=Read-LengthRouting $RoutingDirectory $request[1]
        $decision=Confirm-LengthRouting $r
        [IO.File]::WriteAllText((Join-Path $RoutingDirectory 'routing_decision.txt'),$decision,[Text.Encoding]::ASCII)
        Write-LengthNoticeEvent ("routing preflight: state=$($r.State); decision=$decision; disconnected=$($r.Disconnected)")
    } catch {
        Write-Host ("Routing preflight failed; export not approved: "+$_.Exception.Message)
        exit 1
    }
}
