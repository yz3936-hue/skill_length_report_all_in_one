# Publication helpers. No UI or CAD dependencies except the overwrite question.
function Length-Suffix([int]$Index) {
    if ($Index -lt 1) { throw 'Suffix index must be positive.' }
    $s=''
    while ($Index -gt 0) {
        $Index--; $s=([char](65+($Index%26))).ToString()+$s
        $Index=[int][Math]::Floor($Index/26)
    }
    return $s
}
function Assert-LengthWritable([string]$Path) {
    $stream=$null
    try { $stream=[IO.File]::Open($Path,[IO.FileMode]::Open,[IO.FileAccess]::ReadWrite,[IO.FileShare]::None) }
    catch {
        $cause=$_.Exception
        while ($cause.InnerException) { $cause=$cause.InnerException }
        $code=$cause.HResult -band 65535
        if ($code -eq 32 -or $code -eq 33) {
            throw "目前檔案使用中，無法覆蓋：$Path`r`n請關閉 Excel 中的這份檔案後重試，或在覆蓋詢問時選「否」另存新檔。原檔已保留。"
        }
        if ($cause -is [UnauthorizedAccessException] -or $code -eq 5) {
            throw "沒有權限覆蓋檔案，或檔案為唯讀：$Path`r`n請檢查權限／唯讀設定，或選「否」另存。原檔已保留。"
        }
        throw
    } finally { if ($stream) { $stream.Dispose() } }
}
function Select-LengthTarget([string]$Folder,[string]$BoardName,[bool]$Draft=$false) {
    if ($BoardName -notmatch '^[A-Za-z0-9_-]+(?: +[A-Za-z0-9_-]+)*\z') { throw 'BRD 主檔名只允許英文字母、數字、底線 _、連字號 -、中間半形空格（可連續）；不支援句點、中文或其他特殊字元，也不可有開頭或結尾空格。副檔名 .brd 不計入主檔名。' }
    $stem=$BoardName+'_length'
    if ($Draft) { $stem+='_DRAFT' }
    $base=Join-Path $Folder ($stem+'.xlsx')
    if ([IO.Directory]::Exists($base)) { throw "Output filename is a directory: $base" }
    if (![IO.File]::Exists($base)) { return [pscustomobject]@{Path=$base;Overwrite=$false;Length=0;Ticks=0} }
    if (Show-LengthOverwriteQuestion $base) {
        Assert-LengthWritable $base
        $info=Get-Item -LiteralPath $base
        return [pscustomobject]@{Path=$base;Overwrite=$true;Length=$info.Length;Ticks=$info.LastWriteTimeUtc.Ticks}
    }
    for ($i=1;$i -lt [int]::MaxValue;$i++) {
        $path=Join-Path $Folder ($stem+'_'+(Length-Suffix $i)+'.xlsx')
        if (![IO.File]::Exists($path) -and ![IO.Directory]::Exists($path)) { return [pscustomobject]@{Path=$path;Overwrite=$false;Length=0;Ticks=0} }
    }
    throw 'No available output filename.'
}
function Publish-LengthFile([string]$Staged,$Choice) {
    if (![IO.File]::Exists($Staged)) { throw "Verified workbook is missing: $Staged" }
    if ($Choice.Overwrite) {
        Assert-LengthWritable $Choice.Path
        $current=Get-Item -LiteralPath $Choice.Path -ErrorAction Stop
        if ($current.Length -ne $Choice.Length -or $current.LastWriteTimeUtc.Ticks -ne $Choice.Ticks) { throw 'The existing workbook changed after the overwrite question. Export stopped; retry.' }
        # Atomic replacement keeps the old workbook if the operation fails.
        $backup=Join-Path ([IO.Path]::GetDirectoryName($Staged)) ('previous-'+[Guid]::NewGuid().ToString('N')+'.xlsx')
        try { [IO.File]::Replace($Staged,$Choice.Path,$backup) }
        catch {
            # A file may become locked after the preflight check.
            Assert-LengthWritable $Choice.Path
            throw
        }
    } else { [IO.File]::Move($Staged,$Choice.Path) }
}
