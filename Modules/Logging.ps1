function Logging ($type,$message,$outpath) {
    # ログフォルダがーが存在しない場合は作成する
    if(!(Test-Path $outpath)) {
        New-Item $outpath -Type Directory
    }
    $logdate = Get-Date -Format "yyyy-MM-dd"
    $logfile = $logdate + ".log"
    $logfile = Join-Path $outpath $logfile
    $logtime = Get-Date -Format "yyyy-MM-dd HH:mm:ss.fff"
    $log = $logtime,$type,$message
    [string]::Join("`t",$log)|Add-Content $logfile -Encoding Default
}

function LogRotate ($outpath) {
    # ログ保持期間（日）
    $Period = "14"

    # ログフォルダがーが存在しない場合は終了
    if(!(Test-Path $outpath)) {
        return
    }
    Get-ChildItem $outpath | Where-Object { $_.Name -match "^\d{4}-\d{2}-\d{2}.log$" } | ForEach-Object {
        $_.Name -match "^(.*?).log$"
        if ( [DateTime]$Matches[1] -lt (Get-Date).AddDays(-1 * $Period) ) {
            Remove-Item $_.FullName
            Logging "info" "保持期間を過ぎた実行ログファイル $($_.FullName) を削除しました" $outpath
        }
    }
}
