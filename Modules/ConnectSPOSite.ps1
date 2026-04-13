function ConnectSPOSite() {

    # 設定ファイルの記述に従い、 Connect-PnPOnline コマンドを実行する。
    # 失敗した場合は、設定した回数だけリトライする。

    $ret = $null

    . {

        # SPO接続リトライ回数（デフォルト）
        $RetrySPOConnection_Number = 3
        # SPO接続リトライ間隔（秒）（デフォルト）
        $RetrySPOConnection_Delay = 20

        $cnt = 1
        while ( $cnt -le $RetrySPOConnection_Number) {
            if ( $cnt -gt 1) {
                Logging "info" "SPOへの接続をリトライします（ $cnt 回目）" $LogDir
                Start-Sleep -s $RetrySPOConnection_Delay
            }
            try {
                $SPOConnection = Connect-PnPOnline -Url $SiteUrl -Credentials $O365Cread -ReturnConnection -ErrorAction Stop
                $ret = $SPOConnection
                break
            } catch {
                Logging "warn" "SPOへの接続に失敗しました（ $cnt 回目） 詳細: $($error[0] | Out-String) " $LogDir
            }
            $cnt++
            if ($cnt -gt $RetrySPOConnection_Number) {
                Logging "error" "SPOへの接続失敗回数が上限に達しました（ $RetrySPOConnection_Number 回）" $LogDir
            }
        }

    } | Out-Null

    if( !$ret ) {
        throw "Function: ConnectSPOSite でSPOへの接続に失敗しました"
    }

    return $ret

}
