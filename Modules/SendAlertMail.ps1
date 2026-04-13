function SendAlertMail ([string]$MailBody) {

    # メール送信設定（デフォルト設定）
    # 宛先
    $ToAddress   = "ci_mng_sysadmin@asahi.com"
    #送信者
    $FromAddress = "ci_mng_sysadmin@asahi.com"

    # 設定ファイルに設定がある場合は変更
    if ( !(Test-Path Variable:$MailTo) ) {
        $ToAddress = $MailTo
    }

    if ( !(Test-Path Variable:$MailFrom) ) {
        $FromAddress = $MailFrom
    }

    #SMTPサーバー
    $SmtpServer = 'mx-int01.asahi-np.co.jp'
    #文字コード
    $Encoding = "UTF8"
    #重要度
    $Priority = "Normal"
    #メールタイトル
    $MailSubject = "【社内情報】[自動通知]オブジェクト管理ツールエラーログ抽出ツールでエラーが発生"

    Send-MailMessage -To $ToAddress -From $FromAddress -SmtpServer $SmtpServer -Subject $MailSubject -Body $MailBody -Priority $Priority -Encoding ([System.Text.Encoding]::$Encoding)

}
