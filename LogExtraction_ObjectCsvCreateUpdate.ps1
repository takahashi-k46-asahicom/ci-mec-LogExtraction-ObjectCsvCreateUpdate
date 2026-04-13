################################################################################
# プログラム名 : LogExtraction_ObjectCsvCreateUpdate.ps1
# 作成者 : 山本
# 作成日 : 2021/07/08
# 更新日 : 2021/07/24
#
# 概要: オブジェクト管理ツールエラーログ抽出ツール
# オブジェクト管理ツール（JBS製）のログファイルからエラーレコード（"ERROR"、"WARN"を含む行）のみを抽出してツールサイトごとに分割する。
# その後、ツールサイトにある規定の名前のドキュメントライブラリーにアップロードする。（ライブラリーが存在しない場合は作成する。）
#
#################################################################################
param(
    [parameter(Mandatory = $false)][switch]$NoSPOSiteConnection
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "stop"
$WarningPreference = "Continue"
$VerbosePreference = "Continue"
$DebugPreference = "Continue"



######################################################################
### 処理実行
######################################################################

###
### 前処理
###

# カレント
[string]$global:CurrentFile = Split-Path -Leaf $PSCommandPath
$actionName = [string]$global:CurrentFile
[string]$global:CurrentDirectory = $PSScriptRoot
Set-Location $global:CurrentDirectory
$timestamp = Get-Date -Format "yyyyMMdd-HHmmss"

Write-Verbose "$actionName Start"

# 設定ファイル読み込み
$confDir = Join-Path $CurrentDirectory "Config"
#$confFiles = Get-ChildItem $confDir | Where-Object { $_.Name -like "*.ps1" }
$confFiles = @(
    "config.ps1"
)
foreach ( $confFile in $confFiles ) {
    . (Join-Path $confDir $confFile)
}

# モジュール読み込み
$modDir = Join-Path $CurrentDirectory "Modules"
$modFiles = Get-ChildItem $modDir | Where-Object { $_.Name -like "*.ps1" }
foreach ( $modFile in $modFiles ) {
    . (Join-Path $modDir $modFile)
}

# 実行ログファイルを出力するディレクトリー
$LogDir = Join-Path $PSScriptRoot "Logs";

# アップロード済みエラーログを取り置くディレクトリー
$ErrorLogs_Uploaded = Join-Path $PSScriptRoot "ErrorLogs_Uploaded";

# エラーログを一時的に保管する作業ディレクトリー
$WKDIR = Join-Path $PSScriptRoot "WKDIR";

###
### 本処理
###

# ミューテックスの作成
$mutex = New-Object System.Threading.Mutex -ArgumentList $false, "Global\$actionName"
# ミューテックスが作成されている場合は終了する
if ( !$mutex.WaitOne(0, $false) ) {
    Logging "info" "[オブジェクト管理ツールエラーログ抽出ツール]【起動】実行中のため今回の処理はスキップ" $LogDir
    exit
} else {
    Logging "info" "[オブジェクト管理ツールエラーログ抽出ツール]【起動】" $LogDir
}

# 作業ディレクトリーにログファイル（.log）が残っていた場合は削除する
Get-ChildItem -Path $WKDIR | Where-Object { $_.PSIsContainer } | ForEach-Object { 
    Get-ChildItem -Path $_.FullName | Where-Object { $_.Extension -eq '.log' } | ForEach-Object {
        Logging "info" "作業ディレクトリーに残っているログファイルを削除します ファイル名: $($_.FullName)" $LogDir
        Remove-Item -Path $_.FullName
    }
}

# オブジェクト管理ツールログフォルダーから、指定した条件に従いログファイルを取得
$OMTLog = Get-ChildItem -Path $OMTLogDirPath | Where-Object { $_.Name -match $OMTLogFilePattern } 
# ログファイルが見つからなかった場合は終了する
if (!$OMTLog) {
    Logging "info" "オブジェクト管理ツールログフォルダー（Path: $($OMTLogDirPath) ）では、指定条件に一致するログファイルが見つかりませんでした。処理を終了します" $LogDir
} else {
    # ログファイルを読み込む
    Logging "info" "オブジェクト管理ツールログファイルを読み込みます ファイル名: $($OMTLog.FullName -join ", ")" $LogDir
    $OMTLogContent = $OMTLog | Get-Content

    # ログファイルからエラーレコード（"ERROR"または"WARN"を含む、かつ、行頭がログルールに則りyyyy年MM月dd日 hh:mm:ss.MMMMとなっているもの）を抽出する
    $ERRs = $OMTLogContent | Select-String -Pattern "\tERROR\t", "\tWARN\t", "\tFATAL\t" | Select-String -Pattern "^\d{4}年\d{2}月\d{2}日 \d{2}:\d{2}:\d{2}.\d{3}"
    if (!$ERRs) {
        Logging "info" "オブジェクト管理ツールログファイルにエラーレコードが見つかりませんでした。処理を終了します" $LogDir
    } else {
        # エラーレコードごとに、エラーが発生したツールサイトを特定。サイトごとに分けてファイルに出力。
        Logging "info" "エラーをツールサイトごとに分割出力する処理を開始します" $LogDir
        $ERRs | ForEach-Object { 
            # ユーザーに通知しないメッセージが設定されている場合、該当するものは出力対象外
            if ( $ExceptionMSGs ) {
                if ( $_.Line | Select-String -Pattern $ExceptionMSGs) {
                    if ( $LogLevel -eq "debug" ) {
                        Logging "debug" "ユーザーに通知しないメッセージに該当するため、スキップします。対象メッセージ: $($_.Line)" $LogDir
                    }
                    return
                }
            }
            $INFO_SPOSiteConnect = ($OMTLogContent[0..$($_.LineNumber -1 )] | Select-String -Pattern "SharePointに接続します。-> URL：")[-1]
            # ツールサイトのURLから部門コードを特定
            $OMTSiteUrlPattern = $SPOSiteRootURL + "sys-obj-" + '(.*?)\s+'
            if ( !($INFO_SPOSiteConnect -match $OMTSiteUrlPattern) ) {
                Logging "warn" "オブジェクト管理ツールサイトのURLから部門コードの特定に失敗しました。対象メッセージ: $($_.Line)" $LogDir
                return
            }
            $DepCode = $Matches[1]
            # エラー出力フォルダーを決定（作業ディレクトリー内にある、名前が部門コードになっているフォルダー）
            $DepDir = Join-Path $WKDIR $DepCode
            # エラー出力フォルダーが存在しない場合は作成する
            if (!(Test-Path $DepDir)) {
                if ( $LogLevel -eq "debug" ) {
                    Logging "debug" "エラー出力フォルダーが存在しないため、作成します。フォルダー名: $($DepDir)" $LogDir
                }
                New-Item $DepDir -Type Directory
            }
            # エラーメッセージから日にちを抽出し、yyyyMMddの形にする
            $_.Line -match "^(\d{4})年(\d{2})月(\d{2})日"
            $ErrorDate = $Matches[1] + $matches[2] + $matches[3]
            # エラー出力ファイルを決定（エラー出力フォルダー内に"Errors_yyyyMMdd.log"ファイルを作成）
            $ErrorTextFileName = "Errors_$($ErrorDate).log"
            $ErrorTextFilePath = Join-Path $DepDir $ErrorTextFileName
            # エラーメッセージをエラー出力ファイルに書き出し
            $_.Line | Add-Content $ErrorTextFilePath -Encoding Default
        }
        Logging "info" "エラーをツールサイトごとに分割出力する処理を完了しました" $LogDir

        # エラー出力ファイルを、アップロード済みエラー出力ファイルと比較し、差分が発生していない場合は削除する（アップロード対象としない）
        # 作業ディレクトリー内にあるフォルダー（名前が部門コードになっている）ごとに処理
        Logging "info" "エラー出力ファイルを、アップロード済みエラー出力ファイルと比較する処理を開始します" $LogDir
        Get-ChildItem $WKDIR | Where-Object { $_.PSIsContainer } | ForEach-Object {
            $DepCode = $_.Name
            $DepDir_Uploaded = Join-Path $ErrorLogs_Uploaded $DepCode
            Get-ChildItem $_.FullName | ForEach-Object {
                $ErrorTextFilePath_Uploaded = Join-Path $DepDir_Uploaded $_.Name
                # アップロード済みエラー出力ファイルに、同名のファイルが存在するか。
                if ( Test-Path $ErrorTextFilePath_Uploaded ) {
                    # アップロード済みエラー出力ファイルに、同名のファイルが存在する場合、差分が発生しているか。
                    $ErrorTextFileContent = Get-Content $ErrorTextFilePath_Uploaded
                    if ( !(Compare-Object ( Get-Content $_.FullName ) $ErrorTextFileContent) ) {
                        # 差分が発生していないため、エラー出力ファイルを削除する（アップロード対象としない）
                        Logging "info" "差分が発生していないため、エラー出力ファイルを削除します ファイル名: $($_.FullName)" $LogDir
                        Remove-Item -Path $_.FullName
                        return
                    }
                    if ( $LogLevel -eq "debug" ) {
                        Logging "debug" "エラー出力ファイルに差分が発生しています ファイル名: $($_.FullName)" $LogDir
                    }
                    return
                }
                if ( $LogLevel -eq "debug" ) {
                    Logging "debug" "エラー出力ファイルは新規に作成されました ファイル名: $($_.FullName)" $LogDir
                }
                return
            }
            # 対象フォルダーが空になっていたら削除する
            if (!(Get-ChildItem -Path $_.FullName)) {
                Logging "info" "対象フォルダーが空になったため削除します フォルダー名: $($_.FullName)" $LogDir
                # フォルダー内に'Thumbs.db'が残っていると削除できないので先に削除
                Get-ChildItem $_.FullName -Include Thumbs.db -Recurse -Force | Remove-Item -Force
                Remove-Item $_.FullName
            }
        }
        Logging "info" "エラー出力ファイルの比較処理が完了しました" $LogDir

        # 作業ディレクトリー内に残っているエラー出力ファイルを、オブジェクト管理ツールサイトのドキュメントライブラリーにアップロードする
        # 作業ディレクトリー内にあるフォルダー（名前が部門コードになっている）ごとに処理
        $ERRFolders = Get-ChildItem $WKDIR | Where-Object { $_.PSIsContainer } 
        if (!$ERRFolders) {
            Logging "info" "オブジェクト管理ツールサイトのドキュメントライブラリーにアップロードする対象ファイルがありません" $LogDir
        }
        $ERRFolders | ForEach-Object {
            $FolderName = $_.Name
            $FolderFullName = $_.FullName
            Logging "info" "オブジェクト管理ツールサイトのドキュメントライブラリーへのアップロード処理を開始します フォルダー名: $($_.Name)" $LogDir
            if ($NoSPOSiteConnection) {
                Logging "info" "（NoSPOSiteConnectionオプション）オブジェクト管理ツールサイトにアクセスしないオプションが有効のため、アップロード処理を中断します" $LogDir
                return
            }
            $LogFiles = Get-ChildItem $_.FullName | Where-Object { $_.Extension -eq '.log' } 
            if ( !$LogFiles ) {
                Logging "info" "フォルダーにアップロード対象のファイル（.logファイル）がありません。アップロード処理を中断します" $LogDir
                return
            }
            if ( !(Test-Path Variable:ErrorLibTitle) ) {
                throw "エラーログのアップロード先ドキュメントライブラリーの表示名が指定されていません"
            }
            if ( !$ErrorLibTitle ) {
                throw "エラーログのアップロード先ドキュメントライブラリーの表示名が無です"
            }
            if ( !(Test-Path Variable:ErrorLibFolderName) ) {
                throw "エラーログのアップロード先ドキュメントライブラリーのパスが指定されていません"
            }
            if ( !$ErrorLibFolderName ) {
                throw "エラーログのアップロード先ドキュメントライブラリーのパスが無です"
            }
            try {
                # 部門コード（フォルダー名）に従い、オブジェクト管理ツールサイトのURLを決定
                $SiteUrlLeaf =  "sys-obj-" + $_.Name
                $SiteUrl = $SPOSiteRootURL + $SiteUrlLeaf
                # SPO接続
                $SPOConnection = ConnectSPOSite

                # Get-PnPList処理
                # 接続に失敗する場合はリトライ
                # SPO接続リトライ回数（デフォルト）
                $RetrySPOConnection_Number = 3
                # SPO接続リトライ間隔（秒）（デフォルト）
                $RetrySPOConnection_Delay = 20
                $cnt = 1
                while ( $cnt -le $RetrySPOConnection_Number) {
                    if ( $cnt -gt 1) {
                        Logging "info" "Get-PnPList の実行をリトライします（ $cnt 回目）" $LogDir
                        Start-Sleep -s $RetrySPOConnection_Delay
                    }
                    try {
                        # ドキュメントライブラリー（表示名が規定のもの）の存在を確認。1つだけヒットする想定
                        $ErrorLib = Get-PnPList -Connection $SPOConnection | Where-Object { $_.Title -eq $ErrorLibTitle }
                        # ライブラリーが存在しない場合は作成し、再度存在を確認
                        if(($ErrorLib | Measure-Object).Count -eq '0') {
                            Logging "info" "オブジェクト管理ツールサイト（サイトURL: $($SiteUrl)）上にドキュメントライブラリー（表示名: $($ErrorLibTitle) ）が存在しません" $LogDir
                            New-PnPList -Connection $SPOConnection -Title $ErrorLibTitle -Url $ErrorLibFolderName -Template DocumentLibrary -OnQuickLaunch
                            Logging "info" "オブジェクト管理ツールサイト（サイトURL: $($SiteUrl)）上にドキュメントライブラリー（表示名: $($ErrorLibTitle) ）を新規作成しました" $LogDir
                            $ErrorLib = Get-PnPList -Connection $SPOConnection | Where-Object { $_.Title -eq $ErrorLibTitle }
                        }
                        break
                    } catch {
                        Logging "warn" "Get-PnPList の実行に失敗しました（ $cnt 回目） 詳細: $($error[0] | Out-String) " $LogDir
                    }
                    $cnt++
                    if ($cnt -gt $RetrySPOConnection_Number) {
                        throw "Get-PnPList の実行失敗回数が上限に達しました（ $RetrySPOConnection_Number 回）"
                    }
                }
                # 検出数をチェック
                if(($ErrorLib | Measure-Object).Count -ne '1') {
                    throw "オブジェクト管理ツールサイト（サイトURL: $($SiteUrl)）上のドキュメントライブラリー（表示名: $($ErrorLibTitle) ）の検出数が異常値です。検出数: $(($ErrorLib | Measure-Object).Count)"
                }
                # ドキュメントライブラリーでない場合はエラー終了
                if($ErrorLib.BaseType -ne 'DocumentLibrary') {
                    throw "オブジェクト管理ツールサイト（サイトURL: $($SiteUrl)）上のリスト（表示名: $($ErrorLibTitle) ）BaseTypeはDocumentLibraryではありません"
                }
                # ドキュメントライブラリーのURLが想定通りでない場合はエラー終了
                if($ErrorLib.RootFolder.ServerRelativeUrl -ne (　'/sites/' + $SiteUrlLeaf + '/' + $ErrorLibFolderName)) {
                    throw "オブジェクト管理ツールサイト（サイトURL: $($SiteUrl)）上のドキュメントライブラリー（表示名: $($ErrorLibTitle) ）のURLが想定外です。URL: $($ErrorLib.RootFolder.ServerRelativeUrl)"
                }

                # 対象フォルダー内のログファイル（.log）をドキュメントライブラリーにアップロード
                $LogFiles | ForEach-Object {
                    Logging "info" "対象フォルダー内のログファイルをアップロードします。ファイル名: $($_.FullName)" $LogDir
                    # アップロードに失敗する場合はリトライ
                    # SPO接続リトライ回数（デフォルト）
                    $RetrySPOConnection_Number = 3
                    # SPO接続リトライ間隔（秒）（デフォルト）
                    $RetrySPOConnection_Delay = 20
                    $cnt = 1
                    while ( $cnt -le $RetrySPOConnection_Number) {
                        if ( $cnt -gt 1) {
                            Logging "info" "Add-PnPFile の実行をリトライします（ $cnt 回目）" $LogDir
                            Start-Sleep -s $RetrySPOConnection_Delay
                        }
                        try {
                            $res = Add-PnPFile -Connection $SPOConnection -Path $_.FullName -Folder $ErrorLibFolderName
                            Logging "info" "Add-PnPFile の実行に成功しました。対象ファイル: $($_.FullName)" $LogDir
                            break
                        } catch {
                            Logging "warn" "Add-PnPFile の実行に失敗しました（ $cnt 回目） 詳細: $($error[0] | Out-String) " $LogDir
                        }
                        $cnt++
                        if ($cnt -gt $RetrySPOConnection_Number) {
                            throw "Add-PnPFile の実行失敗回数が上限に達しました（ $RetrySPOConnection_Number 回）"
                        }
                    }
                }
                # ドキュメントライブラリーに残っている古いログファイルは削除
                try {
                    Logging "info" "ドキュメントライブラリー上の古いアイテムの削除を開始します" $LogDir
                    $ErrorLibItemValues = (Get-PnPListItem -Connection $SPOConnection -List $ErrorLib.Id.Guid).FieldValues | Where-Object { $_.Modified -le (Get-Date).AddDays(-1 * $LogKeepPeriod)}
                    if ( !$ErrorLibItemValues ) {
                        Logging "info" "ドキュメントライブラリー上に、最終更新日時から $($LogKeepPeriod) 日経過したアイテムはありません" $LogDir
                    }
                    $ErrorLibItemValues | ForEach-Object {
                        Logging "info" "ドキュメントライブラリー上の、最終更新日時から $($LogKeepPeriod) 日経過したアイテムを削除します ID: $($_.ID) ファイルパス: $($_.FileRef)" $LogDir
                        Remove-PnPListItem -Connection $SPOConnection -List $ErrorLib.Id.Guid -Identity $_.ID -Force
                    }
                } catch {
                    Logging "warn" "ドキュメントライブラリー上の古いアイテムの削除に失敗しました 詳細: $($error[0].exception)" $LogDir
                }
            } catch {
                $err = "オブジェクト管理ツールサイトのドキュメントライブラリーへのアップロード処理に失敗しました 詳細: $($error[0].exception)"
                Logging "error" $err $LogDir
                SendAlertMail $err
                # アップロード処理に失敗した場合、作業ディレクトリーからエラー出力ファイルを削除（アップロード済みエラー出力ファイルにコピーされないようにする）
                Get-ChildItem $FolderFullName | Where-Object { $_.Extension -eq '.log' } | ForEach-Object {
                    Logging "info" "作業ディレクトリーに残っているログファイルを削除します ファイル名: $($_.FullName)" $LogDir
                    Remove-Item -Path $_.FullName
                }
            } finally {
                if ( Test-Path Variable:SPOConnection ) {
                    if ( $SPOConnection ) {
                        Logging "info" "オブジェクト管理ツールサイト（URL: $($SiteUrl)）への接続を切断します" $LogDir
                        Disconnect-PnPOnline -Connection $SPOConnection
                    }
                }
            }
        }

        # 作業ディレクトリー内に残っているエラー出力ファイルを、アップロード済みエラー出力ファイルとしてコピーする。
        # 作業ディレクトリー内にあるフォルダー（名前が部門コードになっている）ごとに処理
        Get-ChildItem $WKDIR | Where-Object { $_.PSIsContainer } | ForEach-Object {
            $DepCode = $_.Name
            $DepDir_Uploaded = Join-Path $ErrorLogs_Uploaded $DepCode
            if (!(Test-Path $DepDir_Uploaded)) {
                if ( $LogLevel -eq "debug" ) {
                    Logging "debug" "アップロード済みエラー出力フォルダーが存在しないため、作成します フォルダー名: $($DepDir_Uploaded)" $LogDir
                }
                New-Item $DepDir_Uploaded -Type Directory
            }
            Get-ChildItem $_.FullName | Where-Object { $_.Extension -eq '.log' } | ForEach-Object {
                $ErrorTextFilePath_Uploaded = Join-Path $DepDir_Uploaded $_.Name
                Copy-Item -Path $_.FullName -Destination $ErrorTextFilePath_Uploaded
                Logging "info" "エラー出力ファイルを、アップロード済みエラー出力ファイルとしてコピーしました ファイル名: $($_.FullName)" $LogDir
            }
            # アップロード済みエラー出力ファイルのうち、古いファイルは削除する
            Get-ChildItem $DepDir_Uploaded | Where-Object { ( $_.Extension -eq '.log' ) -and ( $_.LastWriteTime -lt (Get-Date).AddDays(-1 * $LogKeepPeriod)) } | ForEach-Object {
                Remove-Item -Path $_.FullName
                Logging "info" "保持期限切れのアップロード済みエラー出力ファイルを削除しました ファイル名: $($_.FullName)" $LogDir
            }
        }
    }
}

# テキストログファイルのローテーション
LogRotate $LogDir

# ミューテックスの解放
$mutex.ReleaseMutex()
# ミューテックスのリソース解放
$mutex.Close()

Logging "info" "[オブジェクト管理ツールエラーログ抽出ツール]【終了】" $LogDir

exit

trap [System.Threading.AbandonedMutexException] {
    Logging "warn" "前回の処理で強制終了が発生しています" $LogDir
    continue
}

trap [Exception] {

    $err = "[オブジェクト管理ツールエラーログ抽出ツール]本処理がエラー終了　詳細: $($error[0].exception) "
    Logging "error" $err $LogDir
    SendAlertMail $err

}

