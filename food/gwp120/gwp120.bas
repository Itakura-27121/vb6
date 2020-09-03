Attribute VB_Name = "gwp120"
'************************************************************************
'*  プログラム名：AirTriqDCAを使用したファイル送受信アプリケーション
'*  引数        ： 第1引数 :実行モード 0:接続確認 1:ダウンロード 2:アップロード 3:ファイル削除
'*              ： 第2引数 :処理ｸﾞﾙｰﾌﾟ 処理を行いたい処理ｸﾞﾙｰﾌﾟ番号を指定
'*              ： 第3引数 :起動モード 0:ローカル起動 1:サーバ起動
'*  更新履歴    ： 2006/05/19 Rev 6.5.19 新規作成 by 安倍
'*              ： 2006/11/30 Rev 6.11.30 ローカルプログラム連携対応
'*                                        AirTriq接続用ユーザID,ﾊﾟｽﾜｰﾄﾞをINIファイルからではなくDBから取得に変更 by 安倍
'*              ： 2008/05/13 Rev 8.5.13 AirTriq異常時対応 by大庭
'*              ： 2009/08/31 Rev 9.8.31 処理対象ﾌｧｲﾙにZMater.cabを追加 by 鈴木
'*              ： 2020/09/02 Rev 20.9.3  No.183 AirTriq Javaバージョンアップ対応（サーバー）（s-1076） javaをフルパス指定に変更 by 鈴木
'************************************************************************
Option Explicit
Option Base 0

'「待ち」を入れるためのAPI
Private Declare Sub Sleep Lib "Kernel32" (ByVal DWMILLISECONDS As Long)

' ユーザ定義型宣言
' DCA(DreamCabinetAccessor)情報保持
Private Type DCAInfo
    ExePath As String       ' DreamCabinetAccessor.jar までの絶対パス
    ProxyServer As String   ' プロクシアドレス
    ProxyPort As String     ' プロクシポート番号
    ProxyUserName As String ' プロクシユーザID
    ProxyPassword As String ' プロクシパスワード
    UserID As String        ' ログインID
    PassWord As String      ' パスワード
    LogHistory As Integer   ' DCA出力ログファイル履歴保存数
End Type
' AirTriq接続情報保持
Private Type AirTriqInfo
    KigyoCd As Long         ' 企業CD
    FileName As String      ' 処理対象ファイル名
    URL As String           ' AirTriq URL
    AirTriqDir As String    ' AirTriq側処理対象ﾃﾞｨﾚｸﾄﾘ絶対ﾊﾟｽ
    AspitDir As String      ' ASPIT側処理対象ﾃﾞｨﾚｸﾄﾘ絶対ﾊﾟｽ
'' add-sta 2006/11/30
    UserID As String        ' ログインID
    PassWord As String      ' パスワード
'' add-end 2006/11/30
End Type

' グローバル変数宣言
Private agLogFlg As String          'ﾛｸﾞ吐出しﾌﾗｸﾞ(INIより取得)
Private agstrStartTime As String    'EXE起動日時
Private agstrEndTime As String      'EXE終了日時
Private agtDCAInfo As DCAInfo       'DCA情報ユーザ定義型
Private agMailLog() As String
Private agstrDCATime As String
'' add-sta 2007/01/16
Private aglngSyoriGroup             ' 処理ｸﾞﾙｰﾌﾟ
'' add-sta 2007/01/16

'' 定数定義
Private Const MODE_ACCEPT As Integer = 0      ' 接続モード
Private Const MODE_DOWNLOAD As Integer = 1    ' ダウンロードモード
Private Const MODE_UPLOAD As Integer = 2      ' アップロードモード
Private Const MODE_DELETE As Integer = 3      ' 削除モード

'' 処理グループタイプ
Private Const GROUP_NONE As Integer = 0             ' 処理無し
Private Const GROUP_SYOKUZAI_SHIIRE As Integer = 1  ' 対象ファイル updsyokuzai.dat, shiire.dat
Private Const GROUP_MASTER_DOWNLOAD As Integer = 10 ' 対象ファイル Master.cab, Aspit.cab
Private Const GROUP_MASTER_UPLOAD As Integer = 11   ' 対象ファイル LocalMaster.cab

''Private Const RUN_MODE_LOCAL As Integer = 0       ' 起動モード ローカル起動
''Private Const RUN_MODE_SERVER As Integer = 1  ' 起動モード サーバ起動

Private Const DCA_LOGFILE_NAME As String = "DreamCabinetAccessor"
Private Const DCA_LOGFILE_SIZE As Long = 1048576   ' 1MB = 1024B * 1024B

Private Sub Main()
'************************************************************************
'* 関数名　　: Main()
'* 版数　　　: 001
'* 機能概要　:
'* 引数　　　:
'* 戻り値　　:
'* 備考　　　:
'* 更新履歴　: 2006/05/19 Rev 6.5.19 新規作成 by 安倍
'************************************************************************
    Dim agRetryCnt As Integer
    Dim xArgv As String
    Dim xSyoriMode As String
    Dim xGroupType As String
    Dim xTemp() As String
    Dim xKigyoInfo() As String
    Dim xLogMsg As String
    Dim xIdx As Long

    On Error GoTo ErrorHandler
    
    'エラーリトライカウンタに初期値を設定
    agRetryCnt = 0
    ' 処理ログファイル出力を行うかをINIファイルから取得
    agLogFlg = Trim(INIGetSettingString("LOG", "gwp120", CurDir & "\CONST.INI"))
    If agLogFlg = "" Then agLogFlg = "0"
    
    '起動時間取得
    agstrStartTime = Format(Now, "yyyy/mm/dd hh:nn:ss")
    
    'ﾛｸﾞ出力 (基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("Main", "処理開始", "gwp120", CInt(agLogFlg))
    
    'ﾃﾞｰﾀﾍﾞｰｽ接続
    If Not (cfConnectDatabase) Then
        Call csPutLog("cfConnectDatabase", "ﾃﾞｰﾀﾍﾞｰｽ接続ｴﾗｰ", "Err_gwp120")
        Exit Sub
    End If

    'L_メール用配列クリア
    Erase agstrLogData
    Erase agstrError
    Erase agMailLog
   
    ' コマンドライン引数(実行モード)を取得
    xArgv = Command()
    ' デフォルトは接続確認モード
    xSyoriMode = MODE_ACCEPT
    ' デフォルトは処理無しグループ
    xGroupType = GROUP_NONE
    
    If xArgv <> "" And Not IsNull(xArgv) Then
        xTemp = Split(xArgv, " ")

        For xIdx = 0 To UBound(xTemp)
            Select Case xIdx
                Case 0      '' 処理モード
                    xSyoriMode = xTemp(0)
                Case 1      '' 処理グループ
                    xGroupType = xTemp(1)
'' add-sta 2007/01/16
                    aglngSyoriGroup = xTemp(1)
'' add-end 2007/01/16
                Case Else
                    ' 引数超過分は無視
            End Select
        Next xIdx
    End If
    ' ログ/L_ﾒｰﾙ出力文字列を初期化
    dbErrDescription = ""

    ' 処理グループをL_メール用配列に格納
    Call asSetMailLog("処理グループ(" & xGroupType & ")")
    Call csPutLog("Main", "処理グループ(" & xGroupType & "), 処理モード(" & xSyoriMode & ")", "gwp120", CInt(agLogFlg))
  
    ' AirTriq接続情報をINIファイルから取得
    If afGetIniData(xGroupType) = False Then
        GoTo ErrorHandler
    End If
    
    'ｴﾗｰ判定用にsyorichu.dat(ﾀﾞﾐｰ）を作成
    If afMkSyorichuF() = False Then
        GoTo ErrorHandler
    End If
        
    'メイン処理
    If afGWP120_Main(xSyoriMode, xGroupType) = False Then
        ' 処理異常発生
        GoTo ErrorHandler
    End If
    
    '終了ログ出力
    agstrEndTime = Format(Now, "yyyy/mm/dd hh:nn:ss") '終了時間取得
    Call csInsBatchLog("gwp120", agstrStartTime, agstrEndTime, "正常終了")
    Call asSetLogData(agstrStartTime, agstrEndTime)
    Call csLMailSet(agstrLogData())
    
    'データベース切断
    Call cfCloseDatabase
    
    'ﾛｸﾞ出力 (基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("Main", "処理終了", "gwp120", CInt(agLogFlg))
    
    'ｴﾗｰ判定用のsyorichu.datを削除
    If afKillSyorichuF = False Then
        Call afKillSyorichuF
    End If
    
    Exit Sub

ErrorHandler:
    If dbErrDescription = "" Then
        dbErrDescription = Replace(Err.Description, "'", "")
    End If
    '終了ログ出力
    agstrEndTime = Format(Now, "yyyy/mm/dd hh:nn:ss") '終了時間取得
    Call csInsBatchLog("gwp120", agstrStartTime, agstrEndTime, CStr(dbErrDescription))
    Call asSetLogData(agstrStartTime, agstrEndTime)
    Call csLMailSet(agstrLogData())
    'データベース切断
    Call cfCloseDatabase
    'ﾛｸﾞ出力 (基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("Main", "異常終了", "gwp120", CInt(agLogFlg))
    
    'ｴﾗｰ判定用のsyorichu.datを削除
    If afKillSyorichuF = False Then
        Call afKillSyorichuF
    End If
    
End Sub

Private Function afGetIniData(vGroupType)
'************************************************************************
'* 関数名　　: asGetIniData()
'* 版数　　　: 001
'* 機能概要　: INIファイルからDCA接続関連情報を取得
'* 引数　　　: vGroupType 処理ｸﾞﾙｰﾌﾟ
'* 戻り値　　: true 成功  false 失敗
'* 備考　　　:
'* 更新履歴　: 2006/05/19 Rev 6.5.19 新規作成 by 安倍
'* 更新履歴　: 2008/05/13 Rev 8.5.13 AirTriq異常時対応 by大庭
'************************************************************************
    Dim xTemp() As String
    Dim xExePath As String
    Dim xSql As String
    
    On Error GoTo ErrorHandler
    
    afGetIniData = False
    
    'DCAのディレクトリ取得
    xSql = " SELECT DCAﾃﾞｨﾚｸﾄﾘﾊﾟｽ from Z_AirTriq監視 "
    xSql = xSql & "where 処理ｸﾞﾙｰﾌﾟ in (" & vGroupType & ",0) "
    xSql = xSql & "order by 処理ｸﾞﾙｰﾌﾟ desc"

    Select Case cDaoSel2Mem(xSql, xTemp)
    Case SQL_NG
        Call csPutLog("afGetIniData", "異常発生: エラー(" & dbErrNumber & ":" & dbErrDescription & ")", "Err_gwp120")
        Call asSetMailLog("異常発生: エラー(" & dbErrNumber & ":" & dbErrDescription & ")")
        Exit Function
    Case SQL_DATA_NONE
        xExePath = Trim(INIGetSettingString("AIRTRIQ", "EXEPATH", CurDir & "\CONST.INI"))
    Case SQL_SUCCESS
        xExePath = xTemp(0, 0)
    End Select
    
    With agtDCAInfo
        '.ExePath = Trim(INIGetSettingString("AIRTRIQ", "EXEPATH", CurDir & "\CONST.INI"))
        .ExePath = xExePath
        If .ExePath = "" Then
            ' 実行ディレクトリパス名が設定されていない場合はカレントディレクトリを使用
            .ExePath = CurDir
        End If
        .ProxyServer = Trim(INIGetSettingString("AIRTRIQ", "PROXYSERVER", CurDir & "\CONST.INI"))
        .ProxyPort = Trim(INIGetSettingString("AIRTRIQ", "PROXYPORT", CurDir & "\CONST.INI"))
        .ProxyUserName = Trim(INIGetSettingString("AIRTRIQ", "PROXYUSERNAME", CurDir & "\CONST.INI"))
        .ProxyPassword = Trim(INIGetSettingString("AIRTRIQ", "PROXYPASSWORD", CurDir & "\CONST.INI"))
'' ﾕｰｻﾞIDとﾊﾟｽﾜｰﾄﾞはINIファイルの設定は使用しません
        If CStr(Trim(INIGetSettingString("AIRTRIQ", "USERID", CurDir & "\CONST.INI"))) = "" Then
            .UserID = "ftp01131030"
        Else
            .UserID = Trim(INIGetSettingString("AIRTRIQ", "USERID", CurDir & "\CONST.INI"))
        End If
        If CStr(Trim(INIGetSettingString("AIRTRIQ", "PASSWORD", CurDir & "\CONST.INI"))) = "" Then
            .PassWord = "ascoh00"
        Else
            .PassWord = Trim(INIGetSettingString("AIRTRIQ", "PASSWORD", CurDir & "\CONST.INI"))
        End If
''        .UserID = Trim(INIGetSettingString("AIRTRIQ", "USERID", CurDir & "\CONST.INI"))
''        .PassWord = Trim(INIGetSettingString("AIRTRIQ", "PASSWORD", CurDir & "\CONST.INI"))
        If CStr(Trim(INIGetSettingString("AIRTRIQ", "LOGHISTORY", CurDir & "\CONST.INI"))) = "" Then
            ' ログ履歴数の設定がされていない場合は3世代管理
            .LogHistory = 3
        Else
            .LogHistory = CLng(Trim(INIGetSettingString("AIRTRIQ", "LOGHISTORY", CurDir & "\CONST.INI")))
        End If
    End With
    
    afGetIniData = True
    Exit Function
    
ErrorHandler:
    Call csPutLog("afGetIniData", "異常発生: エラー(" & Err.Number & ":" & Err.Description & ")", "Err_gwp120")
    Call asSetMailLog("異常発生: エラー(" & Err.Number & ":" & Err.Description & ")")
End Function

Private Function afGetAirTriqInfo(ByVal xGroup As Integer, ByRef tAirTriqInfo() As AirTriqInfo) As Boolean
'************************************************************************
'* 関数名　　: afGetAirTriqInfo()
'* 版数　　　: 001
'* 機能概要　: AirTriq情報管理テーブルから情報を取得
'* 引数　　　: xGroup: 処理対象ｸﾞﾙｰﾌﾟID
'*           : tAirTriqInfo: 情報を受け取るAirTriq情報ユーザ定義型配列
'* 戻り値　　: True:正常, False:異常
'* 備考　　　:
'* 更新履歴　: 2006/05/19 Rev 6.5.19 新規作成 by 安倍
'************************************************************************
    Dim xSql As String
    Dim xTemp() As String
    Dim xReturn As Integer
    Dim xCount As Long
    Dim xIdx As Long
    Dim xErrMsg As String

    On Error GoTo ErrorHandler
    afGetAirTriqInfo = False
    
    xSql = "select Z_AirTriq管理対象.企業CD, Z_AirTriq管理.処理ﾌｧｲﾙ名 "
    xSql = xSql & ", Z_AirTriq管理.URL, Z_AirTriq管理対象.AirTriqﾃﾞｨﾚｸﾄﾘﾊﾟｽ "
    xSql = xSql & ", Z_AirTriq管理対象.Aspitﾃﾞｨﾚｸﾄﾘﾊﾟｽ "
'' add-sta 2006/11/30
    xSql = xSql & ", Z_AirTriq管理対象.ﾕｰｻﾞID, Z_AirTriq管理対象.ﾊﾟｽﾜｰﾄﾞ "
'' add-end 2006/11/30
    xSql = xSql & " from Z_AirTriq管理 left join Z_AirTriq管理対象 on "
    xSql = xSql & " Z_AirTriq管理.処理ｸﾞﾙｰﾌﾟ = Z_AirTriq管理対象.処理ｸﾞﾙｰﾌﾟ "
    xSql = xSql & " where Z_AirTriq管理.処理ｸﾞﾙｰﾌﾟ = " & xGroup
    xSql = xSql & " order by Z_AirTriq管理対象.企業CD "
    
    xReturn = cDaoSel2Mem(xSql, xTemp)
    Select Case xReturn
        Case SQL_SUCCESS
            ' 処理対象件数を取得
            xCount = UBound(xTemp, 2)
            ' AirTriq情報保持ユーザ定義型配列を処理対象件数分作成
            Erase tAirTriqInfo
            ReDim tAirTriqInfo(xCount)
        Case SQL_DATA_NONE
            ' 処理対象が見つからなかったので処理終了
            xErrMsg = "AirTriq管理テーブルに対象データがありませんでした"
            Call csPutLog("afGetAirTriqInfo", xErrMsg, "Err_gwp120")
            Call asSetMailLog(xErrMsg)
            Exit Function
        Case Else
            ' エラー発生
            xErrMsg = "AirTriq管理テーブル参照時にｴﾗｰが発生しました:[" & xSql & "]"
            Call csPutLog("afGetAirTriqInfo", xErrMsg, "Err_gwp120")
            Call asSetMailLog(xErrMsg)
            GoTo ErrorHandler
    End Select
    
    ' AirTriq情報保持配列に取得した情報を設定
    For xIdx = 0 To xCount
        With tAirTriqInfo(xIdx)
            .KigyoCd = xTemp(0, xIdx)
            .FileName = xTemp(1, xIdx)
            .URL = xTemp(2, xIdx)
            .AirTriqDir = xTemp(3, xIdx)
            .AspitDir = xTemp(4, xIdx)
            .UserID = xTemp(5, xIdx)
            .PassWord = xTemp(6, xIdx)
        End With
    Next xIdx
    
    afGetAirTriqInfo = True
    Exit Function
    
ErrorHandler:
    Call csPutLog("afGetAirTriqInfo", "異常発生: エラー(" & Err.Number & ":" & Err.Description & ")", "Err_gwp120")
End Function

Private Function afDCALogFileControl()
'************************************************************************
'* 関数名　　: afDCALogFileControl()
'* 版数　　　: 001
'* 機能概要　: DCAが出力するログファイルに対して処理を行う
'* 引数　　　: 無し
'* 戻り値　　: True:正常, False:異常
'* 備考　　　: INIファイルの設定に従って履歴(バックアップ)を作成
'*           : バックアップはログファイルサイズが1MBを超えた場合に作成
'* 更新履歴　: 2006/05/19 Rev 6.5.19 新規作成 by 安倍
'************************************************************************
    Dim xLogDir As String
    Dim xBackupDir As String
    Dim xTemp As String
    Dim xBackupFile() As String
    Dim xCount As Long
    Dim xIdx As Long
    Dim xErrMsg As String
    
    On Error GoTo ErrorHandler
    afDCALogFileControl = False
    
    ' ログファイルの絶対パス名を取得
    xLogDir = agtDCAInfo.ExePath
    
    If agtDCAInfo.LogHistory <> "0" Then
        ' DCAログファイルのバックアップ先ディレクトリの絶対パスを取得
         xBackupDir = Trim(INIGetSettingString("ERRORLOG", "PATH", CurDir & "\CONST.INI")) & "\ErrLog"

        If Dir(xLogDir & "\" & DCA_LOGFILE_NAME & ".log") <> "" Then
            ' DCAログファイルのサイズが1MBを超えている場合はバックアップ作成
            If FileLen(xLogDir & "\" & DCA_LOGFILE_NAME & ".log") > DCA_LOGFILE_SIZE Then
                ' バックアップディレクトリにあるバックアップログファイルの数を調べる
                xTemp = Dir(xBackupDir & "\" & DCA_LOGFILE_NAME & "*.log")
                Do While xTemp <> ""
                    ReDim Preserve xBackupFile(xCount)
                    ' ファイル名を格納
                    xBackupFile(xCount) = xTemp
                    ' ファイル数カウンタをインクリメント
                    xCount = xCount + 1
                    ' 次のファイルを探す
                    xTemp = Dir()
                Loop
                
                ' INIファイルの履歴保存数を超えているバックアップは古いものから削除
                If xCount >= agtDCAInfo.LogHistory Then
                    For xIdx = 0 To xCount - agtDCAInfo.LogHistory
                        Kill (xBackupDir & "\" & xBackupFile(xIdx))
                    Next xIdx
                End If
                
                ' 最新のログファイルをバックアップディレクトリに移動
                Name xLogDir & "\" & DCA_LOGFILE_NAME & ".log" As xBackupDir & "\" & DCA_LOGFILE_NAME & Format(Now, "yyyymmddhhnn") & ".log"
            End If
        End If
    Else
        ' ログファイル保存数0の場合は一切のログを保存しない
        If Dir(xLogDir & "\" & DCA_LOGFILE_NAME & ".log") <> "" Then
            Kill (xLogDir & "\" & DCA_LOGFILE_NAME & ".log")
        End If
    End If
    
    afDCALogFileControl = True
    Exit Function

ErrorHandler:
    xErrMsg = "異常発生: エラー(" & Err.Number & ":" & Err.Description & ")"
    Call csPutLog("afDCALogFileControl", xErrMsg, "Err_gwp120")
End Function

Private Function afChangeFileName(ByRef tAirTriqInfo As AirTriqInfo) As Boolean
'********************************************************************************
'*  関数名　　: afChangeFileName
'*  版数　　　: 001
'*  機能概要　: ファイル名をリネーム
'*  引数　　　: tAirTriqInfo:AirTriq情報保持ユーザ定義型配列
'*  戻り値    : True:正常, False:異常
'*  備考　　　:
'********************************************************************************
    Dim xIdx As Long
    Dim xCnt As Long
    Dim xFile() As String
    Dim xErrMsg As String

    afChangeFileName = False
    On Error GoTo ErrorHandler

    ' 処理対象ファイル名配列を取得
    xFile = Split(tAirTriqInfo.FileName, ",")
    For xIdx = 0 To UBound(xFile)
'' chg-sta 2006/11/15
        Select Case xFile(xIdx)
            Case "shiire.dat", "updsyokuzai.dat"
                ' 処理対象ファイルをリネーム abcd.dat → YYYYMMDDhhnnssabcd.dat
'' chg-sta 2007/01/17
                If Dir(tAirTriqInfo.AspitDir & "\" & Trim(xFile(xIdx))) <> "" Then
                    Call csPutLog("afChangeFileName", "ファイル名リネーム:" & Trim(xFile(xIdx)) & " → " & Format(agstrStartTime, "yyyymmddhhnnss") & Trim(xFile(xIdx)), "gwp120", CInt(agLogFlg))
                    Name tAirTriqInfo.AspitDir & "\" & Trim(xFile(xIdx)) As tAirTriqInfo.AspitDir & "\" & Format(agstrStartTime, "yyyymmddhhnnss") & Trim(xFile(xIdx))
                End If
''              Name tAirTriqInfo.AspitDir & "\" & Trim(xFile(xIdx)) As tAirTriqInfo.AspitDir & "\" & Format(agstrStartTime, "yyyymmddhhnnss") & Trim(xFile(xIdx))
'' chg-end 2007/01/17
            Case "Master.cab"
                If Dir(tAirTriqInfo.AspitDir & "\Master.cab") <> "" Then
                    If Dir(tAirTriqInfo.AspitDir & "\Master_bak.cab") <> "" Then
                        Call csPutLog("afChangeFileName", "既存のMaster_bk.cabを削除", "gwp120", CInt(agLogFlg))
                        ' 既にバックアップファイルがある場合は削除
                        Kill (tAirTriqInfo.AspitDir & "\Master_bak.cab")
                    End If
                    Call csPutLog("afChangeFileName", "ファイル名リネーム:" & "Master.cab → Master_bak.cab", "gwp120", CInt(agLogFlg))
                    ' 処理対象ファイルをリネーム Master.cab → Master_bak.cab
                    Name tAirTriqInfo.AspitDir & "\Master.cab" As tAirTriqInfo.AspitDir & "\Master_bak.cab"
                End If
'*********** add-start 2009/08/31 By 鈴木 ZMaster.cabを処理対象に追加
            Case "ZMaster.cab"
                If Dir(tAirTriqInfo.AspitDir & "\ZMaster.cab") <> "" Then
                    If Dir(tAirTriqInfo.AspitDir & "\ZMaster_bak.cab") <> "" Then
                        Call csPutLog("afChangeFileName", "既存のZMaster_bk.cabを削除", "gwp120", CInt(agLogFlg))
                        ' 既にバックアップファイルがある場合は削除
                        Kill (tAirTriqInfo.AspitDir & "\ZMaster_bak.cab")
                    End If
                    Call csPutLog("afChangeFileName", "ファイル名リネーム:" & "ZMaster.cab → ZMaster_bak.cab", "gwp120", CInt(agLogFlg))
                    ' 処理対象ファイルをリネーム Master.cab → Master_bak.cab
                    Name tAirTriqInfo.AspitDir & "\ZMaster.cab" As tAirTriqInfo.AspitDir & "\ZMaster_bak.cab"
                End If
'*********** add-end   2009/08/31 By 鈴木
            Case "Aspit.cab"
                If Dir(tAirTriqInfo.AspitDir & "\Aspit.cab") <> "" Then
                    If Dir(tAirTriqInfo.AspitDir & "\Aspit_bak.cab") <> "" Then
                        Call csPutLog("afChangeFileName", "既存のAspit_bak.cabを削除", "gwp120", CInt(agLogFlg))
                        ' 既にバックアップファイルがある場合は削除
                        Kill (tAirTriqInfo.AspitDir & "\Aspit_bak.cab")
                    End If
                    Call csPutLog("afChangeFileName", "ファイル名リネーム:" & "Aspit.cab → Aspit_bak.cab", "gwp120", CInt(agLogFlg))
                    ' 処理対象ファイルをリネーム Aspit.cab → Aspit_bak.cab
                    Name tAirTriqInfo.AspitDir & "\Aspit.cab" As tAirTriqInfo.AspitDir & "\Aspit_bak.cab"
                End If
        End Select
''        ' 処理対象ファイルをリネーム abcd.dat → YYYYMMDDhhnnssabcd.dat
''        Name tAirTriqInfo.AspitDir & "\" & Trim(xFile(xIdx)) As tAirTriqInfo.AspitDir & "\" & Format(agstrStartTime, "yyyymmddhhnnss") & Trim(xFile(xIdx))
'' chg-end 2006/11/15
    Next xIdx

    afChangeFileName = True
    Exit Function

ErrorHandler:
    xErrMsg = "異常発生: エラー(" & Err.Number & ":" & Err.Description & ")"
    Call csPutLog("afChangeFileName", xErrMsg, "Err_gwp120")
    Call asSetErrorMailLog(xErrMsg)
End Function

Private Function afGetShiireSyokuzaiExtractTime(ByRef tAirTriqInfo As AirTriqInfo, _
                                                ByVal xFile As String, _
                                                ByRef xExtractTime As String) As Boolean
'********************************************************************************
'*  関数名　　: afGetShiireSyokuzaiExtractTime
'*  版数　　　: 001
'*  機能概要　: 処理対象ファイルが処理対象であるかを調べる
'*  引数　　　: tAirTriqInfo:AirTriq情報保持ユーザ定義型配列
'*            : xFile: 処理対象ファイル名
'*        　　: xExtractTime:ファイルの抽出日時を受け取るバッファ
'*  戻り値    : True:正常, False:異常
'*  備考　　　: 抽出対象ファイルは"updsyokuzai.dat"もしくは"shiire.dat"で
'*            : 対象テーブルは M_FTP抽出条件管理テーブルである。
'*  更新履歴　: 2006/05/19 Rev 6.5.19 新規作成 by 安倍
'********************************************************************************
    Dim xSql As String
    Dim xType As Integer
    Dim xTemp() As String
    Dim xReturn As Integer
    Dim xTime As String
    Dim xErrMsg As String
    
    On Error GoTo ErrorHandler
    afGetShiireSyokuzaiExtractTime = False
    
    ' 処理対象ファイル名から処理判定識別を設定
    Select Case xFile
        Case "updsyokuzai.dat"  '', "test.dat"
            xType = 0
        Case "shiire.dat"       '', "test2.dat"
            xType = 1
        Case Else
            xErrMsg = xFile & ": 処理対象外ファイルです"
            Call csPutLog("afGetShiireSyokuzaiExtractTime", xErrMsg, "Err_gwp120")
            Call asSetErrorMailLog(xErrMsg)
            GoTo ErrorHandler
    End Select

    ' 起動時間から処理対象時刻を取得
    ' 00～29分→00分扱い
    ' 30～59分→30分扱い
    If CLng(Right(Format(agstrStartTime, "hh:nn"), 2)) < 30 Then
        xTime = Left(Format(agstrStartTime, "hh:nn"), 2) & ":00"
    Else
        xTime = Left(Format(agstrStartTime, "hh:nn"), 2) & ":30"
    End If

    xSql = "select "
    If xType = 0 Then
        xSql = xSql & " case 食材ﾃﾞｰﾀ抽出日時 when '' then '9999/99/99 99:99:99' "
        xSql = xSql & " else isnull(食材ﾃﾞｰﾀ抽出日時, '9999/99/99 99:99:99') end "
    Else
        xSql = xSql & " case 仕入ﾃﾞｰﾀ抽出日時 when '' then '9999/99/99 99:99:99' "
        xSql = xSql & " else isnull(仕入ﾃﾞｰﾀ抽出日時, '9999/99/99 99:99:99') end "
    End If
    xSql = xSql & " from M_FTP抽出条件管理 "
    xSql = xSql & " where 企業CD = " & tAirTriqInfo.KigyoCd
    If xType = 0 Then
'' add-sta
        xSql = xSql & " and 食材ﾃﾞｰﾀ抽出実行時刻 = '" & xTime & "' "
'' add-end
        xSql = xSql & " and 食材抽出区分 <> 0 "
    Else
'' add-sta
        xSql = xSql & " and 仕入ﾃﾞｰﾀ抽出実行時刻 = '" & xTime & "' "
'' add-end
        xSql = xSql & " and 仕入抽出区分 <> 0 "
    End If
    
    xReturn = cDaoSel2Mem(xSql, xTemp)
    Select Case xReturn
        Case SQL_SUCCESS
            xExtractTime = xTemp(0, 0)
        Case SQL_DATA_NONE
            xExtractTime = ""
        Case Else
            ' エラー発生
            xErrMsg = "M_FTP抽出条件管理テーブル参照時にエラーが発生しました:[" & xSql & "]"
            Call csPutLog("afGetShiireSyokuzaiExtractTime", xErrMsg, "Err_gwp120")
            Call asSetErrorMailLog(xErrMsg)
            GoTo ErrorHandler
    End Select
    
    afGetShiireSyokuzaiExtractTime = True
    Exit Function
    
ErrorHandler:
    xErrMsg = "異常発生: エラー(" & Err.Number & ":" & Err.Description & ")"
    Call csPutLog("afGetShiireSyokuzaiExtractTime", xErrMsg, "Err_gwp120")
End Function

Private Function afCheckFileState(ByRef tAirTriqInfo() As AirTriqInfo) As Boolean
'********************************************************************************
'*  関数名　　: afCheckFileState
'*  版数　　　: 001
'*  機能概要　: 処理対象ファイルが処理対象であるかを調べる
'*  引数　　　: tAirTriqInfo:AirTriq情報保持ユーザ定義型配列
'*  戻り値    : True:正常, False:異常
'*  備考　　　:
'*  更新履歴　: 2006/05/19 Rev 6.5.19 新規作成 by 安倍
'********************************************************************************
    Dim xIdx As Long
    Dim xCnt As Long
    Dim xTimeStamp As String
    Dim xExtractTime As String
    Dim xFile() As String
    Dim xRunFile As String
    
    On Error GoTo ErrorHandler
    afCheckFileState = False
    
    For xCnt = 0 To UBound(tAirTriqInfo)
        ' 処理対象ファイル名の指定が無い場合は全ファイルが対象
        If Trim(CStr(tAirTriqInfo(xCnt).FileName)) = "" Then
        Else
            ' 処理対象ファイルを取得(処理対象ファイルは','編集で複数指定されている場合あり)
            xFile = Split(tAirTriqInfo(xCnt).FileName, ",")
            xRunFile = ""
            ' 取得したファイル名から処理を変更
            For xIdx = 0 To UBound(xFile)
                Select Case xFile(xIdx)
                    Case "shiire.dat", "updsyokuzai.dat"
                        If afGetShiireSyokuzaiExtractTime(tAirTriqInfo(xCnt), xFile(xIdx), xExtractTime) = False Then
                            ' M_FTP抽出条件管理テーブルから処理対象ファイルの抽出日時を取得
                            GoTo ErrorHandler
                        End If

                        If xExtractTime = "" Then
                            ' 処理対象外ファイルだった(M_FTP抽出条件管理に未登録)
                            'xRunFile = "dummy.csv"  '★zantei_gwp120.exeの場合はコメントを外す
                            Call csPutLog("afCheckFileState", xFile(xIdx) & "は処理対象外", "gwp120", CInt(agLogFlg))
                        Else
                            ' 処理対象ファイルだった
                            If xRunFile <> "" Then
                                xRunFile = xRunFile & "," & xFile(xIdx)
                            Else
                                xRunFile = xFile(xIdx)
                            End If
                        End If
'' add-sta 2006/11/15
'*********** upd-start 2009/08/31 By 鈴木 ZMaster.cabを処理対象に追加
                    Case "Master.cab", "LocalMaster.cab", "Aspit.cab", "ZMaster.cab"
'                    Case "Master.cab", "LocalMaster.cab", "Aspit.cab"
'*********** upd-end   2009/08/31 By 鈴木
                        ' 処理対象ファイルだった(複数指定はされないはずだが一応以下のようなロジックをいれておく)
                        If xRunFile <> "" Then
                            xRunFile = xRunFile & "," & xFile(xIdx)
                        Else
                            xRunFile = xFile(xIdx)
                        End If
'' add-end 2006/11/15
                    Case Else
                        Call csPutLog("afCheckFileState", "処理対象でないファイル名(" & xFile(xIdx) & ")です", "Err_gwp120")
''                    GoTo ErrorHandler
                End Select
            Next xIdx
        End If
        Call csPutLog("afCheckFileState", "対象ファイル:" & xRunFile, "gwp120", CInt(agLogFlg))

        ' 実行対象ファイルだけを設定
        tAirTriqInfo(xCnt).FileName = xRunFile
    Next xCnt

    afCheckFileState = True
    Exit Function

ErrorHandler:
    Call csPutLog("afCheckFileState", "異常発生: エラー(" & Err.Number & ":" & Err.Description & ")", "Err_gwp120")
End Function

Private Function afGWP120_Main(ByVal xMode As Integer, ByVal xGroup As Integer) As Boolean
'********************************************************************************
'*  関数名　　: afGWP120_Main
'*  版数　　　: 001
'*  機能概要　: 引数から実行モードを判断して各モード毎の処理を実行
'*  引数　　　: xMode: AirTriqへの実行モード
'*            : xGroup: 処理対象グループ識別子
'*  戻り値　　: 備考を参照
'*  備考　　　: 実行モードと各モードでの戻り値は以下の通り
'*            : 0: 接続確認モード (AirTriqとの接続を確認する)
'*            :  : True: 接続成功 False: 接続失敗
'*            : 1: ダウンロードモード
'*            :  : True: ダウンロード成功 False: ダウンロード失敗
'*            : 2: アップロードモード
'*            :  : True: アップロード成功 False: アップロード失敗
'*            : 3: 削除モード
'*            :  : True: 削除成功 False: 削除失敗
'*  更新履歴　: 2006/05/19 Rev 6.5.19 新規作成 by 安倍
'********************************************************************************
    Dim tAirTriqInfo() As AirTriqInfo

    On Error GoTo ErrorHandler
    
    afGWP120_Main = False
    
    ' AirTriq管理テーブルから処理対象を取得
    If afGetAirTriqInfo(xGroup, tAirTriqInfo) = False Then
        GoTo ErrorHandler
    End If
    
    ' DCAログファイル管理処理
    If afDCALogFileControl = False Then
        GoTo ErrorHandler
    End If
    
    Select Case xMode
        Case MODE_ACCEPT
            ' 接続確認を実行
            If afConfirmMode(tAirTriqInfo) = False Then
                GoTo ErrorHandler
            End If
        Case MODE_DOWNLOAD
            ' 対象ファイルがダウンロード可能であるか調べる
            If afCheckFileState(tAirTriqInfo) = False Then
                GoTo ErrorHandler
            End If

            ' ファイルダウンロードを実行
            If afDownloadMode(tAirTriqInfo) = False Then
                GoTo ErrorHandler
            End If
            
''            ' ダウンロードに成功した場合はダウンロードしたファイルをAirTriq上から削除
''            If afDeleteMode(tAirTriqInfo) = False Then
''                GoTo ErrorHandler
''            End If
        Case MODE_UPLOAD
            ' 対象ファイルがアップロード可能であるか調べる
            If afCheckFileState(tAirTriqInfo) = False Then
                GoTo ErrorHandler
            End If

            ' ファイルアップロードを実行
            If afUploadMode(tAirTriqInfo) = False Then
                GoTo ErrorHandler
            End If
        Case MODE_DELETE
            ' ファイル削除を実行
            If afDeleteMode(tAirTriqInfo) = False Then
                GoTo ErrorHandler
            End If
        Case Else
            ' モード指定異常
            dbErrDescription = "不正なモード(" & xMode & ")が指定されました。"
            Call asSetErrorMailLog(dbErrDescription)
            GoTo ErrorHandler
    End Select
     
    afGWP120_Main = True
    Exit Function

ErrorHandler:
End Function

Private Function afCreateCommand(ByVal xMode As String, ByRef tAirTriqInfo As AirTriqInfo) As String
'********************************************************************************
'*  関数名　　: afCreateCommand
'*  版数　　　: 001
'*  機能概要　: AirTriq接続用バッチコマンド文字列を作成
'*  引数　　　: xMode: "list": AirTriqの指定ディレクトリからファイル一覧を取得
'*            :      : "download": AirTriqの指定ディレクトリから指定ファイルをダウンロード
'*            :      : "upload": AirTriqの指定ディレクトリへ指定ファイルをアップロード
'*            :      : "delete": AirTriqの指定ディレクトリから指定ファイルを削除
'*            : tAirTriqInfo: AirTriq接続情報保持ユーザ定義型
'*  戻り値　　: <> "": 実行コマンド文字列, = "": 異常
'*  備考　　　:
'*  更新履歴  : 2006/05/19 Rev 6.5.19 新規作成 by 安倍
'*            : 2020/09/02 Rev 20.9.3  No.183 AirTriq Javaバージョンアップ対応（サーバー）（s-1076） javaをフルパス指定に変更 by 鈴木
'********************************************************************************
    Dim xStr As String

    On Error GoTo ErrorHandler
    afCreateCommand = ""
    
    ' DreamCabinetAccessor.log解析時の同一秒回避の為スリープを行う
    Sleep (1000)
    
    xStr = "(set classpath=) "
    xStr = xStr & " & (" & Left(agtDCAInfo.ExePath, 1) & ":) "
    xStr = xStr & " & (cd " & agtDCAInfo.ExePath & ") "
    'xStr = xStr & " & (java "
    'xStr = xStr & " & (""C:\Program Files (x86)\Java\jre7\bin\java.exe"" "
    xStr = xStr & " & (""C:\Program Files\Java\jre1.8.0_202\bin\java.exe"" "
    If agtDCAInfo.ProxyServer <> "" Then
        ' プロクシサーバの指定があるならば
        xStr = xStr & " -Dhttps.proxyHost=" & agtDCAInfo.ProxyServer
    End If
    If agtDCAInfo.ProxyPort <> "" Then
        ' プロクシポートの指定があるならば
        xStr = xStr & " -Dhttps.proxyPort=" & agtDCAInfo.ProxyPort
    End If
    If agtDCAInfo.ProxyUserName <> "" Then
        'プロクシユーザIDの指定があるならば
        xStr = xStr & " -Dhttps.proxyUserName=" & agtDCAInfo.ProxyUserName
    End If
    If agtDCAInfo.ProxyPassword <> "" Then
        'プロクシパスワードの指定があるならば
        xStr = xStr & " -Dhttps.proxyPassword=" & agtDCAInfo.ProxyPassword
    End If
    xStr = xStr & " -jar DreamCabinetAccessor.jar -F " & xMode
'' chg-sta 2006/11/30
    ' 接続ユーザIDとパスワードを指定
    xStr = xStr & " -U " & tAirTriqInfo.UserID & " -P " & tAirTriqInfo.PassWord
''    xStr = xStr & " -U " & agtDCAInfo.UserID & " -P " & agtDCAInfo.PassWord
'' chg-end 2006/11/30
    ' 接続先URLの絶対パスを指定
    xStr = xStr & " -p " & tAirTriqInfo.URL
    ' 接続先ディレクトリの接続先URLからの相対パスを指定
    xStr = xStr & " -f " & tAirTriqInfo.AirTriqDir
        
    Select Case xMode
        Case "download"
            If Trim(CStr(tAirTriqInfo.FileName)) <> "" Then
                xStr = xStr & " -D """ & tAirTriqInfo.FileName & """ "
            End If
            If tAirTriqInfo.AspitDir <> "" Then
                ' ダウンロード先ディレクトリが指定されているならば
                xStr = xStr & " -d """ & tAirTriqInfo.AspitDir & """"
            End If
        Case "upload"
            If Trim(CStr(tAirTriqInfo.FileName)) <> "" Then
                xStr = xStr & " -D """ & tAirTriqInfo.FileName & """ "
            End If
            If tAirTriqInfo.AspitDir <> "" Then
                ' アップロード元ディレクトリが指定されているならば
                xStr = xStr & " -d """ & tAirTriqInfo.AspitDir & """"
            End If
        Case "delete"
            If Trim(CStr(tAirTriqInfo.FileName)) <> "" Then
                xStr = xStr & " -D """ & tAirTriqInfo.FileName & """ "
            End If
    End Select
        
    xStr = xStr & " > Dca.log) "
    
    Call csPutLog("afCreateCommand", "実行コマンド:" & xStr, "gwp120", CInt(agLogFlg))
    
    afCreateCommand = xStr
    Exit Function
ErrorHandler:
    afCreateCommand = ""
End Function

Private Function afParseExeMessage(ByRef pErr() As String) As Boolean
'********************************************************************************
'*  関数名　　: afParseExeMessage
'*  版数　　　: 001
'*  機能概要　: DCA実行時の標準出力文字列を解析し、処理が正常か異常かを返す
'*  引数　　　: pErr: 発生エラーコード受取バッファ
'*  戻り値　　: True:正常, False:異常
'*  備考　　　:
'*  更新履歴　: 2006/05/19 Rev 6.5.19 新規作成 by 安倍
'********************************************************************************
    Dim FSO
    Dim xFreefile As Long
    Dim xLine As String
    Dim xRet As Long
    Dim xErr As Long
    Dim xErrLine As String
    Dim xSysDate
    Dim xErrMsg As String
    Dim xIdx As Long

    On Error GoTo ErrorHandler
    afParseExeMessage = False

    xIdx = 0
    ReDim pErr(xIdx)
''    pErr = ""

    ' カレント時刻を取得
    '' xSysDate = Format(Now, "yyyy/mm/dd hh:nn:ss")
    xSysDate = agstrDCATime

    ' ファイルシステムオブジェクトの取得
    Set FSO = CreateObject("Scripting.FileSystemObject")

    xFreefile = FreeFile

    ' DCA実行モジュールのディレクトリ上にあるDCA.logをシーケンシャル入力モードで開く
    Open agtDCAInfo.ExePath & "\Dca.log" For Input As xFreefile
    If Not (EOF(xFreefile)) Then
        Line Input #xFreefile, xLine
        If xLine <> "Now Connecting ..." Then
            ' 1行目に接続中メッセージが来ていない
            Close xFreefile
            Set FSO = Nothing
            Exit Function
        Else
            Close xFreefile
            ' DreamCabinetAccessor.logからエラーコードを取得
            xFreefile = FreeFile
            Open agtDCAInfo.ExePath & "\" & DCA_LOGFILE_NAME & ".log" For Input As xFreefile
            Do Until EOF(xFreefile)
                xLine = ""
                Line Input #xFreefile, xLine

                If IsDate(Left(xLine, 19)) Then
                    If Left(xLine, 19) >= xSysDate Then
                        ' 処理に成功しているか失敗しているかを判定
                        xErr = InStr(xLine, "DreamCabinetAccessorException:")
                        If xErr <> 0 Then
                            ' 処理失敗
                            ReDim Preserve pErr(xIdx)
                            pErr(xIdx) = Mid(xLine, xErr + 31, 3)
                            xIdx = xIdx + 1
                        Else
                            xErr = InStr(xLine, " - complete")
                            If xErr <> 0 Then
                                ' 処理成功
                                ReDim Preserve pErr(xIdx)
                                pErr(xIdx) = ""
                                xIdx = xIdx + 1
                            End If
                        End If
                    End If
                End If
            Loop
''            xLine = ""
''            Line Input #xFreefile, xLine
''            ' 読み込み行に失敗情報があるか調べる
''            xRet = InStr(xLine, "failed")
''            If xRet <> 0 Then
''                Close xFreefile
''                ' DreamCabinetAccessor.logからエラーコードを取得
''                xErrLine = FSO.OpenTextFile(agtDCAInfo.ExePath & "\" & DCA_LOGFILE_NAME & ".log", 8).Line - 3
''                xFreefile = FreeFile
''                Open agtDCAInfo.ExePath & "\" & DCA_LOGFILE_NAME & ".log" For Input As xFreefile
''                Do Until EOF(xFreefile)
''                    Line Input #xFreefile, xLine
''
''                    If IsDate(Left(xLine, 19)) Then
''                        If Left(xLine, 19) >= xSysDate Then
''                            xErr = InStr(xLine, "DreamCabinetAccessorException:")
''                            ' エラーコードがみつかったのでループを抜ける
''                            If xErr <> 0 Then Exit Do
''                        End If
''                    End If
''                Loop
''
''                ' エラーコードを取得
''                pErr = CStr(Mid(xLine, xErr + 31, 3))
''          End If
        End If
    Else
        'ファイルオープンエラー
        Close xFreefile
        Set FSO = Nothing
        Exit Function
    End If

    Close xFreefile
    Set FSO = Nothing
    afParseExeMessage = True
    Exit Function
ErrorHandler:
    xErrMsg = "異常発生: エラー(" & Err.Number & ":" & Err.Description & ")"
    Call csPutLog("afParseExeMessage", xErrMsg, "Err_gwp120")
    Call asSetErrorMailLog(xErrMsg)
End Function

''Private Function afParseExeMessage(ByVal xMode As String, ByVal xMessage As String) As Boolean
'''********************************************************************************
'''*  関数名　　: afParseExeMessage
'*  版数　　　: 001
'*  機能概要　: DCA実行時の標準出力文字列を解析し、処理が正常か異常かを返す
'*  引数　　　: xMode: 処理モード("list","download","upload","delete"
'*  戻り値　　: True:正常, False:異常
'*  備考　　　:
'*  更新履歴　: 2006/05/19 Rev 6.5.19 新規作成 by 安倍
'********************************************************************************
''    Dim xStr As String
''    Dim xTemp() As String
''    Dim xIdx As Long
''  Dim FSO
''  Dim xFreeFile As Long
''
''    On Error GoTo ErrorHandler
''    afParseExeMessage = False
''
''    If Trim(xMessage) = "" Then
''        ' 処理結果を取れていない
''        Call csPutLog("afParseExeMessage", "処理結果文字列を取得できていません", "gwp120", CInt(agLogFlg))
''        GoTo ErrorHandler
''    End If
''    ' メッセージ文字列を改行毎で区切って配列に格納
''    xTemp = Split(xMessage, vbCrLf)
''
''    ' 先頭は共通(接続中メッセージ)
''    If xTemp(0) <> "Now Connecting ..." Then
''        Call csPutLog("afParseExeMessage", "Error:[" & xMessage & "]", "Err_gwp120")
''        GoTo ErrorHandler
''    End If
''
''    ' 2行目以降を解析
''    For xIdx = 1 To UBound(xTemp)
''        Select Case xMode
''            Case "upload", "download", "delete"
''                ' エラーが発生しているかを調べる
''                If InStr(xTemp(xIdx), "failed") > 0 Then
''                    Call csPutLog("afParseExeMessage", "Error:[" & xTemp(xIdx) & "]", "gwp120", CInt(agLogFlg))
''                End If
''            Case "list"
''            Case Else
''        End Select
''    Next xIdx
''
''    afParseExeMessage = True
''    Exit Function
''
''ErrorHandler:
''End Function

Private Function afConfirmMode(ByRef tAirTriqInfo() As AirTriqInfo) As Boolean
'********************************************************************************
'*  関数名　　: afConfirmMode
'*  版数　　　: 001
'*  機能概要　: AirTriq接続確認バッチを実行
'*  引数　　　: tAirTriqInfo: AirTriq情報保持ユーザ定義型配列
'*  戻り値　　: True:正常, False:異常
'*  備考　　　: 実際には接続確認としてAirTriq上の指定ディレクトリのファイル一覧を取得
'*  更新履歴　: 2006/05/19 Rev 6.5.19 新規作成 by 安倍
'********************************************************************************
    Dim xBatchCommand As String
    Dim xReturnMessage() As String
    Dim xIdx As Long
    Dim xIdx2 As Long
    Dim xErrMsg As String
    
    On Error GoTo ErrorHandler
    afConfirmMode = False
    
    Call csPutLog("afConfirmMode", "AirTriq接続確認開始", "gwp120", CInt(agLogFlg))
    
    For xIdx = 0 To UBound(tAirTriqInfo)
        ' 実行コマンドを作成
        xBatchCommand = afCreateCommand("list", tAirTriqInfo(xIdx))
        If xBatchCommand = "" Then
            Exit Function
        End If
    
''        Call csPutLog("afConfirmMode", "AirTriq接続確認 接続先パス:" & tAirTriqInfo(xIdx).AirTriqDir, "gwp120", CInt(agLogFlg))
        ' バッチコマンド実行
        If afRunBatch(xBatchCommand) = False Then
            GoTo ErrorHandler
        End If

'' add-sta 2006/12/07
        If afParseExeMessage(xReturnMessage()) = False Then
            Call csPutLog("afConfirmMode", "DCA出力メッセージ確認エラー", "Err_gwp120")
            GoTo ErrorHandler
        End If

        For xIdx2 = 0 To UBound(xReturnMessage)
            Select Case CStr(xReturnMessage(xIdx2))
                Case "300"
                    ' サーバ接続エラー
                    xErrMsg = "通信障害が発生しました。ネットワークの接続、設定などを確認してください。エラー(" & xReturnMessage(xIdx2) & ")"
                    Call csPutLog("afConfirmMode", xErrMsg, "Err_gwp120")
                    Call asSetErrorMailLog(xErrMsg)
                    GoTo ErrorHandler
                Case "401"
                    ' ユーザIDもしくはパスワード不正
                    xErrMsg = "通信障害が発生しました。ユーザIDもしくはパスワードが不正です。エラー(" & xReturnMessage(xIdx2) & ")"
                    Call csPutLog("afConfirmMode", xErrMsg, "Err_gwp120")
                    Call asSetErrorMailLog(xErrMsg)
                    GoTo ErrorHandler
                Case "404"
                Case "000"
                    ' 通信障害エラー
                    xErrMsg = "通信障害が発生しました。ネットワークの接続、設定などを確認してください。エラー(" & xReturnMessage(xIdx2) & ")"
                    Call csPutLog("afConfirmMode", xErrMsg, "Err_gwp120")
                    Call asSetErrorMailLog(xErrMsg)
                    GoTo ErrorHandler
                Case ""
                    ' 送信成功
                    Call csPutLog("afConfirmMode", "AirTriq接続確認 接続先パス:" & tAirTriqInfo(xIdx).AirTriqDir, "gwp120", CInt(agLogFlg))
                Case Else
                    ' その他エラー
                    xErrMsg = "AirTriq接続確認中にエラーが発生しました。エラー(" & xReturnMessage(xIdx2) & ")"
                    Call csPutLog("afDeleteMode", xErrMsg, "Err_gwp120")
                    Call asSetErrorMailLog(xErrMsg)
                    GoTo ErrorHandler
            End Select
        Next xIdx2
'' add-end 2006/12/07
    Next xIdx

    Call csPutLog("afConfirmMode", "AirTriq接続確認終了", "gwp120", CInt(agLogFlg))
    afConfirmMode = True
    Exit Function

ErrorHandler:
    Call csPutLog("afConfirmMode", "異常終了：AirTriq接続確認", "Err_gwp120")
End Function

Private Function afDownloadMode(ByRef tAirTriqInfo() As AirTriqInfo) As Boolean
'********************************************************************************
'*  関数名　　: afDownloadMode
'*  版数　　　: 001
'*  機能概要　: AirTriqからファイルをダウンロード
'*  引数　　　: tAirTriqInfo: AirTriq情報保持ユーザ定義型配列
'*  戻り値　　: True:正常, False:異常
'*  備考　　　:
'*  更新履歴　: 2006/05/19 Rev 6.5.19 新規作成 by 安倍
'********************************************************************************
    Dim xBatchCommand As String
    Dim xReturnMessage() As String
    Dim xIdx As Long
    Dim xIdx2 As Long
    Dim xPath As String
    Dim xErrMsg As String
    
    On Error GoTo ErrorHandler
    afDownloadMode = False

    Call csPutLog("afDownloadMode", "ファイルダウンロード開始", "gwp120", CInt(agLogFlg))
    
    For xIdx = 0 To UBound(tAirTriqInfo)
'' del-sta 2008/05/13
'' add-sta 2007/01/16
'        If Trim(CStr(tAirTriqInfo(xIdx).FileName)) = "" Then
'            ' 対象ファイル名の指定が無い場合
'            Select Case CLng(aglngSyoriGroup)
'                Case GROUP_MASTER_UPLOAD
'                    ' ローカルプログラムアップロード時はファイル名の指定が無くても処理続行
'                Case Else
'                    ' ファイル名の指定が無いので処理を行わない
'                    GoTo NextData
'            End Select
'        End If
'' add-end 2007/01/16
'' del-end 2008/05/13

        Call csPutLog("afDownloadMode", "ダウンロードファイル:" & tAirTriqInfo(xIdx).FileName & ", 接続先パス:" & tAirTriqInfo(xIdx).AirTriqDir, "gwp120", CInt(agLogFlg))
        
        xPath = CStr(tAirTriqInfo(xIdx).AspitDir)
        If cMakeAllDir(xPath) = False Then
            ' ディレクトリ作成に失敗？
            Call csPutLog("afDownloadMode", "ﾃﾞｨﾚｸﾄﾘ作成失敗", "gwp120", CInt(agLogFlg))
            GoTo NextData
        End If

        ' 実行コマンドを作成
        xBatchCommand = afCreateCommand("download", tAirTriqInfo(xIdx))
        If xBatchCommand = "" Then
            Exit Function
        End If

        
        ' DCAをバッチ実行
        If afRunBatch(xBatchCommand) = False Then
            GoTo ErrorHandler
        End If
    
       ' 実行結果文字列を解析してダウンロード処理状態を取得
'' chg-sta 2006/12/07
        If afParseExeMessage(xReturnMessage()) = False Then
            Call csPutLog("afDownloadMode", "DCA出力メッセージ確認エラー", "Err_gwp120")
            GoTo ErrorHandler
        End If

        For xIdx2 = 0 To UBound(xReturnMessage)
            Select Case CStr(xReturnMessage(xIdx2))
                Case "201"
                    ' 指定フォルダにはファイルが何も無かった
                    Call csPutLog("afDownloadMode", "指定されたフォルダにはファイルがありませんでした。", "gwp120", CInt(agLogFlg))
                Case "404"
                    ' ダウンロード対象なし
                    Call csPutLog("afDownloadMode", "指定されたダウンロード対象のファイルはありませんでした。(" & tAirTriqInfo(xIdx).AirTriqDir & "\" & tAirTriqInfo(xIdx).FileName & ")", "gwp120", CInt(agLogFlg))
                Case "000"
                    ' 通信障害エラー
                    xErrMsg = "通信障害が発生しました。ネットワークの接続、設定などを確認してください。エラー(" & xReturnMessage(xIdx2) & ")"
                    Call csPutLog("afDownloadMode", xErrMsg, "Err_gwp120")
                    Call asSetErrorMailLog(xErrMsg)
                    GoTo ErrorHandler
                Case ""
                    ' ダウンロード成功
                    'Call csPutLog("afDownloadMode", "ダウンロードファイル:" & tAirTriqInfo(xIdx).FileName & ", 接続先パス:" & tAirTriqInfo(xIdx).AirTriqDir, "gwp120", CInt(agLogFlg))
                    ' ダウンロードに成功した場合はダウンロードしたファイルをAirTriq上から削除
                    If afDeleteMode(tAirTriqInfo, xIdx) = False Then
                        GoTo ErrorHandler
                    End If
                Case Else
                    ' その他エラー
                    xErrMsg = "ダウンロード中にエラーが発生しました。エラー(" & xReturnMessage(xIdx2) & ")"
                    Call csPutLog("afDownloadMode", xErrMsg, "Err_gwp120")
                    Call asSetErrorMailLog(xErrMsg)
                    GoTo ErrorHandler
            End Select
        Next xIdx2
''           If afParseExeMessage("download", xReturnMessage) = False Then
''              ' ダウンロード処理に失敗している
''                GoTo ErrorHandler
''           End If
'' chg-end 2006/12/07

NextData:
    Next xIdx
    
    Call csPutLog("afDownloadMode", "ファイルダウンロード終了", "gwp120", CInt(agLogFlg))
    afDownloadMode = True
    Exit Function

ErrorHandler:
    Call csPutLog("afDownloadMode", "異常終了：" & Err.Description, "Err_gwp120")
End Function

Private Function afUploadMode(ByRef tAirTriqInfo() As AirTriqInfo) As Boolean
'********************************************************************************
'*  関数名　　: afUploadMode
'*  版数　　　: 001
'*  機能概要　: AirTriqへファイルをアップロード
'*  引数　　　: tAirTriqInfo: AirTriq情報保持ユーザ定義型配列
'*  戻り値　　: True:正常, False:異常
'*  備考　　　:
'*  更新履歴　: 2006/05/19 Rev 6.5.19 新規作成 by 安倍
'********************************************************************************
    Dim xBatchCommand As String
    Dim xReturnMessage() As String
    Dim xIdx As Long
    Dim xIdx2 As Long
    Dim xErrMsg As String
    
    On Error GoTo ErrorHandler
    afUploadMode = False
    
    Call csPutLog("afUploadMode", "ファイルアップロード開始", "gwp120", CInt(agLogFlg))
    
    For xIdx = 0 To UBound(tAirTriqInfo)
'' add-sta 2007/01/16
        If Trim(CStr(tAirTriqInfo(xIdx).FileName)) = "" Then
            ' 対象ファイル名の指定が無い場合
            Select Case CLng(aglngSyoriGroup)
                Case GROUP_MASTER_UPLOAD
                    ' ローカルプログラムアップロード時はファイル名の指定が無くても処理続行
                Case Else
                    ' ファイル名の指定が無いので処理を行わない
                    GoTo NextData
            End Select
        End If
'' add-end 2007/01/16

        ' 実行コマンドを作成
        xBatchCommand = afCreateCommand("upload", tAirTriqInfo(xIdx))
        If xBatchCommand = "" Then
            Exit Function
        End If

        Call csPutLog("afUploadMode", "アップロードファイル:" & tAirTriqInfo(xIdx).FileName & ", アップロード元パス:" & tAirTriqInfo(xIdx).AspitDir, "gwp120", CInt(agLogFlg))
        
        ' DCAをバッチ実行
        If afRunBatch(xBatchCommand) = False Then
            GoTo ErrorHandler
        End If
    
        ' 実行結果文字列を解析してアップロード処理状態を取得
'' chg-sta 2006/12/07
        If afParseExeMessage(xReturnMessage()) = False Then
            Call csPutLog("afUploadMode", "DCA出力メッセージ確認エラー", "Err_gwp120")
            GoTo ErrorHandler
        End If

        For xIdx2 = 0 To UBound(xReturnMessage)
            Select Case CStr(xReturnMessage(xIdx2))
                Case "202"
                    ' アップロード元ディレクトリにファイルが何も無かった
                    Call csPutLog("afUploadMode", "指定されたフォルダにはファイルがありませんでした。", "gwp120", CInt(agLogFlg))
                Case "203"
                    ' アップロード対象のファイルが見つからなかった
                    Call csPutLog("afUploadMode", "指定されたアップロード対象のファイルはありませんでした。(" & tAirTriqInfo(xIdx).AspitDir & "\" & tAirTriqInfo(xIdx).FileName & ")", "gwp120", CInt(agLogFlg))
                Case "000"
                    ' 通信障害エラー
                    xErrMsg = "通信障害が発生しました。ネットワークの接続、設定などを確認してください。エラー(" & xReturnMessage(xIdx2) & ")"
                    Call csPutLog("afUploadMode", xErrMsg, "Err_gwp120")
                    Call asSetErrorMailLog(xErrMsg)
                    GoTo ErrorHandler
                Case ""
                    ' アップロード成功
                    Call csPutLog("afUploadMode", "アップロードファイル:" & tAirTriqInfo(xIdx).FileName & ", アップロード元パス:" & tAirTriqInfo(xIdx).AspitDir, "gwp120", CInt(agLogFlg))
                    ' 処理ファイルをリネーム
                    If afChangeFileName(tAirTriqInfo(xIdx)) = False Then
                        GoTo ErrorHandler
                    End If
                Case Else
                    ' その他エラー
                    xErrMsg = "アップロード中にエラーが発生しました。エラー(" & xReturnMessage(xIdx2) & ")"
                    Call csPutLog("afUploadMode", xErrMsg, "Err_gwp120")
                    Call asSetErrorMailLog(xErrMsg)
                    GoTo ErrorHandler
            End Select
        Next xIdx2
''          If afParseExeMessage("upload", xReturnMessage) = False Then
''                ' アップロード処理に失敗している
''              GoTo ErrorHandler
''          End If
'' chg-end 2006/12/07

'' add-sta 2007/01/16
NextData:
'' add-end 2007/01/16
    Next xIdx

    Call csPutLog("afUploadMode", "ファイルアップロード終了", "gwp120", CInt(agLogFlg))
    afUploadMode = True
    Exit Function

ErrorHandler:
    Call csPutLog("afUploadMode", "異常終了：ファイルアップロード", "Err_gwp120")
End Function

Private Function afDeleteMode(ByRef tAirTriqInfo() As AirTriqInfo, Optional ByVal pDelIdx As Long = -1) As Boolean
'********************************************************************************
'*  関数名　　: afDeleteMode
'*  版数　　　: 001
'*  機能概要　: AirTriq上のファイルを削除
'*  引数　　　: tAirTriqInfo: AirTriq情報保持ユーザ定義型配列
'*            : pDelIdx: 削除対象インデックス
'*  戻り値　　: True:正常, False:異常
'*  備考　　　: ダウンロード処理後に引き続き削除処理を呼ぶ場合は第2引数で直接削除対象のインデックスを指定する
'*  更新履歴　: 2006/05/19 Rev 6.5.19 新規作成 by 安倍
'********************************************************************************
    Dim xBatchCommand As String
    Dim xReturnMessage() As String
    Dim xIdx As Long
    Dim xIdx2 As Long
    Dim xErrMsg As String
    
    On Error GoTo ErrorHandler
    afDeleteMode = False
    
    Call csPutLog("afDeleteMode", "ファイル削除開始", "gwp120", CInt(agLogFlg))
    
    For xIdx = 0 To UBound(tAirTriqInfo)
    
'' del-sta 2008/05/13
'' add-sta 2007/01/16
'        If Trim(CStr(tAirTriqInfo(xIdx).FileName)) = "" Then
'            ' 対象ファイル名の指定が無い場合
'            Select Case CLng(aglngSyoriGroup)
'                Case GROUP_MASTER_UPLOAD
'                    ' ローカルプログラムアップロード時はファイル名の指定が無くても処理続行
'                Case Else
'                    ' ファイル名の指定が無いので処理を行わない
'                    GoTo SkipHandler
'            End Select
'        End If
'' add-end 2007/01/16
'' del-end 2008/05/13

        If pDelIdx >= 0 Then
            If xIdx <> pDelIdx Then
                GoTo SkipHandler
            End If
        End If
        
        Call csPutLog("afDeleteMode", "削除ファイル:" & tAirTriqInfo(xIdx).FileName & ", 接続先パス:" & tAirTriqInfo(xIdx).AirTriqDir, "gwp120", CInt(agLogFlg))

        ' 実行コマンドを作成
        xBatchCommand = afCreateCommand("delete", tAirTriqInfo(xIdx))
        If xBatchCommand = "" Then
            Exit Function
        End If
        
        ' DCAをバッチ実行
        If afRunBatch(xBatchCommand) = False Then
            GoTo ErrorHandler
        End If
    
        ' 実行結果文字列を解析して削除処理状態を取得
'' chg-sta 2006/12/07
        If afParseExeMessage(xReturnMessage()) = False Then
            Call csPutLog("afDeleteMode", "DCA出力メッセージ確認エラー", "Err_gwp120")
            GoTo ErrorHandler
        End If

        For xIdx2 = 0 To UBound(xReturnMessage)
            Select Case CStr(xReturnMessage(xIdx2))
                Case "201"
                    ' 指定ディレクトリにはファイルが何も無かった
                    Call csPutLog("afDeleteMode", "指定されたフォルダにはファイルがありませんでした。:", "gwp120", CInt(agLogFlg))
                Case "404"
                    ' 指定された削除対象ファイルが無かった
                    Call csPutLog("afDeleteMode", "指定された削除対象のファイルはありませんでした。(" & tAirTriqInfo(xIdx).AirTriqDir & "\" & tAirTriqInfo(xIdx).FileName & ")", "gwp120", CInt(agLogFlg))
                Case "000"
                    ' 通信障害エラー
                    xErrMsg = "通信障害が発生しました。ネットワークの接続、設定などを確認してください。エラー(" & xReturnMessage(xIdx2) & ")"
                    Call csPutLog("afDeleteMode", xErrMsg, "Err_gwp120")
                    Call asSetErrorMailLog(xErrMsg)
                    GoTo ErrorHandler
                Case ""
                    ' ダウンロード成功
                    Call csPutLog("afDeleteMode", "削除ファイル:" & tAirTriqInfo(xIdx).FileName & ", 接続先パス:" & tAirTriqInfo(xIdx).AirTriqDir, "gwp120", CInt(agLogFlg))
                Case Else
                    ' その他エラー
                    xErrMsg = "削除中にエラーが発生しました。エラー(" & xReturnMessage(xIdx2) & ")"
                    Call csPutLog("afDeleteMode", xErrMsg, "Err_gwp120")
                    Call asSetErrorMailLog(xErrMsg)
                    GoTo ErrorHandler
            End Select
        Next xIdx2
''          If afParseExeMessage("delete", xReturnMessage) = False Then
''               ' 削除処理に失敗している
''              GoTo ErrorHandler
''          End If
'' chg-end 2006/12/07

SkipHandler:
    Next xIdx
    
    Call csPutLog("afDeleteMode", "ファイル削除終了", "gwp120", CInt(agLogFlg))
    afDeleteMode = True
    Exit Function

ErrorHandler:
    Call csPutLog("afDeleteMode", "異常終了：ファイル削除", "Err_gwp120")
End Function

Sub asSetMailLog(apstrMsg As String)
'********************************************************************************
'*  関数名　　: asSetMailLog
'*  版数　　　: 001
'*  機能概要　: L_ﾒｰﾙF出力文字列配列を作成
'*  引数　　　: apstrMsg: 出力文字列
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2006/05/19 Rev 6.5.19 新規作成 by 安倍
'********************************************************************************
    Dim xIdx As Long

    xIdx = cGetArrayCount2(agMailLog)
    ReDim Preserve agMailLog(xIdx)
    agMailLog(xIdx) = apstrMsg
End Sub

Sub asSetErrorMailLog(ByVal apstrMsg As String)
'********************************************************************************
'*  関数名　　: asSetErrorMailLog
'*  版数　　　: 001
'*  機能概要　: L_ﾒｰﾙF出力エラー文字列配列を作成
'*  引数　　　: apstrMsg: 出力エラー文字列
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2006/12/07 Rev6.11.30 新規作成 by 安倍
'********************************************************************************
    Dim xIdx As Long

    xIdx = cGetArrayCount2(agstrError)
    ReDim Preserve agstrError(xIdx)
    agstrError(xIdx) = apstrMsg
End Sub

Private Function afRunBatch(ByVal BatchCommand As String) As Boolean
'********************************************************************************
'*  関数名　　: afRunBatch
'*  版数　　　: 001
'*  機能概要　: バッチファイルを実行
'*  引数　　　: BatchCommand: 実行対象バッチコマンド文字列
'*  戻り値　　: True:正常, False:異常
'*  備考　　　: 現状、バッチファイルからのエラーコードを取得できないため
'*            : バッチ内でのエラーを直接返すことはできません
'*  更新履歴　: 2006/05/19 Rev 6.5.19 新規作成 by 安倍
'********************************************************************************
    Dim WSH, wExec, sCmd As String, Result As String
   
    On Error GoTo ErrorHandler

    sCmd = BatchCommand
    afRunBatch = False
    
    ' DCA実行開始日時を取得
    agstrDCATime = Format(Now, "yyyy/mm/dd hh:nn:ss")
    
    'ﾛｸﾞ出力 (基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afRunBatch", "コマンド開始", "gwp120", CInt(agLogFlg))
    
    Set WSH = CreateObject("WScript.Shell")
    '' Set wExec = WSH.Exec("%ComSpec% /c " & sCmd)
    '' Set wExec = WSH.Exec("C:\WINNT\system32\cmd.exe /c " & sCmd)
    
    '' Do While wExec.Status = 0
    ''    DoEvents
    '' Loop
    '' ReturnMessage = wExec.Stdout.ReadAll
''    MsgBox ReturnMessge
    
    WSH.Run "%ComSpec% /c " & sCmd, , True
    
    'ﾛｸﾞ出力 (基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afRunBatch", "コマンド終了", "gwp120", CInt(agLogFlg))

    Set wExec = Nothing
    Set WSH = Nothing
    
    afRunBatch = True
    Exit Function
    
ErrorHandler:
    Call csPutLog("afRunBatch", "異常終了(" & Err.Description & ")：コマンド実行 [" & sCmd & "]", "Err_gwp120")
End Function

Sub asSetLogData(apstrST As String, apstrET As String)
'************************************************************************
'* 関数名　　: asSetLogData()
'* 版数　　　: 001
'* 機能概要　: ﾒｯｾｰｼﾞ作成
'* 引数　　　:
'* 戻り値　　:
'* 備考　　　:
'* 更新履歴　: 2006/05/19 Rev 6.5.19 新規作成 by 安倍
'************************************************************************
Dim apIdx As Long
Dim apstrMail As String
Dim aplngCnt As Long
    
    Call cDaoGetData("M_ｺﾝﾄﾛｰﾙ", "ASP担当ﾒｰﾙｱﾄﾞﾚｽ", "ID=1", apstrMail)
    
    aplngCnt = cGetArrayCount2(agstrError)
    If aplngCnt <> 0 Then
        ReDim Preserve agstrLogData(6, aplngCnt + 4)
        For apIdx = 0 To UBound(agstrLogData, 2)
            agstrLogData(0, apIdx) = "gwp120"   'ﾌﾟﾛｸﾞﾗﾑID
            agstrLogData(1, apIdx) = apstrMail  'ﾒｰﾙｱﾄﾞﾚｽ
            agstrLogData(2, apIdx) = ""         'ﾌｧｲﾙ名
            agstrLogData(3, apIdx) = apIdx      '行番号
            agstrLogData(4, apIdx) = ""         '企業名
            agstrLogData(5, apIdx) = ""         '営業所名
            
            'ﾒｯｾｰｼﾞ
            Select Case apIdx
            Case 0
                agstrLogData(6, apIdx) = "～ＡＩＲＴＲＩＱ_異常終了～"   'subject
            Case 1
                agstrLogData(6, apIdx) = "バッチ処理で以下のエラーが発生しました"
            Case aplngCnt + 2
                agstrLogData(6, apIdx) = "処理開始時間：" & apstrST
            Case aplngCnt + 3
                agstrLogData(6, apIdx) = "処理終了時間：" & apstrET
            Case aplngCnt + 4
                agstrLogData(6, apIdx) = "バッチ処理は､上記エラーの為失敗しました"
                agstrLogData(3, apIdx) = 99999      '行番号
            Case Else
                agstrLogData(6, apIdx) = agstrError(apIdx - 2)
            End Select
        Next
    Else
        aplngCnt = cGetArrayCount2(agMailLog)
        ReDim Preserve agstrLogData(6, aplngCnt + 3)
        For apIdx = 0 To UBound(agstrLogData, 2)
            agstrLogData(0, apIdx) = "gwp120"   'ﾌﾟﾛｸﾞﾗﾑID
            agstrLogData(1, apIdx) = apstrMail  'ﾒｰﾙｱﾄﾞﾚｽ
            agstrLogData(2, apIdx) = ""         'ﾌｧｲﾙ名
            agstrLogData(3, apIdx) = apIdx      '行番号
            agstrLogData(4, apIdx) = ""         '企業名
            agstrLogData(5, apIdx) = ""         '営業所名
            'ﾒｯｾｰｼﾞ
            Select Case apIdx
            Case 0
                agstrLogData(6, apIdx) = "～ＡＩＲＴＲＩＱ_結果報告～"   'subject
            Case 1
                agstrLogData(6, apIdx) = "正常終了"
            Case aplngCnt + 2
                agstrLogData(6, apIdx) = "処理開始時間：" & apstrST
            Case aplngCnt + 3
                agstrLogData(6, apIdx) = "処理終了時間：" & apstrET
                agstrLogData(3, apIdx) = 99999      '行番号
            Case Else
                agstrLogData(6, apIdx) = agMailLog(apIdx - 2)
            End Select
        Next
    End If
    
End Sub

Function LenMbcs(ByVal str As String) As Long
'************************************************************************
'*  関数名　　: LenMbcs(ByVal str As String)
'*  版数　　　: 001
'*  機能概要　: 文字列(引数)のバイト数を返す
'*  引数　　　: str:文字列
'*  戻り値　　: バイト数
'*  備考　　　:
'*  更新履歴　: 2006/05/19 Rev 6.5.19 新規作成 by 安倍
'************************************************************************

   LenMbcs = LenB(StrConv(str, vbFromUnicode))
   
End Function


Function afMkSyorichuF() As Boolean
'************************************************************************
'*  関数名　　: afMkSyorichuF
'*  版数　　　: 001
'*  機能概要　: ｴﾗｰ判定用にSyorichu.datを作成
'*  引数　　　:
'*  戻り値　　: true 成功　false 失敗
'*  備考　　　:
'*  更新履歴　: 2008/05/13 Rev 8.5.13 新規作成 by大庭
'************************************************************************
Dim xFileName As String
Dim xFreefile As Integer
Dim xFilelength As Long
Dim xMsg As String
Dim xSysDate As String
    
    afMkSyorichuF = False
    
    On Error GoTo ErrPrc

    xSysDate = Format(Now, "yyyy/mm/dd hh:nn:ss")
    xMsg = "gwp120;処理開始時間：" & xSysDate & Chr(13) & Chr(10)

    'ﾀﾞﾐｰﾌｧｲﾙ作成
    xFreefile = FreeFile
    xFileName = agtDCAInfo.ExePath & "\syorichu.dat"
    Open xFileName For Binary Access Write As xFreefile
    xFilelength = LOF(xFreefile)
    Put xFreefile, xFilelength + 1, xMsg
    Close xFreefile

    afMkSyorichuF = True
    
    Exit Function
    
ErrPrc:
    Call csPutLog("afMkSyorichuF", "syorichu.dat作成失敗;エラー(" & Err.Number & ":" & Err.Description & ")", "Err_gwp120")
End Function

Function afKillSyorichuF() As Boolean
'************************************************************************
'*  関数名　　: afKillSyorichuF
'*  版数　　　: 001
'*  機能概要　: ｴﾗｰ判定用のSyorichu.datを削除
'*  引数　　　:
'*  戻り値　　: true 成功　false 失敗
'*  備考　　　:
'*  更新履歴　: 2008/05/13 Rev 8.5.13 新規作成 by大庭
'************************************************************************

afKillSyorichuF = False
    
    On Error GoTo ErrPrc

    If Dir(agtDCAInfo.ExePath & "\syorichu.dat") <> "" Then
        Kill (agtDCAInfo.ExePath & "\syorichu.dat")
    End If

    afKillSyorichuF = True
    
    Exit Function
    
ErrPrc:
    Call csPutLog("afKillSyorichuF", "syorichu.dat削除失敗;エラー(" & Err.Number & ":" & Err.Description & ")", "Err_gwp120")
End Function










