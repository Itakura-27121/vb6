Attribute VB_Name = "gnp070"
'************************************************************************
'   プログラム名 ：出荷確定データ抽出(GNP070)
'*  更新履歴　: 2003/06/26 Ver 3.6.27 複数企業対応  by 藤田
'*  更新履歴　: 2005/10/01 Ver 5.10.1 対象企業を引数として受取るよう修正,ログ吐き出し機能追加  by 山村
'*  更新履歴　: 2009/10/02 Ver 9.10.2 抽出日時が更新されないバグ修正  by 山村
'*  更新履歴　:2021/12/09【保守対応】発注単位が取得出来ない場合の出力内容修正(help-7164) by 西野
'************************************************************************
Option Explicit
Option Base 0

'「待ち」を入れるためのAPI
Private Declare Sub Sleep Lib "Kernel32" _
     (ByVal DWMILLISECONDS As Long)

Private agSyoriData() As String     '処理データ
Private agCtrlData() As String      'M_ｺﾝﾄﾛｰﾙデータ
Private agIdx As Long               'カウンタ
Private apKigyoCd As String         '引継ぎ企業CD
Private apFtpPath As String         '配置FTPﾊﾟｽ
Private apZenkaiTime As String      '前回抽出時間
Private agFreefile As Integer       'ファイル番号
Private agSendPath As String        'パス名(送信用)
Private agSendFile As String        '出荷データﾌｧｲﾙ名(送信用)
Private agTempFile As String        '出荷データﾌｧｲﾙ名(作業用)
Private agFileError As String       'DATファイルエラーメッセージ
Private agRetryCnt As Integer       'エラー時は5回までリトライ
Private agstrStartTime As String    '起動時間
Private agstrEndTime As String      '終了時間
Private agRetryProg As Boolean      'プログラム再度実行フラグ
Private agRecCnt As Long            'レコード件数
Private agHFSyoriDate As String     'データ処理日付(ヘッダ・フッタ用)
Private agHFTime As String          'データ処理時間(ヘッダ・フッタ用)

Private agLogFlg As String          'ﾛｸﾞ吐出しﾌﾗｸﾞ(INIより取得)

'アンマッチデータヘッダ構造体
Private Type FTP_Head
    Kubun As String * 1             'レコード区分
    Syubetu As String * 2           'データ種別
    SyoriDate As String * 8         'データ処理日付
    Time As String * 6              'データ処理時間
    KigyoCd As String * 8           '企業CD
    Kensu As String * 6             'レコード件数
    Bikou As String * 99            '備考
End Type

'アンマッチデータフッタ構造体
Private Type FTP_Foot
    Kubun As String * 1             'レコード区分
    Syubetu As String * 2           'データ種別
    SyoriDate As String * 8         'データ処理日付
    Time As String * 6              'データ処理時間
    KigyoCd As String * 8           '企業CD
    Kensu As String * 6             'レコード件数
    Bikou As String * 99            '備考
End Type

'アンマッチデータヘッダ構造体
Private Type TXT_Head
    Kubun As String * 1             'レコード区分
    Syubetu As String * 2           'データ種別
    DenpyoNo As String * 8          '伝票番号
    HKigyoCd As String * 8          '発注企業CD
    TenpoCd As String * 4           '店舗CD
    BumonCd As String * 4           '部門CD
    DenpyoKubun As String * 1       '伝票区分
    ShiharaiKubun As String * 1     '支払区分
    HacchuDay As String * 8         '発注日
    SyukkaDay As String * 8         '出荷日
    UriageDay As String * 8         '売上日
    JKigyoCd As String * 8          '受注企業CD
    EigyoCd As String * 3           '受注企業営業所CD
    SyukkaKubun As String * 1       '出荷区分
    Bikou As String * 65            '備考
End Type

'アンマッチデータ明細構造体
Private Type TXT_Meisai
    Kubun As String * 1             'レコード区分
    Syubetu As String * 2           'データ種別
    DenpyoNo As String * 8          '伝票番号
    GyoNo As String * 2             '行番号
    KigyoSCd As String * 13         '企業商品CD
    ShiireSCd As String * 13        '仕入先商品CD
    Tanisu As String * 10           '発注単位数
    Lotsu As String * 8             '発注ロット数
    Tani As String * 8              '発注単位
    Fugou As String * 1             '数量符号
    Suryo As String * 10            '数量
    Gentanka As String * 9          '原単価
    GenkaFugou As String * 1        '原価金額符号
    GenkaKin As String * 10         '原価金額
    Bikou As String * 34            '備考
End Type

Private Sub Main()
'************************************************************************
'* 関数名　　: Main()
'* 版数　　　: 001
'* 機能概要　: 出荷確定データ抽出起動の上位関数(再度実行のため)
'* 引数　　　:
'* 戻り値　　:
'* 備考　　　:
'* 更新履歴　: 2002/11/08 Ver 001 版数を001とする  by 不老
'************************************************************************
Dim xSql As String          'SQL文
Dim xRow As Integer         'ﾚｺｰﾄﾞ件数
Dim xIdx As Integer         'ｶｳﾝﾀ
Dim xResult As Integer      '検索結果
Dim xKigyoInfo() As String  '企業情報

On Error GoTo ErrorHandler

    agLogFlg = Trim(INIGetSettingString("LOG", "GNP070", CurDir & "\CONST.INI"))
    If agLogFlg = "" Then agLogFlg = "0"

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("Main", "処理開始", "gnp070", CInt(agLogFlg))

    'ﾃﾞｰﾀﾍﾞｰｽ接続
    If Not (cfConnectDatabase) Then
        Call csPutLog("cfConnectDatabase", "ﾃﾞｰﾀﾍﾞｰｽ接続ｴﾗｰ", "Err_gnp070")
        Exit Sub
    End If
    
     '引継ぎ情報
    apKigyoCd = Command()
   
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("Main", "処理企業CD:" & apKigyoCd, "gnp070", CInt(agLogFlg))
   
    'L_メール用配列クリア
    Erase agstrLogData
    Erase agstrError
    
    '起動時間取得
    agstrStartTime = Format(Now, "yyyy/mm/dd hh:nn:ss")
    
    'エラー時は5回までリトライ
    agRetryCnt = 0
    
    'APRICE:CD/PATH(INI)取得
'    apKigyoCd = Trim(INIGetSettingString("APRICE", "COMCD", CurDir & "\CONST.INI"))
'    apFtpPath = Trim(INIGetSettingString("APRICE", "PATH", CurDir & "\CONST.INI"))
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("Main", "抽出先FTPﾊﾟｽ取得", "gnp070", CInt(agLogFlg))
    
    xSql = "SELECT 企業CD,未承認FTPﾊﾟｽ,ｱﾝﾏｯﾁFTPﾊﾟｽ,出荷FTPﾊﾟｽ,IsNull(出荷ﾃﾞｰﾀ抽出日時,'') " & _
           "FROM M_FTP抽出企業管理 " & _
           "WHERE 企業CD=" & apKigyoCd
    xResult = cDaoSel2Mem(xSql, xKigyoInfo())      'ﾃﾞｰﾀ取得（戻り値ｾｯﾄ）
    Select Case xResult
    Case SQL_SUCCESS
    Case SQL_NG
        Call csPutLog("Main", dbErrDescription, "Err_gnp070")
        GoTo ErrorHandler
    Case Else
        Call csPutLog("Main", "抽出先FTPﾊﾟｽが設定されていません", "Err_gnp070")
    End Select
    
    xRow = cGetArrayCount(xKigyoInfo)
    
    For xIdx = 0 To xRow - 1
    
        apKigyoCd = xKigyoInfo(0, xIdx)
        agSendPath = xKigyoInfo(3, xIdx)
        apZenkaiTime = xKigyoInfo(4, xIdx)
        '出荷データ抽出起動
'        Do
'            agRetryProg = True
'            Call GNP070_Main
'        Loop Until agRetryProg = True
        If Not (GNP070_Main) Then GoTo ErrorHandler
    Next

    '前回出荷抽出日時(M_ｺﾝﾄﾛｰﾙ)更新
    If afUpdate_Tyuusyutu = False Then
        agstrEndTime = Format(Now, "yyyy/mm/dd hh:nn:ss") '終了時間取得
        Call csInsBatchLog("GNP070", agstrStartTime, agstrEndTime, CStr(dbErrDescription))
        Call asSetLogData(agstrStartTime, agstrEndTime)
        Call csLMailSet(agstrLogData())
        Exit Sub
    End If
    
    '終了ログ出力
    agstrEndTime = Format(Now, "yyyy/mm/dd hh:nn:ss") '終了時間取得
    Call csInsBatchLog("GNP070", agstrStartTime, agstrEndTime, CStr(dbErrDescription))
    Call asSetLogData(agstrStartTime, agstrEndTime)
    Call csLMailSet(agstrLogData())
    
    'データベース切断
    Call cfCloseDatabase
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("Main", "処理終了", "gnp070", CInt(agLogFlg))
    
    Exit Sub

ErrorHandler:
    
    '終了ログ出力
    agstrEndTime = Format(Now, "yyyy/mm/dd hh:nn:ss") '終了時間取得
    Call csInsBatchLog("GNP070", agstrStartTime, agstrEndTime, CStr(dbErrDescription))
    Call asSetLogData(agstrStartTime, agstrEndTime)
    Call csLMailSet(agstrLogData())
    
    'データベース切断
    Call cfCloseDatabase
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("Main", "処理終了", "gnp070", CInt(agLogFlg))
    
End Sub

Private Function GNP070_Main()
'************************************************************************
'* 関数名　　: GNP070_Main()
'* 版数　　　: 001
'* 機能概要　: 出荷確定データ抽出起動
'* 引数　　　:
'* 戻り値　　:
'* 備考　　　:
'* 更新履歴　: 2002/11/08 Ver 001 版数を001とする  by 不老
'************************************************************************
On Error GoTo ErrorHandler
    
    GNP070_Main = False
    
    '出荷確定データ取得
    If afGetData = False Then
'        agstrEndTime = Format(Now, "yyyy/mm/dd hh:nn:ss") '終了時間取得
'        Call csInsBatchLog("GNP070", agstrStartTime, agstrEndTime, CStr(dbErrDescription))
'        Call asSetLogData(agstrStartTime, agstrEndTime)
'        Call csLMailSet(agstrLogData())
'        Call cfCloseDatabase
        Exit Function
    End If
    
    '一時作業ファイル出力
    If afMakeDat = False Then
'        agstrEndTime = Format(Now, "yyyy/mm/dd hh:nn:ss") '終了時間取得
'        Call asErrorSet(agFileError)
'        Call csInsBatchLog("GNP070", agstrStartTime, agstrEndTime, CStr(agFileError))
'        Call asSetLogData(agstrStartTime, agstrEndTime)
'        Call csLMailSet(agstrLogData())
'        Call cfCloseDatabase
        Exit Function
    End If

    'データ送信パス取得
    dbSQL = "SELECT ﾃﾞｰﾀ送信ﾌｧｲﾙﾊﾟｽ " & _
            "FROM M_ｺﾝﾄﾛｰﾙ WHERE ID = 1"
    If cDaoSel2Mem(dbSQL, agCtrlData()) <> SQL_SUCCESS Then
'        agstrEndTime = Format(Now, "yyyy/mm/dd hh:nn:ss") '終了時間取得
'        Call asErrorSet(dbErrDescription)
'        Call csInsBatchLog("GNP070", agstrStartTime, agstrEndTime, CStr(dbErrDescription))
'        Call asSetLogData(agstrStartTime, agstrEndTime)
'        Call csLMailSet(agstrLogData())
'        Call cfCloseDatabase
        Exit Function
    End If
    cSetYenMark (agCtrlData(0, 0))
    agSendFile = agCtrlData(0, 0) & agSendPath & "\"
    
    '出荷確定データファイルの移動と名前の変更
    If afRenameFile = False Then
'        agstrEndTime = Format(Now, "yyyy/mm/dd hh:nn:ss") '終了時間取得
'        Call asErrorSet(agFileError)
'        Call csInsBatchLog("GNP070", agstrStartTime, agstrEndTime, CStr(agFileError))
'        Call asSetLogData(agstrStartTime, agstrEndTime)
'        Call csLMailSet(agstrLogData())
'        Call cfCloseDatabase
        Exit Function
    End If
    
    GNP070_Main = True
    
    Exit Function

ErrorHandler:
    
'    'エラー時は5回までリトライ
'    agRetryCnt = agRetryCnt + 1
'    If agRetryCnt < 5 Then
'        DoEvents
'        Sleep 20000     '20秒待機
'        agRetryProg = False
'    End If
    
    '終了ログ出力
    agstrEndTime = Format(Now, "yyyy/mm/dd hh:nn:ss") '終了時間取得
    Call csInsBatchLog("GNP070", agstrStartTime, agstrEndTime, CStr(dbErrDescription))
    Call asSetLogData(agstrStartTime, agstrEndTime)
    Call csLMailSet(agstrLogData())
    
End Function

Private Function afGetData() As Boolean
'************************************************************************
'*  関数名　　: Private Function afGetData() As Boolean
'*  版数　　　: 001
'*  機能概要　: 出荷確定データ取得
'*  引数　　　:
'*  戻り値　　: True : 成功 ,False : 異常終了
'*  備考　　　:
'*  更新履歴　: 2002/11/08 Ver 001 版数を001とする  by 不老
'************************************************************************
Dim xTempTbl() As String
Dim xTyuusyutu As String
Dim xRetry As Integer
    
    afGetData = False

On Error GoTo ErrorHandler
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afGetData", "出荷ﾃﾞｰﾀ取得", "gnp070", CInt(agLogFlg))
    

'    'M_ｺﾝﾄﾛｰﾙからデータ取得
'    dbSQL = "SELECT isnull(前回出荷抽出日時,'0000/00/00') FROM M_ｺﾝﾄﾛｰﾙ WHERE ID = 1;"
'
'    Select Case cDaoSel2Mem(dbSQL, xTempTbl())
'    Case SQL_SUCCESS
'        'Call cEMsg("正常終了")
'        xTyuusyutu = xTempTbl(0, 0)
'    Case SQL_DATA_NONE
'        'Call cEMsg("実行データ無し")
''        dbErrDescription = "前回出荷抽出日時が未設定"
'        Call asErrorSet(dbErrDescription)
'        Exit Function
'    Case SQL_NG
'        'Call cEMsg("前回出荷抽出日時でエラー")
''        dbErrDescription = "前回出荷抽出日時でエラー"
'        Call asErrorSet(dbErrDescription)
'        Exit Function
'    End Select
    
SQLRetry:
    
    adoConn.CommandTimeout = 300
    xRetry = 0  'リトライ回数初期化
    dbRecCnt = 0

    '出荷確定データの取得
    dbSQL = "SELECT"
    dbSQL = dbSQL & " S_売上伝票HF.企業伝票番号"
    dbSQL = dbSQL & ",S_売上伝票MF.企業CD"
    dbSQL = dbSQL & ",S_売上伝票HF.店舗CD"
    dbSQL = dbSQL & ",S_売上伝票HF.部門CD"
    dbSQL = dbSQL & ",S_売上伝票HF.伝票区分"
    dbSQL = dbSQL & ",S_売上伝票HF.支払区分"
    dbSQL = dbSQL & ",S_売上伝票HF.発注日"
    dbSQL = dbSQL & ",S_売上伝票HF.出荷日"
    dbSQL = dbSQL & ",S_売上伝票HF.売上日"
    dbSQL = dbSQL & ",S_売上伝票HF.仕入先CD"
    dbSQL = dbSQL & ",S_売上伝票HF.仕入先営業所CD"
    dbSQL = dbSQL & ",0"
    dbSQL = dbSQL & ",S_売上伝票MF.行番号"
    dbSQL = dbSQL & ",S_売上伝票MF.企業食材CD"
    dbSQL = dbSQL & ",S_売上伝票MF.業者食材CD"
    dbSQL = dbSQL & ",S_売上伝票MF.発注数量"
    dbSQL = dbSQL & ",S_売上伝票MF.出荷数量"
    dbSQL = dbSQL & ",S_売上伝票MF.売上単価"
    dbSQL = dbSQL & ",S_売上伝票MF.売上金額"
'    dbSQL = dbSQL & "FROM S_売上伝票HF INNER JOIN S_売上伝票MF ON (S_売上伝票HF.企業伝票番号 = S_売上伝票MF.企業伝票番号) AND (S_売上伝票HF.企業CD = S_売上伝票MF.企業CD) "
    dbSQL = dbSQL & " FROM (SELECT * FROM S_売上伝票HF WHERE 企業CD=" & apKigyoCd & " AND 更新日付 > '" & apZenkaiTime & "') S_売上伝票HF"
'    dbSQL = dbSQL & " FROM (SELECT * FROM S_売上伝票HF WHERE 企業CD=" & apKigyoCd & " AND 更新日付 > '2009/08/06 02:30:09' AND 更新日付 < '2009/08/07 02:31:51') S_売上伝票HF"
    dbSQL = dbSQL & " INNER JOIN S_売上伝票MF"
    dbSQL = dbSQL & "    ON S_売上伝票HF.企業伝票番号 = S_売上伝票MF.企業伝票番号"
    dbSQL = dbSQL & "   AND S_売上伝票HF.企業CD = S_売上伝票MF.企業CD "
'    dbSQL = dbSQL & "WHERE (S_売上伝票HF.更新日付 > '" & apZenkaiTime & "')"
'    dbSQL = dbSQL & "AND (S_売上伝票MF.企業CD = " & apKigyoCd & ") "
    dbSQL = dbSQL & "ORDER BY 1, 13;"
    Select Case cDaoSel2Mem(dbSQL, agSyoriData())
    Case SQL_SUCCESS
        'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
        Call csPutLog("Main", "取得件数：" & UBound(agSyoriData(), 2) & "件", "gnp070", CInt(agLogFlg))
        'Call cEMsg("正常終了")
        dbErrDescription = "正常終了"
    Case SQL_DATA_NONE
        'Call cEMsg("実行データ無し")
        dbErrDescription = "正常終了"
    Case SQL_NG
        'Call cEMsg("出荷確定データ抽出でエラー")
        If xRetry < 5 Then
            Call csPutLog("afGetData", dbErrDescription, "Err_gnp070")
            xRetry = xRetry + 1
            DoEvents
            Sleep 20000
            GoTo SQLRetry
        End If
'        dbErrDescription = "出荷確定データ抽出でエラー"
        Call asErrorSet(dbErrDescription)
        Exit Function
    End Select
    
    afGetData = True
    Exit Function

ErrorHandler:
    dbErrNumber = Err.Number
    dbErrDescription = Replace(Err.Description, "'", "")
    Call csPutLog("afGetData", Err.Description, "Err_gnp070")
    Call asErrorSet(Err.Description)
    On Error GoTo 0

End Function

Private Function afMakeDat() As Boolean
'************************************************************************
'*  関数名　　: Private Function afMakeDat() As Boolean
'*  版数　　　: 001
'*  機能概要　: 出荷確定データ(テキスト)を出力する
'*  引数　　　:
'*  戻り値　　: True : 成功 ,False : 異常終了
'*  備考　　　:
'*  更新履歴　: 2002/11/08 Ver 001 版数を001とする  by 不老
'************************************************************************
Dim xDenpyoNo As Long

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afMakeDat", "出荷ﾃﾞｰﾀ出力", "gnp070", CInt(agLogFlg))

    '初期化
    afMakeDat = False
    xDenpyoNo = 0           '企業伝票番号キー
    
    '作業ファイル名設定
    agTempFile = CurDir & "\tempftpsyukka.dat"
    
    'tmpファイルの消去
    If Dir(agTempFile) <> "" Then
        Kill agTempFile
    End If
    
    'ファイルオープン
    agFreefile = FreeFile
    Open agTempFile For Binary Access Write As agFreefile

    'ファイルヘッダ出力
    If afMakeFile_Head = False Then GoTo afMakeDat_Err
    
    '出荷確定データ件数分ループ
'    For agIdx = 0 To UBound(agSyoriData, 2)
    For agIdx = 0 To dbRecCnt - 1
        
        '伝票番号ブレーク
        If xDenpyoNo <> agSyoriData(0, agIdx) Then
        
            '出荷確定データヘッダ出力
            If afMakeTxt_Head = False Then GoTo afMakeDat_Err
            xDenpyoNo = agSyoriData(0, agIdx)
        End If
        
        '出荷確定データ明細出力
        If afMakeTxt_Meisai = False Then GoTo afMakeDat_Err
    
    Next agIdx  '出荷確定データ件数分ループ
        
    'ファイルフッタ出力
    If afMakeFile_Foot = False Then GoTo afMakeDat_Err
          
    'ファイルクローズ
    Close agFreefile
    
    '戻り値(正常終了)設定
    afMakeDat = True
    
    Exit Function
    
afMakeDat_Err:

    agFileError = Replace(Err.Description, "'", "")
    Close #agFreefile
    On Error GoTo 0
    
End Function

Private Function afUpdate_Tyuusyutu() As Boolean
'************************************************************************
'*  関数名　　: Private Function afUpdate_Tyuusyutu() As Boolean
'*  版数　　　: 001
'*  機能概要　: 前回出荷抽出日時(M_ｺﾝﾄﾛｰﾙ)更新
'*  引数　　　:
'*  戻り値　　: True : 成功 ,False : 異常終了
'*  備考　　　:
'*  更新履歴　: 2002/11/08 Ver 001 版数を001とする  by 不老
'************************************************************************
On Error GoTo ErrorHandler
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afUpdate_Tyuusyutu", "出荷ﾃﾞｰﾀ抽出日時更新", "gnp070", CInt(agLogFlg))
    
    afUpdate_Tyuusyutu = False

'    dbSQL = "UPDATE M_ｺﾝﾄﾛｰﾙ SET "
'    dbSQL = dbSQL & "前回出荷抽出日時 = '" & agstrStartTime & "', "
'    dbSQL = dbSQL & "ﾕｰｻﾞID = 'GNP070',"
'    dbSQL = dbSQL & "更新日付 = '" & agstrStartTime & "' "
'    dbSQL = dbSQL & "WHERE ID = 1;"
    dbSQL = "UPDATE M_FTP抽出企業管理 SET "
    dbSQL = dbSQL & "出荷ﾃﾞｰﾀ抽出日時 = '" & agstrStartTime & "' "
'    dbSQL = dbSQL & "ﾕｰｻﾞID = 'GNP070',"
'    dbSQL = dbSQL & "更新日付 = '" & agstrStartTime & "' "
    dbSQL = dbSQL & "WHERE 企業CD=" & apKigyoCd
    adoConn.Execute dbSQL
    
    afUpdate_Tyuusyutu = True
    Exit Function

ErrorHandler:
    Call csPutLog("afUpdate_Tyuusyutu", Err.Description, "Err_gnp070")
    dbErrNumber = Err.Number
    dbErrDescription = Replace(Err.Description, "'", "")
    Call asErrorSet(Err.Description)
    On Error GoTo 0

End Function

Private Function afMakeFile_Head() As Boolean
'************************************************************************
'*  関数名　　: Private Function afMakeFile_Head As Boolean
'*  版数　　　: 001
'*  機能概要　: ファイルヘッダ出力
'*  引数　　　:
'*  戻り値　　: True : 成功 ,False : 異常終了
'*  備考　　　:
'*  更新履歴　: 2002/11/05 Ver 001 版数を001とする  by 不老
'************************************************************************
Dim FileHead As FTP_Head
Dim xFilelength As Long

On Error GoTo ErrorHandler

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afMakeDat", "ﾍｯﾀﾞ設定", "gnp070", CInt(agLogFlg))

    '初期化
    afMakeFile_Head = False
    agHFSyoriDate = Format(Now, "yyyymmdd")
    agHFTime = Format(Now, "hhmmss")

    'ファイルヘッダ出力
    FileHead.Kubun = "F"
    FileHead.Syubetu = "00"
    FileHead.SyoriDate = agHFSyoriDate
    FileHead.Time = agHFTime
    FileHead.KigyoCd = Format(apKigyoCd, "00000000")
    FileHead.Kensu = "000000"
    FileHead.Bikou = Space(97) & Chr(13) & Chr(10)
    xFilelength = LOF(agFreefile)
    Put agFreefile, 1, FileHead
    agRecCnt = 0
    
    afMakeFile_Head = True
    
    Exit Function

ErrorHandler:
    
    Call csPutLog("afMakeFile_Head", Err.Description, "Err_gnp070")
    agFileError = "ファイルヘッダ出力でエラーが起こりました"
    On Error GoTo 0

End Function

Private Function afMakeFile_Foot() As Boolean
'************************************************************************
'*  関数名　　: Private Function afMakeFile_Foot As Boolean
'*  版数　　　: 001
'*  機能概要　: ファイルフッタ出力
'*  引数　　　:
'*  戻り値　　: True : 成功 ,False : 異常終了
'*  備考　　　:
'*  更新履歴　: 2002/11/05 Ver 001 版数を001とする  by 不老
'************************************************************************
Dim FileFoot As FTP_Foot
Dim xFilelength As Long

On Error GoTo ErrorHandler

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afMakeFile_Foot", "ﾌｯﾀ設定", "gnp070", CInt(agLogFlg))

    '初期化
    afMakeFile_Foot = False

    'ファイルヘッダ出力
    FileFoot.Kubun = "E"
    FileFoot.Syubetu = "00"
    FileFoot.SyoriDate = agHFSyoriDate
    FileFoot.Time = agHFTime
    FileFoot.KigyoCd = Format(apKigyoCd, "00000000")
    FileFoot.Kensu = Format(agRecCnt, "000000")
    FileFoot.Bikou = Space(97) & Chr(13) & Chr(10)
    xFilelength = LOF(agFreefile)
    Put agFreefile, xFilelength + 1, FileFoot
    
    afMakeFile_Foot = True
    
    Exit Function

ErrorHandler:
    
    Call csPutLog("afMakeFile_Foot", Err.Description, "Err_gnp070")
    agFileError = "ファイルフッタ出力でエラーが起こりました"
    On Error GoTo 0

End Function

Private Function afMakeTxt_Head() As Boolean
'************************************************************************
'*  関数名　　: Private Function afMakeTxt_Head() As Boolean
'*  版数　　　: 001
'*  機能概要　: 出荷確定データヘッダ出力
'*  引数　　　:
'*  戻り値　　: True : 成功 ,False : 異常終了
'*  備考　　　:
'*  更新履歴　: 2002/11/08 Ver 001 版数を001とする  by 不老
'************************************************************************
Dim TxtHead As TXT_Head
Dim xFilelength As Long

On Error GoTo ErrorHandler

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afMakeTxt_Head", "伝票ﾍｯﾀﾞ設定", "gnp070", CInt(agLogFlg))

    afMakeTxt_Head = False
    
    '出荷確定データヘッダ出力
    TxtHead.Kubun = "S"
    TxtHead.Syubetu = "01"
    TxtHead.DenpyoNo = Format(agSyoriData(0, agIdx), "00000000")
    TxtHead.HKigyoCd = Format(agSyoriData(1, agIdx), "00000000")
    TxtHead.TenpoCd = Format(agSyoriData(2, agIdx), "0000")
    TxtHead.BumonCd = Format(agSyoriData(3, agIdx), "0000")
    TxtHead.DenpyoKubun = Format(agSyoriData(4, agIdx), "0")
    TxtHead.ShiharaiKubun = Format(agSyoriData(5, agIdx), "0")
    TxtHead.HacchuDay = Format(agSyoriData(6, agIdx), "yyyymmdd")
    TxtHead.SyukkaDay = Format(agSyoriData(7, agIdx), "yyyymmdd")
    TxtHead.UriageDay = Format(agSyoriData(8, agIdx), "yyyymmdd")
    TxtHead.JKigyoCd = Format(agSyoriData(9, agIdx), "00000000")
    TxtHead.EigyoCd = Format(agSyoriData(10, agIdx), "000")
    TxtHead.SyukkaKubun = Format(agSyoriData(11, agIdx), "0")
    TxtHead.Bikou = Space(63) & Chr(13) & Chr(10)
    xFilelength = LOF(agFreefile)
    Put agFreefile, xFilelength + 1, TxtHead
    agRecCnt = agRecCnt + 1
    
    afMakeTxt_Head = True
    
    Exit Function

ErrorHandler:
    
    Call csPutLog("afMakeTxt_Head", Err.Description, "Err_gnp070")
    agFileError = "出荷確定データヘッダ出力でエラーが起こりました"
    On Error GoTo 0

End Function

Private Function afMakeTxt_Meisai() As Boolean
'************************************************************************
'*  関数名　　: Private Function afMakeTxt_Meisai() As Boolean
'*  版数　　　: 001
'*  機能概要　: 出荷確定データ明細出力
'*  引数　　　:
'*  戻り値　　: True : 成功 ,False : 異常終了
'*  備考　　　:
'*  更新履歴　: 2002/11/08 Ver 001 版数を001とする  by 不老
'************************************************************************
Dim TxtMeisai As TXT_Meisai
Dim xFilelength As Long
Dim xCur As Currency
Dim xTen As Long
Dim xStr As String
Dim xSeisu As Long
Dim xSyosu As Long
Dim xTempTbl() As String

On Error GoTo ErrorHandler

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afMakeTxt_Meisai", "伝票明細設定", "gnp070", CInt(agLogFlg))

    afMakeTxt_Meisai = False
    
    '出荷確定データ明細出力
    TxtMeisai.Kubun = "S"
    TxtMeisai.Syubetu = "02"
    TxtMeisai.DenpyoNo = Format(agSyoriData(0, agIdx), "00000000")
    TxtMeisai.GyoNo = Format(agSyoriData(12, agIdx), "00")
    TxtMeisai.KigyoSCd = CStr(Format(agSyoriData(13, agIdx), "!@@@@@@@@@@@@@"))
    TxtMeisai.ShiireSCd = CStr(Format(agSyoriData(14, agIdx), "!@@@@@@@@@@@@@"))
    If agSyoriData(15, agIdx) = "" Then
        TxtMeisai.Lotsu = "00000000"
    Else
        xCur = agSyoriData(15, agIdx)
        xStr = Format(xCur, "0000000.0")
        TxtMeisai.Lotsu = Mid(xStr, Len(xStr) - 8, 7) & Right(xStr, 1)
    End If
    If agSyoriData(16, agIdx) = "" Then
        TxtMeisai.Fugou = " "
        TxtMeisai.Suryo = "0000000000"
    Else
        If agSyoriData(16, agIdx) >= 0 Then
            TxtMeisai.Fugou = " "
        Else
            TxtMeisai.Fugou = "-"
        End If
        xCur = agSyoriData(16, agIdx)
        xStr = Format(xCur, "0000000.000")
        TxtMeisai.Suryo = Mid(xStr, Len(xStr) - 10, 7) & Right(xStr, 3)
    End If
    If agSyoriData(17, agIdx) = "" Then
        TxtMeisai.Gentanka = "000000000"
    Else
        xCur = agSyoriData(17, agIdx)
        xStr = Format(xCur, "0000000.00")
        TxtMeisai.Gentanka = Mid(xStr, Len(xStr) - 9, 7) & Right(xStr, 2)
    End If
    If agSyoriData(18, agIdx) = "" Then
        TxtMeisai.GenkaFugou = " "
    Else
        If agSyoriData(18, agIdx) >= 0 Then
            TxtMeisai.GenkaFugou = " "
        Else
            TxtMeisai.GenkaFugou = "-"
        End If
    End If
    TxtMeisai.GenkaKin = Right(Format(agSyoriData(18, agIdx), "0000000000"), 10)
    TxtMeisai.Bikou = Space(32) & Chr(13) & Chr(10)
    
'    'VM_企業店舗食材・M_単位からデータ取得
'    dbSQL = "SELECT VM_企業店舗食材.発注入数,M_単位.単位名称 "
'    dbSQL = dbSQL & "FROM VM_企業店舗食材 "
'    dbSQL = dbSQL & "LEFT JOIN M_単位 ON VM_企業店舗食材.発注単位 = M_単位.単位CD "
'    dbSQL = dbSQL & "WHERE VM_企業店舗食材.企業CD = " & agSyoriData(1, agIdx) & " AND VM_企業店舗食材.店舗CD =  " & agSyoriData(2, agIdx) & " AND VM_企業店舗食材.企業食材CD = '" & agSyoriData(13, agIdx) & "';"
    
    dbSQL = "SELECT WK_食材.発注入数"
    dbSQL = dbSQL & ",ISNULL(M_単位.単位名称,'')"
    dbSQL = dbSQL & " FROM (SELECT * FROM M_業者企業食材"
    dbSQL = dbSQL & "       WHERE 企業CD=" & agSyoriData(1, agIdx)
    dbSQL = dbSQL & "         AND 業者CD=" & agSyoriData(9, agIdx)
    dbSQL = dbSQL & "         AND 業者食材CD='" & agSyoriData(14, agIdx) & "') WK_食材"
    dbSQL = dbSQL & " LEFT JOIN M_単位 ON WK_食材.発注単位=M_単位.単位CD"
    Select Case cDaoSel2Mem(dbSQL, xTempTbl())
    Case SQL_SUCCESS
        'Call cEMsg("正常終了")
        If xTempTbl(0, 0) = "" Then
            TxtMeisai.Tanisu = "0000000000"
        Else
            xCur = xTempTbl(0, 0)
            xStr = Format(xCur, "0000000.000")
            TxtMeisai.Tanisu = Mid(xStr, Len(xStr) - 10, 7) & Right(xStr, 3)
        End If
        If xTempTbl(1, 0) = "" Then
            TxtMeisai.Tani = "　　　　"
            Call csPutLog("afMakeTxt_Meisai：単位データ無し SQL=", dbSQL, "Err_gnp070")
        Else
            TxtMeisai.Tani = xTempTbl(1, 0)
        End If
    Case SQL_DATA_NONE
        'Call cEMsg("実行データ無し")
        TxtMeisai.Tanisu = "0000000000"
        TxtMeisai.Tani = "　　　　"
        Call csPutLog("afMakeTxt_Meisai：食材データ無し SQL=", dbSQL, "Err_gnp070")
    Case SQL_NG
        'Call cEMsg("入数・単位でエラー")
'        dbErrDescription = "入数・単位でエラー"
        Call csPutLog("afMakeTxt_Meisai", dbErrDescription, "Err_gnp070")
        Call asErrorSet(dbErrDescription)
        Exit Function
    End Select
    
    xFilelength = LOF(agFreefile)
    Put agFreefile, xFilelength + 1, TxtMeisai
    agRecCnt = agRecCnt + 1
    
    afMakeTxt_Meisai = True
    
    Exit Function

ErrorHandler:
    
    Call csPutLog("afMakeTxt_Meisai", Err.Description, "Err_gnp070")
    agFileError = "出荷確定データ明細出力でエラーが起こりました"
    On Error GoTo 0

End Function

Private Function afRenameFile() As Boolean
'************************************************************************
'*  関数名　　: Private Function afRenameFile() As Boolean
'*  版数　　　: 001
'*  機能概要　: 出荷確定データファイルの移動と名前の変更
'*  引数　　　:
'*  戻り値　　:
'*  備考　　　:
'*  更新履歴　: 2002/11/08 Ver 001 版数を001とする  by 不老
'************************************************************************
On Error GoTo ErrorHandler
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afRenameFile", "ﾌｧｲﾙﾘﾈｰﾑ", "gnp070", CInt(agLogFlg))
    
    afRenameFile = False
    
    '送信用フォルダ存在チェック
    If Dir(agSendFile, vbDirectory) = "" Then
        MkDir agSendFile
    End If
    
    '既存の場合、名称変更後カレントにコピーしデータ追加
    If Dir(agSendFile & "ftpsyukka.dat") <> "" Then
        If Dir(agSendFile & "tempftpsyukka.tmp") <> "" Then
            Kill agSendFile & "tempftpsyukka.tmp"
        End If
        If Dir(CurDir & "\tempftpsyukka.tmp") <> "" Then
            Kill CurDir & "\tempftpsyukka.tmp"
        End If
        Name agSendFile & "ftpsyukka.dat" As agSendFile & "tempftpsyukka.tmp"
        FileCopy agSendFile & "\tempftpsyukka.tmp", CurDir & "\tempftpsyukka.tmp"
        
        '出荷確定データ追加(エラー時、元に戻す)
        If afAddData() = False Then
            Name agSendFile & "tempftpsyukka.tmp" As agSendFile & "ftpsyukka.dat"
            Exit Function
        End If
        
        'TMPファイル削除
        Kill agTempFile
        Name CurDir & "\tempftpsyukka.tmp" As agTempFile
        Kill agSendFile & "tempftpsyukka.tmp"
    End If
    
    '出荷確定データファイルの移動と名前の変更
    Name agTempFile As agSendFile & "ftpsyukka.dat"
    
    afRenameFile = True
    
    Exit Function

ErrorHandler:
    
    Call csPutLog("afRenameFile", Err.Description, "Err_gnp070")
    agFileError = Replace(Err.Description, "'", "")
    On Error GoTo 0
    
End Function

Private Function afAddData() As Boolean
'************************************************************************
'*  関数名　　: Private Function afAddData() As Boolean
'*  版数　　　: 001
'*  機能概要　: 出荷確定データ追加
'*  引数　　　:
'*  戻り値　　:
'*  備考　　　:
'*  更新履歴　: 2002/11/08 Ver 001 版数を001とする  by 不老
'************************************************************************
Dim xFreeFile1 As Integer
Dim xFreeFile2 As Integer
Dim xBuf As String
Dim xFilelength As Long
Dim xSize As Long
Dim xRead As Long

On Error GoTo ErrorHandler

    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afAddData", "ﾃﾞｰﾀ書込", "gnp070", CInt(agLogFlg))
    
    afAddData = False
    
    'ファイルオープン
    xFreeFile1 = FreeFile
    Open CurDir & "\tempftpsyukka.tmp" For Binary Access Write As xFreeFile1
    xFreeFile2 = FreeFile
    Open agTempFile For Binary Access Read As xFreeFile2
    
    'ファイルサイズ取得
    xSize = LOF(xFreeFile2)
    xRead = 0
    
    '出荷確定データ追加
    Do Until xRead = xSize
        Line Input #xFreeFile2, xBuf
        xBuf = xBuf & Chr(13) & Chr(10)
        xFilelength = LOF(xFreeFile1)
        Put xFreeFile1, xFilelength + 1, xBuf
        xRead = xRead + 130
    Loop
          
    'ファイルクローズ
    Close xFreeFile1
    Close xFreeFile2
    
    afAddData = True
    
    Exit Function

ErrorHandler:
    
    Call csPutLog("afAddData", Err.Description, "Err_gnp070")
    agFileError = Replace(Err.Description, "'", "")
    On Error GoTo 0
    
End Function

Sub asErrorSet(apstrMsg As Variant)
'********************************************************************************
'*  関数名　　: asErrorSet
'*  版数　　　: 001
'*  機能概要　: ｴﾗｰﾒｯｾｰｼﾞｾｯﾄ
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2001/06/19 Ver 001 版数を001とする  by 山村
'********************************************************************************
Dim aplngIdx As Long
    aplngIdx = cGetArrayCount2(agstrError)
    ReDim Preserve agstrError(aplngIdx)
    agstrError(aplngIdx) = Replace(apstrMsg, "'", "")
    
End Sub

Sub asSetLogData(apstrST As String, apstrET As String)
'************************************************************************
'* 関数名　　: asSetLogData()
'* 版数　　　: 001
'* 機能概要　: ﾒｯｾｰｼﾞ作成
'* 引数　　　:
'* 戻り値　　:
'* 備考　　　:
'* 更新履歴　: 2002/11/08 Ver 001 版数を001とする  by 不老
'************************************************************************
Dim apIdx As Long
Dim apstrMail As String
Dim aplngCnt As Long
    aplngCnt = cGetArrayCount2(agstrError)
    
    Call cDaoGetData("M_ｺﾝﾄﾛｰﾙ", "ASP担当ﾒｰﾙｱﾄﾞﾚｽ", "ID=1", apstrMail)
    
    If aplngCnt <> 0 Then
        ReDim Preserve agstrLogData(6, aplngCnt + 4)
        For apIdx = 0 To UBound(agstrLogData, 2)
            agstrLogData(0, apIdx) = "GNP070"   'ﾌﾟﾛｸﾞﾗﾑID
            agstrLogData(1, apIdx) = apstrMail  'ﾒｰﾙｱﾄﾞﾚｽ
            agstrLogData(2, apIdx) = ""         'ﾌｧｲﾙ名
            agstrLogData(3, apIdx) = apIdx      '行番号
            agstrLogData(4, apIdx) = ""         '企業名
            agstrLogData(5, apIdx) = ""         '営業所名
            
            'ﾒｯｾｰｼﾞ
            Select Case apIdx
            Case 0
                agstrLogData(6, apIdx) = "～出荷確定データ抽出(FTP)_異常終了～"   'subject
            Case 1
                agstrLogData(6, apIdx) = "データ更新処理で以下のエラーが発生しました"
            Case aplngCnt + 2
                agstrLogData(6, apIdx) = "処理開始時間：" & apstrST
            Case aplngCnt + 3
                agstrLogData(6, apIdx) = "処理終了時間：" & apstrET
            Case aplngCnt + 4
                agstrLogData(6, apIdx) = "データ更新処理は､上記エラーの為失敗しました"
                agstrLogData(3, apIdx) = 99999      '行番号
            Case Else
                agstrLogData(6, apIdx) = agstrError(apIdx - 2)
            End Select
        Next
    Else
        ReDim Preserve agstrLogData(6, 3)
        For apIdx = 0 To UBound(agstrLogData, 2)
            agstrLogData(0, apIdx) = "GNP070"   'ﾌﾟﾛｸﾞﾗﾑID
            agstrLogData(1, apIdx) = apstrMail  'ﾒｰﾙｱﾄﾞﾚｽ
            agstrLogData(2, apIdx) = ""         'ﾌｧｲﾙ名
            agstrLogData(3, apIdx) = apIdx      '行番号
            agstrLogData(4, apIdx) = ""         '企業名
            agstrLogData(5, apIdx) = ""         '営業所名
            'ﾒｯｾｰｼﾞ
            Select Case apIdx
            Case 0
                agstrLogData(6, apIdx) = "～出荷確定データ抽出(FTP)_結果報告～"   'subject
            Case 1
                agstrLogData(6, apIdx) = "正常終了"
            Case 2
                agstrLogData(6, apIdx) = "処理開始時間：" & apstrST
            Case 3
                agstrLogData(6, apIdx) = "処理終了時間：" & apstrET
                agstrLogData(3, apIdx) = 99999      '行番号
            End Select
        Next
    End If
    
End Sub
