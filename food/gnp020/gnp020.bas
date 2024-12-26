Attribute VB_Name = "gnp020"
'************************************************************************
'*  プログラム名：食材未承認データ抽出(GNP020)
'*  更新履歴　  : 2003/06/26 Ver 3.6.27 複数企業対応  by 藤田
'*  更新履歴　  : 2005/02/14 Ver 5.2.14 ﾛｸﾞ出力およびﾌﾟﾛｸﾞﾗﾑ見直し  by 山村
'*  更新履歴    : 2005/08/24 Rev5.8.24 出力項目に単価適用区分、配送パターンCDを追加 by 安倍
'*              : Rev 19.6.3 No.18_015 軽減税率対応(s-57) - ④トーホー連携機能 by 松尾み
'*              : Rev 23.04.20 V2A9-488 トーホー様買掛システム（1次フェーズ）V2A9-633 by 田中
'*              : Rev 24.05.27 V2A9-1045 トーホー様買掛案件の追加対応（s-1328） by 山下
'*              : Rev 24.12.26 V2A9-1045 V2A9-1081 トーホー様買掛案件の追加対応2次（s-1343） by 高柳
'************************************************************************
Option Explicit
Option Base 0

'「待ち」を入れるためのAPI
Private Declare Sub Sleep Lib "Kernel32" _
     (ByVal DWMILLISECONDS As Long)

Private agSyoriData() As String     '処理データ（M_業者企業食材）
Private agTBADataTenpo() As String  '処理データ（M_業者企業食材_店舗毎）
Private agCtrlData() As String      'M_ｺﾝﾄﾛｰﾙデータ
Private agIdx As Long               'カウンタ（M_業者企業食材）
Private agIdx2 As Long              'カウンタ（M_業者企業食材_店舗毎）
Private agComCd As String           'APRICE:CD(INI)
Private agPath As String            'APRICE:PATH(INI)
Private agFreefile As Integer       'ファイル番号
Private agSendPath As String        'パス名(送信用)
Private agTempPath As String        'パス名(作業用)
Private agTempFile As String        'ﾌｧｲﾙ名(作業用)
Private agFileError As String       'DATファイルエラーメッセージ
Private agRetryCnt As Integer       'エラー時は5回までリトライ
Private agstrStartTime As String    '起動時間
Private agstrEndTime As String      '終了時間
Private agRetryProg As Boolean      'プログラム再度実行フラグ
Private agRecCnt As Long            'レコード件数
Private agHFSyoriDate As String     'データ処理日付(ヘッダ・フッタ用)
Private agHFTime As String          'データ処理時間(ヘッダ・フッタ用)
Private agSyoriDataCnt As Long      '食材未承認データ件数
Private agTBADataTenpoCnt As Long   '食材未承認データ_店舗毎件数


'ＦＴＰヘッダ構造体
Private Type FTP_Head
    Kubun As String * 1             'レコード区分
    Syubetu As String * 2           'データ種別
    SyoriDate As String * 8         'データ処理日付
    Time As String * 6              'データ処理時間
    KigyoCd As String * 8           '企業CD
    Kensu As String * 6             'レコード件数
    Bikou As String * 99            '備考
End Type

'ＦＴＰフッタ構造体
Private Type FTP_Foot
    Kubun As String * 1             'レコード区分
    Syubetu As String * 2           'データ種別
    SyoriDate As String * 8         'データ処理日付
    Time As String * 6              'データ処理時間
    KigyoCd As String * 8           '企業CD
    Kensu As String * 6             'レコード件数
    Bikou As String * 99            '備考
End Type

'ＦＴＰデータ明細１構造体
Private Type TXT_Meisai1
    Kubun As String * 1             'レコード区分
    Syubetu As String * 2           'データ種別
    GyosyaCd As String * 8          '業者CD
    GyosyaSCd As String * 13        '業者食材CD
    KigyoCd As String * 8           '企業CD
    KigyoSCd As String * 13         '企業食材CD
    ToriSDay As String * 8          '取扱開始日
    ToriEDay As String * 8          '取扱終了日
    GTankaSDay As String * 8        '業者新単価開始日
    GHOBaika As String * 9          '業者本部旧売価*100
    GHNBaika As String * 9          '業者本部新売価*100
    GTOBaika As String * 9          '業者店舗旧売価*100
    GTNBaika As String * 9          '業者店舗新売価*100
    GTankaTani As String * 4        '業者単価単位
    GHacchuIrisu As String * 9      '業者発注入数*1000
    GHacchuTani As String * 4       '業者発注単位
    GZeiKubun As String * 1         '業者消費税区分
    GHacchuKubun As String * 1      '業者発注区分
    GButuryuKubun As String * 1     '業者物流区分
    SyokutiKubun As String * 1      '諸口区分
    GSoubahinKubun As String * 1    '業者相場品区分
    ZeiRateKubun As String * 3      '消費税率区分
End Type

'ＦＴＰデータ明細２構造体
Private Type TXT_Meisai2
    Kubun As String * 1             'レコード区分
    Syubetu As String * 2           'データ種別
    GyosyaNm As String * 50         '業者食材名称
    GyosyaKNm As String * 30        '業者食材カナ名称
    Kikaku As String * 20           '規格
    KikakuKNm As String * 20        '規格カナ名称
    DecimalOrderFlag As String * 1  '小数発注ﾌﾗｸﾞ
    Bikou As String * 6             '備考
End Type

'ＦＴＰデータ明細３構造体
Private Type TXT_Meisai3
    Kubun As String * 1             'レコード区分
    Syubetu As String * 2           'データ種別
    KigyoSNm As String * 50         '企業食材名称
    KigyoSKNm As String * 30        '企業食材カナ名称
    NSDay As String * 8             '新二次店開始日
    NShiireCd As String * 8         '二次店仕入先CD
    NNShiireCd As String * 8        '二次店新仕入先CD
    DBunruiCd As String * 4         '大分類CD
    TBunruiCd As String * 4         '中分類CD
'' upd-sta 2005/08/24 by H.Abe Rev5.8.24
    OldTankaTekiyouKbn As String * 1    ' 店舗旧単価適用区分
    NewTankaTekiyouKbn As String * 1    ' 店舗新単価適用区分
    HaisoPatternCd As String * 4    '配送パターンCD
    Bikou As String * 9             '備考
''    Bikou As String * 15            '備考
'' upd-end 2005/08/24 by H.Abe Rev5.8.24
End Type

'ＦＴＰデータ明細５構造体
Private Type TXT_Meisai5
    Kubun As String * 1             'レコード区分
    Syubetu As String * 2           'データ種別
    TenpoCd As String * 4           '店舗CD
    TekiSDay As String * 8          '適用開始日
    TekiEDay As String * 8          '適用終了日
    TankSDay As String * 8          '新単価開始日
    HonbOBaika As String * 9        '本部旧売価
    HonbNBaika As String * 9        '本部新売価
    TenpOBaika As String * 9        '店舗旧売価
    TenpNBaika As String * 9        '店舗新売価
    Bikou As String * 63            '備考
End Type

Private agLogFlg As String          'ﾛｸﾞ吐出しﾌﾗｸﾞ(INIより取得)

Private Sub Main()
'************************************************************************
'* 関数名　　: Main()
'* 版数　　　: 001
'* 機能概要　: 食材未承認データ抽出起動の上位関数(再度実行のため)
'* 引数　　　:
'* 戻り値　　:
'* 備考　　　:
'* 更新履歴　: 2002/11/15 Ver 001 版数を001とする  by 不老
'* 　　　　　: 2023/04/20 Rev 23.04.20 V2A9-488 トーホー様買掛システム（1次フェーズ）V2A9-633 by 田中
'************************************************************************
Dim xSql As String          'SQL文
Dim xRow As Integer         'ﾚｺｰﾄﾞ件数
Dim xIdx As Integer         'ｶｳﾝﾀ
Dim xResult As Integer      '検索結果
Dim xKigyoInfo() As String  '企業情報

On Error GoTo ErrorHandler

    'エラー時は5回までリトライ
    agRetryCnt = 0
    
    agLogFlg = Trim(INIGetSettingString("LOG", "GNP020", CurDir & "\CONST.INI"))
    If agLogFlg = "" Then agLogFlg = "0"
    
    '起動時間取得
    agstrStartTime = Format(Now, "yyyy/mm/dd hh:nn:ss")
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("Main", "処理開始", "gnp020", CInt(agLogFlg))
    
    'APRICE:CD/PATH(INI)取得
'    agComCd = Trim(INIGetSettingString("APRICE", "COMCD", CurDir & "\CONST.INI"))
'    agPath = Trim(INIGetSettingString("APRICE", "PATH", CurDir & "\CONST.INI"))

    'ﾃﾞｰﾀﾍﾞｰｽ接続
    If Not (cfConnectDatabase) Then
        Call csPutLog("cfConnectDatabase", "ﾃﾞｰﾀﾍﾞｰｽ接続ｴﾗｰ", "Err_gnp020")
        Exit Sub
    End If
    'L_メール用配列クリア
    Erase agstrLogData
    Erase agstrError
    
    agComCd = Command()
    dbErrDescription = "正常終了"   '初期化
'    Call asErrorLog_text(0, "企業CD:" & agComCd, "Err_Gnp020")
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("Main", "企業CD(引数)：" & agComCd, "gnp020", CInt(agLogFlg))
    
    xSql = "SELECT 企業CD,未承認FTPﾊﾟｽ,ｱﾝﾏｯﾁFTPﾊﾟｽ,出荷FTPﾊﾟｽ " & _
           "FROM M_FTP抽出企業管理 "
    
    If agComCd = "-1" Then
        xSql = Xsql & " WHERE EXISTS ( SELECT 企業CD FROM M_FTP企業管理_新 WHERE M_FTP企業管理_新.企業CD = M_FTP抽出企業管理.企業CD )"
    Else
        xSql = xSql & " WHERE NOT EXISTS ( SELECT 企業CD FROM M_FTP企業管理_新 WHERE M_FTP企業管理_新.企業CD = M_FTP抽出企業管理.企業CD )"
        If agComCd <> "" Then
            xSql = xSql & " AND 企業CD=" & agComCd
        End If
    End If
    
    xResult = cDaoSel2Mem(xSql, xKigyoInfo())      'ﾃﾞｰﾀ取得（戻り値ｾｯﾄ）
    Select Case xResult
    Case SQL_DATA_NONE
        Call csPutLog("Main", "『M_FTP抽出企業管理』にﾃﾞｰﾀがありません(" & agComCd & ")", "Err_gnp020")
    Case SQL_NG
        Call csPutLog("Main", dbErrDescription, "Err_gnp020")
    Case SQL_SUCCESS
        xRow = cGetArrayCount(xKigyoInfo)
        For xIdx = 0 To xRow - 1
            agComCd = xKigyoInfo(0, xIdx)
            agSendPath = xKigyoInfo(1, xIdx)
            '食材未承認データ抽出起動
            Do
                agRetryProg = True
                Call GNP020_Main
            Loop Until agRetryProg = True
        Next
    End Select
    
    '終了ログ出力
    agstrEndTime = Format(Now, "yyyy/mm/dd hh:nn:ss") '終了時間取得
    Call csInsBatchLog("GNP020", agstrStartTime, agstrEndTime, "正常終了")
    Call asSetLogData(agstrStartTime, agstrEndTime)
    Call csLMailSet(agstrLogData())
    
    'データベース切断
    Call cfCloseDatabase
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("Main", "処理終了", "gnp020", CInt(agLogFlg))
    
    Exit Sub

ErrorHandler:
    
    If dbErrDescription = "正常終了" Then
        dbErrDescription = Replace(Err.Description, "'", "")
    End If
    '終了ログ出力
    agstrEndTime = Format(Now, "yyyy/mm/dd hh:nn:ss") '終了時間取得
    Call csInsBatchLog("GNP020", agstrStartTime, agstrEndTime, CStr(dbErrDescription))
    Call asSetLogData(agstrStartTime, agstrEndTime)
    Call csLMailSet(agstrLogData())
    
    'データベース切断
    Call cfCloseDatabase
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("Main", "処理終了", "gnp020", CInt(agLogFlg))
    
End Sub

Private Sub GNP020_Main()
'************************************************************************
'* 関数名　　: GNP020_Main()
'* 版数　　　: 001
'* 機能概要　: 食材未承認データ抽出起動
'* 引数　　　:
'* 戻り値　　:
'* 備考　　　:
'* 更新履歴　: 2002/11/15 Ver 001 版数を001とする  by 不老
'************************************************************************
'Dim xTemp() As String         'データ格納配列

'On Error GoTo ErrorHandler

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("GNP020_Main", "ﾒｲﾝ処理 企業【" & agComCd & "】", "gnp020", CInt(agLogFlg))
    
    '食材未承認データ取得
    If Not (afGetData) Then Exit Sub

'    If afGetData = False Then
'        agstrEndTime = Format(Now, "yyyy/mm/dd hh:nn:ss") '終了時間取得
'        Call csInsBatchLog("GNP020", agstrStartTime, agstrEndTime, CStr(dbErrDescription))
'        Call asSetLogData(agstrStartTime, agstrEndTime)
'        Call csLMailSet(agstrLogData())
''        Call cfCloseDatabase
'        Exit Sub
'    End If
    
    '一時作業ファイル出力
    If Not (afMakeDat) Then Exit Sub
'    If afMakeDat = False Then
'        agstrEndTime = Format(Now, "yyyy/mm/dd hh:nn:ss") '終了時間取得
'        Call asErrorSet(agFileError)
'        Call csInsBatchLog("GNP020", agstrStartTime, agstrEndTime, CStr(agFileError))
'        Call asSetLogData(agstrStartTime, agstrEndTime)
'        Call csLMailSet(agstrLogData())
''        Call cfCloseDatabase
'        Exit Sub
'    End If

    'データ送信パス取得
    dbSQL = "SELECT ﾃﾞｰﾀ送信ﾌｧｲﾙﾊﾟｽ " & _
            "FROM M_ｺﾝﾄﾛｰﾙ WHERE ID = 1"
    If cDaoSel2Mem(dbSQL, agCtrlData()) <> SQL_SUCCESS Then Exit Sub
'    If cDaoSel2Mem(dbSQL, agCtrlData()) <> SQL_SUCCESS Then
'        agstrEndTime = Format(Now, "yyyy/mm/dd hh:nn:ss") '終了時間取得
'        Call asErrorSet(dbErrDescription)
'        Call csInsBatchLog("GNP020", agstrStartTime, agstrEndTime, CStr(dbErrDescription))
'        Call asSetLogData(agstrStartTime, agstrEndTime)
'        Call csLMailSet(agstrLogData())
''        Call cfCloseDatabase
'        Exit Sub
'        GoTo ErrorHandler
'    End If
    cSetYenMark (agCtrlData(0, 0))
    agSendPath = agCtrlData(0, 0) & agSendPath & "\"
    
    '食材未承認データファイルの移動と名前の変更
    If Not (afRenameFile) Then Exit Sub
'   If afRenameFile = False Then
'        agstrEndTime = Format(Now, "yyyy/mm/dd hh:nn:ss") '終了時間取得
'        Call asErrorSet(agFileError)
'        Call csInsBatchLog("GNP020", agstrStartTime, agstrEndTime, CStr(agFileError))
'        Call asSetLogData(agstrStartTime, agstrEndTime)
'        Call csLMailSet(agstrLogData())
''        Call cfCloseDatabase
'        Exit Sub
'    End If
    
'    Exit Sub

'ErrorHandler:
    
'    'エラー時は5回までリトライ
'    agRetryCnt = agRetryCnt + 1
'    If agRetryCnt < 5 Then
'        DoEvents
'        Sleep 20000     '20秒待機
'        agRetryProg = False
'    End If
    
    '終了ログ出力
'    agstrEndTime = Format(Now, "yyyy/mm/dd hh:nn:ss") '終了時間取得
'    Call csInsBatchLog("GNP020", agstrStartTime, agstrEndTime, CStr(dbErrDescription))
'    Call asSetLogData(agstrStartTime, agstrEndTime)
'    Call csLMailSet(agstrLogData())
    
End Sub

Private Function afGetData() As Boolean
'************************************************************************
'*  関数名　　: Private Function afGetData() As Boolean
'*  版数　　　: 001
'*  機能概要　: 食材未承認データ取得
'*  引数　　　:
'*  戻り値　　: True : 成功 ,False : 異常終了
'*  備考　　　:
'*  更新履歴　: 2002/11/15 Ver 001 版数を001とする  by 不老
'*  　　　　　: 2005/08/24 Rev5.8.24 出力項目に単価適用区分、配送パターンCDを追加 by 安倍
'*            : Rev 19.6.3 No.18_015 軽減税率対応(s-57) - ④トーホー連携機能 by 松尾み
'*  　　　　　: Rev 23.04.20 V2A9-488トーホー様買掛システム（1次フェーズ）V2A9-633 by 田中
'************************************************************************
Dim xTempTbl() As String
Dim xRetry As Integer
    
    afGetData = False
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afGetData", "食材未承認ﾃﾞｰﾀ取得", "gnp020", CInt(agLogFlg))
        
    adoConn.CommandTimeout = 300
    xRetry = 0  'リトライ回数初期化
    
SQLRetry:
    dbRecCnt = 0
    agSyoriDataCnt = 0

    '食材未承認データの取得
    dbSQL = "SELECT  ISNULL(M_業者企業食材.業者CD,0), M_業者企業食材.業者食材CD, ISNULL(M_業者企業食材.企業CD,0),"
    dbSQL = dbSQL & " M_業者企業食材.企業食材CD, ISNULL(M_業者企業食材.取扱開始日,0), ISNULL(M_業者企業食材.取扱終了日,0),"
    dbSQL = dbSQL & " ISNULL(M_業者企業食材.業者新単価開始日,0),"
    dbSQL = dbSQL & " ISNULL(M_業者企業食材.業者本部旧売価,0), ISNULL(M_業者企業食材.業者本部新売価,0),"
    dbSQL = dbSQL & " ISNULL(M_業者企業食材.業者店舗旧売価,0), ISNULL(M_業者企業食材.業者店舗新売価,0),"
    dbSQL = dbSQL & " ISNULL(M_業者企業食材.業者単価単位,0), ISNULL(M_業者企業食材.業者発注入数,0), ISNULL(M_業者企業食材.業者発注単位,0),"
    dbSQL = dbSQL & " ISNULL(M_業者企業食材.業者消費税区分,0), ISNULL(M_業者企業食材.業者発注区分,0), ISNULL(M_業者企業食材.業者物流区分,0),"
    dbSQL = dbSQL & " ISNULL(M_業者企業食材.諸口区分,0), ISNULL(M_業者企業食材.業者相場品区分,0),"
    dbSQL = dbSQL & " M_業者企業食材.業者食材名称, M_業者企業食材.業者食材ｶﾅ名称, M_業者企業食材.規格, M_業者企業食材.規格ｶﾅ名称,"
    dbSQL = dbSQL & " M_企業食材.企業食材名称, M_企業食材.企業食材ｶﾅ名称,"
    dbSQL = dbSQL & " ISNULL(M_企業食材.大分類CD,0), ISNULL(M_企業食材.中分類CD,0)"
'' add-sta 2005/08/24 by H.Abe Rev5.8.24
    dbSQL = dbSQL & ", M_業者企業食材.業者店舗旧単価適用区分"
    dbSQL = dbSQL & ", M_業者企業食材.業者店舗新単価適用区分"
'' add-sta 2005/08/24 by H.Abe Rev5.8.24
    dbSQL = dbSQL & ", M_業者企業食材.配送パターンCD"
    dbSQL = dbSQL & ", M_業者企業食材.消費税率区分"
    dbSQL = dbSQL & ", M_業者企業食材.食材ID"
    dbSQL = dbSQL & ", M_業者企業食材.業者小数発注"
'    dbSQL = dbSQL & " FROM  M_業者企業食材 LEFT OUTER JOIN M_企業食材 ON"
    dbSQL = dbSQL & " FROM (SELECT * FROM M_業者企業食材 WHERE 企業CD=" & agComCd & ") M_業者企業食材 "
    dbSQL = dbSQL & " LEFT OUTER JOIN (SELECT * FROM M_企業食材 WHERE 企業CD=" & agComCd & ") M_企業食材 ON"
    dbSQL = dbSQL & " M_業者企業食材.企業食材CD = M_企業食材.企業食材CD AND M_業者企業食材.企業CD = M_企業食材.企業CD"
    dbSQL = dbSQL & " WHERE  M_業者企業食材.企業CD = " & agComCd
    dbSQL = dbSQL & " AND ( M_業者企業食材.企業反映日付 < IsNull(M_業者企業食材.修正日付,M_業者企業食材.登録日付)"
    dbSQL = dbSQL & " OR M_業者企業食材.企業反映日付 IS NULL"
    dbSQL = dbSQL & " OR EXISTS ( SELECT * FROM M_業者企業食材_店舗毎"
    dbSQL = dbSQL & " WHERE M_業者企業食材_店舗毎.食材ID = M_業者企業食材.食材ID"
    dbSQL = dbSQL & " AND ( M_業者企業食材_店舗毎.企業反映日付 < ISNULL(M_業者企業食材_店舗毎.修正日付, M_業者企業食材_店舗毎.登録日付) "
    dbSQL = dbSQL & " OR M_業者企業食材_店舗毎.企業反映日付 IS NULL"
    dbSQL = dbSQL & " ) ) )"
    dbSQL = dbSQL & " ORDER BY M_業者企業食材.業者CD, M_業者企業食材.業者食材CD"
    Select Case cDaoSel2Mem(dbSQL, agSyoriData())
    Case SQL_SUCCESS
        agSyoriDataCnt = dbRecCnt
    Case SQL_DATA_NONE
    Case SQL_NG
        If xRetry < 5 Then
            xRetry = xRetry + 1
            DoEvents
            Sleep 20000
            'ﾛｸﾞ出力
            Call csPutLog("afGetData", "食材未承認ﾃﾞｰﾀ取得　ﾘﾄﾗｲ【" & xRetry & "】 ｴﾗｰ【" & dbErrDescription & "】", "Err_gnp020")
            GoTo SQLRetry
        End If
        Call asErrorSet(dbErrDescription)
        Exit Function
    End Select
    
    afGetData = True
    Exit Function

ErrorHandler:
    dbErrNumber = Err.Number
    dbErrDescription = Replace(Err.Description, "'", "")
    'ﾛｸﾞ出力
    Call csPutLog("afGetData", dbErrDescription, "Err_gnp020")
    Call asErrorSet(Err.Description)
    On Error GoTo 0

End Function

Private Function afGetDataTenpogoto() As Boolean
'************************************************************************
'*  関数名　　: Private Function afGetDataTenpogoto() As Boolean
'*  版数　　　: 001
'*  機能概要　: 食材未承認データ_店舗毎取得
'*  引数　　　:
'*  戻り値　　: True : 成功 ,False : 異常終了
'*  備考　　　:
'*  更新履歴　: 2023/04/20 Ver 001 版数を001とする  by 田中
'************************************************************************
Dim xTempTbl() As String
Dim xRetry As Integer
    
    afGetDataTenpogoto = False
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afGetDataTenpogoto", "食材未承認ﾃﾞｰﾀ_店舗毎取得(食材ID=" & agSyoriData(31, agIdx) & ")", "gnp020", CInt(agLogFlg))
        
    adoConn.CommandTimeout = 300
    xRetry = 0  'リトライ回数初期化
    
SQLRetry:
    dbRecCnt = 0
    agTBADataTenpoCnt = 0

    dbSQL = "SELECT"
    dbSQL = dbSQL & "  M_業者企業食材_店舗毎.店舗CD "
    dbSQL = dbSQL & "  ,ISNULL(M_業者企業食材_店舗毎.業者適用開始日,0) "
    dbSQL = dbSQL & "  ,ISNULL(M_業者企業食材_店舗毎.業者適用終了日,0) "
    dbSQL = dbSQL & "  ,ISNULL(M_業者企業食材_店舗毎.業者新単価開始日,0) "
    dbSQL = dbSQL & "  ,ISNULL(M_業者企業食材_店舗毎.業者本部旧売価,0) "
    dbSQL = dbSQL & "  ,ISNULL(M_業者企業食材_店舗毎.業者本部新売価,0) "
    dbSQL = dbSQL & "  ,ISNULL(M_業者企業食材_店舗毎.業者店舗旧売価,0) "
    dbSQL = dbSQL & "  ,ISNULL(M_業者企業食材_店舗毎.業者店舗新売価,0) "
    dbSQL = dbSQL & "FROM"
    dbSQL = dbSQL & "  M_業者企業食材_店舗毎 "
    dbSQL = dbSQL & "WHERE"
    dbSQL = dbSQL & "  ISNULL(M_業者企業食材_店舗毎.企業反映日付,'0000/00/00') < ISNULL(M_業者企業食材_店舗毎.修正日付,M_業者企業食材_店舗毎.登録日付) "
    dbSQL = dbSQL & "  AND M_業者企業食材_店舗毎.食材ID = " & agSyoriData(31, agIdx)

    Select Case cDaoSel2Mem(dbSQL, agTBADataTenpo())
    Case SQL_SUCCESS
      agTBADataTenpoCnt = dbRecCnt
    Case SQL_DATA_NONE
    Case SQL_NG
        If xRetry < 5 Then
            xRetry = xRetry + 1
            DoEvents
            Sleep 20000
            'ﾛｸﾞ出力
            Call csPutLog("afGetData", "食材未承認ﾃﾞｰﾀ_店舗毎取得　ﾘﾄﾗｲ【" & xRetry & "】 ｴﾗｰ【" & dbErrDescription & "】", "Err_gnp020")
            GoTo SQLRetry
        End If
        Call asErrorSet(dbErrDescription)
        Exit Function
    End Select
    
    afGetDataTenpogoto = True
    Exit Function

ErrorHandler:
    dbErrNumber = Err.Number
    dbErrDescription = Replace(Err.Description, "'", "")
    'ﾛｸﾞ出力
    Call csPutLog("afGetDataTenpogoto", dbErrDescription, "Err_gnp020")
    Call asErrorSet(Err.Description)
    On Error GoTo 0

End Function

Private Function afMakeDat() As Boolean
'************************************************************************
'*  関数名　　: Private Function afMakeDat() As Boolean
'*  版数　　　: 001
'*  機能概要　: 食材未承認データ(テキスト)を出力する
'*  引数　　　:
'*  戻り値　　: True : 成功 ,False : 異常終了
'*  備考　　　:
'*  更新履歴　: 2002/11/15 Ver 001 版数を001とする  by 不老
'*  　　　　　: Rev 23.04.20 V2A9-488トーホー様買掛システム（1次フェーズ）V2A9-633 by 田中
'*            : Rev 24.05.27 V2A9-1045 トーホー様買掛案件の追加対応（s-1328） by 山下
'************************************************************************
Dim xDenpyoNo As Long

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afMakeDat", "食材未承認ﾃﾞｰﾀ出力　ｱﾝﾏｯﾁ件数【" & agSyoriDataCnt & "件】", "gnp020", CInt(agLogFlg))

    '初期化
    afMakeDat = False
    
    '作業フォルダ名設定
    agTempPath = CurDir & "\Temp_GNP020\"
    
    '作業フォルダ存在チェック
    If Dir(agTempPath, vbDirectory) = "" Then
        MkDir agTempPath
    End If
    
    '作業ファイル名設定
    agTempFile = agTempPath & Format(agComCd, "00000000") & "tempftpshounin.dat"
    
    'tmpファイルの消去
    If Dir(agTempFile) <> "" Then
        Kill agTempFile
    End If
    
    'ファイルオープン
    agFreefile = FreeFile
    Open agTempFile For Binary Access Write As agFreefile

    'ファイルヘッダ出力
    If afMakeFile_Head = False Then GoTo afMakeDat_Err
    
    '食材未承認データ件数分ループ
    If agSyoriDataCnt > 0 Then        '対象0件の場合は、ヘッダフッタのみ出力
        For agIdx = 0 To UBound(agSyoriData, 2)
            
            '食材未承認データ明細１出力
            If afMakeTxt_Meisai1 = False Then GoTo afMakeDat_Err
            
            '食材未承認データ明細２出力
            If afMakeTxt_Meisai2 = False Then GoTo afMakeDat_Err
            
            '食材未承認データ明細３出力
            If afMakeTxt_Meisai3 = False Then GoTo afMakeDat_Err
            
            '食材未承認データ明細５抽出
            If afGetDataTenpogoto Then 
            
                'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
                Call csPutLog("afMakeDat", "食材未承認ﾃﾞｰﾀ_店舗毎出力　ｱﾝﾏｯﾁ件数【" & agTBADataTenpoCnt & "件】", "gnp020", CInt(agLogFlg))
                
                If agTBADataTenpoCnt > 0 Then        '対象0件の場合は、出力しない。
                    For agIdx2 = 0 To UBound(agTBADataTenpo, 2)
                    
                        '食材未承認データ明細５出力
                        If afMakeTxt_Meisai5 = False Then GoTo afMakeDat_Err
                        
                    Next agIdx2  '食材未承認データ明細５件数分ループ
                End If
            End If
        Next agIdx  '食材未承認データ件数分ループ
    End If
        
    'ファイルフッタ出力
    If afMakeFile_Foot = False Then GoTo afMakeDat_Err
          
    'ファイルクローズ
    Close agFreefile
    
    '戻り値(正常終了)設定
    afMakeDat = True
    
    Exit Function
    
afMakeDat_Err:

    'ﾛｸﾞ出力
    Call csPutLog("afMakeDat", Err.Description, "Err_gnp020")
    Call asErrorSet(Err.Description)

'    agFileError = Replace(Err.Description, "'", "")
    Close #agFreefile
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
'*  更新履歴　: 2002/11/15 Ver 001 版数を001とする  by 不老
'************************************************************************
Dim FileHead As FTP_Head
Dim xFilelength As Long

On Error GoTo ErrorHandler

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afMakeFile_Head", "ﾌｧｲﾙﾍｯﾀﾞ出力", "gnp020", CInt(agLogFlg))

    '初期化
    afMakeFile_Head = False
    agHFSyoriDate = Format(Now, "yyyymmdd")
    agHFTime = Format(Now, "hhmmss")

    'ファイルヘッダ出力
    FileHead.Kubun = "F"
    FileHead.Syubetu = "00"
    FileHead.SyoriDate = agHFSyoriDate
    FileHead.Time = agHFTime
    FileHead.KigyoCd = Format(agComCd, "00000000")
    FileHead.Kensu = "000000"
    FileHead.Bikou = Space(97) & Chr(13) & Chr(10)
    xFilelength = LOF(agFreefile)
    Put agFreefile, 1, FileHead
    agRecCnt = 0
    
    afMakeFile_Head = True
    
    Exit Function

ErrorHandler:
    
    'ﾛｸﾞ出力
    Call csPutLog("afMakeFile_Head", Err.Description, "Err_gnp020")
    Call asErrorSet(Err.Description)
    
'    agFileError = "ファイルヘッダ出力でエラーが起こりました"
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
'*  更新履歴　: 2002/11/15 Ver 001 版数を001とする  by 不老
'************************************************************************
Dim FileFoot As FTP_Foot
Dim xFilelength As Long

On Error GoTo ErrorHandler

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afMakeFile_Foot", "ﾌｧｲﾙﾌｯﾀ出力", "gnp020", CInt(agLogFlg))

    afMakeFile_Foot = False

    'ファイルヘッダ出力
    FileFoot.Kubun = "E"
    FileFoot.Syubetu = "00"
    FileFoot.SyoriDate = agHFSyoriDate
    FileFoot.Time = agHFTime
    FileFoot.KigyoCd = Format(agComCd, "00000000")
    FileFoot.Kensu = Format(agRecCnt, "000000")
    FileFoot.Bikou = Space(97) & Chr(13) & Chr(10)
    xFilelength = LOF(agFreefile)
    Put agFreefile, xFilelength + 1, FileFoot
    
    afMakeFile_Foot = True
    
    Exit Function

ErrorHandler:
    
    'ﾛｸﾞ出力
    Call csPutLog("afMakeFile_Foot", Err.Description, "Err_gnp020")
    Call asErrorSet(Err.Description)
    
'    agFileError = "ファイルフッタ出力でエラーが起こりました"
    On Error GoTo 0

End Function

Private Function afMakeTxt_Meisai1() As Boolean
'************************************************************************
'*  関数名　　: Private Function afMakeTxt_Meisai1() As Boolean
'*  版数　　　: 001
'*  機能概要　: 食材未承認データ明細１出力
'*  引数　　　:
'*  戻り値　　: True : 成功 ,False : 異常終了
'*  備考　　　:
'*  更新履歴　: 2002/11/15 Ver 001 版数を001とする  by 不老
'*            : Rev 19.6.3 No.18_015 軽減税率対応(s-57) - ④トーホー連携機能 by 松尾み
'************************************************************************
Dim TxtMeisai1 As TXT_Meisai1
Dim xFilelength As Long
Dim xCur As Currency

On Error GoTo ErrorHandler

    afMakeTxt_Meisai1 = False
    
    '食材未承認データ明細１出力
    TxtMeisai1.Kubun = "M"
    TxtMeisai1.Syubetu = "01"
    TxtMeisai1.GyosyaCd = Format(agSyoriData(0, agIdx), "00000000")
    TxtMeisai1.GyosyaSCd = agSyoriData(1, agIdx) & Space(Len(TxtMeisai1.GyosyaSCd) - LenMbcs(agSyoriData(1, agIdx)))
    TxtMeisai1.KigyoCd = Format(agSyoriData(2, agIdx), "00000000")
    TxtMeisai1.KigyoSCd = agSyoriData(3, agIdx) & Space(Len(TxtMeisai1.KigyoSCd) - LenMbcs(agSyoriData(3, agIdx)))
    TxtMeisai1.ToriSDay = Format(Replace(agSyoriData(4, agIdx), "/", ""), "00000000")
    TxtMeisai1.ToriEDay = Format(Replace(agSyoriData(5, agIdx), "/", ""), "00000000")
    TxtMeisai1.GTankaSDay = Format(Replace(agSyoriData(6, agIdx), "/", ""), "00000000")
    xCur = agSyoriData(7, agIdx)
    TxtMeisai1.GHOBaika = Format(xCur * 100, "000000000")
    xCur = agSyoriData(8, agIdx)
    TxtMeisai1.GHNBaika = Format(xCur * 100, "000000000")
    xCur = agSyoriData(9, agIdx)
    TxtMeisai1.GTOBaika = Format(xCur * 100, "000000000")
    xCur = agSyoriData(10, agIdx)
    TxtMeisai1.GTNBaika = Format(xCur * 100, "000000000")
    TxtMeisai1.GTankaTani = Format(agSyoriData(11, agIdx), "0000")
    xCur = agSyoriData(12, agIdx)
    TxtMeisai1.GHacchuIrisu = Format(xCur * 1000, "000000000")
    TxtMeisai1.GHacchuTani = Format(agSyoriData(13, agIdx), "0000")
    TxtMeisai1.GZeiKubun = Format(agSyoriData(14, agIdx), "0")
    TxtMeisai1.GHacchuKubun = Format(agSyoriData(15, agIdx), "0")
    TxtMeisai1.GButuryuKubun = Format(agSyoriData(16, agIdx), "0")
    TxtMeisai1.SyokutiKubun = Format(agSyoriData(17, agIdx), "0")
    TxtMeisai1.GSoubahinKubun = Format(agSyoriData(18, agIdx), "0")
    TxtMeisai1.ZeiRateKubun = Format(agSyoriData(30, agIdx), "0") & Chr(13) & Chr(10)
    xFilelength = LOF(agFreefile)
    Put agFreefile, xFilelength + 1, TxtMeisai1
    agRecCnt = agRecCnt + 1
    
    afMakeTxt_Meisai1 = True
    
    Exit Function

ErrorHandler:
    
    'ﾛｸﾞ出力
    Call csPutLog("afMakeTxt_Meisai1", Err.Description, "Err_gnp020")
    Call asErrorSet(Err.Description)
    
'    agFileError = "食材未承認データ明細１出力でエラーが起こりました"
    On Error GoTo 0

End Function

Private Function afMakeTxt_Meisai2() As Boolean
'************************************************************************
'*  関数名　　: Private Function afMakeTxt_Meisai2() As Boolean
'*  版数　　　: 001
'*  機能概要　: 食材未承認データ明細２出力
'*  引数　　　:
'*  戻り値　　: True : 成功 ,False : 異常終了
'*  備考　　　:
'*  更新履歴　: 2002/11/15 Ver 001 版数を001とする  by 不老
'************************************************************************
Dim TxtMeisai2 As TXT_Meisai2
Dim xFilelength As Long
Dim xCur As Currency
Dim xStr As String

On Error GoTo ErrorHandler

    afMakeTxt_Meisai2 = False
    
    '食材未承認データ明細２出力
    TxtMeisai2.Kubun = "M"
    TxtMeisai2.Syubetu = "02"
    TxtMeisai2.GyosyaNm = agSyoriData(19, agIdx) & Space(Len(TxtMeisai2.GyosyaNm) - LenMbcs(agSyoriData(19, agIdx)))
    TxtMeisai2.GyosyaKNm = agSyoriData(20, agIdx) & Space(Len(TxtMeisai2.GyosyaKNm) - LenMbcs(agSyoriData(20, agIdx)))
    TxtMeisai2.Kikaku = agSyoriData(21, agIdx) & Space(Len(TxtMeisai2.Kikaku) - LenMbcs(agSyoriData(21, agIdx)))
    TxtMeisai2.KikakuKNm = agSyoriData(22, agIdx) & Space(Len(TxtMeisai2.KikakuKNm) - LenMbcs(agSyoriData(22, agIdx)))
    TxtMeisai2.DecimalOrderFlag = agSyoriData(32, agIdx)
    TxtMeisai2.Bikou = Space(4) & Chr(13) & Chr(10)
    xFilelength = LOF(agFreefile)
    Put agFreefile, xFilelength + 1, TxtMeisai2
    agRecCnt = agRecCnt + 1
    
    afMakeTxt_Meisai2 = True
    
    Exit Function

ErrorHandler:
    
    'ﾛｸﾞ出力
    Call csPutLog("afMakeTxt_Meisai2", Err.Description, "Err_gnp020")
    Call asErrorSet(Err.Description)
    
'    agFileError = "食材未承認データ明細２出力でエラーが起こりました"
    On Error GoTo 0

End Function

Private Function afMakeTxt_Meisai3() As Boolean
'************************************************************************
'*  関数名　　: Private Function afMakeTxt_Meisai3() As Boolean
'*  版数　　　: 001
'*  機能概要　: 食材未承認データ明細３出力
'*  引数　　　:
'*  戻り値　　: True : 成功 ,False : 異常終了
'*  備考　　　:
'*  更新履歴　: 2002/11/15 Ver 001 版数を001とする  by 不老
'*            : 2005/08/24 Rev5.8.24 出力項目に単価適用区分、配送パターンCDを追加 by 安倍
'************************************************************************
Dim TxtMeisai3 As TXT_Meisai3
Dim xFilelength As Long
Dim xCur As Currency
Dim xStr As String

On Error GoTo ErrorHandler

    afMakeTxt_Meisai3 = False
    
    '食材未承認データ明細３出力
    TxtMeisai3.Kubun = "M"
    TxtMeisai3.Syubetu = "03"
    TxtMeisai3.KigyoSNm = agSyoriData(23, agIdx) & Space(Len(TxtMeisai3.KigyoSNm) - LenMbcs(agSyoriData(23, agIdx)))
    TxtMeisai3.KigyoSKNm = agSyoriData(24, agIdx) & Space(Len(TxtMeisai3.KigyoSKNm) - LenMbcs(agSyoriData(24, agIdx)))
    TxtMeisai3.NSDay = "99999999"
    TxtMeisai3.NShiireCd = "00000000"
    TxtMeisai3.NNShiireCd = "00000000"
    TxtMeisai3.DBunruiCd = Format(agSyoriData(25, agIdx), "0000")
    TxtMeisai3.TBunruiCd = Format(agSyoriData(26, agIdx), "0000")
'' upd-sta 2005/08/24 by H.Abe Rev5.8.24
    TxtMeisai3.OldTankaTekiyouKbn = Format(agSyoriData(27, agIdx), "0")
    TxtMeisai3.NewTankaTekiyouKbn = Format(agSyoriData(28, agIdx), "0")
    TxtMeisai3.HaisoPatternCd = Format(agSyoriData(29, agIdx), "0000")
    TxtMeisai3.Bikou = Space(7) & Chr(13) & Chr(10)
''    TxtMeisai3.Bikou = Space(13) & Chr(13) & Chr(10)
'' upd-end 2005/08/24 by H.Abe Rev5.8.24
    xFilelength = LOF(agFreefile)
    Put agFreefile, xFilelength + 1, TxtMeisai3
    agRecCnt = agRecCnt + 1
    
    afMakeTxt_Meisai3 = True
    
    Exit Function

ErrorHandler:
    
    'ﾛｸﾞ出力
    Call csPutLog("afMakeTxt_Meisai3", Err.Description, "Err_gnp020")
    Call asErrorSet(Err.Description)
    
'    agFileError = "食材未承認データ明細３出力でエラーが起こりました"
    On Error GoTo 0

End Function

Private Function afMakeTxt_Meisai5() As Boolean
'************************************************************************
'*  関数名　　: Private Function afMakeTxt_Meisai5() As Boolean
'*  版数　　　: 001
'*  機能概要　: 食材未承認データ明細５出力
'*  引数　　　:
'*  戻り値　　: True : 成功 ,False : 異常終了
'*  備考　　　:
'*  更新履歴　: 2023/04/20 Ver 001 版数を001とする by 田中
'************************************************************************
Dim TxtMeisai5 As TXT_Meisai5
Dim xFilelength As Long
Dim xCur As Currency
Dim xStr As String

On Error GoTo ErrorHandler

    afMakeTxt_Meisai5 = False
    
    '食材未承認データ明細５出力
    TxtMeisai5.Kubun = "M"
    TxtMeisai5.Syubetu = "05"
    TxtMeisai5.TenpoCd = Format(agTBADataTenpo(0, agIdx2), "0000")
    TxtMeisai5.TekiSDay = Format(Replace(agTBADataTenpo(1, agIdx2), "/", ""), "00000000")
    TxtMeisai5.TekiEDay = Format(Replace(agTBADataTenpo(2, agIdx2), "/", ""), "00000000")
    TxtMeisai5.TankSDay = Format(Replace(agTBADataTenpo(3, agIdx2), "/", ""), "00000000")
    xCur = agTBADataTenpo(4, agIdx2)
    TxtMeisai5.HonbOBaika = Format(xCur * 100, "000000000")
    xCur = agTBADataTenpo(5, agIdx2)
    TxtMeisai5.HonbNBaika = Format(xCur * 100, "000000000")
    xCur = agTBADataTenpo(6, agIdx2)
    TxtMeisai5.TenpOBaika = Format(xCur * 100, "000000000")
    xCur = agTBADataTenpo(7, agIdx2)
    TxtMeisai5.TenpNBaika = Format(xCur * 100, "000000000")
    TxtMeisai5.Bikou = Space(61) & Chr(13) & Chr(10)
    xFilelength = LOF(agFreefile)
    Put agFreefile, xFilelength + 1, TxtMeisai5
    agRecCnt = agRecCnt + 1

    
    afMakeTxt_Meisai5 = True
    
    Exit Function

ErrorHandler:
    
    'ﾛｸﾞ出力
    Call csPutLog("afMakeTxt_Meisai5", Err.Description, "Err_gnp020")
    Call asErrorSet(Err.Description)
    
'    agFileError = "食材未承認データ明細５出力でエラーが起こりました"
    On Error GoTo 0

End Function

Private Function afRenameFile() As Boolean
'************************************************************************
'*  関数名　　: Private Function afRenameFile() As Boolean
'*  版数　　　: 001
'*  機能概要　: 食材未承認データファイルの移動と名前の変更
'*  引数　　　:
'*  戻り値　　:
'*  備考　　　:
'*  更新履歴　: 2002/11/15 Ver 001 版数を001とする  by 不老
'************************************************************************
On Error GoTo ErrorHandler
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afRenameFile", "ﾌｧｲﾙ名変更", "gnp020", CInt(agLogFlg))
    
    afRenameFile = False
    
    '送信用フォルダ存在チェック
    If Dir(agSendPath, vbDirectory) = "" Then
        MkDir agSendPath
    End If
    
    '食材未承認データファイルの移動と名前の変更
    If Dir(agSendPath & "ftpshounin.dat") <> "" Then
        Kill agSendPath & "ftpshounin.dat"
    End If
    Name agTempFile As agSendPath & "ftpshounin.dat"
    
    afRenameFile = True
    
    Exit Function

ErrorHandler:
    
    'ﾛｸﾞ出力
    Call csPutLog("afRenameFile", Err.Description, "Err_gnp020")
    Call asErrorSet(Err.Description)
    
'    agFileError = Replace(Err.Description, "'", "")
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
Dim xIdx As Long

    xIdx = cGetArrayCount2(agstrError)
    ReDim Preserve agstrError(xIdx)
    agstrError(xIdx) = Replace(apstrMsg, "'", "")
    
End Sub

Sub asSetLogData(apstrST As String, apstrET As String)
'************************************************************************
'* 関数名　　: asSetLogData()
'* 版数　　　: 001
'* 機能概要　: ﾒｯｾｰｼﾞ作成
'* 引数　　　:
'* 戻り値　　:
'* 備考　　　:
'* 更新履歴　: 2002/11/15 Ver 001 版数を001とする  by 不老
'************************************************************************
Dim apIdx As Long
Dim apstrMail As String
Dim aplngCnt As Long
    aplngCnt = cGetArrayCount2(agstrError)
    
    Call cDaoGetData("M_ｺﾝﾄﾛｰﾙ", "ASP担当ﾒｰﾙｱﾄﾞﾚｽ", "ID=1", apstrMail)
    
    If aplngCnt <> 0 Then
        ReDim Preserve agstrLogData(6, aplngCnt + 4)
        For apIdx = 0 To UBound(agstrLogData, 2)
            agstrLogData(0, apIdx) = "GNP020"   'ﾌﾟﾛｸﾞﾗﾑID
            agstrLogData(1, apIdx) = apstrMail  'ﾒｰﾙｱﾄﾞﾚｽ
            agstrLogData(2, apIdx) = ""         'ﾌｧｲﾙ名
            agstrLogData(3, apIdx) = apIdx      '行番号
            agstrLogData(4, apIdx) = ""         '企業名
            agstrLogData(5, apIdx) = ""         '営業所名
            
            'ﾒｯｾｰｼﾞ
            Select Case apIdx
            Case 0
                agstrLogData(6, apIdx) = "～食材未承認データ抽出(FTP)_異常終了～"   'subject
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
            agstrLogData(0, apIdx) = "GNP020"   'ﾌﾟﾛｸﾞﾗﾑID
            agstrLogData(1, apIdx) = apstrMail  'ﾒｰﾙｱﾄﾞﾚｽ
            agstrLogData(2, apIdx) = ""         'ﾌｧｲﾙ名
            agstrLogData(3, apIdx) = apIdx      '行番号
            agstrLogData(4, apIdx) = ""         '企業名
            agstrLogData(5, apIdx) = ""         '営業所名
            'ﾒｯｾｰｼﾞ
            Select Case apIdx
            Case 0
                agstrLogData(6, apIdx) = "～食材未承認データ抽出(FTP)_結果報告～"   'subject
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

Function LenMbcs(ByVal str As String)
'************************************************************************
'*  関数名　　: LenMbcs(ByVal str As String)
'*  版数　　　: 001
'*  機能概要　: 文字列(引数)のバイト数を返す
'*  引数　　　: str:文字列
'*  戻り値　　: バイト数
'*  備考　　　:
'*  更新履歴　: 2002/11/15 Ver 001 版数を001とする  by 不老
'************************************************************************

   LenMbcs = LenB(StrConv(str, vbFromUnicode))
   
End Function

