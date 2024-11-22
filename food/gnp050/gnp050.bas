Attribute VB_Name = "gnp050"
'************************************************************************
'   プログラム名 ：アンマッチデータ抽出(GNP050)
'   更新日付     ：Rev 1.0.3 2003/04/02 アンマッチ条件の修正 by yamamura
'   更新履歴　   ：2003/06/26 Ver 3.6.27 複数企業対応  by 藤田
'   更新履歴　   ：2005/01/06 Ver 5.1.6 企業単位で作成するように変更（引数追加）,レスポンス改善 by 山村
'   更新履歴　   ：2006/03/24 Ver 6.3.24 アンマッチ条件変更(金額のみ) by toho大森
'   更新履歴　   ：2024/11/19 Ver 24.11.19 help-12723 連携データに空白（半角スペース）が入る by 高柳
'************************************************************************
Option Explicit
Option Base 0

'「待ち」を入れるためのAPI
Private Declare Sub Sleep Lib "Kernel32" _
     (ByVal DWMILLISECONDS As Long)

Private agSyoriData() As String     '処理データ
Private agCtrlData() As String      'M_ｺﾝﾄﾛｰﾙデータ
Private agIdx As Long               'カウンタ
Private agKigyoCd As String         '対象企業CD
Private agIniApricePath As String   'APRICE:PATH(INI)
Private agFreefile As Integer       'ファイル番号
Private agSendPath As String        'パス名(送信用)
Private agSendFile As String        'アンマッチデータﾌｧｲﾙ名(送信用)
Private agTempFile As String        'アンマッチデータﾌｧｲﾙ名(作業用)
Private agFileError As String       'DATファイルエラーメッセージ
Private agRetryCnt As Integer       'エラー時は5回までリトライ
Private agstrStartTime As String    '起動時間
Private agstrEndTime As String      '終了時間
Private agRetryProg As Boolean      'プログラム再度実行フラグ
Private agRecCnt As Long            'レコード件数
Private agstrHFDate As String       '日付(ヘッダ・フッタ用)
Private agstrHFTime As String       '時間(ヘッダ・フッタ用)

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

Private agLogFlg As String          'ﾛｸﾞ吐出しﾌﾗｸﾞ(INIより取得)


Private Sub Main()
'************************************************************************
'* 関数名　　: Main()
'* 版数　　　: 001
'* 機能概要　: アンマッチデータ抽出起動の上位関数(再度実行のため)
'* 引数　　　:
'* 戻り値　　:
'* 備考　　　:
'* 更新履歴　: 2002/11/01 Ver 001 版数を001とする  by 不老
'************************************************************************
Dim xSql As String          'SQL文
Dim xRow As Integer         'ﾚｺｰﾄﾞ件数
Dim xIdx As Integer         'ｶｳﾝﾀ
Dim xResult As Integer      '検索結果
Dim xKigyoInfo() As String  '企業情報

On Error GoTo ErrorHandler

    'エラー時は5回までリトライ
    agRetryCnt = 0
    
    'APRICE:CD/PATH(INI)取得
'    agKigyoCd = Trim(INIGetSettingString("APRICE", "COMCD", CurDir & "\CONST.INI"))
'    agIniApricePath = Trim(INIGetSettingString("APRICE", "PATH", CurDir & "\CONST.INI"))

    agLogFlg = Trim(INIGetSettingString("LOG", "GNP050", CurDir & "\CONST.INI"))
    If agLogFlg = "" Then agLogFlg = "0"
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("Main", "処理開始", "gnp050", CInt(agLogFlg))

    agKigyoCd = Command()

    'ﾃﾞｰﾀﾍﾞｰｽ接続
    If Not (cfConnectDatabase) Then
        Call csPutLog("cfConnectDatabase", "ﾃﾞｰﾀﾍﾞｰｽ接続ｴﾗｰ", "Err_gnp050")
        Exit Sub
    End If
    
    'L_メール用配列クリア
    Erase agstrLogData
    Erase agstrError
    
    '起動時間取得
    agstrStartTime = Format(Now, "yyyy/mm/dd hh:nn:ss")
    agstrHFDate = Format(Now, "yyyymmdd")
    agstrHFTime = Format(Now, "hhnnss")
    
    xSql = "SELECT 企業CD,未承認FTPﾊﾟｽ,ｱﾝﾏｯﾁFTPﾊﾟｽ,出荷FTPﾊﾟｽ " & _
           "FROM M_FTP抽出企業管理 "
    If agKigyoCd <> "" Then
        xSql = xSql & " WHERE 企業CD=" & agKigyoCd
    End If
    xResult = cDaoSel2Mem(xSql, xKigyoInfo())      'ﾃﾞｰﾀ取得（戻り値ｾｯﾄ）
    xRow = cGetArrayCount(xKigyoInfo)
    
    For xIdx = 0 To xRow - 1
    
        agKigyoCd = xKigyoInfo(0, xIdx)
        agSendPath = xKigyoInfo(2, xIdx)
        'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
        Call csPutLog("Main", "処理企業【" & agKigyoCd & "】", "gnp050", CInt(agLogFlg))
        
        'アンマッチデータ抽出起動
        Do
            agRetryProg = True
            Call GNP050_Main
        Loop Until agRetryProg = True
    Next
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("Main", "処理終了", "gnp050", CInt(agLogFlg))
    
ErrorHandler:

    If Err.Number <> 0 Then
        dbErrDescription = Err.Description
    End If
    
    '終了ログ出力
    agstrEndTime = Format(Now, "yyyy/mm/dd hh:nn:ss") '終了時間取得
    Call csInsBatchLog("GNP050", agstrStartTime, agstrEndTime, CStr(dbErrDescription))
    Call asSetLogData(agstrStartTime, agstrEndTime)
    Call csLMailSet(agstrLogData())
    
    'データベース切断
    Call cfCloseDatabase
    
End Sub

Private Sub GNP050_Main()
'************************************************************************
'* 関数名　　: GNP050_Main()
'* 版数　　　: 001
'* 機能概要　: アンマッチデータ抽出起動
'* 引数　　　:
'* 戻り値　　:
'* 備考　　　:
'* 更新履歴　: 2002/11/01 Ver 001 版数を001とする  by 不老
'************************************************************************
'On Error GoTo ErrorHandler
    
    'アンマッチデータ取得
    If afGetData = False Then
'        agstrEndTime = Format(Now, "yyyy/mm/dd hh:nn:ss") '終了時間取得
'        Call csInsBatchLog("GNP050", agstrStartTime, agstrEndTime, CStr(dbErrDescription))
'        Call asSetLogData(agstrStartTime, agstrEndTime)
'        Call csLMailSet(agstrLogData())
'        Call cfCloseDatabase
        Exit Sub
    End If
    
    '一時作業ファイル出力
    If afMakeDat = False Then
'        agstrEndTime = Format(Now, "yyyy/mm/dd hh:nn:ss") '終了時間取得
'        Call asErrorSet(agFileError)
'        Call csInsBatchLog("GNP050", agstrStartTime, agstrEndTime, CStr(agFileError))
'        Call asSetLogData(agstrStartTime, agstrEndTime)
'        Call csLMailSet(agstrLogData())
'        Call cfCloseDatabase
        Exit Sub
    End If

    'データ送信パス取得
    dbSQL = "SELECT ﾃﾞｰﾀ送信ﾌｧｲﾙﾊﾟｽ " & _
            "FROM M_ｺﾝﾄﾛｰﾙ WHERE ID = 1"
    If cDaoSel2Mem(dbSQL, agCtrlData()) <> SQL_SUCCESS Then
'        agstrEndTime = Format(Now, "yyyy/mm/dd hh:nn:ss") '終了時間取得
'        Call asErrorSet(dbErrDescription)
'        Call csInsBatchLog("GNP050", agstrStartTime, agstrEndTime, CStr(dbErrDescription))
'        Call asSetLogData(agstrStartTime, agstrEndTime)
'        Call csLMailSet(agstrLogData())
'        Call cfCloseDatabase
        Exit Sub
    End If
    cSetYenMark (agCtrlData(0, 0))
    agSendFile = agCtrlData(0, 0) & agSendPath & "\"
    
    'アンマッチデータファイルの移動と名前の変更
    If afRenameFile = False Then
'        agstrEndTime = Format(Now, "yyyy/mm/dd hh:nn:ss") '終了時間取得
'        Call asErrorSet(agFileError)
'        Call csInsBatchLog("GNP050", agstrStartTime, agstrEndTime, CStr(agFileError))
'        Call asSetLogData(agstrStartTime, agstrEndTime)
'        Call csLMailSet(agstrLogData())
'        Call cfCloseDatabase
        Exit Sub
    End If
    
    Exit Sub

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
'    Call csInsBatchLog("GNP050", agstrStartTime, agstrEndTime, CStr(dbErrDescription))
'    Call asSetLogData(agstrStartTime, agstrEndTime)
'    Call csLMailSet(agstrLogData())
    
End Sub

Private Function afGetData() As Boolean
'************************************************************************
'*  関数名　　: Private Function afGetData() As Boolean
'*  版数　　　: 001
'*  機能概要　: アンマッチデータ取得
'*  引数　　　:
'*  戻り値　　: True : 成功 ,False : 異常終了
'*  備考　　　:
'*  更新履歴　: 2002/11/05 Ver 001 版数を001とする  by 不老
'*  更新履歴　: 2006/03/24 Ver 002 アンマッチ条件変更(金額のみ) by toho大森
'************************************************************************
Dim xTempTbl() As String
Dim xShimeSql As String
Dim xSql As String
'Dim xKaikakeSime1 As String
'Dim xKaikakeSime2 As String
'Dim xKaikakeSime3 As String
'Dim xKaikakeSime4 As String
Dim xDD As String
Dim xRetry As Integer
Dim xSysDate As String
    
    afGetData = False
    dbRecCnt = 0

'ﾚｽﾎﾟﾝｽ向上のためSQL全見直し

    '買掛締年月日 - 1ヶ月(売上伝票JOIN)
'    xKaikakeSime1 = " (SELECT "
'    xKaikakeSime1 = xKaikakeSime1 & "CASE WHEN right(Max(S_買掛締F.買掛締年月日),2) = '99' "
'    xKaikakeSime1 = xKaikakeSime1 & "THEN left(CONVERT(varchar,DateAdd(month, -1, left(Max(S_買掛締F.買掛締年月日),8) + '01'),111),8) + '99' "
'    xKaikakeSime1 = xKaikakeSime1 & "ELSE CONVERT(varchar,DateAdd(month, -1, Max(S_買掛締F.買掛締年月日)),111) END AS 締年月日 "
'    xKaikakeSime1 = xKaikakeSime1 & "FROM (SELECT * FROM S_買掛締F WHERE 企業CD=" & agKigyoCd & ") S_買掛締F "
'    xKaikakeSime1 = xKaikakeSime1 & "WHERE S_買掛締F.企業CD = S_売上伝票HF.企業CD AND S_買掛締F.仕入先CD = S_売上伝票HF.仕入先CD "
'    xKaikakeSime1 = xKaikakeSime1 & "GROUP BY S_買掛締F.企業CD, S_買掛締F.仕入先CD) "
    
    '買掛締年月日 - 1ヶ月(仕入伝票JOIN)
'    xKaikakeSime2 = " (SELECT "
'    xKaikakeSime2 = xKaikakeSime2 & "CASE WHEN right(Max(S_買掛締F.買掛締年月日),2) = '99' "
'    xKaikakeSime2 = xKaikakeSime2 & "THEN left(CONVERT(varchar,DateAdd(month, -1, left(Max(S_買掛締F.買掛締年月日),8) + '01'),111),8) + '99' "
'    xKaikakeSime2 = xKaikakeSime2 & "ELSE CONVERT(varchar,DateAdd(month, -1, Max(S_買掛締F.買掛締年月日)),111) END AS 締年月日 "
'    xKaikakeSime1 = xKaikakeSime1 & "FROM (SELECT * FROM S_買掛締F WHERE 企業CD=" & agKigyoCd & ") S_買掛締F "
'    xKaikakeSime2 = xKaikakeSime2 & "WHERE S_買掛締F.企業CD = S_仕入伝票HF.企業CD AND S_買掛締F.仕入先CD = S_仕入伝票HF.仕入先CD "
'    xKaikakeSime2 = xKaikakeSime2 & "GROUP BY S_買掛締F.企業CD, S_買掛締F.仕入先CD) "

    '該当締年月(売上日)
'    xKaikakeSime3 = " (SELECT "
'    xKaikakeSime3 = xKaikakeSime3 & "CASE WHEN ISNULL(M_企業仕入先.締日, 0) = 99 "
'    xKaikakeSime3 = xKaikakeSime3 & "THEN LEFT(S_売上伝票HF.売上日, 7) "
'    xKaikakeSime3 = xKaikakeSime3 & "ELSE CASE WHEN CONVERT(NUMERIC, RIGHT(S_売上伝票HF.売上日, 2)) > ISNULL(M_企業仕入先.締日,'0') "
'    xKaikakeSime3 = xKaikakeSime3 & "     THEN LEFT(CONVERT(VARCHAR, DATEADD(MONTH, 1, S_売上伝票HF.売上日), 111), 7)"
'    xKaikakeSime3 = xKaikakeSime3 & "     ELSE LEFT(S_売上伝票HF.売上日, 7) END END "
'    xKaikakeSime3 = xKaikakeSime3 & "FROM (SELECT * FROM M_企業仕入先 WHERE 企業CD=" & agKigyoCd & ") M_企業仕入先 "
'    xKaikakeSime3 = xKaikakeSime3 & "WHERE M_企業仕入先.企業CD = S_売上伝票HF.企業CD AND M_企業仕入先.仕入先CD = S_売上伝票HF.仕入先CD) "
    
    '該当締年月(精算仕入日)
'    xKaikakeSime4 = " (SELECT "
'    xKaikakeSime4 = xKaikakeSime4 & "CASE WHEN ISNULL(M_企業仕入先.締日, 0) = 99 "
'    xKaikakeSime4 = xKaikakeSime4 & "THEN LEFT(S_仕入伝票HF.精算仕入日, 7) "
'    xKaikakeSime4 = xKaikakeSime4 & "ELSE CASE WHEN CONVERT(NUMERIC, RIGHT(S_仕入伝票HF.精算仕入日, 2)) > ISNULL(M_企業仕入先.締日,'0') "
'    xKaikakeSime4 = xKaikakeSime4 & "     THEN LEFT(CONVERT(VARCHAR, DATEADD(MONTH, 1, S_仕入伝票HF.精算仕入日), 111), 7)"
'    xKaikakeSime4 = xKaikakeSime4 & "     ELSE LEFT(S_仕入伝票HF.精算仕入日, 7) END END "
'    xKaikakeSime3 = xKaikakeSime3 & "FROM (SELECT * FROM M_企業仕入先 WHERE 企業CD=" & agKigyoCd & ") M_企業仕入先 "
'    xKaikakeSime4 = xKaikakeSime4 & "WHERE M_企業仕入先.企業CD = S_仕入伝票HF.企業CD AND M_企業仕入先.仕入先CD = S_仕入伝票HF.仕入先CD) "
    
    adoConn.CommandTimeout = 300
    xRetry = 0  'リトライ回数初期化
    xSysDate = Format(Now(), "yyyy/mm/dd")
    
    
'    'アンマッチデータの取得
'    '  S_売上伝票 LEFT JOIN S_仕入伝票
'    '    WHERE S_売上伝票.出荷数量  <>  S_仕入伝票.仕入数量 OR
'    '          S_売上伝票.売上日(該当締年月)  <>  S_仕入伝票.精算仕入日(該当締年月) OR
'    '      AND S_買掛締F.買掛締年月日 - 1ヶ月 < S_売上伝票.売上日 < SYS_DATE OR
'    '          S_買掛締F.買掛締年月日 - 1ヶ月 < S_仕入伝票.精算仕入日 < SYS_DATE
'    dbSQL = "SELECT S_売上伝票HF.企業伝票番号,S_売上伝票MF.企業CD,S_売上伝票HF.店舗CD,S_売上伝票HF.部門CD, S_売上伝票HF.伝票区分, S_売上伝票HF.支払区分, S_売上伝票HF.発注日, "
'    dbSQL = dbSQL & "S_売上伝票HF.出荷日, S_売上伝票HF.売上日, S_売上伝票HF.仕入先CD, S_売上伝票HF.仕入先営業所CD, CASE WHEN S_仕入伝票HF.企業伝票番号 IS NULL THEN 2 ELSE 0 END, "
'    dbSQL = dbSQL & "S_売上伝票MF.行番号, S_売上伝票MF.企業食材CD, S_売上伝票MF.業者食材CD, S_売上伝票MF.発注数量, S_売上伝票MF.出荷数量, S_売上伝票MF.売上単価, S_売上伝票MF.売上金額 "
'    dbSQL = dbSQL & "FROM ((SELECT * FROM S_売上伝票HF WHERE 企業CD=" & agKigyoCd & ") S_売上伝票HF "
'    dbSQL = dbSQL & "RIGHT JOIN (SELECT * FROM S_売上伝票MF WHERE 企業CD=" & agKigyoCd & ") S_売上伝票MF "
'    dbSQL = dbSQL & "ON S_売上伝票HF.企業伝票番号 = S_売上伝票MF.企業伝票番号 AND S_売上伝票HF.企業CD = S_売上伝票MF.企業CD)) "
'    dbSQL = dbSQL & "LEFT JOIN (S_仕入伝票HF RIGHT JOIN S_仕入伝票MF ON (S_仕入伝票HF.企業伝票番号 = S_仕入伝票MF.企業伝票番号) "
'    dbSQL = dbSQL & "AND (S_仕入伝票HF.企業CD = S_仕入伝票MF.企業CD)) ON (S_売上伝票MF.行番号 = S_仕入伝票MF.行番号) AND (S_売上伝票MF.企業伝票番号 = S_仕入伝票MF.企業伝票番号) "
'    dbSQL = dbSQL & "AND (S_売上伝票MF.企業CD = S_仕入伝票MF.企業CD) "
'    dbSQL = dbSQL & "WHERE "
''2003/03/06 アンマッチ条件から除外(売上単価 <> 仕入単価)
''    '売上単価 <> 仕入単価
''    dbSQL = dbSQL & "((S_売上伝票MF.企業CD = " & agKigyoCd & ") "
''    dbSQL = dbSQL & "And (S_売上伝票MF.売上単価 <> S_仕入伝票MF.仕入単価) "
''    dbSQL = dbSQL & "And ((S_売上伝票HF.売上日 > " & xKaikakeSime1 & " AND S_売上伝票HF.売上日 < '" & xSysDate & "') OR (S_仕入伝票HF.精算仕入日 > " & xKaikakeSime1 & " AND S_仕入伝票HF.精算仕入日 < '" & xSysDate & "'))) "
''2003/02/21 アンマッチ条件から除外(店舗売上単価 <> 店舗仕入単価)
''    '店舗売上単価 <> 店舗仕入単価
''    dbSQL = dbSQL & "Or ((S_売上伝票MF.企業CD = " & agKigyoCd & ") "
''    dbSQL = dbSQL & "And (S_売上伝票MF.店舗売上単価 <> S_仕入伝票MF.店舗仕入単価) "
''    dbSQL = dbSQL & "And ((S_売上伝票HF.売上日 > " & xKaikakeSime1 & " AND S_売上伝票HF.売上日 < '" & xSysDate & "') OR (S_仕入伝票HF.精算仕入日 > " & xKaikakeSime1 & " AND S_仕入伝票HF.精算仕入日 < '" & xSysDate & "'))) "
''2003/04/02 アンマッチ条件に追加(売上金額 <> 仕入金額)
'    '売上金額 <> 仕入金額
'    dbSQL = dbSQL & "((S_売上伝票MF.企業CD = " & agKigyoCd & ") "
'    dbSQL = dbSQL & "And (S_売上伝票MF.売上金額 <> S_仕入伝票MF.仕入金額) "
'    dbSQL = dbSQL & "And ((S_売上伝票HF.売上日 > " & xKaikakeSime1 & " AND S_売上伝票HF.売上日 < '" & xSysDate & "') OR (S_仕入伝票HF.精算仕入日 > " & xKaikakeSime1 & " AND S_仕入伝票HF.精算仕入日 < '" & xSysDate & "')) "
'    '出荷数量 <> 仕入数量
'    dbSQL = dbSQL & "Or (S_売上伝票MF.企業CD = " & agKigyoCd & ") "
'    dbSQL = dbSQL & "And (S_売上伝票MF.出荷数量 <> S_仕入伝票MF.仕入数量) "
'    dbSQL = dbSQL & "And ((S_売上伝票HF.売上日 > " & xKaikakeSime1 & " AND S_売上伝票HF.売上日 < '" & xSysDate & "') OR (S_仕入伝票HF.精算仕入日 > " & xKaikakeSime1 & " AND S_仕入伝票HF.精算仕入日 < '" & xSysDate & "'))) "
'    '売上日 <> 精算仕入日
'    dbSQL = dbSQL & "Or ((S_売上伝票MF.企業CD = " & agKigyoCd & ") "
'    dbSQL = dbSQL & "And (" & xKaikakeSime3 & " <> " & xKaikakeSime4 & ") "
'    dbSQL = dbSQL & "And ((S_売上伝票HF.売上日 > " & xKaikakeSime1 & " AND S_売上伝票HF.売上日 < '" & xSysDate & "') OR (S_仕入伝票HF.精算仕入日 > " & xKaikakeSime1 & " AND S_仕入伝票HF.精算仕入日 < '" & xSysDate & "'))) "
'    '仕入伝票なし
'    dbSQL = dbSQL & "Or ((S_売上伝票MF.企業CD = " & agKigyoCd & ") "
'    dbSQL = dbSQL & "And (S_仕入伝票MF.企業伝票番号 Is Null ) "
'    dbSQL = dbSQL & "And (S_売上伝票HF.売上日 > " & xKaikakeSime1 & ") "
'    dbSQL = dbSQL & "And (S_売上伝票HF.売上日 < '" & xSysDate & "')) "
'    '仕入伝票・買掛締Fなし
'    dbSQL = dbSQL & "Or ((S_売上伝票MF.企業CD = " & agKigyoCd & ") "
'    dbSQL = dbSQL & "And (S_仕入伝票MF.企業伝票番号 Is Null ) "
'    dbSQL = dbSQL & "And (S_売上伝票HF.売上日 < '" & xSysDate & "') "
'    dbSQL = dbSQL & "And (" & xKaikakeSime1 & " Is Null )) "
'    '買掛締Fなし
'    dbSQL = dbSQL & "Or (((S_売上伝票MF.企業CD = " & agKigyoCd & ")) "
''2003/03/06 アンマッチ条件から除外(売上単価 <> 仕入単価)
''    dbSQL = dbSQL & "And ((S_売上伝票MF.売上単価 <> S_仕入伝票MF.仕入単価) "
''2003/02/21 アンマッチ条件から除外(店舗売上単価 <> 店舗仕入単価)
''    dbSQL = dbSQL & "Or   (S_売上伝票MF.店舗売上単価 <> S_仕入伝票MF.店舗仕入単価) "
''2003/04/02 アンマッチ条件に追加(売上金額 <> 仕入金額)
'    dbSQL = dbSQL & "And ((S_売上伝票MF.売上金額 <> S_仕入伝票MF.仕入金額) "
'    dbSQL = dbSQL & "Or  (S_売上伝票MF.出荷数量 <> S_仕入伝票MF.仕入数量) "
'    dbSQL = dbSQL & "Or   (" & xKaikakeSime3 & " <> " & xKaikakeSime4 & " )) "
'    dbSQL = dbSQL & "And ((S_売上伝票HF.売上日 < '" & xSysDate & "')) "
'    dbSQL = dbSQL & "And ((" & xKaikakeSime1 & " Is Null ))) "
'
'    'アンマッチデータの取得
'    'UNION
'    '  S_売上伝票 RIGHT JOIN S_仕入伝票
'    '    WHERE S_売上伝票 IS NULL
'    '      AND S_買掛締F.買掛締年月日 - 1 < S_仕入伝票.精算仕入日 < SYS_DATE
'    dbSQL = dbSQL & "UNION "
'    dbSQL = dbSQL & "SELECT S_仕入伝票HF.企業伝票番号, S_仕入伝票HF.企業CD, S_仕入伝票HF.店舗CD, S_仕入伝票HF.部門CD, S_仕入伝票HF.伝票区分, S_仕入伝票HF.支払区分, S_仕入伝票HF.発注日, "
'    dbSQL = dbSQL & "S_仕入伝票HF.仕入日, S_仕入伝票HF.精算仕入日, S_仕入伝票HF.仕入先CD, S_仕入伝票HF.仕入先営業所CD, 1, "
'    dbSQL = dbSQL & "S_仕入伝票MF.行番号, S_仕入伝票MF.企業食材CD, S_仕入伝票MF.業者食材CD, S_仕入伝票MF.発注数量, 0, 0, 0 "
'    dbSQL = dbSQL & "FROM ((SELECT * FROM S_売上伝票HF WHERE 企業CD=" & agKigyoCd & ") S_売上伝票HF "
'    dbSQL = dbSQL & "RIGHT JOIN (SELECT * FROM S_売上伝票MF WHERE 企業CD=" & agKigyoCd & ") S_売上伝票MF "
'    dbSQL = dbSQL & "ON (S_売上伝票HF.企業CD = S_売上伝票MF.企業CD) "
'    dbSQL = dbSQL & "AND (S_売上伝票HF.企業伝票番号 = S_売上伝票MF.企業伝票番号)) "
'    dbSQL = dbSQL & "RIGHT JOIN (S_仕入伝票HF RIGHT JOIN S_仕入伝票MF ON (S_仕入伝票HF.企業CD = S_仕入伝票MF.企業CD)) "
'    dbSQL = dbSQL & "AND (S_仕入伝票HF.企業伝票番号 = S_仕入伝票MF.企業伝票番号)) ON (S_売上伝票MF.企業CD = S_仕入伝票MF.企業CD) "
'    dbSQL = dbSQL & "AND (S_売上伝票MF.企業伝票番号 = S_仕入伝票MF.企業伝票番号) AND (S_売上伝票MF.行番号 = S_仕入伝票MF.行番号) "
'    dbSQL = dbSQL & "WHERE "
'    '売上伝票なし
'    dbSQL = dbSQL & "((S_仕入伝票HF.企業CD =  " & agKigyoCd & ") "
'    dbSQL = dbSQL & "And (S_仕入伝票HF.伝票区分 <> 2) "
'    dbSQL = dbSQL & "And (S_仕入伝票HF.精算仕入日 > " & xKaikakeSime2 & ") "
'    dbSQL = dbSQL & "And (S_仕入伝票HF.精算仕入日 < '" & xSysDate & "') "
'    dbSQL = dbSQL & "And (S_売上伝票HF.企業伝票番号 Is Null)) "
'    '買掛締Fなし
'    dbSQL = dbSQL & "Or ((S_仕入伝票HF.企業CD =  " & agKigyoCd & ") "
'    dbSQL = dbSQL & "And (S_仕入伝票HF.伝票区分 <> 2) "
'    dbSQL = dbSQL & "And (" & xKaikakeSime2 & " Is Null ) "
'    dbSQL = dbSQL & "And (S_仕入伝票HF.精算仕入日 < '" & xSysDate & "') "
'    dbSQL = dbSQL & "And (S_売上伝票HF.企業伝票番号 Is Null)) "
'    dbSQL = dbSQL & "ORDER BY 1, 13;"
'
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("Main", "差異伝票取得【" & agKigyoCd & "】", "gnp050", CInt(agLogFlg))

    '買掛締(WK)
    xShimeSql = " (SELECT 企業CD,仕入先CD"
    xShimeSql = xShimeSql & ",LEFT(CONVERT(VARCHAR,DATEADD(MONTH, -1, LEFT(MAX(S_買掛締F.買掛締年月日),8) + '01'),111),8)+RIGHT(MAX(S_買掛締F.買掛締年月日),2) 締年月日"
    xShimeSql = xShimeSql & " FROM S_買掛締F WHERE 企業CD=" & agKigyoCd
    xShimeSql = xShimeSql & " GROUP BY 企業CD,仕入先CD) TBL_買掛締F"
    
    xSql = "SELECT S_売上伝票HF.企業伝票番号,S_売上伝票MF.企業CD,S_売上伝票HF.店舗CD,S_売上伝票HF.部門CD,S_売上伝票HF.伝票区分,S_売上伝票HF.支払区分"
    xSql = xSql & ",S_売上伝票HF.発注日,S_売上伝票HF.出荷日,S_売上伝票HF.売上日, S_売上伝票HF.仕入先CD, S_売上伝票HF.仕入先営業所CD, CASE WHEN S_仕入伝票HF.企業伝票番号 IS NULL THEN 2 ELSE 0 END"
    xSql = xSql & ",S_売上伝票MF.行番号, S_売上伝票MF.企業食材CD, S_売上伝票MF.業者食材CD, S_売上伝票MF.発注数量, S_売上伝票MF.出荷数量, S_売上伝票MF.売上単価, S_売上伝票MF.売上金額"
    xSql = xSql & " FROM (SELECT S_売上伝票HF.* FROM (SELECT * FROM S_売上伝票HF WHERE 企業CD=" & agKigyoCd & " AND 伝票区分<>2) S_売上伝票HF"
    xSql = xSql & "       LEFT JOIN " & xShimeSql
    xSql = xSql & "       ON S_売上伝票HF.企業CD = TBL_買掛締F.企業CD"
    xSql = xSql & "       AND S_売上伝票HF.仕入先CD = TBL_買掛締F.仕入先CD"
    xSql = xSql & "       WHERE S_売上伝票HF.売上日>IsNull(TBL_買掛締F.締年月日,'')"
    xSql = xSql & "       AND S_売上伝票HF.売上日<'" & xSysDate & "') S_売上伝票HF"
    xSql = xSql & "       LEFT JOIN (SELECT * FROM S_売上伝票MF WHERE 企業CD=" & agKigyoCd & ") S_売上伝票MF"
    xSql = xSql & "       ON S_売上伝票HF.企業CD = S_売上伝票MF.企業CD AND S_売上伝票HF.企業伝票番号 = S_売上伝票MF.企業伝票番号"
    xSql = xSql & " LEFT JOIN (SELECT * FROM S_仕入伝票HF WHERE 企業CD=" & agKigyoCd & ") S_仕入伝票HF"
    xSql = xSql & " ON S_売上伝票HF.企業CD = S_仕入伝票HF.企業CD"
    xSql = xSql & " AND S_売上伝票HF.企業伝票番号 = S_仕入伝票HF.企業伝票番号"
    xSql = xSql & " LEFT JOIN (SELECT * FROM S_仕入伝票MF WHERE 企業CD=" & agKigyoCd & ") S_仕入伝票MF"
    xSql = xSql & " ON S_売上伝票MF.企業CD = S_仕入伝票MF.企業CD"
    xSql = xSql & " AND S_売上伝票MF.企業伝票番号 = S_仕入伝票MF.企業伝票番号"
    xSql = xSql & " AND S_売上伝票MF.行番号 = S_仕入伝票MF.行番号"
    xSql = xSql & " LEFT JOIN (SELECT * FROM M_企業仕入先 WHERE 企業CD=" & agKigyoCd & ") M_企業仕入先"
    xSql = xSql & " ON S_売上伝票HF.企業CD = M_企業仕入先.企業CD"
    xSql = xSql & " AND S_売上伝票HF.仕入先CD = M_企業仕入先.仕入先CD"
    '条件(明細金額差異)
    xSql = xSql & " WHERE S_売上伝票MF.売上金額 <> S_仕入伝票MF.仕入金額"
'マッチングを金額だけに変更
'    '条件2(明細件数差異)
'    xSql = xSql & " OR S_売上伝票MF.出荷数量 <> S_仕入伝票MF.仕入数量"
    '条件3(買掛年月差異)
    xSql = xSql & " OR (SELECT CASE WHEN ISNULL(M_企業仕入先.締日, 0) = 99 THEN LEFT(S_売上伝票HF.売上日, 7) "
    xSql = xSql & "  ELSE CASE WHEN CONVERT(NUMERIC, RIGHT(S_売上伝票HF.売上日, 2)) > ISNULL(M_企業仕入先.締日,0) "
    xSql = xSql & "       THEN LEFT(CONVERT(VARCHAR, DATEADD(MONTH, 1, S_売上伝票HF.売上日), 111), 7)"
    xSql = xSql & "       ELSE LEFT(S_売上伝票HF.売上日, 7) END END)<>"
    xSql = xSql & " (SELECT CASE WHEN ISNULL(M_企業仕入先.締日, 0) = 99 THEN LEFT(S_仕入伝票HF.精算仕入日, 7) "
    xSql = xSql & "  ELSE CASE WHEN CONVERT(NUMERIC, RIGHT(S_仕入伝票HF.精算仕入日, 2)) > ISNULL(M_企業仕入先.締日,0) "
    xSql = xSql & "       THEN LEFT(CONVERT(VARCHAR, DATEADD(MONTH, 1, S_仕入伝票HF.精算仕入日), 111), 7)"
    xSql = xSql & "       ELSE LEFT(S_仕入伝票HF.精算仕入日, 7) END END)"
    xSql = xSql & " OR S_仕入伝票MF.仕入数量 is Null"
    
    xSql = xSql & " UNION "
    xSql = xSql & " SELECT S_仕入伝票HF.企業伝票番号, S_仕入伝票HF.企業CD, S_仕入伝票HF.店舗CD, S_仕入伝票HF.部門CD, S_仕入伝票HF.伝票区分, S_仕入伝票HF.支払区分, S_仕入伝票HF.発注日, "
    xSql = xSql & " S_仕入伝票HF.仕入日, IsNull(S_売上伝票HF.売上日,S_仕入伝票HF.精算仕入日), S_仕入伝票HF.仕入先CD, S_仕入伝票HF.仕入先営業所CD, CASE WHEN S_売上伝票HF.企業伝票番号 IS NULL THEN 1 ELSE 0 END, "
    xSql = xSql & " S_仕入伝票MF.行番号, S_仕入伝票MF.企業食材CD, S_仕入伝票MF.業者食材CD, IsNull(S_売上伝票MF.発注数量,S_仕入伝票MF.発注数量), IsNull(S_売上伝票MF.出荷数量,0), IsNull(S_売上伝票MF.売上単価,0), IsNull(S_売上伝票MF.売上金額,0) "
    xSql = xSql & " FROM (SELECT S_仕入伝票HF.*,TBL_買掛締F.締年月日 FROM (SELECT * FROM S_仕入伝票HF WHERE 企業CD=" & agKigyoCd & " AND 伝票区分<>2) S_仕入伝票HF"
    xSql = xSql & "       LEFT JOIN " & xShimeSql
    xSql = xSql & "       ON S_仕入伝票HF.企業CD = TBL_買掛締F.企業CD"
    xSql = xSql & "       AND S_仕入伝票HF.仕入先CD = TBL_買掛締F.仕入先CD"
    xSql = xSql & "       WHERE S_仕入伝票HF.精算仕入日>IsNull(TBL_買掛締F.締年月日,'')"
    xSql = xSql & "       AND S_仕入伝票HF.精算仕入日<'" & xSysDate & "') S_仕入伝票HF"
    xSql = xSql & "       LEFT JOIN (SELECT * FROM S_仕入伝票MF WHERE 企業CD=" & agKigyoCd & ") S_仕入伝票MF"
    xSql = xSql & "       ON S_仕入伝票HF.企業CD = S_仕入伝票MF.企業CD AND S_仕入伝票HF.企業伝票番号 = S_仕入伝票MF.企業伝票番号"
    xSql = xSql & " LEFT JOIN (SELECT * FROM S_売上伝票HF WHERE 企業CD=" & agKigyoCd & ") S_売上伝票HF"
    xSql = xSql & " ON S_仕入伝票HF.企業CD = S_売上伝票HF.企業CD"
    xSql = xSql & " AND S_仕入伝票HF.企業伝票番号 = S_売上伝票HF.企業伝票番号"
    xSql = xSql & " LEFT JOIN (SELECT * FROM S_売上伝票MF WHERE 企業CD=" & agKigyoCd & ") S_売上伝票MF"
    xSql = xSql & " ON S_仕入伝票MF.企業CD = S_売上伝票MF.企業CD"
    xSql = xSql & " AND S_仕入伝票MF.企業伝票番号 = S_売上伝票MF.企業伝票番号"
    xSql = xSql & " AND S_仕入伝票MF.行番号 = S_売上伝票MF.行番号"
    xSql = xSql & " LEFT JOIN (SELECT * FROM M_企業仕入先 WHERE 企業CD=" & agKigyoCd & ") M_企業仕入先"
    xSql = xSql & " ON S_売上伝票HF.企業CD = M_企業仕入先.企業CD"
    xSql = xSql & " AND S_売上伝票HF.仕入先CD = M_企業仕入先.仕入先CD"
    '条件(明細金額差異)
    xSql = xSql & " WHERE (S_売上伝票MF.売上金額 <> S_仕入伝票MF.仕入金額"
'マッチングを金額だけに変更
'    '条件2(明細件数差異)
'    xSql = xSql & " OR S_売上伝票MF.出荷数量 <> S_仕入伝票MF.仕入数量"
    '条件3(買掛年月差異)
    xSql = xSql & " OR (SELECT CASE WHEN ISNULL(M_企業仕入先.締日, 0) = 99 THEN LEFT(S_売上伝票HF.売上日, 7) "
    xSql = xSql & "  ELSE CASE WHEN CONVERT(NUMERIC, RIGHT(S_売上伝票HF.売上日, 2)) > ISNULL(M_企業仕入先.締日,0) "
    xSql = xSql & "       THEN LEFT(CONVERT(VARCHAR, DATEADD(MONTH, 1, S_売上伝票HF.売上日), 111), 7)"
    xSql = xSql & "       ELSE LEFT(S_売上伝票HF.売上日, 7) END END)<>"
    xSql = xSql & " (SELECT CASE WHEN ISNULL(M_企業仕入先.締日, 0) = 99 THEN LEFT(S_仕入伝票HF.精算仕入日, 7) "
    xSql = xSql & "  ELSE CASE WHEN CONVERT(NUMERIC, RIGHT(S_仕入伝票HF.精算仕入日, 2)) > ISNULL(M_企業仕入先.締日,0) "
    xSql = xSql & "       THEN LEFT(CONVERT(VARCHAR, DATEADD(MONTH, 1, S_仕入伝票HF.精算仕入日), 111), 7)"
    xSql = xSql & "       ELSE LEFT(S_仕入伝票HF.精算仕入日, 7) END END)"
    xSql = xSql & " OR S_売上伝票MF.出荷数量 is Null)"

    xSql = xSql & " ORDER BY 1, 13"
    
SQLRetry:
    
    Select Case cDaoSel2Mem(xSql, agSyoriData())
    Case SQL_SUCCESS, SQL_DATA_NONE
        'Call cEMsg("正常終了")
        dbErrDescription = "正常終了"
        'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
        Call csPutLog("Main", "差異伝票取得完了", "gnp050", CInt(agLogFlg))
'    Case SQL_DATA_NONE
        'Call cEMsg("実行データ無し")
'        dbErrDescription = "正常終了"
    Case SQL_NG
        'Call cEMsg("アンマッチデータ抽出でエラー")
        Call csPutLog("afGetData", CStr(dbErrDescription), "Err_gnp050")
'        Call asErrorLog_gnp050("afGetData", CStr(dbErrDescription))
        If xRetry < 5 Then
            xRetry = xRetry + 1
            DoEvents
            Sleep 20000
            GoTo SQLRetry
        End If
'        dbErrDescription = "アンマッチデータ抽出でエラー"
        Call asErrorSet(dbErrDescription)
        Exit Function
    End Select
    
    afGetData = True
    Exit Function

ErrorHandler:
    dbErrNumber = Err.Number
    dbErrDescription = Replace(Err.Description, "'", "")
    Call asErrorSet(dbErrDescription)
'    Call asErrorLog_gnp050("afGetData", CStr(dbErrDescription))
    Call csPutLog("afGetData", CStr(dbErrDescription), "Err_gnp050")
    On Error GoTo 0

End Function

Private Function afMakeDat() As Boolean
'************************************************************************
'*  関数名　　: Private Function afMakeDat() As Boolean
'*  版数　　　: 001
'*  機能概要　: アンマッチデータ(テキスト)を出力する
'*  引数　　　:
'*  戻り値　　: True : 成功 ,False : 異常終了
'*  備考　　　:
'*  更新履歴　: 2002/11/05 Ver 001 版数を001とする  by 不老
'************************************************************************
Dim xDenpyoNo As Long

On Error GoTo Error_Proc

    '初期化
    afMakeDat = False
    xDenpyoNo = 0           '企業伝票番号キー
    
    '作業ファイル名設定
    agTempFile = CurDir & "\tempftpunmuch.dat"
    
    'tmpファイルの消去
    If Dir(agTempFile) <> "" Then
        Kill agTempFile
    End If
    
    'ファイルオープン
    agFreefile = FreeFile
    Open agTempFile For Binary Access Write As agFreefile

    'ファイルヘッダ出力
    If afMakeFile_Head = False Then Exit Function
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afMakeDat", "ｱﾝﾏｯﾁ伝票出力", "gnp050", CInt(agLogFlg))
    
    'アンマッチデータ件数分ループ
    If dbRecCnt > 0 Then        '対象0件の場合は、ヘッダフッタのみ出力
        For agIdx = 0 To UBound(agSyoriData, 2)
            
            '伝票番号ブレーク
            If xDenpyoNo <> agSyoriData(0, agIdx) Then
            
                'アンマッチデータヘッダ出力
                If afMakeTxt_Head = False Then Exit Function
                xDenpyoNo = agSyoriData(0, agIdx)
            End If
            
            'アンマッチデータ明細出力
            If afMakeTxt_Meisai = False Then Exit Function
        
        Next agIdx  'アンマッチデータ件数分ループ
    End If
        
    'ファイルフッタ出力
    If afMakeFile_Foot = False Then Exit Function
          
    'ファイルクローズ
    Close agFreefile
    
    '戻り値(正常終了)設定
    afMakeDat = True
    
    Exit Function
    
Error_Proc:

    dbErrDescription = Replace(Err.Description, "'", "")
    Call asErrorSet(dbErrDescription)
'    Call asErrorLog_gnp050("afMakeDat", CStr(dbErrDescription))
    Call csPutLog("afMakeDat", CStr(dbErrDescription), "Err_gnp050")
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
'*  更新履歴　: 2002/11/05 Ver 001 版数を001とする  by 不老
'************************************************************************
Dim FileHead As FTP_Head
Dim xFilelength As Long

On Error GoTo Error_Proc

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afMakeFile_Head", "ﾌｧｲﾙﾍｯﾀﾞ出力", "gnp050", CInt(agLogFlg))

    afMakeFile_Head = False

    'ファイルヘッダ出力
    FileHead.Kubun = "F"
    FileHead.Syubetu = "00"
    FileHead.SyoriDate = agstrHFDate
    FileHead.Time = agstrHFTime
    FileHead.KigyoCd = Format(agKigyoCd, "00000000")
    FileHead.Kensu = "000000"
    FileHead.Bikou = Space(97) & Chr(13) & Chr(10)
    xFilelength = LOF(agFreefile)
    Put agFreefile, 1, FileHead
    agRecCnt = 0
    
    afMakeFile_Head = True
    
    Exit Function

Error_Proc:
    
    dbErrDescription = Replace(Err.Description, "'", "")
    Call asErrorSet(dbErrDescription)
'    Call asErrorLog_gnp050("afMakeFile_Head", CStr(dbErrDescription))
    Call csPutLog("afMakeFile_Head", CStr(dbErrDescription), "Err_gnp050")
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

On Error GoTo Error_Proc

    afMakeFile_Foot = False
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afMakeFile_Foot", "ﾌｧｲﾙﾌｯﾀ出力", "gnp050", CInt(agLogFlg))

    'ファイルヘッダ出力
    FileFoot.Kubun = "E"
    FileFoot.Syubetu = "00"
    FileFoot.SyoriDate = agstrHFDate
    FileFoot.Time = agstrHFTime
    FileFoot.KigyoCd = Format(agKigyoCd, "00000000")
    FileFoot.Kensu = Format(agRecCnt, "000000")
    FileFoot.Bikou = Space(97) & Chr(13) & Chr(10)
    xFilelength = LOF(agFreefile)
    Put agFreefile, xFilelength + 1, FileFoot
    
    afMakeFile_Foot = True
    
    Exit Function

Error_Proc:
    
    dbErrDescription = Replace(Err.Description, "'", "")
    Call asErrorSet(dbErrDescription)
'    Call asErrorLog_gnp050("afMakeFile_Foot", CStr(dbErrDescription))
    Call csPutLog("afMakeFile_Foot", CStr(dbErrDescription), "Err_gnp050")
    On Error GoTo 0

End Function

Private Function afMakeTxt_Head() As Boolean
'************************************************************************
'*  関数名　　: Private Function afMakeTxt_Head() As Boolean
'*  版数　　　: 001
'*  機能概要　: アンマッチデータヘッダ出力
'*  引数　　　:
'*  戻り値　　: True : 成功 ,False : 異常終了
'*  備考　　　:
'*  更新履歴　: 2002/11/05 Ver 001 版数を001とする  by 不老
'************************************************************************
Dim TxtHead As TXT_Head
Dim xFilelength As Long

On Error GoTo Error_Proc

    afMakeTxt_Head = False
        
    'アンマッチデータヘッダ出力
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

Error_Proc:
    
    dbErrDescription = Replace(Err.Description, "'", "")
    Call asErrorSet(dbErrDescription)
'    Call asErrorLog_gnp050("afMakeTxt_Head", CStr(dbErrDescription))
    Call csPutLog("afMakeTxt_Head", CStr(dbErrDescription), "Err_gnp050")
    On Error GoTo 0

End Function

Private Function afMakeTxt_Meisai() As Boolean
'************************************************************************
'*  関数名　　: Private Function afMakeTxt_Meisai() As Boolean
'*  版数　　　: 001
'*  機能概要　: アンマッチデータ明細出力
'*  引数　　　:
'*  戻り値　　: True : 成功 ,False : 異常終了
'*  備考　　　:
'*  更新履歴　: 2002/11/05 Ver 001 版数を001とする  by 不老
'*  更新履歴　: 2024/11/19 Ver 24.11.19 help-12723 連携データに空白（半角スペース）が入る by 高柳
'************************************************************************
Dim TxtMeisai As TXT_Meisai
Dim xFilelength As Long
Dim xCur As Currency
Dim xTen As Long
Dim xStr As String
Dim xSeisu As Long
Dim xSyosu As Long
Dim xTempTbl() As String
Dim xSysDate As String

On Error GoTo Error_Proc

    xSysDate = Format(Now(), "yyyy/mm/dd")
    afMakeTxt_Meisai = False
    
    'アンマッチデータ明細出力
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
    
    'VM_企業店舗食材・M_単位からデータ取得
    dbSQL = "SELECT CASE WHEN VM_企業店舗食材.新仕入先開始日<='" & xSysDate & "' THEN VM_企業店舗食材.新発注入数 ELSE VM_企業店舗食材.発注入数 END, M_単位.単位名称 "
    dbSQL = dbSQL & "FROM VM_企業店舗食材 LEFT JOIN M_単位 ON CASE WHEN VM_企業店舗食材.新仕入先開始日<='" & xSysDate & "' THEN VM_企業店舗食材.新発注単位 ELSE VM_企業店舗食材.発注単位 END = M_単位.単位CD "
    dbSQL = dbSQL & "WHERE VM_企業店舗食材.企業CD = " & agSyoriData(1, agIdx) & " AND VM_企業店舗食材.店舗CD =  " & agSyoriData(2, agIdx) & " AND VM_企業店舗食材.企業食材CD = '" & agSyoriData(13, agIdx) & "';"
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
        Else
            TxtMeisai.Tani = xTempTbl(1, 0)
        End If
    Case SQL_DATA_NONE
        'Call cEMsg("実行データ無し")
        TxtMeisai.Tanisu = "0000000000"
        TxtMeisai.Tani = "　　　　"
    Case SQL_NG
        'Call cEMsg("入数・単位でエラー")
'        dbErrDescription = "入数・単位でエラー"
        dbErrDescription = Replace(dbErrDescription, "'", "")
'        Call asErrorLog_gnp050("afMakeTxt_Meisai", CStr(dbErrDescription))
        Call csPutLog("afMakeTxt_Meisai", CStr(dbErrDescription), "Err_gnp050")
        Exit Function
    End Select
    
    xFilelength = LOF(agFreefile)
    Put agFreefile, xFilelength + 1, TxtMeisai
    agRecCnt = agRecCnt + 1
    
    afMakeTxt_Meisai = True
    
    Exit Function

Error_Proc:
    
    dbErrDescription = Replace(Err.Description, "'", "")
    Call asErrorSet(dbErrDescription)
'    Call asErrorLog_gnp050("afMakeTxt_Meisai", CStr(dbErrDescription))
    Call csPutLog("afMakeTxt_Meisai", CStr(dbErrDescription), "Err_gnp050")
    On Error GoTo 0

End Function

Private Function afRenameFile() As Boolean
'************************************************************************
'*  関数名　　: Private Function afRenameFile() As Boolean
'*  版数　　　: 001
'*  機能概要　: アンマッチデータファイルの移動と名前の変更
'*  引数　　　:
'*  戻り値　　:
'*  備考　　　:
'*  更新履歴　: 2002/11/05 Ver 001 版数を001とする  by 不老
'************************************************************************
Dim i As Integer
Dim j As Integer
Dim xTempFileNm As String

On Error GoTo Error_Proc
    
    afRenameFile = False
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afRenameFile", "ｱﾝﾏｯﾁﾃﾞｰﾀの配置", "gnp050", CInt(agLogFlg))
    
    '送信用フォルダ存在チェック
    If Dir(agSendFile, vbDirectory) = "" Then
        MkDir agSendFile
    End If

    'ファイルの移動と名前の変更
    agSendFile = agSendFile & "ftpunmuch.dat"
    If Dir(agSendFile) <> "" Then
        Kill agSendFile
    End If
    Name agTempFile As agSendFile
    
    afRenameFile = True
    
    Exit Function

Error_Proc:
    
    dbErrDescription = Replace(Err.Description, "'", "")
    Call asErrorSet(dbErrDescription)
'    Call asErrorLog_gnp050("afRenameFile", CStr(dbErrDescription))
    Call csPutLog("afRenameFile", CStr(dbErrDescription), "Err_gnp050")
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
'* 更新履歴　: 2002/11/05 Ver 001 版数を001とする  by 不老
'************************************************************************
Dim apIdx As Long
Dim apstrMail As String
Dim aplngCnt As Long
    aplngCnt = cGetArrayCount2(agstrError)
    
    Call cDaoGetData("M_ｺﾝﾄﾛｰﾙ", "ASP担当ﾒｰﾙｱﾄﾞﾚｽ", "ID=1", apstrMail)
    
    If aplngCnt <> 0 Then
        ReDim Preserve agstrLogData(6, aplngCnt + 4)
        For apIdx = 0 To UBound(agstrLogData, 2)
            agstrLogData(0, apIdx) = "GNP050"   'ﾌﾟﾛｸﾞﾗﾑID
            agstrLogData(1, apIdx) = apstrMail  'ﾒｰﾙｱﾄﾞﾚｽ
            agstrLogData(2, apIdx) = ""         'ﾌｧｲﾙ名
            agstrLogData(3, apIdx) = apIdx      '行番号
            agstrLogData(4, apIdx) = ""         '企業名
            agstrLogData(5, apIdx) = ""         '営業所名
            
            'ﾒｯｾｰｼﾞ
            Select Case apIdx
            Case 0
                agstrLogData(6, apIdx) = "～アンマッチデータ抽出(FTP)_異常終了～"   'subject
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
            agstrLogData(0, apIdx) = "GNP050"   'ﾌﾟﾛｸﾞﾗﾑID
            agstrLogData(1, apIdx) = apstrMail  'ﾒｰﾙｱﾄﾞﾚｽ
            agstrLogData(2, apIdx) = ""         'ﾌｧｲﾙ名
            agstrLogData(3, apIdx) = apIdx      '行番号
            agstrLogData(4, apIdx) = ""         '企業名
            agstrLogData(5, apIdx) = ""         '営業所名
            'ﾒｯｾｰｼﾞ
            Select Case apIdx
            Case 0
                agstrLogData(6, apIdx) = "～アンマッチデータ抽出(FTP)_結果報告～"   'subject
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


Private Sub asErrorLog_gnp050(ByVal pFunc As String, ByVal pMsg As String)
'************************************************************************
'*  関数名　　: asErrorLog_gnp050
'*  版数　　　: 001
'*  機能概要　: ログの吐きだし(Text)
'*  引数　　　: pFunc:関数名 , pMsg:ｴﾗｰﾒｯｾｰｼﾞ
'*  戻り値　　:
'*  備考　　　:
'*  更新履歴　: 2004/12/14 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xFileName As String
Dim xFreefile As Integer
Dim xFilelength As Long
Dim xMsg As String
Dim xFunc As String * 20
Dim xSysDate As String
Dim xLogPath As String
Dim xLogNm As String

    On Error GoTo Err_Proc
    xLogPath = Trim(INIGetSettingString("ERRORLOG", "PATH", CurDir & "\CONST.INI"))
   
    xFunc = pFunc
    xSysDate = Format(Now, "yyyy/mm/dd hh:nn:ss")
    
    xMsg = "発生時間：" & xSysDate & "　処理関数：" & xFunc & "エラー詳細：" & pMsg & Chr(13) & Chr(10)
    xFileName = xLogPath & "\ErrLog\Err_gnp050.log"
    
    'ﾛｸﾞ出力
    xFreefile = FreeFile
    Open xFileName For Binary Access Write As xFreefile
    xFilelength = LOF(xFreefile)
    Put xFreefile, xFilelength + 1, xMsg
    Close xFreefile
    
Exit Sub

Err_Proc:
    On Error GoTo 0 'ｴﾗｰを初期化
End Sub


