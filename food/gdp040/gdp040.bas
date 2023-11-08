Attribute VB_Name = "gdp040"
'************************************************************************
'*  プログラム名：請求金額データ抽出(gdp040)
'*  更新履歴　  : 2005/11/24 Ver 5.11.24 新規作成  by toho大森
'*  更新履歴　  : 2006/04/06 Ver 6.4.6 今月請求額、繰越算の計算部バグ修正  by 山村
'*  更新履歴　  : 2006/06/28 Ver 6.6.28 請求差額の金額の持ち方が変わった為、変更  by 山村
'*  更新履歴　  : 2023/11/07 Ver 23.11.07 V2A9-972 urikake.dat適格請求書対応（s-1297）by 山下
'************************************************************************
Option Explicit
Option Base 0

'「待ち」を入れるためのAPI
Private Declare Sub Sleep Lib "Kernel32" _
     (ByVal DWMILLISECONDS As Long)

Private agSyoriData()   As String   '処理データ
Private agMstData()     As String   '処理対象企業データ
Private agCtrlData()    As String   'M_ｺﾝﾄﾛｰﾙデータ
Private agIdx           As Long     'カウンタ
Private agComCd         As String   'APRICE:CD(INI)
Private agPath          As String   'APRICE:PATH(INI)
Private agFreefile      As Integer  'ファイル番号
Private agSendPath      As String   'パス名(送信用)
Private agInvoiceDay    As String   '適格請求書開始日
Private agTempFile      As String   'ﾌｧｲﾙ名(作業用)
Private agFileError     As String   'DATファイルエラーメッセージ
Private agRetryCnt      As Integer  'エラー時は5回までリトライ
Private agstrStartTime  As String   '起動時間
Private agstrEndTime    As String   '終了時間
Private agRetryProg     As Boolean  'プログラム再度実行フラグ
Private agRecCnt        As Long     'レコード件数
Private agHFSyoriDate   As String   'データ処理日付(ヘッダ・フッタ用)
Private agHFTime        As String   'データ処理時間(ヘッダ・フッタ用)

Private agstrSeikyuYM   As Variant  '請求対象年月
Private agstrTuitati    As String   '締年月+1日
Private agstrMatubi     As String   '締年月+末日

'ＦＴＰヘッダ構造体
Private Type FTP_Head
    Kubun       As String * 1       'レコード区分
    Syubetu     As String * 2       'データ種別
    SyoriDate   As String * 8       'データ処理日付
    Time        As String * 6       'データ処理時間
    Bikou       As String * 113     '備考
End Type

'ＦＴＰフッタ構造体
Private Type FTP_Foot
    Kubun       As String * 1       'レコード区分
    Syubetu     As String * 2       'データ種別
    SyoriDate   As String * 8       'データ処理日付
    Time        As String * 6       'データ処理時間
    Kensu       As String * 6       'レコード件数
    Bikou       As String * 107     '備考
End Type

'ＦＴＰデータ明細構造体
Private Type TXT_Meisai1
    Kubun       As String * 1       'レコード区分
    Syubetu     As String * 2       'データ種別
    SeikyuNo    As String * 11      '請求書番号
    KigyoKbn    As String * 1       '企業区分
    KigyoCd     As String * 8       '企業CD
    TenpoCd     As String * 4       '店舗CD
    KUriageFg   As String * 1       '今回売上金額符号
    KUriage     As String * 9       '今回売上金額
    KNebikiFg   As String * 1       '今回値引金額符号
    KNebiki     As String * 9       '今回値引金額
    KSeikyuFg   As String * 1       '今回請求額符号
    KSeikyu     As String * 9       '今回請求額
    KSeikyuZFg  As String * 1       '今回請求消費税額符号
    KSeikyuZ    As String * 9       '今回請求消費税額
    KZandakaFg  As String * 1       '繰越残高符号
    KZandaka    As String * 9       '繰越残高
    UrikakeYM   As String * 6       '売掛年月
    Bikou       As String * 47      '備考
End Type

Private agLogFlg As String          'ﾛｸﾞ吐出しﾌﾗｸﾞ(INIより取得)

Private Sub Main()
'************************************************************************
'* 関数名　　: Main()
'* 版数　　　: 001
'* 機能概要　: 請求金額データ抽出起動の上位関数
'* 引数　　　:
'* 戻り値　　:
'* 備考　　　:
'* 更新履歴　: 2005/11/24 Ver 001 版数を001とする  by toho大森
'************************************************************************
Dim xSql As String          'SQL文
Dim xRow As Integer         'ﾚｺｰﾄﾞ件数
Dim xIdx As Integer         'ｶｳﾝﾀ
Dim xResult As Integer      '検索結果
Dim xKigyoInfo() As String  '企業情報

On Error GoTo ErrorHandler

    'エラー時は5回までリトライ
    agRetryCnt = 0
    
    agLogFlg = Trim(INIGetSettingString("LOG", "gdp040", CurDir & "\CONST.INI"))
    If agLogFlg = "" Then agLogFlg = "0"
    
    '起動時間取得
    agstrStartTime = Format(Now, "yyyy/mm/dd hh:nn:ss")
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("Main", "処理開始", "gdp040", CInt(agLogFlg))
    
    'APRICE:CD/PATH(INI)取得
'    agComCd = Trim(INIGetSettingString("APRICE", "COMCD", CurDir & "\CONST.INI"))
'    agPath = Trim(INIGetSettingString("APRICE", "PATH", CurDir & "\CONST.INI"))

    'ﾃﾞｰﾀﾍﾞｰｽ接続
    If Not (cfConnectDatabase) Then
        Call csPutLog("cfConnectDatabase", "ﾃﾞｰﾀﾍﾞｰｽ接続ｴﾗｰ", "Err_gdp040")
        Exit Sub
    End If
    'L_メール用配列クリア
    Erase agstrLogData
    Erase agstrError
    
    agComCd = Command()
    dbErrDescription = "正常終了"   '初期化
    Call csPutLog("Main", "企業CD：" & agComCd, "gdp040", CInt(agLogFlg))

    '対象年月取得
'    agstrSeikyuYM = Format(DateAdd("m", -1, Now), "yyyy/mm")
    '◇ D_請求書履歴より締日のMAX値を取得 ◇
    If Not (cDaoGetData("D_請求書履歴", "MAX(締日)", , agstrSeikyuYM, False)) Then
        '【ｴﾗｰ】
        If dbErrNumber <> 0 Then
            Exit Sub
        End If
    End If
    agstrSeikyuYM = Format(agstrSeikyuYM, "yyyy/mm")
    
    '締年月+1日を求める
    agstrTuitati = agstrSeikyuYM + "/" + "01"
    '締年月+末日を求める
    agstrMatubi = Format(DateAdd("d", -1, DateAdd("m", 1, agstrTuitati)), "yyyy/mm/dd")
    
    '請求金額データ抽出起動
    Call gdp040_Main
    
    '終了ログ出力
    agstrEndTime = Format(Now, "yyyy/mm/dd hh:nn:ss") '終了時間取得
    Call csInsBatchLog("gdp040", agstrStartTime, agstrEndTime, "正常終了")
    Call asSetLogData(agstrStartTime, agstrEndTime)
    Call csLMailSet(agstrLogData())
    
    'データベース切断
    Call cfCloseDatabase
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("Main", "処理終了", "gdp040", CInt(agLogFlg))
    
    Exit Sub

ErrorHandler:
    
    If dbErrDescription = "正常終了" Then
        dbErrDescription = Replace(Err.Description, "'", "")
    End If
    '終了ログ出力
    agstrEndTime = Format(Now, "yyyy/mm/dd hh:nn:ss") '終了時間取得
    Call csInsBatchLog("gdp040", agstrStartTime, agstrEndTime, CStr(dbErrDescription))
    Call asSetLogData(agstrStartTime, agstrEndTime)
    Call csLMailSet(agstrLogData())
    
    'データベース切断
    Call cfCloseDatabase
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("Main", "処理終了", "gdp040", CInt(agLogFlg))
    
End Sub

Private Sub gdp040_Main()
'************************************************************************
'* 関数名　　: gdp040_Main()
'* 版数　　　: 001
'* 機能概要　: 請求金額データ抽出起動
'* 引数　　　:
'* 戻り値　　:
'* 備考　　　:
'* 更新履歴　: 2005/11/24 Ver 001 版数を001とする  by toho大森
'* 更新履歴　: 2023/11/07 Ver 002 V2A9-972 urikake.dat適格請求書対応（s-1297）by 山下
'************************************************************************
'Dim xTemp() As String         'データ格納配列

'On Error GoTo ErrorHandler

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("gdp040_Main", "ﾒｲﾝ処理 企業【" & agComCd & "】", "gdp040", CInt(agLogFlg))
    
    'データ送信パス・適格請求書開始日取得
    dbSQL = "SELECT ﾃﾞｰﾀ送信ﾌｧｲﾙﾊﾟｽ " & _
            "       ,適格請求書開始日 " & _
            "FROM M_ｺﾝﾄﾛｰﾙ WHERE ID = 1"
    If cDaoSel2Mem(dbSQL, agCtrlData()) <> SQL_SUCCESS Then Exit Sub
    cSetYenMark (agCtrlData(0, 0))
    agSendPath = agCtrlData(0, 0) & Trim(INIGetSettingString("ASPIT", "PATH", CurDir & "\CONST.INI"))
    If Right(agSendPath, 1) <> "\" Then
        agSendPath = agSendPath & "\"
    End If
    agInvoiceDay = agCtrlData(1, 0) 
    
    '請求金額データ取得
    If Not (afGetData) Then Exit Sub
    
    '一時作業ファイル出力
    If Not (afMakeDat) Then Exit Sub

    
    '請求金額データファイルの移動と名前の変更
    If Not (afRenameFile) Then Exit Sub
    
End Sub

Private Function afGetData() As Boolean
'************************************************************************
'*  関数名　　: Private Function afGetData() As Boolean
'*  版数　　　: 001
'*  機能概要　: 請求金額データ取得
'*  引数　　　:
'*  戻り値　　: True : 成功 ,False : 異常終了
'*  備考　　　:
'*  更新履歴　: 2005/11/24 Ver 001 版数を001とする  by toho大森
'************************************************************************
Dim xTempTbl()  As String
Dim xIdx        As Long
    
    afGetData = False
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afGetData", "請求金額ﾃﾞｰﾀ取得", "gdp040", CInt(agLogFlg))
        
    adoConn.CommandTimeout = 300
    
    dbRecCnt = 0

    '請求金額データの取得
    dbSQL = "SELECT  D_請求書履歴.請求書番号,D_請求書履歴.企業区分,D_請求書履歴.企業CD,D_請求書履歴.店舗CD,"
'    dbSQL = dbSQL & " CASE WHEN ISNULL(D_請求書履歴.当月請求金額,0)+ISNULL(D_請求書履歴明細.値引額,0) < 0 "
'    dbSQL = dbSQL & "      THEN '-' ELSE ' ' END AS 今回売上金額符号,"
'    dbSQL = dbSQL & " ISNULL(D_請求書履歴.当月請求金額,0)+ISNULL(D_請求書履歴明細.値引額,0) AS 今回売上金額,"
'    dbSQL = dbSQL & " CASE WHEN ISNULL(D_請求書履歴明細.値引額,0) > 0 "
'    dbSQL = dbSQL & "      THEN '-' ELSE ' ' END AS 今回値引金額符号,"
'    dbSQL = dbSQL & " ISNULL(D_請求書履歴明細.値引額,0) AS 今回値引金額,"
'    dbSQL = dbSQL & " CASE WHEN D_請求書履歴.当月請求金額 < 0 "
'    dbSQL = dbSQL & "      THEN '-' ELSE ' ' END AS 今回請求額符号,"
'    dbSQL = dbSQL & " D_請求書履歴.当月請求金額 AS 今回請求額,"
'    dbSQL = dbSQL & " CASE WHEN D_請求書履歴.当月消費税 < 0 "
'    dbSQL = dbSQL & "      THEN '-' ELSE ' ' END AS 今回請求消費税額符号,"
'    dbSQL = dbSQL & " D_請求書履歴.当月消費税 AS 今回請求消費税額,"
'    dbSQL = dbSQL & " CASE WHEN ISNULL(WD_請求書履歴.請求金額,0)+ISNULL(D_入金.入金金額,0) < 0 "
'    dbSQL = dbSQL & "      THEN '-' ELSE ' ' END AS 繰越残高符号,"
'    dbSQL = dbSQL & " ISNULL(WD_請求書履歴.請求金額,0)+ISNULL(D_入金.入金金額,0) AS 繰越残高,"

    dbSQL = dbSQL & " ISNULL(D_請求書履歴.当月請求金額,0),"
    dbSQL = dbSQL & " ISNULL(D_請求書履歴.当月消費税,0),"
    dbSQL = dbSQL & " ISNULL(D_請求書履歴明細.値引額,0),"
    dbSQL = dbSQL & " ISNULL(D_請求書履歴.前月課金差額,0),"
    dbSQL = dbSQL & " ISNULL(D_請求書履歴.前月課金税差額,0),"
    dbSQL = dbSQL & " ISNULL(WD_請求書履歴.請求金額,0),"
    dbSQL = dbSQL & " ISNULL(D_入金.入金金額,0),"
    dbSQL = dbSQL & " LEFT(D_請求書履歴.締日,4)+SUBSTRING(D_請求書履歴.締日,6,2) AS 売掛年月,"
    dbSQL = dbSQL & " ISNULL(D_請求書履歴.計算列_標準税率対象合計,0),"
    dbSQL = dbSQL & " ISNULL(D_請求書履歴.計算列_標準税率消費税,0), "
    dbSQL = dbSQL & " D_請求書履歴.締日 "

    dbSQL = dbSQL & " FROM D_請求書履歴 "

    dbSQL = dbSQL & " LEFT JOIN ("
    dbSQL = dbSQL & "   SELECT 請求書番号,SUM(請求金額) AS 値引額 "
    dbSQL = dbSQL & "   FROM D_請求書履歴明細 "
    dbSQL = dbSQL & "   WHERE 行番号= " & conNebiki
    dbSQL = dbSQL & "   GROUP BY 請求書番号 "
    dbSQL = dbSQL & " ) D_請求書履歴明細 "
    dbSQL = dbSQL & " ON  D_請求書履歴.請求書番号 = D_請求書履歴明細.請求書番号 "
    dbSQL = dbSQL & " LEFT JOIN ("
    dbSQL = dbSQL & "   SELECT 企業区分,企業CD,店舗CD,"
    dbSQL = dbSQL & "   SUM( CASE WHEN D_請求書履歴.締日 >= '" & agInvoiceDay & "' Then "
    dbSQL = dbSQL & "            計算列_標準税率対象合計 "
    dbSQL = dbSQL & "        ELSE "
    dbSQL = dbSQL & "            当月請求金額 "
    dbSQL = dbSQL & "        END ) "
    dbSQL = dbSQL & " + SUM( CASE WHEN D_請求書履歴.締日 >= '" & agInvoiceDay & "' Then "
    dbSQL = dbSQL & "            計算列_標準税率消費税 "
    dbSQL = dbSQL & "        ELSE "
    dbSQL = dbSQL & "            当月消費税 "
    dbSQL = dbSQL & "        END ) "
    dbSQL = dbSQL & " + SUM( CASE WHEN D_請求書履歴.締日 >= '" & agInvoiceDay & "' Then "
    dbSQL = dbSQL & "            0 "
    dbSQL = dbSQL & "        ELSE "
    dbSQL = dbSQL & "            前月課金差額 "
    dbSQL = dbSQL & "        END ) "
    dbSQL = dbSQL & " + SUM( CASE WHEN D_請求書履歴.締日 >= '" & agInvoiceDay & "' Then "
    dbSQL = dbSQL & "            0 "
    dbSQL = dbSQL & "        ELSE "
    dbSQL = dbSQL & "            前月課金税差額 "
    dbSQL = dbSQL & "        END ) AS 請求金額 "
    dbSQL = dbSQL & "   FROM D_請求書履歴 "
    dbSQL = dbSQL & "   WHERE LEFT(締日,7) <= '" & agstrSeikyuYM & "'"
    dbSQL = dbSQL & "   GROUP BY 企業区分,企業CD,店舗CD "
    dbSQL = dbSQL & " ) WD_請求書履歴 "
    dbSQL = dbSQL & " ON  D_請求書履歴.企業区分 = WD_請求書履歴.企業区分 "
    dbSQL = dbSQL & " AND D_請求書履歴.企業CD = WD_請求書履歴.企業CD "
    dbSQL = dbSQL & " AND D_請求書履歴.店舗CD = WD_請求書履歴.店舗CD "
    dbSQL = dbSQL & " LEFT JOIN ("
    dbSQL = dbSQL & "   SELECT 企業区分,企業CD,店舗CD,"
    dbSQL = dbSQL & "   SUM(入金金額)+SUM(値引金額)+SUM(振込手数料金額) AS 入金金額 "
    dbSQL = dbSQL & "   FROM D_入金 "
    dbSQL = dbSQL & "   WHERE 対象締年月 <= '" & agstrSeikyuYM & "'"
    dbSQL = dbSQL & "   GROUP BY 企業区分,企業CD,店舗CD "
    dbSQL = dbSQL & " ) D_入金 "
    dbSQL = dbSQL & " ON  D_請求書履歴.企業区分 = D_入金.企業区分 "
    dbSQL = dbSQL & " AND D_請求書履歴.企業CD = D_入金.企業CD "
    dbSQL = dbSQL & " AND D_請求書履歴.店舗CD = D_入金.店舗CD "
    dbSQL = dbSQL & " WHERE LEFT(D_請求書履歴.締日,7) = '" & agstrSeikyuYM & "'"
    dbSQL = dbSQL & " ORDER BY D_請求書履歴.請求書番号"

    Select Case cDaoSel2Mem(dbSQL, agSyoriData())
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case SQL_NG
        Call asErrorSet(dbErrDescription)
        Exit Function
    End Select
    
    afGetData = True
    Exit Function

ErrorHandler:
    dbErrNumber = Err.Number
    dbErrDescription = Replace(Err.Description, "'", "")
    'ﾛｸﾞ出力
    Call csPutLog("afGetData", dbErrDescription, "Err_gdp040")
    Call asErrorSet(Err.Description)
    On Error GoTo 0

End Function

Private Function afMakeDat() As Boolean
'************************************************************************
'*  関数名　　: Private Function afMakeDat() As Boolean
'*  版数　　　: 001
'*  機能概要　: 請求金額データ(テキスト)を出力する
'*  引数　　　:
'*  戻り値　　: True : 成功 ,False : 異常終了
'*  備考　　　:
'*  更新履歴　: 2005/11/24 Ver 001 版数を001とする  by toho大森
'************************************************************************
Dim xDenpyoNo As Long

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afMakeDat", "請求金額ﾃﾞｰﾀ出力　ｱﾝﾏｯﾁ件数【" & dbRecCnt & "件】", "gdp040", CInt(agLogFlg))

    '初期化
    afMakeDat = False
    
    '作業ファイル名設定
    agTempFile = CurDir & "\tempurikake.dat"
    
    'tmpファイルの消去
    If Dir(agTempFile) <> "" Then
        Kill agTempFile
    End If
    
    'ファイルオープン
    agFreefile = FreeFile
    Open agTempFile For Binary Access Write As agFreefile

    'ファイルヘッダ出力
    If afMakeFile_Head = False Then GoTo afMakeDat_Err
    
    '請求金額データ件数分ループ
    If dbRecCnt > 0 Then        '対象0件の場合は、ヘッダフッタのみ出力
        For agIdx = 0 To UBound(agSyoriData, 2)
            '請求金額データ明細出力
            If afMakeTxt_Meisai1 = False Then GoTo afMakeDat_Err
        Next agIdx  '請求金額データ件数分ループ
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
    Call csPutLog("afMakeDat", Err.Description, "Err_gdp040")
    Call asErrorSet(Err.Description)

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
'*  更新履歴　: 2005/11/24 Ver 001 版数を001とする  by toho大森
'************************************************************************
Dim FileHead As FTP_Head
Dim xFilelength As Long

On Error GoTo ErrorHandler

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afMakeFile_Head", "ﾌｧｲﾙﾍｯﾀﾞ出力", "gdp040", CInt(agLogFlg))

    '初期化
    afMakeFile_Head = False
    agHFSyoriDate = Format(Now, "yyyymmdd")
    agHFTime = Format(Now, "hhmmss")

    'ファイルヘッダ出力
    FileHead.Kubun = "F"
    FileHead.Syubetu = "00"
    FileHead.SyoriDate = agHFSyoriDate
    FileHead.Time = agHFTime
    FileHead.Bikou = Space(111) & Chr(13) & Chr(10)
    xFilelength = LOF(agFreefile)
    Put agFreefile, 1, FileHead
    agRecCnt = 0
    
    afMakeFile_Head = True
    
    Exit Function

ErrorHandler:
    
    'ﾛｸﾞ出力
    Call csPutLog("afMakeFile_Head", Err.Description, "Err_gdp040")
    Call asErrorSet(Err.Description)
    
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
'*  更新履歴　: 2005/11/24 Ver 001 版数を001とする  by toho大森
'************************************************************************
Dim FileFoot As FTP_Foot
Dim xFilelength As Long

On Error GoTo ErrorHandler

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afMakeFile_Foot", "ﾌｧｲﾙﾌｯﾀ出力", "gdp040", CInt(agLogFlg))

    afMakeFile_Foot = False

    'ファイルヘッダ出力
    FileFoot.Kubun = "E"
    FileFoot.Syubetu = "00"
    FileFoot.SyoriDate = agHFSyoriDate
    FileFoot.Time = agHFTime
    FileFoot.Kensu = Format(agRecCnt, "000000")
    FileFoot.Bikou = Space(105) & Chr(13) & Chr(10)
    xFilelength = LOF(agFreefile)
    Put agFreefile, xFilelength + 1, FileFoot
    
    afMakeFile_Foot = True
    
    Exit Function

ErrorHandler:
    
    'ﾛｸﾞ出力
    Call csPutLog("afMakeFile_Foot", Err.Description, "Err_gdp040")
    Call asErrorSet(Err.Description)
    
    On Error GoTo 0

End Function

Private Function afMakeTxt_Meisai1() As Boolean
'************************************************************************
'*  関数名　　: Private Function afMakeTxt_Meisai1() As Boolean
'*  版数　　　: 001
'*  機能概要　: 請求金額データ明細１出力
'*  引数　　　:
'*  戻り値　　: True : 成功 ,False : 異常終了
'*  備考　　　:
'*  更新履歴　: 2005/11/24 Ver 001 版数を001とする  by toho大森
'************************************************************************
Dim TxtMeisai1 As TXT_Meisai1
Dim xFilelength As Long
Dim xCur As Currency

On Error GoTo ErrorHandler

    afMakeTxt_Meisai1 = False
    
    '請求金額データ明細１出力
    TxtMeisai1.Kubun = "U"                                              'レコード区分
    TxtMeisai1.Syubetu = "01"                                           'データ種別
    TxtMeisai1.SeikyuNo = Format(agSyoriData(0, agIdx), "00000000000")  '請求書番号
    TxtMeisai1.KigyoKbn = Format(agSyoriData(1, agIdx), "0")            '企業区分
    TxtMeisai1.KigyoCd = Format(agSyoriData(2, agIdx), "00000000")      '企業CD
    TxtMeisai1.TenpoCd = Format(agSyoriData(3, agIdx), "0000")          '店舗CD
    '値引額がマイナスの場合、符号を外す
    xCur = IIf(agSyoriData(6, agIdx) < 0, Mid(agSyoriData(6, agIdx), 2), agSyoriData(6, agIdx))
''    '今回売上金額：当月請求金額＋前月課金差額－前月課金税差額＋値引額(符号なし)
''    xCur = CCur(agSyoriData(4, agIdx)) + CCur(agSyoriData(7, agIdx)) - CCur(agSyoriData(8, agIdx)) + xCur
    If (agSyoriData(14, agIdx)) >= agInvoiceDay Then
        '今回売上金額：計算列_標準税率対象合計＋値引額(符号なし)
        xCur = CCur(agSyoriData(12, agIdx)) + xCur
    Else
        '今回売上金額：当月請求金額＋前月課金差額－前月課金税差額＋値引額(符号なし)
        xCur = CCur(agSyoriData(4, agIdx)) + CCur(agSyoriData(7, agIdx)) + xCur
    End If
    TxtMeisai1.KUriageFg = IIf(xCur < 0, "-", " ")
    xCur = IIf(xCur < 0, xCur * -1, xCur)
    TxtMeisai1.KUriage = Format(xCur, "000000000")
    '今回値引金額
    xCur = CCur(agSyoriData(6, agIdx))
    TxtMeisai1.KNebikiFg = IIf(xCur < 0, "-", " ")
    xCur = IIf(xCur < 0, xCur * -1, xCur)
    TxtMeisai1.KNebiki = Format(xCur, "000000000")
    If (agSyoriData(14, agIdx)) >= agInvoiceDay Then
        '今回請求額：計算列_標準税率対象合計
        xCur = CCur(agSyoriData(12, agIdx)) 
    Else
        '今回請求額：当月請求金額＋前月課金差額－前月課金税差額
        xCur = CCur(agSyoriData(4, agIdx)) + CCur(agSyoriData(7, agIdx)) '- CCur(agSyoriData(8, agIdx))
    End If
    TxtMeisai1.KSeikyuFg = IIf(xCur < 0, "-", " ")
    xCur = IIf(xCur < 0, xCur * -1, xCur)
    TxtMeisai1.KSeikyu = Format(xCur, "000000000")
    If (agSyoriData(14, agIdx)) >= agInvoiceDay Then
        '今回請求消費税額：計算列_標準税率消費税
        xCur = CCur(agSyoriData(13, agIdx)) 
    Else
        '今回請求消費税額：当月消費税＋前月課金税差額
        xCur = CCur(agSyoriData(5, agIdx)) + CCur(agSyoriData(8, agIdx))
    End If
    TxtMeisai1.KSeikyuZFg = IIf(xCur < 0, "-", " ")
    xCur = IIf(xCur < 0, xCur * -1, xCur)
    TxtMeisai1.KSeikyuZ = Format(xCur, "000000000")
    '繰越残高：全履歴の(当月請求金額＋当月消費税＋前月課金差額)－全入金(入金金額＋値引金額＋振込手数料金額)
    xCur = CCur(agSyoriData(9, agIdx)) - CCur(agSyoriData(10, agIdx))
    TxtMeisai1.KZandakaFg = IIf(xCur < 0, "-", " ")
    xCur = IIf(xCur < 0, xCur * -1, xCur)
    TxtMeisai1.KZandaka = Format(xCur, "000000000")

    TxtMeisai1.UrikakeYM = agSyoriData(11, agIdx)
    TxtMeisai1.Bikou = Space(45) & Chr(13) & Chr(10)
    xFilelength = LOF(agFreefile)
    Put agFreefile, xFilelength + 1, TxtMeisai1
    agRecCnt = agRecCnt + 1
    
    afMakeTxt_Meisai1 = True
    
    Exit Function

ErrorHandler:
    
    'ﾛｸﾞ出力
    Call csPutLog("afMakeTxt_Meisai1", Err.Description, "Err_gdp040")
    Call asErrorSet(Err.Description)
    
    On Error GoTo 0

End Function

Private Function afRenameFile() As Boolean
'************************************************************************
'*  関数名　　: Private Function afRenameFile() As Boolean
'*  版数　　　: 001
'*  機能概要　: 請求金額データファイルの移動と名前の変更
'*  引数　　　:
'*  戻り値　　:
'*  備考　　　:
'*  更新履歴　: 2005/11/24 Ver 001 版数を001とする  by toho大森
'************************************************************************
On Error GoTo ErrorHandler
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afRenameFile", "ﾌｧｲﾙ名変更", "gdp040", CInt(agLogFlg))
    
    afRenameFile = False
    
    '送信用フォルダ存在チェック
    If Dir(agSendPath, vbDirectory) = "" Then
        MkDir agSendPath
    End If
    
    '請求金額データファイルの移動と名前の変更
    If Dir(agSendPath & "urikake.dat") <> "" Then
        Kill agSendPath & "urikake.dat"
    End If
    Name agTempFile As agSendPath & "urikake.dat"
    
    afRenameFile = True
    
    Exit Function

ErrorHandler:
    
    'ﾛｸﾞ出力
    Call csPutLog("afMakeTxt_Meisai3", Err.Description, "Err_gdp040")
    Call asErrorSet(Err.Description)
    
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
'*  更新履歴　: 2005/11/24 Ver 001 版数を001とする  by toho大森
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
'* 更新履歴　: 2005/11/24 Ver 001 版数を001とする  by toho大森
'************************************************************************
Dim apIdx As Long
Dim apstrMail As String
Dim aplngCnt As Long
    aplngCnt = cGetArrayCount2(agstrError)
    
    Call cDaoGetData("M_ｺﾝﾄﾛｰﾙ", "ASP担当ﾒｰﾙｱﾄﾞﾚｽ", "ID=1", apstrMail)
    
    If aplngCnt <> 0 Then
        ReDim Preserve agstrLogData(6, aplngCnt + 4)
        For apIdx = 0 To UBound(agstrLogData, 2)
            agstrLogData(0, apIdx) = "gdp040"   'ﾌﾟﾛｸﾞﾗﾑID
            agstrLogData(1, apIdx) = apstrMail  'ﾒｰﾙｱﾄﾞﾚｽ
            agstrLogData(2, apIdx) = ""         'ﾌｧｲﾙ名
            agstrLogData(3, apIdx) = apIdx      '行番号
            agstrLogData(4, apIdx) = ""         '企業名
            agstrLogData(5, apIdx) = ""         '営業所名
            
            'ﾒｯｾｰｼﾞ
            Select Case apIdx
            Case 0
                agstrLogData(6, apIdx) = "～請求金額データ抽出(FTP)_異常終了～"   'subject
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
            agstrLogData(0, apIdx) = "gdp040"   'ﾌﾟﾛｸﾞﾗﾑID
            agstrLogData(1, apIdx) = apstrMail  'ﾒｰﾙｱﾄﾞﾚｽ
            agstrLogData(2, apIdx) = ""         'ﾌｧｲﾙ名
            agstrLogData(3, apIdx) = apIdx      '行番号
            agstrLogData(4, apIdx) = ""         '企業名
            agstrLogData(5, apIdx) = ""         '営業所名
            'ﾒｯｾｰｼﾞ
            Select Case apIdx
            Case 0
                agstrLogData(6, apIdx) = "～請求金額データ抽出(FTP)_結果報告～"   'subject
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
'*  更新履歴　: 2005/11/24 Ver 001 版数を001とする  by toho大森
'************************************************************************

   LenMbcs = LenB(StrConv(str, vbFromUnicode))
   
End Function

