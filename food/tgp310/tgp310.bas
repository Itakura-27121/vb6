Attribute VB_Name = "tgp310"
'************************************************************************
'* ﾌﾟﾛｸﾞﾗﾑ名  : 自動振替確定(TGP310)
'* 機能概要   : G_入荷予定F→G_振替Fの自動生成
'* 更新履歴   : 2005/11/16 Ver 5.11.16 新規作成  by 山村
'*            : 2005/12/19 Ver 5.12.19 ﾋﾟｯｷﾝｸﾞ日対応  by 山村
'*            : 2007/04/10 Ver 7.4.10 ﾚｽﾎﾟﾝｽ改善対応  by 山村
'*            : 2013/09/26 Ver 13.9.26 経費・配送ﾊﾟﾀｰﾝCD・振替伝票対応  by 峰永
'*            : Rev 14.11.13 『G_出庫F』、『G_自動生産F_振替』へのキー項目追加対応 by 鈴木
'*            : Rev 15.2.23  複数納品日、複数配送パターンの場合にG_在庫Fの更新が正しく行われないバグ修正 by 鈴木
'*            : Rev 15.4.24  新在庫棚卸管理対応(新移行後の企業 かつ 在庫締め処理中以外の企業が対象)  by 土井
'*            : Rev 16.5.10  G_在庫Fの最終仕入日、最終仕入単価がの更新対象が不足する場合がある不具合を修正
'*            :              G_在庫Fの最終仕入日、最終仕入単価更新時の更新項目(ﾕｰｻﾞID,更新日付)追加
'*            :              処理終了ログを追加 by 田坂
'*            : Rev 24.5.20 V2A9-1009 発注締異常終了時のリトライ処理追加の件 by 鈴木隆士
'************************************************************************
Option Explicit
Option Base 0


Private apstrStartTime As String    '起動時間
Private apstrEndTime As String      '終了時間
Private apstrErrMsg As String       'ｴﾗｰﾒｯｾｰｼﾞ
Private apboolErrorStop As Boolean  '処理停止フラグ

Private apstrTaisyo() As String     '処理対象店舗

Private apstrDenpyo() As String      '取得伝票番号
Private apstrDenpyoKanri() As String '伝票管理
Private apstrKeihiKubun() As String  '経費区分
Private apstrMotoKamoku() As String  '元科目(変換後)
Private apstrJidoSeisan() As String  '自動生産

Private apstrPutMail() As String    'ﾒｰﾙ出力用
Private xTotalCnt As Integer        '総処理件数

Private aplngKigyoCD As Long        ''企業CD
Private aplngSakiTenpoCD As Long    ''先店舗CD(店舗CD)
Private aplngMotoTenpoCD As Long    ''元店舗CD(配送部門CD)
Private aplngSakiBumonCD As Long    ''先部門CD
Private aplngMotoBumonCD As Long    ''元部門CD

Private aplngSakiKamokuCD As Long   ''先科目CD(科目CD)
Private aplngMotoKamokuCD As Long   ''元科目CD(変換後科目)
Private aplngHaisoPatternCD As Long ''配送ﾊﾟﾀｰﾝCD

Private apstrMaxDenpyoNumber As Long  '最大伝票番号

Private apintSakiKeihiKubun As Integer '先科目経費区分
Private apintMotoKeihiKubun As Integer '先科目経費区分

Private apIntZaikoUpdateFlag As Boolean ''G_在庫更新フラグ


Private agLogFlg As String          'ﾛｸﾞ出力判定ﾌﾗｸﾞ

Private Sub Main()
'******************************************************************************
'* 関数名　　: Main()
'* 機能概要　: ﾒｲﾝ処理
'* 引数　　　: 無し
'* 備考　　　:
'* 更新履歴　: 2005/11/16 Ver 001 版数を001とする  by 山村
'*         　: 2013/09/26 Ver 13.9.26 経費・配送ﾊﾟﾀｰﾝCD・振替伝票対応  by 峰永
'*           : Rev 16.5.10  処理終了ログを追加 by 田坂
'*            : Rev 24.5.20 V2A9-1009 発注締異常終了時のリトライ処理追加の件 by 鈴木隆士
'******************************************************************************
Dim xIdx As Integer
Dim xRetryLimit As Integer
Dim xRetryWaitSecond As Integer

    '二重起動チェック処理を追加 by minenaga
    If cAppDupChk = False Then Exit Sub

    apstrStartTime = Format(Now, "yyyy/mm/dd hh:nn:ss") '起動時間取得

    ' INIﾌｧｲﾙ情報取得
    xRetryLimit = Trim(INIGetSettingString("OPEN_DB_CONNECTION_CONFIG", "RETRY_LIMIT", CurDir & "\TGP310.INI"))
    
    If xRetryLimit < 0 Then
        xRetryLimit = 3
    End If
        
    xRetryWaitSecond = Trim(INIGetSettingString("OPEN_DB_CONNECTION_CONFIG", "RETRY_WAIT_SECOND", CurDir & "\TGP310.INI"))
    
    If xRetryWaitSecond <= 0 Then
        xRetryWaitSecond = 1
    End If

    agLogFlg = Trim(INIGetSettingString("LOG", "TGP310", CurDir & "\CONST.INI"))
    If agLogFlg = "" Then agLogFlg = "0"
    
    'ﾛｸﾞ出力 (基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("Main", "処理開始", "tgp310", CInt(agLogFlg))

    'ﾒｯｾｰｼﾞ初期化
    apstrErrMsg = "正常終了"
    
    'ﾃﾞｰﾀﾍﾞｰｽ接続
    If Not (cfConnectDatabaseWithRetry(xRetryLimit, xRetryWaitSecond)) Then
        'ｴﾗｰﾛｸﾞ出力 (基本的にはﾃﾞﾊﾞｯｸﾞ用)
        Call csPutLog("cfConnectDatabase", "ﾃﾞｰﾀﾍﾞｰｽ接続ｴﾗｰ", "Err_tgp310")
        Exit Sub
    End If
    
    apboolErrorStop = False
    
    '処理対象ﾃﾞｰﾀ取得
    If afGetData Then
        '総処理件数初期化
        xTotalCnt = 0
        For xIdx = 0 To cGetArrayCount(apstrTaisyo) - 1
            ''処理停止フラグTrueのとき
             ''対象情報出力
            Call csPutLog("Main", "対象データ：【企業】" & CStr(apstrTaisyo(0, xIdx)) & _
                                             " 【CK】" & CStr(apstrTaisyo(1, xIdx)) & _
                                             " 【振替先】" & CStr(apstrTaisyo(2, xIdx)) & _
                                             " 【科目】" & CStr(apstrTaisyo(6, xIdx)) & _
                                             " 【配送Pt】" & CStr(apstrTaisyo(11, xIdx)) & _
                                             " 【振替日】" & CStr(apstrTaisyo(10, xIdx)), "tgp310", CInt(agLogFlg))
           
            ''納品日が範囲外のとき除外する
            If afGetBoolHani(CStr(apstrTaisyo(7, xIdx)), CInt(apstrTaisyo(8, xIdx)), CInt(apstrTaisyo(9, xIdx)), CStr(apstrTaisyo(10, xIdx))) Then
                        
                '登録済み最大伝票番号取得
                If afGetMaxDenpyoNumber(CLng(apstrTaisyo(0, xIdx)), apstrMaxDenpyoNumber) Then
                    '伝票番号区間適合ﾁｪｯｸ
                    If afGetInsertBool(CLng(apstrTaisyo(0, xIdx)), apstrMaxDenpyoNumber) Then
                        Call afGetFurikaeData(CLng(apstrTaisyo(0, xIdx)), CLng(apstrTaisyo(2, xIdx)), CStr(apstrTaisyo(7, xIdx)), CLng(apstrTaisyo(6, xIdx)), CLng(apstrTaisyo(4, xIdx)), _
                                                CLng(apstrTaisyo(11, xIdx)), CCur(apstrTaisyo(14, xIdx)), CCur(apstrTaisyo(15, xIdx)), CLng(apstrTaisyo(16, xIdx)), CStr(apstrTaisyo(10, xIdx)), _
                                                   CInt(apstrTaisyo(8, xIdx)), CInt(apstrTaisyo(9, xIdx)), CLng(apstrTaisyo(1, xIdx)), CInt(apstrTaisyo(12, xIdx)), CInt(apstrTaisyo(13, xIdx)), xIdx)
                    End If
                End If
            Else
                ''納品日範囲外のとき
                Call csPutLog("Main", "在庫期間範囲外", "tgp310", CInt(agLogFlg))
            End If
        Next
    End If
    
    agLogFlg = Trim(INIGetSettingString("LOG", "TGP310", CurDir & "\CONST.INI"))
    If agLogFlg = "" Then agLogFlg = "0"
    ReDim Preserve apstrPutMail(0)
    apstrPutMail(0) = "総処理件数 " & xTotalCnt & "件"
    'ﾛｸﾞ出力 (基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afGetFurikaeData", "ﾃﾞｰﾀ処理件数" & xTotalCnt & "件", "tgp310", CInt(agLogFlg))
    
    apstrEndTime = Format(Now, "yyyy/mm/dd hh:nn:ss") '終了時間取得
    Call csInsBatchLog("tgp310", apstrStartTime, apstrEndTime, apstrErrMsg)
    Call asSetLogData(apstrStartTime, apstrEndTime)
    Call csLMailSet(agstrLogData())
    
    'ﾃﾞｰﾀﾍﾞｰｽ接続解除
    Call cfCloseDatabase

    'ﾛｸﾞ出力
    Call csPutLog("Main", "処理終了", "tgp310", CInt(agLogFlg))
End Sub

Private Function afGetData() As Boolean
'********************************************************************************
'*  関数名　　: afGetData
'*  機能概要　: 処理対象店舗ﾃﾞｰﾀ取得
'*  引数　　　: なし
'*  戻り値　　: True or False
'*  備考　　　:
'*  更新履歴　: 2005/11/08 Ver 001 版数を001とする  by 山村
'*         　 : 2013/09/26 Ver 13.9.26 経費・配送ﾊﾟﾀｰﾝCD・振替伝票対応  by 峰永
'*          　: Rev 15.2.23  複数納品日、複数配送パターンの場合にG_在庫Fの更新が正しく行われないバグ修正 by 鈴木
'*          　: Rev 15.4.24 新在庫棚卸管理対応(新移行後の企業 かつ 在庫締め処理中以外の企業が対象)  by 土井
'********************************************************************************
Dim xSql As String

    'ﾛｸﾞ出力 (基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afGetData", "処理対象店舗取得", "tgp310", CInt(agLogFlg))

    afGetData = False

    '0:企業CD   --pKigyo
    '1:元店舗CD --pMotoTenpo
    '2:先店舗CD --pSakiTenpo
    '3:元部門CD
    '4:先部門CD --pSakiBumon
    '5:元科目CD
    '6:先科目CD --pSakiKamoku
    '7:締年月   --pShime
    '8:決算日   --pDay
    '9:月度フラグ  --pFlg
    '10:振替日  --pFurikaeDate
    '11:配送ﾊﾟﾀｰﾝCD  --pHaisoPattern
    '12:経費科目在庫計上区分  --pZaikoKubun
    '13:単価計算区分2 --pTankaKubun2
    '14:SUM(発注単価)  --pTanka
    '15:SUM(発注数量)  --pSuryo
    '16:SUM(発注金額)  --pKingaku
    
    xSql = ""
    xSql = xSql & "SELECT G_入荷予定F.企業CD"
    xSql = xSql & "     , G_入荷予定F.配送部門CD 振替元店舗CD"
    xSql = xSql & "     , G_入荷予定F.店舗CD 振替先店舗CD"
    xSql = xSql & "     , 0 振替元部門CD"
    xSql = xSql & "     , G_入荷予定F.部門CD 振替先部門CD"
    xSql = xSql & "     , 0 振替元科目CD"
    xSql = xSql & "     , ISNULL(G_入荷予定F.科目CD,0) 振替先科目CD"
    xSql = xSql & "     , 締年月"
    xSql = xSql & "     , 決算日"
    xSql = xSql & "     , 月度ﾌﾗｸﾞ"
    xSql = xSql & "     , G_入荷予定F.納品日 振替日"
    xSql = xSql & "     , ISNULL(G_入荷予定F.配送ﾊﾟﾀｰﾝCD, 0)"
    xSql = xSql & "     , G_入荷予定F.経費科目在庫計上区分"
    xSql = xSql & "     , G_入荷予定F.単価計算区分2"
    xSql = xSql & "     , SUM(G_入荷予定F.発注単価) 合計単価"
    xSql = xSql & "     , SUM(G_入荷予定F.発注数量) 合計数量"
    xSql = xSql & "     , SUM(G_入荷予定F.発注金額) 合計金額"
    xSql = xSql & "  FROM (SELECT TMP_入荷予定F.*"
    xSql = xSql & "             , 締年月"
    xSql = xSql & "             , 決算日"
    xSql = xSql & "             , 月度フラグ"
    xSql = xSql & "             , 経費科目在庫計上区分"
    xSql = xSql & "             , 単価計算区分2"
    xSql = xSql & "             , 自動振替確定区分"
    xSql = xSql & "          FROM G_入荷予定F TMP_入荷予定F"
    xSql = xSql & "         INNER JOIN M_在庫ｺﾝﾄﾛｰﾙ"
    xSql = xSql & "            ON TMP_入荷予定F.企業CD=M_在庫ｺﾝﾄﾛｰﾙ.企業CD"
    xSql = xSql & "         INNER JOIN M_企業"
    xSql = xSql & "            ON TMP_入荷予定F.企業CD=M_企業.企業CD"
    xSql = xSql & "         WHERE TMP_入荷予定F.振替確定ﾌﾗｸﾞ=0"
    xSql = xSql & "           AND TMP_入荷予定F.発注数量<>0"
    'xSql = xSql & "           AND TMP_入荷予定F.企業CD=54121868"
    xSql = xSql & "           AND M_在庫ｺﾝﾄﾛｰﾙ.自動振替確定区分=1"
    xSql = xSql & "           AND M_在庫ｺﾝﾄﾛｰﾙ.ﾃﾞｰﾀ移行済ﾌﾗｸﾞ=1"
    xSql = xSql & "           AND NOT EXISTS (SELECT * FROM G_在庫締管理F WHERE 企業CD=M_在庫ｺﾝﾄﾛｰﾙ.企業CD AND 処理ｽﾃｰﾀｽ=1)"
    xSql = xSql & "       ) G_入荷予定F "
    xSql = xSql & " GROUP BY"
    xSql = xSql & "       G_入荷予定F.企業CD, G_入荷予定F.店舗CD, G_入荷予定F.科目CD, 締年月, 決算日, 月度ﾌﾗｸﾞ"
    xSql = xSql & "     , G_入荷予定F.納品日, 配送部門CD, G_入荷予定F.部門CD, 配送ﾊﾟﾀｰﾝCD"
    xSql = xSql & "     , G_入荷予定F.経費科目在庫計上区分, G_入荷予定F.単価計算区分2"
    xSql = xSql & " ORDER BY"
    xSql = xSql & "        G_入荷予定F.企業CD, G_入荷予定F.店舗CD, 配送部門CD, G_入荷予定F.科目CD ASC, G_入荷予定F.部門CD, ISNULL(G_入荷予定F.配送ﾊﾟﾀｰﾝCD, 0), G_入荷予定F.納品日 DESC "
    
    Select Case cDaoSel2Mem(xSql, apstrTaisyo())
    Case SQL_NG
        Call csPutLog("afGetData", CStr(dbErrDescription), "Err_tgp310")
        Call asErrorSet(CStr(dbErrDescription))
        Exit Function
    Case SQL_DATA_NONE
        'ﾛｸﾞ出力 (基本的にはﾃﾞﾊﾞｯｸﾞ用)
        Call csPutLog("afGetData", "対象データなし", "tgp310", CInt(agLogFlg))
    Case Else
    End Select
    
    afGetData = True
    
End Function

Private Function afGetBoolHani(ByVal pShime As String, ByVal pDay As Integer, ByVal pFlg As Integer, ByVal pNohinBi As String) As Boolean
'********************************************************************************
'*  関数名　　: fGetBoolHani
'*  機能概要　: 納品日の範囲をチェックする
'*  引数　　　: 締年月,決算日,月度フラグ
'*  戻り値　　: Bool
'*  備考　　　:
'*  更新履歴　: 2013/09/26 Ver 13.9.26 追加 by 峰永
'********************************************************************************
Dim xShimeMonth As String
Dim xStaDay As String
Dim xEndDay As String
Dim xIdx As Integer

    afGetBoolHani = False
    
On Error GoTo Hani_ERR
    
    For xIdx = 1 To 2 Step 1   '1:当月, 2:翌月

        xShimeMonth = Format(DateAdd("m", xIdx, pShime & "/01"), "yyyy/mm")
        Call csGetGetudoDate(xShimeMonth, pDay, pFlg, xStaDay, xEndDay)
        
        If DateValue(xStaDay) <= DateValue(pNohinBi) And DateValue(xEndDay) >= DateValue(pNohinBi) Then
            afGetBoolHani = True
        End If
    
    Next
    
    Exit Function
    
Hani_ERR:
    Call csPutLog("afGetBoolHani", Err.Description, "Err_tgp310")
    Call asErrorSet(CStr(Err.Description))
    Exit Function

End Function

Private Function afGetKeihiKubun(ByVal pKigyo As Long, ByVal pKamoku As Long, ByRef pKeihiKubun As Integer)
'********************************************************************************
'*  関数名　　: asGetKeihiKubun
'*  機能概要　: 企業・科目CDから経費区分を取得する
'*  引数　　　: 企業CD, 科目CD
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2013/09/26 Ver 13.9.26 追加 by 峰永
'********************************************************************************
Dim xSql As String

    'ﾛｸﾞ出力 (基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afGetKeihiKubun", "経費区分の取得", "tgp310", CInt(agLogFlg))
    
    afGetKeihiKubun = False
    
On Error GoTo GetKeihiKubun_ERR
    
    '振替先
    xSql = " SELECT 経費区分 経費区分 FROM M_科目 "
    xSql = xSql & " WHERE 企業CD = " & pKigyo
    xSql = xSql & " AND 科目CD = " & pKamoku
    
    Select Case cDaoSel2Mem(xSql, apstrKeihiKubun())
    Case SQL_NG
        apboolErrorStop = True
        Call csPutLog("afGetKeihiKubun", CStr(dbErrDescription), "Err_tgp310")
        Call asErrorSet(CStr(dbErrDescription))
        Exit Function
    Case SQL_DATA_NONE
        '万一科目が取得できない場合は仕入扱いとする
        pKeihiKubun = 0
    Case Else
        pKeihiKubun = apstrKeihiKubun(0, 0)
    End Select

    afGetKeihiKubun = True
    
    Exit Function

GetKeihiKubun_ERR:
    apboolErrorStop = True
    Call csPutLog("afGetKeihiKubun", CStr(Err.Description), "Err_tgp310")
    Call asErrorSet(CStr(Err.Description))
    Exit Function

End Function


Private Function afGetMaxDenpyoNumber(ByVal pKigyo As Long, ByRef pDenpyo As Long) As Boolean
'********************************************************************************
'*  関数名　　: afGetMaxDenpyoNumber
'*  機能概要　: 登録済みの最大の伝票番号 + 1を取得する
'*  引数　　　: 企業CD, 伝票番号(ByRef)
'*  戻り値　　: 最大伝票番号 + 1
'*  備考　　　:
'*  更新履歴　: 2013/09/26 Ver 13.9.26 追加 by 峰永
'********************************************************************************
Dim xSql As String

    'ﾛｸﾞ出力 (基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afGetMaxDenpyoNumber", "登録済の最大伝票番号取得", "tgp310", CInt(agLogFlg))

    afGetMaxDenpyoNumber = False
    
On Error GoTo MaxDenpyo_ERR
    
    ''伝票番号初期化
    pDenpyo = 0
    
    ' ■■伝票番号（MAX値）取得■■
    xSql = ""
    xSql = xSql & " SELECT "
    xSql = xSql & " MAX(振替伝票番号)"
    xSql = xSql & " FROM "
    xSql = xSql & " S_振替伝票HF"
    xSql = xSql & " WHERE "
    xSql = xSql & " S_振替伝票HF.企業CD = " & pKigyo
    
    Select Case cDaoSel2Mem(xSql, apstrDenpyo())
    Case SQL_NG
        apboolErrorStop = True
        Call csPutLog("afGetMaxDenpyoNumber", CStr(dbErrDescription), "Err_tgp310")
        Call asErrorSet(CStr(dbErrDescription))
        Exit Function
    Case Else
    End Select
    
    If IsNull(apstrDenpyo(0, 0)) Or CStr(apstrDenpyo(0, 0)) = "" Then
        pDenpyo = 1
    Else
        ''最大伝票番号(+1)
        pDenpyo = CLng(apstrDenpyo(0, 0)) + 1
    End If
    
    afGetMaxDenpyoNumber = True
    
    Exit Function
    
MaxDenpyo_ERR:
    Call csPutLog("afGetMaxDenpyoNumber", CStr(Err.Description), "Err_tgp310")
    Call asErrorSet(CStr(Err.Description))
    Exit Function
    
End Function


Private Function agGetMotoKamoku(ByVal pKigyo As Long, ByVal pSakiTenpo As Long, ByVal pSakiKamoku As Long, ByVal pSakiBumon As Long, ByVal pHaisoPattern As Long, _
                                  ByVal pFurikaeDate As String, ByVal pMotoTenpo As Long) As Boolean
'********************************************************************************
'*  関数名　　: agGetMotoKamoku
'*  機能概要　: 振替元科目取得
'*  引数　　　:
'*  戻り値　　: Bool
'*  備考　　　:
'*  更新履歴　: 2013/09/26 Ver 13.9.26 追加 by 峰永
'********************************************************************************
Dim xSql As String

    agGetMotoKamoku = False
    
    aplngMotoKamokuCD = 0 ''元科目を「食品に紐づく科目」で初期化
    
On Error GoTo MotoKamoku_ERR

    xSql = " SELECT DISTINCT M_科目.科目CD 元科目CD, G_入荷予定F.企業食材CD "
    xSql = xSql & " FROM (SELECT TMP_入荷予定F.* "
    xSql = xSql & "       FROM G_入荷予定F TMP_入荷予定F"
    xSql = xSql & "   INNER JOIN M_在庫ｺﾝﾄﾛｰﾙ"
    xSql = xSql & "     ON TMP_入荷予定F.企業CD=M_在庫ｺﾝﾄﾛｰﾙ.企業CD"
    xSql = xSql & "   INNER JOIN M_企業"
    xSql = xSql & "     ON TMP_入荷予定F.企業CD=M_企業.企業CD"
    xSql = xSql & "   WHERE TMP_入荷予定F.振替確定ﾌﾗｸﾞ=0 AND TMP_入荷予定F.発注数量<>0"
    xSql = xSql & "   AND TMP_入荷予定F.企業CD=" & pKigyo
    xSql = xSql & "   AND TMP_入荷予定F.科目CD=" & pSakiKamoku
    xSql = xSql & "   AND M_在庫ｺﾝﾄﾛｰﾙ.自動振替確定区分=1"
    xSql = xSql & " ) G_入荷予定F"

    xSql = xSql & " LEFT JOIN M_企業食材 "
    xSql = xSql & " ON M_企業食材.企業CD = G_入荷予定F.企業CD "
    xSql = xSql & " AND M_企業食材.企業食材CD = G_入荷予定F.企業食材CD "
    xSql = xSql & " INNER JOIN M_大分類 "
    xSql = xSql & " ON M_企業食材.企業CD = M_大分類.企業CD "
    xSql = xSql & " AND M_企業食材.大分類CD = M_大分類.大分類CD "
    xSql = xSql & " "
    xSql = xSql & " LEFT JOIN  M_科目変換設定 M_科目変換設定_優先順1 "
    xSql = xSql & "  ON  M_企業食材.企業CD             = M_科目変換設定_優先順1.企業CD "
    xSql = xSql & " AND  M_科目変換設定_優先順1.店舗CD = G_入荷予定F.配送部門CD"
    xSql = xSql & " AND  M_科目変換設定_優先順1.部門CD = 0"
    xSql = xSql & " AND  M_企業食材.大分類CD           = M_科目変換設定_優先順1.大分類CD "
    xSql = xSql & " AND  M_企業食材.中分類CD           = M_科目変換設定_優先順1.中分類CD "
    xSql = xSql & " LEFT JOIN  M_科目変換設定 M_科目変換設定_優先順2  "
    xSql = xSql & " "
    xSql = xSql & "  ON  M_企業食材.企業CD             = M_科目変換設定_優先順2.企業CD "
    xSql = xSql & " AND  M_科目変換設定_優先順2.店舗CD = G_入荷予定F.配送部門CD"
    xSql = xSql & " AND  M_科目変換設定_優先順2.部門CD = 0"
    xSql = xSql & " AND  M_企業食材.大分類CD           = M_科目変換設定_優先順2.大分類CD "
    xSql = xSql & " AND  M_科目変換設定_優先順2.中分類CD = 0 "
    xSql = xSql & " LEFT JOIN  M_科目変換設定 M_科目変換設定_優先順3 "
    xSql = xSql & "  ON  M_企業食材.企業CD             =  M_科目変換設定_優先順3.企業CD "
    xSql = xSql & " "
    xSql = xSql & " AND  M_科目変換設定_優先順3.店舗CD = 0  "
    xSql = xSql & " AND  M_科目変換設定_優先順3.部門CD = 0"
    xSql = xSql & " AND  M_企業食材.大分類CD           = M_科目変換設定_優先順3.大分類CD "
    xSql = xSql & " AND  M_企業食材.中分類CD           = M_科目変換設定_優先順3.中分類CD "
    xSql = xSql & " "
    xSql = xSql & " LEFT JOIN  M_科目変換設定 M_科目変換設定_優先順4 "
    xSql = xSql & "  ON  M_企業食材.企業CD             = M_科目変換設定_優先順4.企業CD "
    xSql = xSql & " AND  M_科目変換設定_優先順4.店舗CD = 0 "
    xSql = xSql & " AND  M_科目変換設定_優先順4.部門CD = 0"
    xSql = xSql & " AND  M_企業食材.大分類CD           = M_科目変換設定_優先順4.大分類CD "
    xSql = xSql & " AND  M_科目変換設定_優先順4.中分類CD = 0 "
    xSql = xSql & " "
    xSql = xSql & " LEFT JOIN "
    xSql = xSql & "   M_科目 "
    xSql = xSql & "    ON M_大分類.企業CD = M_科目.企業CD "
    xSql = xSql & "   AND  ISNULL(M_科目変換設定_優先順1.変換後科目CD "
    xSql = xSql & "   ,      ISNULL(M_科目変換設定_優先順2.変換後科目CD "
    xSql = xSql & "   ,        ISNULL(M_科目変換設定_優先順3.変換後科目CD "
    xSql = xSql & "   ,          ISNULL(M_科目変換設定_優先順4.変換後科目CD "
    xSql = xSql & "   ,            ISNULL(M_大分類.科目CD, 0)"
    xSql = xSql & "              ) "
    xSql = xSql & "            ) "
    xSql = xSql & "          ) "
    xSql = xSql & "        ) = M_科目.科目CD "
    xSql = xSql & " AND M_大分類.企業CD=" & pKigyo
    xSql = xSql & " AND M_科目.企業CD=" & pKigyo
    xSql = xSql & " ORDER BY M_科目.科目CD"
    
    
    Select Case cDaoSel2Mem(xSql, apstrMotoKamoku())
    Case SQL_NG
        Call csPutLog("agGetMotoKamoku", CStr(dbErrDescription), "Err_tgp310")
        Call asErrorSet(CStr(dbErrDescription))
        Exit Function
    End Select
    
        
    agGetMotoKamoku = True
    
    Exit Function
    
MotoKamoku_ERR:
    apboolErrorStop = True
    Call csPutLog("afGetMaxDenpyoNumber", CStr(Err.Description), "Err_tgp310")
    Call asErrorSet(CStr(Err.Description))
    Exit Function

End Function

Private Function afGetInsertBool(ByVal pKigyo As Long, ByVal pDenpyo As Long) As Boolean
'********************************************************************************
'*  関数名　　: afGetInsertBool
'*  機能概要　: M_伝票管理の登録可能範囲か
'*  引数　　　: 企業CD, 最大伝票番号
'*  戻り値　　: Bool
'*  備考　　　:
'*  更新履歴　: 2013/09/26 Ver 13.9.26 追加 by 峰永
'********************************************************************************
Dim xSql As String

    afGetInsertBool = False
    
On Error GoTo UBound_ERR
    
    ' ■■存在ﾁｪｯｸ■■
    xSql = ""
    xSql = xSql & " SELECT * "
    xSql = xSql & " FROM "
    xSql = xSql & " M_伝票管理"
    xSql = xSql & " WHERE "
    xSql = xSql & " M_伝票管理.企業CD =  " & pKigyo
        
    Select Case cDaoSel2Mem(xSql, apstrDenpyoKanri())
    Case SQL_NG
        apboolErrorStop = True
        Call csPutLog("afGetInsertBool", CStr(dbErrDescription), "Err_tgp310")
        Call asErrorSet(CStr(dbErrDescription))
        Exit Function
    Case SQL_DATA_NONE
        'M_伝票管理に登録されていないときには登録を行う
        xSql = ""
        xSql = xSql & " INSERT INTO M_伝票管理 ( "
        xSql = xSql & " 企業CD "
        xSql = xSql & " ,振替伝票番号最小値 "
        xSql = xSql & " ,振替伝票番号最大値 "
        xSql = xSql & " ,ユーザID "
        xSql = xSql & " ,更新日付 "
        xSql = xSql & " ) VALUES ( "
        xSql = xSql & pKigyo
        xSql = xSql & ",0"
        xSql = xSql & ",99999999"
        xSql = xSql & ",'tgp310'"
        xSql = xSql & ",'" & apstrStartTime & "'"
        xSql = xSql & " )"
        
        adoConn.Execute xSql
    End Select
        
    ' ■■区間適合ﾁｪｯｸ■■
    xSql = ""
    xSql = xSql & " SELECT * "
    xSql = xSql & " FROM "
    xSql = xSql & " [M_伝票管理]"
    xSql = xSql & " WHERE [M_伝票管理].[企業CD] =  " & pKigyo
    xSql = xSql & " AND [M_伝票管理].[振替伝票番号最小値] <= " & pDenpyo
    xSql = xSql & " AND [M_伝票管理].[振替伝票番号最大値] >= " & pDenpyo
        
    Select Case cDaoSel2Mem(xSql, apstrDenpyoKanri())
    Case SQL_NG
        Call csPutLog("afGetInsertBool", CStr(dbErrDescription), "Err_tgp310")
        Call asErrorSet(CStr(dbErrDescription))
        Exit Function
    Case SQL_DATA_NONE
        Call csPutLog("afGetInsertBool", "伝票番号設定値外のためエラー 【" & pDenpyo & "】　対象企業：" & pKigyo, "Err_tgp310")
        Call asErrorSet("伝票番号設定値外のためエラー 【" & pDenpyo & "】　対象企業：" & pKigyo)
        Exit Function
    End Select
    
    afGetInsertBool = True
    
    Exit Function

UBound_ERR:
    apboolErrorStop = True
    Call csPutLog("afGetInsertBool", Err.Description, "Err_tgp310")
    Call asErrorSet(CStr(Err.Description))
    Exit Function
    
End Function



Private Function afActionJidoSeisan(ByVal pKigyo As Long, ByVal pSakiTenpo As Long, ByVal pShime As String, ByVal pSakiKamoku As Long, ByVal pSakiBumon As Long, ByVal pHaisoPattern As Long, _
                                  ByVal pSuryo As Currency, ByVal pFurikaeDate As String, _
                                  ByVal pDay As Integer, ByVal pFlg As Integer, ByVal pMotoTenpo As Long, ByVal pDenpyoNo As Long, ByVal pNow As String) As Boolean
'********************************************************************************
'*  関数名　　: afActionJidoSeisan
'*  機能概要　: 自動生産処理
'*  引数　　　:
'*  戻り値　　: Bool
'*  備考　　　:
'*  更新履歴  : 2013/09/26 Ver 13.9.26 経費・配送ﾊﾟﾀｰﾝCD・振替伝票対応  by 峰永
'*          　: Rev 14.11.13 『G_出庫F』、『G_自動生産F_振替』へのキー項目追加対応 by 鈴木
'********************************************************************************
Dim xSql As String
Dim xIdx As Integer

Dim xSendShime As String

    afActionJidoSeisan = False
    
On Error GoTo JidoSeisan_ERR
    
    '0:企業CD   --pKigyo
    '1:元店舗CD --pMotoTenpo
    '2:先店舗CD --pSakiTenpo
    '3:元部門CD
    '4:先部門CD --pSakiBumon
    '5:元科目CD
    '6:先科目CD --pSakiKamoku
    '7:締年月   --pShime
    '8:決算日   --pDay
    '9:月度フラグ  --pFlg
    '10:振替日  --pFurikaeDate
    '11:配送ﾊﾟﾀｰﾝCD  --pHaisoPattern
    '12:企業食材CD
    '13:振替数量
    '14:行番号
    
    xSendShime = Format(DateAdd("m", 1, pShime & "/01"), "yyyy/mm")
    
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & "  G_入荷予定F.企業CD"
    xSql = xSql & ", G_入荷予定F.配送部門CD 元店舗CD"
    xSql = xSql & ", G_入荷予定F.店舗CD 先店舗CD"
    xSql = xSql & ", 0 元部門CD"
    xSql = xSql & ", G_入荷予定F.部門CD 先部門CD"
    xSql = xSql & ", 0 元科目"
    xSql = xSql & ", G_入荷予定F.科目CD 先科目"
    xSql = xSql & ", '" & xSendShime & "' 締年月"
    xSql = xSql & ", '" & pDay & "' 決算日"
    xSql = xSql & ", " & pFlg & " 月度フラグ"
    xSql = xSql & ", G_入荷予定F.納品日 振替日"
    xSql = xSql & ", G_入荷予定F.配送ﾊﾟﾀｰﾝCD"    '--配送ﾊﾟﾀｰﾝCD
    xSql = xSql & ", G_入荷予定F.企業食材CD"
    xSql = xSql & ", " & pSuryo & " 振替数量"
    xSql = xSql & ", ROW_NUMBER() OVER(ORDER BY G_入荷予定F.企業CD, G_入荷予定F.ID) AS 行番号" '【注意】『S_振替伝票F_食材』の行番号と一致させること！
    xSql = xSql & "  FROM G_入荷予定F"
    xSql = xSql & " WHERE " & afGetSqlWhere_NyukaYotei(pKigyo, pSakiTenpo, pMotoTenpo, pSakiBumon, pSakiKamoku, pHaisoPattern, pFurikaeDate)
    
    Select Case cDaoSel2Mem(xSql, apstrJidoSeisan())
    Case SQL_NG
        apboolErrorStop = True
        Call csPutLog("afActionJidoSeisan", CStr(dbErrDescription), "Err_tgp310")
        Call asErrorSet(CStr(dbErrDescription))
        Exit Function
    Case Else
    End Select
    
'########################################################################
' 自動生産処理の追加 by峰永 ---START
'########################################################################
    
    If IsNull(apstrJidoSeisan(0, 0)) = False And CStr(apstrJidoSeisan(0, 0)) <> "" Then
        For xIdx = 0 To cGetArrayCount(apstrJidoSeisan) - 1

            If cfJidouSeisanFurikae(CLng(apstrJidoSeisan(0, xIdx)), CLng(apstrJidoSeisan(1, xIdx)), CLng(apstrJidoSeisan(3, xIdx)), CLng(apstrJidoSeisan(2, xIdx)), CLng(apstrJidoSeisan(4, xIdx)), _
                                            CStr(apstrJidoSeisan(10, xIdx)), CLng(apstrJidoSeisan(6, xIdx)), 0, CStr(apstrJidoSeisan(12, xIdx)), CCur(apstrJidoSeisan(13, xIdx)), pDenpyoNo, CInt(apstrJidoSeisan(14, xIdx)), _
                                               CStr(apstrJidoSeisan(8, xIdx)), CInt(apstrJidoSeisan(9, xIdx)), CStr(apstrJidoSeisan(7, xIdx)), "tgp310", pNow, "tgp310") = False Then
                Exit Function
            End If

        Next
    End If

'########################################################################
' 自動生産処理の追加 by峰永 ---END
'########################################################################
    
    
    afActionJidoSeisan = True
    
    Exit Function
    
JidoSeisan_ERR:
    apboolErrorStop = True
    Call csPutLog("afActionJidoSeisan", CStr(dbErrDescription), "Err_tgp310")
    Call asErrorSet(CStr(dbErrDescription))
    Exit Function


End Function

Private Function afGetFurikaeData(ByVal pKigyo As Long, ByVal pSakiTenpo As Long, ByVal pShime As String, ByVal pSakiKamoku As Long, ByVal pSakiBumon As Long, ByVal pHaisoPattern As Long, _
                                  ByVal pTanka As Currency, ByVal pSuryo As Currency, ByVal pKingaku As Long, ByVal pFurikaeDate As String, _
                                  ByVal pDay As Integer, ByVal pFlg As Integer, ByVal pMotoTenpo As Long, ByVal pZaikoKubun As Integer, ByVal pTankaKubun2 As Integer, ByVal pIdx As Long) As Boolean
'********************************************************************************
'*  関数名    : afGetFurikaeData
'*  機能概要  : 対象ﾃﾞｰﾀ処理
'*  引数      : pKigyo       :企業CD
'*            : pSakiTenpo   :先店舗CD
'*            : pShime       :締年月
'*            : pSakiKamoku  :先科目CD
'*            : pSakiBumon   :先部門CD
'*            : pHaisoPattern:配送ﾊﾟﾀｰﾝCD
'*            : pTanka       :SUM(発注単価)
'*            : pSuryo       :SUM(発注数量)
'*            : pKingaku     :SUM(発注金額)
'*            : pFurikaeDate :振替日
'*            : pDay         :決算日
'*            : pFlg         :月度フラグ
'*            : pMotoTenpo   :元店舗CD
'*            : pZaikoKubun  :経費科目在庫計上区分
'*            : pTankaKubun2 :単価計算区分2
'*            : pIdx         :処理対象データインデックス
'*  戻り値    : True:正常, False:異常
'*  備考      :
'*  更新履歴  : 2005/11/08 Ver 001 版数を001とする  by 山村
'*            : 2013/09/26 Ver 13.9.26 経費・配送ﾊﾟﾀｰﾝCD・振替伝票対応  by 峰永
'*            : Rev 14.11.13 『G_出庫F』、『G_自動生産F_振替』へのキー項目追加対応 by 鈴木
'*            : Rev 16.5.10  G_在庫Fの最終仕入日、最終仕入単価がの更新対象が不足する場合がある不具合を修正
'*            :              G_在庫Fの最終仕入日、最終仕入単価更新時の更新項目(ﾕｰｻﾞID,更新日付)追加 By 田坂
'********************************************************************************

Dim xSql As String
Dim xShimeMonth As String
Dim xStaDay As String
Dim xEndDay As String
Dim xIdx As Integer
Dim yIdy As Integer
Dim xCnt As Integer
Dim xErrMsg As String

On Error GoTo Err_Proc

    afGetFurikaeData = False
    
    apIntZaikoUpdateFlag = True    ''初期化
    
    '企業・科目CDから経費区分を取得する
    If afGetKeihiKubun(pKigyo, pSakiKamoku, apintSakiKeihiKubun) = False Then Exit Function
    
     'ﾛｸﾞ出力 (基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afGetFurikaeData", "伝票登録 企業【" & pKigyo & "】 店舗【" & pSakiTenpo & "】伝票番号【" & apstrMaxDenpyoNumber & "】", "tgp310", CInt(agLogFlg))
    
    If pIdx <> 0 Then
        ''企業CD,先店舗CD,先科目CD,元店舗CD,先部門CD,配送ﾊﾟﾀｰﾝCD
        If aplngKigyoCD = pKigyo And aplngSakiTenpoCD = pSakiTenpo And _
            aplngSakiKamokuCD = pSakiKamoku And aplngMotoTenpoCD = pMotoTenpo And _
            aplngSakiBumonCD = pSakiBumon And aplngHaisoPatternCD = pHaisoPattern Then
            
            'MsgBox ("在庫更新フラグFalse")
            apIntZaikoUpdateFlag = False
        Else
            'MsgBox ("在庫更新フラグTrue")
            '１つでも異なればTrue
            apIntZaikoUpdateFlag = True
        End If
    End If

    
    adoConn.BeginTrans
    
    
    'S_振替伝票HF
    xSql = ""
    xSql = xSql & "INSERT INTO S_振替伝票HF ("
    xSql = xSql & "  企業CD"
    xSql = xSql & ", 振替伝票番号"
    xSql = xSql & ", 振替日"
    xSql = xSql & ", 備考"
    xSql = xSql & ", 振替元科目CD"
    xSql = xSql & ", 振替元店舗CD"
    xSql = xSql & ", 振替元部門CD"
    xSql = xSql & ", 振替先科目CD"
    xSql = xSql & ", 振替先店舗CD"
    xSql = xSql & ", 振替先部門CD"
    xSql = xSql & ", 入力方法"
    xSql = xSql & ", 振替金額"
    xSql = xSql & ", ﾕｰｻﾞID"
    xSql = xSql & ", 更新日付"
    xSql = xSql & ") "
    xSql = xSql & "VALUES"
    xSql = xSql & "( "
    xSql = xSql & pKigyo                                   '-- 企業CD
    xSql = xSql & ", " & apstrMaxDenpyoNumber               '-- 伝票番号
    xSql = xSql & ", '" & pFurikaeDate & "'"                '-- 振替日
    xSql = xSql & ", ''"                                    '-- 備考
    xSql = xSql & ", 0"                                     '-- ＊振替元科目CD(変換しないもの)
    xSql = xSql & ", " & pMotoTenpo                         '-- 振替元店舗CD
    xSql = xSql & ", 0"                                     '-- 振替元部門CD
    xSql = xSql & ", " & pSakiKamoku                        '-- 振替先科目CD
    xSql = xSql & ", " & pSakiTenpo                         '-- 振替先店舗CD
    xSql = xSql & ", " & pSakiBumon                         '-- 振替先部門CD
    xSql = xSql & ", 1"                                     '-- 入力方法
    xSql = xSql & ", " & pKingaku                          '-- 振替金額
    xSql = xSql & ", 'tgp310'"                              '-- ユーザーID
    xSql = xSql & ", '" & apstrStartTime & "'"              '-- 更新日付
    xSql = xSql & ")"
    
    adoConn.Execute xSql
    
    'S_振替伝票MF_食材
    xSql = ""
    xSql = xSql & "INSERT INTO S_振替伝票MF_食材 ("
    xSql = xSql & "  S_振替伝票MF_食材.企業CD"
    xSql = xSql & ", S_振替伝票MF_食材.振替伝票番号"
    xSql = xSql & ", S_振替伝票MF_食材.行番号"
    xSql = xSql & ", S_振替伝票MF_食材.企業食材CD"
    xSql = xSql & ", S_振替伝票MF_食材.振替数量"
    xSql = xSql & ", S_振替伝票MF_食材.振替単価"
    xSql = xSql & ", S_振替伝票MF_食材.振替金額"
    xSql = xSql & ", S_振替伝票MF_食材.摘要"
    xSql = xSql & ", S_振替伝票MF_食材.ﾕｰｻﾞID"
    xSql = xSql & ", S_振替伝票MF_食材.更新日付"
    xSql = xSql & ") "
    xSql = xSql & "SELECT"
    xSql = xSql & "  G_入荷予定F.企業CD"
    xSql = xSql & ", " & apstrMaxDenpyoNumber    '---振替伝票番号
    xSql = xSql & ", ROW_NUMBER() OVER(ORDER BY G_入荷予定F.企業CD, G_入荷予定F.ID) AS 行番号"    '---行番号
    xSql = xSql & ", G_入荷予定F.企業食材CD"
    xSql = xSql & ", G_入荷予定F.発注数量 振替数量"
    xSql = xSql & ", G_入荷予定F.発注単価 振替単価"
    xSql = xSql & ", G_入荷予定F.発注金額 振替金額"
    xSql = xSql & ", ''"                         '---摘要
    xSql = xSql & ", 'tgp310'"
    xSql = xSql & ", '" & apstrStartTime & "'"
    xSql = xSql & "  FROM G_入荷予定F"
    xSql = xSql & " WHERE " & afGetSqlWhere_NyukaYotei(pKigyo, pSakiTenpo, pMotoTenpo, pSakiBumon, pSakiKamoku, pHaisoPattern, pFurikaeDate)
    
    adoConn.Execute xSql
    
    
    'G_振替F作成
    xSql = "INSERT INTO G_振替F ("
    xSql = xSql & "  企業CD"
    xSql = xSql & ", 振替元店舗CD"
    xSql = xSql & ", 振替元部門CD"
    xSql = xSql & ", 振替先店舗CD"
    xSql = xSql & ", 振替先部門CD"
    xSql = xSql & ", 振替日"
    xSql = xSql & ", 納品日"
    xSql = xSql & ", ﾋﾟｯｷﾝｸﾞ日"
    xSql = xSql & ", 科目CD"
    xSql = xSql & ", 振替区分"
    xSql = xSql & ", 企業食材CD"
    xSql = xSql & ", 確定日時"
    xSql = xSql & ", 伝票発行区分"
    xSql = xSql & ", 伝票発行日付"
    xSql = xSql & ", 発注日"
    xSql = xSql & ", 発注数量"
    xSql = xSql & ", 振替数量"
    xSql = xSql & ", 振替金額"
    xSql = xSql & ", 振替単価"
    xSql = xSql & ", 配送ﾊﾟﾀｰﾝCD"
    xSql = xSql & ", 振替伝票番号"
    xSql = xSql & ", 行番号"
    xSql = xSql & ", 枝番号"
    xSql = xSql & ", ﾕｰｻﾞID"
    xSql = xSql & ", 更新日付"
    xSql = xSql & ") "
    xSql = xSql & " SELECT"
    xSql = xSql & "  G_入荷予定F.企業CD"
    xSql = xSql & ", G_入荷予定F.配送部門CD 元店舗CD"
    xSql = xSql & ", 0 元部門CD"
    xSql = xSql & ", G_入荷予定F.店舗CD 先店舗CD"
    xSql = xSql & ", G_入荷予定F.部門CD 先部門CD"
    xSql = xSql & ", G_入荷予定F.納品日"
    xSql = xSql & ", G_入荷予定F.納品日"
    xSql = xSql & ", G_入荷予定F.ﾋﾟｯｷﾝｸﾞ日"
    xSql = xSql & ", G_入荷予定F.科目CD"
    ''振替区分
    xSql = xSql & ", CASE WHEN TMP_振替元店舗.店舗区分 = 2"
    xSql = xSql & "       THEN 0 "
    xSql = xSql & "       ELSE CASE WHEN TMP_振替先店舗.店舗区分 = 2"
    xSql = xSql & "                 THEN 0"
    xSql = xSql & "                 ELSE 1"
    xSql = xSql & "             END "
    xSql = xSql & "   END "
    xSql = xSql & ", G_入荷予定F.企業食材CD"
    xSql = xSql & ", '" & apstrStartTime & "'"
    xSql = xSql & ", G_入荷予定F.伝票発行区分"
    xSql = xSql & ", G_入荷予定F.伝票発行日付"
    xSql = xSql & ", G_入荷予定F.発注日"
    xSql = xSql & ", G_入荷予定F.発注ﾛｯﾄ数"
    xSql = xSql & ", G_入荷予定F.発注数量"
    xSql = xSql & ", G_入荷予定F.発注金額"
    xSql = xSql & ", G_入荷予定F.発注単価"
    xSql = xSql & ", G_入荷予定F.配送ﾊﾟﾀｰﾝCD"    '--配送ﾊﾟﾀｰﾝCD
    xSql = xSql & ", " & apstrMaxDenpyoNumber    '--振替伝票番号
    xSql = xSql & ", ROW_NUMBER() OVER(ORDER BY G_入荷予定F.企業CD, G_入荷予定F.ID)"
    xSql = xSql & ", 0"
    xSql = xSql & ", 'tgp310'"
    xSql = xSql & ", '" & apstrStartTime & "'"
    xSql = xSql & "  FROM G_入荷予定F"
    ''振替区分取得
    xSql = xSql & "  LEFT JOIN M_店舗 TMP_振替元店舗 "
    xSql = xSql & "    ON TMP_振替元店舗.企業CD = G_入荷予定F.企業CD "
    xSql = xSql & "   AND TMP_振替元店舗.店舗CD = G_入荷予定F.配送部門CD "
    xSql = xSql & "  LEFT JOIN M_店舗 TMP_振替先店舗 "
    xSql = xSql & "    ON TMP_振替先店舗.企業CD = G_入荷予定F.企業CD "
    xSql = xSql & "   AND TMP_振替先店舗.店舗CD = G_入荷予定F.店舗CD "
    xSql = xSql & " WHERE " & afGetSqlWhere_NyukaYotei(pKigyo, pSakiTenpo, pMotoTenpo, pSakiBumon, pSakiKamoku, pHaisoPattern, pFurikaeDate)
    
    adoConn.Execute xSql
    
    '#####################################################################
    ' apIntZaikoUpdateFlag(G_在庫更新フラグ)=Trueのときのみ更新  --START
    '#####################################################################
        
    If apIntZaikoUpdateFlag = True Then
        
        For xIdx = 1 To 2 Step 1   '1:当月, 2:翌月
        
            xShimeMonth = Format(DateAdd("m", xIdx, pShime & "/01"), "yyyy/mm")
            Call csGetGetudoDate(xShimeMonth, pDay, pFlg, xStaDay, xEndDay)
            
            'G_在庫F(振替先)
            xSql = ""
            xSql = xSql & "UPDATE G_在庫F SET"
            xSql = xSql & "  現在庫数 = 現在庫数+IsNull(TMP_棚卸後入荷予定F.振替数量,0)"
            xSql = xSql & ", 現在庫金額 = 現在庫金額+IsNull(TMP_棚卸後入荷予定F.振替金額,0)"
            xSql = xSql & ", 現移動平均単価 = CASE WHEN (現在庫数+IsNull(TMP_棚卸後入荷予定F.振替数量,0)) = 0"
            xSql = xSql & "                        THEN 0"
            xSql = xSql & "                        ELSE ((現在庫金額+IsNull(TMP_棚卸後入荷予定F.振替金額,0))/(現在庫数+IsNull(TMP_棚卸後入荷予定F.振替数量,0)))"
            xSql = xSql & "                    END "
            If xIdx = 1 Then
                xSql = xSql & ", 当月本部移動入庫数   = 当月本部移動入庫数+TMP_入荷予定F.振替数量"
                xSql = xSql & ", 当月本部移動入庫金額 = 当月本部移動入庫金額+TMP_入荷予定F.振替金額"
                xSql = xSql & ", 当月棚卸出庫数       = 当月棚卸出庫数+(TMP_入荷予定F.振替数量-IsNull(TMP_棚卸後入荷予定F.振替数量,0))"
                xSql = xSql & ", 当月棚卸出庫金額     = 当月棚卸出庫金額+(TMP_入荷予定F.振替金額-IsNull(TMP_棚卸後入荷予定F.振替金額,0))"
            Else
                xSql = xSql & ", 翌月本部移動入庫数   = 翌月本部移動入庫数+TMP_入荷予定F.振替数量"
                xSql = xSql & ", 翌月本部移動入庫金額 = 翌月本部移動入庫金額+TMP_入荷予定F.振替金額"
                xSql = xSql & ", 当月棚卸出庫数       = 当月棚卸出庫数+(TMP_入荷予定F.振替数量-IsNull(TMP_棚卸後入荷予定F.振替数量,0))"
                xSql = xSql & ", 当月棚卸出庫金額     = 当月棚卸出庫金額+(TMP_入荷予定F.振替金額-IsNull(TMP_棚卸後入荷予定F.振替金額,0))"
            End If
            xSql = xSql & ", ﾕｰｻﾞID = 'tgp310'"
            xSql = xSql & ", 更新日付 = '" & apstrStartTime & "'"
            xSql = xSql & "  FROM G_在庫F"
            xSql = xSql & " INNER JOIN "
            xSql = xSql & "       (SELECT 企業CD, 店舗CD, 部門CD, 企業食材CD, SUM(発注数量) 振替数量, SUM(発注金額) 振替金額, AVG(発注単価) 振替単価"
            xSql = xSql & "          FROM G_入荷予定F"
            xSql = xSql & "         WHERE " & afGetSqlWhere_NyukaYotei_ForZaiko(pKigyo, pSakiTenpo, pMotoTenpo, pSakiBumon, pSakiKamoku, pHaisoPattern, xStaDay, xEndDay)
            xSql = xSql & "         GROUP BY"
            xSql = xSql & "               企業CD, 店舗CD, 部門CD, 企業食材CD"
            xSql = xSql & "       ) TMP_入荷予定F"
            xSql = xSql & "    ON G_在庫F.企業CD = TMP_入荷予定F.企業CD"
            xSql = xSql & "   AND G_在庫F.店舗CD = TMP_入荷予定F.店舗CD"
            xSql = xSql & "   AND G_在庫F.部門CD = TMP_入荷予定F.部門CD"
            xSql = xSql & "   AND G_在庫F.企業食材CD = TMP_入荷予定F.企業食材CD"
            xSql = xSql & "  LEFT JOIN"
            xSql = xSql & "       (SELECT WK_入荷予定.企業CD, WK_入荷予定.店舗CD, WK_入荷予定.部門CD, WK_入荷予定.企業食材CD, SUM(発注数量) 振替数量, SUM(発注金額) 振替金額, AVG(発注単価) 振替単価"
            xSql = xSql & "          FROM (SELECT *"
            xSql = xSql & "                  FROM G_入荷予定F"
            xSql = xSql & "                 WHERE " & afGetSqlWhere_NyukaYotei_ForZaiko(pKigyo, pSakiTenpo, pMotoTenpo, pSakiBumon, pSakiKamoku, pHaisoPattern, xStaDay, xEndDay)
            xSql = xSql & "               ) WK_入荷予定"
            xSql = xSql & "          LEFT JOIN"
            xSql = xSql & "               (SELECT 企業CD,店舗CD,部門CD,企業食材CD,MAX(年月日) 最終棚卸日"
            xSql = xSql & "                  FROM G_棚卸F"
            xSql = xSql & "                 WHERE 企業CD=" & pKigyo
            xSql = xSql & "                   AND 店舗CD=" & pSakiTenpo
            xSql = xSql & "                 GROUP BY 企業CD,店舗CD,部門CD,企業食材CD"
            xSql = xSql & "               ) TMP_最終棚卸"
            xSql = xSql & "            ON WK_入荷予定.企業CD=TMP_最終棚卸.企業CD"
            xSql = xSql & "           AND WK_入荷予定.店舗CD=TMP_最終棚卸.店舗CD"
            xSql = xSql & "           AND WK_入荷予定.部門CD=TMP_最終棚卸.部門CD"
            xSql = xSql & "           AND WK_入荷予定.企業食材CD=TMP_最終棚卸.企業食材CD"
            xSql = xSql & "         WHERE WK_入荷予定.納品日>IsNull(TMP_最終棚卸.最終棚卸日,'')"
            xSql = xSql & "         GROUP BY"
            xSql = xSql & "               WK_入荷予定.企業CD,WK_入荷予定.店舗CD,WK_入荷予定.部門CD,WK_入荷予定.企業食材CD"
            xSql = xSql & "       ) TMP_棚卸後入荷予定F"
            xSql = xSql & "    ON G_在庫F.企業CD=TMP_棚卸後入荷予定F.企業CD"
            xSql = xSql & "   AND G_在庫F.店舗CD=TMP_棚卸後入荷予定F.店舗CD"
            xSql = xSql & "   AND G_在庫F.部門CD=TMP_棚卸後入荷予定F.部門CD"
            xSql = xSql & "   AND G_在庫F.企業食材CD=TMP_棚卸後入荷予定F.企業食材CD"
             
            ' 経費科目在庫計上区分 = 0(計上しない)、かつ科目の経費区分 = 1(経費科目)の場合、在庫更新を行わない
            If Not (CInt(pZaikoKubun) = 0 And CInt(apintSakiKeihiKubun) = 1) Then
                adoConn.Execute xSql
            End If
            
            xSql = ""
            xSql = xSql & "INSERT INTO G_在庫F ("
            xSql = xSql & "  企業CD"
            xSql = xSql & ", 店舗CD"
            xSql = xSql & ", 部門CD"
            xSql = xSql & ", 年月"
            xSql = xSql & ", 企業食材CD"
            xSql = xSql & ", 現在庫数"
            xSql = xSql & ", 現在庫金額"
            xSql = xSql & ", 現移動平均単価"
            If xIdx = 1 Then
               '##############################################
                xSql = xSql & ", 当月末最終仕入日"
                xSql = xSql & ", 翌月末最終仕入日"
                xSql = xSql & ", 翌月末最終仕入単価"
                xSql = xSql & ", 翌月末本部最終仕入単価"
               '##############################################
                xSql = xSql & ", 当月本部移動入庫数"
                xSql = xSql & ", 当月本部移動入庫金額"
                xSql = xSql & ", 当月末最終仕入単価"
                xSql = xSql & ", 当月末本部最終仕入単価"
            Else
                '##############################################
                xSql = xSql & ", 翌月末最終仕入日"
                xSql = xSql & ", 当月末最終仕入単価"
                xSql = xSql & ", 当月末本部最終仕入単価"
                '##############################################
                xSql = xSql & ", 翌月本部移動入庫数"
                xSql = xSql & ", 翌月本部移動入庫金額"
                xSql = xSql & ", 翌月末最終仕入単価"
                xSql = xSql & ", 翌月末本部最終仕入単価"
            End If
            xSql = xSql & ", ﾕｰｻﾞID"
            xSql = xSql & ", 更新日付"
            xSql = xSql & ") "
            xSql = xSql & "SELECT"
            xSql = xSql & "  TMP_入荷予定F.企業CD"
            xSql = xSql & ", TMP_入荷予定F.店舗CD"
            xSql = xSql & ", TMP_入荷予定F.部門CD"
            xSql = xSql & ", '" & Format(DateAdd("m", 1, pShime & "/01"), "yyyy/mm") & "'"
            xSql = xSql & ", TMP_入荷予定F.企業食材CD"
            ''経費のときのみ値をINSERTする
            If Not (CInt(pZaikoKubun) = 0 And CInt(apintSakiKeihiKubun) = 1) Then
               xSql = xSql & ", TMP_入荷予定F.振替数量"
               xSql = xSql & ", TMP_入荷予定F.振替金額"
               xSql = xSql & ", CASE WHEN TMP_入荷予定F.振替数量 = 0"
               xSql = xSql & "       THEN 0"
               xSql = xSql & "       ELSE (TMP_入荷予定F.振替金額/TMP_入荷予定F.振替数量)"
               xSql = xSql & "   END "
            Else
               xSql = xSql & ", 0"
               xSql = xSql & ", 0"
               xSql = xSql & ", 0"
            End If
            '##############################################
            If xIdx = 1 Then
               xSql = xSql & ", TMP_入荷予定F.振替日"   '---当月末最終仕入日
               xSql = xSql & ", TMP_入荷予定F.振替日"   '---翌月末最終仕入日
            Else
               xSql = xSql & ", TMP_入荷予定F.振替日"   '---翌月末最終仕入日
            End If
            xSql = xSql & ", TMP_入荷予定F.振替単価"
            xSql = xSql & ", TMP_入荷予定F.振替単価"
            '##############################################
            
            '##経費条件の追加
            If Not (CInt(pZaikoKubun) = 0 And CInt(apintSakiKeihiKubun) = 1) Then
               xSql = xSql & ", TMP_入荷予定F.振替数量"
               xSql = xSql & ", TMP_入荷予定F.振替金額"
            Else
               xSql = xSql & ", 0"
               xSql = xSql & ", 0"
            End If
            
            xSql = xSql & ", TMP_入荷予定F.振替単価"
            xSql = xSql & ", TMP_入荷予定F.振替単価"
            xSql = xSql & ", 'tgp310'"
            xSql = xSql & ", '" & apstrStartTime & "'"
            xSql = xSql & "  FROM (SELECT 企業CD, 店舗CD, 部門CD, 企業食材CD, MAX(納品日) 振替日, SUM(発注数量) 振替数量, SUM(発注金額) 振替金額, AVG(発注単価) 振替単価"
            xSql = xSql & "          FROM G_入荷予定F"
            xSql = xSql & "         WHERE " & afGetSqlWhere_NyukaYotei_ForZaiko(pKigyo, pSakiTenpo, pMotoTenpo, pSakiBumon, pSakiKamoku, pHaisoPattern, xStaDay, xEndDay)
            xSql = xSql & "         GROUP BY"
            xSql = xSql & "               企業CD, 店舗CD, 部門CD, 企業食材CD"
            xSql = xSql & "       ) TMP_入荷予定F"
            xSql = xSql & "  LEFT JOIN"
            xSql = xSql & "       G_在庫F"
            xSql = xSql & "    ON TMP_入荷予定F.企業CD=G_在庫F.企業CD"
            xSql = xSql & "   AND TMP_入荷予定F.店舗CD=G_在庫F.店舗CD"
            xSql = xSql & "   AND TMP_入荷予定F.部門CD=G_在庫F.部門CD"
            xSql = xSql & "   AND TMP_入荷予定F.企業食材CD=G_在庫F.企業食材CD"
            xSql = xSql & " WHERE G_在庫F.企業CD Is Null"
            
            adoConn.Execute xSql
            
            ''元科目(変換後)取得
            If agGetMotoKamoku(pKigyo, pSakiTenpo, pSakiKamoku, pSakiBumon, pHaisoPattern, pFurikaeDate, pMotoTenpo) = False Then
                Exit Function
            End If
               
            ''(変換後)元科目・企業食材CD
            If Not IsNull(apstrMotoKamoku) Then
                For yIdy = 0 To cGetArrayCount(apstrMotoKamoku) - 1
                
                    If afGetKeihiKubun(pKigyo, apstrMotoKamoku(0, yIdy), apintMotoKeihiKubun) = False Then
                        ''経費区分が取れないとき
                        apboolErrorStop = True ''処理停止フラグ
                        Call csPutLog("afGetKeihiKubun", "振替元科目CDの取得に失敗しました", "Err_tgp310")
                        Exit Function
                    End If
                    
                    'G_在庫F(振替元)
                    xSql = ""
                    xSql = xSql & "UPDATE G_在庫F SET"
                    xSql = xSql & "  現在庫数 = 現在庫数-IsNull(TMP_棚卸後入荷予定F.振替数量,0)"
                    xSql = xSql & ", 現在庫金額 = 現在庫金額-IsNull(TMP_棚卸後入荷予定F.振替金額,0)"
                    xSql = xSql & ", 現移動平均単価 = CASE WHEN (現在庫数-IsNull(TMP_棚卸後入荷予定F.振替数量,0)) = 0"
                    xSql = xSql & "                        THEN 0"
                    xSql = xSql & "                        ELSE ((現在庫金額-IsNull(TMP_棚卸後入荷予定F.振替金額,0))/(現在庫数-IsNull(TMP_棚卸後入荷予定F.振替数量,0)))"
                    xSql = xSql & "                    END "
                    If xIdx = 1 Then
                        xSql = xSql & ", 当月移動出庫数 = 当月移動出庫数+TMP_入荷予定F.振替数量"
                        xSql = xSql & ", 当月移動出庫金額 = 当月移動出庫金額+TMP_入荷予定F.振替金額"
                        xSql = xSql & ", 当月棚卸出庫数 = 当月棚卸出庫数-(TMP_入荷予定F.振替数量-IsNull(TMP_棚卸後入荷予定F.振替数量,0))"
                        xSql = xSql & ", 当月棚卸出庫金額 = 当月棚卸出庫金額-(TMP_入荷予定F.振替金額-IsNull(TMP_棚卸後入荷予定F.振替金額,0))"
                    Else
                        xSql = xSql & ", 翌月移動出庫数 = 翌月移動出庫数+TMP_入荷予定F.振替数量"
                        xSql = xSql & ", 翌月移動出庫金額 = 翌月移動出庫金額+TMP_入荷予定F.振替金額"
                        xSql = xSql & ", 当月棚卸出庫数 = 当月棚卸出庫数-(TMP_入荷予定F.振替数量-IsNull(TMP_棚卸後入荷予定F.振替数量,0))"
                        xSql = xSql & ", 当月棚卸出庫金額 = 当月棚卸出庫金額-(TMP_入荷予定F.振替金額-IsNull(TMP_棚卸後入荷予定F.振替金額,0))"
                    End If
                    xSql = xSql & ", ﾕｰｻﾞID='tgp310'"
                    xSql = xSql & ", 更新日付='" & apstrStartTime & "'"
                    xSql = xSql & "  FROM G_在庫F"
                    xSql = xSql & " INNER JOIN "
                    xSql = xSql & "       (SELECT 企業CD,配送部門CD,0 部門CD,企業食材CD,SUM(発注数量) 振替数量,SUM(発注金額) 振替金額,AVG(発注単価) 振替単価"
                    xSql = xSql & "          FROM G_入荷予定F"
                    xSql = xSql & "         WHERE " & afGetSqlWhere_NyukaYotei_ForZaiko(pKigyo, pSakiTenpo, pMotoTenpo, pSakiBumon, pSakiKamoku, pHaisoPattern, xStaDay, xEndDay)
                    xSql = xSql & "           AND G_入荷予定F.企業食材CD = '" & apstrMotoKamoku(1, yIdy) & "'"
                    xSql = xSql & "         GROUP BY 企業CD,配送部門CD,企業食材CD"
                    xSql = xSql & "       ) TMP_入荷予定F"
                    xSql = xSql & "    ON G_在庫F.企業CD=TMP_入荷予定F.企業CD"
                    xSql = xSql & "   AND G_在庫F.店舗CD=TMP_入荷予定F.配送部門CD"
                    xSql = xSql & "   AND G_在庫F.部門CD=TMP_入荷予定F.部門CD"
                    xSql = xSql & "   AND G_在庫F.企業食材CD=TMP_入荷予定F.企業食材CD"
                    xSql = xSql & "  LEFT JOIN"
                    xSql = xSql & "       (SELECT WK_入荷予定.企業CD,配送部門CD,0 部門CD,WK_入荷予定.企業食材CD,SUM(発注数量) 振替数量,SUM(発注金額) 振替金額,AVG(発注単価) 振替単価"
                    xSql = xSql & "          FROM (SELECT *"
                    xSql = xSql & "                  FROM G_入荷予定F"
                    xSql = xSql & "                 WHERE " & afGetSqlWhere_NyukaYotei_ForZaiko(pKigyo, pSakiTenpo, pMotoTenpo, pSakiBumon, pSakiKamoku, pHaisoPattern, xStaDay, xEndDay)
                    xSql = xSql & "                   AND 企業食材CD='" & apstrMotoKamoku(1, yIdy) & "'"
                    xSql = xSql & "               ) WK_入荷予定"
                    xSql = xSql & "          LEFT JOIN"
                    xSql = xSql & "               (SELECT 企業CD,店舗CD,部門CD,企業食材CD,MAX(年月日) 最終棚卸日"
                    xSql = xSql & "                  FROM G_棚卸F"
                    xSql = xSql & "                 WHERE 企業CD=" & pKigyo
                    xSql = xSql & "                   AND 店舗CD=" & pMotoTenpo
                    xSql = xSql & "                 GROUP BY 企業CD,店舗CD,部門CD,企業食材CD"
                    xSql = xSql & "               ) TMP_最終棚卸"
                    xSql = xSql & "            ON WK_入荷予定.企業CD=TMP_最終棚卸.企業CD"
                    xSql = xSql & "           AND WK_入荷予定.配送部門CD=TMP_最終棚卸.店舗CD"
                    xSql = xSql & "           AND WK_入荷予定.企業食材CD=TMP_最終棚卸.企業食材CD"
                    xSql = xSql & "         WHERE WK_入荷予定.納品日>IsNull(TMP_最終棚卸.最終棚卸日,'')"
                    xSql = xSql & "         GROUP BY WK_入荷予定.企業CD,配送部門CD,WK_入荷予定.企業食材CD"
                    xSql = xSql & "       ) TMP_棚卸後入荷予定F"
                    xSql = xSql & "    ON G_在庫F.企業CD=TMP_棚卸後入荷予定F.企業CD"
                    xSql = xSql & "   AND G_在庫F.店舗CD=TMP_棚卸後入荷予定F.配送部門CD"
                    xSql = xSql & "   AND G_在庫F.部門CD=TMP_棚卸後入荷予定F.部門CD"
                    xSql = xSql & "   AND G_在庫F.企業食材CD=TMP_棚卸後入荷予定F.企業食材CD"
                    
                    ' 経費科目在庫計上区分 = 0(計上しない)、かつ科目の経費区分 = 1(経費科目)の場合、在庫更新を行わない
                    If Not (CInt(pZaikoKubun) = 0 And CInt(apintMotoKeihiKubun) = 1) Then
                        adoConn.Execute xSql
                    End If
                    
                    xSql = ""
                    xSql = xSql & "INSERT INTO G_在庫F ("
                    xSql = xSql & "  企業CD"
                    xSql = xSql & ", 店舗CD"
                    xSql = xSql & ", 部門CD"
                    xSql = xSql & ", 年月"
                    xSql = xSql & ", 企業食材CD"
                    xSql = xSql & ", 現在庫数"
                    xSql = xSql & ", 現在庫金額"
                    xSql = xSql & ", 現移動平均単価"
                    If xIdx = 1 Then
                       '##############################################
                        xSql = xSql & ", 翌月末最終仕入単価"
                        xSql = xSql & ", 翌月末本部最終仕入単価"
                       '##############################################
                        xSql = xSql & ", 当月移動出庫数"
                        xSql = xSql & ", 当月移動出庫金額"
                        xSql = xSql & ", 当月末最終仕入単価"
                        xSql = xSql & ", 当月末本部最終仕入単価"
                    Else
                        '##############################################
                        xSql = xSql & ", 当月末最終仕入単価"
                        xSql = xSql & ", 当月末本部最終仕入単価"
                        '##############################################
                        xSql = xSql & ", 翌月移動出庫数"
                        xSql = xSql & ", 翌月移動出庫金額"
                        xSql = xSql & ", 翌月末最終仕入単価"
                        xSql = xSql & ", 翌月末本部最終仕入単価"
                    End If
                    xSql = xSql & ", ﾕｰｻﾞID"
                    xSql = xSql & ", 更新日付"
                    xSql = xSql & ") "
                    xSql = xSql & "SELECT"
                    xSql = xSql & "  TMP_入荷予定F.企業CD"
                    xSql = xSql & ", TMP_入荷予定F.配送部門CD"
                    xSql = xSql & ", TMP_入荷予定F.部門CD"
                    xSql = xSql & ", '" & Format(DateAdd("m", 1, pShime & "/01"), "yyyy/mm") & "'"
                    xSql = xSql & ", TMP_入荷予定F.企業食材CD"
                    ''経費のときのみ値をINSERTする
                    If Not (CInt(pZaikoKubun) = 0 And CInt(apintMotoKeihiKubun) = 1) Then
                       xSql = xSql & ", -TMP_入荷予定F.振替数量"
                       xSql = xSql & ", -TMP_入荷予定F.振替金額"
                       xSql = xSql & ", case TMP_入荷予定F.振替数量 when 0 then 0"
                       xSql = xSql & "   else (TMP_入荷予定F.振替金額/TMP_入荷予定F.振替数量) end "
                    Else
                       xSql = xSql & ", 0"
                       xSql = xSql & ", 0"
                       xSql = xSql & ", 0"
                    End If
                    '##############################################
                    xSql = xSql & ", MIN_振替単価.振替単価"
                    xSql = xSql & ", MIN_振替単価.振替単価"
                    '##############################################
                    '##経費条件の追加
                    If Not (CInt(pZaikoKubun) = 0 And CInt(apintMotoKeihiKubun) = 1) Then
                       xSql = xSql & ", TMP_入荷予定F.振替数量"
                       xSql = xSql & ", TMP_入荷予定F.振替金額"
                    Else
                       xSql = xSql & ", 0"
                       xSql = xSql & ", 0"
                    End If
                    xSql = xSql & ", MIN_振替単価.振替単価"
                    xSql = xSql & ", MIN_振替単価.振替単価"
                    xSql = xSql & ", 'tgp310'"
                    xSql = xSql & ", '" & apstrStartTime & "'"
                    xSql = xSql & "  FROM (SELECT 企業CD,配送部門CD,0 部門CD,企業食材CD, MAX(納品日) 振替日,SUM(発注数量) 振替数量,SUM(発注金額) 振替金額,AVG(発注単価) 振替単価"
                    xSql = xSql & "          FROM G_入荷予定F"
                    xSql = xSql & "         WHERE " & afGetSqlWhere_NyukaYotei_ForZaiko(pKigyo, pSakiTenpo, pMotoTenpo, pSakiBumon, pSakiKamoku, pHaisoPattern, xStaDay, xEndDay)
                    xSql = xSql & "           AND 企業食材CD='" & apstrMotoKamoku(1, yIdy) & "'"
                    xSql = xSql & "         GROUP BY 企業CD,配送部門CD,企業食材CD"
                    xSql = xSql & "       ) TMP_入荷予定F"
                    xSql = xSql & "  LEFT JOIN"
                    xSql = xSql & "       G_在庫F"
                    xSql = xSql & "    ON TMP_入荷予定F.企業CD=G_在庫F.企業CD"
                    xSql = xSql & "   AND TMP_入荷予定F.配送部門CD=G_在庫F.店舗CD"
                    xSql = xSql & "   AND TMP_入荷予定F.部門CD=G_在庫F.部門CD"
                    xSql = xSql & "   AND TMP_入荷予定F.企業食材CD=G_在庫F.企業食材CD"
                    xSql = xSql & "  LEFT JOIN"
                    xSql = xSql & "       (SELECT 企業CD, 店舗CD, 配送部門CD, 0 部門CD, 科目CD, 企業食材CD, 配送ﾊﾟﾀｰﾝCD, 納品日 振替日, MAX(発注単価) 振替単価 "
                    xSql = xSql & "          FROM G_入荷予定F "
                    xSql = xSql & "         WHERE " & afGetSqlWhere_NyukaYotei_ForZaiko(pKigyo, pSakiTenpo, pMotoTenpo, pSakiBumon, pSakiKamoku, pHaisoPattern, xStaDay, xEndDay)
                    xSql = xSql & "           AND 企業食材CD='" & apstrMotoKamoku(1, yIdy) & "'"
                    xSql = xSql & "           AND 納品日 = (SELECT MIN(納品日) 振替日"
                    xSql = xSql & "                           FROM G_入荷予定F"
                    xSql = xSql & "                          WHERE " & afGetSqlWhere_NyukaYotei_ForZaiko(pKigyo, pSakiTenpo, pMotoTenpo, pSakiBumon, pSakiKamoku, pHaisoPattern, xStaDay, xEndDay)
                    xSql = xSql & "                            AND 企業食材CD='" & apstrMotoKamoku(1, yIdy) & "'"
                    xSql = xSql & "                          GROUP BY 企業CD,配送部門CD,企業食材CD"
                    xSql = xSql & "                        )"
                    xSql = xSql & "         GROUP BY 企業CD, 店舗CD, 配送部門CD, 科目CD, 企業食材CD, 配送ﾊﾟﾀｰﾝCD, 納品日"
                    xSql = xSql & "       ) MIN_振替単価"
                    xSql = xSql & "    ON MIN_振替単価.企業CD=TMP_入荷予定F.企業CD"
                    xSql = xSql & "   AND MIN_振替単価.配送部門CD=TMP_入荷予定F.配送部門CD"
                    xSql = xSql & "   AND MIN_振替単価.部門CD=TMP_入荷予定F.部門CD"
                    xSql = xSql & "   AND MIN_振替単価.企業食材CD=TMP_入荷予定F.企業食材CD"
                    xSql = xSql & " WHERE G_在庫F.企業CD Is Null"
                    
                    adoConn.Execute xSql
                
                Next    ''(変換後)元科目・企業食材CD
            End If  ''(変換後)元科目・企業食材CD
        
        Next
    End If
        
    '#####################################################################
    ' apIntZaikoUpdateFlag(G_在庫更新フラグ)=Trueのときのみ更新  --END
    '#####################################################################
    
    
'########################################################################
' 単価計算区分２による単価・仕入日更新処理 by峰永 ---START
'########################################################################
    For xIdx = 1 To 2 Step 1   '1:当月, 2:翌月
    
        xShimeMonth = Format(DateAdd("m", xIdx, pShime & "/01"), "yyyy/mm")
        Call csGetGetudoDate(xShimeMonth, pDay, pFlg, xStaDay, xEndDay)

        If xStaDay <= pFurikaeDate And pFurikaeDate <= xEndDay Then
            '振替日が月度の範囲内の場合のみ更新処理を行う
            If pTankaKubun2 = 0 Then
                '部門単位
                'MsgBox ("部門単位")
                ''振替先のみ更新
                xSql = ""
                xSql = xSql & "UPDATE G_在庫F SET "
                If xIdx = 1 Then
                    xSql = xSql & "  当月末最終仕入日 = case when (当月末最終仕入日 <= TMP_振替F.仕入日 OR ISNULL(当月末最終仕入日,'0') = '0') then TMP_振替F.仕入日 else 当月末最終仕入日 end"
                    xSql = xSql & ", 当月末本部最終仕入単価 = case when (当月末最終仕入日 <= TMP_振替F.仕入日 OR ISNULL(当月末最終仕入日,'0') = '0') then TMP_振替F.単価 else 当月末本部最終仕入単価 end"
                    xSql = xSql & ", 当月末最終仕入単価 = case when (当月末最終仕入日 <= TMP_振替F.仕入日 OR ISNULL(当月末最終仕入日,'0') = '0') then TMP_振替F.単価 else 当月末最終仕入単価 end"
                    
                    xSql = xSql & ", 翌月末最終仕入日 = case when (翌月末最終仕入日 <= TMP_振替F.仕入日 OR ISNULL(翌月末最終仕入日,'0') = '0') then TMP_振替F.仕入日 else 翌月末最終仕入日 end"
                    xSql = xSql & ", 翌月末本部最終仕入単価 = case when (翌月末最終仕入日 <= TMP_振替F.仕入日 OR ISNULL(翌月末最終仕入日,'0') = '0') then TMP_振替F.単価 else 翌月末本部最終仕入単価 end"
                    xSql = xSql & ", 翌月末最終仕入単価 = case when (翌月末最終仕入日 <= TMP_振替F.仕入日 OR ISNULL(翌月末最終仕入日,'0') = '0') then TMP_振替F.単価 else 翌月末最終仕入単価 end"
                Else
                    xSql = xSql & "  翌月末最終仕入日 = case when (翌月末最終仕入日 <= TMP_振替F.仕入日 OR ISNULL(翌月末最終仕入日,'0') = '0') then TMP_振替F.仕入日 else 翌月末最終仕入日 end"
                    xSql = xSql & ", 翌月末本部最終仕入単価 = case when (翌月末最終仕入日 <= TMP_振替F.仕入日 OR ISNULL(翌月末最終仕入日,'0') = '0') then TMP_振替F.単価 else 翌月末本部最終仕入単価 end"
                    xSql = xSql & ", 翌月末最終仕入単価 = case when (翌月末最終仕入日 <= TMP_振替F.仕入日 OR ISNULL(翌月末最終仕入日,'0') = '0') then TMP_振替F.単価 else 翌月末最終仕入単価 end"
                End If
                xSql = xSql & ", ﾕｰｻﾞID = 'tgp310'"
                xSql = xSql & ", 更新日付 = '" & apstrStartTime & "'"
                xSql = xSql & "  FROM G_在庫F"
                xSql = xSql & " INNER JOIN "
                xSql = xSql & "       (SELECT 企業CD,振替先店舗CD,振替先部門CD, 企業食材CD,振替日 仕入日,MAX(振替単価) 単価"
                xSql = xSql & "          FROM G_振替F "
                xSql = xSql & "         WHERE 企業CD=" & pKigyo
                xSql = xSql & "           AND 振替先店舗CD=" & pSakiTenpo
                xSql = xSql & "           AND 振替先部門CD=" & pSakiBumon
                xSql = xSql & "           AND 振替日 = '" & pFurikaeDate & "'"
                xSql = xSql & "           AND 企業食材CD IN"
                xSql = xSql & "                 (SELECT 企業食材CD"
                xSql = xSql & "                    FROM G_振替F "
                xSql = xSql & "                   WHERE G_振替F.企業CD=" & pKigyo
                xSql = xSql & "                     AND G_振替F.振替先店舗CD=" & pSakiTenpo
                xSql = xSql & "                     AND G_振替F.振替先部門CD=" & pSakiBumon
                xSql = xSql & "                     AND G_振替F.振替伝票番号=" & apstrMaxDenpyoNumber
                xSql = xSql & "                   GROUP BY G_振替F.企業食材CD"
                xSql = xSql & "                 )"
                xSql = xSql & "         GROUP BY 企業CD,振替先店舗CD,振替先部門CD,企業食材CD,振替日"
                xSql = xSql & "       ) TMP_振替F"
                xSql = xSql & "    ON G_在庫F.企業CD=TMP_振替F.企業CD"
                xSql = xSql & "   AND G_在庫F.企業食材CD=TMP_振替F.企業食材CD"
                xSql = xSql & "   AND G_在庫F.店舗CD=TMP_振替F.振替先店舗CD"
                xSql = xSql & "   AND G_在庫F.部門CD=TMP_振替F.振替先部門CD"
                
                adoConn.Execute xSql
                
            ElseIf pTankaKubun2 = 1 Then
                '店舗単位(部門に関わらない)
                'MsgBox ("店舗単位")
                ''振替先のみ更新
                xSql = ""
                xSql = xSql & "UPDATE G_在庫F SET "
                If xIdx = 1 Then
                    xSql = xSql & "  当月末最終仕入日 = case when (当月末最終仕入日 <= TMP_振替F.仕入日 OR ISNULL(当月末最終仕入日,'0') = '0') then TMP_振替F.仕入日 else 当月末最終仕入日 end"
                    xSql = xSql & ", 当月末本部最終仕入単価 = case when (当月末最終仕入日 <= TMP_振替F.仕入日 OR ISNULL(当月末最終仕入日,'0') = '0') then TMP_振替F.単価 else 当月末本部最終仕入単価 end"
                    xSql = xSql & ", 当月末最終仕入単価 = case when (当月末最終仕入日 <= TMP_振替F.仕入日 OR ISNULL(当月末最終仕入日,'0') = '0') then TMP_振替F.単価 else 当月末最終仕入単価 end"
                    xSql = xSql & ", 翌月末最終仕入日 = case when (翌月末最終仕入日 <= TMP_振替F.仕入日 OR ISNULL(翌月末最終仕入日,'0') = '0') then TMP_振替F.仕入日 else 翌月末最終仕入日 end"
                    xSql = xSql & ", 翌月末本部最終仕入単価 = case when (翌月末最終仕入日 <= TMP_振替F.仕入日 OR ISNULL(翌月末最終仕入日,'0') = '0') then TMP_振替F.単価 else 翌月末本部最終仕入単価 end"
                    xSql = xSql & ", 翌月末最終仕入単価 = case when (翌月末最終仕入日 <= TMP_振替F.仕入日 OR ISNULL(翌月末最終仕入日,'0') = '0') then TMP_振替F.単価 else 翌月末最終仕入単価 end"
                Else
                    xSql = xSql & "  翌月末最終仕入日 = case when (翌月末最終仕入日 <= TMP_振替F.仕入日 OR ISNULL(翌月末最終仕入日,'0') = '0') then TMP_振替F.仕入日 else 翌月末最終仕入日 end"
                    xSql = xSql & ", 翌月末本部最終仕入単価 = case when (翌月末最終仕入日 <= TMP_振替F.仕入日 OR ISNULL(翌月末最終仕入日,'0') = '0') then TMP_振替F.単価 else 翌月末本部最終仕入単価 end"
                    xSql = xSql & ", 翌月末最終仕入単価 = case when (翌月末最終仕入日 <= TMP_振替F.仕入日 OR ISNULL(翌月末最終仕入日,'0') = '0') then TMP_振替F.単価 else 翌月末最終仕入単価 end"
                End If
                xSql = xSql & ", ﾕｰｻﾞID = 'tgp310'"
                xSql = xSql & ", 更新日付 = '" & apstrStartTime & "'"
                xSql = xSql & "  FROM G_在庫F "
                xSql = xSql & " INNER JOIN "
                xSql = xSql & "       (SELECT 企業CD,振替先店舗CD,企業食材CD,振替日 仕入日,MAX(振替単価) 単価"
                xSql = xSql & "          FROM G_振替F "
                xSql = xSql & "         WHERE 企業CD = " & pKigyo
                xSql = xSql & "           AND 振替先店舗CD=" & pSakiTenpo
                xSql = xSql & "           AND 振替日 = '" & pFurikaeDate & "'"
                xSql = xSql & "           AND 企業食材CD IN"
                xSql = xSql & "                 (SELECT DISTINCT 企業食材CD"
                xSql = xSql & "                    FROM G_振替F "
                xSql = xSql & "                   WHERE G_振替F.企業CD=" & pKigyo
                xSql = xSql & "                     AND G_振替F.振替先店舗CD=" & pSakiTenpo
                xSql = xSql & "                     AND G_振替F.振替伝票番号=" & apstrMaxDenpyoNumber
                xSql = xSql & "                   GROUP BY G_振替F.企業食材CD"
                xSql = xSql & "                 )"
                xSql = xSql & "         GROUP BY 企業CD,振替先店舗CD,企業食材CD,振替日"
                xSql = xSql & "       ) TMP_振替F"
                xSql = xSql & "    ON G_在庫F.企業CD=TMP_振替F.企業CD"
                xSql = xSql & "   AND G_在庫F.企業食材CD=TMP_振替F.企業食材CD"
                xSql = xSql & "   AND G_在庫F.店舗CD=TMP_振替F.振替先店舗CD"
                
                adoConn.Execute xSql
            
            End If
        End If
    Next
    
'########################################################################
' 単価計算区分２による単価・仕入日更新処理 by峰永 ---END
'########################################################################



'########################################################################
' 自動生産処理 by峰永 ---START
'########################################################################

    If afActionJidoSeisan(pKigyo, pSakiTenpo, pShime, pSakiKamoku, pSakiBumon, pHaisoPattern, _
                             pSuryo, pFurikaeDate, pDay, pFlg, pMotoTenpo, apstrMaxDenpyoNumber, apstrStartTime) = False Then
        adoConn.RollbackTrans
        Call csPutLog("afGetFurikaeData", "自動生産処理でエラーが発生しました", "Err_tgp310")
        Exit Function
    End If
    
'########################################################################
' 自動生産処理 by峰永 ---STOP
'########################################################################
    
    'G_入荷予定F更新
    xSql = ""
    xSql = xSql & "UPDATE G_入荷予定F SET"
    xSql = xSql & "  振替ID=G_振替F.ID"
    xSql = xSql & ", 振替確定ﾌﾗｸﾞ=1"
    xSql = xSql & ", 振替確定日時=G_振替F.確定日時"
    xSql = xSql & ", ﾕｰｻﾞID = 'tgp310'"
    xSql = xSql & ", 更新日付 = '" & apstrStartTime & "'"
    xSql = xSql & "  FROM G_入荷予定F"
    xSql = xSql & " INNER JOIN G_振替F"
    xSql = xSql & "    ON G_入荷予定F.企業CD=G_振替F.企業CD"
    xSql = xSql & "   AND G_入荷予定F.店舗CD=G_振替F.振替先店舗CD"
    xSql = xSql & "   AND G_入荷予定F.部門CD=G_振替F.振替先部門CD"
    xSql = xSql & "   AND G_入荷予定F.科目CD=G_振替F.科目CD"
    xSql = xSql & "   AND G_入荷予定F.納品日=G_振替F.納品日"
    xSql = xSql & "   AND G_入荷予定F.発注日=G_振替F.発注日"
    xSql = xSql & "   AND G_入荷予定F.企業食材CD=G_振替F.企業食材CD"
    xSql = xSql & " WHERE " & afGetSqlWhere_NyukaYotei(pKigyo, pSakiTenpo, pMotoTenpo, pSakiBumon, pSakiKamoku, pHaisoPattern, pFurikaeDate)

    xCnt = 0
    adoConn.Execute xSql, xCnt
    xTotalCnt = xTotalCnt + xCnt

    adoConn.CommitTrans
    
    
    '######################################################
    ' 更新データ(次回比較用)
    '######################################################
    aplngKigyoCD = pKigyo               ''企業CD
    aplngSakiTenpoCD = pSakiTenpo       ''先店舗CD
    aplngMotoTenpoCD = pMotoTenpo       ''先店舗CD
    aplngSakiKamokuCD = pSakiKamoku     ''先科目CD
    aplngSakiBumonCD = pSakiBumon       ''先部門CD
    aplngHaisoPatternCD = pHaisoPattern ''配送ﾊﾟﾀｰﾝCD
    '######################################################
    
    afGetFurikaeData = True
    
Exit Function

Err_Proc:
    xErrMsg = "企業CD【" & pKigyo & "】,店舗CD【" & pSakiTenpo & "】 エラー：" & Err.Description
    adoConn.RollbackTrans
    Call csPutLog("afGetFurikaeData", xErrMsg, "Err_tgp310")
    Call csPutLog("afGetFurikaeData", "【SQL】" & xSql, "Err_tgp310")
    Call asErrorSet(xErrMsg)
    On Error GoTo 0
End Function


Private Sub asErrorSet(pMsg As String)
'********************************************************************************
'*  関数名　　: asErrorSet
'*  版数　　　: 001
'*  機能概要　: ｴﾗｰﾒｯｾｰｼﾞｾｯﾄ
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2005/11/08 Ver 001 版数を001とする  by 山村
'********************************************************************************
Dim xIdx As Long

    xIdx = cGetArrayCount2(agstrError)
    ReDim Preserve agstrError(xIdx)
    apstrErrMsg = Replace(pMsg, "'", "")
    agstrError(xIdx) = apstrErrMsg
    
End Sub

Private Sub asSetLogData(apstrST As String, apstrET As String)
'************************************************************************
'* 関数名　　: asSetLogData()
'* 版数　　　: 001
'* 機能概要　: ﾒｰﾙﾃﾞｰﾀ作成
'* 引数　　　:
'* 戻り値　　:
'* 備考　　　:
'* 更新履歴　: 2001/06/19 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apIdx As Long
Dim apstrMail As String
Dim aplngCnt As Long

    'ﾛｸﾞ出力 (基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("asSetLogData", "ﾒｰﾙﾃﾞｰﾀ作成", "tgp310", CInt(agLogFlg))

    aplngCnt = cGetArrayCount2(agstrError)
    
    Call cDaoGetData("M_ｺﾝﾄﾛｰﾙ", "ASP担当ﾒｰﾙｱﾄﾞﾚｽ", "ID=1", apstrMail)
    
    If aplngCnt <> 0 Then
        ReDim Preserve agstrLogData(6, aplngCnt + 4)
        For apIdx = 0 To UBound(agstrLogData, 2)
            agstrLogData(0, apIdx) = "tgp310"   'ﾌﾟﾛｸﾞﾗﾑID
            agstrLogData(1, apIdx) = apstrMail  'ﾒｰﾙｱﾄﾞﾚｽ
            agstrLogData(2, apIdx) = ""         'ﾌｧｲﾙ名
            agstrLogData(3, apIdx) = apIdx      '行番号
            agstrLogData(4, apIdx) = ""         '企業名
            agstrLogData(5, apIdx) = ""         '営業所名
            
            'ﾒｯｾｰｼﾞ
            Select Case apIdx
            Case 0
                agstrLogData(6, apIdx) = "～自動振替確定_異常終了～"   'subject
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
            agstrLogData(0, apIdx) = "tgp310"   'ﾌﾟﾛｸﾞﾗﾑID
            agstrLogData(1, apIdx) = apstrMail  'ﾒｰﾙｱﾄﾞﾚｽ
            agstrLogData(2, apIdx) = ""         'ﾌｧｲﾙ名
            agstrLogData(3, apIdx) = apIdx      '行番号
            agstrLogData(4, apIdx) = ""         '企業名
            agstrLogData(5, apIdx) = ""         '営業所名
            'ﾒｯｾｰｼﾞ
            Select Case apIdx
            Case 0
                agstrLogData(6, apIdx) = "～自動振替確定_結果報告～"   'subject
            Case 1
                agstrLogData(6, apIdx) = "正常終了"
            Case 2
                agstrLogData(6, apIdx) = "処理開始時間：" & apstrST
            Case 3
                agstrLogData(6, apIdx) = "処理終了時間：" & apstrET
            End Select
        Next
        
        For apIdx = 0 To cGetArrayCount2(apstrPutMail) - 1
            ReDim Preserve agstrLogData(6, 4 + apIdx)
            agstrLogData(0, apIdx + 4) = "tgp310" 'ﾌﾟﾛｸﾞﾗﾑID
            agstrLogData(1, apIdx + 4) = apstrMail 'ﾒｰﾙｱﾄﾞﾚｽ
            agstrLogData(2, apIdx + 4) = ""       'ﾌｧｲﾙ名
            agstrLogData(3, apIdx + 4) = apIdx + 4 '行番号
            agstrLogData(4, apIdx + 4) = ""       '企業名
            agstrLogData(5, apIdx + 4) = ""       '営業所名
            agstrLogData(6, apIdx + 4) = apstrPutMail(apIdx)
        Next
        
        agstrLogData(3, 3 + apIdx) = 99999     '行番号
        
    End If
    
End Sub


Private Function afGetSqlWhere_NyukaYotei(ByVal pKigyo As Long, ByVal pSakiTenpo As Long, ByVal pMotoTenpo As Long, ByVal pSakiBumon As Long, ByVal pSakiKamoku As Long, ByVal pHaisoPattern As Long, ByVal pFurikaeDate As String) As String
'********************************************************************************
'*  関数名　　: afGetSqlWhere_NyukaYotei
'*  機能概要　: 『G_入荷予定F』抽出の共通WHERE句を生成
'*  引数　　　:
'*  戻り値　　: SQL文
'*  備考　　　:
'*  更新履歴　: Rev 14.11.13 新規作成 by 鈴木
'********************************************************************************
    Dim xSql As String

    xSql = ""
    xSql = xSql & " G_入荷予定F.企業CD=" & pKigyo
    xSql = xSql & " AND G_入荷予定F.店舗CD=" & pSakiTenpo
    xSql = xSql & " AND G_入荷予定F.配送部門CD=" & pMotoTenpo
    xSql = xSql & " AND G_入荷予定F.部門CD=" & pSakiBumon
    xSql = xSql & " AND G_入荷予定F.科目CD=" & pSakiKamoku
    xSql = xSql & " AND ISNULL(G_入荷予定F.配送ﾊﾟﾀｰﾝCD,0)=" & pHaisoPattern
    xSql = xSql & " AND G_入荷予定F.納品日='" & pFurikaeDate & "'"
    xSql = xSql & " AND G_入荷予定F.振替確定ﾌﾗｸﾞ=0 "
    
    afGetSqlWhere_NyukaYotei = xSql
End Function


Private Function afGetSqlWhere_NyukaYotei_ForZaiko(ByVal pKigyo As Long, ByVal pSakiTenpo As Long, ByVal pMotoTenpo As Long, ByVal pSakiBumon As Long, ByVal pSakiKamoku As Long, ByVal pHaisoPattern As Long, ByVal pStaDay As String, ByVal pEndDay As String) As String
'********************************************************************************
'*  関数名　　: afGetSqlWhere_NyukaYotei_ForZaiko
'*  機能概要　: 『G_入荷予定F』抽出の共通WHERE句を生成（G_在庫Fの操作用）
'*  引数　　　:
'*  戻り値　　: SQL文
'*  備考　　　:
'*  更新履歴　: Rev 14.11.13 新規作成 by 鈴木
'********************************************************************************
    Dim xSql As String

    xSql = ""
    xSql = xSql & " G_入荷予定F.企業CD=" & pKigyo
    xSql = xSql & " AND G_入荷予定F.店舗CD=" & pSakiTenpo
    xSql = xSql & " AND G_入荷予定F.配送部門CD=" & pMotoTenpo
    xSql = xSql & " AND G_入荷予定F.部門CD=" & pSakiBumon
    xSql = xSql & " AND G_入荷予定F.科目CD=" & pSakiKamoku
    xSql = xSql & " AND G_入荷予定F.納品日 BETWEEN '" & pStaDay & "' AND '" & pEndDay & "'"
    xSql = xSql & " AND ISNULL(G_入荷予定F.配送ﾊﾟﾀｰﾝCD,0)=" & pHaisoPattern
    xSql = xSql & " AND G_入荷予定F.振替確定ﾌﾗｸﾞ=0"
    
    afGetSqlWhere_NyukaYotei_ForZaiko = xSql
End Function



