Attribute VB_Name = "gjp130"
Option Explicit
Option Base 0
'*****************************************************************************
'* プログラム名 : 出荷単価一括変更(GJP130)
'* 仕様　　　　 : 出荷単価一括変更(ASP)より指定された食材の単価変更および伝票の更新を行う
'* 引数　　　　 : 作成日時(Varchar 19),SessionID(Varchar)
'* 更新履歴　　 : 2004/01/20 Rev 4.1.20 新規作成 by 山村
'* 　　　　　　 : 2005/08/24 Rev 5.8.24 店舗単価適用区分対応 by toho大森
'* 　　　　　　 : 2005/09/19 Rev 5.9.19 バグ対応 by toho大森
'* 　　　　　　 : 2005/09/27 Rev 5.9.27 バグ対応(金額計算漏れ) by toho大森
'*              : 2006/10/02 Ver 6.10.2 伝票制御機能追加 by T.Yoshimura
'*  　　　　    : 2011/04/28 Rev 11.4.20 CK在庫対応(ﾏｽﾀ単価反映機能追加) BY 江﨑
'*  　　　　    : Rev 11.8.25 SQL高速化 by 鈴木
'*  　　　　    : Rev 11.10.23 VM_企業店舗食材を廃止 by 鈴木
'*  　　　　    : Rev 18.6.4 レスポンス改善（VM_店舗使用食材一覧→VM_店舗使用食材一覧_2018） by 末永
'*  　　　　    : Rev 19.7.11 No.18_015 軽減税率対応(s-57) - ②受発注：入力機能 by 松尾み
'*  　　　　    : Rev 24.11.28 V2A9-868 納品明細書の改正電子帳簿保存法対応（s-1257） by 横尾
'*****************************************************************************

Private apSyoriTime As String               '作成日時(引継)
Private apSessionId As String               'SessionId(引継)
Private apKousinKubun As String             '更新区分(引継)【0:更新,1:ﾏｽﾀ単価更新】
Private apShiiresakiCd As String            '仕入先CD

Private apStartTime As String               'バッチ開始時間
Private apEndTime As String                 'バッチ終了時間
Private agintDenpyoSeigyoKubun As Integer   '伝票制御区分
Private agintMasutaAutoKubun As Integer     'ﾏｽﾀ単価自動反映区分
Private apTaisyoDenp() As String            '更新対象伝票
Private apDenpCnt As Long                   '伝票枚数
Private apLineCnt As Long                   '行数
Private apLogFlg As String                  'ﾛｸﾞ出力ﾌﾗｸﾞ

Private apSoubaFlg As Boolean               '相場品区分(相場品以外時の処理ﾁｪｯｸ)

Private apUpdCnt As Long                    '更新伝票カウント

'メイン処理
Private Sub Main()
Dim xAspitType As Integer   'DB接続先定数
Dim xTemp As String         'Temp

    apStartTime = Format(Now, "yyyy/mm/dd hh:nn:ss")    '開始時間設定

    apLogFlg = Trim(INIGetSettingString("LOG", "GJP130", CurDir & "\CONST.INI"))
    If apLogFlg = "" Then apLogFlg = "0"

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("Main", "処理開始", "gjp130", CInt(apLogFlg))

    '引継
    xTemp = Command()
    
    xAspitType = Left(xTemp, 1)                'DB接続先
    apSyoriTime = Mid(xTemp, 2, 19)            '作成日時
    apSessionId = Trim(Mid(xTemp, 21, 20))     'ｾｯｼｮﾝID
    apKousinKubun = Mid(xTemp, 41, 1)          '更新区分
    apShiiresakiCd = Mid(xTemp, 42)            '仕入先CD
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("Main", "引数取得(" & xTemp & ")", "gjp130", CInt(apLogFlg))
    
    'DB接続
    If Not (cfConnectDatabase2(xAspitType)) Then
        Exit Sub
    End If
    
    '更新対象伝票の取得
    Select Case afGetData
    Case SQL_SUCCESS
        If Not (afUpdDenp()) Then
            apEndTime = Format(Now, "yyyy/mm/dd hh:nn:ss")    '終了時間設定
            Call asSetStatus(99)
        Else
            apEndTime = Format(Now, "yyyy/mm/dd hh:nn:ss")    '終了時間設定
            If apSoubaFlg = False Then
                'ﾏｽﾀ単価反映かつﾏｽﾀ単価自動反映区分=1の場合は全伝票更新対象
                If apKousinKubun = 1 And agintMasutaAutoKubun = 1 Then
                    Call asSetStatus(0)
                Else
                    Call asSetStatus(2)
                End If
            Else
                Call asSetStatus(0)
            End If
        End If
    Case SQL_DATA_NONE
        apEndTime = Format(Now, "yyyy/mm/dd hh:nn:ss")    '終了時間設定
        Call asSetStatus(1)
    Case SQL_NG
        Call csPutLog("Main", dbErrDescription, "err_gjp130")
        apEndTime = Format(Now, "yyyy/mm/dd hh:nn:ss")    '終了時間設定
        Call asSetStatus(99)
    End Select
    
    'ﾃﾞｰﾀﾍﾞｰｽ接続解除
    Call cfCloseDatabase
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("Main", "処理終了", "gjp130", CInt(apLogFlg))
    
End Sub


Private Function afGetData() As Integer
'************************************************************************
'*  関数名　　: afGetData
'*  機能概要　: 対象伝票の取得
'*  引数　　  : なし
'*  戻り値　  : SQL_SUCCESS:成功, SQL_DATA_NONE:ﾃﾞｰﾀ無し, SQL_NG:ﾃﾞｰﾀﾍﾞｰｽｴﾗｰ
'*  備考　　  : 処理No:0
'*  更新履歴  : 2004/01/19 Ver 001 版数を001とする  by 山村
'*            : 2006/10/02 Ver 6.10.2  伝票制御機能追加 by T.Yoshimura
'*  　　　　  : 2011/04/28 Rev 11.4.20 ﾏｽﾀ単価自動反映区分の取得 BY 江﨑
'************************************************************************
    Dim xSql As String      'SQL
    Dim xResult As Integer  '検索結果
    Dim xTemp() As String   '一時値
   
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afGetData", "対象伝票の取得", "gjp130", CInt(apLogFlg))
    
    xSql = ""
    xSql = xSql & "SELECT TOP 1 伝票制御区分"
    xSql = xSql & "     , ﾏｽﾀ単価自動反映区分"
    xSql = xSql & "  FROM M_企業仕入先"
    xSql = xSql & " INNER JOIN"
    xSql = xSql & "       WJ_出荷単価一括更新"
    xSql = xSql & "    ON WJ_出荷単価一括更新.企業CD=M_企業仕入先.企業CD"
    xSql = xSql & "   AND WJ_出荷単価一括更新.仕入先CD=M_企業仕入先.仕入先CD"
    xSql = xSql & " WHERE SESSIONID = '" & apSessionId & "'"
    xSql = xSql & "   AND 作成日時 = '" & apSyoriTime & "'"
    xResult = cDaoSel2Mem(xSql, xTemp())
    If xResult = SQL_SUCCESS Then
        If xTemp(0, 0) <> "" Then
            agintDenpyoSeigyoKubun = CInt(xTemp(0, 0))
        Else
            agintDenpyoSeigyoKubun = 0
        End If
        If xTemp(1, 0) <> "" Then
            agintMasutaAutoKubun = CInt(xTemp(1, 0))
        Else
            agintMasutaAutoKubun = 0
        End If
    Else
        '【エラー】
        afGetData = SQL_NG
        Call csPutLog("afGetData", dbErrDescription, "err_gjp130")
        Exit Function
    End If
    
    'SQL作成(更新対象伝票の取得)
    xSql = ""
    xSql = xSql & "SELECT S_売上伝票HF.企業CD"
    xSql = xSql & "     , S_売上伝票HF.企業伝票番号"
    xSql = xSql & "     , 相場品区分"
    xSql = xSql & "     , 単価"
    xSql = xSql & "     , ﾏｽﾀ単価"
    xSql = xSql & "  FROM S_売上伝票HF"
    xSql = xSql & "  LEFT JOIN"
    xSql = xSql & "       S_売上伝票MF"
    xSql = xSql & "    ON S_売上伝票HF.企業CD = S_売上伝票MF.企業CD"
    xSql = xSql & "   AND S_売上伝票HF.企業伝票番号 = S_売上伝票MF.企業伝票番号"
    xSql = xSql & " INNER JOIN"
    xSql = xSql & "       (SELECT *"
    xSql = xSql & "          FROM WJ_出荷単価一括更新"
    xSql = xSql & "         WHERE SESSIONID = '" & apSessionId & "'"
    xSql = xSql & "           AND 作成日時 = '" & apSyoriTime & "'"
    xSql = xSql & "           AND 単価 Is Not Null"
    xSql = xSql & "       ) WK_単価更新対象"
    xSql = xSql & "    ON S_売上伝票HF.企業CD = WK_単価更新対象.企業CD"
    xSql = xSql & "   AND S_売上伝票HF.仕入先CD = WK_単価更新対象.仕入先CD"
    xSql = xSql & "   AND S_売上伝票HF.仕入先営業所CD = WK_単価更新対象.営業所CD"
    xSql = xSql & "   AND S_売上伝票HF.売上日 = WK_単価更新対象.納品日"
    xSql = xSql & "   AND S_売上伝票MF.企業食材CD = WK_単価更新対象.企業食材CD"
    xSql = xSql & "   AND S_売上伝票MF.業者食材CD = WK_単価更新対象.業者食材CD"
    Select Case agintDenpyoSeigyoKubun
        Case 1 '発注分を伝票制御
            xSql = xSql & " WHERE S_売上伝票HF.発注日 = ''"
        Case 2 '発注分・双方確定済みを伝票制御
            xSql = xSql & "  LEFT JOIN"
            xSql = xSql & "       (SELECT 企業CD,企業伝票番号 FROM S_仕入伝票HF) AS S_仕入伝票HF"
            xSql = xSql & "    ON S_仕入伝票HF.企業CD=S_売上伝票HF.企業CD"
            xSql = xSql & "   AND S_仕入伝票HF.企業伝票番号=S_売上伝票HF.企業伝票番号"
            xSql = xSql & " WHERE S_売上伝票HF.発注日=''"
            xSql = xSql & "   AND S_仕入伝票HF.企業伝票番号 IS NULL"
        Case 3 '双方確定済みを伝票制御
            xSql = xSql & "  LEFT JOIN"
            xSql = xSql & "       (SELECT 企業CD,企業伝票番号 FROM S_仕入伝票HF) AS S_仕入伝票HF"
            xSql = xSql & "    ON S_仕入伝票HF.企業CD=S_売上伝票HF.企業CD"
            xSql = xSql & "   AND S_仕入伝票HF.企業伝票番号=S_売上伝票HF.企業伝票番号"
            xSql = xSql & " WHERE S_仕入伝票HF.企業伝票番号 IS NULL"
    End Select
    xSql = xSql & " UNION "
    xSql = xSql & "SELECT S_入出荷予定伝票HF.企業CD"
    xSql = xSql & "     , S_入出荷予定伝票HF.企業伝票番号"
    xSql = xSql & "     , 相場品区分"
    xSql = xSql & "     , 単価"
    xSql = xSql & "     , ﾏｽﾀ単価"
    xSql = xSql & "  FROM S_入出荷予定伝票HF"
    xSql = xSql & "  LEFT JOIN"
    xSql = xSql & "       S_入出荷予定伝票MF"
    xSql = xSql & "    ON S_入出荷予定伝票HF.企業CD=S_入出荷予定伝票MF.企業CD"
    xSql = xSql & "   AND S_入出荷予定伝票HF.企業伝票番号=S_入出荷予定伝票MF.企業伝票番号"
    xSql = xSql & " INNER JOIN"
    xSql = xSql & "       (SELECT *"
    xSql = xSql & "          FROM WJ_出荷単価一括更新"
    xSql = xSql & "         WHERE SESSIONID = '" & apSessionId & "'"
    xSql = xSql & "           AND 作成日時 = '" & apSyoriTime & "'"
    xSql = xSql & "           AND 単価 Is Not Null"
    xSql = xSql & "       ) WK_単価更新対象"
    xSql = xSql & "    ON S_入出荷予定伝票HF.企業CD = WK_単価更新対象.企業CD"
    xSql = xSql & "   AND S_入出荷予定伝票HF.仕入先CD = WK_単価更新対象.仕入先CD"
    xSql = xSql & "   AND S_入出荷予定伝票HF.仕入先営業所CD = WK_単価更新対象.営業所CD"
    xSql = xSql & "   AND S_入出荷予定伝票HF.仕入日 = WK_単価更新対象.納品日"
    xSql = xSql & "   AND S_入出荷予定伝票MF.企業食材CD = WK_単価更新対象.企業食材CD"
    xSql = xSql & "   AND S_入出荷予定伝票MF.業者食材CD = WK_単価更新対象.業者食材CD"
    Select Case agintDenpyoSeigyoKubun
        Case 1 '発注分を伝票制御
            xSql = xSql & " WHERE S_入出荷予定伝票HF.発注日=''"
        Case 2 '発注分・双方確定済みを伝票制御
            xSql = xSql & "  LEFT JOIN"
            xSql = xSql & "       (SELECT 企業CD,企業伝票番号 FROM S_売上伝票HF) AS S_売上伝票HF"
            xSql = xSql & "    ON S_売上伝票HF.企業CD=S_入出荷予定伝票HF.企業CD"
            xSql = xSql & "   AND S_売上伝票HF.企業伝票番号=S_入出荷予定伝票HF.企業伝票番号"
            xSql = xSql & "  LEFT JOIN"
            xSql = xSql & "       (SELECT 企業CD,企業伝票番号 FROM S_仕入伝票HF) AS S_仕入伝票HF"
            xSql = xSql & "    ON S_仕入伝票HF.企業CD=S_入出荷予定伝票HF.企業CD"
            xSql = xSql & "   AND S_仕入伝票HF.企業伝票番号=S_入出荷予定伝票HF.企業伝票番号"
            xSql = xSql & " WHERE S_入出荷予定伝票HF.発注日=''"
            xSql = xSql & "   AND (   S_売上伝票HF.企業伝票番号 IS NULL"
            xSql = xSql & "        OR S_仕入伝票HF.企業伝票番号 IS NULL)"
        Case 3 '双方確定済みを伝票制御
            xSql = xSql & "  LEFT JOIN"
            xSql = xSql & "       (SELECT 企業CD,企業伝票番号 FROM S_売上伝票HF) AS S_売上伝票HF"
            xSql = xSql & "    ON S_売上伝票HF.企業CD=S_入出荷予定伝票HF.企業CD"
            xSql = xSql & "   AND S_売上伝票HF.企業伝票番号=S_入出荷予定伝票HF.企業伝票番号"
            xSql = xSql & "  LEFT JOIN"
            xSql = xSql & "       (SELECT 企業CD,企業伝票番号 FROM S_仕入伝票HF) AS S_仕入伝票HF"
            xSql = xSql & "    ON S_仕入伝票HF.企業CD=S_入出荷予定伝票HF.企業CD"
            xSql = xSql & "   AND S_仕入伝票HF.企業伝票番号=S_入出荷予定伝票HF.企業伝票番号"
            xSql = xSql & " WHERE (   S_売上伝票HF.企業伝票番号 IS NULL"
            xSql = xSql & "        OR S_仕入伝票HF.企業伝票番号 IS NULL)"
    End Select
    
    xResult = cDaoSel2Mem(xSql, apTaisyoDenp())
    
    afGetData = xResult     '戻値設定
    
End Function

Private Function afUpdDenp() As Boolean
'************************************************************************
'*  関数名　　: afUpdDenp
'*  機能概要　: 対象伝票の更新
'*  引数　　  : なし
'*  戻り値　  : true:成功, false:ﾃﾞｰﾀﾍﾞｰｽｴﾗｰ
'*  備考　　  : 処理No:1
'*  更新履歴  : 2004/01/19 Ver 001 版数を001とする  by 山村
'*  　　　　  : 2005/08/24 Ver 002 店舗単価適用区分対応 by toho大森
'*  　　　　  : 2005/09/19 Ver 003 バグ対応 by toho大森
'*  　　　　  : 2011/04/28 Rev 11.4.20 ﾏｽﾀ単価を反映する場合の処理を追加 BY 江﨑
'*  　　　　  : Rev 11.10.23 VM_企業店舗食材を廃止 by 鈴木
'*  　　　　  : Rev 18.6.4 レスポンス改善（VM_店舗使用食材一覧→VM_店舗使用食材一覧_2018） by 末永
'************************************************************************
Dim xSql As String          'SQL
Dim xResult As Integer      '検索結果
Dim xZei() As String        '消費税
Dim xIdx As Integer         'ｶｳﾝﾀ
Dim xRow As Integer         'ｶｳﾝﾀ
Dim xUpdDenpMF() As String  '更新伝票MF(売上)
Dim xUpdDenpFlg As Boolean  '更新対象有無ﾌﾗｸﾞ(売上)
Dim xUpdNDenpMF() As String '更新伝票MF(入出荷予定)
Dim xUpdNDenpFlg As Boolean '更新対象有無ﾌﾗｸﾞ(入出荷予定)
Dim xNow As String          '更新日付
Dim xTran As Boolean        'ﾄﾗﾝｻﾞｸｼｮﾝﾌﾗｸﾞ
Dim xLine As Integer        '伝票行数
Dim xTanka() As String      'ﾏｽﾀ単価と入力単価の取得
Dim xCousin_Count As Long   '未出荷データレコードのS_入出荷予定伝票MF更新対象のカウント
Dim xNyusyukaUpdFlg As Boolean '通常更新時に入力した値がﾏｽﾀ単価であった場合、入出荷予定伝票を更新する
Dim xObjCommand As Variant 'ｺﾏﾝﾄﾞ
Dim xErrCd      As Integer 'ｴﾗｰCD

'定数定義
Const COL_KIGYO As Integer = 0            '企業CD
Const COL_DENP As Integer = 1             '企業伝票番号
Const COL_LINE As Integer = 2             '行番号
Const COL_SU As Integer = 3               '出荷数量
Const COL_TANKA As Integer = 4            '売上単価(本部)
Const COL_TTANKA As Integer = 5           '店舗売上単価(店舗)
Const COL_NEWTAN As Integer = 6           '変更後単価
Const COL_SOUBA As Integer = 7            '相場品区分
Const COL_MST_TAXKBN As Integer = 8       '（マスタ）消費税区分
Const COL_FC As Integer = 9               'FC区分
Const COL_DATE As Integer = 10            '納品日(仕入日)
Const COL_SYOKUTI As Integer = 11         '諸口区分
Const COL_TTKBN As Integer = 12           '単価適用区分
Const COL_TTMOTO As Integer = 13          '元店舗単価
Const COL_TFlg As Integer = 14            '店舗単価更新FLG
Const COL_MTANKA As Integer = 15          'ﾏｽﾀ売上単価
Const COL_TSTANKAFLAG As Integer = 16     '店舗仕入単価適用ﾌﾗｸﾞ
Const COL_TSTANKA As Integer = 17         '店舗仕入単価
Const COL_MST_TAXRATEKBN As Integer = 18  '（マスタ）消費税率区分
Const COL_DEN_TAXKBN As Integer = 19      '（伝票）消費税区分
Const COL_DEN_TAXRATEKBN As Integer = 20  '（伝票）消費税率区分

On Error GoTo Error_Handler

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afUpdDenp", "対象伝票の更新", "gjp130", CInt(apLogFlg))

    afUpdDenp = False   '戻値初期化
    xTran = False
    apSoubaFlg = True
    '消費税の取得
    xSql = " SELECT 新消費税率, 旧消費税率,新消費税開始日 FROM M_ｺﾝﾄﾛｰﾙ WHERE ID = 1"
    xResult = cDaoSel2Mem(xSql, xZei())
    Select Case xResult
    Case SQL_NG
        Call csPutLog("afUpdDenp", dbErrDescription, "err_gjp130")
        Exit Function
    Case SQL_DATA_NONE
        Call csPutLog("afUpdDenp", "ｺﾝﾄﾛｰﾙﾏｽﾀが設定されていません", "err_gjp130")
        Exit Function
    End Select
   
    apDenpCnt = 0
    apLineCnt = 0
    apUpdCnt = 0
    '対象伝票分ﾙｰﾌﾟ
    For xIdx = 0 To UBound(apTaisyoDenp, 2)
        xTran = False
        xLine = 0
        xUpdDenpFlg = False
        xUpdNDenpFlg = False
        xNyusyukaUpdFlg = False
        
        
        '------------------------------------------------------------
        ' 事前にワークテーブルのデータ削除
        '------------------------------------------------------------
        xSql = ""
        xSql = xSql & "DELETE "
        xSql = xSql & "  FROM W_消費税計算_伝票単位HF"
        xSql = xSql & " WHERE 作成日時 = '" & apSyoriTime & "'"
        xSql = xSql & "   AND AspitID  = '" & apSessionId & "'"
        adoConn.Execute xSql
        xSql = ""
        xSql = xSql & "DELETE "
        xSql = xSql & "  FROM W_消費税計算_伝票単位MF"
        xSql = xSql & " WHERE 作成日時 = '" & apSyoriTime & "'"
        xSql = xSql & "   AND AspitID  = '" & apSessionId & "'"
        adoConn.Execute xSql
        xSql = ""
        xSql = xSql & "DELETE "
        xSql = xSql & "  FROM W_違算チェック_対象伝票"
        xSql = xSql & " WHERE 作成日時 = '" & apSyoriTime & "'"
        xSql = xSql & "   AND AspitID  = '" & apSessionId & "'"
        adoConn.Execute xSql
        
        
        '------------------------------------------------------------
        ' ワークテーブルに伝票データを登録
        '------------------------------------------------------------
        '○ S_売上伝票HF
        xSql = ""
        xSql = xSql & "INSERT INTO W_消費税計算_伝票単位HF"
        xSql = xSql & "     ( 作成日時"
        xSql = xSql & "     , AspitID"
        xSql = xSql & "     , IN_伝票種類区分"
        xSql = xSql & "     , IN_企業CD"
        xSql = xSql & "     , IN_企業伝票番号"
        xSql = xSql & "     , IN_仕入先CD"
        xSql = xSql & "     , IN_基準日"
        xSql = xSql & "     , IN_伝票区分"
        xSql = xSql & "     , IN_返品元年月"
        xSql = xSql & "     , IN_旧税率フラグ"
        xSql = xSql & "     , IN_M企業仕入先_締日"
        xSql = xSql & "     , IN_M企業仕入先_消費税端数桁数"
        xSql = xSql & "     , IN_M企業仕入先_消費税端数処理区分"
        xSql = xSql & "     , IN_M企業仕入先_合計端数桁数"
        xSql = xSql & "     , IN_M企業仕入先_合計端数処理区分"
        xSql = xSql & "     , IN_M企業仕入先_消費税計算方法切替月度"
        xSql = xSql & "     , IN_M企業仕入先_消費税計算方法区分"
        xSql = xSql & "     ) "
        xSql = xSql & "SELECT '" & apSyoriTime & "'"
        xSql = xSql & "     , '" & apSessionId & "'"
        xSql = xSql & "     , 2" '売上伝票
        xSql = xSql & "     , S_売上伝票HF.企業CD"
        xSql = xSql & "     , S_売上伝票HF.企業伝票番号"
        xSql = xSql & "     , S_売上伝票HF.仕入先CD"
        xSql = xSql & "     , S_売上伝票HF.売上日"
        xSql = xSql & "     , S_売上伝票HF.伝票区分"
        xSql = xSql & "     , ISNULL(S_売上伝票HF.返品元年月,'')"
        xSql = xSql & "     , S_売上伝票HF.旧税率フラグ"
        xSql = xSql & "     , M_企業仕入先.締日"
        xSql = xSql & "     , M_企業仕入先.消費税端数桁数"
        xSql = xSql & "     , M_企業仕入先.消費税端数処理区分"
        xSql = xSql & "     , M_企業仕入先.合計端数桁数"
        xSql = xSql & "     , M_企業仕入先.合計端数処理区分"
        xSql = xSql & "     , M_企業仕入先.消費税計算方法切替月度"
        xSql = xSql & "     , M_企業仕入先.消費税計算方法区分"
        xSql = xSql & "  FROM S_売上伝票HF WITH(NOLOCK)"
        xSql = xSql & "  LEFT JOIN"
        xSql = xSql & "       M_企業仕入先 WITH(NOLOCK)"
        xSql = xSql & "    ON M_企業仕入先.企業CD = S_売上伝票HF.企業CD"
        xSql = xSql & "   AND M_企業仕入先.仕入先CD = S_売上伝票HF.仕入先CD"
        xSql = xSql & " WHERE S_売上伝票HF.企業CD = " & apTaisyoDenp(COL_KIGYO, xIdx)
        xSql = xSql & "   AND S_売上伝票HF.企業伝票番号 = " & apTaisyoDenp(COL_DENP, xIdx)
        
        If cAdoExecSql(xSql, False) = False Then
            Call csPutLog("afUpdDenp", dbErrDescription & " SQL:" & xSql, "err_gjp130")
            Exit Function
        End If
        
        '○ S_売上伝票MF
        xSql = ""
        xSql = xSql & "INSERT INTO W_消費税計算_伝票単位MF"
        xSql = xSql & "     ( 作成日時"
        xSql = xSql & "     , AspitID"
        xSql = xSql & "     , IN_伝票種類区分"
        xSql = xSql & "     , IN_企業CD"
        xSql = xSql & "     , IN_企業伝票番号"
        xSql = xSql & "     , IN_行番号"
        xSql = xSql & "     , IN_企業食材CD"
        xSql = xSql & "     , IN_業者食材CD"
        xSql = xSql & "     , IN_仕入数量"
        xSql = xSql & "     , IN_店舗単価"
        xSql = xSql & "     , IN_単価"
        xSql = xSql & "     , IN_消費税区分"
        xSql = xSql & "     , IN_消費税率区分"
        xSql = xSql & "     ) "
        xSql = xSql & "SELECT '" & apSyoriTime & "'"
        xSql = xSql & "     , '" & apSessionId & "'"
        xSql = xSql & "     , 2" '売上伝票
        xSql = xSql & "     , S_売上伝票MF.企業CD"
        xSql = xSql & "     , S_売上伝票MF.企業伝票番号"
        xSql = xSql & "     , S_売上伝票MF.行番号"
        xSql = xSql & "     , S_売上伝票MF.企業食材CD"
        xSql = xSql & "     , S_売上伝票MF.業者食材CD"
        xSql = xSql & "     , S_売上伝票MF.出荷数量"
        xSql = xSql & "     , S_売上伝票MF.店舗売上単価"
        xSql = xSql & "     , S_売上伝票MF.売上単価"
        xSql = xSql & "     , ISNULL(S_売上伝票MF.消費税区分,ISNULL(WK_食材.消費税区分,M_業者企業食材.消費税区分))"
        xSql = xSql & "     , ISNULL(S_売上伝票MF.消費税率区分,ISNULL(WK_食材.消費税率区分,M_業者企業食材.消費税率区分))"
        xSql = xSql & "  FROM S_売上伝票HF WITH(NOLOCK)"
        xSql = xSql & "  LEFT JOIN"
        xSql = xSql & "       S_売上伝票MF WITH(NOLOCK)"
        xSql = xSql & "    ON S_売上伝票HF.企業CD = S_売上伝票MF.企業CD"
        xSql = xSql & "   AND S_売上伝票HF.企業伝票番号 = S_売上伝票MF.企業伝票番号"
        xSql = xSql & "  LEFT LOOP JOIN"
        xSql = xSql & "       VM_店舗使用食材一覧_2018 WK_食材 WITH(NOLOCK)"
        xSql = xSql & "    ON S_売上伝票HF.企業CD = WK_食材.企業CD"
        xSql = xSql & "   AND S_売上伝票HF.店舗CD = WK_食材.店舗CD"
        xSql = xSql & "   AND S_売上伝票MF.企業食材CD = WK_食材.企業食材CD"
        xSql = xSql & "   AND S_売上伝票HF.出荷日 >= WK_食材.開始日"
        xSql = xSql & "   AND S_売上伝票HF.出荷日 < WK_食材.終了日"
        xSql = xSql & "   AND S_売上伝票HF.仕入先CD = WK_食材.仕入先CD"
        xSql = xSql & "  LEFT JOIN"
        xSql = xSql & "       M_業者企業食材 WITH(NOLOCK)"
        xSql = xSql & "    ON S_売上伝票HF.企業CD = M_業者企業食材.企業CD"
        xSql = xSql & "   AND S_売上伝票HF.仕入先CD = M_業者企業食材.業者CD"
        xSql = xSql & "   AND S_売上伝票MF.企業食材CD = M_業者企業食材.企業食材CD"
        xSql = xSql & "   AND S_売上伝票MF.業者食材CD = M_業者企業食材.業者食材CD"
        xSql = xSql & " WHERE S_売上伝票MF.企業CD = " & apTaisyoDenp(COL_KIGYO, xIdx)
        xSql = xSql & "   AND S_売上伝票MF.企業伝票番号 = " & apTaisyoDenp(COL_DENP, xIdx)
        
        If cAdoExecSql(xSql, False) = False Then
            Call csPutLog("afUpdDenp", dbErrDescription & " SQL:" & xSql, "err_gjp130")
            Exit Function
        End If
        
        '○ S_入出荷予定伝票HF
        xSql = ""
        xSql = xSql & "INSERT INTO W_消費税計算_伝票単位HF"
        xSql = xSql & "     ( 作成日時"
        xSql = xSql & "     , AspitID"
        xSql = xSql & "     , IN_伝票種類区分"
        xSql = xSql & "     , IN_企業CD"
        xSql = xSql & "     , IN_企業伝票番号"
        xSql = xSql & "     , IN_仕入先CD"
        xSql = xSql & "     , IN_基準日"
        xSql = xSql & "     , IN_伝票区分"
        xSql = xSql & "     , IN_返品元年月"
        xSql = xSql & "     , IN_旧税率フラグ"
        xSql = xSql & "     , IN_M企業仕入先_締日"
        xSql = xSql & "     , IN_M企業仕入先_消費税端数桁数"
        xSql = xSql & "     , IN_M企業仕入先_消費税端数処理区分"
        xSql = xSql & "     , IN_M企業仕入先_合計端数桁数"
        xSql = xSql & "     , IN_M企業仕入先_合計端数処理区分"
        xSql = xSql & "     , IN_M企業仕入先_消費税計算方法切替月度"
        xSql = xSql & "     , IN_M企業仕入先_消費税計算方法区分"
        xSql = xSql & "     ) "
        xSql = xSql & "SELECT '" & apSyoriTime & "'"
        xSql = xSql & "     , '" & apSessionId & "'"
        xSql = xSql & "     , 1" '入出荷予定伝票
        xSql = xSql & "     , S_入出荷予定伝票HF.企業CD"
        xSql = xSql & "     , S_入出荷予定伝票HF.企業伝票番号"
        xSql = xSql & "     , S_入出荷予定伝票HF.仕入先CD"
        xSql = xSql & "     , S_入出荷予定伝票HF.精算仕入日"
        xSql = xSql & "     , S_入出荷予定伝票HF.伝票区分"
        xSql = xSql & "     , ISNULL(S_入出荷予定伝票HF.返品元年月,'')"
        xSql = xSql & "     , S_入出荷予定伝票HF.旧税率フラグ"
        xSql = xSql & "     , M_企業仕入先.締日"
        xSql = xSql & "     , M_企業仕入先.消費税端数桁数"
        xSql = xSql & "     , M_企業仕入先.消費税端数処理区分"
        xSql = xSql & "     , M_企業仕入先.合計端数桁数"
        xSql = xSql & "     , M_企業仕入先.合計端数処理区分"
        xSql = xSql & "     , M_企業仕入先.消費税計算方法切替月度"
        xSql = xSql & "     , M_企業仕入先.消費税計算方法区分"
        xSql = xSql & "  FROM S_入出荷予定伝票HF WITH(NOLOCK)"
        xSql = xSql & "  LEFT JOIN"
        xSql = xSql & "       M_企業仕入先 WITH(NOLOCK)"
        xSql = xSql & "    ON M_企業仕入先.企業CD = S_入出荷予定伝票HF.企業CD"
        xSql = xSql & "   AND M_企業仕入先.仕入先CD = S_入出荷予定伝票HF.仕入先CD"
        xSql = xSql & " WHERE S_入出荷予定伝票HF.企業CD = " & apTaisyoDenp(COL_KIGYO, xIdx)
        xSql = xSql & "   AND S_入出荷予定伝票HF.企業伝票番号 = " & apTaisyoDenp(COL_DENP, xIdx)
        If cAdoExecSql(xSql, False) = False Then
            Call csPutLog("afUpdDenp", dbErrDescription & " SQL:" & xSql, "err_gjp130")
            Exit Function
        End If
        
        
        '○ S_入出荷予定伝票MF
        xSql = ""
        xSql = xSql & "INSERT INTO W_消費税計算_伝票単位MF"
        xSql = xSql & "     ( 作成日時"
        xSql = xSql & "     , AspitID"
        xSql = xSql & "     , IN_伝票種類区分"
        xSql = xSql & "     , IN_企業CD"
        xSql = xSql & "     , IN_企業伝票番号"
        xSql = xSql & "     , IN_行番号"
        xSql = xSql & "     , IN_企業食材CD"
        xSql = xSql & "     , IN_業者食材CD"
        xSql = xSql & "     , IN_仕入数量"
        xSql = xSql & "     , IN_店舗単価"
        xSql = xSql & "     , IN_単価"
        xSql = xSql & "     , IN_消費税区分"
        xSql = xSql & "     , IN_消費税率区分"
        xSql = xSql & "     ) "
        xSql = xSql & "SELECT '" & apSyoriTime & "'"
        xSql = xSql & "     , '" & apSessionId & "'"
        xSql = xSql & "     , 1" '入出荷予定伝票
        xSql = xSql & "     , S_入出荷予定伝票MF.企業CD"
        xSql = xSql & "     , S_入出荷予定伝票MF.企業伝票番号"
        xSql = xSql & "     , S_入出荷予定伝票MF.行番号"
        xSql = xSql & "     , S_入出荷予定伝票MF.企業食材CD"
        xSql = xSql & "     , S_入出荷予定伝票MF.業者食材CD"
        xSql = xSql & "     , S_入出荷予定伝票MF.出荷数量"
        xSql = xSql & "     , S_入出荷予定伝票MF.店舗仕入単価"
        xSql = xSql & "     , S_入出荷予定伝票MF.仕入単価"
        xSql = xSql & "     , ISNULL(S_入出荷予定伝票MF.消費税区分,ISNULL(WK_食材.消費税区分,M_業者企業食材.消費税区分))"
        xSql = xSql & "     , ISNULL(S_入出荷予定伝票MF.消費税率区分,ISNULL(WK_食材.消費税率区分,M_業者企業食材.消費税率区分))"
        xSql = xSql & "  FROM S_入出荷予定伝票HF WITH(NOLOCK)"
        xSql = xSql & "  LEFT JOIN"
        xSql = xSql & "       S_入出荷予定伝票MF WITH(NOLOCK)"
        xSql = xSql & "    ON S_入出荷予定伝票HF.企業CD=S_入出荷予定伝票MF.企業CD"
        xSql = xSql & "   AND S_入出荷予定伝票HF.企業伝票番号=S_入出荷予定伝票MF.企業伝票番号"
        xSql = xSql & "  LEFT LOOP JOIN"
        xSql = xSql & "       VM_店舗使用食材一覧_2018 WK_食材 WITH(NOLOCK)"
        xSql = xSql & "    ON S_入出荷予定伝票HF.企業CD = WK_食材.企業CD"
        xSql = xSql & "   AND S_入出荷予定伝票HF.店舗CD = WK_食材.店舗CD"
        xSql = xSql & "   AND S_入出荷予定伝票MF.企業食材CD = WK_食材.企業食材CD"
        xSql = xSql & "   AND S_入出荷予定伝票HF.仕入日 >= WK_食材.開始日"
        xSql = xSql & "   AND S_入出荷予定伝票HF.仕入日 < WK_食材.終了日"
        xSql = xSql & "   AND S_入出荷予定伝票HF.仕入先CD = WK_食材.仕入先CD"
        xSql = xSql & "  LEFT JOIN"
        xSql = xSql & "       M_業者企業食材 WITH(NOLOCK)"
        xSql = xSql & "    ON S_入出荷予定伝票HF.企業CD=M_業者企業食材.企業CD"
        xSql = xSql & "   AND S_入出荷予定伝票HF.仕入先CD=M_業者企業食材.業者CD"
        xSql = xSql & "   AND S_入出荷予定伝票MF.企業食材CD=M_業者企業食材.企業食材CD"
        xSql = xSql & "   AND S_入出荷予定伝票MF.業者食材CD=M_業者企業食材.業者食材CD"
        xSql = xSql & " WHERE S_入出荷予定伝票MF.企業CD = " & apTaisyoDenp(COL_KIGYO, xIdx)
        xSql = xSql & "   AND S_入出荷予定伝票MF.企業伝票番号 = " & apTaisyoDenp(COL_DENP, xIdx)
        If cAdoExecSql(xSql, False) = False Then
            Call csPutLog("afUpdDenp", dbErrDescription & " SQL:" & xSql, "err_gjp130")
            Exit Function
        End If
        
        
        
        '------------------------------------------------------------
        ' 売上伝票の更新情報を取得
        '------------------------------------------------------------
        'SQL作成(更新対象伝票の取得)
        xSql = ""
        xSql = xSql & "SELECT S_売上伝票HF.企業CD"
        xSql = xSql & "     , S_売上伝票HF.企業伝票番号"
        xSql = xSql & "     , S_売上伝票MF.行番号"
        xSql = xSql & "     , S_売上伝票MF.出荷数量"
        xSql = xSql & "     , S_売上伝票MF.売上単価"
        xSql = xSql & "     , S_売上伝票MF.店舗売上単価"
        xSql = xSql & "     , WK_単価更新対象.単価"
        xSql = xSql & "     , IsNull(WK_食材.相場品区分, M_業者企業食材.相場品区分) AS 相場品区分"
        xSql = xSql & "     , CASE WHEN S_売上伝票HF.出荷日 < ISNULL(WK_食材.新消費税区分開始日,M_業者企業食材.新消費税区分開始日)"
        xSql = xSql & "         THEN IsNull(WK_食材.消費税区分, M_業者企業食材.消費税区分)"
        xSql = xSql & "         ELSE IsNull(WK_食材.新消費税区分, M_業者企業食材.新消費税区分)"
        xSql = xSql & "       END AS 消費税区分"
        xSql = xSql & "     , M_店舗.FC区分"
        xSql = xSql & "     , S_売上伝票HF.出荷日"
        xSql = xSql & "     , IsNull(WK_食材.諸口区分,M_業者企業食材.諸口区分) AS 諸口区分"
        xSql = xSql & "     , CASE WHEN WK_食材.新単価開始日 > S_売上伝票HF.出荷日"
        xSql = xSql & "            THEN WK_食材.店舗旧単価適用区分"
        xSql = xSql & "            ELSE WK_食材.店舗新単価適用区分"
        xSql = xSql & "        END AS 店舗単価適用区分"
        xSql = xSql & "     , CASE WHEN WK_食材.新単価開始日 > S_売上伝票HF.出荷日"
        xSql = xSql & "            THEN WK_食材.元店舗旧売価"
        xSql = xSql & "            ELSE WK_食材.元店舗新売価"
        xSql = xSql & "        END AS 元店舗売価 "
        xSql = xSql & "     , 0 AS 更新ﾌﾗｸﾞ"
        xSql = xSql & "     , ﾏｽﾀ単価"
        xSql = xSql & "     , CASE WHEN (M_店舗.FC区分 = 1) AND (VM_店舗仕入単価設定.UP率 Is Not Null)"
        xSql = xSql & "            THEN 1 ELSE 0 END AS 店舗仕入単価設定適用ﾌﾗｸﾞ"
        xSql = xSql & "     , CASE WHEN WK_食材.新単価開始日 > S_売上伝票HF.出荷日"
        xSql = xSql & "            THEN dbo.fn_GetTenpoShiireTanka(WK_単価更新対象.単価, WK_食材.店舗旧売価, M_店舗.FC区分, VM_店舗仕入単価設定.UP率, VM_店舗仕入単価設定.UP額, VM_店舗仕入単価端数設定.端数処理区分, VM_店舗仕入単価端数設定.端数桁数)"
        xSql = xSql & "            ELSE dbo.fn_GetTenpoShiireTanka(WK_単価更新対象.単価, WK_食材.店舗新売価, M_店舗.FC区分, VM_店舗仕入単価設定.UP率, VM_店舗仕入単価設定.UP額, VM_店舗仕入単価端数設定.端数処理区分, VM_店舗仕入単価端数設定.端数桁数)"
        xSql = xSql & "        END AS 元店舗売価 "
        xSql = xSql & "     , ISNULL(WK_食材.消費税率区分,M_業者企業食材.消費税率区分)"
        xSql = xSql & "     , S_売上伝票MF.消費税区分"
        xSql = xSql & "     , S_売上伝票MF.消費税率区分"
        xSql = xSql & "  FROM S_売上伝票HF"
        xSql = xSql & "  LEFT JOIN"
        xSql = xSql & "       S_売上伝票MF"
        xSql = xSql & "    ON S_売上伝票HF.企業CD = S_売上伝票MF.企業CD"
        xSql = xSql & "   AND S_売上伝票HF.企業伝票番号 = S_売上伝票MF.企業伝票番号"
        xSql = xSql & "  LEFT LOOP JOIN"
        xSql = xSql & "       VM_店舗使用食材一覧_2018 WK_食材"
        xSql = xSql & "    ON S_売上伝票HF.企業CD = WK_食材.企業CD"
        xSql = xSql & "   AND S_売上伝票HF.店舗CD = WK_食材.店舗CD"
        xSql = xSql & "   AND S_売上伝票MF.企業食材CD = WK_食材.企業食材CD"
        xSql = xSql & "   AND S_売上伝票HF.出荷日 >= WK_食材.開始日"
        xSql = xSql & "   AND S_売上伝票HF.出荷日 < WK_食材.終了日"
        xSql = xSql & "   AND S_売上伝票HF.仕入先CD = WK_食材.仕入先CD"
        xSql = xSql & "  LEFT JOIN"
        xSql = xSql & "       M_業者企業食材"
        xSql = xSql & "    ON S_売上伝票HF.企業CD = M_業者企業食材.企業CD"
        xSql = xSql & "   AND S_売上伝票HF.仕入先CD = M_業者企業食材.業者CD"
        xSql = xSql & "   AND S_売上伝票MF.企業食材CD = M_業者企業食材.企業食材CD"
        xSql = xSql & "   AND S_売上伝票MF.業者食材CD = M_業者企業食材.業者食材CD"
        xSql = xSql & "  LEFT JOIN"
        xSql = xSql & "       M_店舗"
        xSql = xSql & "    ON S_売上伝票HF.企業CD = M_店舗.企業CD"
        xSql = xSql & "   AND S_売上伝票HF.店舗CD = M_店舗.店舗CD"
        xSql = xSql & "  LEFT JOIN"
        xSql = xSql & "       S_仕入伝票HF "
        xSql = xSql & "    ON S_売上伝票HF.企業CD = S_仕入伝票HF.企業CD"
        xSql = xSql & "   AND S_売上伝票HF.企業伝票番号 = S_仕入伝票HF.企業伝票番号"
        xSql = xSql & "  LEFT JOIN"
        xSql = xSql & "       (SELECT 企業CD,仕入先CD,MAX(買掛締年月日) AS 締年月日 FROM S_買掛締F GROUP BY 企業CD,仕入先CD) WK_買掛締 "
        xSql = xSql & "    ON S_売上伝票HF.企業CD = WK_買掛締.企業CD"
        xSql = xSql & "   AND S_売上伝票HF.仕入先CD = WK_買掛締.仕入先CD"
        xSql = xSql & "  LEFT JOIN"
        xSql = xSql & "       (SELECT * FROM WJ_出荷単価一括更新 WHERE SESSIONID='" & apSessionId & "' AND 作成日時='" & apSyoriTime & "' AND 単価 Is Not Null) WK_単価更新対象"
        xSql = xSql & "    ON S_売上伝票HF.企業CD = WK_単価更新対象.企業CD"
        xSql = xSql & "   AND S_売上伝票HF.仕入先CD = WK_単価更新対象.仕入先CD"
        xSql = xSql & "   AND S_売上伝票HF.出荷日 = WK_単価更新対象.納品日"
        xSql = xSql & "   AND S_売上伝票MF.企業食材CD = WK_単価更新対象.企業食材CD"
        xSql = xSql & "   AND S_売上伝票MF.業者食材CD = WK_単価更新対象.業者食材CD"
        xSql = xSql & "  LEFT LOOP JOIN"
        xSql = xSql & "       VM_店舗仕入単価設定"
        xSql = xSql & "    ON S_売上伝票HF.企業CD = VM_店舗仕入単価設定.企業CD"
        xSql = xSql & "   AND S_売上伝票HF.店舗CD = VM_店舗仕入単価設定.店舗CD"
        xSql = xSql & "   AND S_売上伝票MF.企業食材CD = VM_店舗仕入単価設定.企業食材CD"
        xSql = xSql & "   AND S_売上伝票HF.出荷日 >= VM_店舗仕入単価設定.開始日"
        xSql = xSql & "   AND S_売上伝票HF.出荷日 < VM_店舗仕入単価設定.終了日"
        xSql = xSql & "   AND S_売上伝票HF.仕入先CD = VM_店舗仕入単価設定.仕入先CD"
        xSql = xSql & "  LEFT LOOP JOIN"
        xSql = xSql & "       VM_店舗仕入単価端数設定"
        xSql = xSql & "    ON S_売上伝票HF.企業CD = VM_店舗仕入単価端数設定.企業CD"
        xSql = xSql & "   AND S_売上伝票HF.店舗CD = VM_店舗仕入単価端数設定.店舗CD"
        xSql = xSql & " WHERE S_売上伝票HF.企業CD = " & apTaisyoDenp(COL_KIGYO, xIdx)
        xSql = xSql & "   AND S_売上伝票HF.企業伝票番号 = " & apTaisyoDenp(COL_DENP, xIdx)
        xSql = xSql & "   AND (   S_仕入伝票HF.精算仕入日 > WK_買掛締.締年月日"
        xSql = xSql & "        OR S_仕入伝票HF.精算仕入日 Is Null"
        xSql = xSql & "        OR WK_買掛締.締年月日 Is Null"
        xSql = xSql & "       )"
        'SQL実行
        xResult = cDaoSel2Mem(xSql, xUpdDenpMF())
        Select Case xResult
            Case SQL_NG
                Call csPutLog("afUpdDenp", dbErrDescription & "【SQL】" & xSql, "err_gjp130")
                Exit Function
            Case SQL_SUCCESS
                'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
                Call csPutLog("afUpdDenp", "対象伝票取得:企業(" & apTaisyoDenp(COL_KIGYO, xIdx) & "),伝票番号(" & apTaisyoDenp(COL_DENP, xIdx) & ")", "gjp130", CInt(apLogFlg))
                xUpdDenpFlg = True
                xLine = UBound(xUpdDenpMF, 2) + 1
                '伝票計算
                For xRow = 0 To UBound(xUpdDenpMF, 2)
                    If Not (IsNull(xUpdDenpMF(COL_NEWTAN, xRow)) Or xUpdDenpMF(COL_NEWTAN, xRow) = "") Then
                        
                        If apKousinKubun = 0 Then
                            '★通常更新の場合
                            
                            '入力した値がﾏｽﾀ単価と同一の場合、相場品以外の場合でも入出荷予定伝票を更新する
                            If xUpdDenpMF(COL_NEWTAN, xRow) = xUpdDenpMF(COL_MTANKA, xRow) Then
                                xNyusyukaUpdFlg = True
                            End If
                            
                            '単価の変更値をセット
                            xUpdDenpMF(COL_TANKA, xRow) = xUpdDenpMF(COL_NEWTAN, xRow)
                            
                            If CInt(xUpdDenpMF(COL_SYOKUTI, xRow)) = 1 Then
                                '諸口の場合
                                xUpdDenpMF(COL_TTANKA, xRow) = xUpdDenpMF(COL_NEWTAN, xRow)
                            End If
                            
                            'FCの場合店舗単価適用区分によって店舗単価算出 → 追加
                            If CInt(xUpdDenpMF(COL_FC, 0)) = 1 Then
                                If CInt(xUpdDenpMF(COL_TSTANKAFLAG, xRow)) = 1 Then
                                    '店舗仕入単価を利用
                                    xUpdDenpMF(COL_TTANKA, xRow) = CDbl(xUpdDenpMF(COL_TSTANKA, xRow))
                                Else
                                    '店舗単価適用区分=2:金額の場合、店舗金額は更新しない
                                    '①店舗単価適用区分=0:UP率(%)
                                    If CInt(xUpdDenpMF(COL_TTKBN, xRow)) = 0 Then
                                        xUpdDenpMF(COL_TTANKA, xRow) = afKetaSyori(CDbl(xUpdDenpMF(COL_NEWTAN, xRow)) * (1 + CDbl(xUpdDenpMF(COL_TTMOTO, xRow)) / 100), -1, 1)
                                    '②店舗単価適用区分=1:UP金額
                                    ElseIf CInt(xUpdDenpMF(COL_TTKBN, xRow)) = 1 Then
                                        xUpdDenpMF(COL_TTANKA, xRow) = afKetaSyori(CDbl(xUpdDenpMF(COL_NEWTAN, xRow)) + CDbl(xUpdDenpMF(COL_TTMOTO, xRow)), -1, 1)
                                    End If
                                End If
                            End If
                            
                        ElseIf apKousinKubun = 1 Then
                            '★マスタ単価反映の場合
                            
                            '伝票単価がマスタ単価と同じ場合、単価変更しない
                            If (xUpdDenpMF(COL_TANKA, xRow) = xUpdDenpMF(COL_NEWTAN, xRow) And _
                                xUpdDenpMF(COL_TTANKA, xRow) = xUpdDenpMF(COL_TSTANKA, xRow)) Then
                                xUpdDenpMF(COL_TFlg, xRow) = 0
                            Else
                                xUpdDenpMF(COL_TFlg, xRow) = 1
                            End If
                            
                            '単価の変更値をセット
                            If xUpdDenpMF(COL_TFlg, xRow) = 1 Then
                                '売上金額計算
                                xUpdDenpMF(COL_TANKA, xRow) = xUpdDenpMF(COL_NEWTAN, xRow)
                                
                                If CInt(xUpdDenpMF(COL_SYOKUTI, xRow)) = 1 Then
                                '諸口の場合
                                    xUpdDenpMF(COL_TTANKA, xRow) = xUpdDenpMF(COL_TTMOTO, xRow)
                                End If
                                
                                'FCの場合店舗単価適用区分によって店舗単価算出 → 追加
                                If CInt(xUpdDenpMF(COL_FC, 0)) = 1 Then
                                    xUpdDenpMF(COL_TTANKA, xRow) = CDbl(xUpdDenpMF(COL_TSTANKA, xRow))
                                End If
                            End If
                            
                            '単価変更しない場合でも税情報が伝票とマスタで異なる場合は更新対象とする
                            If xUpdDenpMF(COL_TFlg, xRow) = 0 Then
                                If (xUpdDenpMF(COL_MST_TAXKBN, xRow) <> xUpdDenpMF(COL_DEN_TAXKBN, xRow) Or _
                                    xUpdDenpMF(COL_MST_TAXRATEKBN, xRow) = xUpdDenpMF(COL_DEN_TAXRATEKBN, xRow)) Then
                                    xUpdDenpMF(COL_TFlg, xRow) = 1
                                End If
                            End If
                            
                        End If
                    End If
                Next
                
            Case Else
                '相場品ﾁｪｯｸ
                If CInt(apTaisyoDenp(2, xIdx)) <> 2 Then
                    apSoubaFlg = False
                End If
        End Select
        
        
        '------------------------------------------------------------
        ' 入出荷伝票の更新情報を取得
        '------------------------------------------------------------
        '↓未出荷データ再計算処理
        '対象伝票が相場品の場合　または　M_企業仕入先.ﾏｽﾀ単価自動反映区分=1の場合 更新処理を行う
        If apSoubaFlg = True Or agintMasutaAutoKubun = 1 Then
            'SQL作成(更新対象伝票_入出荷予定の取得)
            xSql = ""
            xSql = xSql & "SELECT S_入出荷予定伝票HF.企業CD"
            xSql = xSql & "     , S_入出荷予定伝票HF.企業伝票番号"
            xSql = xSql & "     , S_入出荷予定伝票MF.行番号"
            xSql = xSql & "     , S_入出荷予定伝票MF.出荷数量"
            xSql = xSql & "     , S_入出荷予定伝票MF.仕入単価"
            xSql = xSql & "     , S_入出荷予定伝票MF.店舗仕入単価"
            xSql = xSql & "     , WK_単価更新対象.単価"
            xSql = xSql & "     , IsNull(WK_食材.相場品区分, M_業者企業食材.相場品区分) AS 相場品区分"
            xSql = xSql & "     , CASE WHEN S_入出荷予定伝票HF.仕入日 < ISNULL(WK_食材.新消費税区分開始日,M_業者企業食材.新消費税区分開始日)"
            xSql = xSql & "            THEN IsNull(WK_食材.消費税区分, M_業者企業食材.消費税区分)"
            xSql = xSql & "            ELSE IsNull(WK_食材.新消費税区分, M_業者企業食材.新消費税区分)"
            xSql = xSql & "        END AS 消費税区分"
            xSql = xSql & "     , M_店舗.FC区分"
            xSql = xSql & "     , S_入出荷予定伝票HF.仕入日"
            xSql = xSql & "     , IsNull(WK_食材.諸口区分,M_業者企業食材.諸口区分) AS 諸口区分"
            xSql = xSql & "     , CASE WHEN WK_食材.新単価開始日 > S_入出荷予定伝票HF.仕入日"
            xSql = xSql & "            THEN WK_食材.店舗旧単価適用区分"
            xSql = xSql & "            ELSE WK_食材.店舗新単価適用区分"
            xSql = xSql & "        END AS 店舗単価適用区分"
            xSql = xSql & "     , CASE WHEN WK_食材.新単価開始日 > S_入出荷予定伝票HF.仕入日"
            xSql = xSql & "            THEN WK_食材.元店舗旧売価"
            xSql = xSql & "            ELSE WK_食材.元店舗新売価"
            xSql = xSql & "        END AS 元店舗売価"
            xSql = xSql & "     , 0 AS 更新ﾌﾗｸﾞ"
            xSql = xSql & "     , ﾏｽﾀ単価"
            xSql = xSql & "     , CASE WHEN (M_店舗.FC区分 = 1) AND (VM_店舗仕入単価設定.UP率 Is Not Null)"
            xSql = xSql & "            THEN 1 ELSE 0 END AS 店舗仕入単価設定適用ﾌﾗｸﾞ"
            xSql = xSql & "     , CASE WHEN WK_食材.新単価開始日 > S_入出荷予定伝票HF.仕入日"
            xSql = xSql & "            THEN dbo.fn_GetTenpoShiireTanka(WK_単価更新対象.単価, WK_食材.店舗旧売価, M_店舗.FC区分, VM_店舗仕入単価設定.UP率, VM_店舗仕入単価設定.UP額, VM_店舗仕入単価端数設定.端数処理区分, VM_店舗仕入単価端数設定.端数桁数)"
            xSql = xSql & "            ELSE dbo.fn_GetTenpoShiireTanka(WK_単価更新対象.単価, WK_食材.店舗新売価, M_店舗.FC区分, VM_店舗仕入単価設定.UP率, VM_店舗仕入単価設定.UP額, VM_店舗仕入単価端数設定.端数処理区分, VM_店舗仕入単価端数設定.端数桁数)"
            xSql = xSql & "        END AS 店舗仕入単価"
            xSql = xSql & "     , ISNULL(WK_食材.消費税率区分,M_業者企業食材.消費税率区分)"
            xSql = xSql & "     , S_入出荷予定伝票MF.消費税区分"
            xSql = xSql & "     , S_入出荷予定伝票MF.消費税率区分"
            xSql = xSql & "  FROM S_入出荷予定伝票HF"
            xSql = xSql & "  LEFT JOIN"
            xSql = xSql & "       S_入出荷予定伝票MF "
            xSql = xSql & "    ON S_入出荷予定伝票HF.企業CD=S_入出荷予定伝票MF.企業CD"
            xSql = xSql & "   AND S_入出荷予定伝票HF.企業伝票番号=S_入出荷予定伝票MF.企業伝票番号"
            xSql = xSql & "  LEFT LOOP JOIN"
            xSql = xSql & "       VM_店舗使用食材一覧_2018 WK_食材"
            xSql = xSql & "    ON S_入出荷予定伝票HF.企業CD = WK_食材.企業CD"
            xSql = xSql & "   AND S_入出荷予定伝票HF.店舗CD = WK_食材.店舗CD"
            xSql = xSql & "   AND S_入出荷予定伝票MF.企業食材CD = WK_食材.企業食材CD"
            xSql = xSql & "   AND S_入出荷予定伝票HF.仕入日 >= WK_食材.開始日"
            xSql = xSql & "   AND S_入出荷予定伝票HF.仕入日 < WK_食材.終了日"
            xSql = xSql & "   AND S_入出荷予定伝票HF.仕入先CD = WK_食材.仕入先CD"
            xSql = xSql & "  LEFT JOIN"
            xSql = xSql & "       M_業者企業食材"
            xSql = xSql & "    ON S_入出荷予定伝票HF.企業CD=M_業者企業食材.企業CD"
            xSql = xSql & "   AND S_入出荷予定伝票HF.仕入先CD=M_業者企業食材.業者CD"
            xSql = xSql & "   AND S_入出荷予定伝票MF.企業食材CD=M_業者企業食材.企業食材CD"
            xSql = xSql & "   AND S_入出荷予定伝票MF.業者食材CD=M_業者企業食材.業者食材CD"
            xSql = xSql & "  LEFT JOIN"
            xSql = xSql & "       M_店舗"
            xSql = xSql & "    ON S_入出荷予定伝票HF.企業CD=M_店舗.企業CD"
            xSql = xSql & "   AND S_入出荷予定伝票HF.店舗CD=M_店舗.店舗CD"
            xSql = xSql & "  LEFT JOIN"
            xSql = xSql & "       S_仕入伝票HF "
            xSql = xSql & "    ON S_入出荷予定伝票HF.企業CD=S_仕入伝票HF.企業CD"
            xSql = xSql & "   AND S_入出荷予定伝票HF.企業伝票番号=S_仕入伝票HF.企業伝票番号"
            xSql = xSql & "  LEFT JOIN"
            xSql = xSql & "       (SELECT 企業CD,仕入先CD,MAX(買掛締年月日) AS 締年月日 FROM S_買掛締F GROUP BY 企業CD,仕入先CD) WK_買掛締 "
            xSql = xSql & "    ON S_入出荷予定伝票HF.企業CD=WK_買掛締.企業CD"
            xSql = xSql & "   AND S_入出荷予定伝票HF.仕入先CD=WK_買掛締.仕入先CD"
            xSql = xSql & "  LEFT JOIN"
            xSql = xSql & "       (SELECT * FROM WJ_出荷単価一括更新 WHERE SESSIONID='" & apSessionId & "' AND 作成日時='" & apSyoriTime & "' AND 単価 Is Not Null) WK_単価更新対象"
            xSql = xSql & "    ON S_入出荷予定伝票HF.企業CD=WK_単価更新対象.企業CD"
            xSql = xSql & "   AND S_入出荷予定伝票HF.仕入先CD=WK_単価更新対象.仕入先CD"
            xSql = xSql & "   AND S_入出荷予定伝票HF.仕入日=WK_単価更新対象.納品日"
            xSql = xSql & "   AND S_入出荷予定伝票MF.企業食材CD=WK_単価更新対象.企業食材CD"
            xSql = xSql & "   AND S_入出荷予定伝票MF.業者食材CD=WK_単価更新対象.業者食材CD"
            xSql = xSql & "  LEFT LOOP JOIN"
            xSql = xSql & "       VM_店舗仕入単価設定"
            xSql = xSql & "    ON S_入出荷予定伝票HF.企業CD = VM_店舗仕入単価設定.企業CD"
            xSql = xSql & "   AND S_入出荷予定伝票HF.店舗CD = VM_店舗仕入単価設定.店舗CD"
            xSql = xSql & "   AND S_入出荷予定伝票MF.企業食材CD = VM_店舗仕入単価設定.企業食材CD"
            xSql = xSql & "   AND S_入出荷予定伝票HF.仕入日 >= VM_店舗仕入単価設定.開始日"
            xSql = xSql & "   AND S_入出荷予定伝票HF.仕入日 < VM_店舗仕入単価設定.終了日"
            xSql = xSql & "   AND S_入出荷予定伝票HF.仕入先CD = VM_店舗仕入単価設定.仕入先CD"
            xSql = xSql & "  LEFT LOOP JOIN"
            xSql = xSql & "       VM_店舗仕入単価端数設定"
            xSql = xSql & "    ON S_入出荷予定伝票HF.企業CD = VM_店舗仕入単価端数設定.企業CD"
            xSql = xSql & "   AND S_入出荷予定伝票HF.店舗CD = VM_店舗仕入単価端数設定.店舗CD"
            xSql = xSql & " WHERE S_入出荷予定伝票HF.企業CD=" & apTaisyoDenp(COL_KIGYO, xIdx)
            xSql = xSql & "   AND S_入出荷予定伝票HF.企業伝票番号=" & apTaisyoDenp(COL_DENP, xIdx)
            xSql = xSql & "   AND (S_仕入伝票HF.精算仕入日>WK_買掛締.締年月日 OR S_仕入伝票HF.精算仕入日 Is Null OR WK_買掛締.締年月日 Is Null)"
            'SQL実行
            xResult = cDaoSel2Mem(xSql, xUpdNDenpMF())
            Select Case xResult
            Case SQL_NG
                Call csPutLog("afUpdDenp", dbErrDescription & "【SQL】" & xSql, "err_gjp130")
                Exit Function
            Case SQL_SUCCESS
                xUpdNDenpFlg = True
                xLine = UBound(xUpdNDenpMF, 2) + 1
               '伝票計算
                For xRow = 0 To UBound(xUpdNDenpMF, 2)
                    If Not (IsNull(xUpdNDenpMF(COL_NEWTAN, xRow)) Or xUpdNDenpMF(COL_NEWTAN, xRow) = "") Then
                        
                        If (CInt(xUpdNDenpMF(COL_SOUBA, xRow)) = 2 And apKousinKubun = 0) Or _
                           (xNyusyukaUpdFlg = True And apKousinKubun = 0) Then
                            '★相場品かつ通常更新の場合 または 通常品で入力単価とマスタ単価が同じ場合
                            
                            '単価の変更値をセット
                            xUpdNDenpMF(COL_TANKA, xRow) = xUpdNDenpMF(COL_NEWTAN, xRow)
                            
                            If CInt(xUpdNDenpMF(COL_SYOKUTI, xRow)) = 1 Then
                                '諸口の場合
                                xUpdNDenpMF(COL_TTANKA, xRow) = xUpdNDenpMF(COL_NEWTAN, xRow)
                            End If
                            
                            'FCの場合店舗単価適用区分によって店舗単価算出 → 追加
                            If CInt(xUpdNDenpMF(COL_FC, xRow)) = 1 Then
                                If CInt(xUpdNDenpMF(COL_TSTANKAFLAG, xRow)) = 1 Then
                                    '店舗仕入単価を利用
                                    xUpdNDenpMF(COL_TTANKA, xRow) = CDbl(xUpdNDenpMF(COL_TSTANKA, xRow))
                                Else
                                    '店舗単価適用区分=2:金額の場合、店舗金額は更新しない
                                    '①店舗単価適用区分=0:UP率(%)
                                    If CInt(xUpdNDenpMF(COL_TTKBN, xRow)) = 0 Then
                                        xUpdNDenpMF(COL_TTANKA, xRow) = afKetaSyori(CDbl(xUpdNDenpMF(COL_NEWTAN, xRow)) * (1 + CDbl(xUpdNDenpMF(COL_TTMOTO, xRow)) / 100), -1, 1)
                                    '②店舗単価適用区分=1:UP金額
                                    ElseIf CInt(xUpdNDenpMF(COL_TTKBN, xRow)) = 1 Then
                                        xUpdNDenpMF(COL_TTANKA, xRow) = afKetaSyori(CDbl(xUpdNDenpMF(COL_NEWTAN, xRow)) + CDbl(xUpdNDenpMF(COL_TTMOTO, xRow)), -1, 1)
                                    End If
                                End If
                            End If
                         
                         ElseIf apKousinKubun = 1 And (agintMasutaAutoKubun = 1 Or CInt(xUpdNDenpMF(COL_SOUBA, xRow)) = 2) Then
                            '★マスタ更新かつマスタ単価自動反映区分=1または相場品の場合
                             
                            '伝票単価がマスタ単価と同じ場合、単価変更しない
                            If CInt(xUpdNDenpMF(COL_TSTANKAFLAG, xRow)) = 1 Then
                                If (xUpdNDenpMF(COL_TANKA, xRow) = xUpdNDenpMF(COL_NEWTAN, xRow) And _
                                    xUpdNDenpMF(COL_TTANKA, xRow) = xUpdNDenpMF(COL_TSTANKA, xRow)) Then
                                    xUpdNDenpMF(COL_TFlg, xRow) = 0
                                Else
                                    xUpdNDenpMF(COL_TFlg, xRow) = 1
                                End If
                            Else
                                If (xUpdNDenpMF(COL_TANKA, xRow) = xUpdNDenpMF(COL_NEWTAN, xRow) And _
                                    xUpdNDenpMF(COL_TTANKA, xRow) = xUpdNDenpMF(COL_TTMOTO, xRow)) Then
                                    xUpdNDenpMF(COL_TFlg, xRow) = 0
                                Else
                                    xUpdNDenpMF(COL_TFlg, xRow) = 1
                                End If
                            End If
                            
                            '単価の変更値をセット
                            If xUpdNDenpMF(COL_TFlg, xRow) = 1 Then
                                xUpdNDenpMF(COL_TANKA, xRow) = xUpdNDenpMF(COL_NEWTAN, xRow)
                                
                                If CInt(xUpdNDenpMF(COL_SYOKUTI, xRow)) = 1 Then
                                '諸口の場合
                                    xUpdNDenpMF(COL_TTANKA, xRow) = xUpdNDenpMF(COL_TTMOTO, xRow)
                                End If
                                
                                'FCの場合店舗単価適用区分によって店舗単価算出
                                If CInt(xUpdNDenpMF(COL_FC, xRow)) = 1 Then
                                    If CInt(xUpdNDenpMF(COL_TSTANKAFLAG, xRow)) = 1 Then
                                        '店舗仕入単価を利用
                                        xUpdNDenpMF(COL_TTANKA, xRow) = CDbl(xUpdNDenpMF(COL_TSTANKA, xRow))
                                    Else
                                        '①店舗単価適用区分=0:UP率(%)
                                        If CInt(xUpdNDenpMF(COL_TTKBN, xRow)) = 0 Then
                                            xUpdNDenpMF(COL_TTANKA, xRow) = CDbl(xUpdNDenpMF(COL_NEWTAN, xRow)) * (1 + CDbl(xUpdNDenpMF(COL_TTMOTO, xRow)) / 100)
                                        '②店舗単価適用区分=1:UP金額
                                        ElseIf CInt(xUpdNDenpMF(COL_TTKBN, xRow)) = 1 Then
                                            xUpdNDenpMF(COL_TTANKA, xRow) = CDbl(xUpdNDenpMF(COL_NEWTAN, xRow)) + CDbl(xUpdNDenpMF(COL_TTMOTO, xRow))
                                        '③店舗単価適用区分=2:金額
                                        ElseIf CInt(xUpdNDenpMF(COL_TTKBN, xRow)) = 2 Then
                                            xUpdNDenpMF(COL_TTANKA, xRow) = CDbl(xUpdNDenpMF(COL_TTMOTO, xRow))
                                        End If
                                    End If
                                End If
                            End If
                            
                            '単価変更しない場合でも税情報が伝票とマスタで異なる場合は更新対象とする
                            If xUpdNDenpMF(COL_TFlg, xRow) = 0 Then
                                If (xUpdNDenpMF(COL_MST_TAXKBN, xRow) <> xUpdNDenpMF(COL_DEN_TAXKBN, xRow) Or _
                                    xUpdNDenpMF(COL_MST_TAXRATEKBN, xRow) = xUpdNDenpMF(COL_DEN_TAXRATEKBN, xRow)) Then
                                    xUpdNDenpMF(COL_TFlg, xRow) = 1
                                End If
                            End If
                            
                        End If
                    End If
                    
                Next
                
            End Select
        End If
        
        
        
        
        '------------------------------------------------------------
        ' ワークテーブルの単価更新
        '------------------------------------------------------------
        apUpdCnt = 0
        If xUpdDenpFlg = True Then
            For xRow = 0 To UBound(xUpdDenpMF, 2)
                'MF(通常更新 または ﾏｽﾀ単価反映で更新対象がある場合)
                If apKousinKubun = 0 Or (apKousinKubun = 1 And xUpdDenpMF(COL_TFlg, xRow) = 1) Then
                    apUpdCnt = 1
                    xSql = ""
                    xSql = xSql & "UPDATE W_消費税計算_伝票単位MF"
                    xSql = xSql & "   SET IN_単価 = " & xUpdDenpMF(COL_TANKA, xRow)
                    If CInt(xUpdDenpMF(COL_FC, 0)) = 1 Then
                        xSql = xSql & "     , IN_店舗単価 = " & xUpdDenpMF(COL_TTANKA, xRow)
                    Else
                        xSql = xSql & "     , IN_店舗単価 = " & xUpdDenpMF(COL_TANKA, xRow)
                    End If
                    xSql = xSql & "     , IN_消費税区分 = " & xUpdDenpMF(COL_MST_TAXKBN, xRow)
                    xSql = xSql & "     , IN_消費税率区分 = " & xUpdDenpMF(COL_MST_TAXRATEKBN, xRow)
                    xSql = xSql & " WHERE IN_企業CD       = " & apTaisyoDenp(COL_KIGYO, xIdx)
                    xSql = xSql & "   AND IN_企業伝票番号 = " & apTaisyoDenp(COL_DENP, xIdx)
                    xSql = xSql & "   AND IN_伝票種類区分 = 2" '売上伝票
                    xSql = xSql & "   AND IN_行番号       = " & xUpdDenpMF(COL_LINE, xRow)
                    xSql = xSql & "   AND 作成日時 = '" & apSyoriTime & "'"
                    xSql = xSql & "   AND AspitID  = '" & apSessionId & "'"
                    'SQL実行
                    adoConn.Execute xSql
                End If
            Next
            
            '更新対象の存在チェック
            xUpdDenpFlg = (apUpdCnt = 1)
            
        End If
        
        apUpdCnt = 0
        If xUpdNDenpFlg = True Then
            For xRow = 0 To UBound(xUpdNDenpMF, 2)
                'MF(通常更新で相場品の場合 または 通常更新で入力値がﾏｽﾀ単価と同一の場合 または ﾏｽﾀ単価反映で更新対象がある場合)
                If (apKousinKubun = 0 And CInt(xUpdNDenpMF(COL_SOUBA, xRow)) = 2) Or _
                   (apKousinKubun = 0 And xNyusyukaUpdFlg = True) Or _
                   (apKousinKubun = 1 And xUpdNDenpMF(COL_TFlg, xRow) = 1) Then
                    apUpdCnt = 1
                    xSql = ""
                    xSql = xSql & "UPDATE W_消費税計算_伝票単位MF"
                    xSql = xSql & "   SET IN_単価 = " & xUpdNDenpMF(COL_TANKA, xRow)
                    If CInt(xUpdNDenpMF(COL_FC, 0)) = 1 Then
                        xSql = xSql & "     , IN_店舗単価 = " & xUpdNDenpMF(COL_TTANKA, xRow)
                    Else
                        xSql = xSql & "     , IN_店舗単価 = " & xUpdNDenpMF(COL_TANKA, xRow)
                    End If
                    xSql = xSql & "     , IN_消費税区分 = " & xUpdNDenpMF(COL_MST_TAXKBN, xRow)
                    xSql = xSql & "     , IN_消費税率区分 = " & xUpdNDenpMF(COL_MST_TAXRATEKBN, xRow)
                    xSql = xSql & " WHERE IN_企業CD       = " & apTaisyoDenp(COL_KIGYO, xIdx)
                    xSql = xSql & "   AND IN_企業伝票番号 = " & apTaisyoDenp(COL_DENP, xIdx)
                    xSql = xSql & "   AND IN_伝票種類区分 = 1" '入出荷予定伝票
                    xSql = xSql & "   AND IN_行番号       = " & xUpdNDenpMF(COL_LINE, xRow)
                    xSql = xSql & "   AND 作成日時 = '" & apSyoriTime & "'"
                    xSql = xSql & "   AND AspitID  = '" & apSessionId & "'"
                    'SQL実行
                    adoConn.Execute xSql
                End If
            Next
            
            '更新対象の存在チェック
            xUpdNDenpFlg = (apUpdCnt = 1)
            
        End If
        
        '最終的に更新対象が無ければ次ループに進む
        If xUpdDenpFlg = False And xUpdNDenpFlg = False Then
            GoTo continue
        End If
        
        '------------------------------------------------------------
        ' 違算チェック対象ワークに登録
        '------------------------------------------------------------
        If xUpdDenpFlg = True Then
            xSql = ""
            xSql = xSql & " INSERT INTO [W_違算チェック_対象伝票] ( "
            xSql = xSql & "     [作成日時] "
            xSql = xSql & "   , [AspitID] "
            xSql = xSql & "   , [企業CD] "
            xSql = xSql & "   , [企業伝票番号] "
            xSql = xSql & " ) "
            xSql = xSql & " VALUES( "
            xSql = xSql & "     '" & apSyoriTime & "'"
            xSql = xSql & "   , '" & apSessionId & "'"
            xSql = xSql & "   , " & apTaisyoDenp(COL_KIGYO, xIdx)
            xSql = xSql & "   , " & apTaisyoDenp(COL_DENP, xIdx)
            xSql = xSql & " ) "
            If cAdoExecSql(xSql, False) = False Then
                Call csPutLog("afUpdDenp", dbErrDescription & " SQL:" & xSql, "err_gjp130")
                Exit Function
            End If
        End If
        
        '------------------------------------------------------------
        ' 消費税計算処理の実行
        '------------------------------------------------------------
        
        Set xObjCommand = CreateObject("ADODB.Command")
    
        'W_消費税計算_伝票単位HF/W_消費税計算_伝票単位MF更新
        With xObjCommand
            'ｺﾈｸﾄ
            Set .ActiveConnection = adoConn
            'TimeOut時間の設定
            .CommandTimeout = TIME_OUT
            'ｺﾏﾝﾄﾞﾀｲﾌﾟをｽﾄｱﾄﾞに設定
            .CommandType = 4
            'ｽﾄｱﾄﾞ名設定
            .CommandText = "PW_消費税計算_伝票単位"
            'ﾊﾟﾗﾒｰﾀ設定
            .Parameters.Append .CreateParameter("Return_Value", adInteger, 4)                   '結果戻り値
            .Parameters.Append .CreateParameter("CreateDateTime", adVarChar, adParamInput, 19, apSyoriTime)  '作成日時
            .Parameters.Append .CreateParameter("AspitID", adVarChar, adParamInput, 60, apSessionId)     'AspitID
            
            '実行
            .Execute
        End With
            
        'ｴﾗｰｺｰﾄﾞｾｯﾄ
        xErrCd = xObjCommand.Parameters("Return_Value").Value
    
        'ｴﾗｰﾁｪｯｸ
        If xErrCd <> 0 Then
            Call csPutLog("afUpdDenp", dbErrDescription & " SQL:" & xSql, "err_gjp130")
            Exit Function
        End If
        
        
        '▼▼▼ トランザクション開始 ▼▼▼
        adoConn.BeginTrans
        xTran = True
        xNow = Format(Now, "yyyy/mm/dd hh:nn:ss")
        
        '------------------------------------------------------------
        ' 売上伝票の更新
        '------------------------------------------------------------
        If xUpdDenpFlg = True Then
            '○S_売上伝票MF
            xSql = ""
            xSql = xSql & " UPDATE [S_売上伝票MF]"
            xSql = xSql & "    SET "
            xSql = xSql & "        [S_売上伝票MF].[売上単価] = [W_消費税計算_伝票単位MF].[IN_単価]"
            xSql = xSql & "        ,[S_売上伝票MF].[売上金額] = [W_消費税計算_伝票単位MF].[OUT_仕入金額]"
            xSql = xSql & "        ,[S_売上伝票MF].[店舗売上単価] = [W_消費税計算_伝票単位MF].[IN_店舗単価]"
            xSql = xSql & "        ,[S_売上伝票MF].[店舗売上金額] = [W_消費税計算_伝票単位MF].[OUT_店舗仕入金額]"
            xSql = xSql & "        ,[S_売上伝票MF].[消費税区分] = [W_消費税計算_伝票単位MF].[IN_消費税区分]"
            xSql = xSql & "        ,[S_売上伝票MF].[消費税率区分] = [W_消費税計算_伝票単位MF].[IN_消費税率区分]"
            xSql = xSql & "        ,[S_売上伝票MF].[店舗税抜単価] = [W_消費税計算_伝票単位MF].[OUT_店舗税抜単価]"
            xSql = xSql & "        ,[S_売上伝票MF].[税抜単価] = [W_消費税計算_伝票単位MF].[OUT_税抜単価]"
            xSql = xSql & "        ,[S_売上伝票MF].[店舗単価消費税] = [W_消費税計算_伝票単位MF].[OUT_店舗単価消費税]"
            xSql = xSql & "        ,[S_売上伝票MF].[単価消費税] = [W_消費税計算_伝票単位MF].[OUT_単価消費税]"
            xSql = xSql & "        ,[S_売上伝票MF].[ﾕｰｻﾞID] = 'gjp130'"
            xSql = xSql & "        ,[S_売上伝票MF].[更新日付] = '" & xNow & "'"
            xSql = xSql & "   FROM [S_売上伝票MF] WITH(NOLOCK)"
            xSql = xSql & "  INNER JOIN [W_消費税計算_伝票単位MF] WITH(NOLOCK)"
            xSql = xSql & "     ON [S_売上伝票MF].[企業CD] = [W_消費税計算_伝票単位MF].[IN_企業CD]"
            xSql = xSql & "    AND [S_売上伝票MF].[企業伝票番号] = [W_消費税計算_伝票単位MF].[IN_企業伝票番号]"
            xSql = xSql & "    AND [S_売上伝票MF].[行番号] = [W_消費税計算_伝票単位MF].[IN_行番号]"
            xSql = xSql & "  WHERE [W_消費税計算_伝票単位MF].[作成日時] = '" & apSyoriTime & "'"
            xSql = xSql & "    AND [W_消費税計算_伝票単位MF].[AspitID] = '" & apSessionId & "'"
            xSql = xSql & "    AND [W_消費税計算_伝票単位MF].[IN_伝票種類区分] = 2" '売上伝票
            adoConn.Execute xSql
            
            '○S_売上伝票HF
            xSql = ""
            xSql = xSql & " UPDATE [S_売上伝票HF]"
            xSql = xSql & "    SET "
            xSql = xSql & "        [S_売上伝票HF].[旧税率ﾌﾗｸﾞ] = [W_消費税計算_伝票単位HF].[OUT_旧税率ﾌﾗｸﾞ]"
            xSql = xSql & "        ,[S_売上伝票HF].[店舗伝票合計金額] = [W_消費税計算_伝票単位HF].[OUT_店舗伝票合計金額]"
            xSql = xSql & "        ,[S_売上伝票HF].[店舗伝票外税対象金額] = [W_消費税計算_伝票単位HF].[OUT_店舗伝票外税対象金額]"
            xSql = xSql & "        ,[S_売上伝票HF].[店舗伝票外税対象金額_標準税率対象] = [W_消費税計算_伝票単位HF].[OUT_店舗伝票外税対象金額_標準税率対象]"
            xSql = xSql & "        ,[S_売上伝票HF].[店舗伝票外税対象金額_軽減税率対象] = [W_消費税計算_伝票単位HF].[OUT_店舗伝票外税対象金額_軽減税率対象]"
            xSql = xSql & "        ,[S_売上伝票HF].[店舗伝票外税消費税金額] = [W_消費税計算_伝票単位HF].[OUT_店舗伝票外税消費税金額]"
            xSql = xSql & "        ,[S_売上伝票HF].[店舗伝票外税消費税金額_標準税率対象] = [W_消費税計算_伝票単位HF].[OUT_店舗伝票外税消費税金額_標準税率対象]"
            xSql = xSql & "        ,[S_売上伝票HF].[店舗伝票外税消費税金額_軽減税率対象] = [W_消費税計算_伝票単位HF].[OUT_店舗伝票外税消費税金額_軽減税率対象]"
            xSql = xSql & "        ,[S_売上伝票HF].[伝票合計金額] = [W_消費税計算_伝票単位HF].[OUT_伝票合計金額]"
            xSql = xSql & "        ,[S_売上伝票HF].[伝票外税対象金額] = [W_消費税計算_伝票単位HF].[OUT_伝票外税対象金額]"
            xSql = xSql & "        ,[S_売上伝票HF].[伝票外税対象金額_標準税率対象] = [W_消費税計算_伝票単位HF].[OUT_伝票外税対象金額_標準税率対象]"
            xSql = xSql & "        ,[S_売上伝票HF].[伝票外税対象金額_軽減税率対象] = [W_消費税計算_伝票単位HF].[OUT_伝票外税対象金額_軽減税率対象]"
            xSql = xSql & "        ,[S_売上伝票HF].[伝票外税消費税金額] = [W_消費税計算_伝票単位HF].[OUT_伝票外税消費税金額]"
            xSql = xSql & "        ,[S_売上伝票HF].[伝票外税消費税金額_標準税率対象] = [W_消費税計算_伝票単位HF].[OUT_伝票外税消費税金額_標準税率対象]"
            xSql = xSql & "        ,[S_売上伝票HF].[伝票外税消費税金額_軽減税率対象] = [W_消費税計算_伝票単位HF].[OUT_伝票外税消費税金額_軽減税率対象]"
            xSql = xSql & "        ,[S_売上伝票HF].[ﾕｰｻﾞID] = 'gjp130'"
            xSql = xSql & "        ,[S_売上伝票HF].[更新日付] = '" & xNow & "'"
            xSql = xSql & "   FROM [S_売上伝票HF] WITH(NOLOCK)"
            xSql = xSql & "  INNER JOIN [W_消費税計算_伝票単位HF] WITH(NOLOCK)"
            xSql = xSql & "     ON [S_売上伝票HF].[企業CD] = [W_消費税計算_伝票単位HF].[IN_企業CD]"
            xSql = xSql & "    AND [S_売上伝票HF].[企業伝票番号] = [W_消費税計算_伝票単位HF].[IN_企業伝票番号]"
            xSql = xSql & "  WHERE [W_消費税計算_伝票単位HF].[作成日時] = '" & apSyoriTime & "'"
            xSql = xSql & "    AND [W_消費税計算_伝票単位HF].[AspitID] = '" & apSessionId & "'"
            xSql = xSql & "    AND [W_消費税計算_伝票単位HF].[IN_伝票種類区分] = 2" '売上伝票
            adoConn.Execute xSql
        
            '○S_売上伝票ｻﾌﾞHF
            xSql = ""
            xSql = xSql & " MERGE [S_売上伝票ｻﾌﾞHF]"
            xSql = xSql & " USING ("
            xSql = xSql & "    SELECT"
            xSql = xSql & "      [W_消費税計算_伝票単位HF].[IN_企業CD] AS [企業CD]"
            xSql = xSql & "      , [W_消費税計算_伝票単位HF].[IN_企業伝票番号] AS [企業伝票番号]"
            xSql = xSql & "      , [W_消費税計算_伝票単位HF].[OUT_消費税率] AS [消費税率]"
            xSql = xSql & "      , [W_消費税計算_伝票単位HF].[OUT_消費税率_軽減] AS [消費税率_軽減]"
            xSql = xSql & "      , [W_消費税計算_伝票単位HF].[OUT_店舗伝票内税対象金額] AS [店舗伝票内税対象金額]"
            xSql = xSql & "      , [W_消費税計算_伝票単位HF].[OUT_店舗伝票内税対象金額_標準税率対象] AS [店舗伝票内税対象金額_標準税率対象]"
            xSql = xSql & "      , [W_消費税計算_伝票単位HF].[OUT_店舗伝票内税対象金額_軽減税率対象] AS [店舗伝票内税対象金額_軽減税率対象]"
            xSql = xSql & "      , [W_消費税計算_伝票単位HF].[OUT_店舗伝票内税消費税金額] AS [店舗伝票内税消費税金額]"
            xSql = xSql & "      , [W_消費税計算_伝票単位HF].[OUT_店舗伝票内税消費税金額_標準税率対象] AS [店舗伝票内税消費税金額_標準税率対象]"
            xSql = xSql & "      , [W_消費税計算_伝票単位HF].[OUT_店舗伝票内税消費税金額_軽減税率対象] AS [店舗伝票内税消費税金額_軽減税率対象]"
            xSql = xSql & "      , [W_消費税計算_伝票単位HF].[OUT_店舗伝票非課税対象金額] AS [店舗伝票非課税対象金額]"
            xSql = xSql & "      , [W_消費税計算_伝票単位HF].[OUT_伝票内税対象金額] AS [伝票内税対象金額]"
            xSql = xSql & "      , [W_消費税計算_伝票単位HF].[OUT_伝票内税対象金額_標準税率対象] AS [伝票内税対象金額_標準税率対象]"
            xSql = xSql & "      , [W_消費税計算_伝票単位HF].[OUT_伝票内税対象金額_軽減税率対象] AS [伝票内税対象金額_軽減税率対象]"
            xSql = xSql & "      , [W_消費税計算_伝票単位HF].[OUT_伝票内税消費税金額] AS [伝票内税消費税金額]"
            xSql = xSql & "      , [W_消費税計算_伝票単位HF].[OUT_伝票内税消費税金額_標準税率対象] AS [伝票内税消費税金額_標準税率対象]"
            xSql = xSql & "      , [W_消費税計算_伝票単位HF].[OUT_伝票内税消費税金額_軽減税率対象] AS [伝票内税消費税金額_軽減税率対象]"
            xSql = xSql & "      , [W_消費税計算_伝票単位HF].[OUT_伝票非課税対象金額] AS [伝票非課税対象金額]"
            xSql = xSql & "      , 'gjp130' AS [ﾕｰｻﾞID]"
            xSql = xSql & "      , '" & xNow & "' AS [更新日付]"
            xSql = xSql & "    FROM"
            xSql = xSql & "      [W_消費税計算_伝票単位HF] WITH (NOLOCK)"
            xSql = xSql & "    WHERE"
            xSql = xSql & "      [W_消費税計算_伝票単位HF].[作成日時] = '" & apSyoriTime & "'"
            xSql = xSql & "      AND [W_消費税計算_伝票単位HF].[AspitID] = '" & apSessionId & "'"
            xSql = xSql & "      AND [W_消費税計算_伝票単位HF].[IN_伝票種類区分] = 2" '売上伝票
            xSql = xSql & "  ) AS WORK"
            xSql = xSql & "    ON WORK.[企業CD] = [S_売上伝票ｻﾌﾞHF].[企業CD]"
            xSql = xSql & "    AND WORK.[企業伝票番号] = [S_売上伝票ｻﾌﾞHF].[企業伝票番号] "
            xSql = xSql & " WHEN MATCHED THEN "
            xSql = xSql & "       UPDATE SET"
            xSql = xSql & "         [消費税率] = WORK.[消費税率]"
            xSql = xSql & "         , [消費税率_軽減] = WORK.[消費税率_軽減]"
            xSql = xSql & "         , [店舗伝票内税対象金額] = WORK.[店舗伝票内税対象金額]"
            xSql = xSql & "         , [店舗伝票内税対象金額_標準税率対象] = WORK.[店舗伝票内税対象金額_標準税率対象]"
            xSql = xSql & "         , [店舗伝票内税対象金額_軽減税率対象] = WORK.[店舗伝票内税対象金額_軽減税率対象]"
            xSql = xSql & "         , [店舗伝票内税消費税金額] = WORK.[店舗伝票内税消費税金額]"
            xSql = xSql & "         , [店舗伝票内税消費税金額_標準税率対象] = WORK.[店舗伝票内税消費税金額_標準税率対象]"
            xSql = xSql & "         , [店舗伝票内税消費税金額_軽減税率対象] = WORK.[店舗伝票内税消費税金額_軽減税率対象]"
            xSql = xSql & "         , [店舗伝票非課税対象金額] = WORK.[店舗伝票非課税対象金額]"
            xSql = xSql & "         , [伝票内税対象金額] = WORK.[伝票内税対象金額]"
            xSql = xSql & "         , [伝票内税対象金額_標準税率対象] = WORK.[伝票内税対象金額_標準税率対象]"
            xSql = xSql & "         , [伝票内税対象金額_軽減税率対象] = WORK.[伝票内税対象金額_軽減税率対象]"
            xSql = xSql & "         , [伝票内税消費税金額] = WORK.[伝票内税消費税金額]"
            xSql = xSql & "         , [伝票内税消費税金額_標準税率対象] = WORK.[伝票内税消費税金額_標準税率対象]"
            xSql = xSql & "         , [伝票内税消費税金額_軽減税率対象] = WORK.[伝票内税消費税金額_軽減税率対象]"
            xSql = xSql & "         , [伝票非課税対象金額] = WORK.[伝票非課税対象金額]"
            xSql = xSql & "         , [ﾕｰｻﾞID] = WORK.[ﾕｰｻﾞID]"
            xSql = xSql & "         , [更新日付] = WORK.[更新日付] "
            xSql = xSql & " WHEN NOT MATCHED THEN"
            xSql = xSql & "       INSERT ("
            xSql = xSql & "         [企業CD]"
            xSql = xSql & "         , [企業伝票番号]"
            xSql = xSql & "         , [消費税率]"
            xSql = xSql & "         , [消費税率_軽減]"
            xSql = xSql & "         , [店舗伝票内税対象金額]"
            xSql = xSql & "         , [店舗伝票内税対象金額_標準税率対象]"
            xSql = xSql & "         , [店舗伝票内税対象金額_軽減税率対象]"
            xSql = xSql & "         , [店舗伝票内税消費税金額]"
            xSql = xSql & "         , [店舗伝票内税消費税金額_標準税率対象]"
            xSql = xSql & "         , [店舗伝票内税消費税金額_軽減税率対象]"
            xSql = xSql & "         , [店舗伝票非課税対象金額]"
            xSql = xSql & "         , [伝票内税対象金額]"
            xSql = xSql & "         , [伝票内税対象金額_標準税率対象]"
            xSql = xSql & "         , [伝票内税対象金額_軽減税率対象]"
            xSql = xSql & "         , [伝票内税消費税金額]"
            xSql = xSql & "         , [伝票内税消費税金額_標準税率対象]"
            xSql = xSql & "         , [伝票内税消費税金額_軽減税率対象]"
            xSql = xSql & "         , [伝票非課税対象金額]"
            xSql = xSql & "         , [ﾕｰｻﾞID]"
            xSql = xSql & "         , [更新日付]"
            xSql = xSql & "      )"
            xSql = xSql & "     VALUES ("
            xSql = xSql & "         WORK.[企業CD]"
            xSql = xSql & "         , WORK.[企業伝票番号]"
            xSql = xSql & "         , WORK.[消費税率]"
            xSql = xSql & "         , WORK.[消費税率_軽減]"
            xSql = xSql & "         , WORK.[店舗伝票内税対象金額]"
            xSql = xSql & "         , WORK.[店舗伝票内税対象金額_標準税率対象]"
            xSql = xSql & "         , WORK.[店舗伝票内税対象金額_軽減税率対象]"
            xSql = xSql & "         , WORK.[店舗伝票内税消費税金額]"
            xSql = xSql & "         , WORK.[店舗伝票内税消費税金額_標準税率対象]"
            xSql = xSql & "         , WORK.[店舗伝票内税消費税金額_軽減税率対象]"
            xSql = xSql & "         , WORK.[店舗伝票非課税対象金額]"
            xSql = xSql & "         , WORK.[伝票内税対象金額]"
            xSql = xSql & "         , WORK.[伝票内税対象金額_標準税率対象]"
            xSql = xSql & "         , WORK.[伝票内税対象金額_軽減税率対象]"
            xSql = xSql & "         , WORK.[伝票内税消費税金額]"
            xSql = xSql & "         , WORK.[伝票内税消費税金額_標準税率対象]"
            xSql = xSql & "         , WORK.[伝票内税消費税金額_軽減税率対象]"
            xSql = xSql & "         , WORK.[伝票非課税対象金額]"
            xSql = xSql & "         , WORK.[ﾕｰｻﾞID]"
            xSql = xSql & "         , WORK.[更新日付]"
            xSql = xSql & "     );"
            adoConn.Execute xSql
            
        End If
        
        '------------------------------------------------------------
        ' 入出荷予定伝票の更新
        '------------------------------------------------------------
        If xUpdNDenpFlg = True Then
            '○S_入出荷予定伝票MF
            xSql = ""
            xSql = xSql & " UPDATE [S_入出荷予定伝票MF]"
            xSql = xSql & "    SET "
            xSql = xSql & "        [S_入出荷予定伝票MF].[仕入単価] = [W_消費税計算_伝票単位MF].[IN_単価]"
            xSql = xSql & "        ,[S_入出荷予定伝票MF].[仕入金額] = [W_消費税計算_伝票単位MF].[OUT_仕入金額]"
            xSql = xSql & "        ,[S_入出荷予定伝票MF].[店舗仕入単価] = [W_消費税計算_伝票単位MF].[IN_店舗単価]"
            xSql = xSql & "        ,[S_入出荷予定伝票MF].[店舗仕入金額] = [W_消費税計算_伝票単位MF].[OUT_店舗仕入金額]"
            xSql = xSql & "        ,[S_入出荷予定伝票MF].[消費税区分] = [W_消費税計算_伝票単位MF].[IN_消費税区分]"
            xSql = xSql & "        ,[S_入出荷予定伝票MF].[消費税率区分] = [W_消費税計算_伝票単位MF].[IN_消費税率区分]"
            xSql = xSql & "        ,[S_入出荷予定伝票MF].[店舗税抜単価] = [W_消費税計算_伝票単位MF].[OUT_店舗税抜単価]"
            xSql = xSql & "        ,[S_入出荷予定伝票MF].[税抜単価] = [W_消費税計算_伝票単位MF].[OUT_税抜単価]"
            xSql = xSql & "        ,[S_入出荷予定伝票MF].[店舗単価消費税] = [W_消費税計算_伝票単位MF].[OUT_店舗単価消費税]"
            xSql = xSql & "        ,[S_入出荷予定伝票MF].[単価消費税] = [W_消費税計算_伝票単位MF].[OUT_単価消費税]"
            xSql = xSql & "        ,[S_入出荷予定伝票MF].[ﾕｰｻﾞID] = 'gjp130'"
            xSql = xSql & "        ,[S_入出荷予定伝票MF].[更新日付] = '" & xNow & "'"
            xSql = xSql & "   FROM [S_入出荷予定伝票MF] WITH(NOLOCK)"
            xSql = xSql & "  INNER JOIN [W_消費税計算_伝票単位MF] WITH(NOLOCK)"
            xSql = xSql & "     ON [S_入出荷予定伝票MF].[企業CD] = [W_消費税計算_伝票単位MF].[IN_企業CD]"
            xSql = xSql & "    AND [S_入出荷予定伝票MF].[企業伝票番号] = [W_消費税計算_伝票単位MF].[IN_企業伝票番号]"
            xSql = xSql & "    AND [S_入出荷予定伝票MF].[行番号] = [W_消費税計算_伝票単位MF].[IN_行番号]"
            xSql = xSql & "  WHERE [W_消費税計算_伝票単位MF].[作成日時] = '" & apSyoriTime & "'"
            xSql = xSql & "    AND [W_消費税計算_伝票単位MF].[AspitID] = '" & apSessionId & "'"
            xSql = xSql & "    AND [W_消費税計算_伝票単位MF].[IN_伝票種類区分] = 1" '入出荷予定伝票
            adoConn.Execute xSql
            
            '○S_入出荷予定伝票HF
            xSql = ""
            xSql = xSql & " UPDATE [S_入出荷予定伝票HF]"
            xSql = xSql & "    SET "
            xSql = xSql & "        [S_入出荷予定伝票HF].[旧税率ﾌﾗｸﾞ] = [W_消費税計算_伝票単位HF].[OUT_旧税率ﾌﾗｸﾞ]"
            xSql = xSql & "        ,[S_入出荷予定伝票HF].[店舗伝票合計金額] = [W_消費税計算_伝票単位HF].[OUT_店舗伝票合計金額]"
            xSql = xSql & "        ,[S_入出荷予定伝票HF].[店舗伝票外税対象金額] = [W_消費税計算_伝票単位HF].[OUT_店舗伝票外税対象金額]"
            xSql = xSql & "        ,[S_入出荷予定伝票HF].[店舗伝票外税対象金額_標準税率対象] = [W_消費税計算_伝票単位HF].[OUT_店舗伝票外税対象金額_標準税率対象]"
            xSql = xSql & "        ,[S_入出荷予定伝票HF].[店舗伝票外税対象金額_軽減税率対象] = [W_消費税計算_伝票単位HF].[OUT_店舗伝票外税対象金額_軽減税率対象]"
            xSql = xSql & "        ,[S_入出荷予定伝票HF].[店舗伝票外税消費税金額] = [W_消費税計算_伝票単位HF].[OUT_店舗伝票外税消費税金額]"
            xSql = xSql & "        ,[S_入出荷予定伝票HF].[店舗伝票外税消費税金額_標準税率対象] = [W_消費税計算_伝票単位HF].[OUT_店舗伝票外税消費税金額_標準税率対象]"
            xSql = xSql & "        ,[S_入出荷予定伝票HF].[店舗伝票外税消費税金額_軽減税率対象] = [W_消費税計算_伝票単位HF].[OUT_店舗伝票外税消費税金額_軽減税率対象]"
            xSql = xSql & "        ,[S_入出荷予定伝票HF].[伝票合計金額] = [W_消費税計算_伝票単位HF].[OUT_伝票合計金額]"
            xSql = xSql & "        ,[S_入出荷予定伝票HF].[伝票外税対象金額] = [W_消費税計算_伝票単位HF].[OUT_伝票外税対象金額]"
            xSql = xSql & "        ,[S_入出荷予定伝票HF].[伝票外税対象金額_標準税率対象] = [W_消費税計算_伝票単位HF].[OUT_伝票外税対象金額_標準税率対象]"
            xSql = xSql & "        ,[S_入出荷予定伝票HF].[伝票外税対象金額_軽減税率対象] = [W_消費税計算_伝票単位HF].[OUT_伝票外税対象金額_軽減税率対象]"
            xSql = xSql & "        ,[S_入出荷予定伝票HF].[伝票外税消費税金額] = [W_消費税計算_伝票単位HF].[OUT_伝票外税消費税金額]"
            xSql = xSql & "        ,[S_入出荷予定伝票HF].[伝票外税消費税金額_標準税率対象] = [W_消費税計算_伝票単位HF].[OUT_伝票外税消費税金額_標準税率対象]"
            xSql = xSql & "        ,[S_入出荷予定伝票HF].[伝票外税消費税金額_軽減税率対象] = [W_消費税計算_伝票単位HF].[OUT_伝票外税消費税金額_軽減税率対象]"
            xSql = xSql & "        ,[S_入出荷予定伝票HF].[ﾕｰｻﾞID] = 'gjp130'"
            xSql = xSql & "        ,[S_入出荷予定伝票HF].[更新日付] = '" & xNow & "'"
            xSql = xSql & "   FROM [S_入出荷予定伝票HF] WITH(NOLOCK)"
            xSql = xSql & "  INNER JOIN [W_消費税計算_伝票単位HF] WITH(NOLOCK)"
            xSql = xSql & "     ON [S_入出荷予定伝票HF].[企業CD] = [W_消費税計算_伝票単位HF].[IN_企業CD]"
            xSql = xSql & "    AND [S_入出荷予定伝票HF].[企業伝票番号] = [W_消費税計算_伝票単位HF].[IN_企業伝票番号]"
            xSql = xSql & "  WHERE [W_消費税計算_伝票単位HF].[作成日時] = '" & apSyoriTime & "'"
            xSql = xSql & "    AND [W_消費税計算_伝票単位HF].[AspitID] = '" & apSessionId & "'"
            xSql = xSql & "    AND [W_消費税計算_伝票単位HF].[IN_伝票種類区分] = 1" '入出荷予定伝票
            adoConn.Execute xSql
            
            '○S_入出荷予定伝票ｻﾌﾞHF
            xSql = ""
            xSql = xSql & " MERGE [S_入出荷予定伝票ｻﾌﾞHF]"
            xSql = xSql & " USING ("
            xSql = xSql & "    SELECT"
            xSql = xSql & "      [W_消費税計算_伝票単位HF].[IN_企業CD] AS [企業CD]"
            xSql = xSql & "      , [W_消費税計算_伝票単位HF].[IN_企業伝票番号] AS [企業伝票番号]"
            xSql = xSql & "      , [W_消費税計算_伝票単位HF].[OUT_消費税率] AS [消費税率]"
            xSql = xSql & "      , [W_消費税計算_伝票単位HF].[OUT_消費税率_軽減] AS [消費税率_軽減]"
            xSql = xSql & "      , [W_消費税計算_伝票単位HF].[OUT_店舗伝票内税対象金額] AS [店舗伝票内税対象金額]"
            xSql = xSql & "      , [W_消費税計算_伝票単位HF].[OUT_店舗伝票内税対象金額_標準税率対象] AS [店舗伝票内税対象金額_標準税率対象]"
            xSql = xSql & "      , [W_消費税計算_伝票単位HF].[OUT_店舗伝票内税対象金額_軽減税率対象] AS [店舗伝票内税対象金額_軽減税率対象]"
            xSql = xSql & "      , [W_消費税計算_伝票単位HF].[OUT_店舗伝票内税消費税金額] AS [店舗伝票内税消費税金額]"
            xSql = xSql & "      , [W_消費税計算_伝票単位HF].[OUT_店舗伝票内税消費税金額_標準税率対象] AS [店舗伝票内税消費税金額_標準税率対象]"
            xSql = xSql & "      , [W_消費税計算_伝票単位HF].[OUT_店舗伝票内税消費税金額_軽減税率対象] AS [店舗伝票内税消費税金額_軽減税率対象]"
            xSql = xSql & "      , [W_消費税計算_伝票単位HF].[OUT_店舗伝票非課税対象金額] AS [店舗伝票非課税対象金額]"
            xSql = xSql & "      , [W_消費税計算_伝票単位HF].[OUT_伝票内税対象金額] AS [伝票内税対象金額]"
            xSql = xSql & "      , [W_消費税計算_伝票単位HF].[OUT_伝票内税対象金額_標準税率対象] AS [伝票内税対象金額_標準税率対象]"
            xSql = xSql & "      , [W_消費税計算_伝票単位HF].[OUT_伝票内税対象金額_軽減税率対象] AS [伝票内税対象金額_軽減税率対象]"
            xSql = xSql & "      , [W_消費税計算_伝票単位HF].[OUT_伝票内税消費税金額] AS [伝票内税消費税金額]"
            xSql = xSql & "      , [W_消費税計算_伝票単位HF].[OUT_伝票内税消費税金額_標準税率対象] AS [伝票内税消費税金額_標準税率対象]"
            xSql = xSql & "      , [W_消費税計算_伝票単位HF].[OUT_伝票内税消費税金額_軽減税率対象] AS [伝票内税消費税金額_軽減税率対象]"
            xSql = xSql & "      , [W_消費税計算_伝票単位HF].[OUT_伝票非課税対象金額] AS [伝票非課税対象金額]"
            xSql = xSql & "      , 'gjp130' AS [ﾕｰｻﾞID]"
            xSql = xSql & "      , '" & xNow & "' AS [更新日付]"
            xSql = xSql & "    FROM"
            xSql = xSql & "      [W_消費税計算_伝票単位HF] WITH (NOLOCK)"
            xSql = xSql & "    WHERE"
            xSql = xSql & "      [W_消費税計算_伝票単位HF].[作成日時] = '" & apSyoriTime & "'"
            xSql = xSql & "      AND [W_消費税計算_伝票単位HF].[AspitID] = '" & apSessionId & "'"
            xSql = xSql & "      AND [W_消費税計算_伝票単位HF].[IN_伝票種類区分] = 1" '入出荷予定伝票
            xSql = xSql & "  ) AS WORK"
            xSql = xSql & "    ON WORK.[企業CD] = [S_入出荷予定伝票ｻﾌﾞHF].[企業CD]"
            xSql = xSql & "    AND WORK.[企業伝票番号] = [S_入出荷予定伝票ｻﾌﾞHF].[企業伝票番号] "
            xSql = xSql & " WHEN MATCHED THEN "
            xSql = xSql & "       UPDATE SET"
            xSql = xSql & "         [消費税率] = WORK.[消費税率]"
            xSql = xSql & "         , [消費税率_軽減] = WORK.[消費税率_軽減]"
            xSql = xSql & "         , [店舗伝票内税対象金額] = WORK.[店舗伝票内税対象金額]"
            xSql = xSql & "         , [店舗伝票内税対象金額_標準税率対象] = WORK.[店舗伝票内税対象金額_標準税率対象]"
            xSql = xSql & "         , [店舗伝票内税対象金額_軽減税率対象] = WORK.[店舗伝票内税対象金額_軽減税率対象]"
            xSql = xSql & "         , [店舗伝票内税消費税金額] = WORK.[店舗伝票内税消費税金額]"
            xSql = xSql & "         , [店舗伝票内税消費税金額_標準税率対象] = WORK.[店舗伝票内税消費税金額_標準税率対象]"
            xSql = xSql & "         , [店舗伝票内税消費税金額_軽減税率対象] = WORK.[店舗伝票内税消費税金額_軽減税率対象]"
            xSql = xSql & "         , [店舗伝票非課税対象金額] = WORK.[店舗伝票非課税対象金額]"
            xSql = xSql & "         , [伝票内税対象金額] = WORK.[伝票内税対象金額]"
            xSql = xSql & "         , [伝票内税対象金額_標準税率対象] = WORK.[伝票内税対象金額_標準税率対象]"
            xSql = xSql & "         , [伝票内税対象金額_軽減税率対象] = WORK.[伝票内税対象金額_軽減税率対象]"
            xSql = xSql & "         , [伝票内税消費税金額] = WORK.[伝票内税消費税金額]"
            xSql = xSql & "         , [伝票内税消費税金額_標準税率対象] = WORK.[伝票内税消費税金額_標準税率対象]"
            xSql = xSql & "         , [伝票内税消費税金額_軽減税率対象] = WORK.[伝票内税消費税金額_軽減税率対象]"
            xSql = xSql & "         , [伝票非課税対象金額] = WORK.[伝票非課税対象金額]"
            xSql = xSql & "         , [ﾕｰｻﾞID] = WORK.[ﾕｰｻﾞID]"
            xSql = xSql & "         , [更新日付] = WORK.[更新日付] "
            xSql = xSql & " WHEN NOT MATCHED THEN"
            xSql = xSql & "       INSERT ("
            xSql = xSql & "         [企業CD]"
            xSql = xSql & "         , [企業伝票番号]"
            xSql = xSql & "         , [消費税率]"
            xSql = xSql & "         , [消費税率_軽減]"
            xSql = xSql & "         , [店舗伝票内税対象金額]"
            xSql = xSql & "         , [店舗伝票内税対象金額_標準税率対象]"
            xSql = xSql & "         , [店舗伝票内税対象金額_軽減税率対象]"
            xSql = xSql & "         , [店舗伝票内税消費税金額]"
            xSql = xSql & "         , [店舗伝票内税消費税金額_標準税率対象]"
            xSql = xSql & "         , [店舗伝票内税消費税金額_軽減税率対象]"
            xSql = xSql & "         , [店舗伝票非課税対象金額]"
            xSql = xSql & "         , [伝票内税対象金額]"
            xSql = xSql & "         , [伝票内税対象金額_標準税率対象]"
            xSql = xSql & "         , [伝票内税対象金額_軽減税率対象]"
            xSql = xSql & "         , [伝票内税消費税金額]"
            xSql = xSql & "         , [伝票内税消費税金額_標準税率対象]"
            xSql = xSql & "         , [伝票内税消費税金額_軽減税率対象]"
            xSql = xSql & "         , [伝票非課税対象金額]"
            xSql = xSql & "         , [ﾕｰｻﾞID]"
            xSql = xSql & "         , [更新日付]"
            xSql = xSql & "      )"
            xSql = xSql & "     VALUES ("
            xSql = xSql & "         WORK.[企業CD]"
            xSql = xSql & "         , WORK.[企業伝票番号]"
            xSql = xSql & "         , WORK.[消費税率]"
            xSql = xSql & "         , WORK.[消費税率_軽減]"
            xSql = xSql & "         , WORK.[店舗伝票内税対象金額]"
            xSql = xSql & "         , WORK.[店舗伝票内税対象金額_標準税率対象]"
            xSql = xSql & "         , WORK.[店舗伝票内税対象金額_軽減税率対象]"
            xSql = xSql & "         , WORK.[店舗伝票内税消費税金額]"
            xSql = xSql & "         , WORK.[店舗伝票内税消費税金額_標準税率対象]"
            xSql = xSql & "         , WORK.[店舗伝票内税消費税金額_軽減税率対象]"
            xSql = xSql & "         , WORK.[店舗伝票非課税対象金額]"
            xSql = xSql & "         , WORK.[伝票内税対象金額]"
            xSql = xSql & "         , WORK.[伝票内税対象金額_標準税率対象]"
            xSql = xSql & "         , WORK.[伝票内税対象金額_軽減税率対象]"
            xSql = xSql & "         , WORK.[伝票内税消費税金額]"
            xSql = xSql & "         , WORK.[伝票内税消費税金額_標準税率対象]"
            xSql = xSql & "         , WORK.[伝票内税消費税金額_軽減税率対象]"
            xSql = xSql & "         , WORK.[伝票非課税対象金額]"
            xSql = xSql & "         , WORK.[ﾕｰｻﾞID]"
            xSql = xSql & "         , WORK.[更新日付]"
            xSql = xSql & "     );"
            adoConn.Execute xSql
            
        End If
        
        '------------------------------------------------------------
        ' 違算チェックを実行
        '------------------------------------------------------------
        'ｵﾌﾞｼﾞｪｸﾄ生成
        Set xObjCommand = CreateObject("ADODB.Command")
        
        With xObjCommand
            'ｺﾈｸﾄ
            Set .ActiveConnection = adoConn
            'TimeOut時間の設定
            .CommandTimeout = TIME_OUT
            'ｺﾏﾝﾄﾞﾀｲﾌﾟをｽﾄｱﾄﾞに設定
            .CommandType = 4
            'ｽﾄｱﾄﾞ名設定
            .CommandText = "PW_違算チェック_複数伝票"
            'ﾊﾟﾗﾒｰﾀ設定
            .Parameters.Append .CreateParameter("Return_Value", adInteger, 4)                   '結果戻り値
            .Parameters.Append .CreateParameter("varAspitId", adVarChar, adParamInput, 60, apSessionId)     'AspitID
            .Parameters.Append .CreateParameter("varCreateDateTime", adVarChar, adParamInput, 26, apSyoriTime)  '作成日時
            
            '実行
            .Execute
        End With
        
        'ｴﾗｰｺｰﾄﾞｾｯﾄ
        xErrCd = xObjCommand.Parameters("Return_Value").Value
    
        'ｴﾗｰﾁｪｯｸ
        If xErrCd <> 0 Then
            Call csPutLog("afUpdDenp", dbErrDescription, "err_gjp130")
            Exit Function
        End If

        '------------------------------------------------------------
        ' PJ_売上伝票更新を実行
        '------------------------------------------------------------
        'ｵﾌﾞｼﾞｪｸﾄ生成
        Set xObjCommand = CreateObject("ADODB.Command")
        
        With xObjCommand
            'ｺﾈｸﾄ
            Set .ActiveConnection = adoConn
            'TimeOut時間の設定
            .CommandTimeout = TIME_OUT
            'ｺﾏﾝﾄﾞﾀｲﾌﾟをｽﾄｱﾄﾞに設定
            .CommandType = 4
            'ｽﾄｱﾄﾞ名設定
            .CommandText = "PJ_売上伝票更新"
            'ﾊﾟﾗﾒｰﾀ設定
            .Parameters.Append .CreateParameter("Return_Value", adInteger, 4)                                              '結果戻り値
            .Parameters.Append .CreateParameter("kigyoCD", adInteger, adParamInput, 8, apTaisyoDenp(COL_KIGYO, xIdx))      '企業CD
            .Parameters.Append .CreateParameter("kigyoDenpyoNo", adInteger, adParamInput, 8, apTaisyoDenp(COL_DENP, xIdx)) '企業伝票番号
            
            '実行
            .Execute
        End With
        
        'ｴﾗｰｺｰﾄﾞｾｯﾄ
        xErrCd = xObjCommand.Parameters("Return_Value").Value
    
        'ｴﾗｰﾁｪｯｸ
        If xErrCd <> 0 Then
            Call csPutLog("afUpdDenp", dbErrDescription, "err_gjp130")
            Exit Function
        End If
        
        '▲▲▲ コミット ▲▲▲
        adoConn.CommitTrans
        If xUpdDenpFlg = True Or xUpdNDenpFlg = True Then
            apDenpCnt = apDenpCnt + 1
            apLineCnt = apLineCnt + xLine
        End If
        
'次ループ対象に処理をJUMP
continue:
        
    Next
    
    afUpdDenp = True   '戻値設定
    
Exit Function

'異常時処理
Error_Handler:
    If xTran = True Then
        adoConn.RollbackTrans
    End If
    Call csPutLog("afUpdDenp", Err.Description, "err_gjp130")

End Function

Private Sub asSetStatus(pStatus As Integer)
'************************************************************************
'*  関数名　　: asSetStatus
'*  版数　　　: 001
'*  機能概要　: 処理ｽﾃｰﾀｽ更新
'*  引数　　  : なし
'*  戻り値　  : なし
'*  備考　　  : 処理No.2
'*  更新履歴  : 2004/01/20 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xSql As String      'SQL
Dim xSpan As Integer

On Error GoTo Error_Handler
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("asSetStatus", "処理ｽﾃｰﾀｽ更新", "gjp130", CInt(apLogFlg))
    
    xSpan = DateDiff("s", apStartTime, apEndTime)

    xSql = " UPDATE WJ_出荷単価一括更新監視 SET" & _
           " ｽﾃｰﾀｽ=" & pStatus & _
           ",処理時間=" & xSpan & _
           ",処理伝票=" & apDenpCnt & _
           ",処理行数=" & apLineCnt & _
           " WHERE SESSIONID='" & apSessionId & "' AND 作成日時='" & apSyoriTime & "'"
    adoConn.Execute xSql
    
Exit Sub

'異常時処理
Error_Handler:
    Call csPutLog("asSetStatus", Err.Description, "err_gjp130")
    
End Sub

Private Function afKetaSyori(pNum As Currency, pKeta As Integer, pKbn As Integer) As Currency
'********************************************************************************
'*  関数名　　: asKetaSyori
'*  版数　　　: 001
'*  機能概要　: 端数桁処理を行う
'*  引数　　　: apNum:数値  apKeta:端数桁   apKbn:処理区分
'*  戻り値　　: 端数処理済数値
'*  備考　　　:
'*  更新履歴　: 2004/01/19 Ver 001 版数を001とする  by 山村
'********************************************************************************
Dim xKeta As Integer

    xKeta = (pKeta - 1) * -1
    
    Select Case pKbn
    Case 0
        '切り捨て
        afKetaSyori = RoundDown(pNum, xKeta)
    Case 1
        '四捨五入
        afKetaSyori = Round2(pNum, xKeta)
    Case 2
        '切上げ
        afKetaSyori = RoundUp(pNum, xKeta)
    End Select
    
End Function
