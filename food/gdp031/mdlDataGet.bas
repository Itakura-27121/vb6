Attribute VB_Name = "mdlDB"
Option Explicit
Option Base 0
'************************************************************************
'*  モジュール名  : データ取得処理用モジュール
'*  機能概要      :
'*  備考          :
'*  更新履歴      : 2009/08/10 Rev 9.8.10 新規作成 By 鈴木
'*                : 2011/02/02 Rev 11.2.2 営業所CD=0のﾃﾞｰﾀが対象外となっているﾊﾞｸﾞ修正 By 土井
'*                : Rev 11.12.26 前月商品課金数の取得が正しく行われないバグ修正 By 鈴木
'*                : Rev 16.11.11 エラー時動作改善 By 鈴木
'*                : Rev 17.5.30  No.17_024  請求業務改善（WEB割の自動処理）(s-664) By 西野
'*                : Rev 19.9.24  No.18_015 軽減税率対応(s-57) by 吉村
'*                : Rev 23.3.30  V2A9-573【保守対応】請求締め処理でエラーがでる(help-9123) by 松尾
'*                : Rev 23.5.15  V2A9-617 請求締処理の追加対応（s-1244） by 横尾
'*                : Rev 23.12.7  V2A9-98  食の安心情報サービス　リニューアル（s-1162） by 松尾
'*                : Rev 25.1.20  V2A9-983 (食の安心リニューアル関連)ASPITからの請求における利用料計算機能追加 (s-1296) by 伊藤
'************************************************************************

'■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■
'                             マスタデータ取得
'■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■

Public Function afGetZeiritsuInfo(ByRef vtypeZeiritsu As G_TYPE_ZEIRITSU) As Boolean
'************************************************************************
'*  関数名　　: Public Function afGetZeiritsuInfo() AS Boolean
'*  版数　　　: 001
'*  機能概要　: 税率情報を取得する
'*  引数　　　: vtypeZeiritsu：税率情報保持変数(OUT)
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴　: 2009/08/10 Ver 001 版数を001とする By 鈴木
'************************************************************************
    Dim xSql As String
    Dim xstrData() As String

On Error GoTo Err_Proc
    
    afGetZeiritsuInfo = False
    
    '========== ログ出力 ==========
    Call asPutLog("afGetZeiritsuInfo", "税率取得処理開始")
    
    'SQL作成
    xSql = ""
    xSql = xSql & "SELECT 消費税率"
    xSql = xSql & "     , 新消費税率適用日"
    xSql = xSql & "     , 新消費税率 "
    xSql = xSql & "  FROM D_請求ｺﾝﾄﾛｰﾙ"
    xSql = xSql & " WHERE ID = 0"
    'SQL実行
    Select Case cDaoSel2Mem(xSql, xstrData())
        Case SQL_DATA_NONE  '【ﾃﾞｰﾀなし】
            Call asPutErrLog("afGetZeiritsuInfo", "請求ｺﾝﾄﾛｰﾙﾏｽﾀが設定されていません")
            Exit Function
        Case SQL_NG         '【ｴﾗｰ】
            Call asPutDBErrLog("afGetZeiritsuInfo", xSql)
            Exit Function
    End Select
    
    '取得データを変数に保持
    vtypeZeiritsu.strRate = xstrData(0, 0)
    vtypeZeiritsu.strNewRateStartDate = xstrData(1, 0)
    vtypeZeiritsu.strNewRate = xstrData(2, 0)
    
    '========== ログ出力 ==========
    Call asPutLog("afGetZeiritsuInfo", "　　消費税率　　　　　　：" & vtypeZeiritsu.strRate)
    Call asPutLog("afGetZeiritsuInfo", "　　新消費税率　　　　　：" & vtypeZeiritsu.strNewRate)
    Call asPutLog("afGetZeiritsuInfo", "　　新消費税率適用開始日：" & vtypeZeiritsu.strNewRateStartDate)
    
    '正常終了
    afGetZeiritsuInfo = True
    Exit Function
Err_Proc:
    Call asPutErrLog("afGetZeiritsuInfo")
End Function


Public Function afGetReducedTaxRateStartDate(ByRef rstrReducedTaxRateStartDate As String) As Boolean
'************************************************************************
'*  関数名      : Public Function afGetReducedTaxRateStartDate() AS Boolean
'*  機能概要    : [M_ｺﾝﾄﾛｰﾙ].[軽減税率開始日]
'*  引数        : rstrReducedTaxRateStartDate：軽減税率開始日(OUT)
'*  戻り値      : True:成功、False:失敗
'*  備考        :
'*  更新履歴    : Rev 19.9.24  No.18_015 軽減税率対応(s-57) by 吉村
'************************************************************************
    Dim xSql As String
    Dim xstrData() As String

On Error GoTo Err_Proc
    
    afGetReducedTaxRateStartDate = False
    
    '========== ログ出力 ==========
    Call asPutLog("afGetReducedTaxRateStartDate", "軽減税率開始日取得処理開始")
    
    'SQL作成
    xSql = "SELECT [軽減税率開始日] FROM [M_ｺﾝﾄﾛｰﾙ] WITH(NOLOCK) WHERE [ID] = 1"
    'SQL実行
    Select Case cDaoSel2Mem(xSql, xstrData())
        Case SQL_DATA_NONE  '【ﾃﾞｰﾀなし】
            Call asPutErrLog("afGetReducedTaxRateStartDate", "ｺﾝﾄﾛｰﾙﾏｽﾀが設定されていません")
            Exit Function
        Case SQL_NG         '【ｴﾗｰ】
            Call asPutDBErrLog("afGetReducedTaxRateStartDate", xSql)
            Exit Function
    End Select
    
    '取得データを変数に保持
    rstrReducedTaxRateStartDate = xstrData(0, 0)
    '========== ログ出力 ==========
    Call asPutLog("afGetReducedTaxRateStartDate", "　　軽減税率開始日 ：" & rstrReducedTaxRateStartDate)

    '正常終了
    afGetReducedTaxRateStartDate = True
    Exit Function
Err_Proc:
    Call asPutErrLog("afGetReducedTaxRateStartDate")
End Function

Public Function afGetDemandYM(pKigyouKbn As Integer, ByRef pYM As String) As Boolean
'************************************************************************
'*  関数名　　: afGetDemandYM() As Boolean
'*  版数　　　: 001
'*  機能概要　: 請求年月を取得する
'*  引数　　　: pKigyouKbn:企業区分
'*      　　　: pYM       :請求年月日(OUT)
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴　: 2009/05/08 Ver 001 初版  by 鈴木
'************************************************************************
    Dim xSql As String
    Dim xstrData() As String
    
On Error GoTo Err_Proc
    
    afGetDemandYM = False
    
    '========== ログ出力 ==========
    Call asPutLog("afGetDemandYM", "請求年月取得処理開始")
    
    'SQL文作成
    Select Case pKigyouKbn
        Case 3: xSql = "SELECT 企業今回締年月"
        Case 2: xSql = "SELECT 取引先今回締年月"
        Case 6: xSql = "SELECT ﾒｰｶｰ今回締年月"
    End Select
    xSql = xSql & "  FROM D_請求ｺﾝﾄﾛｰﾙ"
    xSql = xSql & " WHERE ID = 0 "
    'SQL実行
    Select Case cDaoSel2Mem(xSql, xstrData)
        Case SQL_DATA_NONE  'データ無し
            Call asPutErrLog("afGetDemandYM", "請求ｺﾝﾄﾛｰﾙﾏｽﾀが設定されていません")
            Exit Function
        Case SQL_NG     'SQLエラー
            Call asPutDBErrLog("afGetDemandYM", xSql)
            Exit Function
    End Select
    
    '取得データを変数に格納
    pYM = xstrData(0, 0)
    
    '========== ログ出力 ==========
    Call asPutLog("afGetZeiritsuInfo", "　　請求年月：" & pYM)
    
    '正常終了
    afGetDemandYM = True
    Exit Function
Err_Proc:
    Call asPutErrLog("afGetDemandYM")
End Function


Public Function afGetKigyouName(ByVal vintKigyoKbn As Integer, ByVal vstrKigyoCd As String) As String
'************************************************************************
'*  関数名　　: Public Function afGetKigyouName() AS String
'*  版数　　　: 001
'*  機能概要　: 企業名称を取得する
'*  引数　　　: vintKigyoKbn：企業区分
'*      　　　: vstrKigyoCd ：企業CD
'*  戻り値　　:
'*  備考　　　:
'*  更新履歴　: 2009/08/10 Ver 001 版数を001とする By 鈴木
'************************************************************************
    Dim xSql As String
    Dim xstrData() As String

On Error GoTo Err_Proc
    
    '戻り値を仮設定
    afGetKigyouName = ""
    
    '企業区分別にSQL作成
    Select Case vintKigyoKbn
        Case G_CON_KIGYO_KBN_SHIIRE  '取引先
            xSql = ""
            xSql = xSql & "SELECT 仕入先名称"
            xSql = xSql & "  FROM M_仕入先"
            xSql = xSql & " WHERE 仕入先CD = " & vstrKigyoCd
        Case G_CON_KIGYO_KBN_KIGYO  '企業
            xSql = ""
            xSql = xSql & "SELECT 企業名称"
            xSql = xSql & "  FROM M_企業"
            xSql = xSql & " WHERE 企業CD = " & vstrKigyoCd
        Case G_CON_KIGYO_KBN_MAKER  'メーカー
            xSql = ""
            xSql = xSql & "SELECT ﾒｰｶｰ名称"
            xSql = xSql & "  FROM M_ﾒｰｶｰ"
            xSql = xSql & " WHERE ASPITﾒｰｶｰCD = " & vstrKigyoCd
    End Select
    
    'SQL実行
    Select Case cDaoSel2Mem(xSql, xstrData())
        Case SQL_NG         '【ｴﾗｰ】
            Call asPutDBErrLog("afGetKigyouName", xSql)
            Exit Function
        Case SQL_SUCCESS    '【ﾃﾞｰﾀあり】
            afGetKigyouName = xstrData(0, 0)
    End Select
    
    '正常終了
    Exit Function
Err_Proc:
    Call asPutErrLog("afGetKigyouName")
End Function




'■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■
'                               明細金額取得
'■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■

Public Function afGetPassMoney(ByVal vstrSeikyuNo As String _
                             , ByVal vintZenkaiKbn As Integer _
                             , ByVal vintKigyoKbn As Integer _
                             , ByVal vintSyuyakuKbn As Integer _
                             , ByRef vstrReducedTaxRateStartDate As String _
                             , ByVal vstrSyosaiKigyoCd As String _
                             , ByVal vstrSyosaiShiireCd As String _
                             , ByVal vstrSyosaiEigyoCd As String _
                             , ByVal vstrMainKigyoCd As String _
                             , ByVal vstrMainTenpoCd As String _
                             , ByVal vstrDateFrom As String _
                             , ByVal vstrDateTo As String _
                             , ByVal vstrCreateDate As String _
                             , ByRef vlngMeisaiNum As Long) As Integer
'************************************************************************
'*  関数名      : Public Function afGetPassMoney() AS Integer
'*  機能概要    : 対象期間内の通過金額を取得
'*  引数        : vstrSeikyuNo               ：請求番号
'*              : vintZenkaiKbn              ：前回区分
'*              : vintKigyoKbn               ：企業区分
'*              : vintSyuyakuKbn             ：集約区分
'*              : vstrReducedTaxRateStartDate：[M_ｺﾝﾄﾛｰﾙ].[軽減税率開始日]
'*              : vstrSyosaiKigyoCd          ：Syosai企業CD
'*              : vstrSyosaiShiireCd         ：Syosai仕入先CD
'*              : vstrSyosaiEigyoCd          ：Syosai営業所CD
'*              : vstrMainKigyoCd            ：Main企業CD
'*              : vstrMainTenpoCd            ：Main店舗CD
'*              : vstrDateFrom               ：請求対象期間開始日
'*              : vstrDateTo                 ：請求対象期間終了日
'*              : vstrCreateDate             ：作成日時
'*              : vlngMeisaiNum              ：取得明細数(OUT)
'*  戻り値      : SQL_SUCCESS:成功、SQL_DATA_NONE:ﾃﾞｰﾀなし、SQL_NG:失敗
'*  備考        :
'*  更新履歴    : 2009/08/10 Ver 001 版数を001とする By 鈴木
'*              : 2010/12/08 Ver 002 DELETE処理を削除 By 山村
'*              : Rev 19.9.24  No.18_015 軽減税率対応(s-57) by 吉村
'************************************************************************
    Dim xSql       As String
    Dim xTemp()    As String
    Dim xstrData() As String
    Dim xstrReducedTaxRateStartMonth As String
    Dim xsqlTaxKubun As String
    xstrReducedTaxRateStartMonth = Left(vstrReducedTaxRateStartDate, 7)
    
On Error GoTo Err_Proc
    
    afGetPassMoney = SQL_NG
    
    '========== ログ出力 ==========
    Call asPutLog("afGetPassMoney", "通過金額取得処理開始")
    
    
    '----------------------------------------------
    '　仕入伝票明細をワークテーブル(明細)に登録
    '----------------------------------------------
    xSql = ""
    xSql = xSql & "INSERT INTO D_仕入伝票MF"
    xSql = xSql & "     ( 請求書番号"
    xSql = xSql & "     , 前回区分"
    xSql = xSql & "     , 企業CD"
    xSql = xSql & "     , 企業伝票番号"
    xSql = xSql & "     , 行番号"
    xSql = xSql & "     , 企業食材CD"
    xSql = xSql & "     , 業者食材CD"
    xSql = xSql & "     , 発注数量"
    xSql = xSql & "     , 出荷数量"
    xSql = xSql & "     , 仕入数量"
    xSql = xSql & "     , 店舗仕入単価"
    xSql = xSql & "     , 店舗仕入金額"
    xSql = xSql & "     , 仕入単価"
    xSql = xSql & "     , 仕入金額"
    xSql = xSql & "     , 消費税率"
    xSql = xSql & "     , 消費税区分"
    xSql = xSql & "     , 消費税端数処理区分"
    xSql = xSql & "     , 税抜金額"
    xSql = xSql & "     , 摘要CD"
    xSql = xSql & "     , 摘要文言"
    xSql = xSql & "     , ﾕｰｻﾞID"
    xSql = xSql & "     , 更新日付) "
    xSql = xSql & "SELECT DISTINCT"
    xSql = xSql & "       '" & vstrSeikyuNo & "'"
    xSql = xSql & "     ,  " & vintZenkaiKbn
    xSql = xSql & "     , S_仕入伝票MF.企業CD"
    xSql = xSql & "     , S_仕入伝票MF.企業伝票番号"
    xSql = xSql & "     , S_仕入伝票MF.行番号"
    xSql = xSql & "     , S_仕入伝票MF.企業食材CD"
    xSql = xSql & "     , S_仕入伝票MF.業者食材CD"
    xSql = xSql & "     , S_仕入伝票MF.発注数量"
    xSql = xSql & "     , S_仕入伝票MF.出荷数量"
    xSql = xSql & "     , S_仕入伝票MF.仕入数量"
    xSql = xSql & "     , S_仕入伝票MF.店舗仕入単価"
    xSql = xSql & "     , S_仕入伝票MF.店舗仕入金額"
    xSql = xSql & "     , S_仕入伝票MF.仕入単価"
    xSql = xSql & "     , S_仕入伝票MF.仕入金額"
    '「消費税区分」用のSQL部分文字列
    '・優先度１位：殆ど適用されないが既存互換で、[D_消費税区分切替].[(新|旧)消費税区分]
    '・優先度２位：軽減税率開始後は伝票別登録の、[S_仕入伝票MF].[消費税区分]
    '・優先度３位：軽減税率開始前は食材別定義の、[M_業者企業食材].[(新)消費税区分]
    xsqlTaxKubun = ""
    xsqlTaxKubun = xsqlTaxKubun & "ISNULL(CASE WHEN [S_仕入伝票HF].[精算仕入日] >= [D_消費税区分切替].[切替日] THEN [D_消費税区分切替].[新消費税区分] ELSE [D_消費税区分切替].[旧消費税区分] END"
    xsqlTaxKubun = xsqlTaxKubun & ", ISNULL(S_仕入伝票MF.[消費税区分]"
    xsqlTaxKubun = xsqlTaxKubun & ", ISNULL(CASE WHEN [S_仕入伝票HF].[精算仕入日] >= [M_業者企業食材].[新消費税区分開始日] THEN [M_業者企業食材].[新消費税区分] ELSE [M_業者企業食材].[消費税区分] END"
    xsqlTaxKubun = xsqlTaxKubun & ", 0)"
    xsqlTaxKubun = xsqlTaxKubun & ")"
    xsqlTaxKubun = xsqlTaxKubun & ")"
    '消費税率
    xSql = xSql & "     , CASE"
    xSql = xSql & "       WHEN " & xsqlTaxKubun & " = 2"
    xSql = xSql & "       THEN 0"   '非課税
    xSql = xSql & "       WHEN S_仕入伝票HF.[旧税率ﾌﾗｸﾞ] = 1"
    xSql = xSql & "       THEN 8"   '旧税率＝＞８％固定
    xSql = xSql & "       WHEN S_仕入伝票MF.[消費税率区分] = 0"
    xSql = xSql & "       THEN (CASE WHEN S_仕入伝票HF.[精算仕入日] >= [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] THEN [M_ｺﾝﾄﾛｰﾙ].[新軽減税率] ELSE [M_ｺﾝﾄﾛｰﾙ].[旧軽減税率] END)"
    xSql = xSql & "       ELSE (CASE WHEN S_仕入伝票HF.[精算仕入日] >= [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] THEN [M_ｺﾝﾄﾛｰﾙ].[新消費税率] ELSE [M_ｺﾝﾄﾛｰﾙ].[旧消費税率] END)"
    xSql = xSql & "       END AS 消費税率"
    '消費税区分…0:外税 1:内税 2:非課税 ※内税対応前分の内税は既存に合わせて一旦9で登録しておく
    xSql = xSql & "     , CASE"
    xSql = xSql & "       WHEN " & xsqlTaxKubun & " = 1 AND dbo.fn_GetGetsudo(S_仕入伝票HF.[精算仕入日], [M_企業仕入先].[締日], 1) < '" & xstrReducedTaxRateStartMonth & "'"
    xSql = xSql & "       THEN 9"
    xSql = xSql & "       ELSE " & xsqlTaxKubun
    xSql = xSql & "       END AS 消費税区分"
    xSql = xSql & "     , [M_企業仕入先].[消費税端数処理区分]"
    '税抜金額
    '…内税商品・内税対応後：税抜単価×仕入数量（※合計端数処理・消費税端数処理ではない）
    '…内税商品・内税対応前：仕入金額（※税抜処理は後述・既存通り）
    '…その他(外税・非課税)：仕入金額
    xSql = xSql & "     , CASE WHEN S_仕入伝票HF.[伝票区分] = 1 THEN -1 ELSE 1 END *"
    xSql = xSql & "       CASE"
    xSql = xSql & "       WHEN " & xsqlTaxKubun & " = 1 AND dbo.fn_GetGetsudo(S_仕入伝票HF.[精算仕入日], [M_企業仕入先].[締日], 1) >= '" & xstrReducedTaxRateStartMonth & "'"
    xSql = xSql & "       THEN dbo.fn_金額計算_整数端数処理(S_仕入伝票MF.[税抜単価] * S_仕入伝票MF.[仕入数量], [M_企業仕入先].[合計端数桁数], [M_企業仕入先].[合計端数処理区分])"
    xSql = xSql & "       ELSE S_仕入伝票MF.[仕入金額]"
    xSql = xSql & "       END AS 税抜金額"
    xSql = xSql & "     , S_仕入伝票MF.摘要CD"
    xSql = xSql & "     , S_仕入伝票MF.摘要文言"
    xSql = xSql & "     , '" & G_CON_NAME_PRGM & "'"
    xSql = xSql & "     , '" & vstrCreateDate & "'"
    xSql = xSql & "  FROM S_仕入伝票HF WITH (NOLOCK)"
    xSql = xSql & "  INNER JOIN"
    xSql = xSql & "       S_仕入伝票MF WITH (NOLOCK)"
    xSql = xSql & "    ON S_仕入伝票HF.企業CD       = S_仕入伝票MF.企業CD"
    xSql = xSql & "   AND S_仕入伝票HF.企業伝票番号 = S_仕入伝票MF.企業伝票番号"
    xSql = xSql & "  LEFT JOIN [M_企業仕入先] WITH (NOLOCK)"
    xSql = xSql & "    ON [M_企業仕入先].[企業CD] = S_仕入伝票HF.[企業CD]"
    xSql = xSql & "   AND [M_企業仕入先].[仕入先CD] = S_仕入伝票HF.[仕入先CD]"
    xSql = xSql & "  LEFT JOIN [M_ｺﾝﾄﾛｰﾙ] WITH (NOLOCK)"
    xSql = xSql & "    ON [M_ｺﾝﾄﾛｰﾙ].[ID] = 1"
    xSql = xSql & "  LEFT JOIN"
    xSql = xSql & "       M_業者企業食材 WITH (NOLOCK)"
    xSql = xSql & "    ON S_仕入伝票HF.企業CD       = M_業者企業食材.企業CD"
    xSql = xSql & "   AND S_仕入伝票HF.仕入先CD     = M_業者企業食材.業者CD"
    xSql = xSql & "   AND S_仕入伝票MF.業者食材CD   = M_業者企業食材.業者食材CD"
    xSql = xSql & "  LEFT JOIN"
    xSql = xSql & "       D_消費税区分切替 WITH (NOLOCK)"
    xSql = xSql & "    ON S_仕入伝票HF.企業CD       = D_消費税区分切替.企業CD"
    xSql = xSql & "   AND S_仕入伝票HF.仕入先CD     = D_消費税区分切替.仕入先CD"
    xSql = xSql & " WHERE S_仕入伝票HF.企業CD       =  " & vstrSyosaiKigyoCd
    xSql = xSql & "   AND S_仕入伝票HF.仕入先CD     =  " & vstrSyosaiShiireCd
    xSql = xSql & "   AND S_仕入伝票HF.精算仕入日  >= '" & vstrDateFrom & "'"
    xSql = xSql & "   AND S_仕入伝票HF.精算仕入日  <= '" & vstrDateTo & "'"
    If vintSyuyakuKbn = 0 Then
        If CInt(vstrSyosaiEigyoCd) = 0 Then
            xSql = xSql & "   AND S_仕入伝票HF.仕入先営業所CD NOT IN"
            xSql = xSql & "         (SELECT 店舗CD"
            xSql = xSql & "            FROM D_請求個別 "
            xSql = xSql & "           WHERE 企業CD   = " & vstrSyosaiShiireCd
            xSql = xSql & "             AND 設定区分 = 2"
            xSql = xSql & "         )"
        Else
            xSql = xSql & "   AND S_仕入伝票HF.仕入先営業所CD = " & vstrSyosaiEigyoCd
        End If
    End If
    If vintKigyoKbn = G_CON_KIGYO_KBN_KIGYO Then
        xSql = xSql & "   AND S_仕入伝票HF.店舗CD NOT IN"
        xSql = xSql & "         (SELECT 店舗CD"
        xSql = xSql & "            FROM D_請求集約 "
        xSql = xSql & "           WHERE 企業CD   = " & vstrMainKigyoCd
        xSql = xSql & "             AND 店舗CD  <> " & vstrMainTenpoCd
        xSql = xSql & "             AND 企業区分 = " & G_CON_KIGYO_KBN_KIGYO
        xSql = xSql & "         )"
        If vstrMainTenpoCd <> 0 Then
            xSql = xSql & "   AND S_仕入伝票HF.店舗CD=" & vstrMainTenpoCd
        End If
    End If
    xSql = xSql & " OPTION(RECOMPILE)"
    'SQL実行
    If Not (afAdoExecSql("afGetPassMoney", xSql)) Then
        Call asPutDBErrLog("afGetPassMoney", xSql)
        Exit Function
    End If
    
    '----------------------------------------------
    '　ワークテーブル(明細)の税抜金額を計算
    '　　…内税対応前：内税の場合は仕入金額から消費税額を算出して差し引く（消費税区分：9→1）
    '　　…内税対応後：算出済み
    '----------------------------------------------
    xSql = ""
    xSql = xSql & "UPDATE D_仕入伝票MF"
    xSql = xSql & "   SET 税抜金額 = 税抜金額 - dbo.fn_金額計算_整数端数処理((税抜金額*消費税率/(100+消費税率)), 1, 消費税端数処理区分)"
    xSql = xSql & "   ,消費税区分 = 1"
    xSql = xSql & " WHERE 請求書番号 = '" & vstrSeikyuNo & "'"
    xSql = xSql & "   AND 前回区分   =  " & vintZenkaiKbn
    xSql = xSql & "   AND 企業CD     =  " & vstrSyosaiKigyoCd
    xSql = xSql & "   AND 消費税区分 = 9"
    xSql = xSql & " OPTION(RECOMPILE)"
    'SQL実行
    If Not (afAdoExecSql("afGetPassMoney", xSql)) Then
        Call asPutDBErrLog("afGetPassMoney", xSql)
        Exit Function
    End If

    'D仕入伝票対応  条件追加 2010/10/26
    xSql = ""
    xSql = xSql & "DELETE "
    xSql = xSql & "  FROM D_仕入伝票HF"
    xSql = xSql & " WHERE 請求書番号 = '" & vstrSeikyuNo & "'"
    xSql = xSql & "   AND 前回区分   =  " & vintZenkaiKbn
    xSql = xSql & "   AND 企業CD     =  " & vstrSyosaiKigyoCd
    xSql = xSql & "   AND 仕入先CD     =  " & vstrSyosaiShiireCd
    xSql = xSql & " OPTION(RECOMPILE)"
    'SQL実行
    If Not (afAdoExecSql("afGetPassMoney", xSql)) Then
        Call asPutDBErrLog("afGetPassMoney", xSql)
        Exit Function
    End If
    
    '----------------------------------------------
    '　ワークテーブル(ヘッダ)の登録
    '----------------------------------------------
    xSql = ""
    xSql = xSql & "INSERT INTO D_仕入伝票HF"
    xSql = xSql & "     ( 請求書番号"
    xSql = xSql & "     , 前回区分"
    xSql = xSql & "     , 企業CD"
    xSql = xSql & "     , 企業伝票番号"
    xSql = xSql & "     , 元企業伝票番号"
    xSql = xSql & "     , 仕入先伝票番号"
    xSql = xSql & "     , 店舗CD"
    xSql = xSql & "     , 部門CD"
    xSql = xSql & "     , 仕入先CD"
    xSql = xSql & "     , 仕入先営業所CD"
    xSql = xSql & "     , 科目CD"
    xSql = xSql & "     , 発注日"
    xSql = xSql & "     , 仕入日"
    xSql = xSql & "     , 精算仕入日"
    xSql = xSql & "     , 検品区分"
    xSql = xSql & "     , 伝票区分"
    xSql = xSql & "     , 支払区分"
    xSql = xSql & "     , 店舗伝票合計金額"
    xSql = xSql & "     , 店舗伝票外税対象金額"
    xSql = xSql & "     , 店舗伝票外税消費税金額"
    xSql = xSql & "     , 伝票合計金額"
    xSql = xSql & "     , 伝票外税対象金額"
    xSql = xSql & "     , 伝票外税消費税金額"
    xSql = xSql & "     , 伝票合計税抜金額"
    xSql = xSql & "     , 検品日時"
    xSql = xSql & "     , 更新ﾌﾗｸﾞ"
    xSql = xSql & "     , 伝票発行区分"
    xSql = xSql & "     , 備考"
    xSql = xSql & "     , 摘要設定"
    xSql = xSql & "     , ﾕｰｻﾞID"
    xSql = xSql & "     , 更新日付)"
    xSql = xSql & "SELECT DISTINCT"
    xSql = xSql & "       D_仕入伝票MF.請求書番号"
    xSql = xSql & "     , D_仕入伝票MF.前回区分"
    xSql = xSql & "     , S_仕入伝票HF.企業CD"
    xSql = xSql & "     , S_仕入伝票HF.企業伝票番号"
    xSql = xSql & "     , S_仕入伝票HF.元企業伝票番号"
    xSql = xSql & "     , S_仕入伝票HF.仕入先伝票番号"
    xSql = xSql & "     , S_仕入伝票HF.店舗CD"
    xSql = xSql & "     , S_仕入伝票HF.部門CD"
    xSql = xSql & "     , S_仕入伝票HF.仕入先CD"
    xSql = xSql & "     , S_仕入伝票HF.仕入先営業所CD"
    xSql = xSql & "     , S_仕入伝票HF.科目CD"
    xSql = xSql & "     , S_仕入伝票HF.発注日"
    xSql = xSql & "     , S_仕入伝票HF.仕入日"
    xSql = xSql & "     , S_仕入伝票HF.精算仕入日"
    xSql = xSql & "     , S_仕入伝票HF.検品区分"
    xSql = xSql & "     , S_仕入伝票HF.伝票区分"
    xSql = xSql & "     , S_仕入伝票HF.支払区分"
    xSql = xSql & "     , S_仕入伝票HF.店舗伝票合計金額"
    xSql = xSql & "     , S_仕入伝票HF.店舗伝票外税対象金額"
    xSql = xSql & "     , S_仕入伝票HF.店舗伝票外税消費税金額"
    xSql = xSql & "     , S_仕入伝票HF.伝票合計金額"
    xSql = xSql & "     , S_仕入伝票HF.伝票外税対象金額"
    xSql = xSql & "     , S_仕入伝票HF.伝票外税消費税金額"
    xSql = xSql & "     , D_仕入伝票MF.合計税抜金額"
    xSql = xSql & "     , S_仕入伝票HF.検品日時"
    xSql = xSql & "     , S_仕入伝票HF.更新ﾌﾗｸﾞ"
    xSql = xSql & "     , S_仕入伝票HF.伝票発行区分"
    xSql = xSql & "     , S_仕入伝票HF.備考"
    xSql = xSql & "     , S_仕入伝票HF.摘要設定"
    xSql = xSql & "     , D_仕入伝票MF.ﾕｰｻﾞID"
    xSql = xSql & "     , D_仕入伝票MF.更新日付"
    xSql = xSql & "  FROM (SELECT 請求書番号"
    xSql = xSql & "             , 前回区分"
    xSql = xSql & "             , 企業CD"
    xSql = xSql & "             , 企業伝票番号"
    xSql = xSql & "             , SUM(税抜金額) AS 合計税抜金額"
    xSql = xSql & "             , ﾕｰｻﾞID"
    xSql = xSql & "             , 更新日付"
    xSql = xSql & "          FROM D_仕入伝票MF WITH (NOLOCK)"
    xSql = xSql & "         WHERE 請求書番号 = '" & vstrSeikyuNo & "'"
    xSql = xSql & "           AND 前回区分   =  " & vintZenkaiKbn
    xSql = xSql & "           AND 企業CD     =  " & vstrSyosaiKigyoCd
    xSql = xSql & "           AND 企業伝票番号 IN (SELECT 企業伝票番号 FROM S_仕入伝票HF WITH (NOLOCK)"
    xSql = xSql & " WHERE S_仕入伝票HF.企業CD       =  " & vstrSyosaiKigyoCd
    xSql = xSql & "   AND S_仕入伝票HF.仕入先CD     =  " & vstrSyosaiShiireCd
    xSql = xSql & "   AND S_仕入伝票HF.精算仕入日  >= '" & vstrDateFrom & "'"
    xSql = xSql & "   AND S_仕入伝票HF.精算仕入日  <= '" & vstrDateTo & "')"
    xSql = xSql & "         GROUP BY"
    xSql = xSql & "               請求書番号"
    xSql = xSql & "             , 前回区分"
    xSql = xSql & "             , 企業CD"
    xSql = xSql & "             , 企業伝票番号"
    xSql = xSql & "             , ﾕｰｻﾞID"
    xSql = xSql & "             , 更新日付"
    xSql = xSql & "       ) D_仕入伝票MF"
    xSql = xSql & "  LEFT JOIN"
    xSql = xSql & "       S_仕入伝票HF  WITH (NOLOCK)"
    xSql = xSql & "    ON D_仕入伝票MF.企業CD       = S_仕入伝票HF.企業CD"
    xSql = xSql & "   AND D_仕入伝票MF.企業伝票番号 = S_仕入伝票HF.企業伝票番号"
    xSql = xSql & " OPTION(RECOMPILE)"
    'SQL実行
    If Not (afAdoExecSql("afGetPassMoney", xSql)) Then
        Call asPutDBErrLog("afGetPassMoney", xSql)
        Exit Function
    End If
    
    
    '----------------------------------------------
    '　登録した通過金額の総計を取得
    '----------------------------------------------
    xSql = ""
    xSql = xSql & "SELECT SUM(IsNull(税抜金額,0))"
    xSql = xSql & "  FROM D_仕入伝票MF"
    xSql = xSql & " WHERE 請求書番号 = '" & vstrSeikyuNo & "'"
    xSql = xSql & "   AND 前回区分   =  " & vintZenkaiKbn
    xSql = xSql & "   AND 企業CD     =  " & vstrSyosaiKigyoCd
    
    'D_仕入伝票　対応
    xSql = xSql & " and 企業伝票番号 in("
    xSql = xSql & " select 企業伝票番号 from  d_仕入伝票HF"
    xSql = xSql & " where 請求書番号 ='" & vstrSeikyuNo & "'"
    xSql = xSql & " and 前回区分 = " & vintZenkaiKbn
    xSql = xSql & " and 企業CD = " & vstrSyosaiKigyoCd
    xSql = xSql & " and 仕入先CD = " & vstrSyosaiShiireCd
    If vintSyuyakuKbn = 0 Then
        If CInt(vstrSyosaiEigyoCd) = 0 Then
            xSql = xSql & "   AND d_仕入伝票HF.仕入先営業所CD NOT IN"
            xSql = xSql & "         (SELECT 店舗CD"
            xSql = xSql & "            FROM D_請求個別 "
            xSql = xSql & "           WHERE 企業CD   = " & vstrSyosaiShiireCd
            xSql = xSql & "             AND 設定区分 = 2"
            xSql = xSql & "         )"
        Else
            xSql = xSql & "   AND d_仕入伝票HF.仕入先営業所CD = " & vstrSyosaiEigyoCd
        End If
    End If
    If vintKigyoKbn = G_CON_KIGYO_KBN_KIGYO Then
        xSql = xSql & "   AND d_仕入伝票HF.店舗CD NOT IN"
        xSql = xSql & "         (SELECT 店舗CD"
        xSql = xSql & "            FROM D_請求集約 "
        xSql = xSql & "           WHERE 企業CD   = " & vstrMainKigyoCd
        xSql = xSql & "             AND 店舗CD  <> " & vstrMainTenpoCd
        xSql = xSql & "             AND 企業区分 = " & G_CON_KIGYO_KBN_KIGYO
        xSql = xSql & "         )"
        If vstrMainTenpoCd <> 0 Then
            xSql = xSql & "   AND d_仕入伝票HF.店舗CD=" & vstrMainTenpoCd
        End If
    End If
    xSql = xSql & " )"
    'SQL実行
    Select Case cDaoSel2Mem(xSql, xstrData())
        Case SQL_NG         '【ｴﾗｰ】
            Call asPutDBErrLog("afGetPassMoney", xSql)
            Exit Function
        Case SQL_DATA_NONE  '【ﾃﾞｰﾀなし】
            vlngMeisaiNum = 0
            afGetPassMoney = SQL_DATA_NONE
        Case SQL_SUCCESS    '【ﾃﾞｰﾀあり】
            If (xstrData(0, 0) = "") Then
                vlngMeisaiNum = 0
                afGetPassMoney = SQL_DATA_NONE
            Else
                vlngMeisaiNum = CLng(xstrData(0, 0))
                afGetPassMoney = SQL_SUCCESS
            End If
    End Select
    
    '========== ログ出力 ==========
    Call asPutLog("afGetPassMoney", "　　通過金額：" & vlngMeisaiNum)
    
    '正常終了
    Exit Function
Err_Proc:
    Call asPutErrLog("afGetPassMoney")
End Function


Public Function afGetFaxOrLineNum(ByVal vintKakinKbn As Integer _
                                , ByVal vintKigyoKbn As Integer _
                                , ByVal vintSyuyakuKbn As Integer _
                                , ByVal vstrSyosaiKigyoCd As String _
                                , ByVal vstrSyosaiShiireCd As String _
                                , ByVal vstrSyosaiEigyoCd As String _
                                , ByVal vstrMainKigyoCd As String _
                                , ByVal vstrMainTenpoCd As String _
                                , ByVal vstrDateFrom As String _
                                , ByVal vstrDateTo As String _
                                , ByRef vlngMeisaiNum As Long) As Integer
'************************************************************************
'*  関数名　　: Public Function afGetFaxOrLineNum() AS Integer
'*  版数　　　: 001
'*  機能概要　: 対象期間内の課金対象Fax枚数または発注行数を取得
'*  引数　　　: vintKakinKbn      ：課金区分(3:発注行数、4:Fax)
'*      　　　: vintKigyoKbn      ：企業区分
'*      　　　: vintSyuyakuKbn    ：集約区分
'*      　　　: vstrSyosaiKigyoCd ：Syosai企業CD
'*      　　　: vstrSyosaiShiireCd：Syosai仕入先CD
'*      　　　: vstrSyosaiEigyoCd ：Syosai営業所CD
'*      　　　: vstrMainKigyoCd   ：Main企業CD
'*      　　　: vstrMainTenpoCd   ：Main店舗CD
'*      　　　: vstrDateFrom      ：請求対象期間開始日
'*      　　　: vstrDateTo        ：請求対象期間終了日
'*      　　　: vlngMeisaiNum     ：取得明細数(OUT)
'*  戻り値　　: SQL_SUCCESS:成功、SQL_DATA_NONE:ﾃﾞｰﾀなし、SQL_NG:失敗
'*  備考　　　:
'*  更新履歴　: 2009/08/10 Ver 001 版数を001とする By 鈴木
'*  更新履歴　: 2011/02/02 Ver 002 版数を002とする By 土井
'************************************************************************
    Dim xFieldNm   As String
    Dim xSql       As String
    Dim xstrData() As String

On Error GoTo Err_Proc
    
    afGetFaxOrLineNum = SQL_NG
    
    
    '課金区分に応じて取得項目を変更
    If vintKakinKbn = G_CON_KAKIN_KBN_LINE Then
        xFieldNm = "発注行数"
    Else
        xFieldNm = "伝票枚数"
    End If
    
    '========== ログ出力 ==========
    Call asPutLog("afGetFaxOrLineNum", "課金" & xFieldNm & "取得処理開始")
    
    
    'SQL作成
    xSql = ""
    xSql = xSql & "SELECT SUM(D_発注締め." & xFieldNm & ")"
    xSql = xSql & "  FROM D_発注締め"
    xSql = xSql & " INNER JOIN M_企業"
    xSql = xSql & "    ON D_発注締め.企業CD=M_企業.企業CD"
    xSql = xSql & "  LEFT JOIN M_仕入先営業所設定 "
    xSql = xSql & "    ON D_発注締め.企業CD=M_仕入先営業所設定.企業CD "
    xSql = xSql & "   AND D_発注締め.店舗CD=M_仕入先営業所設定.店舗CD "
    xSql = xSql & "   AND D_発注締め.仕入先CD=M_仕入先営業所設定.仕入先CD "
    xSql = xSql & " WHERE D_発注締め.仕入先CD      =  " & vstrSyosaiShiireCd
    xSql = xSql & "   AND D_発注締め.発注締年月日 >= '" & vstrDateFrom & "'"
    xSql = xSql & "   AND D_発注締め.発注締年月日 <= '" & vstrDateTo & "'"
    xSql = xSql & "   AND D_発注締め.企業CD        =  " & vstrSyosaiKigyoCd
    If vintSyuyakuKbn = 0 Then
        If CInt(vstrSyosaiEigyoCd) = 0 Then
            'Rev 11.2.2 営業所CD=0と関連付いているﾃﾞｰﾀが取得できていないﾊﾞｸﾞ修正
            'xSql = xSql & " AND M_仕入先営業所設定.営業所CD NOT IN ("
            xSql = xSql & " AND ISNULL(M_仕入先営業所設定.営業所CD,0) NOT IN ("
            xSql = xSql & "    SELECT 店舗CD FROM D_請求個別 "
            xSql = xSql & "     WHERE 企業CD = " & vstrSyosaiShiireCd
            xSql = xSql & "       AND 設定区分 = 2) "
        Else
            xSql = xSql & " AND M_仕入先営業所設定.営業所CD = " & vstrSyosaiEigyoCd
        End If
    End If
    If vintKigyoKbn = G_CON_KIGYO_KBN_KIGYO Then
        xSql = xSql & " AND D_発注締め.店舗CD NOT IN ("
        xSql = xSql & "    SELECT 店舗CD FROM D_請求集約 "
        xSql = xSql & "    WHERE 企業CD      = " & vstrMainKigyoCd
        xSql = xSql & "      AND 店舗CD     <> " & vstrMainTenpoCd
        xSql = xSql & "      AND 集約企業CD <> " & vstrSyosaiShiireCd
        xSql = xSql & "      AND 企業区分 = " & G_CON_KIGYO_KBN_KIGYO & ") "
    End If
    xSql = xSql & " GROUP BY D_発注締め.企業CD,M_企業.企業名称,D_発注締め.仕入先CD"
    
    'SQL実行
    Select Case cDaoSel2Mem(xSql, xstrData())
        Case SQL_DATA_NONE  '【ﾃﾞｰﾀなし】
            vlngMeisaiNum = 0
            afGetFaxOrLineNum = SQL_DATA_NONE
            
        Case SQL_NG         '【ｴﾗｰ】
            Call asPutDBErrLog("afGetFaxOrLineNum", xSql)
            
        Case SQL_SUCCESS    '【ﾃﾞｰﾀあり】
            vlngMeisaiNum = xstrData(0, 0)
            afGetFaxOrLineNum = SQL_SUCCESS
            
    End Select
    
    '========== ログ出力 ==========
    Call asPutLog("afGetFaxOrLineNum", "　　取得課金" & xFieldNm & "：" & vlngMeisaiNum)
    
    '正常終了
    Exit Function
Err_Proc:
    Call asPutErrLog("afGetFaxOrLineNum")
End Function


Public Function afGetGoodsNum(ByVal vintKigyoKbn As Integer _
                            , ByVal vstrKigyoCd As String _
                            , ByVal vstrDateFrom, ByVal vstrDateTo _
                            , ByRef vlngMeisaiNum As Long) As Integer
'************************************************************************
'*  関数名　　: Public Function afGetGoodsNum() AS Integer
'*  版数　　　: 001
'*  機能概要　: 課金対象商品数を取得する
'*  引数　　　: vintKigyoKbn ：企業区分(2:仕入先、6:メーカー)
'*      　　　: vstrKigyoCd  ：企業CD
'*      　　　: vstrDateFrom ：請求対象期間開始日
'*      　　　: vstrDateTo   ：請求対象期間終了日
'*      　　　: vlngMeisaiNum：取得明細数(OUT)
'*  戻り値　　: SQL_SUCCESS:成功、SQL_DATA_NONE:ﾃﾞｰﾀなし、SQL_NG:失敗
'*  備考　　　:
'*  更新履歴　: 2009/08/10 Ver 001 版数を001とする By 鈴木
'************************************************************************
    Dim xSql       As String
    Dim xstrData() As String
    
On Error GoTo Err_Proc
    
    afGetGoodsNum = SQL_NG
    
    '========== ログ出力 ==========
    Call asPutLog("afGetGoodsNum", "課金商品数取得処理開始")
    
    
    '企業区分別にSQL作成
    Select Case vintKigyoKbn
        Case G_CON_KIGYO_KBN_SHIIRE
            xSql = ""
            xSql = xSql & "SELECT COUNT(M_FDB商品情報_商品基本他.業者CD) AS 商品数"
            xSql = xSql & "  FROM M_FDB商品情報_商品基本他"
            xSql = xSql & "  LEFT JOIN"
            xSql = xSql & "       M_FDBASPIT使用期間"
            xSql = xSql & "    ON M_FDB商品情報_商品基本他.業者CD = M_FDBASPIT使用期間.業者CD"
            xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカーコード = M_FDBASPIT使用期間.メーカーコード"
            xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカープライベートコード = M_FDBASPIT使用期間.メーカープライベートコード"
            xSql = xSql & "   AND M_FDB商品情報_商品基本他.共通商品コード = M_FDBASPIT使用期間.共通商品コード"
            xSql = xSql & " WHERE M_FDB商品情報_商品基本他.業者CD = " & vstrKigyoCd
            xSql = xSql & "   AND ISNULL(M_FDBASPIT使用期間.ASPIT使用開始日, '0000/00/00') <= '" & vstrDateFrom & "'"
            xSql = xSql & "   AND ISNULL(M_FDBASPIT使用期間.ASPIT使用終了日, '9999/99/99') >= '" & vstrDateTo & "'"
            xSql = xSql & " GROUP BY"
            xSql = xSql & "       M_FDB商品情報_商品基本他.業者CD"
        Case G_CON_KIGYO_KBN_MAKER
            xSql = ""
            xSql = xSql & "SELECT COUNT(TBL_ﾒｰｶｰ登録商品.ASPITﾒｰｶｰCD) AS 商品数"
            xSql = xSql & "  FROM (SELECT DISTINCT"
            xSql = xSql & "               ASPITﾒｰｶｰCD"
            xSql = xSql & "             , メーカーコード"
            xSql = xSql & "             , メーカープライベートコード"
            xSql = xSql & "             , 共通商品コード"
            xSql = xSql & "          FROM VM_FDBﾒｰｶｰ登録商品"
            xSql = xSql & "       ) TBL_ﾒｰｶｰ登録商品"
            xSql = xSql & "  LEFT JOIN"
            xSql = xSql & "       M_FDBASPIT使用期間"
            xSql = xSql & "    ON M_FDBASPIT使用期間.業者CD = 0"
            xSql = xSql & "   AND TBL_ﾒｰｶｰ登録商品.メーカーコード = M_FDBASPIT使用期間.メーカーコード"
            xSql = xSql & "   AND TBL_ﾒｰｶｰ登録商品.メーカープライベートコード = M_FDBASPIT使用期間.メーカープライベートコード"
            xSql = xSql & "   AND TBL_ﾒｰｶｰ登録商品.共通商品コード = M_FDBASPIT使用期間.共通商品コード"
            xSql = xSql & " WHERE TBL_ﾒｰｶｰ登録商品.ASPITﾒｰｶｰCD = " & vstrKigyoCd
            xSql = xSql & "   AND ISNULL(M_FDBASPIT使用期間.ASPIT使用開始日, '0000/00/00') <= '" & vstrDateFrom & "'"
            xSql = xSql & "   AND ISNULL(M_FDBASPIT使用期間.ASPIT使用終了日, '9999/99/99') >= '" & vstrDateTo & "'"
            xSql = xSql & " GROUP BY"
            xSql = xSql & "       TBL_ﾒｰｶｰ登録商品.ASPITﾒｰｶｰCD"
    End Select
    
    'SQL実行
    Select Case cDaoSel2Mem(xSql, xstrData())
        Case SQL_DATA_NONE  '【ﾃﾞｰﾀなし】
            vlngMeisaiNum = 0
            afGetGoodsNum = SQL_DATA_NONE
            
        Case SQL_NG         '【ｴﾗｰ】
            Call asPutDBErrLog("afGetGoodsNum", xSql)
            Exit Function
            
        Case SQL_SUCCESS    '【ﾃﾞｰﾀあり】
            vlngMeisaiNum = xstrData(0, 0)
            afGetGoodsNum = SQL_SUCCESS
            
    End Select
    
    '========== ログ出力 ==========
    Call asPutLog("afGetGoodsNum", "　　取得課金商品数：" & vlngMeisaiNum)
    
    '正常終了
    Exit Function
Err_Proc:
    Call asPutErrLog("afGetGoodsNum")
End Function

Public Function afGetJishaGoodsNum(ByVal vstrKigyoCd As String _
                                    , ByVal vstrDateFrom _
                                    , ByVal vstrDateTo _
                                    , ByRef vlngMeisaiNum As Long) As Integer
'************************************************************************
'*  関数名　　: Public Function afGetJishaGoodsNum() AS Integer
'*  版数　　　: 001
'*  機能概要　: 自社管理食材数を取得する
'*  引数　　　: vstrKigyoCd  ：企業CD
'*      　　　: vstrDateFrom ：請求対象期間開始日
'*      　　　: vstrDateTo   ：請求対象期間終了日
'*      　　　: vlngMeisaiNum：取得明細数(OUT)
'*  戻り値　　: SQL_SUCCESS:成功、SQL_DATA_NONE:ﾃﾞｰﾀなし、SQL_NG:失敗
'*  備考　　　:
'*  更新履歴　: Rev 25.1.20  V2A9-983 (食の安心リニューアル関連)ASPITからの請求における利用料計算機能追加 (s-1296) by 伊藤
'************************************************************************
    Dim xSql       As String
    Dim xstrData() As String
    
On Error GoTo Err_Proc
    
    afGetJishaGoodsNum = SQL_NG
    
    '========== ログ出力 ==========
    Call asPutLog("afGetJishaGoodsNum", "自社管理食材数取得処理開始")
    
    
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "    COUNT([M_仕入先自社管理食材].[自社管理食材CD]) AS 件数 "
    xSql = xSql & "FROM "
    xSql = xSql & "    [M_仕入先自社管理食材] WITH (NOLOCK) "
    xSql = xSql & "    LEFT JOIN [M_FDB商品関連_仕入先自社管理食材] WITH (NOLOCK) "
    xSql = xSql & "        ON [M_仕入先自社管理食材].[仕入先CD] = [M_FDB商品関連_仕入先自社管理食材].[仕入先CD] "
    xSql = xSql & "        AND [M_仕入先自社管理食材].[自社管理食材CD] = [M_FDB商品関連_仕入先自社管理食材].[自社管理食材CD] "
    xSql = xSql & "    LEFT JOIN [M_FDB商品情報_商品基本他] WITH (NOLOCK) "
    xSql = xSql & "        ON [M_FDB商品情報_商品基本他].[業者CD] = ( "
    xSql = xSql & "            CASE "
    xSql = xSql & "                WHEN [M_FDB商品関連_仕入先自社管理食材].[FDBFLG] = 1 "
    xSql = xSql & "                    THEN 0 "
    xSql = xSql & "                ELSE [M_FDB商品関連_仕入先自社管理食材].[仕入先CD] "
    xSql = xSql & "                END "
    xSql = xSql & "        ) "
    xSql = xSql & "        AND [M_FDB商品関連_仕入先自社管理食材].[メーカーコード] = [M_FDB商品情報_商品基本他].[メーカーコード] "
    xSql = xSql & "        AND [M_FDB商品関連_仕入先自社管理食材].[メーカープライベートコード] = [M_FDB商品情報_商品基本他].[メーカープライベートコード] "
    xSql = xSql & "        AND [M_FDB商品関連_仕入先自社管理食材].[共通商品コード] = [M_FDB商品情報_商品基本他].[共通商品コード] "
    xSql = xSql & "    LEFT JOIN [M_FDBASPIT使用期間] "
    xSql = xSql & "        ON [M_FDB商品情報_商品基本他].[メーカーコード] = [M_FDBASPIT使用期間].[メーカーコード] "
    xSql = xSql & "        AND [M_FDB商品情報_商品基本他].[メーカープライベートコード] = [M_FDBASPIT使用期間].[メーカープライベートコード] "
    xSql = xSql & "        AND [M_FDB商品情報_商品基本他].[共通商品コード] = [M_FDBASPIT使用期間].[共通商品コード] "
    xSql = xSql & "        AND [M_FDB商品情報_商品基本他].[業者CD] = [M_FDBASPIT使用期間].[業者CD] "
    xSql = xSql & "WHERE "
    xSql = xSql & "    [M_仕入先自社管理食材] .[仕入先CD] = " & vstrKigyoCd
    xSql = xSql & "    AND ISNULL([M_FDBASPIT使用期間].[ASPIT使用開始日], '0000/00/00') <= '" & vstrDateFrom & "'"
    xSql = xSql & "    AND ISNULL([M_FDBASPIT使用期間].[ASPIT使用終了日], '9999/99/99') >= '" & vstrDateTo & "'"
    
    'SQL実行
    Select Case cDaoSel2Mem(xSql, xstrData())
        Case SQL_DATA_NONE  '【ﾃﾞｰﾀなし】
            vlngMeisaiNum = 0
            afGetJishaGoodsNum = SQL_DATA_NONE
        Case SQL_NG         '【ｴﾗｰ】
            Call asPutDBErrLog("afGetJishaGoodsNum", xSql)
            Exit Function
        Case SQL_SUCCESS    '【ﾃﾞｰﾀあり】
            vlngMeisaiNum = xstrData(0, 0)
            afGetJishaGoodsNum = SQL_SUCCESS
    End Select
    
    '========== ログ出力 ==========
    Call asPutLog("afGetJishaGoodsNum", "　　自社管理食材数：" & vlngMeisaiNum)
    
    '正常終了
    Exit Function
Err_Proc:
    Call asPutErrLog("afGetJishaGoodsNum")
End Function

Public Function afGetKanrenGoodsNum(ByVal vstrKigyoCd As String _
                                    , ByVal vstrDateFrom _
                                    , ByVal vstrDateTo _
                                    , ByRef vlngMeisaiNum As Long) As Integer
'************************************************************************
'*  関数名　　: Public Function afGetKanrenGoodsNum() AS Integer
'*  版数　　　: 001
'*  機能概要　: 関連付け商品数を取得する
'*  引数　　　: vstrKigyoCd  ：企業CD
'*      　　　: vstrDateFrom ：請求対象期間開始日
'*      　　　: vstrDateTo   ：請求対象期間終了日
'*      　　　: vlngMeisaiNum：取得明細数(OUT)
'*  戻り値　　: SQL_SUCCESS:成功、SQL_DATA_NONE:ﾃﾞｰﾀなし、SQL_NG:失敗
'*  備考　　　:
'*  更新履歴　: Rev 25.1.20  V2A9-983 (食の安心リニューアル関連)ASPITからの請求における利用料計算機能追加 (s-1296) by 伊藤
'************************************************************************
    Dim xSql       As String
    Dim xstrData() As String
    
On Error GoTo Err_Proc
    
    afGetKanrenGoodsNum = SQL_NG
    
    '========== ログ出力 ==========
    Call asPutLog("afGetKanrenGoodsNum", "関連付け商品数取得処理開始")
    
    
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "    COUNT(TMP.[業者食材CD]) AS 件数 "
    xSql = xSql & "FROM "
    xSql = xSql & "    ( "
    xSql = xSql & "        SELECT "
    xSql = xSql & "            [M_業者企業食材].[業者食材CD] "
    xSql = xSql & "            , [M_業者企業食材].[業者食材名称] "
    xSql = xSql & "        FROM "
    xSql = xSql & "            [M_業者企業食材] "
    xSql = xSql & "            INNER JOIN [M_企業選択] "
    xSql = xSql & "                ON [M_業者企業食材].[業者CD] = [M_企業選択].仕入先CD "
    xSql = xSql & "                AND [M_業者企業食材].[企業CD] = [M_企業選択].[企業CD] "
    xSql = xSql & "            LEFT JOIN ( "
    xSql = xSql & "                SELECT "
    xSql = xSql & "                    [M_FDB商品関連].[業者食材CD] "
    xSql = xSql & "                    ,[M_FDB商品関連].[業者CD] "
    xSql = xSql & "                    ,[M_FDB商品関連].[企業CD] "
    xSql = xSql & "                FROM "
    xSql = xSql & "                    [M_FDB商品情報_商品基本他] "
    xSql = xSql & "                    INNER JOIN [M_FDB商品関連] "
    xSql = xSql & "                        ON ( "
    xSql = xSql & "                            [M_FDB商品情報_商品基本他].[メーカーコード] = [M_FDB商品関連].[メーカーコード] "
    xSql = xSql & "                            AND [M_FDB商品情報_商品基本他].[メーカープライベートコード] = [M_FDB商品関連].[メーカープライベートコード] "
    xSql = xSql & "                            AND [M_FDB商品情報_商品基本他].[共通商品コード] = [M_FDB商品関連].[共通商品コード] "
    xSql = xSql & "                            AND [M_FDB商品情報_商品基本他].[業者CD] = ( "
    xSql = xSql & "                                SELECT "
    xSql = xSql & "                                    CASE "
    xSql = xSql & "                                        WHEN [M_FDB商品関連].[FDBFLG] = 1 "
    xSql = xSql & "                                            THEN 0 "
    xSql = xSql & "                                        ELSE [M_FDB商品関連].[業者CD] "
    xSql = xSql & "                                        END "
    xSql = xSql & "                            ) "
    xSql = xSql & "                        ) "
    xSql = xSql & "                    LEFT JOIN [M_FDBASPIT使用期間] "
    xSql = xSql & "                        ON ( "
    xSql = xSql & "                            [M_FDB商品情報_商品基本他].[メーカーコード] = [M_FDBASPIT使用期間].[メーカーコード] "
    xSql = xSql & "                            AND [M_FDB商品情報_商品基本他].[メーカープライベートコード] = [M_FDBASPIT使用期間].[メーカープライベートコード] "
    xSql = xSql & "                            AND [M_FDB商品情報_商品基本他].[共通商品コード] = [M_FDBASPIT使用期間].[共通商品コード] "
    xSql = xSql & "                            AND [M_FDB商品情報_商品基本他].[業者CD] = [M_FDBASPIT使用期間].[業者CD] "
    xSql = xSql & "                        ) "
    xSql = xSql & "                WHERE "
    xSql = xSql & "                    ISNULL([M_FDBASPIT使用期間].[ASPIT使用開始日], '0000/00/00') <= '" & vstrDateFrom & "'"
    xSql = xSql & "                    AND ISNULL([M_FDBASPIT使用期間].[ASPIT使用終了日], '9999/99/99') >= '" & vstrDateTo & "'"
    xSql = xSql & "            ) [M_FDB商品関連] "
    xSql = xSql & "                ON [M_業者企業食材].[業者食材CD] = [M_FDB商品関連].[業者食材CD] "
    xSql = xSql & "                AND [M_業者企業食材].[業者CD] = [M_FDB商品関連].[業者CD] "
    xSql = xSql & "                AND [M_業者企業食材].[企業CD] = [M_FDB商品関連].[企業CD] "
    xSql = xSql & "            LEFT JOIN ( "
    xSql = xSql & "                SELECT "
    xSql = xSql & "                    [M_FDB商品関連].[業者食材CD] "
    xSql = xSql & "                    ,[M_FDB商品関連].[業者CD] "
    xSql = xSql & "                    ,[M_FDB商品関連].[企業CD] "
    xSql = xSql & "                FROM "
    xSql = xSql & "                    [M_FDB商品情報_商品基本他] "
    xSql = xSql & "                    INNER JOIN [M_FDB商品関連] "
    xSql = xSql & "                        ON ( "
    xSql = xSql & "                            [M_FDB商品情報_商品基本他].[メーカーコード] = [M_FDB商品関連].[メーカーコード] "
    xSql = xSql & "                            AND [M_FDB商品情報_商品基本他].[メーカープライベートコード] = [M_FDB商品関連].[メーカープライベートコード] "
    xSql = xSql & "                            AND [M_FDB商品情報_商品基本他].[共通商品コード] = [M_FDB商品関連].[共通商品コード] "
    xSql = xSql & "                            AND [M_FDB商品情報_商品基本他].[業者CD] = ( "
    xSql = xSql & "                                SELECT "
    xSql = xSql & "                                    CASE "
    xSql = xSql & "                                        WHEN [M_FDB商品関連].[FDBFLG] = 1 "
    xSql = xSql & "                                            THEN 0 "
    xSql = xSql & "                                        ELSE [M_FDB商品関連].[業者CD] "
    xSql = xSql & "                                        END "
    xSql = xSql & "                            ) "
    xSql = xSql & "                        ) "
    xSql = xSql & "                    LEFT JOIN [M_FDBASPIT使用期間] "
    xSql = xSql & "                        ON ( "
    xSql = xSql & "                            [M_FDB商品情報_商品基本他].[メーカーコード] = [M_FDBASPIT使用期間].[メーカーコード] "
    xSql = xSql & "                            AND [M_FDB商品情報_商品基本他].[メーカープライベートコード] = [M_FDBASPIT使用期間].[メーカープライベートコード] "
    xSql = xSql & "                            AND [M_FDB商品情報_商品基本他].[共通商品コード] = [M_FDBASPIT使用期間].[共通商品コード] "
    xSql = xSql & "                            AND [M_FDB商品情報_商品基本他].[業者CD] = [M_FDBASPIT使用期間].[業者CD] "
    xSql = xSql & "                        ) "
    xSql = xSql & "                WHERE "
    xSql = xSql & "                    ISNULL([M_FDBASPIT使用期間].ASPIT使用開始日, '0000/00/00') <= '" & vstrDateFrom & "'"
    xSql = xSql & "                    AND ISNULL([M_FDBASPIT使用期間].ASPIT使用終了日, '9999/99/99') >= '" & vstrDateTo & "'"
    xSql = xSql & "            ) [全企業FDB商品関連] "
    xSql = xSql & "                ON [M_業者企業食材].[業者食材CD] = [全企業FDB商品関連].[業者食材CD] "
    xSql = xSql & "                AND [M_業者企業食材].[業者CD] = [全企業FDB商品関連].[業者CD] "
    xSql = xSql & "                AND [全企業FDB商品関連].[企業CD] = 0 "
    xSql = xSql & "            LEFT JOIN [M_企業修正] "
    xSql = xSql & "                ON [M_業者企業食材].[企業CD] = [M_企業修正].[企業CD] "
    xSql = xSql & "        WHERE "
    xSql = xSql & "            [M_業者企業食材].[業者CD] = " & vstrKigyoCd
    xSql = xSql & "            AND [M_業者企業食材].[商品情報管理区分] = 0 "
    xSql = xSql & "            AND [M_企業修正].[食の安心情報ｻｰﾋﾞｽ使用区分] = 1 "
    xSql = xSql & "            AND ( "
    xSql = xSql & "                [M_FDB商品関連].[業者食材CD] IS NOT NULL "
    xSql = xSql & "                OR [全企業FDB商品関連].[業者食材CD] IS NOT NULL "
    xSql = xSql & "            ) "
    xSql = xSql & "        UNION "
    xSql = xSql & "        SELECT "
    xSql = xSql & "            [FD_ﾒｰﾙ送信ﾘｽﾄ].[業者食材CD] "
    xSql = xSql & "            , [FD_ﾒｰﾙ送信ﾘｽﾄ].[業者食材名称] "
    xSql = xSql & "        FROM "
    xSql = xSql & "            [FD_ﾒｰﾙ送信ﾘｽﾄ] "
    xSql = xSql & "            LEFT JOIN [M_FDB商品関連] "
    xSql = xSql & "                ON [FD_ﾒｰﾙ送信ﾘｽﾄ].[企業CD] = [M_FDB商品関連].[企業CD] "
    xSql = xSql & "                AND [FD_ﾒｰﾙ送信ﾘｽﾄ].[業者CD] = [M_FDB商品関連].[業者CD] "
    xSql = xSql & "                AND [FD_ﾒｰﾙ送信ﾘｽﾄ].[業者食材CD] = [M_FDB商品関連].[業者食材CD] "
    xSql = xSql & "            LEFT JOIN [M_FDB商品関連] [全企業FDB商品関連] "
    xSql = xSql & "                ON [FD_ﾒｰﾙ送信ﾘｽﾄ].[企業CD] = [全企業FDB商品関連].[企業CD] "
    xSql = xSql & "                AND [全企業FDB商品関連].[企業CD] = 0 "
    xSql = xSql & "                AND [FD_ﾒｰﾙ送信ﾘｽﾄ].[業者CD] = [全企業FDB商品関連].[業者CD] "
    xSql = xSql & "                AND [FD_ﾒｰﾙ送信ﾘｽﾄ].[業者食材CD] = [全企業FDB商品関連].[業者食材CD] "
    xSql = xSql & "            LEFT JOIN [M_業者企業食材] "
    xSql = xSql & "                ON [FD_ﾒｰﾙ送信ﾘｽﾄ].[企業CD] = [M_業者企業食材].[企業CD] "
    xSql = xSql & "                AND [FD_ﾒｰﾙ送信ﾘｽﾄ].[業者CD] = [M_業者企業食材].[業者CD] "
    xSql = xSql & "                AND [FD_ﾒｰﾙ送信ﾘｽﾄ].[業者食材CD] = [M_業者企業食材].[業者食材CD] "
    xSql = xSql & "                AND [FD_ﾒｰﾙ送信ﾘｽﾄ].[業者食材名称] = [M_業者企業食材].[業者食材名称] "
    xSql = xSql & "        WHERE "
    xSql = xSql & "            [FD_ﾒｰﾙ送信ﾘｽﾄ].[業者CD] = " & vstrKigyoCd
    xSql = xSql & "            AND [FD_ﾒｰﾙ送信ﾘｽﾄ].[新規ﾌﾗｸﾞ] = 1 "
    xSql = xSql & "            AND [M_業者企業食材].[業者食材CD] IS NULL "
    xSql = xSql & "            AND ( "
    xSql = xSql & "                [M_FDB商品関連].[業者食材CD] IS NOT NULL "
    xSql = xSql & "                OR [全企業FDB商品関連].[業者食材CD] IS NOT NULL "
    xSql = xSql & "            ) "
    xSql = xSql & "    ) AS TMP "
    xSql = xSql & "WHERE "
    xSql = xSql & "    NOT EXISTS ( "
    xSql = xSql & "        SELECT "
    xSql = xSql & "            * "
    xSql = xSql & "        FROM "
    xSql = xSql & "            [M_仕入先自社管理食材] "
    xSql = xSql & "        WHERE "
    xSql = xSql & "            [M_仕入先自社管理食材].[仕入先CD] = " & vstrKigyoCd
    xSql = xSql & "            AND [M_仕入先自社管理食材].[自社管理食材CD] = TMP.[業者食材CD] "
    xSql = xSql & "    ) "
    
    'SQL実行
    Select Case cDaoSel2Mem(xSql, xstrData())
        Case SQL_DATA_NONE  '【ﾃﾞｰﾀなし】
            vlngMeisaiNum = 0
            afGetKanrenGoodsNum = SQL_DATA_NONE
        Case SQL_NG         '【ｴﾗｰ】
            Call asPutDBErrLog("afGetKanrenGoodsNum", xSql)
            Exit Function
        Case SQL_SUCCESS    '【ﾃﾞｰﾀあり】
            vlngMeisaiNum = xstrData(0, 0)
            afGetKanrenGoodsNum = SQL_SUCCESS
    End Select
    
    '========== ログ出力 ==========
    Call asPutLog("afGetKanrenGoodsNum", "　　関連付け商品数：" & vlngMeisaiNum)
    
    '正常終了
    Exit Function
Err_Proc:
    Call asPutErrLog("afGetKanrenGoodsNum")
End Function

Public Function afZenGetGoodsNum(ByVal vstrSeikyushoNo As String _
                            , ByVal vstrJKigyoCd As String _
                            , ByVal vstrKigyoCd As String _
                            , ByVal vstrTenpoCd As String _
                            , ByRef vlngMeisaiNum As Long _
                            , ByVal vIsNewRyokinTaikei As Integer _
                            , Optional vIntShohinKbn As Integer = 0) As Integer
'************************************************************************
'*  関数名　　: Public Function afZenGetGoodsNum() AS Integer
'*  版数　　　: 001
'*  機能概要　: 前回請求の課金対象商品数を取得する
'*  引数　　　: vstrSeikyushoNo ：前回請求書番号
'*      　　　: vstrJKigyoCd    ：自企業CD
'*      　　　: vstrKigyoCd     ：企業CD
'*      　　　: vstrTenpoCd     ：店舗CD
'*      　　　: vlngMeisaiNum   ：取得明細数(OUT)
'*      　　　: vIsNewRyokinTaikei : 新料金体系ﾌﾗｸﾞ(0：旧料金体系 1：新料金体系)
'*      　　　: vintShohinKbn    : 新料金体系商品数区分(1：自社管理食材数 2：関連付け商品数)
'*  戻り値　　: SQL_SUCCESS:成功、SQL_DATA_NONE:ﾃﾞｰﾀなし、SQL_NG:失敗
'*  備考　　　:
'*  更新履歴　: 2011/03/03 Ver 001 版数を001とする By 鈴木
'*            : Rev 11.12.26 抽出条件を修正 By 鈴木
'*            : Rev 25.1.20  V2A9-983 (食の安心リニューアル関連)ASPITからの請求における利用料計算機能追加 (s-1296) by 伊藤
'************************************************************************
    Dim xSql       As String
    Dim xstrData() As String
    
On Error GoTo Err_Proc
    
    afZenGetGoodsNum = SQL_NG
    
    '========== ログ出力 ==========
    Call asPutLog("afZenGetGoodsNum", "前回課金商品数取得処理開始")
    
    'SQL作成
    xSql = ""
    xSql = xSql & "SELECT IsNull(SUM(明細金額), 0)"
    xSql = xSql & "  FROM D_請求書履歴明細"
    xSql = xSql & " WHERE 請求書番号 = '" & vstrSeikyushoNo & "'"
    xSql = xSql & "   AND 自企業CD   = " & vstrJKigyoCd
    'xSql = xSql & "   AND 企業CD     = " & vstrKigyoCd
    xSql = xSql & "   AND 店舗CD     = " & vstrTenpoCd
    xSql = xSql & "   AND 課金区分   = 5"
    xSql = xSql & "   AND 前月ﾌﾗｸﾞ   = 0"
    xSql = xSql & "   AND 明細ﾌﾗｸﾞ   = 0"
    xSql = xSql & "   AND 単価料率 Is Not Null"
    xSql = xSql & "   AND 明細金額 Is Not Null"

    If vIsNewRyokinTaikei Then
        Select Case vintShohinKbn
            Case G_CON_SHOHIN_KBN_JISHA
                xSql = xSql & "   AND 明細名称 = '" & G_CON_MEISAI_NAME_JISHA_SAFETY & "'"
            Case G_CON_SHOHIN_KBN_KANREN
                xSql = xSql & "   AND 明細名称 = '" & G_CON_MEISAI_NAME_KANREN_SAFETY & "'"
        End Select
    End If
    
    'SQL実行
    Select Case cDaoSel2Mem(xSql, xstrData())
        Case SQL_DATA_NONE  '【ﾃﾞｰﾀなし】
            vlngMeisaiNum = 0
            afZenGetGoodsNum = SQL_DATA_NONE
            
        Case SQL_NG         '【ｴﾗｰ】
            Call asPutDBErrLog("afZenGetGoodsNum", xSql)
            Exit Function
            
        Case SQL_SUCCESS    '【ﾃﾞｰﾀあり】
            vlngMeisaiNum = xstrData(0, 0)
            afZenGetGoodsNum = SQL_SUCCESS
            
    End Select
    
    '========== ログ出力 ==========
    Call asPutLog("afZenGetGoodsNum", "　　取得前月課金商品数：" & vlngMeisaiNum)
    
    '正常終了
    Exit Function
Err_Proc:
    Call asPutErrLog("afZenGetGoodsNum")
End Function



'■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■
'                              前月データ取得
'■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■

Public Function afGetZengetsuMeisai(ByVal vstrSeikyuNo As String _
                                , ByVal vintKakinKbn As Integer _
                                , ByVal vstrKigyoCd As String _
                                , ByVal vstrTenpoCd As String _
                                , ByRef vstrMeisaiGaku As String _
                                , ByRef vstrSeikyuGaku As String) As Integer
'************************************************************************
'*  関数名　　: Public Function afGetZengetsuMeisai() AS Integer
'*  版数　　　: 001
'*  機能概要　: 前月請求額取得処理
'*  引数　　　: vstrSeikyuNo  ：請求書番号
'*      　　　: vintKakinKbn  ：課金区分
'*      　　　: vstrKigyoCd   ：企業CD
'*      　　　: vstrTenpoCd   ：店舗CD
'*      　　　: vstrMeisaiGaku：明細額(OUT)
'*      　　　: vstrSeikyuGaku：請求額(OUT)
'*  戻り値　　: SQL_SUCCESS:成功、SQL_DATA_NONE:ﾃﾞｰﾀなし、SQL_NG:失敗
'*  備考　　　:
'*  更新履歴　: 2009/08/10 Ver 001 版数を001とする By 鈴木
'************************************************************************
    Dim xSql As String
    Dim xstrData() As String

On Error GoTo Err_Proc
    
    afGetZengetsuMeisai = SQL_NG
    
    '========== ログ出力 ==========
    Call asPutLog("afGetZengetsuMeisai", "前月請求額取得処理開始(課金区分:" & vintKakinKbn & ")")
    
    
    '☆明細金額取得
    xSql = ""
    xSql = xSql & "SELECT IsNull(SUM(D_請求書履歴明細.明細金額),0)"
    xSql = xSql & "     , IsNull(SUM(CASE WHEN D_請求書履歴明細.元請求金額 Is Null"
    xSql = xSql & "                       THEN IsNull(D_請求書履歴明細.請求金額,0)"
    xSql = xSql & "                       ELSE D_請求書履歴明細.元請求金額 END), 0)"
    xSql = xSql & "  FROM D_請求書履歴明細"
    xSql = xSql & " WHERE D_請求書履歴明細.請求書番号 = '" & vstrSeikyuNo & "'"
    xSql = xSql & "   AND D_請求書履歴明細.企業CD     = " & vstrKigyoCd
    xSql = xSql & "   AND D_請求書履歴明細.店舗CD     = " & vstrTenpoCd
    xSql = xSql & "   AND D_請求書履歴明細.課金区分   = " & vintKakinKbn
    xSql = xSql & "   AND D_請求書履歴明細.明細ﾌﾗｸﾞ   = 0"
    'SQL実行
    Select Case cDaoSel2Mem(xSql, xstrData())
        Case SQL_SUCCESS    '【ﾃﾞｰﾀあり】
            vstrMeisaiGaku = xstrData(0, 0)
            vstrSeikyuGaku = xstrData(1, 0)
            afGetZengetsuMeisai = SQL_SUCCESS
            '========== ログ出力 ==========
            Call asPutLog("afGetZengetsuMeisai", "　　取得前月明細額：" & vstrMeisaiGaku)
            Call asPutLog("afGetZengetsuMeisai", "　　前月請求額　　：" & vstrSeikyuGaku)
            
        Case SQL_DATA_NONE  '【ﾃﾞｰﾀなし】
            vstrMeisaiGaku = 0
            vstrSeikyuGaku = 0
            afGetZengetsuMeisai = SQL_DATA_NONE
            '========== ログ出力 ==========
            Call asPutLog("afGetZengetsuMeisai", "　　前月明細データなし")
            
        Case SQL_NG         '【ｴﾗｰ】
            Call asPutDBErrLog("afGetZengetsuMeisai", xSql)
            Exit Function
            
    End Select
    
    '正常終了
    Exit Function
Err_Proc:
    Call asPutErrLog("afGetZengetsuMeisai")
End Function


Public Function afGetZengetsuKakinKobetsu(ByVal vstrSeikyuNo As String _
                                        , ByVal vlngJiKigyoCd As Long _
                                        , ByVal vintKigyoKbn As Integer _
                                        , ByRef vlngKakinGaku As Long) As Boolean
'************************************************************************
'*  関数名　　: Public Function afGetZengetsuMeisai() AS Integer
'*  版数　　　: 001
'*  機能概要　: 前月個別課金額取得処理
'*  引数　　　: vstrSeikyuNo  ：前月の請求書番号
'*      　　　: vlngJiKigyoCd ：自企業CD
'*      　　　: vintKigyoKbn  ：企業区分
'*      　　　: vlngKakinGaku ：(OUT)課金額
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴　: 2010/02/22 Ver 001 版数を001とする By 鈴木
'************************************************************************
    Dim xSql As String
    Dim xstrData() As String

On Error GoTo Err_Proc
    
    afGetZengetsuKakinKobetsu = False
    
    '========== ログ出力 ==========
    Call asPutLog("afGetZengetsuKakinKobetsu", "前月個別課金額取得処理開始")
    
    '☆明細金額取得
    xSql = ""
    xSql = xSql & "SELECT IsNull(SUM(IsNull(D_請求書履歴明細.元請求金額, 0)), 0)"
    xSql = xSql & "  FROM D_請求書履歴明細"
    xSql = xSql & " WHERE D_請求書履歴明細.請求書番号 = '" & vstrSeikyuNo & "'"
    xSql = xSql & "   AND D_請求書履歴明細.自企業CD   = " & vlngJiKigyoCd
    xSql = xSql & "   AND D_請求書履歴明細.企業区分   = " & vintKigyoKbn
    xSql = xSql & "   AND D_請求書履歴明細.明細ﾌﾗｸﾞ   = 0"
    'SQL実行
    Select Case cDaoSel2Mem(xSql, xstrData())
        Case SQL_NG         '【ｴﾗｰ】
            Call asPutDBErrLog("afGetZengetsuKakinKobetsu", xSql)
            Exit Function
           
        Case SQL_DATA_NONE  '【ﾃﾞｰﾀなし】
            vlngKakinGaku = 0
            
        Case SQL_SUCCESS    '【ﾃﾞｰﾀあり】
            vlngKakinGaku = CLng(xstrData(0, 0))
            
    End Select
    
    '========== ログ出力 ==========
    Call asPutLog("afGetZengetsuKakinKobetsu", "　　取得前月個別課金額：" & vlngKakinGaku)
    
    '正常終了
    afGetZengetsuKakinKobetsu = True
    Exit Function
Err_Proc:
    Call asPutErrLog("afGetZengetsuKakinKobetsu")
End Function


'■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■
'                             その他データ取得
'■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■

Public Function afGetSeikyuNo(ByVal vintKigyoKbn As Integer _
                            , ByVal vstrKigyoCd As String _
                            , ByVal vstrTenpoCd As String _
                            , ByVal vstrShimeDate As String _
                            , ByRef vvarSeikyuNo As Variant _
                            , ByRef vintUpdateFlg As Integer) As Boolean
'************************************************************************
'*  関数名　　: Public Function afGetSeikyuNo() AS Boolean
'*  版数　　　: 001
'*  機能概要　: 請求書番号取得処理
'*  引数　　　: vintKigyoKbn ：企業区分
'*      　　　: vstrKigyoCd  ：企業CD
'*      　　　: vstrTenpoCd  ：店舗CD
'*      　　　: vstrShimeDate：締日
'*      　　　: vvarSeikyuNo ：請求書番号(OUT)
'*      　　　: vintUpdateFlg：更新フラグ(OUT)
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴　: 2009/08/10 Ver 001 版数を001とする By 鈴木
'*            : 2010/12/08 ver 002 更新モード時、D_仕入伝票を削除 by 山村
'************************************************************************
    Dim xSql As String
    Dim xstrData() As String

On Error GoTo Err_Proc
    
    afGetSeikyuNo = False
    
    '========== ログ出力 ==========
    Call asPutLog("afGetSeikyuNo", "請求書番号取得処理開始")
    
    'SQL作成
    xSql = ""
    xSql = xSql & "SELECT 請求書番号"
    xSql = xSql & "  FROM D_請求書履歴"
    xSql = xSql & " WHERE 企業区分 = " & vintKigyoKbn
    xSql = xSql & "   AND 企業CD   = " & vstrKigyoCd
    xSql = xSql & "   AND 店舗CD   = " & vstrTenpoCd
    xSql = xSql & "   AND 締日     = '" & vstrShimeDate & "'"
    'SQL実行
    Select Case cDaoSel2Mem(xSql, xstrData())
        Case SQL_SUCCESS    '【ﾃﾞｰﾀあり】
            '更新モードに設定
            vintUpdateFlg = 1
        Case SQL_DATA_NONE  '【ﾃﾞｰﾀなし】
            '追加モードに設定
            vintUpdateFlg = 0
        Case SQL_NG         '【ｴﾗｰ】
            Call asPutDBErrLog("afGetSeikyuNo", xSql)
            Exit Function
    End Select
    
    'モード別処理
    If vintUpdateFlg = 1 Then
        '更新モードの場合、更新対象請求番号を取得
        vvarSeikyuNo = xstrData(0, 0)
        '履歴明細を削除
        xSql = ""
        xSql = xSql & "DELETE "
        xSql = xSql & "  FROM D_請求書履歴明細"
        xSql = xSql & " WHERE 請求書番号 = '" & vvarSeikyuNo & "'"
        xSql = xSql & "   AND 明細ﾌﾗｸﾞ IN (0, 9)"
        If Not (cAdoExecSql(xSql, False)) Then
            Call asPutDBErrLog("afGetSeikyuNo", xSql)
            Exit Function
        End If
        
        'D_仕入伝票MFを削除
        xSql = ""
        xSql = xSql & "DELETE "
        xSql = xSql & "  FROM D_仕入伝票MF"
        xSql = xSql & " WHERE 請求書番号 = '" & vvarSeikyuNo & "'"
        If Not (cAdoExecSql(xSql, False)) Then
            Call asPutDBErrLog("afGetSeikyuNo", xSql)
            Exit Function
        End If
        
    Else
        '新規モードの場合、D_請求書履歴より請求書番号のMAX値を取得
        Erase xstrData
        xSql = ""
        xSql = xSql & "SELECT MAX(CONVERT(numeric,D_請求書履歴.請求書番号))"
        xSql = xSql & "  FROM D_請求書履歴"
        Select Case cDaoSel2Mem(xSql, xstrData())
            Case SQL_NG         '【ｴﾗｰ】
                Call asPutDBErrLog("afGetSeikyuNo", xSql)
                Exit Function
            Case SQL_SUCCESS    '【ﾃﾞｰﾀあり】
                vvarSeikyuNo = CLng(xstrData(0, 0)) + 1
            Case SQL_DATA_NONE  '【ﾃﾞｰﾀなし】
                vvarSeikyuNo = 1
        End Select
    End If
    
    '========== ログ出力 ==========
    Call asPutLog("afGetSeikyuNo", "　　取得請求書番号：" & vvarSeikyuNo & IIf((vintUpdateFlg = 1), "(更新)", "(新規)"))
    
    '正常終了
    afGetSeikyuNo = True
    Exit Function
Err_Proc:
    Call asPutErrLog("afGetSeikyuNo")
End Function


Public Function afGetLastKaikejimeDate(ByVal vstrKigyoCd As String _
                                    , ByVal vstrShiireCd As String _
                                    , ByRef vstrLastDate As String) As Boolean
'************************************************************************
'*  関数名　　: Public Function afGetLastKaikejimeDate() AS Boolean
'*  版数　　　: 001
'*  機能概要　: 最終買掛締年月日を取得する
'*  引数　　　: vstrKigyoCd ：企業CD
'*      　　　: vstrShiireCd：仕入先CD
'*      　　　: vstrLastDate：最終買掛締年月日(OUT)
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴　: 2009/08/10 Ver 001 版数を001とする By 鈴木
'************************************************************************
    Dim xSql As String
    Dim xstrData() As String

On Error GoTo Err_Proc
    
    '戻り値を仮設定
    afGetLastKaikejimeDate = False
    
    'SQL作成
    xSql = ""
    xSql = xSql & "SELECT MAX(買掛締年月日) AS 最終締"
    xSql = xSql & "  FROM S_買掛締F"
    xSql = xSql & " WHERE 仕入先CD = " & vstrShiireCd
    xSql = xSql & "   AND 企業CD = " & vstrKigyoCd
    'SQL実行
    Select Case cDaoSel2Mem(xSql, xstrData())
    Case SQL_SUCCESS    '【ﾃﾞｰﾀあり】
        vstrLastDate = xstrData(0, 0)
    Case SQL_DATA_NONE  '【ﾃﾞｰﾀなし】
        vstrLastDate = ""
    Case SQL_NG         '【ｴﾗｰ】
        Call asPutDBErrLog("afGetZeiritsuInfo", xSql)
        Exit Function
    End Select
    
    '正常終了
    afGetLastKaikejimeDate = True
    Exit Function
Err_Proc:
    Call asPutErrLog("afGetLastKaikejimeDate")
End Function



'■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■
'                             ワークデータ操作
'■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■

Public Function afInsertWorkTable_Kigyo(pDemandYM As String, pSkipKbn As Integer, pSkipKigyoCd As String) As Boolean
'************************************************************************
'*  関数名　　: afInsertWorkTable_Kigyo() As Boolean
'*  版数　　　: 001
'*  機能概要　: 請求対象のワークデータを作成する(企業)
'*  引数　　　: pDemandYM : 請求年月
'*      　　　: pSkipKbn : スキップ区分 ０（何もしない）、１（特定企業の処理を飛ばす）、２（特定企業の処理のみ実施する）
'*      　　　: pSkipKigyoCd  : スキップ企業CD
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴　: 2009/05/08 Ver 001 初版  by 鈴木
'************************************************************************
    
On Error GoTo Err_Proc
    
    afInsertWorkTable_Kigyo = False
    
    '========== ログ出力 ==========
    Call asPutLog("afInsertWorkTable_Kigyo", "企業請求対象ワークデータ作成処理開始")
    
    '----------------------------------------------
    '　登録SQL作成
    '----------------------------------------------
    dbSQL = ""
    dbSQL = dbSQL & "INSERT INTO WD_請求処理"
    dbSQL = dbSQL & "     ( SESSIONID"
    dbSQL = dbSQL & "     , 作成日時"
    dbSQL = dbSQL & "     , 請求年月"
    dbSQL = dbSQL & "     , 請求対象年月日F"
    dbSQL = dbSQL & "     , 請求対象年月日T"
    dbSQL = dbSQL & "     , 企業区分"
    dbSQL = dbSQL & "     , 請求先企業CD"
    dbSQL = dbSQL & "     , 請求先企業名称"
    dbSQL = dbSQL & "     , 店舗件数"
    dbSQL = dbSQL & "     , 請求額"
    dbSQL = dbSQL & "     , 企業CD"
    dbSQL = dbSQL & "     , 企業名称"
    dbSQL = dbSQL & "     , 検品済金額"
    dbSQL = dbSQL & "     , 未検品金額"
    dbSQL = dbSQL & "     , 合計金額"
    dbSQL = dbSQL & "     , 売掛差額"
    dbSQL = dbSQL & "     , 買掛締ﾌﾗｸﾞ"
    dbSQL = dbSQL & "     , 処理ｽﾃｰﾀｽ"
    dbSQL = dbSQL & "     , 処理対象ﾌﾗｸﾞ"
    dbSQL = dbSQL & "     , 請求書番号"
    dbSQL = dbSQL & "     , 請求書発行"
    dbSQL = dbSQL & "     , 締区分 ) "
    dbSQL = dbSQL & "SELECT '" & aptypeParam.strSessionId & "'"
    dbSQL = dbSQL & "     , '" & aptypeParam.strSakuseiDate & "'"
    dbSQL = dbSQL & "     , '" & pDemandYM & "'"
    dbSQL = dbSQL & "     , CASE TBL_請求.請求期間区分 "
    dbSQL = dbSQL & "       WHEN 0 THEN '" & pDemandYM & "/01'"
    dbSQL = dbSQL & "       WHEN 1 THEN (CASE TBL_請求.請求開始月 "
    dbSQL = dbSQL & "                    WHEN 1  THEN (CASE " & CInt(Right(pDemandYM, 2)) & " WHEN 1  THEN '" & CInt(Left(pDemandYM, 4) - 1) & "/08/01' WHEN 7  THEN '" & CInt(Left(pDemandYM, 4)) & "/02/01' END)"
    dbSQL = dbSQL & "                    WHEN 2  THEN (CASE " & CInt(Right(pDemandYM, 2)) & " WHEN 2  THEN '" & CInt(Left(pDemandYM, 4) - 1) & "/09/01' WHEN 8  THEN '" & CInt(Left(pDemandYM, 4)) & "/03/01' END)"
    dbSQL = dbSQL & "                    WHEN 3  THEN (CASE " & CInt(Right(pDemandYM, 2)) & " WHEN 3  THEN '" & CInt(Left(pDemandYM, 4) - 1) & "/10/01' WHEN 9  THEN '" & CInt(Left(pDemandYM, 4)) & "/04/01' END)"
    dbSQL = dbSQL & "                    WHEN 4  THEN (CASE " & CInt(Right(pDemandYM, 2)) & " WHEN 4  THEN '" & CInt(Left(pDemandYM, 4) - 1) & "/11/01' WHEN 10 THEN '" & CInt(Left(pDemandYM, 4)) & "/05/01' END)"
    dbSQL = dbSQL & "                    WHEN 5  THEN (CASE " & CInt(Right(pDemandYM, 2)) & " WHEN 5  THEN '" & CInt(Left(pDemandYM, 4) - 1) & "/12/01' WHEN 11 THEN '" & CInt(Left(pDemandYM, 4)) & "/06/01' END)"
    dbSQL = dbSQL & "                    WHEN 6  THEN (CASE " & CInt(Right(pDemandYM, 2)) & " WHEN 6  THEN '" & CInt(Left(pDemandYM, 4)) & "/01/01' WHEN 12 THEN '" & CInt(Left(pDemandYM, 4)) & "/07/01' END)"
    dbSQL = dbSQL & "                    WHEN 7  THEN (CASE " & CInt(Right(pDemandYM, 2)) & " WHEN 7  THEN '" & CInt(Left(pDemandYM, 4)) & "/02/01' WHEN 1  THEN '" & CInt(Left(pDemandYM, 4) - 1) & "/08/01' END)"
    dbSQL = dbSQL & "                    WHEN 8  THEN (CASE " & CInt(Right(pDemandYM, 2)) & " WHEN 8  THEN '" & CInt(Left(pDemandYM, 4)) & "/03/01' WHEN 2  THEN '" & CInt(Left(pDemandYM, 4) - 1) & "/09/01' END)"
    dbSQL = dbSQL & "                    WHEN 9  THEN (CASE " & CInt(Right(pDemandYM, 2)) & " WHEN 9  THEN '" & CInt(Left(pDemandYM, 4)) & "/04/01' WHEN 3  THEN '" & CInt(Left(pDemandYM, 4) - 1) & "/10/01' END)"
    dbSQL = dbSQL & "                    WHEN 10 THEN (CASE " & CInt(Right(pDemandYM, 2)) & " WHEN 10 THEN '" & CInt(Left(pDemandYM, 4)) & "/05/01' WHEN 4  THEN '" & CInt(Left(pDemandYM, 4) - 1) & "/11/01' END)"
    dbSQL = dbSQL & "                    WHEN 11 THEN (CASE " & CInt(Right(pDemandYM, 2)) & " WHEN 11 THEN '" & CInt(Left(pDemandYM, 4)) & "/06/01' WHEN 5  THEN '" & CInt(Left(pDemandYM, 4) - 1) & "/12/01' END)"
    dbSQL = dbSQL & "                    WHEN 12 THEN (CASE " & CInt(Right(pDemandYM, 2)) & " WHEN 12 THEN '" & CInt(Left(pDemandYM, 4)) & "/07/01' WHEN 6  THEN '" & CInt(Left(pDemandYM, 4) - 1) & "/01/01' END) "
    dbSQL = dbSQL & "                     END) "
    dbSQL = dbSQL & "        END "
    dbSQL = dbSQL & "     , '" & Format(DateAdd("d", -1, DateAdd("m", 1, CDate(pDemandYM & "/01"))), "yyyy/mm/dd") & "'"
    dbSQL = dbSQL & "     , 3"
    dbSQL = dbSQL & "     , TBL_請求.企業CD"
    dbSQL = dbSQL & "     , M_企業.企業名称"
    dbSQL = dbSQL & "     , TBL_請求.現店舗数 + IsNull(TBL_店舗数.件数, 0)"
    dbSQL = dbSQL & "     , 0"
    dbSQL = dbSQL & "     , 0"
    dbSQL = dbSQL & "     , ''"
    dbSQL = dbSQL & "     , 0"
    dbSQL = dbSQL & "     , 0"
    dbSQL = dbSQL & "     , 0"
    dbSQL = dbSQL & "     , 0"
    dbSQL = dbSQL & "     , 0"
    dbSQL = dbSQL & "     , 0"
    dbSQL = dbSQL & "     , 1"
    dbSQL = dbSQL & "     , ''"
    dbSQL = dbSQL & "     , 0"
    dbSQL = dbSQL & "     , 1"
    dbSQL = dbSQL & "  FROM (SELECT *"
    dbSQL = dbSQL & "          FROM D_請求"
    dbSQL = dbSQL & "         WHERE 企業区分 = 3"
    dbSQL = dbSQL & "           AND 契約開始日 Is Not Null"
    dbSQL = dbSQL & "           AND 上位企業CD = 0 "
    If pSkipKbn = 1 Then
        dbSQL = dbSQL & "           AND 企業CD NOT IN (" & pSkipKigyoCd & ") "
    ElseIf pSkipKbn = 2 Then
        dbSQL = dbSQL & "           AND 企業CD IN (" & pSkipKigyoCd & ") "
    End If
    dbSQL = dbSQL & "       ) TBL_請求"
    dbSQL = dbSQL & "  LEFT JOIN"
    dbSQL = dbSQL & "       (SELECT 企業CD"
    dbSQL = dbSQL & "             , 企業区分"
    dbSQL = dbSQL & "             , LEFT(MAX(締日),7) AS 前回締年月"
    dbSQL = dbSQL & "          FROM D_請求書履歴"
    dbSQL = dbSQL & "         GROUP BY"
    dbSQL = dbSQL & "               企業CD"
    dbSQL = dbSQL & "             , 企業区分"
    dbSQL = dbSQL & "       ) TBL_請求書履歴"
    dbSQL = dbSQL & "    ON TBL_請求.企業CD   = TBL_請求書履歴.企業CD"
    dbSQL = dbSQL & "   AND TBL_請求.企業区分 = TBL_請求書履歴.企業区分"
    dbSQL = dbSQL & " INNER JOIN"
    dbSQL = dbSQL & "       M_企業"
    dbSQL = dbSQL & "    ON TBL_請求.企業CD = M_企業.企業CD"
    dbSQL = dbSQL & "  LEFT JOIN"
    dbSQL = dbSQL & "       (SELECT 企業CD"
    dbSQL = dbSQL & "             , 企業区分"
    dbSQL = dbSQL & "             , COUNT(店舗CD) 件数"
    dbSQL = dbSQL & "          FROM D_請求個別"
    dbSQL = dbSQL & "         WHERE 請求書発行区分 = 0"
    dbSQL = dbSQL & "         GROUP BY"
    dbSQL = dbSQL & "               企業CD"
    dbSQL = dbSQL & "             , 企業区分"
    dbSQL = dbSQL & "       ) TBL_店舗数"
    dbSQL = dbSQL & "    ON TBL_請求.企業CD   = TBL_店舗数.企業CD"
    dbSQL = dbSQL & "   AND TBL_請求.企業区分 = TBL_店舗数.企業区分"
    dbSQL = dbSQL & " WHERE TBL_請求.契約開始日          <= '" & pDemandYM & "/99'"
    dbSQL = dbSQL & "   AND LEFT(TBL_請求.契約終了日, 7) >= '" & pDemandYM & "'"
    dbSQL = dbSQL & "   AND LEFT(TBL_請求.停止日付, 7)   >  '" & pDemandYM & "'"
    dbSQL = dbSQL & "   AND (   TBL_請求.請求期間区分 = 0 "
    dbSQL = dbSQL & "        OR (    TBL_請求.請求期間区分 = 1"
    dbSQL = dbSQL & "            AND (   CASE TBL_請求.請求開始月 "
    dbSQL = dbSQL & "                    WHEN 1 THEN 7 WHEN 2 THEN 8 WHEN 3 THEN 9 WHEN 4 THEN 10 "
    dbSQL = dbSQL & "                    WHEN 5 THEN 11 WHEN 6 THEN 12 WHEN 7 THEN 1 WHEN 8 THEN 2 "
    dbSQL = dbSQL & "                    WHEN 9 THEN 3 WHEN 10 THEN 4 WHEN 11 THEN 5 WHEN 12 THEN 6 END = " & CInt(Right(pDemandYM, 2)) & " "
    dbSQL = dbSQL & "                 OR TBL_請求.請求開始月 = " & Right(pDemandYM, 2)
    dbSQL = dbSQL & "                )"
    dbSQL = dbSQL & "           )"
    dbSQL = dbSQL & "        OR (    TBL_請求.請求期間区分 = 2"
    dbSQL = dbSQL & "            AND TBL_請求.請求開始月  = " & Right(pDemandYM, 2)
    dbSQL = dbSQL & "           )"
    dbSQL = dbSQL & "       )"
    dbSQL = dbSQL & "   AND ISNULL(TBL_請求書履歴.前回締年月, '0000/00') < '" & pDemandYM & "'"
    
    '----------------------------------------------
    '　登録SQL実行
    '----------------------------------------------
    If Not (cAdoExecSql(dbSQL, False)) Then
        Call asPutDBErrLog("afInsertWorkTable_Kigyo", dbSQL)
        Exit Function
    End If
    
    
    '正常終了
    afInsertWorkTable_Kigyo = True
    Exit Function
Err_Proc:
    Call asPutErrLog("afInsertWorkTable_Kigyo")
End Function


Public Function afInsertWorkTable_Shiire(pDemandYM As String, pSkipKbn As Integer, pSkipKigyoCd As String) As Boolean
'************************************************************************
'*  関数名　　: afInsertWorkTable_Shiire() As Boolean
'*  版数　　　: 001
'*  機能概要　: 請求対象のワークデータを作成する(仕入先)
'*  引数　　　: pDemandYM : 請求年月
'*      　　　: pSkipKbn : スキップ区分 ０（何もしない）、１（特定仕入先の処理を飛ばす）、２（特定仕入先の処理のみ実施する）
'*      　　　: pSkipKigyoCd  : スキップ企業CD
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴　: 2009/05/08 Ver 001 初版  by 鈴木
'************************************************************************
    Dim xIdx As Integer
    Dim arrstrTemp() As String
    Dim strDayStart As String
    Dim strDayEnd As String
    
On Error GoTo Err_Proc
    
    afInsertWorkTable_Shiire = False
    
    '========== ログ出力 ==========
    Call asPutLog("afInsertWorkTable_Shiire", "仕入先請求対象ワークデータ作成処理開始")
    
    
    '----------------------------------------------
    '　請求処理対象の仕入先の関連企業の一覧を取得
    '----------------------------------------------
    dbSQL = ""
    dbSQL = dbSQL & "SELECT TBL_請求.企業CD"
    dbSQL = dbSQL & "     , M_仕入先.仕入先名称"
    dbSQL = dbSQL & "     , M_企業選択.企業CD"
    dbSQL = dbSQL & "     , M_企業仕入先.締日"
    dbSQL = dbSQL & "     , TBL_請求.請求期間区分"
    dbSQL = dbSQL & "     , TBL_請求.請求開始月"
    dbSQL = dbSQL & "  FROM (SELECT *"
    dbSQL = dbSQL & "          FROM D_請求"
    dbSQL = dbSQL & "         WHERE 企業区分 = 2"
    dbSQL = dbSQL & "           AND 契約開始日 IS NOT NULL"
    dbSQL = dbSQL & "           AND 上位企業CD = 0 "
    If pSkipKbn = 1 Then
        dbSQL = dbSQL & "           AND 企業CD NOT IN (" & pSkipKigyoCd & ") "
    ElseIf pSkipKbn = 2 Then
        dbSQL = dbSQL & "           AND 企業CD IN (" & pSkipKigyoCd & ") "
    End If
    dbSQL = dbSQL & "       ) TBL_請求"
    dbSQL = dbSQL & "  LEFT JOIN"
    dbSQL = dbSQL & "       (SELECT 企業CD"
    dbSQL = dbSQL & "             , 企業区分"
    dbSQL = dbSQL & "             , LEFT(MAX(締日),7) AS 前回締年月"
    dbSQL = dbSQL & "          FROM D_請求書履歴"
    dbSQL = dbSQL & "         GROUP BY"
    dbSQL = dbSQL & "               企業CD"
    dbSQL = dbSQL & "             , 企業区分"
    dbSQL = dbSQL & "       ) TBL_請求書履歴"
    dbSQL = dbSQL & "    ON TBL_請求.企業CD   = TBL_請求書履歴.企業CD"
    dbSQL = dbSQL & "   AND TBL_請求.企業区分 = TBL_請求書履歴.企業区分"
    dbSQL = dbSQL & " INNER JOIN"
    dbSQL = dbSQL & "       M_仕入先"
    dbSQL = dbSQL & "    ON TBL_請求.企業CD = M_仕入先.仕入先CD"
    dbSQL = dbSQL & "  LEFT JOIN"
    dbSQL = dbSQL & "       M_企業選択"
    dbSQL = dbSQL & "    ON TBL_請求.企業CD = M_企業選択.仕入先CD"
    dbSQL = dbSQL & "  LEFT JOIN"
    dbSQL = dbSQL & "       M_企業仕入先"
    dbSQL = dbSQL & "    ON M_企業選択.企業CD   = M_企業仕入先.企業CD"
    dbSQL = dbSQL & "   AND M_企業選択.仕入先CD = M_企業仕入先.仕入先CD"
    dbSQL = dbSQL & "  LEFT JOIN"
    dbSQL = dbSQL & "       (SELECT 企業CD"
    dbSQL = dbSQL & "             , 企業区分"
    dbSQL = dbSQL & "             , COUNT(店舗CD) 件数"
    dbSQL = dbSQL & "          FROM D_請求個別"
    dbSQL = dbSQL & "         WHERE 請求書発行区分 = 0"
    dbSQL = dbSQL & "         GROUP BY"
    dbSQL = dbSQL & "               企業CD"
    dbSQL = dbSQL & "             , 企業区分"
    dbSQL = dbSQL & "       ) TBL_店舗数"
    dbSQL = dbSQL & "    ON TBL_請求.企業CD   = TBL_店舗数.企業CD"
    dbSQL = dbSQL & "   AND TBL_請求.企業区分 = TBL_店舗数.企業区分"
    dbSQL = dbSQL & " WHERE TBL_請求.契約開始日 <= '" & pDemandYM & "/99'"
    dbSQL = dbSQL & "   AND LEFT(TBL_請求.契約終了日,7) >= '" & pDemandYM & "'"
    dbSQL = dbSQL & "   AND LEFT(TBL_請求.停止日付,7) > '" & pDemandYM & "'"
    dbSQL = dbSQL & "   AND (   TBL_請求.請求期間区分 = 0 "
    dbSQL = dbSQL & "        OR (    TBL_請求.請求期間区分 = 1"
    dbSQL = dbSQL & "            AND (   CASE TBL_請求.請求開始月 "
    dbSQL = dbSQL & "                    WHEN 1 THEN 7 WHEN 2 THEN 8 WHEN 3 THEN 9 WHEN 4 THEN 10 "
    dbSQL = dbSQL & "                    WHEN 5 THEN 11 WHEN 6 THEN 12 WHEN 7 THEN 1 WHEN 8 THEN 2 "
    dbSQL = dbSQL & "                    WHEN 9 THEN 3 WHEN 10 THEN 4 WHEN 11 THEN 5 WHEN 12 THEN 6 END = " & CInt(Right(pDemandYM, 2))
    dbSQL = dbSQL & "                 OR TBL_請求.請求開始月  = " & CInt(Right(pDemandYM, 2))
    dbSQL = dbSQL & "                )"
    dbSQL = dbSQL & "           )"
    dbSQL = dbSQL & "        OR (    TBL_請求.請求期間区分=2"
    dbSQL = dbSQL & "            AND TBL_請求.請求開始月  = " & Right(pDemandYM, 2)
    dbSQL = dbSQL & "           )"
    dbSQL = dbSQL & "       )"
    dbSQL = dbSQL & "   AND ISNULL(TBL_請求書履歴.前回締年月, '0000/00') < '" & pDemandYM & "'"
    dbSQL = dbSQL & "   AND M_企業仕入先.締日 Is Not Null"
    'SQL実行
    Select Case cDaoSel2Mem(dbSQL, arrstrTemp)
        Case SQL_DATA_NONE
            'データ無し
            afInsertWorkTable_Shiire = True
            Exit Function
        Case SQL_NG
            'エラー
            Call asPutDBErrLog("afInsertWorkTable_Shiire", dbSQL)
            Exit Function
    End Select
    
    
    '----------------------------------------------
    '　取得データごとにワーク挿入処理を実行
    '----------------------------------------------
    For xIdx = 0 To UBound(arrstrTemp, 2)
        
        '請求区間年月日のFrom、Toを取得
        Select Case CInt(arrstrTemp(4, xIdx))   '請求期間区分別処理
            Case 0
                Call csGetGetudoDate(pDemandYM, CInt(arrstrTemp(3, xIdx)), 1, strDayStart, strDayEnd)
            Case 1
                Select Case CInt(arrstrTemp(5, xIdx))   '請求開始月別処理
                    Case 1
                        If CInt(Right(pDemandYM, 2)) = 1 Then
                            Call csGetGetudoDate(CInt(Left(pDemandYM, 4) - 1) & "/08", CInt(arrstrTemp(3, xIdx)), 1, strDayStart, strDayEnd)
                        ElseIf CInt(Right(pDemandYM, 2)) = 7 Then
                            Call csGetGetudoDate(CInt(Left(pDemandYM, 4)) & "/02", CInt(arrstrTemp(3, xIdx)), 1, strDayStart, strDayEnd)
                        End If
                    Case 2
                        If CInt(Right(pDemandYM, 2)) = 2 Then
                            Call csGetGetudoDate(CInt(Left(pDemandYM, 4) - 1) & "/09", CInt(arrstrTemp(3, xIdx)), 1, strDayStart, strDayEnd)
                        ElseIf CInt(Right(pDemandYM, 2)) = 8 Then
                            Call csGetGetudoDate(CInt(Left(pDemandYM, 4)) & "/03", CInt(arrstrTemp(3, xIdx)), 1, strDayStart, strDayEnd)
                        End If
                    Case 3
                        If CInt(Right(pDemandYM, 2)) = 3 Then
                            Call csGetGetudoDate(CInt(Left(pDemandYM, 4) - 1) & "/10", CInt(arrstrTemp(3, xIdx)), 1, strDayStart, strDayEnd)
                        ElseIf CInt(Right(pDemandYM, 2)) = 9 Then
                            Call csGetGetudoDate(CInt(Left(pDemandYM, 4)) & "/04", CInt(arrstrTemp(3, xIdx)), 1, strDayStart, strDayEnd)
                        End If
                    Case 4
                        If CInt(Right(pDemandYM, 2)) = 4 Then
                            Call csGetGetudoDate(CInt(Left(pDemandYM, 4) - 1) & "/11", CInt(arrstrTemp(3, xIdx)), 1, strDayStart, strDayEnd)
                        ElseIf CInt(Right(pDemandYM, 2)) = 10 Then
                            Call csGetGetudoDate(CInt(Left(pDemandYM, 4)) & "/05", CInt(arrstrTemp(3, xIdx)), 1, strDayStart, strDayEnd)
                        End If
                    Case 5
                        If CInt(Right(pDemandYM, 2)) = 5 Then
                            Call csGetGetudoDate(CInt(Left(pDemandYM, 4) - 1) & "/12", CInt(arrstrTemp(3, xIdx)), 1, strDayStart, strDayEnd)
                        ElseIf CInt(Right(pDemandYM, 2)) = 11 Then
                            Call csGetGetudoDate(CInt(Left(pDemandYM, 4)) & "/06", CInt(arrstrTemp(3, xIdx)), 1, strDayStart, strDayEnd)
                        End If
                    Case 6
                        If CInt(Right(pDemandYM, 2)) = 6 Then
                            Call csGetGetudoDate(CInt(Left(pDemandYM, 4)) & "/01", CInt(arrstrTemp(3, xIdx)), 1, strDayStart, strDayEnd)
                        ElseIf CInt(Right(pDemandYM, 2)) = 12 Then
                            Call csGetGetudoDate(CInt(Left(pDemandYM, 4)) & "/07", CInt(arrstrTemp(3, xIdx)), 1, strDayStart, strDayEnd)
                        End If
                    Case 7
                        If CInt(Right(pDemandYM, 2)) = 7 Then
                            Call csGetGetudoDate(CInt(Left(pDemandYM, 4)) & "/02", CInt(arrstrTemp(3, xIdx)), 1, strDayStart, strDayEnd)
                        ElseIf CInt(Right(pDemandYM, 2)) = 1 Then
                            Call csGetGetudoDate(CInt(Left(pDemandYM, 4) - 1) & "/08", CInt(arrstrTemp(3, xIdx)), 1, strDayStart, strDayEnd)
                        End If
                    Case 8
                        If CInt(Right(pDemandYM, 2)) = 8 Then
                            Call csGetGetudoDate(CInt(Left(pDemandYM, 4)) & "/03", CInt(arrstrTemp(3, xIdx)), 1, strDayStart, strDayEnd)
                        ElseIf CInt(Right(pDemandYM, 2)) = 2 Then
                            Call csGetGetudoDate(CInt(Left(pDemandYM, 4) - 1) & "/09", CInt(arrstrTemp(3, xIdx)), 1, strDayStart, strDayEnd)
                        End If
                    Case 9
                        If CInt(Right(pDemandYM, 2)) = 9 Then
                            Call csGetGetudoDate(CInt(Left(pDemandYM, 4)) & "/04", CInt(arrstrTemp(3, xIdx)), 1, strDayStart, strDayEnd)
                        ElseIf CInt(Right(pDemandYM, 2)) = 3 Then
                            Call csGetGetudoDate(CInt(Left(pDemandYM, 4) - 1) & "/10", CInt(arrstrTemp(3, xIdx)), 1, strDayStart, strDayEnd)
                        End If
                    Case 10
                        If CInt(Right(pDemandYM, 2)) = 10 Then
                            Call csGetGetudoDate(CInt(Left(pDemandYM, 4)) & "/05", CInt(arrstrTemp(3, xIdx)), 1, strDayStart, strDayEnd)
                        ElseIf CInt(Right(pDemandYM, 2)) = 4 Then
                            Call csGetGetudoDate(CInt(Left(pDemandYM, 4) - 1) & "/11", CInt(arrstrTemp(3, xIdx)), 1, strDayStart, strDayEnd)
                        End If
                    Case 11
                        If CInt(Right(pDemandYM, 2)) = 11 Then
                            Call csGetGetudoDate(CInt(Left(pDemandYM, 4)) & "/06", CInt(arrstrTemp(3, xIdx)), 1, strDayStart, strDayEnd)
                        ElseIf CInt(Right(pDemandYM, 2)) = 5 Then
                            Call csGetGetudoDate(CInt(Left(pDemandYM, 4) - 1) & "/12", CInt(arrstrTemp(3, xIdx)), 1, strDayStart, strDayEnd)
                        End If
                    Case 12
                        If CInt(Right(pDemandYM, 2)) = 12 Then
                            Call csGetGetudoDate(CInt(Left(pDemandYM, 4)) & "/07", CInt(arrstrTemp(3, xIdx)), 1, strDayStart, strDayEnd)
                        ElseIf CInt(Right(pDemandYM, 2)) = 6 Then
                            Call csGetGetudoDate(CInt(Left(pDemandYM, 4) - 1) & "/01", CInt(arrstrTemp(3, xIdx)), 1, strDayStart, strDayEnd)
                        End If
                End Select
            Case 2
                Call csGetGetudoDate(CInt(Left(pDemandYM, 4) - 1) & "/" & Right(pDemandYM, 2), CInt(arrstrTemp(3, xIdx)), 1, strDayStart, strDayEnd)
        End Select

        'SQL文作成
        dbSQL = ""
        dbSQL = dbSQL & "INSERT INTO WD_請求処理 ("
        dbSQL = dbSQL & "       SESSIONID"
        dbSQL = dbSQL & "     , 作成日時"
        dbSQL = dbSQL & "     , 請求年月"
        dbSQL = dbSQL & "     , 請求対象年月日F"
        dbSQL = dbSQL & "     , 請求対象年月日T"
        dbSQL = dbSQL & "     , 企業区分"
        dbSQL = dbSQL & "     , 請求先企業CD"
        dbSQL = dbSQL & "     , 請求先企業名称"
        dbSQL = dbSQL & "     , 企業CD"
        dbSQL = dbSQL & "     , 企業名称"
        dbSQL = dbSQL & " ) VALUES ("
        dbSQL = dbSQL & "       '" & aptypeParam.strSessionId & "'"
        dbSQL = dbSQL & "     , '" & aptypeParam.strSakuseiDate & "'"
        dbSQL = dbSQL & "     , '" & pDemandYM & "'"
        dbSQL = dbSQL & "     , '" & strDayStart & "'"
        dbSQL = dbSQL & "     , '" & strDayEnd & "'"
        dbSQL = dbSQL & "     , 2"
        dbSQL = dbSQL & "     ,  " & arrstrTemp(0, xIdx)
        dbSQL = dbSQL & "     , '" & arrstrTemp(1, xIdx) & "'"
        dbSQL = dbSQL & "     ,  " & arrstrTemp(2, xIdx)
        dbSQL = dbSQL & "     ,  ''"
        dbSQL = dbSQL & ")"
        'SQL実行
        If Not (cAdoExecSql(dbSQL, False)) Then
            Call asPutDBErrLog("afInsertWorkTable_Shiire", dbSQL)
            Exit Function
        End If
        
    Next
    
    
    '----------------------------------------------
    '　関連企業データを元に、請求対象の仕入先データを作成
    '----------------------------------------------
    '企業別データを元に、仕入先別データを作成
    dbSQL = ""
    dbSQL = dbSQL & "INSERT INTO WD_請求処理 ("
    dbSQL = dbSQL & "       SESSIONID"
    dbSQL = dbSQL & "     , 作成日時"
    dbSQL = dbSQL & "     , 請求年月"
    dbSQL = dbSQL & "     , 請求対象年月日F"
    dbSQL = dbSQL & "     , 請求対象年月日T"
    dbSQL = dbSQL & "     , 企業区分"
    dbSQL = dbSQL & "     , 請求先企業CD"
    dbSQL = dbSQL & "     , 請求先企業名称"
    dbSQL = dbSQL & "     , 請求額"
    dbSQL = dbSQL & "     , 企業CD"
    dbSQL = dbSQL & "     , 企業名称"
    dbSQL = dbSQL & "     , 検品済金額"
    dbSQL = dbSQL & "     , 未検品金額"
    dbSQL = dbSQL & "     , 合計金額"
    dbSQL = dbSQL & "     , 売掛差額"
    dbSQL = dbSQL & "     , 買掛締ﾌﾗｸﾞ"
    dbSQL = dbSQL & "     , 処理ｽﾃｰﾀｽ"
    dbSQL = dbSQL & "     , 処理対象ﾌﾗｸﾞ"
    dbSQL = dbSQL & "     , 請求書番号"
    dbSQL = dbSQL & "     , 請求書発行"
    dbSQL = dbSQL & "     , 締区分"
    dbSQL = dbSQL & "     , 前月再集計ﾌﾗｸﾞ"
    dbSQL = dbSQL & "     , 商品数"
    dbSQL = dbSQL & "     , 前月商品数 ) "
    dbSQL = dbSQL & "SELECT WD_請求処理.SESSIONID"
    dbSQL = dbSQL & "     , WD_請求処理.作成日時"
    dbSQL = dbSQL & "     , WD_請求処理.請求年月"
    dbSQL = dbSQL & "     , ''"
    dbSQL = dbSQL & "     , ''"
    dbSQL = dbSQL & "     , WD_請求処理.企業区分"
    dbSQL = dbSQL & "     , WD_請求処理.請求先企業CD"
    dbSQL = dbSQL & "     , WD_請求処理.請求先企業名称"
    dbSQL = dbSQL & "     , 0"
    dbSQL = dbSQL & "     , 0"
    dbSQL = dbSQL & "     , ''"
    dbSQL = dbSQL & "     , 0"
    dbSQL = dbSQL & "     , 0"
    dbSQL = dbSQL & "     , 0"
    dbSQL = dbSQL & "     , 0"
    dbSQL = dbSQL & "     , 0"
    dbSQL = dbSQL & "     , 0"
    dbSQL = dbSQL & "     , 1"
    dbSQL = dbSQL & "     , ''"
    dbSQL = dbSQL & "     , 0"
    dbSQL = dbSQL & "     , 1"
    dbSQL = dbSQL & "     , 1"
    dbSQL = dbSQL & "     , WK_商品数.商品数"
    dbSQL = dbSQL & "     , WK_前月商品数.商品数"
    dbSQL = dbSQL & "  FROM WD_請求処理"
    dbSQL = dbSQL & "  LEFT JOIN"
    dbSQL = dbSQL & "       (SELECT WK_請求.請求先企業CD"
    dbSQL = dbSQL & "             , COUNT(M_FDB商品情報_商品基本他.業者CD) AS 商品数"
    dbSQL = dbSQL & "          FROM (SELECT DISTINCT"
    dbSQL = dbSQL & "                       請求先企業CD"
    dbSQL = dbSQL & "                     , 請求対象年月日F"
    dbSQL = dbSQL & "                     , 請求対象年月日T"
    dbSQL = dbSQL & "                  FROM WD_請求処理"
    dbSQL = dbSQL & "                 WHERE WD_請求処理.SESSIONID = '" & aptypeParam.strSessionId & "'"
    dbSQL = dbSQL & "                   AND WD_請求処理.作成日時  = '" & aptypeParam.strSakuseiDate & "'"
    dbSQL = dbSQL & "               ) WK_請求"
    dbSQL = dbSQL & "          LEFT JOIN"
    dbSQL = dbSQL & "               M_FDB商品情報_商品基本他"
    dbSQL = dbSQL & "            ON WK_請求.請求先企業CD = M_FDB商品情報_商品基本他.業者CD"
    dbSQL = dbSQL & "          LEFT JOIN"
    dbSQL = dbSQL & "               M_FDBASPIT使用期間"
    dbSQL = dbSQL & "            ON M_FDB商品情報_商品基本他.業者CD = M_FDBASPIT使用期間.業者CD"
    dbSQL = dbSQL & "           AND M_FDB商品情報_商品基本他.メーカーコード = M_FDBASPIT使用期間.メーカーコード"
    dbSQL = dbSQL & "           AND M_FDB商品情報_商品基本他.メーカープライベートコード = M_FDBASPIT使用期間.メーカープライベートコード"
    dbSQL = dbSQL & "           AND M_FDB商品情報_商品基本他.共通商品コード = M_FDBASPIT使用期間.共通商品コード"
    dbSQL = dbSQL & "         WHERE ISNULL(M_FDBASPIT使用期間.ASPIT使用開始日, '0000/00/00') <= WK_請求.請求対象年月日F"
    dbSQL = dbSQL & "           AND ISNULL(M_FDBASPIT使用期間.ASPIT使用終了日, '9999/99/99') >= WK_請求.請求対象年月日T"
    dbSQL = dbSQL & "         GROUP BY"
    dbSQL = dbSQL & "               WK_請求.請求先企業CD"
    dbSQL = dbSQL & "       ) WK_商品数"
    dbSQL = dbSQL & "    ON WD_請求処理.請求先企業CD = WK_商品数.請求先企業CD"
    dbSQL = dbSQL & "  LEFT JOIN"
    dbSQL = dbSQL & "       (SELECT WK_請求.請求先企業CD"
    dbSQL = dbSQL & "             , COUNT(M_FDB商品情報_商品基本他.業者CD) AS 商品数"
    dbSQL = dbSQL & "          FROM (SELECT DISTINCT"
    dbSQL = dbSQL & "                       請求先企業CD"
    dbSQL = dbSQL & "                     , Convert(Char,DATEADD(""M"",-1,請求対象年月日F),111) AS 請求対象年月日F"
    dbSQL = dbSQL & "                     , Convert(Char,DATEADD(""M"",-1,請求対象年月日T),111) AS 請求対象年月日T"
    dbSQL = dbSQL & "                  FROM WD_請求処理"
    dbSQL = dbSQL & "                 WHERE WD_請求処理.SESSIONID = '" & aptypeParam.strSessionId & "'"
    dbSQL = dbSQL & "                   AND WD_請求処理.作成日時  = '" & aptypeParam.strSakuseiDate & "'"
    dbSQL = dbSQL & "               ) WK_請求"
    dbSQL = dbSQL & "          LEFT JOIN"
    dbSQL = dbSQL & "               M_FDB商品情報_商品基本他"
    dbSQL = dbSQL & "            ON WK_請求.請求先企業CD = M_FDB商品情報_商品基本他.業者CD"
    dbSQL = dbSQL & "          LEFT JOIN"
    dbSQL = dbSQL & "               M_FDBASPIT使用期間"
    dbSQL = dbSQL & "            ON M_FDB商品情報_商品基本他.業者CD = M_FDBASPIT使用期間.業者CD"
    dbSQL = dbSQL & "           AND M_FDB商品情報_商品基本他.メーカーコード = M_FDBASPIT使用期間.メーカーコード"
    dbSQL = dbSQL & "           AND M_FDB商品情報_商品基本他.メーカープライベートコード = M_FDBASPIT使用期間.メーカープライベートコード"
    dbSQL = dbSQL & "           AND M_FDB商品情報_商品基本他.共通商品コード = M_FDBASPIT使用期間.共通商品コード"
    dbSQL = dbSQL & "         WHERE ISNULL(M_FDBASPIT使用期間.ASPIT使用開始日, '0000/00/00') <= WK_請求.請求対象年月日F"
    dbSQL = dbSQL & "           AND ISNULL(M_FDBASPIT使用期間.ASPIT使用終了日, '9999/99/99') >= WK_請求.請求対象年月日T"
    dbSQL = dbSQL & "         GROUP BY"
    dbSQL = dbSQL & "               WK_請求.請求先企業CD"
    dbSQL = dbSQL & "       ) WK_前月商品数"
    dbSQL = dbSQL & "    ON WD_請求処理.請求先企業CD = WK_前月商品数.請求先企業CD"
    dbSQL = dbSQL & " WHERE WD_請求処理.SESSIONID = '" & aptypeParam.strSessionId & "'"
    dbSQL = dbSQL & "   AND WD_請求処理.作成日時  = '" & aptypeParam.strSakuseiDate & "'"
    dbSQL = dbSQL & " GROUP BY"
    dbSQL = dbSQL & "       WD_請求処理.SESSIONID"
    dbSQL = dbSQL & "     , WD_請求処理.作成日時"
    dbSQL = dbSQL & "     , WD_請求処理.企業区分"
    dbSQL = dbSQL & "     , WD_請求処理.請求先企業CD"
    dbSQL = dbSQL & "     , WD_請求処理.請求先企業名称"
    dbSQL = dbSQL & "     , WD_請求処理.請求年月"
    dbSQL = dbSQL & "     , WK_商品数.商品数"
    dbSQL = dbSQL & "     , WK_前月商品数.商品数"
    'SQL実行
    If Not (cAdoExecSql(dbSQL, False)) Then
        Call asPutDBErrLog("afInsertWorkTable_Shiire", dbSQL)
        Exit Function
    End If
    
    
    '----------------------------------------------
    '　関連企業データを削除
    '----------------------------------------------
    'SQL作成
    dbSQL = ""
    dbSQL = dbSQL & "DELETE "
    dbSQL = dbSQL & "  FROM WD_請求処理"
    dbSQL = dbSQL & " WHERE SESSIONID = '" & aptypeParam.strSessionId & "'"
    dbSQL = dbSQL & "   AND 作成日時  = '" & aptypeParam.strSakuseiDate & "'"
    dbSQL = dbSQL & "   AND 企業CD    <> 0"
    'SQL実行
    If Not (cAdoExecSql(dbSQL, False)) Then
        Call asPutDBErrLog("afInsertWorkTable_Shiire", dbSQL)
        Exit Function
    End If
    
    
    '正常終了
    afInsertWorkTable_Shiire = True
    Exit Function
Err_Proc:
    Call asPutErrLog("afInsertWorkTable_Shiire")
End Function


Public Function afInsertWorkTable_Maker(pDemandYM As String, pSkipKbn As Integer, pSkipKigyoCd As String) As Boolean
'************************************************************************
'*  関数名　　: afInsertWorkTable_Maker() As Boolean
'*  版数　　　: 001
'*  機能概要　: 請求対象のワークデータを作成する(メーカー)
'*  引数　　　: pDemandYM : 請求年月
'*      　　　: pSkipKbn : スキップ区分 ０（何もしない）、１（特定メーカーの処理を飛ばす）、２（特定メーカーの処理のみ実施する）
'*      　　　: pSkipKigyoCd  : スキップ企業CD
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴　: 2009/05/08 Ver 001 初版  by 鈴木
'************************************************************************
    Dim xPrevYM As String
    
On Error GoTo Err_Proc
    
    afInsertWorkTable_Maker = False
    
    '========== ログ出力 ==========
    Call asPutLog("afInsertWorkTable_Maker", "メーカー請求対象ワークデータ作成処理開始")
    
    '請求年月の先月を求める
    xPrevYM = Format(DateAdd("m", -1, CDate(pDemandYM & "/01")), "yyyy/mm")
    
    '----------------------------------------------
    '　登録SQL作成
    '----------------------------------------------
    dbSQL = ""
    dbSQL = dbSQL & "INSERT INTO WD_請求処理"
    dbSQL = dbSQL & "     ( SESSIONID"
    dbSQL = dbSQL & "     , 作成日時"
    dbSQL = dbSQL & "     , 請求年月"
    dbSQL = dbSQL & "     , 請求対象年月日F"
    dbSQL = dbSQL & "     , 請求対象年月日T"
    dbSQL = dbSQL & "     , 企業区分"
    dbSQL = dbSQL & "     , 請求先企業CD"
    dbSQL = dbSQL & "     , 請求先企業名称"
    dbSQL = dbSQL & "     , 商品数"
    dbSQL = dbSQL & "     , 前月商品数"
    dbSQL = dbSQL & "     , 請求額"
    dbSQL = dbSQL & "     , 処理ｽﾃｰﾀｽ"
    dbSQL = dbSQL & "     , 処理対象ﾌﾗｸﾞ"
    dbSQL = dbSQL & "     , 請求書番号"
    dbSQL = dbSQL & "     , 請求書発行"
    dbSQL = dbSQL & "     , 締区分 ) "
    dbSQL = dbSQL & "SELECT '" & aptypeParam.strSessionId & "'"
    dbSQL = dbSQL & "     , '" & aptypeParam.strSakuseiDate & "'"
    dbSQL = dbSQL & "     , '" & pDemandYM & "'"
    dbSQL = dbSQL & "     , TBL_商品数.請求対象年月日F"
    dbSQL = dbSQL & "     , TBL_商品数.請求対象年月日T"
    dbSQL = dbSQL & "     , 6"
    dbSQL = dbSQL & "     , TBL_請求.企業CD"
    dbSQL = dbSQL & "     , M_ﾒｰｶｰ.ﾒｰｶｰ名称"
    dbSQL = dbSQL & "     , TBL_商品数.商品数"
    dbSQL = dbSQL & "     , TBL_前月商品数.商品数"
    dbSQL = dbSQL & "     , 0"
    dbSQL = dbSQL & "     , 0"
    dbSQL = dbSQL & "     , 1"
    dbSQL = dbSQL & "     , ''"
    dbSQL = dbSQL & "     , 0"
    dbSQL = dbSQL & "     , 1"
    dbSQL = dbSQL & "  FROM (SELECT *"
    dbSQL = dbSQL & "          FROM D_請求"
    dbSQL = dbSQL & "         WHERE 企業区分 = 6"
    dbSQL = dbSQL & "           AND 契約開始日 Is Not Null"
    dbSQL = dbSQL & "           AND 上位企業CD = 0 "
    If pSkipKbn = 1 Then
        dbSQL = dbSQL & "           AND 企業CD NOT IN (" & pSkipKigyoCd & ") "
    ElseIf pSkipKbn = 2 Then
        dbSQL = dbSQL & "           AND 企業CD IN (" & pSkipKigyoCd & ") "
    End If
    dbSQL = dbSQL & "       ) TBL_請求"
    dbSQL = dbSQL & "  LEFT JOIN"
    dbSQL = dbSQL & "       (SELECT 企業CD"
    dbSQL = dbSQL & "             , 企業区分"
    dbSQL = dbSQL & "             , LEFT(MAX(締日),7) AS 前回締年月"
    dbSQL = dbSQL & "          FROM D_請求書履歴"
    dbSQL = dbSQL & "         GROUP BY"
    dbSQL = dbSQL & "               企業CD"
    dbSQL = dbSQL & "             , 企業区分"
    dbSQL = dbSQL & "       ) TBL_請求書履歴"
    dbSQL = dbSQL & "    ON TBL_請求.企業CD   = TBL_請求書履歴.企業CD"
    dbSQL = dbSQL & "   AND TBL_請求.企業区分 = TBL_請求書履歴.企業区分"
    dbSQL = dbSQL & " INNER JOIN"
    dbSQL = dbSQL & "       M_ﾒｰｶｰ"
    dbSQL = dbSQL & "    ON TBL_請求.企業CD = M_ﾒｰｶｰ.ASPITﾒｰｶｰCD"
    dbSQL = dbSQL & "  LEFT JOIN"
    dbSQL = dbSQL & "       (SELECT TBL_請求.企業CD"
    dbSQL = dbSQL & "             , TBL_請求.請求対象年月日F"
    dbSQL = dbSQL & "             , TBL_請求.請求対象年月日T"
    dbSQL = dbSQL & "             , COUNT(TBL_ﾒｰｶｰ登録商品.ASPITﾒｰｶｰCD) AS 商品数"
    dbSQL = dbSQL & "          FROM (SELECT D_請求.*"
    dbSQL = dbSQL & "                     , CASE D_請求.請求期間区分 "
    dbSQL = dbSQL & "                       WHEN 0 THEN '" & pDemandYM & "/01'"
    dbSQL = dbSQL & "                       WHEN 1 THEN (CASE D_請求.請求開始月 "
    dbSQL = dbSQL & "                                    WHEN 1  THEN (CASE " & CInt(Right(pDemandYM, 2)) & " WHEN 1  THEN '" & CInt(Left(pDemandYM, 4) - 1) & "/08/01' WHEN 7  THEN '" & CInt(Left(pDemandYM, 4)) & "/02/01' END)"
    dbSQL = dbSQL & "                                    WHEN 2  THEN (CASE " & CInt(Right(pDemandYM, 2)) & " WHEN 2  THEN '" & CInt(Left(pDemandYM, 4) - 1) & "/09/01' WHEN 8  THEN '" & CInt(Left(pDemandYM, 4)) & "/03/01' END)"
    dbSQL = dbSQL & "                                    WHEN 3  THEN (CASE " & CInt(Right(pDemandYM, 2)) & " WHEN 3  THEN '" & CInt(Left(pDemandYM, 4) - 1) & "/10/01' WHEN 9  THEN '" & CInt(Left(pDemandYM, 4)) & "/04/01' END)"
    dbSQL = dbSQL & "                                    WHEN 4  THEN (CASE " & CInt(Right(pDemandYM, 2)) & " WHEN 4  THEN '" & CInt(Left(pDemandYM, 4) - 1) & "/11/01' WHEN 10 THEN '" & CInt(Left(pDemandYM, 4)) & "/05/01' END)"
    dbSQL = dbSQL & "                                    WHEN 5  THEN (CASE " & CInt(Right(pDemandYM, 2)) & " WHEN 5  THEN '" & CInt(Left(pDemandYM, 4) - 1) & "/12/01' WHEN 11 THEN '" & CInt(Left(pDemandYM, 4)) & "/06/01' END)"
    dbSQL = dbSQL & "                                    WHEN 6  THEN (CASE " & CInt(Right(pDemandYM, 2)) & " WHEN 6  THEN '" & CInt(Left(pDemandYM, 4)) & "/01/01' WHEN 12 THEN '" & CInt(Left(pDemandYM, 4)) & "/07/01' END)"
    dbSQL = dbSQL & "                                    WHEN 7  THEN (CASE " & CInt(Right(pDemandYM, 2)) & " WHEN 7  THEN '" & CInt(Left(pDemandYM, 4)) & "/02/01' WHEN 1  THEN '" & CInt(Left(pDemandYM, 4) - 1) & "/08/01' END)"
    dbSQL = dbSQL & "                                    WHEN 8  THEN (CASE " & CInt(Right(pDemandYM, 2)) & " WHEN 8  THEN '" & CInt(Left(pDemandYM, 4)) & "/03/01' WHEN 2  THEN '" & CInt(Left(pDemandYM, 4) - 1) & "/09/01' END)"
    dbSQL = dbSQL & "                                    WHEN 9  THEN (CASE " & CInt(Right(pDemandYM, 2)) & " WHEN 9  THEN '" & CInt(Left(pDemandYM, 4)) & "/04/01' WHEN 3  THEN '" & CInt(Left(pDemandYM, 4) - 1) & "/10/01' END)"
    dbSQL = dbSQL & "                                    WHEN 10 THEN (CASE " & CInt(Right(pDemandYM, 2)) & " WHEN 10 THEN '" & CInt(Left(pDemandYM, 4)) & "/05/01' WHEN 4  THEN '" & CInt(Left(pDemandYM, 4) - 1) & "/11/01' END)"
    dbSQL = dbSQL & "                                    WHEN 11 THEN (CASE " & CInt(Right(pDemandYM, 2)) & " WHEN 11 THEN '" & CInt(Left(pDemandYM, 4)) & "/06/01' WHEN 5  THEN '" & CInt(Left(pDemandYM, 4) - 1) & "/12/01' END)"
    dbSQL = dbSQL & "                                    WHEN 12 THEN (CASE " & CInt(Right(pDemandYM, 2)) & " WHEN 12 THEN '" & CInt(Left(pDemandYM, 4)) & "/07/01' WHEN 6  THEN '" & CInt(Left(pDemandYM, 4) - 1) & "/01/01' END) "
    dbSQL = dbSQL & "                             END) "
    dbSQL = dbSQL & "                        END  AS 請求対象年月日F"
    dbSQL = dbSQL & "                     , '" & Format(DateAdd("d", -1, DateAdd("m", 1, CDate(pDemandYM & "/01"))), "yyyy/mm/dd") & "' AS 請求対象年月日T"
    dbSQL = dbSQL & "                  FROM D_請求"
    dbSQL = dbSQL & "                 WHERE 企業区分 = 6"
    dbSQL = dbSQL & "                   AND 契約開始日 Is Not Null"
    dbSQL = dbSQL & "                   AND 上位企業CD = 0 "
    dbSQL = dbSQL & "               ) TBL_請求"
    dbSQL = dbSQL & "          LEFT JOIN"
    dbSQL = dbSQL & "               (SELECT DISTINCT"
    dbSQL = dbSQL & "                       ASPITﾒｰｶｰCD"
    dbSQL = dbSQL & "                     , メーカーコード"
    dbSQL = dbSQL & "                     , メーカープライベートコード"
    dbSQL = dbSQL & "                     , 共通商品コード"
    dbSQL = dbSQL & "                  FROM VM_FDBﾒｰｶｰ登録商品"
    dbSQL = dbSQL & "               ) TBL_ﾒｰｶｰ登録商品"
    dbSQL = dbSQL & "            ON TBL_請求.企業CD = TBL_ﾒｰｶｰ登録商品.ASPITﾒｰｶｰCD"
    dbSQL = dbSQL & "          LEFT JOIN"
    dbSQL = dbSQL & "               M_FDBASPIT使用期間"
    dbSQL = dbSQL & "            ON M_FDBASPIT使用期間.業者CD = 0"
    dbSQL = dbSQL & "           AND TBL_ﾒｰｶｰ登録商品.メーカーコード = M_FDBASPIT使用期間.メーカーコード"
    dbSQL = dbSQL & "           AND TBL_ﾒｰｶｰ登録商品.メーカープライベートコード = M_FDBASPIT使用期間.メーカープライベートコード"
    dbSQL = dbSQL & "           AND TBL_ﾒｰｶｰ登録商品.共通商品コード = M_FDBASPIT使用期間.共通商品コード"
    dbSQL = dbSQL & "         WHERE ISNULL(M_FDBASPIT使用期間.ASPIT使用開始日, '0000/00/00') <= TBL_請求.請求対象年月日F"
    dbSQL = dbSQL & "           AND ISNULL(M_FDBASPIT使用期間.ASPIT使用終了日, '9999/99/99') >= TBL_請求.請求対象年月日T"
    dbSQL = dbSQL & "           AND TBL_ﾒｰｶｰ登録商品.ASPITﾒｰｶｰCD IS NOT NULL"
    dbSQL = dbSQL & "         GROUP BY"
    dbSQL = dbSQL & "               TBL_請求.企業CD"
    dbSQL = dbSQL & "             , TBL_請求.請求対象年月日F"
    dbSQL = dbSQL & "             , TBL_請求.請求対象年月日T"
    dbSQL = dbSQL & "       ) TBL_商品数"
    dbSQL = dbSQL & "    ON TBL_請求.企業CD = TBL_商品数.企業CD"
    dbSQL = dbSQL & "  LEFT JOIN"
    dbSQL = dbSQL & "       (SELECT TBL_請求.企業CD"
    dbSQL = dbSQL & "             , TBL_請求.請求対象年月日F"
    dbSQL = dbSQL & "             , TBL_請求.請求対象年月日T"
    dbSQL = dbSQL & "             , COUNT(TBL_ﾒｰｶｰ登録商品.ASPITﾒｰｶｰCD) AS 商品数"
    dbSQL = dbSQL & "          FROM (SELECT D_請求.*"
    dbSQL = dbSQL & "                     , CASE D_請求.請求期間区分 "
    dbSQL = dbSQL & "                       WHEN 0 THEN '" & xPrevYM & "/01'"
    dbSQL = dbSQL & "                       WHEN 1 THEN (CASE D_請求.請求開始月 "
    dbSQL = dbSQL & "                                    WHEN 1  THEN (CASE " & CInt(Right(xPrevYM, 2)) & " WHEN 1  THEN '" & CInt(Left(xPrevYM, 4) - 1) & "/08/01' WHEN 7  THEN '" & CInt(Left(xPrevYM, 4)) & "/02/01' END)"
    dbSQL = dbSQL & "                                    WHEN 2  THEN (CASE " & CInt(Right(xPrevYM, 2)) & " WHEN 2  THEN '" & CInt(Left(xPrevYM, 4) - 1) & "/09/01' WHEN 8  THEN '" & CInt(Left(xPrevYM, 4)) & "/03/01' END)"
    dbSQL = dbSQL & "                                    WHEN 3  THEN (CASE " & CInt(Right(xPrevYM, 2)) & " WHEN 3  THEN '" & CInt(Left(xPrevYM, 4) - 1) & "/10/01' WHEN 9  THEN '" & CInt(Left(xPrevYM, 4)) & "/04/01' END)"
    dbSQL = dbSQL & "                                    WHEN 4  THEN (CASE " & CInt(Right(xPrevYM, 2)) & " WHEN 4  THEN '" & CInt(Left(xPrevYM, 4) - 1) & "/11/01' WHEN 10 THEN '" & CInt(Left(xPrevYM, 4)) & "/05/01' END)"
    dbSQL = dbSQL & "                                    WHEN 5  THEN (CASE " & CInt(Right(xPrevYM, 2)) & " WHEN 5  THEN '" & CInt(Left(xPrevYM, 4) - 1) & "/12/01' WHEN 11 THEN '" & CInt(Left(xPrevYM, 4)) & "/06/01' END)"
    dbSQL = dbSQL & "                                    WHEN 6  THEN (CASE " & CInt(Right(xPrevYM, 2)) & " WHEN 6  THEN '" & CInt(Left(xPrevYM, 4)) & "/01/01' WHEN 12 THEN '" & CInt(Left(xPrevYM, 4)) & "/07/01' END)"
    dbSQL = dbSQL & "                                    WHEN 7  THEN (CASE " & CInt(Right(xPrevYM, 2)) & " WHEN 7  THEN '" & CInt(Left(xPrevYM, 4)) & "/02/01' WHEN 1  THEN '" & CInt(Left(xPrevYM, 4) - 1) & "/08/01' END)"
    dbSQL = dbSQL & "                                    WHEN 8  THEN (CASE " & CInt(Right(xPrevYM, 2)) & " WHEN 8  THEN '" & CInt(Left(xPrevYM, 4)) & "/03/01' WHEN 2  THEN '" & CInt(Left(xPrevYM, 4) - 1) & "/09/01' END)"
    dbSQL = dbSQL & "                                    WHEN 9  THEN (CASE " & CInt(Right(xPrevYM, 2)) & " WHEN 9  THEN '" & CInt(Left(xPrevYM, 4)) & "/04/01' WHEN 3  THEN '" & CInt(Left(xPrevYM, 4) - 1) & "/10/01' END)"
    dbSQL = dbSQL & "                                    WHEN 10 THEN (CASE " & CInt(Right(xPrevYM, 2)) & " WHEN 10 THEN '" & CInt(Left(xPrevYM, 4)) & "/05/01' WHEN 4  THEN '" & CInt(Left(xPrevYM, 4) - 1) & "/11/01' END)"
    dbSQL = dbSQL & "                                    WHEN 11 THEN (CASE " & CInt(Right(xPrevYM, 2)) & " WHEN 11 THEN '" & CInt(Left(xPrevYM, 4)) & "/06/01' WHEN 5  THEN '" & CInt(Left(xPrevYM, 4) - 1) & "/12/01' END)"
    dbSQL = dbSQL & "                                    WHEN 12 THEN (CASE " & CInt(Right(xPrevYM, 2)) & " WHEN 12 THEN '" & CInt(Left(xPrevYM, 4)) & "/07/01' WHEN 6  THEN '" & CInt(Left(xPrevYM, 4) - 1) & "/01/01' END) "
    dbSQL = dbSQL & "                             END) "
    dbSQL = dbSQL & "                        END  AS 請求対象年月日F"
    dbSQL = dbSQL & "                     , '" & Format(DateAdd("d", -1, DateAdd("m", 1, CDate(xPrevYM & "/01"))), "yyyy/mm/dd") & "' AS 請求対象年月日T"
    dbSQL = dbSQL & "                  FROM D_請求"
    dbSQL = dbSQL & "                 WHERE 企業区分 = 6"
    dbSQL = dbSQL & "                   AND 契約開始日 Is Not Null"
    dbSQL = dbSQL & "                   AND 上位企業CD = 0 "
    dbSQL = dbSQL & "               ) TBL_請求"
    dbSQL = dbSQL & "          LEFT JOIN"
    dbSQL = dbSQL & "               (SELECT DISTINCT"
    dbSQL = dbSQL & "                       ASPITﾒｰｶｰCD"
    dbSQL = dbSQL & "                     , メーカーコード"
    dbSQL = dbSQL & "                     , メーカープライベートコード"
    dbSQL = dbSQL & "                     , 共通商品コード"
    dbSQL = dbSQL & "                  FROM VM_FDBﾒｰｶｰ登録商品"
    dbSQL = dbSQL & "               ) TBL_ﾒｰｶｰ登録商品"
    dbSQL = dbSQL & "            ON TBL_請求.企業CD = TBL_ﾒｰｶｰ登録商品.ASPITﾒｰｶｰCD"
    dbSQL = dbSQL & "          LEFT JOIN"
    dbSQL = dbSQL & "               M_FDBASPIT使用期間"
    dbSQL = dbSQL & "            ON M_FDBASPIT使用期間.業者CD = 0"
    dbSQL = dbSQL & "           AND TBL_ﾒｰｶｰ登録商品.メーカーコード = M_FDBASPIT使用期間.メーカーコード"
    dbSQL = dbSQL & "           AND TBL_ﾒｰｶｰ登録商品.メーカープライベートコード = M_FDBASPIT使用期間.メーカープライベートコード"
    dbSQL = dbSQL & "           AND TBL_ﾒｰｶｰ登録商品.共通商品コード = M_FDBASPIT使用期間.共通商品コード"
    dbSQL = dbSQL & "         WHERE ISNULL(M_FDBASPIT使用期間.ASPIT使用開始日, '0000/00/00') <= TBL_請求.請求対象年月日F"
    dbSQL = dbSQL & "           AND ISNULL(M_FDBASPIT使用期間.ASPIT使用終了日, '9999/99/99') >= TBL_請求.請求対象年月日T"
    dbSQL = dbSQL & "           AND TBL_ﾒｰｶｰ登録商品.ASPITﾒｰｶｰCD IS NOT NULL"
    dbSQL = dbSQL & "         GROUP BY"
    dbSQL = dbSQL & "               TBL_請求.企業CD"
    dbSQL = dbSQL & "             , TBL_請求.請求対象年月日F"
    dbSQL = dbSQL & "             , TBL_請求.請求対象年月日T"
    dbSQL = dbSQL & "       ) TBL_前月商品数"
    dbSQL = dbSQL & "    ON TBL_請求.企業CD = TBL_前月商品数.企業CD"
    dbSQL = dbSQL & " WHERE TBL_請求.契約開始日          <= '" & pDemandYM & "/99'"
    dbSQL = dbSQL & "   AND LEFT(TBL_請求.契約終了日, 7) >= '" & pDemandYM & "'"
    dbSQL = dbSQL & "   AND LEFT(TBL_請求.停止日付, 7)   >  '" & pDemandYM & "'"
    dbSQL = dbSQL & "   AND (   TBL_請求.請求期間区分 = 0 "
    dbSQL = dbSQL & "        OR (    TBL_請求.請求期間区分 = 1"
    dbSQL = dbSQL & "            AND (   CASE TBL_請求.請求開始月 "
    dbSQL = dbSQL & "                    WHEN 1 THEN 7 WHEN 2 THEN 8 WHEN 3 THEN 9 WHEN 4 THEN 10 "
    dbSQL = dbSQL & "                    WHEN 5 THEN 11 WHEN 6 THEN 12 WHEN 7 THEN 1 WHEN 8 THEN 2 "
    dbSQL = dbSQL & "                    WHEN 9 THEN 3 WHEN 10 THEN 4 WHEN 11 THEN 5 WHEN 12 THEN 6 END = " & CInt(Right(pDemandYM, 2)) & " "
    dbSQL = dbSQL & "                 OR TBL_請求.請求開始月 = " & Right(pDemandYM, 2)
    dbSQL = dbSQL & "                )"
    dbSQL = dbSQL & "           )"
    dbSQL = dbSQL & "        OR (    TBL_請求.請求期間区分 = 2"
    dbSQL = dbSQL & "            AND TBL_請求.請求開始月  = " & Right(pDemandYM, 2)
    dbSQL = dbSQL & "           )"
    dbSQL = dbSQL & "       )"
    dbSQL = dbSQL & "   AND ISNULL(TBL_請求書履歴.前回締年月, '0000/00') < '" & pDemandYM & "'"
    
    '----------------------------------------------
    '　SQL実行
    '----------------------------------------------
    If Not (cAdoExecSql(dbSQL, False)) Then
        Call asPutDBErrLog("afInsertWorkTable_Maker", dbSQL)
        Exit Function
    End If
    
    
    '正常終了
    afInsertWorkTable_Maker = True
    Exit Function
Err_Proc:
    Call asPutErrLog("afInsertWorkTable_Maker")
End Function


Public Function afSelectSeikyuWkData(vtypeArgment As G_TYPE_ARGUMENT, ByRef rintWkDataCnd As Integer, ByRef rarrWkDataTbl() As String) As Boolean
'************************************************************************
'*  関数名　　: afSelectSeikyuWkData() As Boolean
'*  版数　　　: 001
'*  機能概要　: 請求対象のワークデータを取得する
'*  引数　　　: vtypeArgment  : 請求処理引数
'*      　　　: rintWkDataCnd : ワークデータ件数
'*      　　　: rarrWkDataTbl : ワークデータ一覧(OUT)
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴　: 2009/11/27 Ver 001 初版  by 鈴木
'************************************************************************
    
On Error GoTo Err_Proc
    
    afSelectSeikyuWkData = False
    
    '========== ログ出力 ==========
    Call asPutLog("afSelectSeikyuWkData", "請求対象ワークデータ取得処理開始")
    
    
    '----------------------------------------------
    '　取得SQL作成
    '----------------------------------------------
    dbSQL = ""
    dbSQL = dbSQL & "SELECT WORK.請求先企業CD "
    dbSQL = dbSQL & "     , WORK.企業区分 "
    dbSQL = dbSQL & "     , WORK.請求年月 "
    dbSQL = dbSQL & "     , WORK.店舗CD "
    dbSQL = dbSQL & "     , WORK.締区分 "
    dbSQL = dbSQL & "     , WORK.商品数 "
    dbSQL = dbSQL & "     , WORK.前月商品数 "
    dbSQL = dbSQL & "  FROM (SELECT WD_請求処理.請求先企業CD "
    dbSQL = dbSQL & "             , WD_請求処理.企業区分 "
    dbSQL = dbSQL & "             , WD_請求処理.請求年月 "
    dbSQL = dbSQL & "             , WK_請求書発行単位.店舗CD "
    dbSQL = dbSQL & "             , WD_請求処理.締区分 "
    dbSQL = dbSQL & "             , WD_請求処理.商品数 "
    dbSQL = dbSQL & "             , WD_請求処理.前月商品数 "
    dbSQL = dbSQL & "          FROM WD_請求処理 "
    dbSQL = dbSQL & "          LEFT JOIN "
    dbSQL = dbSQL & "               (SELECT 企業CD "
    dbSQL = dbSQL & "                     , 企業区分 "
    dbSQL = dbSQL & "                     , 0 店舗CD "
    dbSQL = dbSQL & "                  FROM D_請求 "
    dbSQL = dbSQL & "                 UNION "
    dbSQL = dbSQL & "                SELECT 企業CD "
    dbSQL = dbSQL & "                     , 企業区分 "
    dbSQL = dbSQL & "                     , 店舗CD "
    dbSQL = dbSQL & "                  FROM D_請求個別 "
    dbSQL = dbSQL & "                 WHERE 請求書発行区分 = 1 "
    dbSQL = dbSQL & "               ) WK_請求書発行単位 "
    dbSQL = dbSQL & "            ON WD_請求処理.企業区分     = WK_請求書発行単位.企業区分 "
    dbSQL = dbSQL & "           AND WD_請求処理.請求先企業CD = WK_請求書発行単位.企業CD "
    dbSQL = dbSQL & "         WHERE SESSIONID    = '" & vtypeArgment.strSessionId & "' "
    dbSQL = dbSQL & "           AND 作成日時     = '" & vtypeArgment.strSakuseiDate & "' "
    dbSQL = dbSQL & "           AND 処理対象ﾌﾗｸﾞ = 1 "
    dbSQL = dbSQL & "           AND 処理ｽﾃｰﾀｽ    = 0 "
    dbSQL = dbSQL & "           AND WD_請求処理.請求書番号 = '' "
    dbSQL = dbSQL & "         UNION "
    dbSQL = dbSQL & "        SELECT WD_請求処理.請求先企業CD "
    dbSQL = dbSQL & "             , WD_請求処理.企業区分 "
    dbSQL = dbSQL & "             , WD_請求処理.請求年月 "
    dbSQL = dbSQL & "             , D_請求書履歴.店舗CD "
    dbSQL = dbSQL & "             , WD_請求処理.締区分 "
    dbSQL = dbSQL & "             , WD_請求処理.商品数 "
    dbSQL = dbSQL & "             , WD_請求処理.前月商品数 "
    dbSQL = dbSQL & "          FROM WD_請求処理 "
    dbSQL = dbSQL & "         INNER JOIN "
    dbSQL = dbSQL & "               D_請求書履歴 "
    dbSQL = dbSQL & "            ON WD_請求処理.請求書番号 = D_請求書履歴.請求書番号 "
    dbSQL = dbSQL & "         WHERE SESSIONID    = '" & vtypeArgment.strSessionId & "' "
    dbSQL = dbSQL & "           AND 作成日時     = '" & vtypeArgment.strSakuseiDate & "' "
    dbSQL = dbSQL & "           AND 処理対象ﾌﾗｸﾞ = 1 "
    dbSQL = dbSQL & "           AND 処理ｽﾃｰﾀｽ    = 0 "
    dbSQL = dbSQL & "           AND WD_請求処理.請求書番号 <> '' "
    dbSQL = dbSQL & "       ) AS WORK "
    dbSQL = dbSQL & "ORDER BY WORK.請求先企業CD "
    
    

    'SQL実行
    Select Case cDaoSel2Mem(dbSQL, rarrWkDataTbl())
        Case SQL_NG         '【ｴﾗｰ】
            Call asPutDBErrLog("afSelectSeikyuWkData", dbSQL)
            Exit Function
        Case SQL_DATA_NONE  '【ﾃﾞｰﾀなし】
            rintWkDataCnd = 0
        Case SQL_SUCCESS
            rintWkDataCnd = UBound(rarrWkDataTbl, 2) + 1
    End Select
    
    '========== ログ出力 ==========
    Call asPutLog("afSelectSeikyuWkData", "　　取得件数：" & rintWkDataCnd)
    
    
    '正常終了
    afSelectSeikyuWkData = True
    Exit Function
Err_Proc:
    Call asPutErrLog("afSelectSeikyuWkData")
End Function


Public Function afUpdateWkStatus_Start(vtypeArgment As G_TYPE_ARGUMENT, vstrKigyoCd As String) As Boolean
'************************************************************************
'*  関数名　　: afUpdateWkStatus_Start() As Boolean
'*  版数　　　: 001
'*  機能概要　: 請求処理のｽﾃｰﾀｽを更新する(処理中)
'*  引数　　　: vtypeArgment : 請求処理引数
'*      　　　: vstrKigyoCd  : 請求先企業CD
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴　: 2009/11/27 Ver 001 初版  by 鈴木
'************************************************************************
    
On Error GoTo Err_Proc
    
    afUpdateWkStatus_Start = False
    
    dbSQL = ""
    dbSQL = dbSQL & "UPDATE WD_請求処理"
    dbSQL = dbSQL & "   SET 処理ｽﾃｰﾀｽ    = 1"
    dbSQL = dbSQL & " WHERE 請求先企業CD =  " & vstrKigyoCd
    dbSQL = dbSQL & "   AND SESSIONID    = '" & vtypeArgment.strSessionId & "'"
    dbSQL = dbSQL & "   AND 作成日時     = '" & vtypeArgment.strSakuseiDate & "'"
    dbSQL = dbSQL & "   AND 処理対象ﾌﾗｸﾞ = 1"
    'SQL実行
    If Not cAdoExecSql(dbSQL, False) Then
        Call asPutDBErrLog("afUpdateWkStatus_Start", dbSQL)
        Exit Function
    End If
    
    '正常終了
    afUpdateWkStatus_Start = True
    Exit Function
Err_Proc:
    Call asPutErrLog("afUpdateWkStatus_Start")
End Function


Public Function afUpdateWkStatus_End(vtypeArgment As G_TYPE_ARGUMENT, vstrKigyoCd As String) As Boolean
'************************************************************************
'*  関数名　　: afUpdateWkStatus_End() As Boolean
'*  版数　　　: 001
'*  機能概要　: 請求処理のｽﾃｰﾀｽを更新する(処理終了)
'*  引数　　　: vtypeArgment : 請求処理引数
'*      　　　: vstrKigyoCd  : 請求先企業CD
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴　: 2009/11/27 Ver 001 初版  by 鈴木
'************************************************************************
    
On Error GoTo Err_Proc
    
    afUpdateWkStatus_End = False
    
    dbSQL = ""
    dbSQL = dbSQL & "UPDATE WD_請求処理"
    dbSQL = dbSQL & "   SET 処理ｽﾃｰﾀｽ    = 9"
    dbSQL = dbSQL & " WHERE 請求先企業CD =  " & vstrKigyoCd
    dbSQL = dbSQL & "   AND SESSIONID    = '" & vtypeArgment.strSessionId & "'"
    dbSQL = dbSQL & "   AND 作成日時     = '" & vtypeArgment.strSakuseiDate & "'"
    dbSQL = dbSQL & "   AND 処理対象ﾌﾗｸﾞ = 1"
    'SQL実行
    If Not cAdoExecSql(dbSQL, False) Then
        Call asPutDBErrLog("afUpdateWkStatus_End", dbSQL)
        Exit Function
    End If
    
    '正常終了
    afUpdateWkStatus_End = True
    Exit Function
Err_Proc:
    Call asPutErrLog("afUpdateWkStatus_End")
End Function


Public Function afUpdateWkStatus_Err(vtypeArgment As G_TYPE_ARGUMENT, vstrKigyoCd As String) As Boolean
'************************************************************************
'*  関数名　　: afUpdateWkStatus_Err() As Boolean
'*  版数　　　: 001
'*  機能概要　: 請求処理のｽﾃｰﾀｽを更新する(エラー)
'*  引数　　　: vtypeArgment : 請求処理引数
'*      　　　: vstrKigyoCd  : 請求先企業CD
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴　: 2009/11/27 Ver 001 初版  by 鈴木
'*          　: 2016/11/11 引数に企業CDを追加 by 鈴木
'************************************************************************
    
On Error GoTo Err_Proc
    
    afUpdateWkStatus_Err = False
    
    dbSQL = ""
    dbSQL = dbSQL & "UPDATE WD_請求処理"
    dbSQL = dbSQL & "   SET 処理ｽﾃｰﾀｽ    = 3 "
    dbSQL = dbSQL & " WHERE 請求先企業CD =  " & vstrKigyoCd
    dbSQL = dbSQL & "   AND SESSIONID    = '" & vtypeArgment.strSessionId & "'"
    dbSQL = dbSQL & "   AND 作成日時     = '" & vtypeArgment.strSakuseiDate & "'"
    dbSQL = dbSQL & "   AND 処理対象ﾌﾗｸﾞ = 1 "
    'SQL実行
    If Not cAdoExecSql(dbSQL, False) Then
        Call asPutDBErrLog("afUpdateWkStatus_Err", dbSQL)
        Exit Function
    End If
    
    '正常終了
    afUpdateWkStatus_Err = True
    Exit Function
Err_Proc:
    Call asPutErrLog("afUpdateWkStatus_Err")
End Function



Public Function afAdoExecSql(vFunctionName As String, vSql As String) As Boolean
'************************************************************************
'*  関数名　　: afAdoExecSql() As Boolean
'*  機能概要　: SQL実行処理（リトライ機能付き）
'*  引数　　　: vFunctionName : 関数名
'*  　　　　　: vSQL : 実行SQL
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴　: 2016/11/11 新規作成 by 鈴木
'************************************************************************
    Dim xIdx As Integer
    
    afAdoExecSql = False
    
    For xIdx = 0 To 2
        If xIdx <> 0 Then
            Call asPutLog(vFunctionName, "SQLエラー発生：リトライ実行")
        End If
        'SQL実行
        If cAdoExecSql(vSql, False) = True Then
            '成功
            afAdoExecSql = True
            Exit Function
        End If
    Next
    
    'リトライオーバー
    Call asPutLog(vFunctionName, "SQLエラー発生：リトライ数オーバー")
    
End Function



