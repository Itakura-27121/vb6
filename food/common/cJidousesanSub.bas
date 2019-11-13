Attribute VB_Name = "cJidouseisanSub"
'************************************************************************
'*  モジュール名    : VB6汎用関数
'*  機能概要        : 自動生産処理共通
'*  備考            :
'*  更新履歴        : Rev 13.12.11 新規作成 by 福岡
'*                　: Rev 14.11.13 『G_出庫F』、『G_自動生産F_振替』へのキー項目追加対応 by 鈴木
'************************************************************************
Option Explicit
Option Base 0
'**************************************************************
'インクルード
'**************************************************************
'**************************************************************
'共通定数定義
'**************************************************************
'■■■ 更新テーブル区分 ■■■
Const G_CON_UPDTBL_S_NYU = 1        'G_生産入庫F
Const G_CON_UPDTBL_SYUKO = 2        'G_出庫F
Const G_CON_UPDTBL_ZAIKO = 3        'G_在庫F

'■■■ 年月 ■■■
Public Const G_CON_MONTH_THIS = 0   '当月
Public Const G_CON_MONTH_NEXT = 1   '翌月
'**************************************************************
'共通変数定義
'**************************************************************
'■■■ 共通 ■■■
Dim agstrP_UserId As String         'ユーザID
Dim agstrP_UpdDate As String        '更新日付
Public agstrP_LogFileNm As String   'ログファイル名
Public agintP_KigyoCd As Long       '企業CD
Dim agintP_TenpoCd As Integer       '店舗CD(振替元)
Dim agintP_BumonCd As Integer       '部門CD(振替元)
Dim agstrP_KeyCd As String          'キーCD(企業食材CD)
Dim agstrP_SyoriSu As String        '処理数(振替数)
Dim agstrP_TargetDate As String     '処理日(振替日)
Dim agstrP_TargetYM As String       '処理年月(振替年月)
Dim agstrP_ZaikoYM As String        '在庫年月
Dim agintP_MonthFlg As Integer      '月フラグ(0:当月/1:翌月)
Dim agstrP_MonthDateF As String     '月度開始日
Dim agstrP_MonthDateT As String     '月度終了日

'■■■ 振替入力用 ■■■
Dim agintP_TenpoCdSaki As Integer   '店舗CD(振替先)
Dim agintP_BumonCdSaki As Integer   '部門CD(振替先)
Dim agintP_KamokuCd As Integer      '科目CD
Dim agintP_KanriNo As Double        '管理番号
Dim agintP_DenpyoNo As Long         '振替伝票番号
Dim agintP_GyoNo As Integer         '行番号
Dim agintP_EdaNo As Integer         '枝番号


'◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆
'　自動生産専用共通モジュール
'◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆


Public Sub csP_SetParameter(ByVal vUserId As String, _
                            ByVal vUpdDate As String, _
                            ByVal vLogFileNm As String, _
                            ByVal vKigyoCd As Long, _
                            ByVal vTenpoCd As Integer, _
                            ByVal vBumonCd As Integer, _
                            ByVal vKeyCd As String, _
                            ByVal vSyoriSu As String, _
                            ByVal vTargetDate As String, _
                            ByVal vTargetYM As String, _
                            ByVal vZaikoYM As String, _
                            ByVal vMonthFlg As Integer, _
                            ByVal vMonthDateF As String, _
                            ByVal vMonthDateT As String)
'************************************************************************
'*  関数名　　: Function csP_SetParameter()
'*  版数　　　: 001
'*  機能概要　: 処理に必要なパラメータをセットする
'*  引数      : vUserId           ：ユーザID
'*  　　    　: vUpdDate          ：更新日
'*  　　    　: vLogFileNm        ：ログファイル名
'*            : vKigyoCd          ：企業CD
'*            : vTenpoCd          ：店舗CD
'*            : vBumonCd          ：部門CD
'*            : vKeyCd            ：ﾒﾆｭｰCD/企業食材CD
'*            : vSyoriSu          ：処理数
'*            : vTargetDate       ：処理日
'*            : vTargetYM         ：処理年月
'*            : vZaikoYM          ：在庫年月
'*            : vMonthFlg         ：当月・翌月フラグ
'*            : vMonthDateF       ：対象月度開始日
'*            : vMonthDateT       ：対象月度終了日
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2013/12/11 Rev 13.12.11 新規作成 by 福岡
'************************************************************************
    ' 共通変数にセット
    agstrP_UserId = vUserId
    agstrP_UpdDate = vUpdDate
    agstrP_LogFileNm = vLogFileNm
    agintP_KigyoCd = vKigyoCd
    agintP_TenpoCd = vTenpoCd
    agintP_BumonCd = vBumonCd
    agstrP_KeyCd = vKeyCd
    agstrP_SyoriSu = vSyoriSu
    agstrP_TargetDate = vTargetDate
    agstrP_TargetYM = vTargetYM
    agstrP_ZaikoYM = vZaikoYM
    agintP_MonthFlg = vMonthFlg
    agstrP_MonthDateF = vMonthDateF
    agstrP_MonthDateT = vMonthDateT
End Sub

Public Sub csP_SetParameterHuri(ByVal vTenpoCdSaki As Integer, _
                                ByVal vBumonCdSaki As Integer, _
                                ByVal vKamokuCd As Integer, _
                                ByVal vKanriNo As Double, _
                                ByVal vDenpyoNo As Long, _
                                ByVal vGyoNo As Integer, _
                                ByVal vEdaNo As Integer)
'************************************************************************
'*  関数名　　: Function asSetParameter()
'*  版数　　　: 001
'*  機能概要　: 振替入力処理に必要なパラメータをセットする
'*  引数　　　: vTenpoCdSaki ： 振替先店舗CD
'*            : vBumonCdSaki ： 振替先部門CD
'*            : vKamokuCd    ： 科目CD
'*            : vKanriNo     ： 管理番号
'*            : vDenpyoNo    ： 振替伝票番号
'*            : vGyoNo       ： 行番号
'*            : vEdaNo       ： 枝番号
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2013/12/11 Rev 13.12.11 新規作成 by 福岡
'*            : Rev 14.11.13 『G_出庫F』、『G_自動生産F_振替』へのキー項目追加対応 by 鈴木
'************************************************************************
    ' 共通変数にセット
    agintP_TenpoCdSaki = vTenpoCdSaki
    agintP_BumonCdSaki = vBumonCdSaki
    agintP_KamokuCd = vKamokuCd
    agintP_KanriNo = vKanriNo
    agintP_DenpyoNo = vDenpyoNo
    agintP_GyoNo = vGyoNo
    agintP_EdaNo = vEdaNo
End Sub

Public Function cfP_UpdateSeisanNyuukoF(ByVal vExecKbn As Integer, _
                                        ByVal vPlusMinus As String, _
                                        ByVal vSyokuCd As String) As Boolean
'************************************************************************
'*  関数名　　: Function cfP_UpdateSeisanNyuukoF()
'*  版数　　　: 001
'*  機能概要　: G_生産入庫Fの更新(Minus(-)指定時は消し込み)
'*  引数　　　: vExecKbn         ： 実行区分
'*      　　　: vPlusMinus       ： Plus(+) / Minus(-)
'*      　　　: vSyokuCd         ： 企業食材CD
'*  戻り値　　: True : 正常 False : 異常
'*  備考　　　:
'*  更新履歴　: 2013/12/11 Rev 13.12.11 新規作成 by 福岡
'************************************************************************
    Dim xModuleNm As String

    Dim xSql As String
    Dim xSqlJoin As String
    Dim xSqlWhere As String

    cfP_UpdateSeisanNyuukoF = False

    xModuleNm = "cfP_UpdateSeisanNyuukoF"

    ' ■ G_生産入庫Fの更新
    xSql = ""
    xSql = xSql & "UPDATE G_生産入庫F "
    xSql = xSql & "SET "
    xSql = xSql & "  入庫数量 = 入庫数量 " & vPlusMinus & " JIDOU.数量 "
    xSql = xSql & ", 入庫金額 = 入庫金額 " & vPlusMinus & " JIDOU.金額 "
    xSql = xSql & ", ﾕｰｻﾞID   = '" & agstrP_UserId & "' "
    xSql = xSql & ", 更新日付 = '" & agstrP_UpdDate & "' "
    xSql = xSql & "FROM "
    xSql = xSql & "  G_生産入庫F MAIN "

    ' G_自動生産FとのJOIN句作成
    Call csP_MakeSqlJoinJidou(vExecKbn, G_CON_UPDTBL_S_NYU, xSqlJoin)

    xSql = xSql & xSqlJoin

    ' G_自動生産FとWHERE句作成
    Call csP_MakeSqlWhereJidou(vExecKbn, xSqlWhere)

    xSql = xSql & xSqlWhere
    
    ' その他条件
    xSql = xSql & "     AND JIDOU.入出庫区分 = " & G_CON_INOUT_NYUK & " "

    If vSyokuCd <> "" Then
        xSql = xSql & " AND JIDOU.企業食材CD = '" & vSyokuCd & "' "
    End If
    
    'SQL実行
    If cAdoExecSql(xSql, False) = False Then
        'ログ出力
        Call csPutLog(xModuleNm, dbErrDescription, agstrP_LogFileNm)
        Exit Function
    End If

    cfP_UpdateSeisanNyuukoF = True

End Function

Public Function cfP_UpdateSyukkoF(ByVal vExecKbn As Integer, _
                                  ByVal vPlusMinus As String, _
                                  ByVal vSyokuCd As String) As Boolean
'************************************************************************
'*  関数名　　: Function cfUpdateSyukkoF_Param()
'*  版数　　　: 001
'*  機能概要　: G_出庫Fの更新(Minus(-)指定時は消し込み)
'*  引数　　　: vExecKbn         ： 実行区分
'*      　　　: vPlusMinus       ： Plus(+) / Minus(-)
'*      　　　: vSyokuCd         ： 企業食材CD
'*  戻り値　　: True : 正常 False : 異常
'*  備考　　　:
'*  更新履歴　: 2013/12/11 Rev 13.12.11 新規作成 by 福岡
'************************************************************************
    Dim xModuleNm As String

    Dim xSql As String
    Dim xSqlJoin As String
    Dim xSqlWhere As String

    cfP_UpdateSyukkoF = False

    xModuleNm = "cfP_UpdateSyukkoF"

    ' ■ G_出庫Fの更新
    xSql = ""
    xSql = xSql & "UPDATE G_出庫F "
    xSql = xSql & "SET "
    xSql = xSql & "  出庫数量 = 出庫数量 " & vPlusMinus & " JIDOU.数量 "
    xSql = xSql & ", 出庫金額 = 出庫金額 " & vPlusMinus & " JIDOU.金額 "
    xSql = xSql & ", ﾕｰｻﾞID   = '" & agstrP_UserId & "' "
    xSql = xSql & ", 更新日付 = '" & agstrP_UpdDate & "' "
    xSql = xSql & "FROM "
    xSql = xSql & "  G_出庫F MAIN "

    ' G_自動生産FとのJOIN句作成
    Call csP_MakeSqlJoinJidou(vExecKbn, G_CON_UPDTBL_SYUKO, xSqlJoin)

    xSql = xSql & xSqlJoin

    ' G_自動生産FとWHERE句作成
    Call csP_MakeSqlWhereJidou(vExecKbn, xSqlWhere)

    xSql = xSql & xSqlWhere

    ' その他条件
    xSql = xSql & "     AND JIDOU.入出庫区分 = " & G_CON_INOUT_SYUK & " "

    If vSyokuCd <> "" Then
        xSql = xSql & " AND JIDOU.企業食材CD = '" & vSyokuCd & "' "
    End If
    
    xSql = xSql & "  AND MAIN.出庫区分   = 2 "  ' 2(生産出庫)
    xSql = xSql & "  AND MAIN.メニューCD = '' " ' 空文字

    'SQL実行
    If cAdoExecSql(xSql, False) = False Then
        'ログ出力
        Call csPutLog(xModuleNm, dbErrDescription, agstrP_LogFileNm)
        Exit Function
    End If

    cfP_UpdateSyukkoF = True

End Function

Public Function cfP_SelectJidouSeisanF(ByVal vExecKbn As Integer, _
                                       ByVal vInOutKbn As Integer, _
                                       ByVal vHaikiKbn As Integer, _
                                       ByRef rData() As String, _
                                       ByRef rCnt As Long) As Boolean
'************************************************************************
'*  関数名　　: Function cfP_SelectJidouSeisanF()
'*  版数　　　: 001
'*  機能概要　: G_自動生産Fの取得
'*  引数　　　: vExecKbn         ： 実行区分
'*  　　　　　: vInOutKbn        ： 入出庫区分
'*  　　　　　: vHaikiKbn        ： 廃棄区分
'*  　　　　　: rData()          ： 企業食材CD配列
'*  　　　　　: rCnt             ： 企業食材CD件数
'*  戻り値　　: True : 正常 False : 異常
'*  備考　　　:
'*  更新履歴　: 2013/12/11 Rev 13.12.11 新規作成 by 福岡
'************************************************************************
    Dim xModuleNm As String
    
    Dim xSql As String
    Dim xSqlWhere As String
    
    cfP_SelectJidouSeisanF = False

    xModuleNm = "cfP_SelectJidouSeisanF"

    xSql = ""
    xSql = xSql & "SELECT JIDOU.企業食材CD "
    xSql = xSql & "FROM " & cfGetJidouTableNm(vExecKbn) & " JIDOU "
    ' G_自動生産FとWHERE句作成
    Call csP_MakeSqlWhereJidou(vExecKbn, xSqlWhere)

    xSql = xSql & xSqlWhere
    
    ' その他条件
    If vInOutKbn <> 9 Then
        xSql = xSql & "     AND JIDOU.入出庫区分 = " & vInOutKbn & " "
    End If

    If vHaikiKbn <> 9 Then
        xSql = xSql & "     AND JIDOU.廃棄区分 = " & vHaikiKbn & " "
    End If

    'SQL実行
    Select Case cDaoSel2Mem(xSql, rData)
    Case SQL_NG
        'ログ出力
        Call csPutLog(xModuleNm, dbErrDescription, agstrP_LogFileNm)
        Exit Function
    Case SQL_DATA_NONE
        rCnt = 0
    Case Else
        rCnt = UBound(rData, 2) + 1
    End Select

    cfP_SelectJidouSeisanF = True

End Function

Public Function cfP_UpdateZaikoF(ByVal vExecKbn As Integer, _
                                 ByVal vPlusMinus As String, _
                                 ByVal vSyokuCd As String, _
                                 ByVal vInOutKbn As Integer) As Boolean
'************************************************************************
'*  関数名　　: Function cfP_UpdateZaikoF()
'*  版数　　　: 001
'*  機能概要　: G_在庫Fの更新(Minus(-)指定時は消し込み)
'*  引数　　　: vExecKbn         ： 実行区分
'*      　　　: vPlusMinus       ： Plus(+) / Minus(-)
'*      　　　: vSyokuCd         ： 企業食材CD
'*      　　　: vInOutKbn        ： 入出庫区分
'*  戻り値　　: True : 正常 False : 異常
'*  備考　　　:
'*  更新履歴　: 2013/12/11 Rev 13.12.11 新規作成 by 福岡
'************************************************************************
    Dim xModuleNm As String

    Dim xSql As String
    Dim xSqlJoin As String
    Dim xSqlWhere As String
    
    Dim xTargetMonth As String         '当月 / 翌月
    Dim xDateNm As String              '日付名
    Dim xPlusMinusGenTana As String    'Plus(+) / Minus(-)現在庫/棚卸出庫
    Dim xPlusMinusSeisan As String     'Plus(+) / Minus(-)生産入庫/出庫

    Dim xLastTanaDay As String
    Dim xMonthLastTanaDay As String

    Dim xKigyoSyokuzaiCd As String

    cfP_UpdateZaikoF = False

    xModuleNm = "cfP_UpdateZaikoF"

    If vSyokuCd <> "" Then
        xKigyoSyokuzaiCd = vSyokuCd
    Else
        xKigyoSyokuzaiCd = agstrP_KeyCd
    End If

    '最新棚卸日の取得
    Call csGetLastTanaDay(agintP_KigyoCd, agintP_TenpoCd, agintP_BumonCd, xKigyoSyokuzaiCd, xLastTanaDay)
                   
    '処理対象月最新棚卸日の取得
    Call csGetMonthLastTanaDay(agintP_KigyoCd, agintP_TenpoCd, agintP_BumonCd, xKigyoSyokuzaiCd, agstrP_MonthDateF, agstrP_MonthDateT, xMonthLastTanaDay)

    ' 更新と消し込みの判断
    If vPlusMinus = "+" Then
        xPlusMinusGenTana = "-"
        xPlusMinusSeisan = "+"
    Else
        xPlusMinusGenTana = "+"
        xPlusMinusSeisan = "-"
    End If

    ' G_在庫Fの更新時に使用する対象月
    If agintP_MonthFlg = G_CON_MONTH_THIS Then
        xTargetMonth = "当月"
    Else
        xTargetMonth = "翌月"
    End If

    ' ■ G_在庫Fの更新
    xSql = ""
    xSql = xSql & "UPDATE G_在庫F "
    xSql = xSql & "SET "

    xSql = xSql & "  " & xTargetMonth & "生産出庫数   = " & xTargetMonth & "生産出庫数   " & xPlusMinusSeisan & " (CASE WHEN JIDOU.入出庫区分 = 1 THEN 0 ELSE 数量 END)"
    xSql = xSql & ", " & xTargetMonth & "生産出庫金額 = " & xTargetMonth & "生産出庫金額 " & xPlusMinusSeisan & " (CASE WHEN JIDOU.入出庫区分 = 1 THEN 0 ELSE 金額 END)"
    xSql = xSql & ", " & xTargetMonth & "生産入庫数   = " & xTargetMonth & "生産入庫数   " & xPlusMinusSeisan & " (CASE WHEN JIDOU.入出庫区分 = 1 THEN 数量 ELSE 0 END)"
    xSql = xSql & ", " & xTargetMonth & "生産入庫金額 = " & xTargetMonth & "生産入庫金額 " & xPlusMinusSeisan & " (CASE WHEN JIDOU.入出庫区分 = 1 THEN 金額 ELSE 0 END)"

    If agstrP_TargetDate > xLastTanaDay Then
        xSql = xSql & ",                       現在庫数     =                     現在庫数     " & xPlusMinusGenTana & " (CASE WHEN JIDOU.入出庫区分 = 1 THEN -1 ELSE 1 END * 数量)"
        xSql = xSql & ",                       現在庫金額   =                     現在庫金額   " & xPlusMinusGenTana & " (CASE WHEN JIDOU.入出庫区分 = 1 THEN -1 ELSE 1 END * 金額)"
    End If

    If agstrP_TargetDate <= xMonthLastTanaDay And agintP_MonthFlg = G_CON_MONTH_THIS Then
        xSql = xSql & ",                   当月棚卸出庫数   =                 当月棚卸出庫数   " & xPlusMinusGenTana & " (CASE WHEN JIDOU.入出庫区分 = 1 THEN -1 ELSE 1 END * 数量)"
        xSql = xSql & ",                   当月棚卸出庫金額 =                 当月棚卸出庫金額 " & xPlusMinusGenTana & " (CASE WHEN JIDOU.入出庫区分 = 1 THEN -1 ELSE 1 END * 金額)"
    End If

    If (agstrP_TargetDate <= xLastTanaDay) And ((agintP_MonthFlg = G_CON_MONTH_NEXT) Or (xMonthLastTanaDay = "0000/00/00" And agintP_MonthFlg = G_CON_MONTH_THIS)) Then
        xSql = xSql & ",                   翌月棚卸出庫数   =                 翌月棚卸出庫数   " & xPlusMinusGenTana & " (CASE WHEN JIDOU.入出庫区分 = 1 THEN -1 ELSE 1 END * 数量)"
        xSql = xSql & ",                   翌月棚卸出庫金額 =                 翌月棚卸出庫金額 " & xPlusMinusGenTana & " (CASE WHEN JIDOU.入出庫区分 = 1 THEN -1 ELSE 1 END * 金額)"
    End If

    If vPlusMinus = "+" Then
        xSql = xSql & ", " & xTargetMonth & "末最終仕入日       = (CASE WHEN JIDOU.入出庫区分 = 1 THEN (CASE WHEN ISNULL(" & xTargetMonth & "末最終仕入日, '0000/00/00') < JIDOU." & cfGetJidouDateNm(vExecKbn) & " THEN " & cfGetJidouDateNm(vExecKbn) & " ELSE " & xTargetMonth & "末最終仕入日       END) ELSE " & xTargetMonth & "末最終仕入日       END) "
        xSql = xSql & ", " & xTargetMonth & "末最終仕入単価     = (CASE WHEN JIDOU.入出庫区分 = 1 THEN (CASE WHEN ISNULL(" & xTargetMonth & "末最終仕入日, '0000/00/00') < JIDOU." & cfGetJidouDateNm(vExecKbn) & " THEN JIDOU.単価                         ELSE " & xTargetMonth & "末最終仕入単価     END) ELSE " & xTargetMonth & "末最終仕入単価     END) "
        xSql = xSql & ", " & xTargetMonth & "末本部最終仕入単価 = (CASE WHEN JIDOU.入出庫区分 = 1 THEN (CASE WHEN ISNULL(" & xTargetMonth & "末最終仕入日, '0000/00/00') < JIDOU." & cfGetJidouDateNm(vExecKbn) & " THEN JIDOU.本部単価                     ELSE " & xTargetMonth & "末本部最終仕入単価 END) ELSE " & xTargetMonth & "末本部最終仕入単価 END) "
    End If
    xSql = xSql & ", ﾕｰｻﾞID   = '" & agstrP_UserId & "' "
    xSql = xSql & ", 更新日付 = '" & agstrP_UpdDate & "' "
    xSql = xSql & "FROM "
    xSql = xSql & "      G_在庫F MAIN "

    ' G_自動生産FとのJOIN句作成
    Call csP_MakeSqlJoinJidou(vExecKbn, G_CON_UPDTBL_ZAIKO, xSqlJoin)

    xSql = xSql & xSqlJoin

    ' G_自動生産FとWHERE句作成
    Call csP_MakeSqlWhereJidou(vExecKbn, xSqlWhere)

    xSql = xSql & xSqlWhere

    ' その他条件
    xSql = xSql & "     AND JIDOU.入出庫区分 = " & vInOutKbn & " "

    If vSyokuCd <> "" Then
        xSql = xSql & " AND JIDOU.企業食材CD = '" & vSyokuCd & "' "
    End If
    
    'SQL実行
    If cAdoExecSql(xSql, False) = False Then
        'ログ出力
        Call csPutLog(xModuleNm, dbErrDescription, agstrP_LogFileNm)
        Exit Function
    End If
    
    cfP_UpdateZaikoF = True

End Function

Public Function cfP_DeleteJidouSeisanF(ByVal vExecKbn As Integer) As Boolean
'************************************************************************
'*  関数名　　: Function cfP_DeleteJidouSeisanF()
'*  版数　　　: 001
'*  機能概要　: G_自動生産Fの消し込み
'*  引数　　　: vExecKbn         ： 実行区分
'*  戻り値　　: True : 正常 False : 異常
'*  備考　　　:
'*  更新履歴　: 2013/12/11 Rev 13.12.11 新規作成 by 福岡
'************************************************************************
    Dim xModuleNm As String
    
    Dim xSql As String
    Dim xSqlWhere As String

    cfP_DeleteJidouSeisanF = False

    xModuleNm = "cfP_DeleteJidouSeisanF"

    ' ■ G_自動生産Fの削除
    xSql = ""
    xSql = xSql & "DELETE FROM JIDOU FROM " & cfGetJidouTableNm(vExecKbn) & " JIDOU "

    ' G_自動生産FとWHERE句作成
    Call csP_MakeSqlWhereJidou(vExecKbn, xSqlWhere)

    xSql = xSql & xSqlWhere

    'SQL実行
    If cAdoExecSql(xSql, False) = False Then
        'ログ出力
        Call csPutLog(xModuleNm, dbErrDescription, agstrP_LogFileNm)
        Exit Function
    End If

    cfP_DeleteJidouSeisanF = True

End Function

Public Function cfP_CreateJidouSeisanF(ByVal vExecKbn As Integer, _
                                       ByVal vMenuHanKbn As Integer, _
                                       ByVal vInOutKbn As Integer, _
                                       ByVal vKigyoSyokuzaiCd As String, _
                                       ByVal vSyokuCnt As String, _
                                       ByVal vKaisou As Integer, _
                                       ByVal vJouiCd_1 As String, _
                                       ByVal vJouiCd_2 As String) As Boolean
'************************************************************************
'*  関数名　　: Function cfP_CreateJidouSeisanF()
'*  版数　　　: 001
'*  機能概要　: G_自動生産Fの登録
'*  引数　　　: vExecKbn         ： 実行区分
'*  　　　　　: vMenuHanKbn      ： メニュー・半製品区分(1:半製品/2:メニュー)
'*  　　　　　: vInOutKbn        ： 入出庫区分(1:入庫/2:出庫)
'*  　　　　　: vKigyoSyokuzaiCd ： 企業食材CD
'*  　　　　　: vSyokuCnt        ： 食材使用量
'*  　　　　　: vKaisou          ： 階層番号
'*  　　　　　: vJouiCd_1        ： 上位半製品CD1
'*  　　　　　: vJouiCd_2        ： 上位半製品CD2
'*  戻り値　　: True : 正常 False : 異常
'*  備考　　　:
'*  更新履歴　: 2013/12/11 Rev 13.12.11 新規作成 by 福岡
'************************************************************************
    Dim xModuleNm As String
    
    Dim xSql As String

    Dim xYusenTanka As Integer          '0 (マスタ単価優先)  / 1 (在庫単価優先)

    Dim xSqlInsertInto As String
    Dim xSqlInsertSelect As String

    cfP_CreateJidouSeisanF = False

    xModuleNm = "cfP_CreateJidouSeisanF"
    
    xYusenTanka = 1 '優先単価 在庫優先(固定)
       
    ' ■ G_自動生産Fに登録
    xSql = ""

    Call csP_MakeSqlInsertIntoJidou(vExecKbn, xSqlInsertInto)

    xSql = xSql & "INSERT INTO " & xSqlInsertInto

    Call csP_MakeSqlInsertSelectJidou(vExecKbn, vInOutKbn, vKigyoSyokuzaiCd, xSqlInsertSelect)

    xSql = xSql & "SELECT " & xSqlInsertSelect

    If vKigyoSyokuzaiCd = "" Then
        xSql = xSql & ", " & agstrP_SyoriSu & " "   '-- 数量…Money
    Else
        xSql = xSql & ", ROUND(CAST(" & agstrP_SyoriSu & " AS DECIMAL(19,9)) * CAST(" & vSyokuCnt & " AS DECIMAL(19,9)), 3) "   '-- 数量…Money, 食材使用量…Money
    End If
'    xSql = xSql & ",ROUND(SUM(CAST(" & cfGetSqlJidousesanMasterTanka(agstrP_TargetDate, xYusenTanka, 1) & " AS DECIMAL(19,9)) * MAIN.食材利用量) * CAST(" & agstrP_SyoriSu & " AS DECIMAL(19,9)), 0)"       '-- 数量…Money
    If vKigyoSyokuzaiCd = "" Then
        xSql = xSql & ",    ROUND(SUM(CAST(" & cfGetSqlJidousesanMasterTanka(agstrP_TargetDate, xYusenTanka, 1) & " AS DECIMAL(19,9)) * MAIN.食材利用量) * CAST(" & agstrP_SyoriSu & " AS DECIMAL(19,9)), 2) "
    Else
        xSql = xSql & ",    ROUND((SUM(CAST(" & cfGetSqlJidousesanMasterTanka(agstrP_TargetDate, xYusenTanka, 1) & " AS DECIMAL(19,9)) * MAIN.食材利用量) / CAST(" & vSyokuCnt & " AS DECIMAL(19,9))) * ROUND(CAST(" & agstrP_SyoriSu & " AS DECIMAL(19,9)) * CAST(" & vSyokuCnt & " AS DECIMAL(19,9)), 3), 2) "
    End If
    
    If vKigyoSyokuzaiCd = "" Then
        xSql = xSql & ",    ROUND(SUM(CAST(" & cfGetSqlJidousesanMasterTanka(agstrP_TargetDate, xYusenTanka, 1) & " AS DECIMAL(19,9)) * MAIN.食材利用量), 2) "
    Else
        xSql = xSql & ",    ROUND(SUM(CAST(" & cfGetSqlJidousesanMasterTanka(agstrP_TargetDate, xYusenTanka, 1) & " AS DECIMAL(19,9)) * MAIN.食材利用量) / CAST(" & vSyokuCnt & " AS DECIMAL(19,9)), 2) "   '-- 食材使用量…Money
    End If
    If vExecKbn <> G_CON_EXEC_SHAI Then
        If vKigyoSyokuzaiCd = "" Then
            xSql = xSql & ",ROUND(SUM(CAST(" & cfGetSqlJidousesanMasterTanka(agstrP_TargetDate, xYusenTanka, 0) & " AS DECIMAL(19,9)) * MAIN.食材利用量), 2) "
        Else
            xSql = xSql & ",ROUND(SUM(CAST(" & cfGetSqlJidousesanMasterTanka(agstrP_TargetDate, xYusenTanka, 0) & " AS DECIMAL(19,9)) * MAIN.食材利用量) / CAST(" & vSyokuCnt & " AS DECIMAL(19,9)), 2) "   '-- 食材使用量…Money
        End If
    End If
    xSql = xSql & ", '" & agstrP_UserId & "' "
    xSql = xSql & ", '" & agstrP_UpdDate & "' "
    xSql = xSql & "FROM "
    xSql = xSql & "  " & cfGetRecipeTableNm(vMenuHanKbn) & " MAIN "
    xSql = xSql & "LEFT JOIN"
    xSql = xSql & " (SELECT (CASE WHEN '" & agstrP_TargetYM & "' <=年月 "   '-- 処理年月…Varchar(7)
    xSql = xSql & " THEN (CASE WHEN ISNULL(当月末最終仕入日, '') <> '' THEN 当月末本部最終仕入単価 ELSE NULL END) ELSE (CASE WHEN ISNULL(翌月末最終仕入日, '') <> '' THEN 翌月末本部最終仕入単価 ELSE NULL END) END) as 本部単価"
    xSql = xSql & ",(CASE WHEN '" & agstrP_TargetYM & "' <=年月 "           '-- 処理年月…Varchar(7)
    xSql = xSql & " THEN (CASE WHEN ISNULL(当月末最終仕入日, '') <> '' THEN 当月末最終仕入単価     ELSE NULL END) ELSE (CASE WHEN ISNULL(翌月末最終仕入日, '') <> '' THEN 翌月末最終仕入単価     ELSE NULL END) END) as 店舗単価"
    xSql = xSql & ", 企業CD,店舗CD,企業食材CD FROM G_在庫F"
    xSql = xSql & " WHERE 部門CD = " & agintP_BumonCd & ") as WK"           '-- 部門CD…Numeric(4, 0)
    xSql = xSql & "  ON  MAIN.企業CD     = WK.企業CD "
    xSql = xSql & "  AND MAIN.店舗CD     = WK.店舗CD "
    xSql = xSql & "  AND MAIN.企業食材CD = WK.企業食材CD "
    xSql = xSql & "LEFT JOIN " & cfGetSyokuzaiSqlSubQuery(agintP_KigyoCd, agintP_TenpoCd, agstrP_TargetDate) & " SYOKUZAI "
    xSql = xSql & "  ON  MAIN.企業CD     = SYOKUZAI.企業CD "
    xSql = xSql & "  AND MAIN.店舗CD     = SYOKUZAI.店舗CD "
    xSql = xSql & "  AND MAIN.企業食材CD = SYOKUZAI.企業食材CD "
    xSql = xSql & "WHERE MAIN.企業CD                                  = " & agintP_KigyoCd & " "        '-- 企業CD…Numeric(8, 0)
    xSql = xSql & "  AND MAIN.店舗CD                                  = " & agintP_TenpoCd & " "        '-- 店舗CD…Numeric(4, 0)
    xSql = xSql & "  AND MAIN." & cfGetRecipeColmnNm(vMenuHanKbn) & " = '" & agstrP_KeyCd & "' "        '-- 企業食材CD/ﾒﾆｭｰCD…Varchar(20)
    xSql = xSql & "  AND MAIN.開始日                                 <= '" & agstrP_TargetDate & "' "   '-- 処理日…Varchar(10)
    xSql = xSql & "  AND MAIN.終了日                                 >  '" & agstrP_TargetDate & "' "   '-- 処理日…Varchar(10)

    If vKigyoSyokuzaiCd <> "" Then
        xSql = xSql & "  AND MAIN.上位配送部門設定区分 = 0 "    ' 0(上位に配送設定半製品無し)
        xSql = xSql & "  AND (MAIN.配送部門設定区分    = 1 "    ' 1(設定有り)
        xSql = xSql & "   OR MAIN.半製品区分           = 0 "    ' 0(食材)
        xSql = xSql & "   OR MAIN.階層番号             = 4) "   ' 4(最下層)

        ' [連動自動生産食材]の階層番号が"1"の場合
        If CInt(vKaisou) = 1 Then
            xSql = xSql & "  AND MAIN.上位半製品CD1 = '" & vKigyoSyokuzaiCd & "' "  '企業食材CD
            xSql = xSql & "  AND   MAIN.階層番号   >= 2 "                           '階層番号 >= 2
        End If
        ' [連動自動生産食材]の階層番号が"2"の場合
        If CInt(vKaisou) = 2 Then
            xSql = xSql & "  AND MAIN.上位半製品CD1 = '" & vJouiCd_1 & "' "         '上位半製品CD1
            xSql = xSql & "  AND MAIN.上位半製品CD2 = '" & vKigyoSyokuzaiCd & "' "  '企業食材CD
            xSql = xSql & "  AND   MAIN.階層番号   >= 3 "                           '階層番号 >= 3
        End If
        ' [連動自動生産食材]の階層番号が"3"の場合
        If CInt(vKaisou) = 3 Then
            xSql = xSql & "  AND MAIN.上位半製品CD1 = '" & vJouiCd_1 & "' "         '上位半製品CD1
            xSql = xSql & "  AND MAIN.上位半製品CD2 = '" & vJouiCd_2 & "' "         '上位半製品CD2
            xSql = xSql & "  AND MAIN.上位半製品CD3 = '" & vKigyoSyokuzaiCd & "' "  '企業食材CD
            xSql = xSql & "  AND MAIN.階層番号      = 4 "                           '階層番号 = 4
        End If
    Else
        xSql = xSql & "  AND MAIN.上位配送部門設定区分 = 0 "    ' 0(上位に配送設定半製品無し)
        xSql = xSql & "  AND (MAIN.配送部門設定区分    = 1 "    ' 1(設定有り)
        xSql = xSql & "   OR MAIN.半製品区分           = 0 "    ' 0(食材)
        xSql = xSql & "   OR MAIN.階層番号             = 4) "   ' 4(最下層)
    End If

    xSql = xSql & "GROUP BY "
    xSql = xSql & "  MAIN.企業CD "

    'SQL実行
    If cAdoExecSql(xSql, False) = False Then
        'ログ出力
        Call csPutLog(xModuleNm, dbErrDescription, agstrP_LogFileNm)
        Exit Function
    End If
    
    cfP_CreateJidouSeisanF = True

End Function

Public Function cfP_CreateJidouSeisanFZaikoOrMaster(ByVal vExecKbn As Integer, _
                                                    ByVal vInOutKbn As Integer, _
                                                    ByVal vKigyoSyokuzaiCd As String, _
                                                    ByVal vSyokuCnt As String, _
                                                    ByVal vHaisou As Integer) As Boolean
'************************************************************************
'*  関数名　　: Function cfP_CreateJidouSeisanFZaikoOrMaster()
'*  版数　　　: 001
'*  機能概要　: G_自動生産Fの登録(在庫単価 Or マスタ単価より)
'*  引数　　　: vExecKbn         ： 実行区分
'*  　　　　　: vInOutKbn        ： 入出庫区分(1:入庫/2:出庫)
'*  　　　　　: vKigyoSyokuzaiCd ： 企業食材CD
'*  　　　　　: vSyokuCnt        ： 食材使用量
'*  　　　　　: vHaisou          ： 配送部門設定
'*  戻り値　　: True : 正常 False : 異常
'*  備考　　　:
'*  更新履歴　: 2013/12/11 Rev 13.12.11 新規作成 by 福岡
'************************************************************************
    Dim xModuleNm As String
    
    Dim xSql As String
    
    Dim xSqlInsertInto As String
    Dim xSqlInsertSelect As String

    cfP_CreateJidouSeisanFZaikoOrMaster = False

    xModuleNm = "cfP_CreateJidouSeisanFZaikoOrMaster"
        
    ' ■ G_自動生産Fに登録
    xSql = ""

    Call csP_MakeSqlInsertIntoJidou(vExecKbn, xSqlInsertInto)

    xSql = xSql & "INSERT INTO " & xSqlInsertInto

    Call csP_MakeSqlInsertSelectJidou(vExecKbn, vInOutKbn, vKigyoSyokuzaiCd, xSqlInsertSelect)

    xSql = xSql & "SELECT " & xSqlInsertSelect

    xSql = xSql & ", ROUND(CAST(" & agstrP_SyoriSu & " AS DECIMAL(19,9)) * CAST(" & vSyokuCnt & " AS DECIMAL(19,9)), 3) "                                                                                           '-- 数量…Money, 食材使用量…Money
'    xSql = xSql & ", ROUND(CAST(" & cfGetSqlJidousesanMasterTanka(agstrP_TargetDate, 1, 1) & " AS DECIMAL(19,9)) * CAST(" & agstrP_SyoriSu & " AS DECIMAL(19,9)) * CAST(" & vSyokuCnt & " AS DECIMAL(19,9)), 0)"    '-- 数量…Money, 食材使用量…Money
    xSql = xSql & ", ROUND(CAST(" & cfGetSqlJidousesanMasterTanka(agstrP_TargetDate, 1, 1) & " AS DECIMAL(19,9)) * ROUND(CAST(" & agstrP_SyoriSu & " AS DECIMAL(19,9)) * CAST(" & vSyokuCnt & " AS DECIMAL(19,9)), 3), 0)"  '-- 数量…Money, 食材使用量…Money
    xSql = xSql & ",      ROUND(" & cfGetSqlJidousesanMasterTanka(agstrP_TargetDate, 1, 1) & ", 2) "
    If vExecKbn <> G_CON_EXEC_SHAI Then
        xSql = xSql & ",ROUND(" & cfGetSqlJidousesanMasterTanka(agstrP_TargetDate, 1, 0) & ", 2) "
    End If
    xSql = xSql & ", '" & agstrP_UserId & "' "
    xSql = xSql & ", '" & agstrP_UpdDate & "' "
    xSql = xSql & "FROM "
    xSql = xSql & "      (SELECT "
    xSql = xSql & "         " & agintP_KigyoCd & "     AS 企業CD "              '-- 企業CD…Numeric(8, 0)
    xSql = xSql & "       , " & agintP_TenpoCd & "     AS 店舗CD "              '-- 店舗CD…Numeric(4, 0)
    xSql = xSql & "       , '" & vKigyoSyokuzaiCd & "' AS 企業食材CD "          '-- 企業食材CD…Varchar(13)
    xSql = xSql & "       , " & vHaisou & "            AS 配送部門設定区分 "    '-- 配送部門設定区分…Numeric(1, 0)
    xSql = xSql & "       ) MAIN "
    xSql = xSql & "LEFT JOIN " & cfGetSyokuzaiSqlSubQuery(agintP_KigyoCd, agintP_TenpoCd, agstrP_TargetDate) & " SYOKUZAI "
    xSql = xSql & "  ON  MAIN.企業CD     = SYOKUZAI.企業CD "
    xSql = xSql & "  AND MAIN.店舗CD     = SYOKUZAI.店舗CD "
    xSql = xSql & "  AND MAIN.企業食材CD = SYOKUZAI.企業食材CD "
    xSql = xSql & "LEFT JOIN"
    xSql = xSql & " (SELECT (CASE WHEN '" & agstrP_TargetYM & "' <= 年月 "      '-- 処理年月…Varchar(7)
    xSql = xSql & " THEN (CASE WHEN ISNULL(当月末最終仕入日, '') <> '' THEN 当月末本部最終仕入単価 ELSE NULL END) ELSE (CASE WHEN ISNULL(翌月末最終仕入日, '') <> '' THEN 翌月末本部最終仕入単価 ELSE NULL END) END) as 本部単価"
    xSql = xSql & ",(CASE WHEN '" & agstrP_TargetYM & "' <= 年月 "              '-- 処理年月…Varchar(7)
    xSql = xSql & " THEN (CASE WHEN ISNULL(当月末最終仕入日, '') <> '' THEN 当月末最終仕入単価     ELSE NULL END) ELSE (CASE WHEN ISNULL(翌月末最終仕入日, '') <> '' THEN 翌月末最終仕入単価     ELSE NULL END) END) as 店舗単価"
    xSql = xSql & ", 企業CD,店舗CD,企業食材CD FROM G_在庫F"
    xSql = xSql & " WHERE 部門CD = " & agintP_BumonCd & ") as WK"               '-- 部門CD…Numeric(4, 0)
    xSql = xSql & "  ON  SYOKUZAI.企業CD     = WK.企業CD "
    xSql = xSql & "  AND SYOKUZAI.店舗CD     = WK.店舗CD "
    xSql = xSql & "  AND SYOKUZAI.企業食材CD = WK.企業食材CD "
    xSql = xSql & " WHERE SYOKUZAI.企業CD     = " & agintP_KigyoCd & " "        '-- 企業CD…Numeric(8, 0)
    xSql = xSql & "   AND SYOKUZAI.店舗CD     = " & agintP_TenpoCd & " "        '-- 店舗CD…Numeric(4, 0)
    xSql = xSql & "   AND SYOKUZAI.企業食材CD = '" & vKigyoSyokuzaiCd & "' "    '-- 企業食材CD…Varchar(13)

    'SQL実行
    If cAdoExecSql(xSql, False) = False Then
        'ログ出力
        Call csPutLog(xModuleNm, dbErrDescription, agstrP_LogFileNm)
        Exit Function
    End If

    cfP_CreateJidouSeisanFZaikoOrMaster = True

End Function

Public Function cfP_CreateJidouSeisanFFromZaiko(ByVal vExecKbn As Integer, _
                                                ByVal vInOutKbn As Integer, _
                                                ByVal vKigyoSyokuzaiCd As String, _
                                                ByVal vSyokuCnt As String) As Boolean
'************************************************************************
'*  関数名　　: Function cfP_CreateJidouSeisanFFromZaiko()
'*  版数　　　: 001
'*  機能概要　: G_自動生産Fの登録(G_在庫Fより)
'*  引数　　　: vExecKbn         ： 実行区分
'*  　　　　　: vInOutKbn        ： 入出庫区分(1:入庫/2:出庫)
'*  　　　　　: vKigyoSyokuzaiCd ： 企業食材CD
'*  　　　　　: vSyokuCnt        ： 食材使用量
'*  戻り値　　: True : 正常 False : 異常
'*  備考　　　:
'*  更新履歴　: 2013/12/11 Rev 13.12.11 新規作成 by 福岡
'************************************************************************
    Dim xModuleNm As String
    
    Dim xSql As String
    
    Dim xSqlInsertInto As String
    Dim xSqlInsertSelect As String

    cfP_CreateJidouSeisanFFromZaiko = False

    xModuleNm = "cfP_CreateJidouSeisanFFromZaiko"
        
    ' ■ G_自動生産Fに登録
    xSql = ""

    Call csP_MakeSqlInsertIntoJidou(vExecKbn, xSqlInsertInto)

    xSql = xSql & "INSERT INTO " & xSqlInsertInto

    Call csP_MakeSqlInsertSelectJidou(vExecKbn, vInOutKbn, vKigyoSyokuzaiCd, xSqlInsertSelect)

    xSql = xSql & "SELECT " & xSqlInsertSelect
    
    If vKigyoSyokuzaiCd = "" Then
        xSql = xSql & ", " & agstrP_SyoriSu & " "           '-- 数量…Money
    Else
        xSql = xSql & ", ROUND(CAST(" & agstrP_SyoriSu & " AS DECIMAL(19,9)) * CAST(" & vSyokuCnt & " AS DECIMAL(19,9)), 3) "   '-- 数量…Money, 食材使用量…Money
    End If
    
    If vKigyoSyokuzaiCd = "" Then
        xSql = xSql & ", ROUND(CAST(WK.店舗単価 AS DECIMAL(19,9)) * CAST(" & agstrP_SyoriSu & " AS DECIMAL(19,9)), 0) " '-- 数量…Money
    Else
        xSql = xSql & ", ROUND(CAST(WK.店舗単価 AS DECIMAL(19,9)) * ROUND(CAST(" & agstrP_SyoriSu & " AS DECIMAL(19,9)) * CAST(" & vSyokuCnt & " AS DECIMAL(19,9)), 3), 0) "    '-- 数量…Money, 食材使用量…Money
    End If
    xSql = xSql & ",     ROUND(WK.店舗単価, 2) "
    If vExecKbn <> G_CON_EXEC_SHAI Then
        xSql = xSql & ", ROUND(WK.本部単価, 2) "
    End If
    xSql = xSql & ", '" & agstrP_UserId & "' "
    xSql = xSql & ", '" & agstrP_UpdDate & "' "
    xSql = xSql & "FROM "
    xSql = xSql & " (SELECT (CASE WHEN '" & agstrP_TargetYM & "' <=年月 "   '-- 処理年月…Varchar(7)
    xSql = xSql & " THEN (CASE WHEN ISNULL(当月末最終仕入日, '') <> '' THEN 当月末本部最終仕入単価 ELSE 0 END) ELSE (CASE WHEN ISNULL(翌月末最終仕入日, '') <> '' THEN 翌月末本部最終仕入単価 ELSE 0 END) END) as 本部単価"
    xSql = xSql & ",(CASE WHEN '" & agstrP_TargetYM & "' <=年月 "           '-- 処理年月…Varchar(7)
    xSql = xSql & " THEN (CASE WHEN ISNULL(当月末最終仕入日, '') <> '' THEN 当月末最終仕入単価     ELSE 0 END) ELSE (CASE WHEN ISNULL(翌月末最終仕入日, '') <> '' THEN 翌月末最終仕入単価     ELSE 0 END) END) as 店舗単価"
    xSql = xSql & ", 企業CD,店舗CD,企業食材CD FROM G_在庫F"
    xSql = xSql & " WHERE 部門CD=" & agintP_BumonCd & ") as WK"             '-- 部門CD…Numeric(4, 0)
    xSql = xSql & " WHERE WK.企業CD = " & agintP_KigyoCd & " "              '-- 企業CD…Numeric(8, 0)
    xSql = xSql & "   AND WK.店舗CD = " & agintP_TenpoCd & " "              '-- 店舗CD…Numeric(4, 0)
    If vKigyoSyokuzaiCd <> "" Then
        xSql = xSql & "   AND WK.企業食材CD = '" & vKigyoSyokuzaiCd & "' "  '-- 企業食材CD…Varchar(13)
    Else
        xSql = xSql & "   AND WK.企業食材CD = '" & agstrP_KeyCd & "' "      '-- 企業食材CD/ﾒﾆｭｰCD…Varchar(20)
    End If

    'SQL実行
    If cAdoExecSql(xSql, False) = False Then
        'ログ出力
        Call csPutLog(xModuleNm, dbErrDescription, agstrP_LogFileNm)
        Exit Function
    End If
    
    cfP_CreateJidouSeisanFFromZaiko = True

End Function

Public Function cfP_GetTmpRecipe(ByVal vMenuHanKbn As Integer, _
                                 ByVal vJidouInOutKbn As Integer, _
                                 ByRef rCnt As Long, _
                                 ByRef rData() As String) As Boolean
'************************************************************************
'*  関数名　　: Function cfGetTmpRecipe()
'*  版数　　　: 001
'*  機能概要　: TMP_レシピ展開_メニュー・TMP_レシピ展開_半製品の取得
'*  引数　　　: vMenuHanKbn      ： メニュー・半製品区分(1:半製品/2:メニュー)
'*  　　　　　: vJidouInOutKbn   ： (自動)入出庫区分(1:自動生産入庫/2:自動生産出庫/3:出庫/4:自動生産入庫+出庫)
'*  　　　　　: rCnt             ： データ件数
'*  　　　　　: rData            ： データ(配列)
'*  戻り値　　: True : 正常 False : 異常
'*  備考　　　:
'*  更新履歴　: 2013/12/11 Rev 13.12.11 新規作成 by 福岡
'************************************************************************
    Dim xModuleNm As String
    
    Dim xSql As String
    
    cfP_GetTmpRecipe = False

    xModuleNm = "cfP_GetTmpRecipe"

    xSql = xSql & "SELECT "
    xSql = xSql & "  企業食材CD "
    xSql = xSql & ", 半製品区分 "
    xSql = xSql & ", ロス管理区分 "
    xSql = xSql & ", 配送部門設定区分 "
    xSql = xSql & ", SUM(食材利用量) "
    xSql = xSql & ", 階層番号 "
    xSql = xSql & ", 上位半製品CD1 "
    xSql = xSql & ", 上位半製品CD2 "
    xSql = xSql & "FROM "
    xSql = xSql & "  " & cfGetRecipeTableNm(vMenuHanKbn) & " "
    xSql = xSql & "WHERE 企業CD                                  = " & agintP_KigyoCd & " "         '-- 企業CD…Numeric(8, 0)
    xSql = xSql & "  AND 店舗CD                                  = " & agintP_TenpoCd & " "         '-- 店舗CD…Numeric(4, 0)
    xSql = xSql & "  AND " & cfGetRecipeColmnNm(vMenuHanKbn) & " = '" & agstrP_KeyCd & "' "         '-- ﾒﾆｭｰCD/企業食材CD…Varchar(20)
    xSql = xSql & "  AND 開始日                                 <= '" & agstrP_TargetDate & "' "    '-- 処理日…Varchar(10)
    xSql = xSql & "  AND 終了日                                 >  '" & agstrP_TargetDate & "' "    '-- 処理日…Varchar(10)

    Select Case CInt(vJidouInOutKbn)
    Case G_CON_INOUT_NYUK
        xSql = xSql & "  AND 自動生産入庫対象ﾌﾗｸﾞ                = 1 "  '-- 自動生産入庫対象ﾌﾗｸﾞ…Numeric(1, 0)
    Case G_CON_INOUT_SYUK
        xSql = xSql & "  AND 自動生産出庫対象ﾌﾗｸﾞ                = 1 "  '-- 自動生産出庫対象ﾌﾗｸﾞ…Numeric(1, 0)
    Case G_CON_SYUKO
        xSql = xSql & "  AND 出庫対象ﾌﾗｸﾞ                        = 1 "  '-- 出庫対象ﾌﾗｸﾞ…Numeric(1, 0)
    Case G_CON_SYUKO_SYUK
        xSql = xSql & "  AND (自動生産出庫対象ﾌﾗｸﾞ               = 1 "  '-- 自動生産出庫対象ﾌﾗｸﾞ…Numeric(1, 0)
        xSql = xSql & "   OR  出庫対象ﾌﾗｸﾞ                       = 1) " '-- 出庫対象ﾌﾗｸﾞ…Numeric(1, 0)
    End Select
    xSql = xSql & "GROUP BY "
    xSql = xSql & "  企業食材CD "
    xSql = xSql & ", 半製品区分 "
    xSql = xSql & ", ロス管理区分 "
    xSql = xSql & ", 配送部門設定区分 "
    xSql = xSql & ", 階層番号 "
    xSql = xSql & ", 上位半製品CD1 "
    xSql = xSql & ", 上位半製品CD2 "

    'SQL実行
    Select Case cDaoSel2Mem(xSql, rData)
    Case SQL_NG
        'ログ出力
        Call csPutLog(xModuleNm, dbErrDescription, agstrP_LogFileNm)
        Exit Function
    Case SQL_DATA_NONE
        rCnt = 0
    Case Else
        rCnt = UBound(rData, 2) + 1
    End Select

    cfP_GetTmpRecipe = True

End Function

Public Function cfP_ChkTankaSetZaikoF(ByVal vSyokuCd As String, _
                                      ByRef rData As String) As Boolean
'************************************************************************
'*  関数名　　: Function cfP_ChkTankaSetZaikoF()
'*  版数　　　: 001
'*  機能概要　: G_在庫Fの存在チェック(最終仕入単価設定済)
'*  引数　　　: vSyokuCd                 ： 企業食材CD
'*      　　　: rData                    ： 企業CD
'*  戻り値　　: True : 正常 False : 異常
'*  備考　　　:
'*  更新履歴　: 2013/12/11 Rev 13.12.11 新規作成 by 福岡
'************************************************************************
    Dim xModuleNm As String
    
    Dim xSql As String
    
    Dim xData() As String
    
    cfP_ChkTankaSetZaikoF = False

    xModuleNm = "cfP_ChkTankaSetZaikoF"
    
    xSql = ""
    xSql = xSql & "SELECT 企業CD "
    xSql = xSql & "FROM "
    xSql = xSql & "  G_在庫F "
    xSql = xSql & "WHERE 企業CD     = " & agintP_KigyoCd & " "          '-- 企業CD…Numeric(8, 0)
    xSql = xSql & "  AND 店舗CD     = " & agintP_TenpoCd & " "          '-- 店舗CD…Numeric(4, 0)
    xSql = xSql & "  AND 部門CD     = " & agintP_BumonCd & " "          '-- 部門CD…Numeric(4, 0)
    xSql = xSql & "  AND 企業食材CD = '" & vSyokuCd & "' "              '-- 企業食材CD…Varchar(13)
    xSql = xSql & "  AND (CASE WHEN '" & agstrP_TargetYM & "' <=年月"   '-- 処理年月…Varchar(7)
    xSql = xSql & "       THEN ISNULL(当月末最終仕入日, '') ELSE ISNULL(翌月末最終仕入日, '') END) <> '' "

    'SQL実行
    Select Case cDaoSel2Mem(xSql, xData)
    Case SQL_NG
        'ログ出力
        Call csPutLog(xModuleNm, dbErrDescription, agstrP_LogFileNm)
        Exit Function
    Case SQL_DATA_NONE
        rData = ""
    Case Else
        rData = xData(0, 0)
    End Select

    cfP_ChkTankaSetZaikoF = True

End Function

Public Function cfP_ChkJidouSeisanF(ByVal vExecKbn As Integer, _
                                    ByVal vInOutKbn As Integer, _
                                    ByVal vSyokuCd As String, _
                                    ByRef rData As String) As Boolean
'************************************************************************
'*  関数名　　: Function cfP_ChkJidouSeisanF()
'*  版数　　　: 001
'*  機能概要　: G_自動生産Fの存在チェック
'*  引数　　　: vExecKbn         ： 実行区分
'*  　　　　　: vInOutKbn        ： 入出庫区分
'*  　　　　　: vSyokuCd         ： 企業食材CD
'*  　　　　　: rData            ： 企業CD
'*  戻り値　　: True : 正常 False : 異常
'*  備考　　　:
'*  更新履歴　: 2013/12/11 Rev 13.12.11 新規作成 by 福岡
'************************************************************************
    Dim xModuleNm As String
    
    Dim xSql As String
    Dim xSqlWhere As String
    
    Dim xData() As String
    
    cfP_ChkJidouSeisanF = False

    xModuleNm = "cfP_ChkJidouSeisanF"

    xSql = ""
    xSql = xSql & "SELECT JIDOU.企業CD "
    xSql = xSql & "FROM " & cfGetJidouTableNm(vExecKbn) & " JIDOU "

    ' G_自動生産FとWHERE句作成
    Call csP_MakeSqlWhereJidou(vExecKbn, xSqlWhere)

    xSql = xSql & xSqlWhere
    
    ' その他条件
    If vInOutKbn <> 9 Then
        xSql = xSql & "     AND JIDOU.入出庫区分 = " & vInOutKbn & " "  '-- 入出庫区分…Numeric(1, 0)
    End If
    
    If vSyokuCd <> "" Then
        xSql = xSql & " AND JIDOU.企業食材CD = '" & vSyokuCd & "' "     '-- 企業食材CD…Varchar(13)
    End If

    'SQL実行
    Select Case cDaoSel2Mem(xSql, xData)
    Case SQL_NG
        'ログ出力
        Call csPutLog(xModuleNm, dbErrDescription, agstrP_LogFileNm)
        Exit Function
    Case SQL_DATA_NONE
        rData = ""
    Case Else
        rData = xData(0, 0)
    End Select

    cfP_ChkJidouSeisanF = True

End Function

Public Function cfP_ChkSyukkooF(ByVal vKigyoSyokuzaiCd As String, _
                                ByRef rData As String) As Boolean
'************************************************************************
'*  関数名　　: Function cfP_ChkSyukkooF()
'*  版数　　　: 001
'*  機能概要　: G_出庫Fの存在チェック
'*  引数　　　: vKigyoSyokuzaiCd         ： 企業食材CD
'*  　　　　　: rData                    ： 企業CD
'*  戻り値　　: True : 正常 False : 異常
'*  備考　　　:
'*  更新履歴　: 2013/12/11 Rev 13.12.11 新規作成 by 福岡
'************************************************************************
    Dim xModuleNm As String
    
    Dim xSql As String
    
    Dim xData() As String
    
    cfP_ChkSyukkooF = False

    xModuleNm = "cfP_ChkSyukkooF"
    
    xSql = ""
    xSql = xSql & "SELECT 企業CD "
    xSql = xSql & "FROM "
    xSql = xSql & "  G_出庫F "
    xSql = xSql & "WHERE 企業CD     = " & agintP_KigyoCd & " "      '-- 企業CD…Numeric(8, 0)
    xSql = xSql & "  AND 店舗CD     = " & agintP_TenpoCd & " "      '-- 店舗CD…Numeric(4, 0)
    xSql = xSql & "  AND 部門CD     = " & agintP_BumonCd & " "      '-- 部門CD…Numeric(4, 0)
    xSql = xSql & "  AND 出庫日     = '" & agstrP_TargetDate & "' " '-- 処理日…Varchar(10)
    xSql = xSql & "  AND 出庫区分   = 2 "                           '-- 出庫区分…Numeric(1, 0) 2(生産出庫)
    xSql = xSql & "  AND 企業食材CD = '" & vKigyoSyokuzaiCd & "' "  '-- 企業食材CD…Varchar(13)
    xSql = xSql & "  AND ﾒﾆｭｰCD     = '' "                          ' 空文字

    'SQL実行
    Select Case cDaoSel2Mem(xSql, xData)
    Case SQL_NG
        'ログ出力
        Call csPutLog(xModuleNm, dbErrDescription, agstrP_LogFileNm)
        Exit Function
    Case SQL_DATA_NONE
        rData = ""
    Case Else
        rData = xData(0, 0)
    End Select

    cfP_ChkSyukkooF = True

End Function

Public Function cfP_ChkSeisanNyuukoF(ByVal vKigyoSyokuzaiCd As String, _
                                     ByRef rData As String) As Boolean
'************************************************************************
'*  関数名　　: Function cfP_ChkSeisanNyuukoF()
'*  版数　　　: 001
'*  機能概要　: G_生産入庫Fの存在チェック
'*  引数　　　: vKigyoSyokuzaiCd         ： 企業食材CD
'*  　　　　　: rData                    ： 企業CD
'*  戻り値　　: True : 正常 False : 異常
'*  備考　　　:
'*  更新履歴　: 2013/12/11 Rev 13.12.11 新規作成 by 福岡
'************************************************************************
    Dim xModuleNm As String
    
    Dim xSql As String
    
    Dim xData() As String
    
    cfP_ChkSeisanNyuukoF = False

    xModuleNm = "cfP_ChkSeisanNyuukoF"
    
    xSql = ""
    xSql = xSql & "SELECT 企業CD "
    xSql = xSql & "FROM "
    xSql = xSql & "  G_生産入庫F "
    xSql = xSql & "WHERE 企業CD     = " & agintP_KigyoCd & " "      '-- 企業CD…Numeric(8, 0)
    xSql = xSql & "  AND 店舗CD     = " & agintP_TenpoCd & " "      '-- 店舗CD…Numeric(4, 0)
    xSql = xSql & "  AND 部門CD     = " & agintP_BumonCd & " "      '-- 部門CD…Numeric(4, 0)
    xSql = xSql & "  AND 生産日     = '" & agstrP_TargetDate & "' " '-- 処理日…Varchar(10)
    xSql = xSql & "  AND 企業食材CD = '" & vKigyoSyokuzaiCd & "' "  '-- 企業食材CD…Varchar(13)
    
    'SQL実行
    Select Case cDaoSel2Mem(xSql, xData)
    Case SQL_NG
        'ログ出力
        Call csPutLog(xModuleNm, dbErrDescription, agstrP_LogFileNm)
        Exit Function
    Case SQL_DATA_NONE
        rData = ""
    Case Else
        rData = xData(0, 0)
    End Select

    cfP_ChkSeisanNyuukoF = True

End Function

Public Function cfP_ChkZaikoF(ByVal vKigyoSyokuzaiCd As String, _
                              ByRef rData As String) As Boolean
'************************************************************************
'*  関数名　　: Function cfP_ChkZaikoF_Param()
'*  版数　　　: 001
'*  機能概要　: G_在庫Fの存在チェック
'*  引数　　　: vKigyoSyokuzaiCd         ： 企業食材CD
'*  　　　　　: rData                    ： 企業CD
'*  戻り値　　: True : 正常 False : 異常
'*  備考　　　:
'*  更新履歴　: 2013/12/11 Rev 13.12.11 新規作成 by 福岡
'************************************************************************
    Dim xModuleNm As String
    
    Dim xSql As String
    
    Dim xData() As String
    
    cfP_ChkZaikoF = False

    xModuleNm = "cfP_ChkZaikoF"

    xSql = ""
    xSql = xSql & "SELECT 企業CD "
    xSql = xSql & "FROM "
    xSql = xSql & "  G_在庫F "
    xSql = xSql & "WHERE 企業CD     = " & agintP_KigyoCd & " "      '-- 企業CD…Numeric(8, 0)
    xSql = xSql & "  AND 店舗CD     = " & agintP_TenpoCd & " "      '-- 店舗CD…Numeric(4, 0)
    xSql = xSql & "  AND 部門CD     = " & agintP_BumonCd & " "      '-- 部門CD…Numeric(4, 0)
    xSql = xSql & "  AND 企業食材CD = '" & vKigyoSyokuzaiCd & "' "  '-- 企業食材CD…Varchar(13)

    'SQL実行
    Select Case cDaoSel2Mem(xSql, xData)
    Case SQL_NG
        'ログ出力
        Call csPutLog(xModuleNm, dbErrDescription, agstrP_LogFileNm)
        Exit Function
    Case SQL_DATA_NONE
        rData = ""
    Case Else
        rData = xData(0, 0)
    End Select

    cfP_ChkZaikoF = True

End Function

Public Function cfP_CreateSeisanNyuukoF(ByVal vExecKbn As Integer, _
                                        ByVal vSyokuCd As String) As Boolean
'************************************************************************
'*  関数名　　: Function cfP_CreateSeisanNyuukoF_Param()
'*  版数　　　: 001
'*  機能概要　: G_生産入庫Fの登録
'*  引数　　　: vExecKbn         ： 実行区分
'*      　　　: vSyokuCd         ： 企業食材CD
'*  戻り値　　: True : 正常 False : 異常
'*  備考　　　:
'*  更新履歴　: 2013/12/11 Rev 13.12.11 新規作成 by 福岡
'************************************************************************
    Dim xModuleNm As String
    
    Dim xSql As String
    Dim xSqlWhere As String

    cfP_CreateSeisanNyuukoF = False

    xModuleNm = "cfP_CreateSeisanNyuukoF"

    ' ■ G_生産入庫Fの登録
    xSql = ""
    xSql = xSql & "INSERT INTO G_生産入庫Ｆ ( "
    xSql = xSql & "  企業CD "
    xSql = xSql & ", 店舗CD "
    xSql = xSql & ", 部門CD "
    xSql = xSql & ", 生産日 "
    xSql = xSql & ", 生産区分 "
    xSql = xSql & ", 企業食材CD "
    xSql = xSql & ", 入庫数量 "
    xSql = xSql & ", 入庫金額 "
    xSql = xSql & ", 入庫単価 "
    xSql = xSql & ", 入庫本部単価 "
    xSql = xSql & ", ﾕｰｻﾞID "
    xSql = xSql & ", 更新日付 "
    xSql = xSql & ") "
    xSql = xSql & "SELECT "
    xSql = xSql & "  企業CD "
    xSql = xSql & ", " & cfGetJidouTenpoCdNm(vExecKbn)
    xSql = xSql & ", " & cfGetJidouBumonCdNm(vExecKbn)
    xSql = xSql & ", " & cfGetJidouDateNm(vExecKbn)
    xSql = xSql & ", 0 "    '0(自動)
    xSql = xSql & ", 企業食材CD "
    xSql = xSql & ", 数量 "
    xSql = xSql & ", 金額 "
    xSql = xSql & ", 単価 "
    xSql = xSql & ", 本部単価 "
    xSql = xSql & ", '" & agstrP_UserId & "' "
    xSql = xSql & ", '" & agstrP_UpdDate & "' "
    xSql = xSql & "FROM " & cfGetJidouTableNm(vExecKbn) & " JIDOU "

    ' G_自動生産FとWHERE句作成
    Call csP_MakeSqlWhereJidou(vExecKbn, xSqlWhere)

    xSql = xSql & xSqlWhere
    
    ' その他条件
    xSql = xSql & "     AND JIDOU.入出庫区分 = 1 "                  '-- 入出庫区分…Numeric(1, 0)
    
    If vSyokuCd <> "" Then
        xSql = xSql & " AND JIDOU.企業食材CD = '" & vSyokuCd & "' " '-- 企業食材CD…Varchar(13)
    End If

    'SQL実行
    If cAdoExecSql(xSql, False) = False Then
        'ログ出力
        Call csPutLog(xModuleNm, dbErrDescription, agstrP_LogFileNm)
        Exit Function
    End If

    cfP_CreateSeisanNyuukoF = True

End Function

Public Function cfP_CreateSyukkoF(ByVal vExecKbn As Integer, _
                                  ByVal vSyokuCd As String) As Boolean
'************************************************************************
'*  関数名　　: Function cfP_CreateSyukkoF()
'*  版数　　　: 001
'*  機能概要　: G_出庫Fの登録
'*  引数　　　: vExecKbn         ： 実行区分
'*      　　　: vSyokuCd         ： 企業食材CD
'*  戻り値　　: True : 正常 False : 異常
'*  備考　　　:
'*  更新履歴　: 2013/12/11 Rev 13.12.11 新規作成 by 福岡
'************************************************************************
    Dim xModuleNm As String
    
    Dim xSql As String
    Dim xSqlWhere As String

    cfP_CreateSyukkoF = False

    xModuleNm = "cfP_CreateSyukkoF"

    ' ■ G_出庫Fの登録
    xSql = ""
    xSql = xSql & "INSERT INTO G_出庫F ( "
    xSql = xSql & "  企業CD "
    xSql = xSql & ", 店舗CD "
    xSql = xSql & ", 部門CD "
    xSql = xSql & ", 出庫日 "
    xSql = xSql & ", 出庫区分 "
    xSql = xSql & ", メニューCD "
    xSql = xSql & ", 企業食材CD "
    xSql = xSql & ", 出庫数量 "
    xSql = xSql & ", 出庫金額 "
    xSql = xSql & ", 出庫単価 "
    xSql = xSql & ", ﾕｰｻﾞID "
    xSql = xSql & ", 更新日付 "
    xSql = xSql & ") "
    xSql = xSql & "SELECT "
    xSql = xSql & "  企業CD "
    xSql = xSql & ", " & cfGetJidouTenpoCdNm(vExecKbn)
    xSql = xSql & ", " & cfGetJidouBumonCdNm(vExecKbn)
    xSql = xSql & ", " & cfGetJidouDateNm(vExecKbn)
    xSql = xSql & ", 2 "    '-- 入出庫区分…Numeric(1, 0) 2(生産出庫)
    xSql = xSql & ", '' "   '-- メニューCD…Varchar(20) 空文字
    xSql = xSql & ", 企業食材CD "
    xSql = xSql & ", 数量 "
    xSql = xSql & ", 金額 "
    xSql = xSql & ", 単価 "
    xSql = xSql & ", '" & agstrP_UserId & "' "
    xSql = xSql & ", '" & agstrP_UpdDate & "' "
    xSql = xSql & "FROM " & cfGetJidouTableNm(vExecKbn) & " JIDOU "

    ' G_自動生産FとWHERE句作成
    Call csP_MakeSqlWhereJidou(vExecKbn, xSqlWhere)

    xSql = xSql & xSqlWhere
    
    ' その他条件
    xSql = xSql & "     AND JIDOU.入出庫区分 = 2 "                  '-- 入出庫区分…Numeric(1, 0)
    
    If vSyokuCd <> "" Then
        xSql = xSql & " AND JIDOU.企業食材CD = '" & vSyokuCd & "' " '-- 企業食材CD…Varchar(13)
    End If

    'SQL実行
    If cAdoExecSql(xSql, False) = False Then
        'ログ出力
        Call csPutLog(xModuleNm, dbErrDescription, agstrP_LogFileNm)
        Exit Function
    End If

    cfP_CreateSyukkoF = True

End Function

Public Function cfP_CreateZaikoF(ByVal vExecKbn As Integer, _
                                 ByVal vSyokuCd As String, _
                                 ByVal vInOutKbn As Integer) As Boolean
'************************************************************************
'*  関数名　　: Function cfP_CreateZaikoF()
'*  版数　　　: 001
'*  機能概要　: G_在庫Fの登録
'*  引数　　　: vExecKbn         ： 実行区分
'*      　　　: vSyokuCd         ： 企業食材CD
'*  　　　　　: vInOutKbn        ： 入出庫区分(1:入庫 / 2:出庫)
'*  戻り値　　: True : 正常 False : 異常
'*  備考　　　:
'*  更新履歴　: 2013/12/11 Rev 13.12.11 新規作成 by 福岡
'************************************************************************
    Dim xModuleNm As String
    
    Dim xSql As String
    Dim xSqlWhere As String
    
    Dim xTargetMonth As String  '当月 / 翌月

    cfP_CreateZaikoF = False

    xModuleNm = "cfP_CreateZaikoF"

    ' G_在庫Fの登録時に使用する対象月
    If agintP_MonthFlg = 0 Then
        xTargetMonth = "当月"
    Else
        xTargetMonth = "翌月"
    End If

    ' ■ G_在庫Fの登録
    xSql = ""
    xSql = xSql & "INSERT INTO G_在庫F ( "
    xSql = xSql & "  企業CD "
    xSql = xSql & ", 店舗CD "
    xSql = xSql & ", 部門CD "
    xSql = xSql & ", 企業食材CD "
    xSql = xSql & ", 年月 "
    xSql = xSql & ", 現在庫数 "
    xSql = xSql & ", 現在庫金額 "
    xSql = xSql & ", 現移動平均単価 "
    If CInt(vInOutKbn) = G_CON_INOUT_NYUK Then
        xSql = xSql & ", " & xTargetMonth & "末最終仕入日 "
    End If
    xSql = xSql & ", 当月末最終仕入単価 "
    xSql = xSql & ", 当月末本部最終仕入単価 "
    xSql = xSql & ", 翌月末最終仕入単価 "
    xSql = xSql & ", 翌月末本部最終仕入単価 "
    If CInt(vInOutKbn) = G_CON_INOUT_NYUK Then
        xSql = xSql & ", " & xTargetMonth & "生産入庫数 "
        xSql = xSql & ", " & xTargetMonth & "生産入庫金額 "
    Else
        xSql = xSql & ", " & xTargetMonth & "生産出庫数 "
        xSql = xSql & ", " & xTargetMonth & "生産出庫金額 "
    End If
    xSql = xSql & ", ﾕｰｻﾞID "
    xSql = xSql & ", 更新日付 "
    xSql = xSql & ") "
    xSql = xSql & "SELECT "
    xSql = xSql & "  企業CD "
    xSql = xSql & ", " & cfGetJidouTenpoCdNm(vExecKbn)
    xSql = xSql & ", " & cfGetJidouBumonCdNm(vExecKbn)
    xSql = xSql & ", 企業食材CD "
    xSql = xSql & ", '" & agstrP_ZaikoYM & "' " '-- 在庫年月 …Varchar(7)
    xSql = xSql & ", 数量 "
    If CInt(vInOutKbn) = G_CON_INOUT_SYUK Then
        xSql = xSql & " * -1 "
    End If
    xSql = xSql & ", 金額 "
    If CInt(vInOutKbn) = G_CON_INOUT_SYUK Then
        xSql = xSql & " * -1 "
    End If
    xSql = xSql & ", 単価 "
    If CInt(vInOutKbn) = G_CON_INOUT_NYUK Then
        xSql = xSql & ", " & cfGetJidouDateNm(vExecKbn)
    End If
    xSql = xSql & ", 単価 "
    xSql = xSql & ", 本部単価 "
    xSql = xSql & ", 単価 "
    xSql = xSql & ", 本部単価 "
    xSql = xSql & ", 数量 "
    xSql = xSql & ", 金額 "
    xSql = xSql & ", '" & agstrP_UserId & "' "
    xSql = xSql & ", '" & agstrP_UpdDate & "' "
    
    xSql = xSql & "FROM " & cfGetJidouTableNm(vExecKbn) & " JIDOU "

    ' G_自動生産FとWHERE句作成
    Call csP_MakeSqlWhereJidou(vExecKbn, xSqlWhere)

    xSql = xSql & xSqlWhere
    
    ' その他条件
    xSql = xSql & "     AND JIDOU.入出庫区分 = " & vInOutKbn & " "  '-- 入出庫区分…Numeric(1, 0)
    
    If vSyokuCd <> "" Then
        xSql = xSql & " AND JIDOU.企業食材CD = '" & vSyokuCd & "' " '-- 企業食材CD…Varchar(13)
    End If

    'SQL実行
    If cAdoExecSql(xSql, False) = False Then
        'ログ出力
        Call csPutLog(xModuleNm, dbErrDescription, agstrP_LogFileNm)
        Exit Function
    End If

    cfP_CreateZaikoF = True

End Function

Public Function cfP_UpdateJidouSeisanF(ByVal vExecKbn As Integer, _
                                       ByVal vInOutKbn As Integer, _
                                       ByVal vSyokuCd As String, _
                                       ByVal vSyokuCnt As String) As Boolean
'************************************************************************
'*  関数名　　: Function cfP_UpdateJidouSeisanF()
'*  版数　　　: 001
'*  機能概要　: G_自動生産Fの更新
'*  引数　　　: vExecKbn         ： 実行区分
'*  　　　　　: vInOutKbn        ： 入出庫区分
'*  　　　　　: vSyokuCd         ： 企業食材CD
'*  　　　　　: vSyokuCnt        ： 食材使用量
'*  戻り値　　: True : 正常 False : 異常
'*  備考　　　:
'*  更新履歴　: 2013/12/11 Rev 13.12.11 新規作成 by 福岡
'************************************************************************
    Dim xModuleNm As String
    
    Dim xSql As String
    Dim xSqlWhere As String

    cfP_UpdateJidouSeisanF = False

    xModuleNm = "cfP_UpdateJidouSeisanF"

    ' ■ G_自動生産Fを更新
    xSql = ""
    xSql = xSql & "UPDATE JIDOU "
    xSql = xSql & "SET "
    If CInt(vExecKbn) <> G_CON_EXEC_SHAI Then
        xSql = xSql & "  JIDOU.数量     = CAST(JIDOU.数量 AS DECIMAL(19,9)) + ROUND(CAST(" & vSyokuCnt & " AS DECIMAL(19,9)) * CAST(" & agstrP_SyoriSu & " AS DECIMAL(19,9)), 3) "                                                  '-- 食材使用量…Money, 数量…Money
        xSql = xSql & ", JIDOU.金額     = CAST(JIDOU.金額 AS DECIMAL(19,9)) + ROUND(CAST(JIDOU.単価 AS DECIMAL(19,9)) * ROUND(CAST(" & vSyokuCnt & " AS DECIMAL(19,9)) * CAST(" & agstrP_SyoriSu & " AS DECIMAL(19,9)), 3), 0) "    '-- 食材使用量…Money, 数量…Money
    Else
        xSql = xSql & "  JIDOU.廃棄数量     = CAST(JIDOU.廃棄数量 AS DECIMAL(19,9)) + ROUND(CAST(" & vSyokuCnt & " AS DECIMAL(19,9)) * CAST(" & agstrP_SyoriSu & " AS DECIMAL(19,9)), 3) "                                          '-- 食材使用量…Money, 数量…Money
        xSql = xSql & ", JIDOU.廃棄金額     = CAST(JIDOU.廃棄金額 AS DECIMAL(19,9)) + ROUND(CAST(JIDOU.廃棄単価 AS DECIMAL(19,9)) * ROUND(CAST(" & vSyokuCnt & " AS DECIMAL(19,9)) * CAST(" & agstrP_SyoriSu & " AS DECIMAL(19,9)), 3), 0) "    '-- 食材使用量…Money, 数量…Money
    End If
    xSql = xSql & ", ﾕｰｻﾞID   = '" & agstrP_UserId & "' "
    xSql = xSql & ", 更新日付 = '" & agstrP_UpdDate & "' "
    xSql = xSql & "FROM " & cfGetJidouTableNm(vExecKbn) & " JIDOU "

    ' G_自動生産FとWHERE句作成
    Call csP_MakeSqlWhereJidou(vExecKbn, xSqlWhere)

    xSql = xSql & xSqlWhere
    
    ' その他条件
    If vInOutKbn <> 9 Then
        xSql = xSql & "     AND JIDOU.入出庫区分 = " & vInOutKbn & " "  '-- 入出庫区分…Numeric(1, 0)
    End If
    
    If vSyokuCd <> "" Then
        xSql = xSql & " AND JIDOU.企業食材CD = '" & vSyokuCd & "' "     '-- 企業食材CD…Varchar(13)
    End If
    
    'SQL実行
    If cAdoExecSql(xSql, False) = False Then
        'ログ出力
        Call csPutLog(xModuleNm, dbErrDescription, agstrP_LogFileNm)
        Exit Function
    End If

    cfP_UpdateJidouSeisanF = True

End Function

Private Sub csP_MakeSqlInsertIntoJidou(ByVal vExecKbn As Integer, _
                                       ByRef rSqlInsertInto As String)
'************************************************************************
'*  関数名　　: Sub csP_MakeSqlInsertIntoJidou()
'*  機能概要　: 自動生産FへのINSERT SELECT句(INSERT部)を作成する
'*  引数　　　: vExecKbn         ： 実行区分
'*            : rSqlInsertInto   ： 自動生産FへのINSERT INTO句
'*  備考　　　:
'*  更新履歴　: 2013/12/11 Rev 13.12.11 新規作成 by 福岡
'*            : Rev 14.11.13 『G_出庫F』、『G_自動生産F_振替』へのキー項目追加対応 by 鈴木
'************************************************************************
    Dim xSql As String

    xSql = ""

    Select Case CInt(vExecKbn)
    Case G_CON_EXEC_HURI
        xSql = xSql & "  G_自動生産F_振替 ( "
        xSql = xSql & "  企業CD "
        xSql = xSql & ", 振替元店舗CD "
        xSql = xSql & ", 振替元部門CD "
        xSql = xSql & ", 振替先店舗CD "
        xSql = xSql & ", 振替先部門CD "
        xSql = xSql & ", 振替日 "
        xSql = xSql & ", 科目CD "
        xSql = xSql & ", 管理番号 "
        xSql = xSql & ", 振替伝票番号 "
        xSql = xSql & ", 行番号 "
        xSql = xSql & ", 枝番号 "
        xSql = xSql & ", 半製品企業食材CD "
        xSql = xSql & ", 入出庫区分 "
        xSql = xSql & ", 企業食材CD "
        xSql = xSql & ", 数量 "
        xSql = xSql & ", 金額 "
        xSql = xSql & ", 単価 "
        xSql = xSql & ", 本部単価 "
        xSql = xSql & ", ﾕｰｻﾞID "
        xSql = xSql & ", 更新日付 "
        xSql = xSql & ") "
    End Select
    
    rSqlInsertInto = xSql
End Sub

Private Sub csP_MakeSqlInsertSelectJidou(ByVal vExecKbn, _
                                         ByVal vInOutKbn, _
                                         ByVal vSyokuCd, _
                                         ByRef rSqlInsertSelect)
'************************************************************************
'*  関数名　　: Sub csP_MakeSqlInsertIntoJidou()
'*  機能概要　: 自動生産FへのINSERT SELECT句(SELECT部)を作成する
'*  引数　　　: vExecKbn         ： 実行区分
'*            : rSqlInsertSelect ： 入出庫区分
'*            : vSyokuCd         ： 企業食材CD
'*            : rSqlInsertSelect ： 自動生産FへのINSERT SELECT句
'*  備考　　　:
'*  更新履歴　: 2013/12/11 Rev 13.12.11 新規作成 by 福岡
'*            : Rev 14.11.13 『G_出庫F』、『G_自動生産F_振替』へのキー項目追加対応 by 鈴木
'************************************************************************
    Dim xSql As String

    xSql = ""

    Select Case CInt(vExecKbn)
    Case G_CON_EXEC_HURI
        xSql = xSql & "  " & agintP_KigyoCd & " "       '-- 企業CD…Numeric(8, 0)
        xSql = xSql & ", " & agintP_TenpoCd & " "       '-- 振替元店舗CD…Numeric(4, 0)
        xSql = xSql & ", " & agintP_BumonCd & " "       '-- 振替元部門CD…Numeric(4, 0)
        xSql = xSql & ", " & agintP_TenpoCdSaki & " "   '-- 振替先店舗CD…Numeric(4, 0)
        xSql = xSql & ", " & agintP_BumonCdSaki & " "   '-- 振替先部門CD…Numeric(4, 0)
        xSql = xSql & ", '" & agstrP_TargetDate & "' "  '-- 振替日…Varchar(10)
        xSql = xSql & ", " & agintP_KamokuCd & " "      '-- 科目CD…Numeric(4, 0)
        xSql = xSql & ", " & agintP_KanriNo & " "       '-- 管理番号…Varchar(10)
        xSql = xSql & ", " & agintP_DenpyoNo & " "      '-- 振替伝票番号…Numeric(8, 0)
        xSql = xSql & ", " & agintP_GyoNo & " "         '-- 行番号…Numeric(2, 0)
        xSql = xSql & ", " & agintP_EdaNo & " "         '-- 枝番号…Numeric(2, 0)
        xSql = xSql & ", '" & agstrP_KeyCd & "' "       '-- 半製品企業食材CD…Varchar(13)
        xSql = xSql & ", " & vInOutKbn & " "            '-- 入出庫区分…Numeric(1, 0)
        If vSyokuCd <> "" Then
            xSql = xSql & ", '" & vSyokuCd & "' "       '-- 企業食材CD…Varchar(13)
        Else
            xSql = xSql & ", '" & agstrP_KeyCd & "' "   '-- 企業食材CD…Varchar(13)
        End If
    End Select
    
    rSqlInsertSelect = xSql
End Sub

Private Sub csP_MakeSqlJoinJidou(ByVal vExecKbn As Integer, _
                                 ByVal vUpdTblKbn As Integer, _
                                 ByRef rSqlJoin As String)
'************************************************************************
'*  関数名　　: Function csP_MakeSqlJoinJidou()
'*  機能概要　: 自動生産FとのJOIN句を作成する
'*  引数　　　: vExecKbn         ： 実行区分
'*            : vUpdTblKbn       ： 更新のためJOINするメインテーブル
'*            : rSqlJoin         ： 自動生産FとのJOIN句
'*  備考　　　:
'*  更新履歴　: 2013/12/11 Rev 13.12.11 新規作成 by 福岡
'************************************************************************
    Dim xSql As String
    Dim xDateColmnName As String

    xSql = ""

    Select Case vUpdTblKbn
    Case G_CON_UPDTBL_S_NYU
        xDateColmnName = "生産日"
    Case G_CON_UPDTBL_SYUKO
        xDateColmnName = "出庫日"
    End Select
    
    Select Case vExecKbn
    '振替入力
    Case G_CON_EXEC_HURI
        xSql = xSql & "LEFT JOIN G_自動生産F_振替 JIDOU "
        xSql = xSql & "   ON MAIN.企業CD     = JIDOU.企業CD "
        xSql = xSql & "  AND MAIN.店舗CD     = JIDOU.振替元店舗CD "
        xSql = xSql & "  AND MAIN.部門CD     = JIDOU.振替元部門CD "
        xSql = xSql & "  AND MAIN.企業食材CD = JIDOU.企業食材CD "
        If vUpdTblKbn <> G_CON_UPDTBL_ZAIKO Then
            xSql = xSql & "  AND MAIN." & xDateColmnName & " = JIDOU.振替日 "
        End If
    End Select
    
    rSqlJoin = xSql
End Sub

Private Sub csP_MakeSqlWhereJidou(ByVal vExecKbn As Integer, _
                                  ByRef rSqlWhere As String)
'************************************************************************
'*  関数名　　: Function csP_MakeSqlJoinJidou()
'*  機能概要　: 自動生産FとのWHERE句を作成する
'*  引数　　　: vExecKbn         ： 実行区分
'*            : rSqlWhere        ： 自動生産FとのWHERE句
'*  備考　　　:
'*  更新履歴　: 2013/12/11 Rev 13.12.11 新規作成 by 福岡
'*            : Rev 14.11.13 『G_出庫F』、『G_自動生産F_振替』へのキー項目追加対応 by 鈴木
'************************************************************************
    Dim xSql As String

    xSql = ""
    
    Select Case vExecKbn
    '振替入力
    Case G_CON_EXEC_HURI
        xSql = xSql & "WHERE JIDOU.企業CD           = " & agintP_KigyoCd
        xSql = xSql & "  AND JIDOU.振替元店舗CD     = " & agintP_TenpoCd
        xSql = xSql & "  AND JIDOU.振替元部門CD     = " & agintP_BumonCd
        xSql = xSql & "  AND JIDOU.振替先店舗CD     = " & agintP_TenpoCdSaki
        xSql = xSql & "  AND JIDOU.振替先部門CD     = " & agintP_BumonCdSaki
        xSql = xSql & "  AND JIDOU.振替日           = '" & agstrP_TargetDate & "'"
        xSql = xSql & "  AND JIDOU.科目CD           = " & agintP_KamokuCd
        xSql = xSql & "  AND JIDOU.管理番号         = " & agintP_KanriNo
        xSql = xSql & "  AND JIDOU.半製品企業食材CD = '" & agstrP_KeyCd & "'"
        xSql = xSql & "  AND JIDOU.振替伝票番号     = " & agintP_DenpyoNo
        xSql = xSql & "  AND JIDOU.行番号           = " & agintP_GyoNo
        xSql = xSql & "  AND JIDOU.枝番号           = " & agintP_EdaNo
    End Select
    
    rSqlWhere = xSql
End Sub

'◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆
'　共通モジュール
'◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆

Private Sub csGetLastTanaDay(ByVal vKigyoCd As Long, _
                             ByVal vTenpoCd As Integer, _
                             ByVal vBumonCd As Integer, _
                             ByVal vSyokuCd As String, _
                             ByRef rLastTanaDay As String)
'************************************************************************
'*  関数名　　: Sub csGetLastTanaDay()
'*  版数　　　: 001
'*  機能概要　: 最新棚卸日の取得
'*  引数　　　: vKigyoCd           :  企業CD
'*      　　　: vTenpoCd           :  店舗CD
'*      　　　: vBumonCd           :  部門CD
'*      　　　: vSyokuCd           :  企業食材CD
'*      　　　: rLastTanaDay       :  最新棚卸日
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2013/12/11 Rev 13.12.11 新規作成 by 福岡
'************************************************************************
    Dim xSql As String

    ' G_棚卸Fより最新棚卸日を取得
    xSql = ""
    xSql = xSql & "      企業CD     = " & vKigyoCd & " "
    xSql = xSql & "  AND 店舗CD     = " & vTenpoCd & " "
    xSql = xSql & "  AND 部門CD     = " & vBumonCd & " "
    xSql = xSql & "  AND 企業食材CD = '" & vSyokuCd & "' "
    
    Call cDaoGetData("G_棚卸F", "ISNULL(MAX(年月日),'0000/00/00')", xSql, rLastTanaDay)
    
End Sub

Private Sub csGetMonthLastTanaDay(ByVal vKigyoCd, _
                                  ByVal vTenpoCd, _
                                  ByVal vBumonCd, _
                                  ByVal vSyokuCd, _
                                  ByVal vMonthDateF, _
                                  ByVal vMonthDateT, _
                                  ByRef rMonthLastTanaDay)
'************************************************************************
'*  関数名　　: Sub csGetMonthLastTanaDay()
'*  版数　　　: 001
'*  機能概要　: 対象月最新棚卸日の取得
'*  引数　　　: vKigyoCd           :  企業CD
'*      　　　: vTenpoCd           :  店舗CD
'*      　　　: vBumonCd           :  部門CD
'*      　　　: vSyokuCd           :  企業食材CD
'*      　　　: vMonthDateF        :  対象月度開始日
'*      　　　: vMonthDateT        :  対象月度終了日
'*      　　　: rMonthLastTanaDay  :  対象月最新棚卸日
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2013/12/11 Rev 13.12.11 新規作成 by 福岡
'************************************************************************
    Dim xSql As String
    
    ' G_棚卸Fより対象月最新棚卸日を取得
    xSql = ""
    xSql = xSql & "      企業CD     = " & vKigyoCd & " "
    xSql = xSql & "  AND 店舗CD     = " & vTenpoCd & " "
    xSql = xSql & "  AND 部門CD     = " & vBumonCd & " "
    xSql = xSql & "  AND 企業食材CD = '" & vSyokuCd & "' "
    xSql = xSql & "  AND 年月日 BETWEEN '" & vMonthDateF & "' AND '" & vMonthDateT & "' "
    
    Call cDaoGetData("G_棚卸F", "ISNULL(MAX(年月日),'0000/00/00')", xSql, rMonthLastTanaDay)
    
End Sub

