Attribute VB_Name = "cJidouseisanCommon"
'************************************************************************
'*  モジュール名    : VB6汎用関数
'*  機能概要        : 在庫処理共通
'*  備考            :
'*  更新履歴        : Rev 13.12.11 新規作成 by 福岡
'************************************************************************
Option Explicit
Option Base 0

'**************************************************************
'共通定数定義
'**************************************************************
'■■■ 実行区分 ■■■
Public Const G_CON_EXEC_HURI = 1   '振替
Public Const G_CON_EXEC_HAIK = 2   '廃棄
Public Const G_CON_EXEC_TANA = 3   '棚卸

Public Const G_CON_EXEC_NYUK = 11  'G_生産入庫F
Public Const G_CON_EXEC_SYUK = 12  'G_出庫F

Public Const G_CON_EXEC_SHAI = 21  'G_食材廃棄F

'■■■ レシピ展開区分 ■■■
Public Const G_CON_RECIPE_HANS = 1 '半製品
Public Const G_CON_RECIPE_MENU = 2 'メニュー

'■■■ 半製品区分 ■■■
Public Const G_CON_HAN_SYOK = 0    '食材
Public Const G_CON_HAN_HANS = 1    '半製品

'■■■ 入出庫区分 ■■■
Public Const G_CON_INOUT_NYUK = 1  '入庫 or 自動生産入庫対象
Public Const G_CON_INOUT_SYUK = 2  '出庫 or 自動生産出庫対象

Public Const G_CON_SYUKO = 3       '        出庫対象
Public Const G_CON_SYUKO_SYUK = 4  '        自動生産出庫対象+出庫対象

'■■■ レシピ展開データ ■■■
Public Const G_CON_RECDATA_SYKZCD = 0  '企業食材CD
Public Const G_CON_RECDATA_HANKBN = 1  '半製品区分
Public Const G_CON_RECDATA_LOSKBN = 2  'ロス管理区分
Public Const G_CON_RECDATA_HAISOU = 3  '配送部門設定区分
Public Const G_CON_RECDATA_SYKCNT = 4  'SUM(食材利用量)
Public Const G_CON_RECDATA_KAISOU = 5  '階層番号
Public Const G_CON_RECDATA_JOUI_1 = 6  '上位半製品CD1
Public Const G_CON_RECDATA_JOUI_2 = 7  '上位半製品CD2
Public Const G_CON_RECDATA_JOUI_3 = 8  '上位半製品CD3

Public Function cfExecExpandRecipe(ByVal vKbn As Integer, _
                                   ByVal vCreateDate As String, _
                                   ByVal vKigyoCd As Long, _
                                   ByVal vTenpoCd As Integer, _
                                   ByVal vGyotaiCd As Integer, _
                                   ByVal vSyokuzaiMenuCd As String, _
                                   ByVal vLogFileNm As String) As Boolean
'************************************************************************
'*  関数名　　: Function cfExecExpandRecipe()
'*  版数　　　: 001
'*  機能概要　: レシピ展開処理
'*  引数　　　: vKbn              ： 1:半製品 / 2:メニュー
'*  　　　　　: vCreateDate       ： 作成日
'*  　　　　　: vKigyoCd          ： 企業CD
'*  　　　　　: vTenpoCd          ： 店舗CD
'*  　　　　　: vGyotaiCd         ： 業態CD (メニュー時のみセット)
'*  　　　　　: vSyokuzaiMenuCd   ： 企業食材CD(半製品時)/メニューCD(メニュー時)
'*  戻り値　　: True : 正常 False : 異常
'*  備考　　　:
'*  更新履歴　: 2013/12/11 Rev 13.12.11 新規作成 by 福岡
'*          　: 2014/03/04 Rev 14.3.4 オブジェクト解放処理追加 by 福岡
'************************************************************************
    Dim xModuleNm As String
    
    Dim xResult As Integer
    
    Dim obj As Object
    
    Dim xMessage As String
    Dim xSessionId As String
    
    Dim xServerNM As String
    Dim xUserId As String
    Dim xPassWord As String
    Dim xDataBase As String
    Dim xDbConnStr As String
    Dim xDllNameRecipe As String
    
'    On Error Resume Next
    
    cfExecExpandRecipe = False

    'ユーザーID
    xUserId = Trim(INIGetSettingString("SQLSERVER", "USERID", CurDir & "\CONST.INI"))
    'パスワード
    xPassWord = Trim(INIGetSettingString("SQLSERVER", "PASSWORD", CurDir & "\CONST.INI"))
    'DBName
    xDataBase = Trim(INIGetSettingString("SQLSERVER", "DATABASE", CurDir & "\CONST.INI"))
    'サーバ名
    xServerNM = Trim(INIGetSettingString("SQLSERVER", "SERVER", CurDir & "\CONST.INI"))
    
    xDbConnStr = "User ID=" & xUserId & ";Password=" & xPassWord & ";Database=" & xDataBase & ";Server=" & xServerNM

    'レシピ展開DLL名
    xDllNameRecipe = Trim(INIGetSettingString("DLL", "NAME_RECIPE", CurDir & "\CONST.INI"))

    xSessionId = "test"
    
'    Set obj = New Recipe_13_9_4.RecipeManagerForAsp
    Set obj = CreateObject(xDllNameRecipe)
    
    If CInt(vKbn) = 1 Then
        ' ■ 半製品のレシピ展開処理を実行
        Call obj.Initialize(xDbConnStr)

        xMessage = "obj.ExpandRecipe_Hanseihin(""" & xSessionId & """, """ & vCreateDate & """, " & vKigyoCd & ", " & vTenpoCd & ", """ & vSyokuzaiMenuCd & """)"

        xResult = obj.ExpandRecipe_Hanseihin(xSessionId, vCreateDate, vKigyoCd, vTenpoCd, vSyokuzaiMenuCd)
    Else
        ' ■ メニューのレシピ展開処理を実行
        Call obj.Initialize(xDbConnStr)
        
        xMessage = "obj.ExpandRecipe_Menu(""" & xSessionId & """, """ & vCreateDate & """, " & vKigyoCd & ", " & vGyotaiCd & ", " & vTenpoCd & ", """ & vSyokuzaiMenuCd & """)"

        xResult = obj.ExpandRecipe_Menu(xSessionId, vCreateDate, vKigyoCd, vGyotaiCd, vTenpoCd, vSyokuzaiMenuCd)
    End If

    ' Add -S- Rev 14.3.4
    Set obj = Nothing
    ' Add -E- Rev 14.3.4

    If Err = 0 Then
        xMessage = xMessage & "Result=[" & xResult & "]"
    End If
    
    If Err <> 0 Or xResult <> 0 Then
        Call csPutLog(xModuleNm, dbErrDescription, vLogFileNm)
        Exit Function
    End If
            
    cfExecExpandRecipe = True

End Function

Public Function cfLockRecipe(ByVal vKbn As Integer, _
                             ByVal vKigyoCd As Long, _
                             ByVal vTenpoCd As Integer, _
                             ByVal vSyokuzaiMenuCd As String, _
                             ByVal vDate As String, _
                             ByVal vLogFileNm As String) As Boolean
'************************************************************************
'*  関数名　　: Function cfLockRecipe()
'*  版数　　　: 001
'*  機能概要　: レシピ展開テーブルのロック処理
'*  引数　　　: vKbn              ： 1:半製品 / 2:メニュー
'*  　　　　　: vKigyoCd          ： 企業CD
'*  　　　　　: vTenpoCd          ： 店舗CD
'*  　　　　　: vSyokuzaiMenuCd   ： 企業食材CD(半製品時)/メニューCD(メニュー時)
'*  　　　　　: vDate             ： 処理日
'*  　　　　　: vLogFileNm        ： ログファイル名
'*  戻り値　　: True : 正常 False : 異常
'*  備考　　　:
'*  更新履歴　: 2013/12/11 Rev 13.12.11 新規作成 by 福岡
'************************************************************************
    Dim xModuleNm As String

    Dim xSql As String
    Dim xTableNm As String
    Dim xColmnNm As String

    cfLockRecipe = False

    xModuleNm = "cfLockRecipe"

    If vKbn = G_CON_RECIPE_HANS Then
        xTableNm = "TMP_レシピ展開_半製品"
        xColmnNm = "半製品企業食材CD"
    Else
        xTableNm = "TMP_レシピ展開_メニュー"
        xColmnNm = "メニューCD"
    End If

    xSql = ""
    xSql = xSql & "SELECT * "
    xSql = xSql & "FROM " & xTableNm & " WITH(ROWLOCK) "
    xSql = xSql & "WHERE 企業CD           = " & vKigyoCd
    xSql = xSql & "  AND 店舗CD           = " & vTenpoCd
    xSql = xSql & "  AND " & xColmnNm & " = '" & vSyokuzaiMenuCd & "'"
    xSql = xSql & "  AND 開始日          <= '" & vDate & "'"
    xSql = xSql & "  AND 終了日          >  '" & vDate & "'"

    'SQL実行
    If cAdoExecSql(xSql, False) = False Then
        'ログ出力
        Call csPutLog(xModuleNm, dbErrDescription, vLogFileNm)
        Exit Function
    End If

    cfLockRecipe = True

End Function

Public Function cfGetSqlJidousesanMasterTanka(ByVal vDate As String, _
                                              ByVal vYusenTanka As Integer, _
                                              ByVal vTenpoKbn As Integer) As String
'************************************************************************
'*  関数名　　: Function cfGetSqlMasterTanka()
'*  版数　　　: 001
'*  機能概要　: 自動生産時マスタ単価取得取得
'*  引数　　　: vDate      ： 処理日
'*  　　　　　: vYusenTanka： 0 (マスタ単価優先)  / 1 (在庫単価優先)
'*  　　　　　: vTenpoKbn  ： 0 (本部)            / 1 (店舗)
'*  戻り値　　: マスタ単価取得取得SQL (SELECT部)
'*  備考　　　:
'*  更新履歴　: 2013/12/11 Rev 13.12.11 新規作成 by 福岡
'************************************************************************
    Dim xSql As String          'SQL文字列
    Dim xHonbuTenpo As String   '"本部"/"店舗"
    
    If CInt(vTenpoKbn) = 0 Then
        xHonbuTenpo = "本部"
    Else
        xHonbuTenpo = "店舗"
    End If

    xSql = ""

    If vYusenTanka = 1 Then '在庫優先の場合→G_在庫Fの最終仕入単価優先
        xSql = xSql & " (CASE WHEN WK." & xHonbuTenpo & "単価 IS NULL THEN "
    End If
    '店舗/本部 単価
    xSql = xSql & "       (CASE WHEN MAIN.配送部門設定区分 = 0 THEN "
    xSql = xSql & "         (CASE WHEN SYOKUZAI.半製品区分 = 1 THEN "
    xSql = xSql & "           (CASE WHEN SYOKUZAI.新半製品開始日>'" & vDate & "'"
    xSql = xSql & "                    THEN SYOKUZAI.半製品原価 ELSE SYOKUZAI.新半製品原価 END)"
    xSql = xSql & "          ELSE "
    xSql = xSql & "           (CASE WHEN SYOKUZAI.新単価開始日>'" & vDate & "'"
    xSql = xSql & "                    THEN SYOKUZAI." & xHonbuTenpo & "旧売価 ELSE SYOKUZAI." & xHonbuTenpo & "新売価 END)"
    xSql = xSql & "        END) "
    xSql = xSql & "      ELSE "
    '半製品
    xSql = xSql & "        (CASE WHEN SYOKUZAI.半製品区分 = 1 THEN "
    xSql = xSql & "          (CASE "            '振替単価適用区分による振替単価算出
    xSql = xSql & "            (CASE WHEN SYOKUZAI.新振替単価開始日>'" & vDate & "' "
    xSql = xSql & "               THEN SYOKUZAI.振替単価適用区分 "
    xSql = xSql & "               ELSE SYOKUZAI.新振替単価適用区分 END) "
    xSql = xSql & "             WHEN 0 THEN "   '0：UP率 ⇒ 本部単価×振替単価(率)
    xSql = xSql & "               ROUND( "      '小数3位で丸め
    xSql = xSql & "                 (CASE WHEN SYOKUZAI.新半製品開始日>'" & vDate & "'"
    xSql = xSql & "                    THEN SYOKUZAI.半製品原価 ELSE SYOKUZAI.新半製品原価 END)"
    xSql = xSql & "                  * (100 + "
    xSql = xSql & "                 (CASE WHEN SYOKUZAI.新振替単価開始日>'" & vDate & "' "
    xSql = xSql & "                    THEN SYOKUZAI.振替単価 "
    xSql = xSql & "                    ELSE SYOKUZAI.新振替単価 END) "
    xSql = xSql & "                 )/ 100,3) "
    xSql = xSql & "             WHEN 1 THEN "   '1：UP額 ⇒ 本部単価＋振替単価(額)
    xSql = xSql & "               ROUND( "      '小数3位で丸め
    xSql = xSql & "                 (CASE WHEN SYOKUZAI.新半製品開始日>'" & vDate & "'"
    xSql = xSql & "                    THEN SYOKUZAI.半製品原価 ELSE SYOKUZAI.新半製品原価 END)"
    xSql = xSql & "                  + "
    xSql = xSql & "                 (CASE WHEN SYOKUZAI.新振替単価開始日>'" & vDate & "' "
    xSql = xSql & "                    THEN SYOKUZAI.振替単価 "
    xSql = xSql & "                    ELSE SYOKUZAI.新振替単価 END) "
    xSql = xSql & "                 ,3) "
    xSql = xSql & "             WHEN 2 THEN "   '2：固定額 ⇒ 振替単価(額) or 新振替単価(額)
    xSql = xSql & "                 (CASE WHEN SYOKUZAI.新振替単価開始日>'" & vDate & "' "
    xSql = xSql & "                    THEN SYOKUZAI.振替単価 "
    xSql = xSql & "                    ELSE SYOKUZAI.新振替単価 END) "
    xSql = xSql & "          END) "
    '食材 ・・・(新/旧)売価は店舗(新/旧)売価を使用する
    '　●VM_店舗使用食材一覧
    '　　店舗売価を使用する場合・・・店舗(新/旧)売価に店舗(新/旧)売価がセットされる
    '　　本部売価を使用する場合・・・店舗(新/旧)売価に本部(新/旧)売価がセットされる
    xSql = xSql & "        ELSE "
    xSql = xSql & "         (CASE "         '振替単価適用区分による振替単価算出
    xSql = xSql & "           (CASE WHEN SYOKUZAI.新振替単価開始日>'" & vDate & "' "
    xSql = xSql & "              THEN SYOKUZAI.振替単価適用区分 "
    xSql = xSql & "              ELSE SYOKUZAI.新振替単価適用区分 END) "
    xSql = xSql & "             WHEN 0 THEN "   '0：UP率 ⇒ 店舗単価×振替単価(率)
    xSql = xSql & "               ROUND( "      '小数3位で丸め
    xSql = xSql & "                 (CASE WHEN SYOKUZAI.新単価開始日>'" & vDate & "'"
    xSql = xSql & "                   THEN SYOKUZAI." & xHonbuTenpo & "旧売価 ELSE SYOKUZAI." & xHonbuTenpo & "新売価 END)"
    xSql = xSql & "                  * (100 + "
    xSql = xSql & "                 (CASE WHEN SYOKUZAI.新振替単価開始日>'" & vDate & "' "
    xSql = xSql & "                 THEN SYOKUZAI.振替単価 "
    xSql = xSql & "                 ELSE SYOKUZAI.新振替単価 END) "
    xSql = xSql & "                )/ 100,3) "
    xSql = xSql & "             WHEN 1 THEN "   '1：UP額 ⇒ 店舗単価＋振替単価(額)
    xSql = xSql & "               ROUND( "      '小数3位で丸め
    xSql = xSql & "                 (CASE WHEN SYOKUZAI.新単価開始日>'" & vDate & "'"
    xSql = xSql & "                   THEN SYOKUZAI." & xHonbuTenpo & "旧売価 ELSE SYOKUZAI." & xHonbuTenpo & "新売価 END)"
    xSql = xSql & "                + "
    xSql = xSql & "                 (CASE WHEN SYOKUZAI.新振替単価開始日>'" & vDate & "' "
    xSql = xSql & "                   THEN SYOKUZAI.振替単価 "
    xSql = xSql & "                   ELSE SYOKUZAI.新振替単価 END) "
    xSql = xSql & "               ,3) "
    xSql = xSql & "            WHEN 2 THEN "    '2：固定額 ⇒ 振替単価(額) or 新振替単価(額)
    xSql = xSql & "              (CASE WHEN SYOKUZAI.新振替単価開始日>'" & vDate & "' "
    xSql = xSql & "                 THEN SYOKUZAI.振替単価 "
    xSql = xSql & "               ELSE SYOKUZAI.新振替単価 END) "
    xSql = xSql & "        END) "
    xSql = xSql & "     END) "
    xSql = xSql & "  END)"
    If vYusenTanka = 1 Then '在庫優先の場合→G_在庫Fの最終仕入単価優先
        xSql = xSql & " ELSE WK." & xHonbuTenpo & "単価 END) "
    End If
    
    cfGetSqlJidousesanMasterTanka = xSql
End Function

Public Function cfGetJidouTableNm(ByVal vExecKbn As Integer) As String
'************************************************************************
'*  関数名　　: Function cfGetJidouTableNm()
'*  版数　　　: 001
'*  機能概要　: 実行区分より自動生産対象テーブル名を取得
'*  引数　　　: vExecKbn         ： 実行区分
'*  戻り値　　: 日付名
'*  備考　　　:
'*  更新履歴　: 2013/12/11 Rev 13.12.11 新規作成 by 福岡
'************************************************************************
    Select Case CInt(vExecKbn)
    Case G_CON_EXEC_HURI
        cfGetJidouTableNm = "G_自動生産F_振替"
    Case G_CON_EXEC_HAIK
        cfGetJidouTableNm = "G_自動生産F_廃棄"
    Case G_CON_EXEC_TANA
        cfGetJidouTableNm = "G_自動生産F_棚卸"
        
    Case G_CON_EXEC_SHAI
        cfGetJidouTableNm = "G_食材廃棄F"
    End Select
End Function

Public Function cfGetJidouDateNm(ByVal vExecKbn As Integer) As String
'************************************************************************
'*  関数名　　: Function cfGetJidouDateNm()
'*  版数　　　: 001
'*  機能概要　: 実行区分より自動生産【対象日付】項目名を取得
'*  引数　　　: vExecKbn         ： 実行区分
'*  戻り値　　: 日付名
'*  備考　　　:
'*  更新履歴　: 2013/12/11 Rev 13.12.11 新規作成 by 福岡
'************************************************************************
    Select Case CInt(vExecKbn)
    Case G_CON_EXEC_HURI
        cfGetJidouDateNm = "振替日"
    Case G_CON_EXEC_HAIK
        cfGetJidouDateNm = "廃棄日"
    Case G_CON_EXEC_TANA
        cfGetJidouDateNm = "棚卸日"

    Case G_CON_EXEC_NYUK
        cfGetJidouDateNm = "生産日"
    Case G_CON_EXEC_SYUK
        cfGetJidouDateNm = "出庫日"

    End Select
End Function

Public Function cfGetJidouTenpoCdNm(ByVal vExecKbn As Integer) As String
'************************************************************************
'*  関数名　　: Function cfGetJidouDateNm()
'*  版数　　　: 001
'*  機能概要　: 実行区分より自動生産【店舗CD】項目名を取得
'*  引数　　　: vExecKbn         ： 実行区分
'*  戻り値　　: 日付名
'*  備考　　　:
'*  更新履歴　: 2013/12/11 Rev 13.12.11 新規作成 by 福岡
'************************************************************************
    Select Case CInt(vExecKbn)
    Case G_CON_EXEC_HURI
        cfGetJidouTenpoCdNm = "振替元店舗CD"
    Case G_CON_EXEC_HAIK
        cfGetJidouTenpoCdNm = "店舗CD"
    Case G_CON_EXEC_TANA
        cfGetJidouTenpoCdNm = "店舗CD"
    End Select
    
End Function

Public Function cfGetJidouBumonCdNm(ByVal vExecKbn As Integer) As String
'************************************************************************
'*  関数名　　: Function cfGetJidouDateNm()
'*  版数　　　: 001
'*  機能概要　: 実行区分より自動生産【部門CD】項目名を取得
'*  引数　　　: vExecKbn         ： 実行区分
'*  戻り値　　: 日付名
'*  備考　　　:
'*  更新履歴　: 2013/12/11 Rev 13.12.11 新規作成 by 福岡
'************************************************************************
    Select Case CInt(vExecKbn)
    Case G_CON_EXEC_HURI
        cfGetJidouBumonCdNm = "振替元部門CD"
    Case G_CON_EXEC_HAIK
        cfGetJidouBumonCdNm = "部門CD"
    Case G_CON_EXEC_TANA
        cfGetJidouBumonCdNm = "部門CD"
    End Select
    
End Function

Public Function cfGetRecipeTableNm(ByVal vMenuHanKbn As Integer) As String
'************************************************************************
'*  関数名　　: Function cfGetRecipeTableNm()
'*  版数　　　: 001
'*  機能概要　: 実行区分よりレシピ展開テーブル名を取得
'*  引数　　　: vMenuHanKbn      ： メニュー・半製品区分(1:半製品/2:メニュー)
'*  戻り値　　: レシピ展開テーブル名
'*  備考　　　:
'*  更新履歴　: 2013/12/11 Rev 13.12.11 新規作成 by 福岡
'************************************************************************

    If vMenuHanKbn = G_CON_RECIPE_HANS Then
        cfGetRecipeTableNm = "TMP_レシピ展開_半製品"
    Else
        cfGetRecipeTableNm = "TMP_レシピ展開_メニュー"
    End If

End Function

Public Function cfGetRecipeColmnNm(ByVal vMenuHanKbn As Integer) As String
'************************************************************************
'*  関数名　　: Function cfGetRecipeColmnNm()
'*  版数　　　: 001
'*  機能概要　: 実行区分よりレシピ展開項目名を取得
'*  引数　　　: vMenuHanKbn      ： メニュー・半製品区分(1:半製品/2:メニュー)
'*  戻り値　　: レシピ展開テーブル名
'*  備考　　　:
'*  更新履歴　: 2013/12/11 Rev 13.12.11 新規作成 by 福岡
'************************************************************************

    If vMenuHanKbn = G_CON_RECIPE_HANS Then
        cfGetRecipeColmnNm = "半製品企業食材CD"
    Else
        cfGetRecipeColmnNm = "メニューCD"
    End If

End Function

Public Sub csChkExecJidouSeisan(ByVal vKigyoCd As Long, _
                                ByVal vTenpoCd As Integer, _
                                ByVal vKigyoSyokuzaiCd As String, _
                                ByRef rExecFlg As Integer)
'************************************************************************
'* 関数名　　: csChkExecJidouSeisan
'* 機能概要　: M_企業食材より自動生産の実行要否を判断する
'* 引数　　　: vKigyoCd  : 企業CD
'*     　　　: vTenpoCd  : 店舗CD
'*     　　　: vTenpoCd  : 店舗CD
'*     　　　: rExecFlg  : 0:実行しない / 1:実行する
'* 戻り値　　: なし
'* 備考　　　:
'* 更新履歴　: 2013/12/11 Rev 13.12.11 新規作成 by 福岡
'************************************************************************
Dim xSql As String
Dim xKeyCd As String
Dim xTenpoKbn As Integer

    '店舗区分を取得
    Call csGetTenpoKbn(vKigyoCd, vTenpoCd, xTenpoKbn)

    xSql = ""
    xSql = xSql & "      企業CD           = " & vKigyoCd
    xSql = xSql & "  AND 企業食材CD       = '" & vKigyoSyokuzaiCd & "'"
    xSql = xSql & "  AND 半製品区分       = 1"
    xSql = xSql & "  AND ロス管理対象区分 = 2"
    If xTenpoKbn <> 2 Then
        xSql = xSql & "  AND 配送部門CD   = 0"
        xSql = xSql & "  AND 配送区分     = 0"
    End If

    Call cDaoGetData("M_企業食材", "企業食材CD", xSql, xKeyCd)
    
    If xKeyCd <> "" Then
        rExecFlg = 1
    Else
        rExecFlg = 0
    End If

End Sub

Public Sub csGetTenpoKbn(ByVal vKigyoCd As Long, _
                         ByVal vTenpoCd As Integer, _
                         ByRef rTenpoKbn As Integer)
'************************************************************************
'* 関数名　　: csGetTenpoKbn
'* 機能概要　: M_店舗より店舗区分を取得する
'* 引数　　　: vKigyoCd  : 企業CD
'*     　　　: vTenpoCd  : 店舗CD
'*     　　　: rTenpoKbn : 店舗区分
'* 戻り値　　: なし
'* 備考　　　:
'* 更新履歴　: 2013/12/11 Rev 13.12.11 新規作成 by 福岡
'************************************************************************
Dim xSql As String

    '店舗区分の取得
    xSql = ""
    xSql = xSql & "       企業CD = " & vKigyoCd
    xSql = xSql & "   AND 店舗CD = " & vTenpoCd
    
    Call cDaoGetData("M_店舗", "店舗区分", xSql, rTenpoKbn)

End Sub

Public Function cfGetSyokuzaiSqlSubQuery(ByVal vKigyoCd As Long, _
                                         ByVal vTenpoCd As Integer, _
                                         ByVal vDate As String) As String
'************************************************************************
'* 関数名    : cfGetSyokuzaiSqlSubQuery
'* 機能概要  : 店舗使用食材一覧+M_企業食材のSQL取得
'* 引数      : vKigyoCd  : 企業CD
'*           : vTenpoCd  : 店舗CD
'*           : vDate     : 処理日付
'* 戻り値    : True 成功  false 失敗
'* 備考　　　:
'* 更新履歴　: 2013/12/11 Rev 13.12.11 新規作成 by 福岡
'*           : 2014/03/04 Rev 14.3.4 オブジェクト解放処理追加 by 福岡
'************************************************************************
    Dim xSql As String

    Dim xObjArgument As cArgument_TenpoShiyoShokuzai
    
    Set xObjArgument = New cArgument_TenpoShiyoShokuzai
    xObjArgument.letSelect_KigyoItem = True
    xObjArgument.letSelect_ShiiresakiItem = True
    xObjArgument.letSelect_BaikaItem = True

'    xSql = xSql & "      (SELECT "
'    xSql = xSql & "          企業CD             AS 企業CD "
'    xSql = xSql & "       ,  店舗CD             AS 店舗CD "
'    xSql = xSql & "       ,  企業食材CD         AS 企業食材CD "
'    xSql = xSql & "       ,  配送部門CD         AS 配送部門CD "
'    xSql = xSql & "       ,  配送区分           AS 配送区分 "
'    xSql = xSql & "       ,  半製品区分         AS 半製品区分 "
'    xSql = xSql & "       ,  新半製品開始日     AS 新半製品開始日 "
'    xSql = xSql & "       ,    半製品原価       AS   半製品原価 "
'    xSql = xSql & "       ,  新半製品原価       AS 新半製品原価 "
'    xSql = xSql & "       ,  新単価開始日       AS 新単価開始日 "
'    xSql = xSql & "       ,  店舗旧売価         AS 店舗旧売価 "
'    xSql = xSql & "       ,  店舗新売価         AS 店舗新売価 "
'    xSql = xSql & "       ,  本部旧売価         AS 本部旧売価 "
'    xSql = xSql & "       ,  本部新売価         AS 本部新売価 "
'    xSql = xSql & "       ,  新振替単価開始日   AS 新振替単価開始日 "
'    xSql = xSql & "       ,    振替単価適用区分 AS   振替単価適用区分"
'    xSql = xSql & "       ,  新振替単価適用区分 AS 新振替単価適用区分"
'    xSql = xSql & "       ,    振替単価         AS   振替単価 "
'    xSql = xSql & "       ,  新振替単価         AS 新振替単価 "
'    xSql = xSql & "        FROM (" & cfGetTenpoShiyoSyokuzaiListSqlSubQuery_Syokuzai()
'    xSql = xSql & "             ) 店舗使用食材一覧"
'    xSql = xSql & "       WHERE 企業CD  =  " & vKigyoCd
'    xSql = xSql & "          AND 店舗CD  =  " & vTenpoCd
'    xSql = xSql & "          AND 開始日 <= '" & vDate & "'"
'    xSql = xSql & "          AND 終了日 >  '" & vDate & "'"
'    xSql = xSql & "          AND 半製品区分 = 0 "
'    xSql = xSql & "     UNION "
'    xSql = xSql & "       SELECT "
'    xSql = xSql & "          企業CD             AS 企業CD "
'    xSql = xSql & "       ,  " & vTenpoCd & "   AS 店舗CD "
'    xSql = xSql & "       ,  企業食材CD         AS 企業食材CD "
'    xSql = xSql & "       ,  配送部門CD         AS 配送部門CD "
'    xSql = xSql & "       ,  配送区分           AS 配送区分 "
'    xSql = xSql & "       ,  半製品区分         AS 半製品区分 "
'    xSql = xSql & "       ,  新半製品開始日     AS 新半製品開始日 "
'    xSql = xSql & "       ,    半製品原価       AS   半製品原価 "
'    xSql = xSql & "       ,  新半製品原価       AS 新半製品原価 "
'    xSql = xSql & "       ,  NULL               AS 新単価開始日 "
'    xSql = xSql & "       ,  0                  AS 店舗旧売価 "
'    xSql = xSql & "       ,  0                  AS 店舗新売価 "
'    xSql = xSql & "       ,  0                  AS 本部旧売価 "
'    xSql = xSql & "       ,  0                  AS 本部新売価 "
'    xSql = xSql & "       ,  新振替単価開始日   AS 新振替単価開始日 "
'    xSql = xSql & "       ,    振替単価適用区分 AS   振替単価適用区分"
'    xSql = xSql & "       ,  新振替単価適用区分 AS 新振替単価適用区分"
'    xSql = xSql & "       ,    振替単価         AS   振替単価 "
'    xSql = xSql & "       ,  新振替単価         AS 新振替単価 "
'    xSql = xSql & "        FROM M_企業食材 "
'    xSql = xSql & "       WHERE 企業CD  =  " & vKigyoCd
'    xSql = xSql & "          AND 半製品区分 = 1 "
'    xSql = xSql & "       ) "
    xSql = xSql & "      (SELECT "
    xSql = xSql & "          企業CD             AS 企業CD "
    xSql = xSql & "       ,  店舗CD             AS 店舗CD "
    xSql = xSql & "       ,  企業食材CD         AS 企業食材CD "
    xSql = xSql & "       ,  配送部門CD         AS 配送部門CD "
    xSql = xSql & "       ,  配送区分           AS 配送区分 "
    xSql = xSql & "       ,  半製品区分         AS 半製品区分 "
    xSql = xSql & "       ,  新半製品開始日     AS 新半製品開始日 "
    xSql = xSql & "       ,    半製品原価       AS   半製品原価 "
    xSql = xSql & "       ,  新半製品原価       AS 新半製品原価 "
    xSql = xSql & "       ,  新単価開始日       AS 新単価開始日 "
'    xSql = xSql & "       ,  店舗旧売価         AS 店舗旧売価 "
'    xSql = xSql & "       ,  店舗新売価         AS 店舗新売価 "
'    xSql = xSql & "       ,  本部旧売価         AS 本部旧売価 "
'    xSql = xSql & "       ,  本部新売価         AS 本部新売価 "
    xSql = xSql & "       ,  店舗売価           AS 店舗旧売価 "
    xSql = xSql & "       ,  店舗売価           AS 店舗新売価 "
    xSql = xSql & "       ,  本部売価           AS 本部旧売価 "
    xSql = xSql & "       ,  本部売価           AS 本部新売価 "
    xSql = xSql & "       ,  新振替単価開始日   AS 新振替単価開始日 "
    xSql = xSql & "       ,    振替単価適用区分 AS   振替単価適用区分"
    xSql = xSql & "       ,  新振替単価適用区分 AS 新振替単価適用区分"
    xSql = xSql & "       ,    振替単価         AS   振替単価 "
    xSql = xSql & "       ,  新振替単価         AS 新振替単価 "
    xSql = xSql & "        FROM (" & cfGetSubQuery_TenpoShiyoShokuzai(xObjArgument)
    xSql = xSql & "             ) 店舗使用食材一覧"
    xSql = xSql & "       WHERE 企業CD  =  " & vKigyoCd
    xSql = xSql & "          AND 店舗CD  =  " & vTenpoCd
    xSql = xSql & "          AND 開始日 <= '" & vDate & "'"
    xSql = xSql & "          AND 終了日 >  '" & vDate & "'"
    xSql = xSql & "       ) "
    
    ' Add -S- Rev 14.3.4
    Set xObjArgument = Nothing
    ' Add -E- Rev 14.3.4
    
    cfGetSyokuzaiSqlSubQuery = xSql

End Function

'************************************************************************
'*  関数名      : cfGetSubQuery_TenpoShiyoShokuzai()
'*  機能概要    : 店舗使用食材のサブクエリを生成
'*  引数        : ByVal vObjSelectItem : Argument_TenpoShiyoShokuzaiオブジェクト(IN)
'*  戻り値      : SQL文字列
'*  備考        : VM_店舗使用食材一覧を共通関数化
'*  更新履歴    : Rev YY.MM.DD 新規作成 by 田坂
'************************************************************************
Function cfGetSubQuery_TenpoShiyoShokuzai(ByVal vObjArgument As cArgument_TenpoShiyoShokuzai)
    Dim xSql As String
    Dim xObjDataExistsInformation As cDataExistsInfoTenpoShokuzai

    'オブジェクト生成
    Set xObjDataExistsInformation = New cDataExistsInfoTenpoShokuzai

    'データ存在情報取得
    If Not afGetDataExistsInformation(vObjArgument, xObjDataExistsInformation) Then
        Exit Function
    End If

'取り上えずビューのままを返す(以下のSQLは変更予定)
    xSql = ""
    xSql = xSql & " SELECT WK_企業店舗食材.企業CD "
    xSql = xSql & "      , WK_企業店舗食材.店舗CD "
    xSql = xSql & "      , M_企業食材.企業食材CD "

    If vObjArgument.getSelect_BaikaItem Then
    '売価項目取得の場合
        xSql = xSql & "    , CASE  "
        xSql = xSql & "        WHEN WK_企業店舗食材.開始日 > ISNULL(TMP_M_業者企業食材.開始日,'0000/00/00')  "
        xSql = xSql & "        THEN WK_企業店舗食材.開始日  "
        xSql = xSql & "        ELSE ISNULL(TMP_M_業者企業食材.開始日,'0000/00/00')  "
        xSql = xSql & "        END                     AS 開始日 "
        xSql = xSql & "    , CASE  "
        xSql = xSql & "        WHEN WK_企業店舗食材.終了日 < ISNULL(TMP_M_業者企業食材.終了日,'9999/99/99')  "
        xSql = xSql & "        THEN WK_企業店舗食材.終了日  "
        xSql = xSql & "        ELSE ISNULL(TMP_M_業者企業食材.終了日,'9999/99/99')  "
        xSql = xSql & "        END                     AS 終了日 "
    Else
        xSql = xSql & "      , WK_企業店舗食材.開始日 "
        xSql = xSql & "      , WK_企業店舗食材.終了日 "
    End If

    If vObjArgument.getSelect_KigyoItem Then
    '企業項目取得の場合
        xSql = xSql & "      , M_企業.企業名称 "
        xSql = xSql & "      , M_店舗.店舗名称 "
        xSql = xSql & "      , M_店舗.業態CD "
        xSql = xSql & "      , M_店舗.FAX番号 "
        xSql = xSql & "      , M_店舗.FC区分 "
        xSql = xSql & "      , M_店舗.FCｵｰﾅｰ企業CD "
        xSql = xSql & "      , M_企業食材.企業食材名称 "
        xSql = xSql & "      , M_企業食材.企業食材ｶﾅ名称 "
        xSql = xSql & "      , M_企業食材.半製品区分 "
        xSql = xSql & "      , M_企業食材.大分類CD "
        xSql = xSql & "      , M_企業食材.中分類CD "
        xSql = xSql & "      , M_企業食材.調理単位CD "
        xSql = xSql & "      , M_企業食材.調理倍率 "
        xSql = xSql & "      , M_企業食材.棚番CD "
        xSql = xSql & "      , M_企業食材.本部在庫単位 "
        xSql = xSql & "      , M_企業食材.本部発注単位 "
        xSql = xSql & "      , M_企業食材.本部入数 "
        xSql = xSql & "      , M_企業食材.新振替単価開始日 "
        xSql = xSql & "      , M_企業食材.振替単価適用区分 "
        xSql = xSql & "      , M_企業食材.振替単価 "
        xSql = xSql & "      , M_企業食材.新振替単価適用区分 "
        xSql = xSql & "      , M_企業食材.新振替単価 "
        xSql = xSql & "      , M_企業食材.半製品原価 "
        xSql = xSql & "      , M_企業食材.本部配送ﾊﾟﾀｰﾝCD "
        xSql = xSql & "      , M_企業食材.ロス管理対象区分 "
        xSql = xSql & "      , M_企業食材.新半製品開始日 "
        xSql = xSql & "      , M_企業食材.新半製品原価 "
        xSql = xSql & "      , M_企業食材.更新日付 "        'Add Rev 13.11.27 by 福岡
    End If

    If vObjArgument.getSelect_ShiiresakiItem Then
    '仕入先項目取得の場合
        xSql = xSql & "      , WK_企業店舗食材.食材ID "
        xSql = xSql & "      , WK_企業店舗食材.食材ID枝番 "
        xSql = xSql & "      , CASE WHEN M_企業食材.半製品区分 = 0 THEN WK_企業店舗食材.仕入先CD ELSE 0 END AS 仕入先CD "    '半製品は仕入先CDを 0 にする
        xSql = xSql & "      , WK_企業店舗食材.自動検品区分 "
        xSql = xSql & "      , WK_企業店舗食材.取扱終了日_在庫 "
        xSql = xSql & "      , WK_企業店舗食材.配送区分 "
        xSql = xSql & "      , CASE WHEN WK_企業店舗食材.配送部門CD = WK_企業店舗食材.店舗CD THEN 0 ELSE WK_企業店舗食材.配送部門CD END AS 配送部門CD "
        xSql = xSql & "      , CASE WHEN WK_企業店舗食材.配送部門CD = WK_企業店舗食材.店舗CD THEN '' ELSE WK_配送.配送部門名称 END AS 配送部門名称"

        xSql = xSql & "      , M_業者企業食材.業者食材CD "
        xSql = xSql & "      , M_業者企業食材.業者食材名称 "
        xSql = xSql & "      , M_業者企業食材.業者食材ｶﾅ名称 "

        If xObjDataExistsInformation.getM_GyoshaKigyoShokuzai_Tanka Then
        'M_業者企業食材_単価のレコードが使用されている場合(M_業者企業食材_単価があれば優先、無ければM_業者企業食材を使う)
            xSql = xSql & "      , CASE WHEN M_業者企業食材_単価.食材ID IS NULL THEN M_業者企業食材.規格 ELSE M_業者企業食材_単価.規格 END AS 規格 "
            xSql = xSql & "      , CASE WHEN M_業者企業食材_単価.食材ID IS NULL THEN M_業者企業食材.規格ｶﾅ名称 ELSE M_業者企業食材_単価.規格ｶﾅ名称 END AS 規格ｶﾅ名称 "
            xSql = xSql & "      , ISNULL(CASE WHEN M_業者企業食材_単価.食材ID IS NULL THEN M_業者企業食材.取扱開始日 ELSE M_業者企業食材_単価.取扱開始日 END,'0000/00/00') AS 取扱開始日 "
            xSql = xSql & "      , CASE  "
            xSql = xSql & "          WHEN WK_企業店舗食材.取扱終了日 < ISNULL(CASE WHEN M_業者企業食材_単価.食材ID IS NULL THEN M_業者企業食材.取扱終了日 ELSE M_業者企業食材_単価.取扱終了日 END, '9999/99/99')  "
            xSql = xSql & "          THEN WK_企業店舗食材.取扱終了日  "
            xSql = xSql & "          ELSE ISNULL(CASE WHEN M_業者企業食材_単価.食材ID IS NULL THEN M_業者企業食材.取扱終了日 ELSE M_業者企業食材_単価.取扱終了日 END, '9999/99/99')  "
            xSql = xSql & "          END AS 取扱終了日 "
            xSql = xSql & "      , CASE WHEN M_業者企業食材_単価.食材ID IS NULL THEN M_業者企業食材.業者本部旧売価 ELSE M_業者企業食材_単価.業者本部旧売価 END AS 業者本部旧売価"
            xSql = xSql & "      , CASE WHEN M_業者企業食材_単価.食材ID IS NULL THEN M_業者企業食材.業者本部新売価 ELSE M_業者企業食材_単価.業者本部新売価 END AS 業者本部新売価"
            xSql = xSql & "      , CASE WHEN M_業者企業食材_単価.食材ID IS NULL THEN M_業者企業食材.業者店舗旧売価 ELSE M_業者企業食材_単価.業者店舗旧売価 END AS 業者店舗旧売価"
            xSql = xSql & "      , CASE WHEN M_業者企業食材_単価.食材ID IS NULL THEN M_業者企業食材.業者店舗新売価 ELSE M_業者企業食材_単価.業者店舗新売価 END AS 業者店舗新売価"
            xSql = xSql & "      , CASE WHEN M_業者企業食材_単価.食材ID IS NULL THEN M_業者企業食材.業者前回本部旧売価 ELSE M_業者企業食材_単価.業者前回本部旧売価 END AS 業者前回本部旧売価"
            xSql = xSql & "      , CASE WHEN M_業者企業食材_単価.食材ID IS NULL THEN M_業者企業食材.業者前回本部新売価 ELSE M_業者企業食材_単価.業者前回本部新売価 END AS 業者前回本部新売価"
            xSql = xSql & "      , CASE WHEN M_業者企業食材_単価.食材ID IS NULL THEN M_業者企業食材.業者前回店舗旧売価 ELSE M_業者企業食材_単価.業者前回店舗旧売価 END AS 業者前回店舗旧売価"
            xSql = xSql & "      , CASE WHEN M_業者企業食材_単価.食材ID IS NULL THEN M_業者企業食材.業者前回店舗新売価 ELSE M_業者企業食材_単価.業者前回店舗新売価 END AS 業者前回店舗新売価"
            xSql = xSql & "      , CASE WHEN M_業者企業食材_単価.食材ID IS NULL THEN M_業者企業食材.業者店舗旧単価適用区分 ELSE M_業者企業食材_単価.業者店舗旧単価適用区分 END AS 業者店舗旧単価適用区分"
            xSql = xSql & "      , CASE WHEN M_業者企業食材_単価.食材ID IS NULL THEN M_業者企業食材.業者店舗新単価適用区分 ELSE M_業者企業食材_単価.業者店舗新単価適用区分 END AS 業者店舗新単価適用区分"
            xSql = xSql & "      , CASE WHEN M_業者企業食材_単価.食材ID IS NULL THEN M_業者企業食材.新単価開始日 ELSE M_業者企業食材_単価.新単価開始日 END AS 新単価開始日"
            xSql = xSql & "      , CASE WHEN M_業者企業食材_単価.食材ID IS NULL THEN M_業者企業食材.本部旧売価 ELSE M_業者企業食材_単価.本部旧売価 END AS 本部旧売価"
            xSql = xSql & "      , CASE WHEN M_業者企業食材_単価.食材ID IS NULL THEN M_業者企業食材.本部新売価 ELSE M_業者企業食材_単価.本部新売価 END AS 本部新売価"
            xSql = xSql & "      , CASE WHEN M_業者企業食材_単価.食材ID IS NULL THEN "
            xSql = xSql & "            CASE WHEN (M_店舗.FC区分=1 AND WK_企業店舗食材.配送部門CD=0) OR (WK_配送.配送FC=1 AND WK_企業店舗食材.配送部門CD<>0) "
            xSql = xSql & "                 THEN CASE M_業者企業食材.店舗旧単価適用区分 "
            xSql = xSql & "                           WHEN 0 THEN ROUND(M_業者企業食材.本部旧売価*(1+M_業者企業食材.店舗旧売価/100)*100,0)/100 "
            xSql = xSql & "                           WHEN 1 THEN M_業者企業食材.店舗旧売価+M_業者企業食材.本部旧売価 "
            xSql = xSql & "                                  ELSE M_業者企業食材.店舗旧売価 "
            xSql = xSql & "                       END  "
            xSql = xSql & "                 ELSE M_業者企業食材.本部旧売価 "
            xSql = xSql & "            END "
            xSql = xSql & "        ELSE "
            xSql = xSql & "            CASE WHEN (M_店舗.FC区分=1 AND WK_企業店舗食材.配送部門CD=0) OR (WK_配送.配送FC=1 AND WK_企業店舗食材.配送部門CD<>0) "
            xSql = xSql & "                 THEN CASE M_業者企業食材_単価.店舗旧単価適用区分 "
            xSql = xSql & "                           WHEN 0 THEN ROUND(M_業者企業食材_単価.本部旧売価*(1+M_業者企業食材_単価.店舗旧売価/100)*100,0)/100 "
            xSql = xSql & "                           WHEN 1 THEN M_業者企業食材_単価.店舗旧売価+M_業者企業食材_単価.本部旧売価 "
            xSql = xSql & "                                  ELSE M_業者企業食材_単価.店舗旧売価 "
            xSql = xSql & "                       END  "
            xSql = xSql & "                 ELSE M_業者企業食材_単価.本部旧売価 "
            xSql = xSql & "            END "
            xSql = xSql & "        END AS 店舗旧売価 "
            xSql = xSql & "      , CASE WHEN M_業者企業食材_単価.食材ID IS NULL THEN "
            xSql = xSql & "            CASE WHEN (M_店舗.FC区分=1 AND WK_企業店舗食材.配送部門CD=0) OR (WK_配送.配送FC=1 AND WK_企業店舗食材.配送部門CD<>0) "
            xSql = xSql & "                 THEN CASE M_業者企業食材.店舗新単価適用区分  "
            xSql = xSql & "                           WHEN 0 THEN ROUND(M_業者企業食材.本部新売価*(1+M_業者企業食材.店舗新売価/100)*100,0)/100 "
            xSql = xSql & "                           WHEN 1 THEN M_業者企業食材.店舗新売価+M_業者企業食材.本部新売価 "
            xSql = xSql & "                                  ELSE M_業者企業食材.店舗新売価 "
            xSql = xSql & "                       END  "
            xSql = xSql & "                 ELSE M_業者企業食材.本部新売価 "
            xSql = xSql & "             END "
            xSql = xSql & "        ELSE "
            xSql = xSql & "            CASE WHEN (M_店舗.FC区分=1 AND WK_企業店舗食材.配送部門CD=0) OR (WK_配送.配送FC=1 AND WK_企業店舗食材.配送部門CD<>0) "
            xSql = xSql & "                 THEN CASE M_業者企業食材_単価.店舗新単価適用区分  "
            xSql = xSql & "                           WHEN 0 THEN ROUND(M_業者企業食材_単価.本部新売価*(1+M_業者企業食材_単価.店舗新売価/100)*100,0)/100 "
            xSql = xSql & "                           WHEN 1 THEN M_業者企業食材_単価.店舗新売価+M_業者企業食材_単価.本部新売価 "
            xSql = xSql & "                                  ELSE M_業者企業食材_単価.店舗新売価 "
            xSql = xSql & "                       END  "
            xSql = xSql & "                 ELSE M_業者企業食材_単価.本部新売価 "
            xSql = xSql & "             END "
            xSql = xSql & "        END AS 店舗新売価 "
            xSql = xSql & "      , CASE WHEN M_業者企業食材_単価.食材ID IS NULL THEN M_業者企業食材.店舗旧単価適用区分 ELSE M_業者企業食材_単価.店舗旧単価適用区分 END AS 店舗旧単価適用区分"
            xSql = xSql & "      , CASE WHEN M_業者企業食材_単価.食材ID IS NULL THEN M_業者企業食材.店舗新単価適用区分 ELSE M_業者企業食材_単価.店舗新単価適用区分 END AS 店舗新単価適用区分"
            xSql = xSql & "      , CASE WHEN M_業者企業食材_単価.食材ID IS NULL THEN M_業者企業食材.前回本部旧売価 ELSE M_業者企業食材_単価.前回本部旧売価 END AS 前回本部旧売価"
            xSql = xSql & "      , CASE WHEN M_業者企業食材_単価.食材ID IS NULL THEN M_業者企業食材.前回本部新売価 ELSE M_業者企業食材_単価.前回本部新売価 END AS 前回本部新売価"
            xSql = xSql & "      , CASE WHEN M_業者企業食材_単価.食材ID IS NULL THEN M_業者企業食材.前回店舗旧売価 ELSE M_業者企業食材_単価.前回店舗旧売価 END AS 前回店舗旧売価"
            xSql = xSql & "      , CASE WHEN M_業者企業食材_単価.食材ID IS NULL THEN M_業者企業食材.前回店舗新売価 ELSE M_業者企業食材_単価.前回店舗新売価 END AS 前回店舗新売価"
            xSql = xSql & "      , CASE WHEN M_業者企業食材_単価.食材ID IS NULL THEN M_業者企業食材.発注入数 ELSE M_業者企業食材_単価.発注入数 END AS 発注入数"
            xSql = xSql & "      , CASE WHEN M_業者企業食材_単価.食材ID IS NULL THEN M_業者企業食材.発注単位 ELSE M_業者企業食材_単価.発注単位 END AS 発注単位"
        Else
        'M_業者企業食材_単価のレコードが使用されていない場合
            xSql = xSql & "      , M_業者企業食材.規格 "
            xSql = xSql & "      , M_業者企業食材.規格ｶﾅ名称 "
            xSql = xSql & "      , ISNULL(M_業者企業食材.取扱開始日,'0000/00/00') AS 取扱開始日"
            xSql = xSql & "      , CASE WHEN WK_企業店舗食材.取扱終了日 < IsNull(M_業者企業食材.取扱終了日, '9999/99/99') "
            xSql = xSql & "             THEN WK_企業店舗食材.取扱終了日 "
            xSql = xSql & "             ELSE IsNull(M_業者企業食材.取扱終了日, '9999/99/99') "
            xSql = xSql & "         END AS 取扱終了日 "
            xSql = xSql & "      , M_業者企業食材.業者本部旧売価 "
            xSql = xSql & "      , M_業者企業食材.業者本部新売価 "
            xSql = xSql & "      , M_業者企業食材.業者店舗旧売価 "
            xSql = xSql & "      , M_業者企業食材.業者店舗新売価 "
            xSql = xSql & "      , M_業者企業食材.業者前回本部旧売価 "
            xSql = xSql & "      , M_業者企業食材.業者前回本部新売価 "
            xSql = xSql & "      , M_業者企業食材.業者前回店舗旧売価 "
            xSql = xSql & "      , M_業者企業食材.業者前回店舗新売価 "
            xSql = xSql & "      , M_業者企業食材.業者店舗旧単価適用区分 "
            xSql = xSql & "      , M_業者企業食材.業者店舗新単価適用区分 "
            xSql = xSql & "      , M_業者企業食材.新単価開始日 "
            xSql = xSql & "      , M_業者企業食材.本部旧売価 "
            xSql = xSql & "      , M_業者企業食材.本部新売価 "
            xSql = xSql & "      , CASE WHEN (M_店舗.FC区分=1 AND WK_企業店舗食材.配送部門CD=0) OR (WK_配送.配送FC=1 AND WK_企業店舗食材.配送部門CD<>0) "
            xSql = xSql & "             THEN CASE M_業者企業食材.店舗旧単価適用区分 "
            xSql = xSql & "                       WHEN 0 THEN ROUND(M_業者企業食材.本部旧売価*(1+M_業者企業食材.店舗旧売価/100)*100,0)/100 "
            xSql = xSql & "                       WHEN 1 THEN M_業者企業食材.店舗旧売価+M_業者企業食材.本部旧売価 "
            xSql = xSql & "                              ELSE M_業者企業食材.店舗旧売価 "
            xSql = xSql & "                   END  "
            xSql = xSql & "             ELSE M_業者企業食材.本部旧売価 "
            xSql = xSql & "         END AS 店舗旧売価 "
            xSql = xSql & "      , CASE WHEN (M_店舗.FC区分=1 AND WK_企業店舗食材.配送部門CD=0) OR (WK_配送.配送FC=1 AND WK_企業店舗食材.配送部門CD<>0) "
            xSql = xSql & "             THEN CASE M_業者企業食材.店舗新単価適用区分  "
            xSql = xSql & "                       WHEN 0 THEN ROUND(M_業者企業食材.本部新売価*(1+M_業者企業食材.店舗新売価/100)*100,0)/100 "
            xSql = xSql & "                       WHEN 1 THEN M_業者企業食材.店舗新売価+M_業者企業食材.本部新売価 "
            xSql = xSql & "                              ELSE M_業者企業食材.店舗新売価 "
            xSql = xSql & "                   END  "
            xSql = xSql & "             ELSE M_業者企業食材.本部新売価 "
            xSql = xSql & "         END AS 店舗新売価 "
            xSql = xSql & "      , M_業者企業食材.店舗旧単価適用区分 "
            xSql = xSql & "      , M_業者企業食材.店舗新単価適用区分 "
            xSql = xSql & "      , M_業者企業食材.前回本部旧売価 "
            xSql = xSql & "      , M_業者企業食材.前回本部新売価 "
            xSql = xSql & "      , M_業者企業食材.前回店舗旧売価 "
            xSql = xSql & "      , M_業者企業食材.前回店舗新売価 "
            xSql = xSql & "      , M_業者企業食材.発注入数 "
            xSql = xSql & "      , M_業者企業食材.発注単位 "
        End If

        xSql = xSql & "      , M_業者企業食材.店舗旧売価 元店舗旧売価 "
        xSql = xSql & "      , M_業者企業食材.店舗新売価 元店舗新売価 "
        xSql = xSql & "      , M_業者企業食材.単価単位 "
        xSql = xSql & "      , M_業者企業食材.消費税区分 "
        xSql = xSql & "      , M_業者企業食材.発注区分 "
        xSql = xSql & "      , M_業者企業食材.諸口区分 "
        xSql = xSql & "      , M_業者企業食材.相場品区分 "
        xSql = xSql & "      , M_業者企業食材.小数発注 "
        xSql = xSql & "      , CASE WHEN (M_店舗.FC区分=1 AND WK_企業店舗食材.配送部門CD=0) OR (WK_配送.配送FC=1 AND WK_企業店舗食材.配送部門CD<>0) THEN 1 ELSE 0 END AS 店舗単価適用ﾌﾗｸﾞ "
    End If

    If vObjArgument.getSelect_HaisoPatternCd Then
    '配送パターンCD取得の場合
        xSql = xSql & "      , CASE WHEN (WK_企業店舗食材.配送区分 = 0 AND WK_企業店舗食材.配送部門CD = 0 OR (WK_企業店舗食材.店舗CD = WK_企業店舗食材.配送部門CD)) "
        xSql = xSql & "          THEN TMP_仕入先配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD "
        xSql = xSql & "          ELSE TMP_配送部門配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD "
        xSql = xSql & "        END AS 配送ﾊﾟﾀｰﾝCD "
        xSql = xSql & "      , CASE WHEN (WK_企業店舗食材.配送区分 = 0 AND WK_企業店舗食材.配送部門CD = 0 OR (WK_企業店舗食材.店舗CD = WK_企業店舗食材.配送部門CD)) "
        xSql = xSql & "          THEN TMP_仕入先配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝ名称 "
        xSql = xSql & "          ELSE TMP_配送部門配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝ名称 "
        xSql = xSql & "        END AS 配送ﾊﾟﾀｰﾝ名称 "
    End If

    If vObjArgument.getSelect_BaikaItem Then
    '売価項目取得の場合
' Add -S- Rev 14.1.31
         If xObjDataExistsInformation.getM_GyoshaKigyoShokuzai_Tanka Then
        'M_業者企業食材_単価のレコードが使用されている場合(M_業者企業食材_単価があれば優先、無ければM_業者企業食材を使う)
            xSql = xSql & "      , CASE WHEN TMP_M_業者企業食材.開始日 = '0000/00/00' THEN "
            '開始日が'0000/00/00'ならば旧単価
            xSql = xSql & "          CASE WHEN M_業者企業食材_単価.食材ID IS NULL THEN M_業者企業食材.本部旧売価 ELSE M_業者企業食材_単価.本部旧売価 END "
            xSql = xSql & "        ELSE "
            '開始日が'0000/00/00'以外は新単価
            xSql = xSql & "          CASE WHEN M_業者企業食材_単価.食材ID IS NULL THEN M_業者企業食材.本部新売価 ELSE M_業者企業食材_単価.本部新売価 END "
            xSql = xSql & "        END 本部売価 "
            If xObjDataExistsInformation.getM_TenpoShireTankaSettei Then
            'M_店舗仕入単価端数設定にレコードが存在する場合
            xSql = xSql & "      , CASE WHEN TMP_M_業者企業食材.開始日 = '0000/00/00' THEN "
                '開始日が'0000/00/00'ならば旧単価
                xSql = xSql & "      CASE WHEN M_業者企業食材_単価.食材ID IS NULL THEN "
                xSql = xSql & "        dbo.fn_GetTenpoShiireTanka(M_業者企業食材.本部旧売価 "
                xSql = xSql & "                                     , CASE WHEN (M_店舗.FC区分=1 AND WK_企業店舗食材.配送部門CD=0) OR (WK_配送.配送FC=1 AND WK_企業店舗食材.配送部門CD<>0) "
                xSql = xSql & "                                            THEN CASE M_業者企業食材.店舗旧単価適用区分  "
                xSql = xSql & "                                                      WHEN 0 THEN ROUND(M_業者企業食材.本部旧売価*(1+M_業者企業食材.店舗旧売価/100)*100,0)/100 "
                xSql = xSql & "                                                      WHEN 1 THEN M_業者企業食材.店舗旧売価+M_業者企業食材.本部旧売価 "
                xSql = xSql & "                                                      ELSE M_業者企業食材.店舗旧売価  "
                xSql = xSql & "                                                  END  "
                xSql = xSql & "                                            ELSE M_業者企業食材.本部旧売価 "
                xSql = xSql & "                                        END "
                xSql = xSql & "                                      , CASE WHEN (M_店舗.FC区分=1 AND WK_企業店舗食材.配送部門CD=0) OR (WK_配送.配送FC=1 AND WK_企業店舗食材.配送部門CD<>0) THEN 1 ELSE 0 END "
                xSql = xSql & "                                      , VM_店舗仕入単価設定.UP率 "
                xSql = xSql & "                                      , VM_店舗仕入単価設定.UP額 "
                If xObjDataExistsInformation.getM_TenpoShireTankaHasuSettei Then
                'M_店舗仕入単価端数設定にレコードが存在する場合
                    xSql = xSql & "                                      , VM_店舗仕入単価端数設定.端数処理区分 "
                    xSql = xSql & "                                      , VM_店舗仕入単価端数設定.端数桁数 "
                Else
                    xSql = xSql & "                                      , NULL "
                    xSql = xSql & "                                      , NULL "
                End If
                xSql = xSql & "        ) "

                xSql = xSql & "      ELSE "
                xSql = xSql & "        dbo.fn_GetTenpoShiireTanka(M_業者企業食材_単価.本部旧売価 "
                xSql = xSql & "                                     , CASE WHEN (M_店舗.FC区分=1 AND WK_企業店舗食材.配送部門CD=0) OR (WK_配送.配送FC=1 AND WK_企業店舗食材.配送部門CD<>0) "
                xSql = xSql & "                                            THEN CASE M_業者企業食材_単価.店舗旧単価適用区分  "
                xSql = xSql & "                                                      WHEN 0 THEN ROUND(M_業者企業食材_単価.本部旧売価*(1+M_業者企業食材_単価.店舗旧売価/100)*100,0)/100 "
                xSql = xSql & "                                                      WHEN 1 THEN M_業者企業食材_単価.店舗旧売価+M_業者企業食材_単価.本部旧売価 "
                xSql = xSql & "                                                      ELSE M_業者企業食材_単価.店舗旧売価 "
                xSql = xSql & "                                                  END  "
                xSql = xSql & "                                            ELSE M_業者企業食材.本部旧売価 "
                xSql = xSql & "                                        END "
                xSql = xSql & "                                      , CASE WHEN (M_店舗.FC区分=1 AND WK_企業店舗食材.配送部門CD=0) OR (WK_配送.配送FC=1 AND WK_企業店舗食材.配送部門CD<>0) THEN 1 ELSE 0 END "
                xSql = xSql & "                                      , VM_店舗仕入単価設定.UP率 "
                xSql = xSql & "                                      , VM_店舗仕入単価設定.UP額 "
                If xObjDataExistsInformation.getM_TenpoShireTankaHasuSettei Then
                'M_店舗仕入単価端数設定にレコードが存在する場合
                    xSql = xSql & "                                      , VM_店舗仕入単価端数設定.端数処理区分 "
                    xSql = xSql & "                                      , VM_店舗仕入単価端数設定.端数桁数 "
                Else
                    xSql = xSql & "                                      , NULL "
                    xSql = xSql & "                                      , NULL "
                End If
                xSql = xSql & "        ) END "
                '開始日が'0000/00/00'以外は新単価
                xSql = xSql & "    ELSE "
                xSql = xSql & "      CASE WHEN M_業者企業食材_単価.食材ID IS NULL THEN "
                xSql = xSql & "        dbo.fn_GetTenpoShiireTanka(M_業者企業食材.本部新売価 "
                xSql = xSql & "                                     , CASE WHEN (M_店舗.FC区分=1 AND WK_企業店舗食材.配送部門CD=0) OR (WK_配送.配送FC=1 AND WK_企業店舗食材.配送部門CD<>0) "
                xSql = xSql & "                                            THEN CASE M_業者企業食材.店舗新単価適用区分  "
                xSql = xSql & "                                                      WHEN 0 THEN ROUND(M_業者企業食材.本部新売価*(1+M_業者企業食材.店舗新売価/100)*100,0)/100 "
                xSql = xSql & "                                                      WHEN 1 THEN M_業者企業食材.店舗新売価+M_業者企業食材.本部新売価 "
                xSql = xSql & "                                                      ELSE M_業者企業食材.店舗新売価  "
                xSql = xSql & "                                                  END  "
                xSql = xSql & "                                            ELSE M_業者企業食材.本部新売価 "
                xSql = xSql & "                                        END "
                xSql = xSql & "                                      , CASE WHEN (M_店舗.FC区分=1 AND WK_企業店舗食材.配送部門CD=0) OR (WK_配送.配送FC=1 AND WK_企業店舗食材.配送部門CD<>0) THEN 1 ELSE 0 END "
                xSql = xSql & "                                      , VM_店舗仕入単価設定.UP率 "
                xSql = xSql & "                                      , VM_店舗仕入単価設定.UP額 "
                If xObjDataExistsInformation.getM_TenpoShireTankaHasuSettei Then
                'M_店舗仕入単価端数設定にレコードが存在する場合
                    xSql = xSql & "                                      , VM_店舗仕入単価端数設定.端数処理区分 "
                    xSql = xSql & "                                      , VM_店舗仕入単価端数設定.端数桁数 "
                Else
                    xSql = xSql & "                                      , NULL "
                    xSql = xSql & "                                      , NULL "
                End If
                xSql = xSql & "        ) "

                xSql = xSql & "      ELSE "
                xSql = xSql & "        dbo.fn_GetTenpoShiireTanka(M_業者企業食材_単価.本部新売価 "
                xSql = xSql & "                                     , CASE WHEN (M_店舗.FC区分=1 AND WK_企業店舗食材.配送部門CD=0) OR (WK_配送.配送FC=1 AND WK_企業店舗食材.配送部門CD<>0) "
                xSql = xSql & "                                            THEN CASE M_業者企業食材_単価.店舗新単価適用区分  "
                xSql = xSql & "                                                      WHEN 0 THEN ROUND(M_業者企業食材_単価.本部新売価*(1+M_業者企業食材_単価.店舗新売価/100)*100,0)/100 "
                xSql = xSql & "                                                      WHEN 1 THEN M_業者企業食材_単価.店舗新売価+M_業者企業食材_単価.本部新売価 "
                xSql = xSql & "                                                      ELSE M_業者企業食材_単価.店舗新売価 "
                xSql = xSql & "                                                  END  "
                xSql = xSql & "                                            ELSE M_業者企業食材.本部新売価 "
                xSql = xSql & "                                        END "
                xSql = xSql & "                                      , CASE WHEN (M_店舗.FC区分=1 AND WK_企業店舗食材.配送部門CD=0) OR (WK_配送.配送FC=1 AND WK_企業店舗食材.配送部門CD<>0) THEN 1 ELSE 0 END "
                xSql = xSql & "                                      , VM_店舗仕入単価設定.UP率 "
                xSql = xSql & "                                      , VM_店舗仕入単価設定.UP額 "
                If xObjDataExistsInformation.getM_TenpoShireTankaHasuSettei Then
                'M_店舗仕入単価端数設定にレコードが存在する場合
                    xSql = xSql & "                                      , VM_店舗仕入単価端数設定.端数処理区分 "
                    xSql = xSql & "                                      , VM_店舗仕入単価端数設定.端数桁数 "
                Else
                    xSql = xSql & "                                      , NULL "
                    xSql = xSql & "                                      , NULL "
                End If
                xSql = xSql & "      ) END "
                xSql = xSql & "      END "

                xSql = xSql & "         AS 店舗売価 "
            Else
                xSql = xSql & "      , CASE WHEN TMP_M_業者企業食材.開始日 = '0000/00/00' THEN M_業者企業食材.本部旧売価 ELSE M_業者企業食材.本部新売価 END 店舗売価 "
            End If
        Else
        'M_業者企業食材_単価のレコードが使用されていない場合
' Add -E- Rev 14.1.31
            xSql = xSql & "      , TMP_M_業者企業食材.本部売価 "
            If xObjDataExistsInformation.getM_TenpoShireTankaSettei Then
            'M_店舗仕入単価端数設定にレコードが存在する場合
                xSql = xSql & "      , dbo.fn_GetTenpoShiireTanka(TMP_M_業者企業食材.本部売価 "
                xSql = xSql & "                                   , CASE WHEN (M_店舗.FC区分=1 AND WK_企業店舗食材.配送部門CD=0) OR (WK_配送.配送FC=1 AND WK_企業店舗食材.配送部門CD<>0) "
                xSql = xSql & "                                          THEN CASE TMP_M_業者企業食材.店舗単価適用区分  "
                xSql = xSql & "                                                    WHEN 0 THEN ROUND(TMP_M_業者企業食材.本部売価*(1+TMP_M_業者企業食材.店舗売価/100)*100,0)/100 "
                xSql = xSql & "                                                    WHEN 1 THEN TMP_M_業者企業食材.店舗売価+TMP_M_業者企業食材.本部売価 "
                xSql = xSql & "                                                    ELSE TMP_M_業者企業食材.店舗売価 "
                xSql = xSql & "                                                END  "
                xSql = xSql & "                                          ELSE TMP_M_業者企業食材.本部売価 "
                xSql = xSql & "                                      END "
                xSql = xSql & "                                    , CASE WHEN (M_店舗.FC区分=1 AND WK_企業店舗食材.配送部門CD=0) OR (WK_配送.配送FC=1 AND WK_企業店舗食材.配送部門CD<>0) THEN 1 ELSE 0 END "
                xSql = xSql & "                                    , VM_店舗仕入単価設定.UP率 "
                xSql = xSql & "                                    , VM_店舗仕入単価設定.UP額 "
                If xObjDataExistsInformation.getM_TenpoShireTankaHasuSettei Then
                'M_店舗仕入単価端数設定にレコードが存在する場合
                    xSql = xSql & "                                    , VM_店舗仕入単価端数設定.端数処理区分 "
                    xSql = xSql & "                                    , VM_店舗仕入単価端数設定.端数桁数 "
                Else
                    xSql = xSql & "                                    , NULL "
                    xSql = xSql & "                                    , NULL "
                End If
                xSql = xSql & "        ) AS 店舗売価 "
            Else
                xSql = xSql & "      , TMP_M_業者企業食材.店舗売価 "
            End If
' Add -S- Rev 14.1.31
        End If
' Add -E- Rev 14.1.31
    End If

    xSql = xSql & "   FROM (SELECT WK_食材単価.企業CD "
    xSql = xSql & "              , WK_食材単価.店舗CD "
    xSql = xSql & "              , WK_食材単価.企業食材CD "
    xSql = xSql & "              , WK_食材単価.開始日 "
    xSql = xSql & "              , WK_食材単価.終了日 "
    xSql = xSql & "              , WK_食材単価.食材ID "
    xSql = xSql & "              , WK_食材単価.食材ID枝番 "
    xSql = xSql & "              , M_店舗仕入先選択.仕入先CD "
    xSql = xSql & "              , M_店舗仕入先選択.自動検品区分 "

    If xObjDataExistsInformation.getM_TempobetsuShokuzaiShuryobiSettei Then
    'M_店舗別食材終了日設定にレコードが存在する場合
        xSql = xSql & "              , CASE WHEN IsNull(M_店舗別食材終了日設定.取扱終了日_発注仕入, '9999/99/99') < IsNull(M_店舗仕入先選択.取引終了日, '9999/99/99') "
        xSql = xSql & "                     THEN IsNull(M_店舗別食材終了日設定.取扱終了日_発注仕入, '9999/99/99') "
        xSql = xSql & "                     ELSE IsNull(M_店舗仕入先選択.取引終了日, '9999/99/99') "
        xSql = xSql & "                 END AS 取扱終了日 "
        xSql = xSql & "              , IsNull(M_店舗別食材終了日設定.取扱終了日_在庫, '9999/99/99') AS 取扱終了日_在庫 "
    Else
    'M_店舗別食材終了日設定にレコードが存在しない場合
        xSql = xSql & "              , IsNull(M_店舗仕入先選択.取引終了日, '9999/99/99') AS 取扱終了日 "
        xSql = xSql & "              , '9999/99/99' AS 取扱終了日_在庫 "
    End If
    xSql = xSql & "              , WK_食材単価.配送区分 "

    If xObjDataExistsInformation.getM_HaisoTenpoSettei Then
    'M_配送店舗設定にレコードが存在する場合
        xSql = xSql & "              , CASE WHEN WK_食材単価.配送区分=1 THEN IsNull(M_配送店舗設定.配送部門CD, 0) ELSE WK_食材単価.配送部門CD END 配送部門CD "
    Else
    'M_配送店舗設定にレコードが存在しない場合
        xSql = xSql & "              , CASE WHEN WK_食材単価.配送区分=1 THEN 0 ELSE WK_食材単価.配送部門CD END 配送部門CD "
    End If

    xSql = xSql & "           FROM (SELECT DISTINCT "
    xSql = xSql & "                        M_店舗.企業CD "
    xSql = xSql & "                      , M_店舗.店舗CD "

    If xObjDataExistsInformation.getShinShokuzai Then
    '新仕入先が設定されている食材が存在する場合
        xSql = xSql & "                  , M_食材企業単価一覧.企業食材CD "
        xSql = xSql & "                  , M_食材企業単価一覧.配送区分 "
        xSql = xSql & "                  , M_食材企業単価一覧.配送部門CD "
    Else
    '新仕入先が設定されている食材が存在しない場合
        xSql = xSql & "                  , M_企業食材.企業食材CD "
        xSql = xSql & "                  , M_企業食材.配送区分 "
        xSql = xSql & "                  , M_企業食材.配送部門CD "
    End If

    If (Not xObjDataExistsInformation.getM_ShokuzaiTenpoTanka) And (Not xObjDataExistsInformation.getM_ShokuzaiChikuTanka) Then
    'M_食材店舗単価にレコードが存在しない かつ M_食材地区単価にレコードが存在しない→CASE式は不要
        If Not xObjDataExistsInformation.getShinShokuzai Then
        '新仕入先が設定されている食材が存在しない
            xSql = xSql & "                  , '0000/00/00' AS 開始日 "
            xSql = xSql & "                  , '9999/99/99' AS 終了日 "
            xSql = xSql & "                  , M_企業食材.旧食材ID AS 食材ID"
            xSql = xSql & "                  , 0 AS 食材ID枝番 "
        Else
            xSql = xSql & "                  , M_食材企業単価一覧.開始日 "
            xSql = xSql & "                  , M_食材企業単価一覧.終了日 "
            xSql = xSql & "                  , M_食材企業単価一覧.食材ID "
            xSql = xSql & "                  , 0 AS 食材ID枝番 "
        End If
    Else
    'M_食材店舗単価にレコードが存在する 又は M_食材地区単価にレコードが存在する→CASE式が必要

        '開始日
        xSql = xSql & "                      , CASE "
        If xObjDataExistsInformation.getM_ShokuzaiTenpoTanka Then
            xSql = xSql & "                             WHEN M_食材店舗単価一覧.企業CD Is Not Null THEN M_食材店舗単価一覧.開始日 "
        End If
        If xObjDataExistsInformation.getM_ShokuzaiChikuTanka Then
            xSql = xSql & "                             WHEN M_食材地区単価一覧.企業CD Is Not Null THEN M_食材地区単価一覧.開始日 "
        End If
        If xObjDataExistsInformation.getShinShokuzai Then
            xSql = xSql & "                             ELSE M_食材企業単価一覧.開始日 "
        Else
            xSql = xSql & "                             ELSE '0000/00/00' "
        End If
        xSql = xSql & "                         END AS 開始日 "

        '終了日
        xSql = xSql & "                      , CASE "
        If xObjDataExistsInformation.getM_ShokuzaiTenpoTanka Then
            xSql = xSql & "                             WHEN M_食材店舗単価一覧.企業CD Is Not Null THEN M_食材店舗単価一覧.終了日 "
        End If
        If xObjDataExistsInformation.getM_ShokuzaiChikuTanka Then
            xSql = xSql & "                             WHEN M_食材地区単価一覧.企業CD Is Not Null THEN M_食材地区単価一覧.終了日 "
        End If
        If xObjDataExistsInformation.getShinShokuzai Then
            xSql = xSql & "                             ELSE M_食材企業単価一覧.終了日 "
        Else
            xSql = xSql & "                             ELSE '9999/99/99' "
        End If
        xSql = xSql & "                         END AS 終了日 "

        '食材ID
        xSql = xSql & "                      , CASE "
        If xObjDataExistsInformation.getM_ShokuzaiTenpoTanka Then
            xSql = xSql & "                             WHEN M_食材店舗単価一覧.企業CD Is Not Null THEN M_食材店舗単価一覧.食材ID "
        End If
        If xObjDataExistsInformation.getM_ShokuzaiChikuTanka Then
            xSql = xSql & "                             WHEN M_食材地区単価一覧.企業CD Is Not Null THEN M_食材地区単価一覧.食材ID "
        End If
        If xObjDataExistsInformation.getShinShokuzai Then
            xSql = xSql & "                             ELSE M_食材企業単価一覧.食材ID "
        Else
            xSql = xSql & "                             ELSE M_企業食材.旧食材ID "
        End If
        xSql = xSql & "                         END AS 食材ID "

        '食材ID枝番
        xSql = xSql & "                      , CASE "
        If xObjDataExistsInformation.getM_ShokuzaiTenpoTanka Then
            xSql = xSql & "                             WHEN M_食材店舗単価一覧.企業CD Is Not Null THEN M_食材店舗単価一覧.食材ID枝番 "
        End If
        If xObjDataExistsInformation.getM_ShokuzaiChikuTanka Then
            xSql = xSql & "                             WHEN M_食材地区単価一覧.企業CD Is Not Null THEN M_食材地区単価一覧.食材ID枝番 "
        End If
        xSql = xSql & "                             ELSE 0 "
        xSql = xSql & "                         END AS 食材ID枝番 "
    End If

    xSql = xSql & "                   FROM M_店舗 WITH (NOLOCK)"

    If xObjDataExistsInformation.getShinShokuzai Then
    '新仕入先が設定されている食材が存在する場合
        xSql = xSql & "                   LEFT JOIN "
        xSql = xSql & "                        M_食材企業単価一覧 WITH (NOLOCK)"
        xSql = xSql & "                     ON M_店舗.企業CD = M_食材企業単価一覧.企業CD "
    Else
    '新仕入先が設定されている食材が存在しない場合
        xSql = xSql & "                   LEFT JOIN "
        xSql = xSql & "                        M_企業食材 WITH (NOLOCK)"
        xSql = xSql & "                     ON M_店舗.企業CD = M_企業食材.企業CD "
    End If

    If xObjDataExistsInformation.getM_ShokuzaiChikuTanka Then
    'M_食材地区単価にレコードが存在する場合
        xSql = xSql & "                   LEFT JOIN "
        xSql = xSql & "                        M_食材地区単価一覧 WITH (NOLOCK)"
        xSql = xSql & "                     ON M_店舗.企業CD = M_食材地区単価一覧.企業CD "
        xSql = xSql & "                    AND M_店舗.地区CD = M_食材地区単価一覧.地区CD "
        If xObjDataExistsInformation.getShinShokuzai Then
            xSql = xSql & "                    AND M_食材企業単価一覧.企業食材CD = M_食材地区単価一覧.企業食材CD "
        Else
            xSql = xSql & "                    AND M_企業食材.企業食材CD = M_食材地区単価一覧.企業食材CD "
        End If
    End If
    
    If xObjDataExistsInformation.getM_ShokuzaiTenpoTanka Then
    'M_食材店舗単価にレコードが存在する場合
        xSql = xSql & "                   LEFT JOIN "
        xSql = xSql & "                        M_食材店舗単価一覧 WITH (NOLOCK)"
        xSql = xSql & "                     ON M_店舗.企業CD = M_食材店舗単価一覧.企業CD "
        xSql = xSql & "                    AND M_店舗.店舗CD = M_食材店舗単価一覧.店舗CD "
        If xObjDataExistsInformation.getShinShokuzai Then
            xSql = xSql & "                    AND M_食材企業単価一覧.企業食材CD = M_食材店舗単価一覧.企業食材CD "
        Else
            xSql = xSql & "                    AND M_企業食材.企業食材CD = M_食材店舗単価一覧.企業食材CD "
        End If
    End If

    xSql = xSql & "                ) WK_食材単価 "

    If xObjDataExistsInformation.getM_HaisoTenpoSettei Then
    'M_配送店舗設定にレコードが存在する場合
        xSql = xSql & "           LEFT JOIN "
        xSql = xSql & "                M_配送店舗設定 WITH (NOLOCK)"
        xSql = xSql & "             ON WK_食材単価.企業CD = M_配送店舗設定.企業CD "
        xSql = xSql & "            AND WK_食材単価.店舗CD = M_配送店舗設定.店舗CD "
    End If

    xSql = xSql & "          LEFT JOIN "
    xSql = xSql & "                M_店舗仕入先選択 WITH (NOLOCK)"
    xSql = xSql & "             ON WK_食材単価.企業CD = M_店舗仕入先選択.企業CD "

    xSql = xSql & "            AND CASE "
    If xObjDataExistsInformation.getM_HaisoTenpoSettei Then
    'M_配送店舗設定にレコードが存在する場合
        xSql = xSql & "                 WHEN WK_食材単価.配送区分 = 1 AND IsNull(M_配送店舗設定.配送部門CD, 0) <> 0 THEN M_配送店舗設定.配送部門CD "
    End If
    xSql = xSql & "                     WHEN WK_食材単価.配送区分 <> 1 AND WK_食材単価.配送部門CD <> 0 THEN WK_食材単価.配送部門CD "
    xSql = xSql & "                     ELSE WK_食材単価.店舗CD "
    xSql = xSql & "                 END = M_店舗仕入先選択.店舗CD "

    '半製品が店舗仕入先選択のレコード分出力されるのを防止
    xSql = xSql & "            AND CASE  "
    xSql = xSql & "                WHEN WK_食材単価.食材ID = 0  "
    xSql = xSql & "                THEN (  "
    xSql = xSql & "                    SELECT TOP 1"
    xSql = xSql & "                        M_店舗仕入先選択.仕入先CD "
    xSql = xSql & "                    FROM "
    xSql = xSql & "                        M_店舗仕入先選択  "
    xSql = xSql & "                    WHERE "
    xSql = xSql & "                        WK_食材単価.企業CD = M_店舗仕入先選択.企業CD  "
    xSql = xSql & "                        AND CASE  "
    xSql = xSql & "                            WHEN WK_食材単価.配送区分 <> 1  "
    xSql = xSql & "                            AND WK_食材単価.配送部門CD <> 0  "
    xSql = xSql & "                            THEN WK_食材単価.配送部門CD  "
    xSql = xSql & "                            ELSE WK_食材単価.店舗CD  "
    xSql = xSql & "                            END = M_店舗仕入先選択.店舗CD "
    xSql = xSql & "                )  "
    xSql = xSql & "                ELSE M_店舗仕入先選択.仕入先CD  "
    xSql = xSql & "                END = M_店舗仕入先選択.仕入先CD "

    If xObjDataExistsInformation.getM_TempobetsuShokuzaiShuryobiSettei Then
    'M_店舗別食材終了日設定にレコードが存在する場合
        xSql = xSql & "           LEFT JOIN "
        xSql = xSql & "                M_店舗別食材終了日設定 WITH (NOLOCK)"
        xSql = xSql & "             ON WK_食材単価.企業CD = M_店舗別食材終了日設定.企業CD "
        xSql = xSql & "            AND WK_食材単価.店舗CD = M_店舗別食材終了日設定.店舗CD "
        xSql = xSql & "            AND WK_食材単価.企業食材CD = M_店舗別食材終了日設定.企業食材CD "
    End If

    xSql = xSql & "                WHERE "
    xSql = xSql & "                    WK_食材単価.食材ID = 0  "
    xSql = xSql & "                    OR (WK_食材単価.食材ID <> 0 AND M_店舗仕入先選択.企業CD IS NOT NULL) "

    xSql = xSql & "        ) WK_企業店舗食材 "
    xSql = xSql & "  INNER JOIN "
    xSql = xSql & "        M_企業食材 WITH (NOLOCK)"
    xSql = xSql & "     ON WK_企業店舗食材.企業CD = M_企業食材.企業CD "
    xSql = xSql & "    AND WK_企業店舗食材.企業食材CD = M_企業食材.企業食材CD "
    xSql = xSql & "   LEFT JOIN "
    xSql = xSql & "        M_業者企業食材 WITH (NOLOCK)"
    xSql = xSql & "     ON WK_企業店舗食材.企業CD = M_業者企業食材.企業CD "
    xSql = xSql & "    AND WK_企業店舗食材.仕入先CD = M_業者企業食材.業者CD "
    xSql = xSql & "    AND WK_企業店舗食材.食材ID = M_業者企業食材.食材ID "

    If xObjDataExistsInformation.getM_GyoshaKigyoShokuzai_Tanka Then
    'M_業者企業食材_単価のレコードが使用されている場合
        xSql = xSql & "   LEFT JOIN "
        xSql = xSql & "        M_業者企業食材_単価 WITH (NOLOCK)"
        xSql = xSql & "     ON WK_企業店舗食材.食材ID = M_業者企業食材_単価.食材ID "
        xSql = xSql & "    AND WK_企業店舗食材.食材ID枝番 = M_業者企業食材_単価.食材ID枝番 "
    End If

    If vObjArgument.getSelect_BaikaItem Then
    '売価項目取得の場合
        xSql = xSql & "    LEFT JOIN "
        xSql = xSql & "         ( "
        xSql = xSql & "          SELECT M_業者企業食材.企業CD "
        xSql = xSql & "               , M_店舗仕入先選択.店舗CD "
        xSql = xSql & "               , M_業者企業食材.食材ID "
        xSql = xSql & "               , '0000/00/00' AS 開始日 "
        xSql = xSql & "               , M_業者企業食材.新単価開始日 AS 終了日 "
        xSql = xSql & "               , M_業者企業食材.本部旧売価 AS 本部売価 "
        xSql = xSql & "               , M_業者企業食材.店舗旧単価適用区分 AS 店舗単価適用区分 "
        xSql = xSql & "               , M_業者企業食材.店舗旧売価 AS 店舗売価 "
        xSql = xSql & "            FROM M_業者企業食材 WITH (NOLOCK)"
        xSql = xSql & "           INNER JOIN M_店舗仕入先選択 "
        xSql = xSql & "              ON M_業者企業食材.企業CD = M_店舗仕入先選択.企業CD  "
        xSql = xSql & "             AND M_業者企業食材.業者CD = M_店舗仕入先選択.仕入先CD "
        xSql = xSql & "           UNION ALL "
        xSql = xSql & "          SELECT M_業者企業食材.企業CD "
        xSql = xSql & "               , M_店舗仕入先選択.店舗CD "
        xSql = xSql & "               , M_業者企業食材.食材ID "
        xSql = xSql & "               , M_業者企業食材.新単価開始日 AS 開始日 "
        xSql = xSql & "               , '9999/99/99' AS 終了日 "
        xSql = xSql & "               , M_業者企業食材.本部新売価 AS 本部売価 "
        xSql = xSql & "               , M_業者企業食材.店舗新単価適用区分 AS 店舗単価適用区分 "
        xSql = xSql & "               , M_業者企業食材.店舗新売価 AS 店舗売価 "
        xSql = xSql & "            FROM M_業者企業食材 WITH (NOLOCK)"
        xSql = xSql & "           INNER JOIN M_店舗仕入先選択 "
        xSql = xSql & "              ON M_業者企業食材.企業CD = M_店舗仕入先選択.企業CD  "
        xSql = xSql & "             AND M_業者企業食材.業者CD = M_店舗仕入先選択.仕入先CD "
        xSql = xSql & "           WHERE IsNull(M_業者企業食材.新単価開始日, '9999/99/99') <> '9999/99/99' "
        xSql = xSql & "         ) AS TMP_M_業者企業食材 "
        xSql = xSql & "      ON WK_企業店舗食材.企業CD = TMP_M_業者企業食材.企業CD "
        xSql = xSql & "     AND WK_企業店舗食材.食材ID = TMP_M_業者企業食材.食材ID "
        xSql = xSql & "     AND CASE WHEN WK_企業店舗食材.配送部門CD <> 0 THEN WK_企業店舗食材.配送部門CD ELSE WK_企業店舗食材.店舗CD END = TMP_M_業者企業食材.店舗CD "
        xSql = xSql & "     AND WK_企業店舗食材.開始日 < TMP_M_業者企業食材.終了日 "
        xSql = xSql & "     AND WK_企業店舗食材.終了日 > TMP_M_業者企業食材.開始日 "

        If xObjDataExistsInformation.getM_TenpoShireTankaSettei Then
        'M_店舗仕入単価端数設定にレコードが存在する場合
            xSql = xSql & "    LEFT JOIN "
            xSql = xSql & "         VM_店舗仕入単価設定 "
            xSql = xSql & "      ON WK_企業店舗食材.企業CD = VM_店舗仕入単価設定.企業CD  "
            xSql = xSql & "     AND WK_企業店舗食材.店舗CD = VM_店舗仕入単価設定.店舗CD  "
            xSql = xSql & "     AND WK_企業店舗食材.仕入先CD = VM_店舗仕入単価設定.仕入先CD "
            xSql = xSql & "     AND WK_企業店舗食材.企業食材CD = VM_店舗仕入単価設定.企業食材CD "
            xSql = xSql & "     AND WK_企業店舗食材.開始日 < VM_店舗仕入単価設定.終了日 "
            xSql = xSql & "     AND WK_企業店舗食材.終了日 > VM_店舗仕入単価設定.開始日 "
        End If
        If xObjDataExistsInformation.getM_TenpoShireTankaHasuSettei Then
        'M_店舗仕入単価端数設定にレコードが存在する場合
            xSql = xSql & "    LEFT JOIN "
            xSql = xSql & "         VM_店舗仕入単価端数設定 "
            xSql = xSql & "      ON WK_企業店舗食材.企業CD = VM_店舗仕入単価端数設定.企業CD "
            xSql = xSql & "     AND WK_企業店舗食材.店舗CD = VM_店舗仕入単価端数設定.店舗CD  "
        End If
    End If

    xSql = xSql & "   LEFT JOIN "
    xSql = xSql & "        (SELECT 企業CD "
    xSql = xSql & "              , 店舗CD "
    xSql = xSql & "              , FC区分 配送FC "
    xSql = xSql & "              , 店舗名称 AS 配送部門名称 "
    xSql = xSql & "           FROM M_店舗 WITH (NOLOCK)"
    xSql = xSql & "          WHERE 店舗区分=2 "
    xSql = xSql & "        ) WK_配送 "
    xSql = xSql & "     ON WK_企業店舗食材.企業CD = WK_配送.企業CD "
    xSql = xSql & "    AND WK_企業店舗食材.配送部門CD = WK_配送.店舗CD "
    xSql = xSql & "  INNER JOIN "
    xSql = xSql & "        M_企業 WITH (NOLOCK)"
    xSql = xSql & "     ON WK_企業店舗食材.企業CD = M_企業.企業CD "
    xSql = xSql & "  INNER JOIN "
    xSql = xSql & "        M_店舗 WITH (NOLOCK)"
    xSql = xSql & "     ON WK_企業店舗食材.企業CD = M_店舗.企業CD "
    xSql = xSql & "    AND WK_企業店舗食材.店舗CD = M_店舗.店舗CD "

    If vObjArgument.getSelect_HaisoPatternCd Then
        '配送パターンCD取得の場合
        '配送部門配送パターン用
        xSql = xSql & "            LEFT JOIN  "
        xSql = xSql & "                (  "
        xSql = xSql & "                    SELECT "
        xSql = xSql & "                          WK_配送部門配送ﾊﾟﾀｰﾝ.企業CD "
        xSql = xSql & "                        , WK_配送部門配送ﾊﾟﾀｰﾝ.企業食材CD "
        xSql = xSql & "                        , WK_配送部門配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD "
        xSql = xSql & "                        , CASE WK_配送部門配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD  "
        xSql = xSql & "                            WHEN 0 THEN '基本配送'  "
        xSql = xSql & "                            ELSE M_配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝ名称  "
        xSql = xSql & "                            END AS 配送ﾊﾟﾀｰﾝ名称  "
        xSql = xSql & "                    FROM "
        xSql = xSql & "                        (  "
        xSql = xSql & "                            SELECT "
        xSql = xSql & "                                  M_企業食材.企業CD "
        xSql = xSql & "                                , M_企業食材.企業食材CD "
        xSql = xSql & "                                , M_企業食材.配送部門CD "
        xSql = xSql & "                                , M_企業食材.本部配送ﾊﾟﾀｰﾝCD AS 配送ﾊﾟﾀｰﾝCD  "
        xSql = xSql & "                            FROM "
        xSql = xSql & "                                M_企業食材  "
        xSql = xSql & "                            WHERE "
        xSql = xSql & "                                M_企業食材.配送区分 = 1  "
        xSql = xSql & "                                OR M_企業食材.配送部門CD <> 0  "
        xSql = xSql & "                            UNION ALL  "
        xSql = xSql & "                            SELECT "
        xSql = xSql & "                                  M_配送部門追加配送ﾊﾟﾀｰﾝ.企業CD "
        xSql = xSql & "                                , M_配送部門追加配送ﾊﾟﾀｰﾝ.企業食材CD "
        xSql = xSql & "                                , M_配送部門追加配送ﾊﾟﾀｰﾝ.配送部門CD "
        xSql = xSql & "                                , M_配送部門追加配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD  "
        xSql = xSql & "                            FROM "
        xSql = xSql & "                                M_配送部門追加配送ﾊﾟﾀｰﾝ "
        xSql = xSql & "                        ) AS WK_配送部門配送ﾊﾟﾀｰﾝ  "
        xSql = xSql & "                        LEFT JOIN M_配送ﾊﾟﾀｰﾝ  "
        xSql = xSql & "                            ON M_配送ﾊﾟﾀｰﾝ.企業CD = WK_配送部門配送ﾊﾟﾀｰﾝ.企業CD  "
        xSql = xSql & "                            AND M_配送ﾊﾟﾀｰﾝ.配送部門CD = WK_配送部門配送ﾊﾟﾀｰﾝ.配送部門CD  "
        xSql = xSql & "                            AND M_配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD = WK_配送部門配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD "
        xSql = xSql & "                ) AS TMP_配送部門配送ﾊﾟﾀｰﾝ "
        xSql = xSql & "                 ON TMP_配送部門配送ﾊﾟﾀｰﾝ.企業CD = WK_企業店舗食材.企業CD "
        xSql = xSql & "                 AND TMP_配送部門配送ﾊﾟﾀｰﾝ.企業食材CD = WK_企業店舗食材.企業食材CD "
        xSql = xSql & "                 AND (WK_企業店舗食材.配送区分 = 1 OR WK_企業店舗食材.配送部門CD <> 0) "
        xSql = xSql & "                 AND WK_企業店舗食材.配送部門CD <> WK_企業店舗食材.店舗CD "
        
        '仕入先配送パターン用
        xSql = xSql & "            LEFT JOIN  "
        xSql = xSql & "                (  "
        xSql = xSql & "                    SELECT "
        xSql = xSql & "                          WK_仕入先配送ﾊﾟﾀｰﾝ.企業CD "
        xSql = xSql & "                        , WK_仕入先配送ﾊﾟﾀｰﾝ.企業食材CD "
        xSql = xSql & "                        , WK_仕入先配送ﾊﾟﾀｰﾝ.食材ID "
        xSql = xSql & "                        , WK_仕入先配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD "
        xSql = xSql & "                        , CASE WK_仕入先配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD  "
        xSql = xSql & "                            WHEN 0 THEN '基本配送'  "
        xSql = xSql & "                            ELSE M_仕入先配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝ名称  "
        xSql = xSql & "                            END AS 配送ﾊﾟﾀｰﾝ名称  "
        xSql = xSql & "                    FROM "
        xSql = xSql & "                        (  "
        xSql = xSql & "                            SELECT "
        xSql = xSql & "                                  M_業者企業食材.企業CD "
        xSql = xSql & "                                , M_業者企業食材.企業食材CD "
        xSql = xSql & "                                , M_業者企業食材.食材ID "
        xSql = xSql & "                                , M_業者企業食材.業者CD AS 仕入先CD "
        xSql = xSql & "                                , M_業者企業食材.配送ﾊﾟﾀｰﾝCD  "
        xSql = xSql & "                            FROM "
        xSql = xSql & "                                M_業者企業食材  "
        xSql = xSql & "                            UNION ALL  "
        xSql = xSql & "                            SELECT "
        xSql = xSql & "                                  M_仕入先追加配送ﾊﾟﾀｰﾝ.企業CD "
        xSql = xSql & "                                , M_仕入先追加配送ﾊﾟﾀｰﾝ.企業食材CD "
        xSql = xSql & "                                , M_仕入先追加配送ﾊﾟﾀｰﾝ.食材ID "
        xSql = xSql & "                                , M_仕入先追加配送ﾊﾟﾀｰﾝ.仕入先CD "
        xSql = xSql & "                                , M_仕入先追加配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD  "
        xSql = xSql & "                            FROM "
        xSql = xSql & "                                M_仕入先追加配送ﾊﾟﾀｰﾝ "
        xSql = xSql & "                        ) AS WK_仕入先配送ﾊﾟﾀｰﾝ  "
        xSql = xSql & "                        LEFT JOIN M_仕入先配送ﾊﾟﾀｰﾝ  "
        xSql = xSql & "                            ON M_仕入先配送ﾊﾟﾀｰﾝ.企業CD = WK_仕入先配送ﾊﾟﾀｰﾝ.企業CD  "
        xSql = xSql & "                            AND M_仕入先配送ﾊﾟﾀｰﾝ.仕入先CD = WK_仕入先配送ﾊﾟﾀｰﾝ.仕入先CD  "
        xSql = xSql & "                            AND M_仕入先配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD = WK_仕入先配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD "
        xSql = xSql & "                ) AS TMP_仕入先配送ﾊﾟﾀｰﾝ "
        xSql = xSql & "                 ON TMP_仕入先配送ﾊﾟﾀｰﾝ.食材ID = WK_企業店舗食材.食材ID "
        xSql = xSql & "                 AND ((WK_企業店舗食材.配送区分 = 0 AND WK_企業店舗食材.配送部門CD = 0) OR (WK_企業店舗食材.店舗CD = WK_企業店舗食材.配送部門CD)) "
    End If

    If xObjDataExistsInformation.getM_ShiyoShokuzaiSentaku_Gyotai Then
    'M_使用食材選択(業態)にレコードが存在する場合
        xSql = xSql & "   LEFT JOIN "
        xSql = xSql & "        (SELECT * FROM M_使用食材選択 WITH (NOLOCK) WHERE 区分=0) WK_業態食材 "
        xSql = xSql & "     ON WK_企業店舗食材.企業CD = WK_業態食材.企業CD "
        xSql = xSql & "    AND M_店舗.業態CD = WK_業態食材.KeyCD "
        xSql = xSql & "    AND WK_企業店舗食材.企業食材CD = WK_業態食材.企業食材CD "
    End If
    If xObjDataExistsInformation.getM_ShiyoShokuzaiSentaku_Tenpo Then
    'M_使用食材選択(店舗)にレコードが存在する場合
        xSql = xSql & "   LEFT JOIN "
        xSql = xSql & "        (SELECT * FROM M_使用食材選択 WITH (NOLOCK) WHERE 区分=1) WK_店舗食材 "
        xSql = xSql & "     ON WK_企業店舗食材.企業CD = WK_店舗食材.企業CD "
        xSql = xSql & "    AND WK_企業店舗食材.店舗CD = WK_店舗食材.KeyCD "
        xSql = xSql & "    AND WK_企業店舗食材.企業食材CD = WK_店舗食材.企業食材CD "
    End If
    xSql = xSql & "  WHERE (   (M_企業食材.半製品区分 = 0 AND M_業者企業食材.食材ID Is Not Null) "
    xSql = xSql & "         OR M_企業食材.半製品区分 = 1 "
    xSql = xSql & "        ) "
    If xObjDataExistsInformation.getM_ShiyoShokuzaiSentaku_Gyotai Then
    'M_使用食材選択(業態)にレコードが存在する場合
        xSql = xSql & "    AND WK_業態食材.企業食材CD IS NULL "
    End If
    If xObjDataExistsInformation.getM_ShiyoShokuzaiSentaku_Tenpo Then
    'M_使用食材選択(店舗)にレコードが存在する場合
        xSql = xSql & "    AND WK_店舗食材.企業食材CD IS NULL "
    End If

    '生成SQLを返却
    cfGetSubQuery_TenpoShiyoShokuzai = xSql
    
End Function

'************************************************************************
'*  関数名      : afGetDataExistsInformation()
'*  機能概要    : 各テーブルのレコード有無(JOINの必要有無)を取得しオブジェクトにセット
'*  引数        : ByVal vObjArgument : Argument_TenpoShiyoShokuzaiオブジェクト(IN)
'*              : ByRef rObjDataExistsInformation : DataExistsInformationForTenpoShiyoShokuzaiオブジェクト(IN/OUT)
'*  戻り値      : True：成功、False：失敗
'*  備考        :
'*  更新履歴    : Rev YY.MM.DD 新規作成 by 田坂
'************************************************************************
Function afGetDataExistsInformation(ByVal vObjArgument As cArgument_TenpoShiyoShokuzai, ByRef rObjDataExistsInformation As cDataExistsInfoTenpoShokuzai)
    Dim xModuleNm As String
    
    Dim xSql As String
    Dim xKigyoCd As Long
    Dim xTempTbl() As String

On Error Resume Next

    xModuleNm = "afGetDataExistsInformation"
    
    xKigyoCd = agintP_KigyoCd

    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "     (SELECT 1 WHERE EXISTS (SELECT * FROM M_企業食材 WITH (NOLOCK) WHERE 企業CD = " & xKigyoCd & " AND  新食材ID > 0)) "
    xSql = xSql & "    ,(SELECT 1 WHERE EXISTS (SELECT * FROM M_食材地区単価 WITH (NOLOCK) WHERE 企業CD = " & xKigyoCd & ")) "
    xSql = xSql & "    ,(SELECT 1 WHERE EXISTS (SELECT * FROM M_食材店舗単価 WITH (NOLOCK) WHERE 企業CD = " & xKigyoCd & ")) "
    xSql = xSql & "    ,(SELECT 1 WHERE EXISTS (SELECT * FROM M_配送店舗設定 WITH (NOLOCK) WHERE 企業CD = " & xKigyoCd & ")) "
    xSql = xSql & "    ,(SELECT 1 WHERE EXISTS (SELECT * FROM M_店舗別食材終了日設定 WITH (NOLOCK) WHERE 企業CD = " & xKigyoCd & ")) "
    xSql = xSql & "    ,(SELECT 1 WHERE EXISTS (SELECT * FROM M_使用食材選択 WITH (NOLOCK) WHERE 企業CD = " & xKigyoCd & " AND 区分 = 0)) "
    xSql = xSql & "    ,(SELECT 1 WHERE EXISTS (SELECT * FROM M_使用食材選択 WITH (NOLOCK) WHERE 企業CD = " & xKigyoCd & " AND 区分 = 1)) "
    xSql = xSql & "    ,(SELECT 1 WHERE EXISTS (SELECT * FROM M_店舗仕入単価設定 WITH (NOLOCK) WHERE 企業CD = " & xKigyoCd & ")) "
    xSql = xSql & "    ,(SELECT 1 WHERE EXISTS (SELECT * FROM M_店舗仕入単価端数設定 WITH (NOLOCK) WHERE 企業CD = " & xKigyoCd & ")) "
    xSql = xSql & "    ,(SELECT 1 WHERE EXISTS (SELECT * FROM M_食材地区単価一覧 WHERE 企業CD = " & xKigyoCd & " AND 食材ID枝番 > 0) OR EXISTS (SELECT * FROM M_食材店舗単価一覧 WHERE 企業CD = " & xKigyoCd & " AND 食材ID枝番 > 0)) "
    
    'SQL実行
    Select Case cDaoSel2Mem(xSql, xTempTbl)
    Case SQL_NG
        'ログ出力
        Call csPutLog(xModuleNm, dbErrDescription, agstrP_LogFileNm)
        Exit Function
    Case SQL_DATA_NONE
        Call csPutLog(xModuleNm, dbErrDescription, agstrP_LogFileNm)
        Exit Function
    Case Else
        '企業単位でデータがあったテーブルをTrueにする
        '新食材
        If xTempTbl(0, 0) = 1 Then
            rObjDataExistsInformation.letShinShokuzai = True
        End If

        'M_食材地区単価
        If xTempTbl(1, 0) = 1 Then
            rObjDataExistsInformation.letM_ShokuzaiChikuTanka = True
        End If
        'M_食材店舗単価
        If xTempTbl(2, 0) = 1 Then
            rObjDataExistsInformation.letM_ShokuzaiTenpoTanka = True
        End If
        'M_配送店舗設定
        If xTempTbl(3, 0) = 1 Then
            rObjDataExistsInformation.letM_HaisoTenpoSettei = True
        End If
        'M_店舗別食材終了日設定
        If xTempTbl(4, 0) = 1 Then
            rObjDataExistsInformation.letM_TempobetsuShokuzaiShuryobiSettei = True
        End If
        'M_使用食材選択(業態)
        If xTempTbl(5, 0) = 1 Then
            rObjDataExistsInformation.letM_ShiyoShokuzaiSentaku_Gyotai = True
        End If
        'M_使用食材選択(店舗)
        If xTempTbl(6, 0) = 1 Then
            rObjDataExistsInformation.letM_ShiyoShokuzaiSentaku_Tenpo = True
        End If
        'M_店舗仕入単価設定
        If xTempTbl(7, 0) = 1 Then
            rObjDataExistsInformation.letM_TenpoShireTankaSettei = True
        End If
        'M_店舗仕入単価端数設定
        If xTempTbl(8, 0) = 1 Then
            rObjDataExistsInformation.letM_TenpoShireTankaHasuSettei = True
        End If
        'M_業者企業食材_単価
        If xTempTbl(9, 0) = 1 Then
            rObjDataExistsInformation.letM_GyoshaKigyoShokuzai_Tanka = True
        End If

        afGetDataExistsInformation = True
    End Select

End Function
'
'Public Function cfGetTenpoShiyoSyokuzaiListSqlSubQuery_Syokuzai() As String
''************************************************************************
''*  関数名      : Function cfGetTenpoShiyoSyokuzaiListSqlSubQuery_Syokuzai()
''*  機能概要    : 店舗使用食材一覧のサブクエリを生成(食材のみ)
''*  引数        :
''*  戻り値      : SQL文字列
''*  備考        : VM_店舗使用食材一覧を共通関数化
''*              : 食材のみ（半製品対象外）
''*  更新履歴　  : 2013/12/11 Rev 13.12.11 新規作成 by 福岡
''************************************************************************
'    Dim xSql As String
'
'    xSql = ""
'    xSql = xSql & " SELECT WK_企業店舗食材.企業CD "
'    xSql = xSql & "      , M_企業.企業名称 "
'    xSql = xSql & "      , WK_企業店舗食材.店舗CD "
'    xSql = xSql & "      , M_店舗.店舗名称 "
'    xSql = xSql & "      , M_店舗.業態CD "
'    xSql = xSql & "      , M_店舗.FC区分 "
'    xSql = xSql & "      , M_店舗.FCｵｰﾅｰ企業CD "
'    xSql = xSql & "      , M_店舗.FAX番号 "
'    xSql = xSql & "      , WK_企業店舗食材.開始日 "
'    xSql = xSql & "      , WK_企業店舗食材.終了日 "
'    xSql = xSql & "      , WK_企業店舗食材.食材ID "
'    xSql = xSql & "      , WK_企業店舗食材.仕入先CD "
'    xSql = xSql & "      , WK_企業店舗食材.自動検品区分 "
'    xSql = xSql & "      , M_業者企業食材.取扱開始日 "
'    xSql = xSql & "      , CASE WHEN WK_企業店舗食材.取扱終了日 < IsNull(M_業者企業食材.取扱終了日, '9999/99/99') "
'    xSql = xSql & "             THEN WK_企業店舗食材.取扱終了日 "
'    xSql = xSql & "             ELSE IsNull(M_業者企業食材.取扱終了日, '9999/99/99') "
'    xSql = xSql & "         END AS 取扱終了日 "
'    xSql = xSql & "      , WK_企業店舗食材.取扱終了日_在庫 "
'    xSql = xSql & "      , WK_企業店舗食材.配送区分 "
'    xSql = xSql & "      , CASE WHEN WK_企業店舗食材.配送部門CD = WK_企業店舗食材.店舗CD THEN 0 ELSE WK_企業店舗食材.配送部門CD END AS 配送部門CD "
'    xSql = xSql & "      , M_企業食材.調理単位CD "
'    xSql = xSql & "      , M_企業食材.調理倍率 "
'    xSql = xSql & "      , M_企業食材.企業食材CD "
'    xSql = xSql & "      , M_企業食材.企業食材名称 "
'    xSql = xSql & "      , M_企業食材.企業食材ｶﾅ名称 "
'    xSql = xSql & "      , M_企業食材.半製品区分 "
'    xSql = xSql & "      , M_企業食材.大分類CD "
'    xSql = xSql & "      , M_企業食材.中分類CD "
'    xSql = xSql & "      , M_企業食材.本部入数 "
'    xSql = xSql & "      , M_企業食材.本部在庫単位 "
'    xSql = xSql & "      , M_企業食材.本部発注単位 "
'    xSql = xSql & "      , M_企業食材.新振替単価開始日 "
'    xSql = xSql & "      , M_企業食材.振替単価 "
'    xSql = xSql & "      , M_企業食材.振替単価適用区分 "
'    xSql = xSql & "      , M_企業食材.新振替単価 "
'    xSql = xSql & "      , M_企業食材.新振替単価適用区分 "
'    xSql = xSql & "      , M_企業食材.新半製品開始日 "
'    xSql = xSql & "      , M_企業食材.半製品原価 "
'    xSql = xSql & "      , M_企業食材.新半製品原価 "
'    xSql = xSql & "      , M_企業食材.本部配送ﾊﾟﾀｰﾝCD "
'    xSql = xSql & "      , M_企業食材.ロス管理対象区分 "
'    xSql = xSql & "      , M_業者企業食材.業者食材CD "
'    xSql = xSql & "      , M_業者企業食材.業者食材名称 "
'    xSql = xSql & "      , M_業者企業食材.業者食材ｶﾅ名称 "
'    xSql = xSql & "      , M_業者企業食材.規格 "
'    xSql = xSql & "      , M_業者企業食材.規格ｶﾅ名称 "
'    xSql = xSql & "      , M_業者企業食材.本部旧売価 "
'    xSql = xSql & "      , CASE WHEN (M_店舗.FC区分=1 AND WK_企業店舗食材.配送部門CD=0) OR (WK_配送.配送FC=1 AND WK_企業店舗食材.配送部門CD<>0) "
'    xSql = xSql & "             THEN CASE M_業者企業食材.店舗旧単価適用区分 "
'    xSql = xSql & "                       WHEN 0 THEN ROUND(M_業者企業食材.本部旧売価*(1+M_業者企業食材.店舗旧売価/100)*100,0)/100 "
'    xSql = xSql & "                       WHEN 1 THEN M_業者企業食材.店舗旧売価+M_業者企業食材.本部旧売価 "
'    xSql = xSql & "                              ELSE M_業者企業食材.店舗旧売価 "
'    xSql = xSql & "                   END  "
'    xSql = xSql & "             ELSE M_業者企業食材.本部旧売価 "
'    xSql = xSql & "         END AS 店舗旧売価 "
'    xSql = xSql & "      , M_業者企業食材.店舗旧単価適用区分 "
'    xSql = xSql & "      , M_業者企業食材.店舗旧売価 元店舗旧売価 "
'    xSql = xSql & "      , M_業者企業食材.新単価開始日 "
'    xSql = xSql & "      , M_業者企業食材.本部新売価 "
'    xSql = xSql & "      , CASE WHEN (M_店舗.FC区分=1 AND WK_企業店舗食材.配送部門CD=0) OR (WK_配送.配送FC=1 AND WK_企業店舗食材.配送部門CD<>0) "
'    xSql = xSql & "             THEN CASE M_業者企業食材.店舗新単価適用区分  "
'    xSql = xSql & "                       WHEN 0 THEN ROUND(M_業者企業食材.本部新売価*(1+M_業者企業食材.店舗新売価/100)*100,0)/100 "
'    xSql = xSql & "                       WHEN 1 THEN M_業者企業食材.店舗新売価+M_業者企業食材.本部新売価 "
'    xSql = xSql & "                              ELSE M_業者企業食材.店舗新売価 "
'    xSql = xSql & "                   END  "
'    xSql = xSql & "             ELSE M_業者企業食材.本部新売価 "
'    xSql = xSql & "         END AS 店舗新売価 "
'    xSql = xSql & "      , M_業者企業食材.店舗新単価適用区分 "
'    xSql = xSql & "      , M_業者企業食材.店舗新売価 元店舗新売価 "
'    xSql = xSql & "      , M_業者企業食材.前回本部旧売価 "
'    xSql = xSql & "      , M_業者企業食材.前回本部新売価 "
'    xSql = xSql & "      , M_業者企業食材.前回店舗旧売価 "
'    xSql = xSql & "      , M_業者企業食材.前回店舗新売価 "
'    xSql = xSql & "      , M_業者企業食材.業者本部旧売価 "
'    xSql = xSql & "      , M_業者企業食材.業者本部新売価 "
'    xSql = xSql & "      , M_業者企業食材.業者店舗旧売価 "
'    xSql = xSql & "      , M_業者企業食材.業者店舗新売価 "
'    xSql = xSql & "      , M_業者企業食材.業者前回本部旧売価 "
'    xSql = xSql & "      , M_業者企業食材.業者前回本部新売価 "
'    xSql = xSql & "      , M_業者企業食材.業者前回店舗旧売価 "
'    xSql = xSql & "      , M_業者企業食材.業者前回店舗新売価 "
'    xSql = xSql & "      , M_業者企業食材.業者店舗旧単価適用区分 "
'    xSql = xSql & "      , M_業者企業食材.業者店舗新単価適用区分 "
'    xSql = xSql & "      , M_業者企業食材.単価単位 "
'    xSql = xSql & "      , M_業者企業食材.発注入数 "
'    xSql = xSql & "      , M_業者企業食材.発注単位 "
'    xSql = xSql & "      , M_業者企業食材.消費税区分 "
'    xSql = xSql & "      , M_業者企業食材.発注区分 "
'    xSql = xSql & "      , M_業者企業食材.諸口区分 "
'    xSql = xSql & "      , M_業者企業食材.相場品区分 "
'    xSql = xSql & "      , M_業者企業食材.配送ﾊﾟﾀｰﾝCD "
'    xSql = xSql & "      , CASE WHEN (M_店舗.FC区分=1 AND WK_企業店舗食材.配送部門CD=0) OR (WK_配送.配送FC=1 AND WK_企業店舗食材.配送部門CD<>0) THEN 1 ELSE 0 END AS 店舗単価適用ﾌﾗｸﾞ "
'    xSql = xSql & "   FROM (SELECT WK_食材単価.企業CD "
'    xSql = xSql & "              , WK_食材単価.店舗CD "
'    xSql = xSql & "              , WK_食材単価.企業食材CD "
'    xSql = xSql & "              , WK_食材単価.開始日 "
'    xSql = xSql & "              , WK_食材単価.終了日 "
'    xSql = xSql & "              , WK_食材単価.食材ID "
'    xSql = xSql & "              , M_店舗仕入先選択.仕入先CD "
'    xSql = xSql & "              , M_店舗仕入先選択.自動検品区分 "
'    xSql = xSql & "              , CASE WHEN IsNull(M_店舗別食材終了日設定.取扱終了日_発注仕入, '9999/99/99') < IsNull(M_店舗仕入先選択.取引終了日, '9999/99/99') "
'    xSql = xSql & "                     THEN IsNull(M_店舗別食材終了日設定.取扱終了日_発注仕入, '9999/99/99') "
'    xSql = xSql & "                     ELSE IsNull(M_店舗仕入先選択.取引終了日, '9999/99/99') "
'    xSql = xSql & "                 END AS 取扱終了日 "
'    xSql = xSql & "              , IsNull(M_店舗別食材終了日設定.取扱終了日_在庫, '9999/99/99') AS 取扱終了日_在庫 "
'    xSql = xSql & "              , WK_食材単価.配送区分 "
'    xSql = xSql & "              , CASE WHEN WK_食材単価.配送区分=1 THEN IsNull(M_配送店舗設定.配送部門CD, 0) ELSE WK_食材単価.配送部門CD END 配送部門CD "
'    xSql = xSql & "           FROM (SELECT DISTINCT "
'    xSql = xSql & "                        M_店舗.企業CD "
'    xSql = xSql & "                      , M_店舗.店舗CD "
'    xSql = xSql & "                      , M_食材企業単価一覧.企業食材CD "
'    xSql = xSql & "                      , M_食材企業単価一覧.配送区分 "
'    xSql = xSql & "                      , M_食材企業単価一覧.配送部門CD "
'    xSql = xSql & "                      , CASE WHEN M_食材店舗単価一覧.企業CD Is Not Null THEN M_食材店舗単価一覧.開始日 "
'    xSql = xSql & "                             WHEN M_食材地区単価一覧.企業CD Is Not Null THEN M_食材地区単価一覧.開始日 "
'    xSql = xSql & "                             ELSE M_食材企業単価一覧.開始日 "
'    xSql = xSql & "                         END AS 開始日 "
'    xSql = xSql & "                      , CASE WHEN M_食材店舗単価一覧.企業CD Is Not Null THEN M_食材店舗単価一覧.終了日 "
'    xSql = xSql & "                             WHEN M_食材地区単価一覧.企業CD Is Not Null THEN M_食材地区単価一覧.終了日 "
'    xSql = xSql & "                             ELSE M_食材企業単価一覧.終了日 "
'    xSql = xSql & "                         END AS 終了日 "
'    xSql = xSql & "                      , CASE WHEN M_食材店舗単価一覧.企業CD Is Not Null THEN M_食材店舗単価一覧.食材ID "
'    xSql = xSql & "                             WHEN M_食材地区単価一覧.企業CD Is Not Null THEN M_食材地区単価一覧.食材ID "
'    xSql = xSql & "                             ELSE M_食材企業単価一覧.食材ID "
'    xSql = xSql & "                         END AS 食材ID "
'    xSql = xSql & "                   FROM M_店舗 WITH (NOLOCK)"
'    xSql = xSql & "                   LEFT JOIN "
'    xSql = xSql & "                        M_食材企業単価一覧 WITH (NOLOCK)"
'    xSql = xSql & "                     ON M_店舗.企業CD = M_食材企業単価一覧.企業CD "
'    xSql = xSql & "                   LEFT JOIN "
'    xSql = xSql & "                        M_食材地区単価一覧 WITH (NOLOCK)"
'    xSql = xSql & "                     ON M_店舗.企業CD = M_食材地区単価一覧.企業CD "
'    xSql = xSql & "                    AND M_店舗.地区CD = M_食材地区単価一覧.地区CD "
'    xSql = xSql & "                    AND M_食材企業単価一覧.企業食材CD = M_食材地区単価一覧.企業食材CD "
'    xSql = xSql & "                   LEFT JOIN "
'    xSql = xSql & "                        M_食材店舗単価一覧 WITH (NOLOCK)"
'    xSql = xSql & "                     ON M_店舗.企業CD = M_食材店舗単価一覧.企業CD "
'    xSql = xSql & "                    AND M_店舗.店舗CD = M_食材店舗単価一覧.店舗CD "
'    xSql = xSql & "                    AND M_食材企業単価一覧.企業食材CD = M_食材店舗単価一覧.企業食材CD "
'    xSql = xSql & "                ) WK_食材単価 "
'    xSql = xSql & "           LEFT JOIN "
'    xSql = xSql & "                M_配送店舗設定 WITH (NOLOCK)"
'    xSql = xSql & "             ON WK_食材単価.企業CD = M_配送店舗設定.企業CD "
'    xSql = xSql & "            AND WK_食材単価.店舗CD = M_配送店舗設定.店舗CD "
'    xSql = xSql & "          INNER JOIN "
'    xSql = xSql & "                M_店舗仕入先選択 WITH (NOLOCK)"
'    xSql = xSql & "             ON WK_食材単価.企業CD = M_店舗仕入先選択.企業CD "
'    xSql = xSql & "            AND CASE WHEN WK_食材単価.配送区分 = 1 AND IsNull(M_配送店舗設定.配送部門CD, 0) <> 0 THEN M_配送店舗設定.配送部門CD "
'    xSql = xSql & "                     WHEN WK_食材単価.配送区分 <> 1 AND WK_食材単価.配送部門CD <> 0 THEN WK_食材単価.配送部門CD "
'    xSql = xSql & "                     ELSE WK_食材単価.店舗CD "
'    xSql = xSql & "                 END = M_店舗仕入先選択.店舗CD "
'    xSql = xSql & "           LEFT JOIN "
'    xSql = xSql & "                M_店舗別食材終了日設定 WITH (NOLOCK)"
'    xSql = xSql & "             ON WK_食材単価.企業CD = M_店舗別食材終了日設定.企業CD "
'    xSql = xSql & "            AND WK_食材単価.店舗CD = M_店舗別食材終了日設定.店舗CD "
'    xSql = xSql & "            AND WK_食材単価.企業食材CD = M_店舗別食材終了日設定.企業食材CD "
'    xSql = xSql & "        ) WK_企業店舗食材 "
'    xSql = xSql & "  INNER JOIN "
'    xSql = xSql & "        M_企業食材 WITH (NOLOCK)"
'    xSql = xSql & "     ON WK_企業店舗食材.企業CD = M_企業食材.企業CD "
'    xSql = xSql & "    AND WK_企業店舗食材.企業食材CD = M_企業食材.企業食材CD "
'    xSql = xSql & "   LEFT JOIN "
'    xSql = xSql & "        M_業者企業食材 WITH (NOLOCK)"
'    xSql = xSql & "     ON WK_企業店舗食材.企業CD = M_業者企業食材.企業CD "
'    xSql = xSql & "    AND WK_企業店舗食材.仕入先CD = M_業者企業食材.業者CD "
'    xSql = xSql & "    AND WK_企業店舗食材.食材ID = M_業者企業食材.食材ID "
'    xSql = xSql & "   LEFT JOIN "
'    xSql = xSql & "        (SELECT 企業CD "
'    xSql = xSql & "              , 店舗CD "
'    xSql = xSql & "              , FC区分 配送FC "
'    xSql = xSql & "           FROM M_店舗 WITH (NOLOCK)"
'    xSql = xSql & "          WHERE 店舗区分=2 "
'    xSql = xSql & "        ) WK_配送 "
'    xSql = xSql & "     ON WK_企業店舗食材.企業CD = WK_配送.企業CD "
'    xSql = xSql & "    AND WK_企業店舗食材.配送部門CD = WK_配送.店舗CD "
'    xSql = xSql & "  INNER JOIN "
'    xSql = xSql & "        M_企業 WITH (NOLOCK)"
'    xSql = xSql & "     ON WK_企業店舗食材.企業CD = M_企業.企業CD "
'    xSql = xSql & "  INNER JOIN "
'    xSql = xSql & "        M_店舗 WITH (NOLOCK)"
'    xSql = xSql & "     ON WK_企業店舗食材.企業CD = M_店舗.企業CD "
'    xSql = xSql & "    AND WK_企業店舗食材.店舗CD = M_店舗.店舗CD "
'    xSql = xSql & "   LEFT JOIN "
'    xSql = xSql & "        (SELECT * FROM M_使用食材選択 WITH (NOLOCK) WHERE 区分=0) WK_業態食材 "
'    xSql = xSql & "     ON WK_企業店舗食材.企業CD = WK_業態食材.企業CD "
'    xSql = xSql & "    AND M_店舗.業態CD = WK_業態食材.KeyCD "
'    xSql = xSql & "    AND WK_企業店舗食材.企業食材CD = WK_業態食材.企業食材CD "
'    xSql = xSql & "   LEFT JOIN "
'    xSql = xSql & "        (SELECT * FROM M_使用食材選択 WITH (NOLOCK) WHERE 区分=1) WK_店舗食材 "
'    xSql = xSql & "     ON WK_企業店舗食材.企業CD = WK_店舗食材.企業CD "
'    xSql = xSql & "    AND WK_企業店舗食材.店舗CD = WK_店舗食材.KeyCD "
'    xSql = xSql & "    AND WK_企業店舗食材.企業食材CD = WK_店舗食材.企業食材CD "
'    xSql = xSql & "  WHERE WK_業態食材.企業食材CD IS NULL "
'    xSql = xSql & "    AND WK_店舗食材.企業食材CD IS NULL "
'    xSql = xSql & "    AND M_企業食材.半製品区分 = 0 "
'    xSql = xSql & "    AND (M_企業食材.半製品区分 = 0 AND M_業者企業食材.食材ID Is Not Null) "  '-- 食材のみ
'
'    '生成SQLを返却
'    cfGetTenpoShiyoSyokuzaiListSqlSubQuery_Syokuzai = xSql
'
'End Function
'

