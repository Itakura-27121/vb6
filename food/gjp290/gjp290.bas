Attribute VB_Name = "gjp290mdl"
'************************************************************************
'*  ファイル名  : GJP290
'*  機能概要    : ﾙｰﾄ別ﾋﾟｯｷﾝｸﾞﾘｽﾄ(バックアップセンター用)
'*  備考        :
'*  更新履歴    : Rev 12.8.1   [バックアップセンター] gjp180からの複製
'*              :              H_発注F、H_発注予定Fを参照するように修正 by 吉村
'*              : Rev 13.1.22  条件誤りを修正
'*              : Rev 23.10.27 ルート別ピッキングリストタイムアウトエラー改善 by 廣瀬
'************************************************************************
Option Explicit

'■定数
Private Const CONST_PROGRAM_ID = "gjp290"
Private Const CONST_PROGRAM_ID_ERR = "Err_gjp290"
'検索条件 -- 表示条件①
Private Const C_DISP_PARAM_STORE = 1
Private Const C_DISP_PARAM_FOOD = 2
Private Const C_DISP_PARAM_FOOD_UNIT = 3
'検索条件 -- 日付指定名称
Private Const C_DATE_TYPE_NAME_1 = "納品日"
Private Const C_DATE_TYPE_NAME_2 = "受注日"
'検索条件 -- 配送ﾙｰﾄCD
Private Const C_ROUTE_NOSELECT = "NOSELECT" '選択無し
Private Const C_ROUTE_NOSETTING = "99999"   '未設定
'検索条件 -- 仕分ｸﾞﾙｰﾌﾟCD
Private Const C_SHIWAKE_NODISP = "0"        '非表示
Private Const C_SHIWAKE_ALL_PLUS = "50000"  '全営業所で選択可能な仕分ｸﾞﾙｰﾌﾟCDに加算されている数値
Private Const C_SHIWAKE_ONLY = "99999"      '全仕分ｸﾞﾙｰﾌﾟ表示（設定分食材のみ）
Private Const C_SHIWAKE_INCLUDE = "99998"   '全仕分ｸﾞﾙｰﾌﾟ表示（未設定分食材含む）
'検索条件 -- 企業CD
Private Const C_KIGYOU_NOSELECT = "0"       '選択無し
'検索条件 -- ロケーション
Private Const C_LOCATION_KBN_NODISP = 0
Private Const C_LOCATION_KBN_HEADER = 1
Private Const C_LOCATION_KBN_MEISAI = 2
Private Const C_LOCATION_SEL_NOSELECT = "0"
Private Const C_LOCATION_SEL_NOSET = "99999"

'■変数
Dim agLogFlg                As String   'ﾛｸﾞ吐出しﾌﾗｸﾞ(INIより取得)
'ｺﾏﾝﾄﾞﾗｲﾝ引数
Dim apstrCmdLine()          As String   'ｺﾏﾝﾄﾞﾗｲﾝ引数格納配列
Dim aplngShiireCd           As Long     '仕入先CD
Dim aplngSessionID          As Long     'ｾｯｼｮﾝID
Dim apstrSakuseiDate        As String   '作成日時
Dim apstrProgramId          As String   'ﾌﾟﾛｸﾞﾗﾑID
Dim apstrUserId             As String   'ﾕｰｻﾞｰID
Dim apintDispParam          As Integer  '表示条件①
Dim apstrDispParamFood      As String   '表示条件②
Dim apintAssignDateKbn      As Integer  '日付指定
Dim apstrAssignDate         As String   '納品日・受注日
Dim apstrEigyouCd           As String   '営業所CD
Dim apstrRouteGpCd          As String   '配送ﾙｰﾄｸﾞﾙｰﾌﾟCD
Dim apstrRouteCd            As String   '配送ﾙｰﾄCD
Dim apstrShiwakeGpEigyouCd  As String   '仕分ｸﾞﾙｰﾌﾟ検索用営業所CD
Dim apstrShiwakeGpCd        As String   '仕分ｸﾞﾙｰﾌﾟCD
Dim apstrKigyouCd           As String   '企業CD
Dim apstrPageParamShiwake   As String   '改ﾍﾟｰｼﾞ条件①
Dim apstrPageParamDispUnit  As String   '改ﾍﾟｰｼﾞ条件②
Dim apstrLocationCd         As String   '棚番(ロケーション選択)
Dim apintLocationKbn        As Integer  'ロケーション出力区分
Dim apintDBConectType       As Integer  '接続DB
Dim apstrDateName           As String   '日付名称



Private Sub Main()
'************************************************************************
'*  関数名      : Sub Main()
'*  機能概要    : メイン処理
'*  引数        : なし
'*  更新履歴    : Rev 12.8.1 [バックアップセンター] gjp180からの複製 by 吉村
'************************************************************************
    
On Error Resume Next
    
    'LOG出力
    Call csPutLog("Main", "処理開始", CONST_PROGRAM_ID)
    
    'ﾛｸﾞ吐出しﾌﾗｸﾞ取得
    agLogFlg = Trim(INIGetSettingString("LOG", CONST_PROGRAM_ID, CurDir & "\CONST.INI"))
    If agLogFlg = "" Then
        agLogFlg = "0"
    End If
    
    '------------------------------------------------
    ' コマンドライン引数取得
    '------------------------------------------------
    'Call csPutLog("Main", "Command=" & Command, CONST_PROGRAM_ID)
    If Command = "" Then
        Call csPutLog("Main", "引数がありません。", CONST_PROGRAM_ID)
        Exit Sub
    End If
    apstrCmdLine = Split(Command, ",")
    aplngShiireCd = Trim(CLng(apstrCmdLine(0)))             '仕入先CD
    aplngSessionID = Trim(CLng(apstrCmdLine(1)))            'ｾｯｼｮﾝID
    apstrSakuseiDate = Trim(CStr(apstrCmdLine(2)))          '作成日時
    apstrProgramId = Trim(CStr(apstrCmdLine(3)))            'ﾌﾟﾛｸﾞﾗﾑID
    apstrUserId = Trim(CStr(apstrCmdLine(4)))               'ﾕｰｻﾞｰID
    apintDispParam = Trim(CInt(apstrCmdLine(5)))            '表示条件①（1:店舗別 2:食材別 3:食材単位）
    apstrDispParamFood = Trim(CStr(apstrCmdLine(6)))        '表示条件②（Null:食材大分類非表示 on:食材大分類表示）
    apintAssignDateKbn = Trim(CInt(apstrCmdLine(7)))        '日付指定（1:納品日指定 2:受注日指定）
    apstrAssignDate = Trim(CStr(apstrCmdLine(8)))           '納品日・受注日
    apstrEigyouCd = Trim(CStr(apstrCmdLine(9)))             '営業所CD
    apstrRouteGpCd = Trim(CStr(apstrCmdLine(10)))           '配送ﾙｰﾄｸﾞﾙｰﾌﾟCD
    apstrRouteCd = Trim(CStr(apstrCmdLine(11)))             '配送ﾙｰﾄCD（NOSELECT:選択なし）
    apstrShiwakeGpCd = Trim(CStr(apstrCmdLine(12)))         '仕分ｸﾞﾙｰﾌﾟCD
    '仕分ｸﾞﾙｰﾌﾟ検索用営業所CD
    If (CLng(apstrShiwakeGpCd) >= CLng(C_SHIWAKE_ALL_PLUS)) And (CLng(apstrShiwakeGpCd) < CLng(C_SHIWAKE_INCLUDE)) Then
        apstrShiwakeGpCd = apstrShiwakeGpCd Mod C_SHIWAKE_ALL_PLUS
        apstrShiwakeGpEigyouCd = "9999"
    Else
        apstrShiwakeGpEigyouCd = apstrEigyouCd
    End If
    apstrKigyouCd = Trim(CStr(apstrCmdLine(13)))            '企業CD（NOSELECT:選択なし）
    apstrLocationCd = Trim(CStr(apstrCmdLine(14)))          '棚番 (0:選択なし)
    apintLocationKbn = Trim(CInt(apstrCmdLine(15)))         'ロケーション表示区分
    apstrPageParamShiwake = Trim(CStr(apstrCmdLine(16)))    '改ﾍﾟｰｼﾞ条件①（Null: on:仕分ｸﾞﾙｰﾌﾟで改ﾍﾟｰｼﾞ）
    apstrPageParamDispUnit = Trim(CStr(apstrCmdLine(17)))   '改ﾍﾟｰｼﾞ条件②（Null: on:表示条件単位で改ﾍﾟｰｼﾞ）
    apintDBConectType = Trim(CInt(apstrCmdLine(18)))        '接続DB
    If Err.Number <> 0 Then
        Call csPutLog("Main", "ｺﾏﾝﾄﾞﾗｲﾝ引数取得ｴﾗｰ", CONST_PROGRAM_ID_ERR)
        Exit Sub
    End If
    
    '------------------------------------------------
    ' DB接続
    '------------------------------------------------
    If Not (cfConnectDatabase2(apintDBConectType)) Then
        Call csPutLog("Main", "ﾃﾞｰﾀﾍﾞｰｽ接続ｴﾗｰ", CONST_PROGRAM_ID_ERR)
        Exit Sub
    End If
    
On Error GoTo Err_Proc
    
    '------------------------------------------------
    ' ワークテーブルの準備
    '------------------------------------------------
    If Not afSetUpStatus() Then
        Call csPutLog("Main", "W_処理状況の作成に失敗", CONST_PROGRAM_ID_ERR)
        Exit Sub
    End If
    'WJ_ﾙｰﾄ別ﾋﾟｯｷﾝｸﾞﾘｽﾄ 削除
    If Not afDeleteWork() Then GoTo Err_Proc
    '★処理率⇒5%
    If Not afUpdStatus(5) Then GoTo Err_Proc
    
    '------------------------------------------------
    ' 日付名称取得
    '------------------------------------------------
    If apintAssignDateKbn = 1 Then
        '納品日指定
        If cDaoGetData("MNT_特別ﾗﾍﾞﾙ置換", "置換ﾗﾍﾞﾙ", "企業区分=2 AND 企業CD=" & CStr(aplngShiireCd) & " AND 元ﾗﾍﾞﾙ='納品日'", apstrDateName, False) = False Then
            apstrDateName = C_DATE_TYPE_NAME_1
        End If
    Else
        '受注日指定
        apstrDateName = C_DATE_TYPE_NAME_2
    End If
    
    '------------------------------------------------
    ' ワークデータ作成処理
    '------------------------------------------------
    If Not afCreateData() Then GoTo Err_Proc
    '★処理率⇒80%
    If Not afUpdStatus(80) Then GoTo Err_Proc
    
    
    '------------------------------------------------
    ' ワークデータ存在チェック
    '------------------------------------------------
    Dim xValue As Integer
    xValue = 0
    Call cDaoGetData("SVJ_ﾙｰﾄ別ﾋﾟｯｷﾝｸﾞﾘｽﾄ", "COUNT(*)", "SESSIONID='" & aplngSessionID & "' AND 作成日時='" & apstrSakuseiDate & "'", xValue)
    If xValue = 0 Then
        Call csPutLog("afCreateData", "データ無し", CONST_PROGRAM_ID)
        If Not afUpdStatus(998) Then GoTo Err_Proc
    End If
    '★処理率⇒100%
    If Not afUpdStatus(100) Then GoTo Err_Proc
    
    
    'DB接続解除
    Call cfCloseDatabase
    
    'LOG出力
    Call csPutLog("Main", "処理終了", CONST_PROGRAM_ID)
    
    '正常終了
    Exit Sub
Err_Proc:
    Call afUpdStatus(999) 'ｴﾗｰ
    Call cfCloseDatabase
End Sub

Function afDeleteWork()
'************************************************************************
'*  関数名      : Function afDeleteWork()
'*  機能概要    : ワークテーブル削除
'*  引数        : なし
'*  戻り値      : True:成功, False:失敗
'*  更新履歴    : Rev 12.8.1 [バックアップセンター] gjp180からの複製 by 吉村
'************************************************************************
    Dim xSql As String
    
    afDeleteWork = False
    
    'W_ﾙｰﾄ別ﾋﾟｯｷﾝｸﾞﾘｽﾄ -- 削除
    xSql = vbNullString
    xSql = xSql & " DELETE "
    xSql = xSql & "   FROM SVJ_ﾙｰﾄ別ﾋﾟｯｷﾝｸﾞﾘｽﾄ"
    xSql = xSql & "  WHERE SESSIONID = " & aplngSessionID
    xSql = xSql & "    AND 作成日時  = '" & apstrSakuseiDate & "'"
    If cAdoExecSql(xSql, False) = False Then
        Call asPutDBErrLog("afDeleteWork", xSql)
        Exit Function
    End If
    
    '正常終了
    afDeleteWork = True
End Function


Function afCreateData()
'************************************************************************
'*  関数名      : Function afCreateData()
'*  機能概要    : データ作成処理
'*  引数        : なし
'*  戻り値      : True:成功, False:失敗
'*  更新履歴    : Rev 12.8.1 [バックアップセンター] gjp180からの複製
'*              :            H_発注F、H_発注予定Fからもデータを取得 by 吉村
'*              : Rev 23.10.27 ルート別ピッキングリストタイムアウトエラー改善 by 廣瀬
'************************************************************************
    Dim xValue As Integer
    Dim xSql As String
    
    afCreateData = False
    
    '帳票データを抽出し、ワークテーブルに保存
    xSql = vbNullString
    xSql = xSql & "INSERT INTO SVJ_ﾙｰﾄ別ﾋﾟｯｷﾝｸﾞﾘｽﾄ"
    xSql = xSql & "     ( SESSIONID"
    xSql = xSql & "     , 作成日時"
    xSql = xSql & "     , 営業所CD"
    xSql = xSql & "     , 表示区分"
    xSql = xSql & "     , 日付名称"
    xSql = xSql & "     , 日付"
    xSql = xSql & "     , 配送ﾙｰﾄｸﾞﾙｰﾌﾟCD"
    xSql = xSql & "     , 配送ﾙｰﾄｸﾞﾙｰﾌﾟ名称"
    xSql = xSql & "     , 配送ﾙｰﾄCD"
    xSql = xSql & "     , 配送ﾙｰﾄ名称"
    xSql = xSql & "     , 仕分ｸﾞﾙｰﾌﾟCD"
    xSql = xSql & "     , 仕分ｸﾞﾙｰﾌﾟ名称"
    xSql = xSql & "     , 業者食材CD"
    xSql = xSql & "     , 業者食材名称"
    xSql = xSql & "     , 規格"
    xSql = xSql & "     , 発注入数"
    xSql = xSql & "     , 単価単位名称"
    xSql = xSql & "     , 出荷数量"
    xSql = xSql & "     , 大分類CD"
    xSql = xSql & "     , 大分類名称"
    xSql = xSql & "     , 企業CD"
    xSql = xSql & "     , 企業略称"
    xSql = xSql & "     , 店舗CD"
    xSql = xSql & "     , 店舗名称"
    xSql = xSql & "     , 棚番"
    xSql = xSql & "     , 棚番表示順"
    xSql = xSql & "     , ﾛｹｰｼｮﾝ名称"
    xSql = xSql & "     , ﾛｹｰｼｮﾝ区分"
    xSql = xSql & "     , 仕分改ﾍﾟｰｼﾞ区分"
    xSql = xSql & "     , 表示条件改ﾍﾟｰｼﾞ区分"
    xSql = xSql & "     , 表示順) "
    xSql = xSql & "SELECT '" & aplngSessionID & "'"
    xSql = xSql & "     , '" & apstrSakuseiDate & "'"
    xSql = xSql & "     ,  " & apstrEigyouCd
    xSql = xSql & "     ,  " & apintDispParam
    xSql = xSql & "     , '" & apstrDateName & "'"
    xSql = xSql & "     , '" & apstrAssignDate & "'"
    xSql = xSql & "     , IsNull(M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ.配送ﾙｰﾄｸﾞﾙｰﾌﾟCD  , 0)"
    xSql = xSql & "     , IsNull(M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ.配送ﾙｰﾄｸﾞﾙｰﾌﾟ名称, '未設定')"
    '                   配送ﾙｰﾄ未設定店舗の場合、配送ﾙｰﾄCDに0をセット
    xSql = xSql & "     , IsNull(M_配送ﾙｰﾄ.配送ﾙｰﾄCD  , 0)"
    xSql = xSql & "     , IsNull(M_配送ﾙｰﾄ.配送ﾙｰﾄ名称, '配送ﾙｰﾄ未設定店舗')"
    '仕分ｸﾞﾙｰﾌﾟ非表示 ⇒ 仕分ｸﾞﾙｰﾌﾟCDに0をセット
    If apstrShiwakeGpCd = C_SHIWAKE_NODISP Then
        xSql = xSql & " , 0"
        xSql = xSql & " , ''"
    Else
        '仕分ｸﾞﾙｰﾌﾟ未設定食材の場合、仕分ｸﾞﾙｰﾌﾟCDに99999をセット
        xSql = xSql & " , CASE WHEN WK_選択食材.仕分ｸﾞﾙｰﾌﾟCD Is Null THEN 99999    ELSE WK_選択食材.仕分ｸﾞﾙｰﾌﾟCD END"
        xSql = xSql & " , CASE WHEN WK_選択食材.仕分ｸﾞﾙｰﾌﾟCD Is Null THEN '未設定' ELSE WK_選択食材.仕分ｸﾞﾙｰﾌﾟ名称 END"
    End If
    xSql = xSql & "     , 入出荷予定.業者食材CD"
    xSql = xSql & "     , IsNull(M_業者企業食材.業者食材名称, '')"
    xSql = xSql & "     , IsNull(M_業者企業食材.規格, '')"
    xSql = xSql & "     , IsNull(M_業者企業食材.発注入数, '')"
    xSql = xSql & "     , IsNull(M_単位.単位名称, '')"
    xSql = xSql & "     , SUM(入出荷予定.出荷数量)"
    '食材大分類非表示 ⇒ 大分類CDに0をセット
    If apstrDispParamFood = "" Then
        xSql = xSql & "     , 0"
        xSql = xSql & "     , ''"
    Else
        xSql = xSql & "     , IsNull(M_企業食材.大分類CD, 0)"
        xSql = xSql & "     , IsNull(M_大分類.大分類名称, '')"
    End If
    '表示条件が食材単位 ⇒ 企業・店舗は非表示
    If apintDispParam = C_DISP_PARAM_FOOD_UNIT Then
        xSql = xSql & "     , 0"
        xSql = xSql & "     , ''"
        xSql = xSql & "     , 0"
        xSql = xSql & "     , ''"
    Else
        xSql = xSql & "     , 入出荷予定.企業CD"
        xSql = xSql & "     , M_企業.企業略称"
        xSql = xSql & "     , 入出荷予定.店舗CD"
        xSql = xSql & "     , M_店舗.店舗名称"
    End If
    'ロケーション非表示 ⇒ 棚番に0をセット
    If apintLocationKbn = C_LOCATION_KBN_NODISP Then
        xSql = xSql & "     , 0"
        xSql = xSql & "     , 0"
        xSql = xSql & "     , ''"
    Else
        '棚番未設定の食材は最後に表示
        xSql = xSql & "     , CASE WHEN M_ﾛｹｰｼｮﾝ.棚番       Is Null THEN 0          ELSE M_ﾛｹｰｼｮﾝ.棚番   END"
        xSql = xSql & "     , CASE WHEN M_ﾛｹｰｼｮﾝ.表示順     Is Null THEN 99999      ELSE M_ﾛｹｰｼｮﾝ.表示順 END"
        xSql = xSql & "     , CASE WHEN M_ﾛｹｰｼｮﾝ.ﾛｹｰｼｮﾝ名称 Is Null THEN '設定無し' ELSE M_ﾛｹｰｼｮﾝ.ﾛｹｰｼｮﾝ名称 END"
    End If
    xSql = xSql & "     , " & apintLocationKbn
    xSql = xSql & "     , " & IIf(apstrPageParamShiwake = "", 0, 1)
    xSql = xSql & "     , " & IIf(apstrPageParamDispUnit = "", 0, 1)
    xSql = xSql & "     , " & IIf((apstrShiwakeGpCd = C_SHIWAKE_NODISP), "0", "WK_選択食材.優先順位")
    '=====================↓From句↓===================
    xSql = xSql & " FROM ("
    xSql = xSql & "(SELECT"
    xSql = xSql & " S_入出荷予定伝票HF.企業CD AS 企業CD"
    xSql = xSql & ",S_入出荷予定伝票HF.店舗CD AS 店舗CD"
    xSql = xSql & ",S_入出荷予定伝票HF.仕入先CD AS 仕入先CD"
    xSql = xSql & ",S_入出荷予定伝票HF.仕入先営業所CD AS 営業所CD"
    xSql = xSql & ",S_入出荷予定伝票MF.企業食材CD AS 企業食材CD"
    xSql = xSql & ",S_入出荷予定伝票MF.業者食材CD AS 業者食材CD"
    xSql = xSql & ",S_入出荷予定伝票MF.出荷数量 AS 出荷数量"
    xSql = xSql & " FROM S_入出荷予定伝票HF"
    xSql = xSql & " LEFT JOIN S_入出荷予定伝票MF"
    xSql = xSql & "  ON S_入出荷予定伝票HF.企業CD = S_入出荷予定伝票MF.企業CD"
    xSql = xSql & " AND S_入出荷予定伝票HF.企業伝票番号 = S_入出荷予定伝票MF.企業伝票番号"
    '日付指定
    Select Case apintAssignDateKbn
    Case 1
        xSql = xSql & " WHERE S_入出荷予定伝票HF.仕入日 = '" & apstrAssignDate & "'"
    Case 2
        xSql = xSql & " WHERE S_入出荷予定伝票HF.発注日 = '" & apstrAssignDate & "'"
    End Select
    xSql = xSql & ")"
    xSql = xSql & " UNION ALL "
    xSql = xSql & "(SELECT"
    xSql = xSql & " H_発注F.企業CD AS 企業CD"
    xSql = xSql & ",H_発注F.店舗CD AS 店舗CD"
    xSql = xSql & ",H_発注F.仕入先CD AS 仕入先CD"
    xSql = xSql & ",H_発注F.営業所CD AS 営業所CD"
    xSql = xSql & ",H_発注F.企業食材CD AS 企業食材CD"
    xSql = xSql & ",CASE WHEN H_発注F.納品日 < VM_企業店舗食材.新仕入先開始日"
    xSql = xSql & " THEN VM_企業店舗食材.業者食材CD"
    xSql = xSql & " ELSE VM_企業店舗食材.新業者食材CD"
    xSql = xSql & " END AS 業者食材CD"
    xSql = xSql & ",CASE WHEN H_発注F.納品日 < VM_企業店舗食材.新仕入先開始日"
    xSql = xSql & " THEN VM_企業店舗食材.発注入数"
    xSql = xSql & " ELSE VM_企業店舗食材.新発注入数"
    xSql = xSql & " END * H_発注F.発注数量 AS 出荷数量"
    xSql = xSql & " FROM H_発注F"
    xSql = xSql & " LEFT JOIN VM_企業店舗食材"
    xSql = xSql & "  ON VM_企業店舗食材.企業CD = H_発注F.企業CD"
    xSql = xSql & " AND VM_企業店舗食材.店舗CD = H_発注F.店舗CD"
    xSql = xSql & " AND VM_企業店舗食材.企業食材CD = H_発注F.企業食材CD"
    xSql = xSql & " WHERE H_発注F.発注締ﾌﾗｸﾞ = 0"
    '日付指定
    Select Case apintAssignDateKbn
    Case 1
        xSql = xSql & " AND H_発注F.納品日 = '" & apstrAssignDate & "'"
    Case 2
        xSql = xSql & " AND H_発注F.発注日 = '" & apstrAssignDate & "'"
    End Select
    xSql = xSql & ")"
    xSql = xSql & " UNION ALL "
    xSql = xSql & "(SELECT"
    xSql = xSql & " H_発注予定F.企業CD AS 企業CD"
    xSql = xSql & ",H_発注予定F.店舗CD AS 店舗CD"
    xSql = xSql & ",H_発注予定F.仕入先CD AS 仕入先CD"
    xSql = xSql & ",H_発注予定F.営業所CD AS 営業所CD"
    xSql = xSql & ",H_発注予定F.企業食材CD AS 企業食材CD"
    xSql = xSql & ",CASE WHEN H_発注予定F.納品日 < VM_企業店舗食材.新仕入先開始日"
    xSql = xSql & " THEN VM_企業店舗食材.業者食材CD"
    xSql = xSql & " ELSE VM_企業店舗食材.新業者食材CD"
    xSql = xSql & " END AS 業者食材CD"
    xSql = xSql & ",CASE WHEN H_発注予定F.納品日 < VM_企業店舗食材.新仕入先開始日"
    xSql = xSql & " THEN VM_企業店舗食材.発注入数"
    xSql = xSql & " ELSE VM_企業店舗食材.新発注入数"
    xSql = xSql & " END * H_発注予定F.発注予定数量 AS 出荷数量"
    xSql = xSql & " FROM H_発注予定F"
    xSql = xSql & " LEFT JOIN VM_企業店舗食材"
    xSql = xSql & "  ON VM_企業店舗食材.企業CD = H_発注予定F.企業CD"
    xSql = xSql & " AND VM_企業店舗食材.店舗CD = H_発注予定F.店舗CD"
    xSql = xSql & " AND VM_企業店舗食材.企業食材CD = H_発注予定F.企業食材CD"
    xSql = xSql & " WHERE H_発注予定F.発注日 = ''"
    '日付指定
    Select Case apintAssignDateKbn
    Case 1
        '納品日指定
        xSql = xSql & " AND EXISTS ("
        xSql = xSql & " SELECT * FROM [H_締対象日付F]"
        xSql = xSql & " WHERE [H_締対象日付F].[仕入先CD] = H_発注予定F.[仕入先CD]"
        xSql = xSql & " AND [H_締対象日付F].[企業CD] = H_発注予定F.[企業CD]"
        xSql = xSql & " AND [H_締対象日付F].[店舗CD] = H_発注予定F.[店舗CD]"
        xSql = xSql & " AND [H_締対象日付F].[配送ﾊﾟﾀｰﾝCD] = H_発注予定F.[配送ﾊﾟﾀｰﾝCD]"
        xSql = xSql & " AND [H_締対象日付F].[締対象納品日] >= H_発注予定F.[納品日]"
        xSql = xSql & ")"
        xSql = xSql & " AND H_発注予定F.[納品日] = '" & apstrAssignDate & "'"
    Case 2
        '受注日指定
        xSql = xSql & " AND EXISTS ("
        xSql = xSql & " SELECT * FROM [H_締対象日付F]"
        xSql = xSql & " WHERE [H_締対象日付F].[仕入先CD] = H_発注予定F.[仕入先CD]"
        xSql = xSql & " AND [H_締対象日付F].[企業CD] = H_発注予定F.[企業CD]"
        xSql = xSql & " AND [H_締対象日付F].[店舗CD] = H_発注予定F.[店舗CD]"
        xSql = xSql & " AND [H_締対象日付F].[配送ﾊﾟﾀｰﾝCD] = H_発注予定F.[配送ﾊﾟﾀｰﾝCD]"
        xSql = xSql & " AND [H_締対象日付F].[締対象納品日] >= H_発注予定F.[納品日]"
        xSql = xSql & " AND [H_締対象日付F].[発注日] = '" & apstrAssignDate & "'"
        xSql = xSql & ")"
    End Select
    xSql = xSql & ")"
    xSql = xSql & ") AS 入出荷予定"
    xSql = xSql & ""
    '                ********** WK_選択店舗結合 -- 店舗単位絞込み **********
    xSql = xSql & " LEFT JOIN"
    xSql = xSql & " (SELECT DISTINCT M_配送ﾙｰﾄﾊﾟﾀｰﾝ.企業CD, M_配送ﾙｰﾄﾊﾟﾀｰﾝ.店舗CD, M_配送ﾙｰﾄ設定.配送ﾙｰﾄCD"
    xSql = xSql & "  FROM M_配送ﾙｰﾄ設定"
    xSql = xSql & "  INNER JOIN M_配送ﾙｰﾄﾊﾟﾀｰﾝ"
    xSql = xSql & "    ON M_配送ﾙｰﾄ設定.仕入先CD = M_配送ﾙｰﾄﾊﾟﾀｰﾝ.仕入先CD"
    xSql = xSql & "   AND M_配送ﾙｰﾄ設定.営業所CD = M_配送ﾙｰﾄﾊﾟﾀｰﾝ.営業所CD"
    xSql = xSql & "   AND M_配送ﾙｰﾄ設定.配送ﾙｰﾄCD = M_配送ﾙｰﾄﾊﾟﾀｰﾝ.配送ﾙｰﾄCD"
    xSql = xSql & "  WHERE M_配送ﾙｰﾄ設定.仕入先CD = " & aplngShiireCd
    xSql = xSql & "    AND M_配送ﾙｰﾄ設定.営業所CD = " & apstrEigyouCd
    xSql = xSql & "    AND M_配送ﾙｰﾄ設定.配送ﾙｰﾄｸﾞﾙｰﾌﾟCD = " & apstrRouteGpCd
    If (apstrRouteCd <> C_ROUTE_NOSELECT) And (apstrRouteCd <> C_ROUTE_NOSETTING) Then
        '配送ﾙｰﾄ指定がある場合、条件に追加
        xSql = xSql & "       AND M_配送ﾙｰﾄ設定.配送ﾙｰﾄCD = " & apstrRouteCd
    End If
    xSql = xSql & " ) WK_選択店舗"
    xSql = xSql & "  ON 入出荷予定.企業CD = WK_選択店舗.企業CD"
    xSql = xSql & " AND 入出荷予定.店舗CD = WK_選択店舗.店舗CD"
    '                ********** WK_選択食材結合 -- 食材単位絞込み **********
    If apstrShiwakeGpCd <> C_SHIWAKE_NODISP Then
        '仕分ｸﾞﾙｰﾌﾟが"非表示"以外の場合のみ結合を行う
        If (apstrShiwakeGpCd = C_SHIWAKE_INCLUDE) Then
            '仕分ｸﾞﾙｰﾌﾟ未設定の食材を含む
            xSql = xSql & "  LEFT JOIN "
        Else
            '仕分ｸﾞﾙｰﾌﾟ未設定の食材を含まない
            xSql = xSql & " INNER JOIN "
        End If
        xSql = xSql & "   (SELECT DISTINCT"
        xSql = xSql & "           CASE WHEN M_仕分ｸﾞﾙｰﾌﾟ.営業所CD = 9999"
        xSql = xSql & "                THEN M_仕分ｸﾞﾙｰﾌﾟ.仕分ｸﾞﾙｰﾌﾟCD + " & C_SHIWAKE_ALL_PLUS
        xSql = xSql & "                ELSE M_仕分ｸﾞﾙｰﾌﾟ.仕分ｸﾞﾙｰﾌﾟCD"
        xSql = xSql & "            END AS 仕分ｸﾞﾙｰﾌﾟCD"
        xSql = xSql & "         , M_仕分ｸﾞﾙｰﾌﾟ.仕分ｸﾞﾙｰﾌﾟ名称"
        xSql = xSql & "         , M_仕分ｸﾞﾙｰﾌﾟ設定.食材CD"
        xSql = xSql & "         , M_仕分ｸﾞﾙｰﾌﾟ設定.優先順位"
        xSql = xSql & "      FROM M_仕分ｸﾞﾙｰﾌﾟ"
        xSql = xSql & "      LEFT JOIN"
        xSql = xSql & "           M_仕分ｸﾞﾙｰﾌﾟ設定"
        xSql = xSql & "        ON M_仕分ｸﾞﾙｰﾌﾟ.仕入先CD     = M_仕分ｸﾞﾙｰﾌﾟ設定.仕入先CD"
        xSql = xSql & "       AND M_仕分ｸﾞﾙｰﾌﾟ.営業所CD     = M_仕分ｸﾞﾙｰﾌﾟ設定.営業所CD"
        xSql = xSql & "       AND M_仕分ｸﾞﾙｰﾌﾟ.仕分ｸﾞﾙｰﾌﾟCD = M_仕分ｸﾞﾙｰﾌﾟ設定.仕分ｸﾞﾙｰﾌﾟCD"
        xSql = xSql & "     WHERE M_仕分ｸﾞﾙｰﾌﾟ.仕入先CD = " & aplngShiireCd
        xSql = xSql & "       AND M_仕分ｸﾞﾙｰﾌﾟ設定.食材CD Is Not Null"
        If (apstrShiwakeGpCd <> C_SHIWAKE_ONLY) And (apstrShiwakeGpCd <> C_SHIWAKE_INCLUDE) Then
            '仕分ｸﾞﾙｰﾌﾟ指定がある場合
            xSql = xSql & "   AND M_仕分ｸﾞﾙｰﾌﾟ.営業所CD = " & apstrShiwakeGpEigyouCd
            xSql = xSql & "   AND M_仕分ｸﾞﾙｰﾌﾟ.仕分ｸﾞﾙｰﾌﾟCD = " & apstrShiwakeGpCd
        Else
            '仕分ｸﾞﾙｰﾌﾟ指定がない場合、全営業所で使用可能な仕分ｸﾞﾙｰﾌﾟも含める
            xSql = xSql & "   AND (   M_仕分ｸﾞﾙｰﾌﾟ.営業所CD = " & apstrShiwakeGpEigyouCd
            xSql = xSql & "        OR M_仕分ｸﾞﾙｰﾌﾟ.営業所CD = 9999)"
        End If
        xSql = xSql & "   ) WK_選択食材 "
        xSql = xSql & "ON 入出荷予定.業者食材CD = WK_選択食材.食材CD"
    End If
    '                ********** 配送ﾙｰﾄ情報取得 **********
    xSql = xSql & "  LEFT JOIN "
    xSql = xSql & "       M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ"
    xSql = xSql & "    ON 入出荷予定.仕入先CD = M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ.仕入先CD"
    xSql = xSql & "   AND 入出荷予定.営業所CD = M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ.営業所CD"
    xSql = xSql & "   AND M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ.配送ﾙｰﾄｸﾞﾙｰﾌﾟCD = " & apstrRouteGpCd
    xSql = xSql & "  LEFT JOIN "
    xSql = xSql & "       M_配送ﾙｰﾄ"
    xSql = xSql & "    ON 入出荷予定.仕入先CD   = M_配送ﾙｰﾄ.仕入先CD"
    xSql = xSql & "   AND 入出荷予定.営業所CD   = M_配送ﾙｰﾄ.営業所CD"
    xSql = xSql & "   AND WK_選択店舗.配送ﾙｰﾄCD = M_配送ﾙｰﾄ.配送ﾙｰﾄCD"
    '                ********** 食材情報取得 **********
    xSql = xSql & "  LEFT JOIN "
    xSql = xSql & "       M_企業食材"
    xSql = xSql & "    ON 入出荷予定.企業CD     = M_企業食材.企業CD"
    xSql = xSql & "   AND 入出荷予定.企業食材CD = M_企業食材.企業食材CD"
    xSql = xSql & "  LEFT JOIN "
    xSql = xSql & "       M_大分類"
    xSql = xSql & "    ON M_企業食材.企業CD   = M_大分類.企業CD"
    xSql = xSql & "   AND M_企業食材.大分類CD = M_大分類.大分類CD"
    xSql = xSql & "  LEFT JOIN "
    xSql = xSql & "       M_業者企業食材"
    xSql = xSql & "    ON 入出荷予定.仕入先CD   = M_業者企業食材.業者CD"
    xSql = xSql & "   AND 入出荷予定.企業CD     = M_業者企業食材.企業CD"
    xSql = xSql & "   AND 入出荷予定.業者食材CD = M_業者企業食材.業者食材CD"
    xSql = xSql & "   AND 入出荷予定.企業食材CD = M_業者企業食材.企業食材CD"
    xSql = xSql & "  LEFT JOIN "
    xSql = xSql & "       M_単位"
    xSql = xSql & "    ON M_業者企業食材.単価単位 = M_単位.単位CD"
    '                ********** ロケーション取得 **********
    xSql = xSql & "  LEFT JOIN "
    xSql = xSql & "       M_ﾛｹｰｼｮﾝ設定"
    xSql = xSql & "    ON 入出荷予定.仕入先CD   = M_ﾛｹｰｼｮﾝ設定.仕入先CD"
    xSql = xSql & "   AND 入出荷予定.営業所CD   = M_ﾛｹｰｼｮﾝ設定.営業所CD"
    xSql = xSql & "   AND 入出荷予定.業者食材CD = M_ﾛｹｰｼｮﾝ設定.業者食材CD"
    xSql = xSql & "  LEFT JOIN "
    xSql = xSql & "       M_ﾛｹｰｼｮﾝ"
    xSql = xSql & "    ON M_ﾛｹｰｼｮﾝ設定.仕入先CD = M_ﾛｹｰｼｮﾝ.仕入先CD"
    xSql = xSql & "   AND M_ﾛｹｰｼｮﾝ設定.営業所CD = M_ﾛｹｰｼｮﾝ.営業所CD"
    xSql = xSql & "   AND M_ﾛｹｰｼｮﾝ設定.棚番     = M_ﾛｹｰｼｮﾝ.棚番"
    '                ********** 店舗情報取得 **********
    xSql = xSql & "  LEFT JOIN "
    xSql = xSql & "       M_企業"
    xSql = xSql & "    ON 入出荷予定.企業CD = M_企業.企業CD"
    xSql = xSql & "  LEFT JOIN "
    xSql = xSql & "       M_店舗"
    xSql = xSql & "    ON 入出荷予定.企業CD = M_店舗.企業CD"
    xSql = xSql & "   AND 入出荷予定.店舗CD = M_店舗.店舗CD"
    '=====================↓Where句↓===================
    xSql = xSql & " WHERE 入出荷予定.仕入先CD = " & aplngShiireCd
    xSql = xSql & "   AND 入出荷予定.営業所CD = " & apstrEigyouCd
    '企業条件
    If apstrKigyouCd <> C_KIGYOU_NOSELECT Then
        xSql = xSql & " AND 入出荷予定.企業CD = " & apstrKigyouCd
    End If
    '配送ﾙｰﾄ条件
    If (apstrRouteCd = C_ROUTE_NOSETTING) Then
        '配送ﾙｰﾄ指定が未設定の場合、指定配送ﾙｰﾄｸﾞﾙｰﾌﾟに含まれない店舗を抽出対象とする
        xSql = xSql & " AND WK_選択店舗.店舗CD IS NULL"
    Else
        '配送ﾙｰﾄ指定が未設定ではない場合、指定配送ﾙｰﾄｸﾞﾙｰﾌﾟ、ﾙｰﾄに含まれる店舗のみを抽出対象とする
        xSql = xSql & " AND WK_選択店舗.店舗CD IS NOT NULL"
    End If
    'ロケーション選択
    Select Case apstrLocationCd
        Case C_LOCATION_SEL_NOSELECT
            '選択無し
        Case C_LOCATION_SEL_NOSET
            '未設定
            xSql = xSql & " AND M_ﾛｹｰｼｮﾝ.棚番 Is Null"
        Case Else
            '選択あり
            xSql = xSql & " AND M_ﾛｹｰｼｮﾝ.棚番 = " & apstrLocationCd
    End Select
    '                =====================↓GroupBy句↓===================
    xSql = xSql & " GROUP BY"
    xSql = xSql & "       M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ.配送ﾙｰﾄｸﾞﾙｰﾌﾟCD"
    xSql = xSql & "     , M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ.配送ﾙｰﾄｸﾞﾙｰﾌﾟ名称"
    xSql = xSql & "     , M_配送ﾙｰﾄ.配送ﾙｰﾄCD"
    xSql = xSql & "     , M_配送ﾙｰﾄ.配送ﾙｰﾄ名称"
    '仕分ｸﾞﾙｰﾌﾟ非表示の場合、WK_選択食材はない
    If apstrShiwakeGpCd <> C_SHIWAKE_NODISP Then
        xSql = xSql & " , WK_選択食材.仕分ｸﾞﾙｰﾌﾟCD"
        xSql = xSql & " , WK_選択食材.仕分ｸﾞﾙｰﾌﾟ名称"
        xSql = xSql & " , WK_選択食材.優先順位"
    End If
    xSql = xSql & "     , 入出荷予定.業者食材CD"
    xSql = xSql & "     , M_業者企業食材.業者食材名称"
    xSql = xSql & "     , M_業者企業食材.規格"
    xSql = xSql & "     , M_業者企業食材.発注入数"
    xSql = xSql & "     , M_業者企業食材.単価単位"
    xSql = xSql & "     , M_単位.単位名称"
    '大分類ごと出力がON または 企業指定あり の場合、大分類でグルーピング
    If apstrDispParamFood <> "" Or apstrKigyouCd <> C_KIGYOU_NOSELECT Then
        xSql = xSql & "     , M_企業食材.大分類CD"
        xSql = xSql & "     , M_大分類.大分類名称"
    End If
    '表示条件が食材単位の場合、企業・店舗も纏める
    If apintDispParam <> C_DISP_PARAM_FOOD_UNIT Then
        xSql = xSql & " , 入出荷予定.企業CD"
        xSql = xSql & " , M_企業.企業略称"
        xSql = xSql & " , 入出荷予定.店舗CD"
        xSql = xSql & " , M_店舗.店舗名称"
    End If
    xSql = xSql & "     , M_ﾛｹｰｼｮﾝ.棚番"
    xSql = xSql & "     , M_ﾛｹｰｼｮﾝ.表示順"
    xSql = xSql & "     , M_ﾛｹｰｼｮﾝ.ﾛｹｰｼｮﾝ名称"
    
    'SQL実行
    'Call csPutLog("afCreateData", "xSql=" & xSql, CONST_PROGRAM_ID)
    If Not (cAdoExecSql(xSql, False)) Then
        Call asPutDBErrLog("afCreateData", xSql)
        Exit Function
    End If
    
    '正常終了
    afCreateData = True
End Function

Private Function afSetUpStatus() As Boolean
'************************************************************************
'*  関数名      : Function afSetUpStatus()
'*  機能概要    : 処理ステータスの使用準備を行う
'*  引数        : なし
'*  戻り値      : True:成功, False:失敗
'*  更新履歴    : Rev 12.8.1 [バックアップセンター] gjp180からの複製 by 吉村
'************************************************************************
    Dim xSql As String

    afSetUpStatus = False
    
    'W_処理状況 -- 削除
    xSql = vbNullString
    xSql = xSql & " DELETE "
    xSql = xSql & "   FROM W_処理状況 "
    xSql = xSql & "  WHERE SESSIONID = " & aplngSessionID
    xSql = xSql & "    AND 作成日時  = '" & apstrSakuseiDate & "'"
    If cAdoExecSql(xSql, False) = False Then
        Call asPutDBErrLog("afSetUpStatus", xSql)
        Exit Function
    End If
    
    'W_処理状況 -- 新規作成
    xSql = vbNullString
    xSql = xSql & " INSERT INTO W_処理状況 ("
    xSql = xSql & "        SESSIONID"
    xSql = xSql & "      , 作成日時"
    xSql = xSql & "      , 処理率"
    xSql = xSql & ") VALUES ("
    xSql = xSql & "        '" & aplngSessionID & "'"
    xSql = xSql & "      , '" & apstrSakuseiDate & "'"
    xSql = xSql & "      , 0)"
    If Not (cAdoExecSql(xSql, False)) Then
        Call asPutDBErrLog("afSetUpStatus", xSql)
        Exit Function
    End If
    
    '正常終了
    afSetUpStatus = True
End Function

Private Function afUpdStatus(xPercent As Integer) As Boolean
'************************************************************************
'*  関数名      : Function afUpdStatus()
'*  機能概要    : 処理ステータス登録/更新
'*  引数        : xPercent:処理率
'*  戻り値      : True:成功, False:失敗
'*  更新履歴    : Rev 12.8.1 [バックアップセンター] gjp180からの複製 by 吉村
'************************************************************************
    Dim xSql As String

    afUpdStatus = False
    
    'W_処理状況 -- 更新
    xSql = vbNullString
    xSql = xSql & "UPDATE W_処理状況"
    xSql = xSql & "   SET 処理率 =" & xPercent
    xSql = xSql & " WHERE SESSIONID = '" & aplngSessionID & "'"
    xSql = xSql & "   AND 作成日時  = '" & apstrSakuseiDate & "'"
    If Not (cAdoExecSql(xSql, False)) Then
        Call asPutDBErrLog("afUpdStatus", xSql)
        Exit Function
    End If
    
    afUpdStatus = True
End Function

Private Function asPutDBErrLog(funName As String, errSql As String) As Boolean
'************************************************************************
'*  関数名      : Function asPutDBErrLog()
'*  機能概要    : DBエラーログ出力
'*  引数        : funName:エラー発生関数名
'*              : errSql:エラー発生SQL
'*  戻り値      : True:成功, False:失敗
'*  更新履歴    : Rev 12.8.1 [バックアップセンター] gjp180からの複製 by 吉村
'************************************************************************
    If dbErrDescription = "" Then
        dbErrDescription = Err.Description
    End If
    Call csPutLog(funName, dbErrDescription & " 【SQL】" & errSql, CONST_PROGRAM_ID_ERR)
End Function

