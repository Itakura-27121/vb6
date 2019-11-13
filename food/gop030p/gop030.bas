Attribute VB_Name = "gop030"
Option Explicit
Option Base 0
'************************************************************************
'*  プログラム名    ：FC請求締処理指示(gop030)
'*  版数            ：001
'*  機能概要        ：FC請求締処理を実行する
'*  備考            ：
'*  更新履歴        ：2006/08/26 Rev 6.8.26  新規作成 by T.Yoshimura
'*                  ：2008/07/23 Rev 8.7.23  ﾛｲﾔﾘﾃｨ計算対応 by 大庭
'*                  ：2008/09/12 Rev 8.9.12  ﾛｲﾔﾘﾃｨ消費税対応 by Oba
'*                  ：2011/02/28 Rev 11.2.28 処理対象外仕入先設定に対応、支払期日算出処理追加 by 鈴木
'*                  ：Rev 19.6.3  No.18_015 軽減税率対応(s-57) - ②受発注：入力機能 by 松尾み
'*                  ：Rev 19.9.24 No.18_015 軽減税率対応(s-57)・結合障害対応 by 吉村
'************************************************************************

'定数
Private Const PROGRAM_ID            As String = "gop030"
Private Const ERR_PROGRAM_ID        As String = "Err_gop030"
Private Const TRANS_NOTSTART        As Integer = 0  '=False
Private Const TRANS_STARTED         As Integer = -1 '=True
Private Const TRANS_FINISHED        As Integer = 0  '=False
Private Const KOUMOKU_SHOHIZEI      As String = "消費税"                '消費税の項目名
Private Const KOUMOKU_SHIIREZEI     As String = ""                      '仕入買掛消費税の項目名
Private Const KOUMOKU_SHIIREKEI     As String = "【仕入額合計】"        '仕入額合計の項目名
Private Const KOUMOKU_SEIKYUKEI     As String = "【その他請求額合計】"  '請求額合計の項目名
Private Const KOUMOKU_NEBIKIKEI     As String = "【値引合計】"          '値引合計の項目名
Private Const KOUMOKU_SOUGOKEI      As String = "【御請求合計】"        '御請求合計の項目名
Private Const KOUMOKU_OLDKEI        As String = "【旧税率対象合計】"    '旧税率対象合計の項目名
Private Const KOUMOKU_10PERKEI      As String = "【10%対象合計】"       '10%対象合計の項目名
Private Const KOUMOKU_8PERKEI       As String = "【8%対象合計】"        '8%対象合計の項目名
Private Const KOUMOKU_NOTTAXKEI     As String = "【非課税対象合計】"    '非課税対象合計の項目名

Private Const TAX_OLD_RATE     As Integer = 0   'afGetTaxRate()用・旧税率
Private Const TAX_STANDARD     As Integer = 1   'afGetTaxRate()用・標準税率
Private Const TAX_REDUCED      As Integer = 2   'afGetTaxRate()用・軽減税率


'変数
Private agLogFlg                As Integer  'ログ吐出しフラグ(INIより取得)
Private agintTranFlg            As Integer  'トランザクションフラグ
Private agintUpdFlg             As Integer  '更新ﾌﾗｸﾞ(0:追加, 1:更新)

Private agsngZeiritsuOld        As Currency '旧消費税率
Private agsngZeiritsuNew        As Currency '新消費税率
Private agstrDateZeiNew         As String   '新消費税開始日
Private agsngReducedZeiritsuOld As Currency '旧軽減税率
Private agsngReducedZeiritsuNew As Currency '新軽減税率
Private agstrDateReducedZeiNew  As String   '軽減税率開始日
Private agintFcGokeiHasuuKeta   As Integer  'FC合計端数桁数
Private agintFcGokeiHasuuKbn    As Integer  'FC合計端数処理区分
Private agintFcZeiHasuuKeta     As Integer  'FC合計端数桁数
Private agintFcZeiHasuuKbn      As Integer  'FC合計端数処理区分

Private agintRoyalRitsu         As Currency 'ﾛｲﾔﾘﾃｨ掛率
Private agintRoyalJogen         As Currency 'ﾛｲﾔﾘﾃｨ上限
Private agintRoyalKagen         As Currency 'ﾛｲﾔﾘﾃｨ下限
Private agintRoyalGatsudo       As Integer  'ﾛｲﾔﾘﾃｨ対象月度
Private agintRoyalUriage        As Currency 'ﾛｲﾔﾘﾃｨ対象売上
Private agintRoyalHasuuKeta     As Integer  'ﾛｲﾔﾘﾃｨ端数桁数
Private agintRoyalHasuuKbn      As Integer  'ﾛｲﾔﾘﾃｨ端数処理区分
Private apintZankanri           As Integer  '残高管理区分
Private agintSeikyuSite         As Integer  '請求ｻｲﾄ
Private apintNyukinYoteiDay     As Integer  '入金予定日
Private apintShiharaiKubun      As Integer  '支払区分


Private agstrZerKigyoCd         As String   '請求元企業CD（FCザー）
Private agstrUserId             As String   'ユーザID
Private agstrUpdateTime         As String   '更新日付
Private agintGyoNo              As Integer  '[O_FC請求書明細]用の行番号
Private aglngKingakukei         As Currency '[O_FC請求書明細]用の請求金額企業計
Private aglngShohizeikei        As Currency '[O_FC請求書明細]用の消費税企業計
Private aglngShiireKei          As Currency '仕入額合計
Private aglngShiireZei          As Currency '仕入額合計消費税
Private aglngSeikyuKei          As Currency '請求額合計
Private aglngSeikyuZei          As Currency '請求額合計消費税
Private aglngNebikiKei          As Currency '値引額合計
Private aglngNebikiZei          As Currency '値引額合計消費税
Private aglngOldKei             As Currency '旧税率対象合計
Private aglngOldZei             As Currency '旧税率対象合計消費税
Private aglng10PerKei           As Currency '10%対象合計
Private aglng10PerZei           As Currency '10%対象合計消費税
Private aglng8PerKei            As Currency '8%対象合計
Private aglng8PerZei            As Currency '8%対象合計消費税
Private aglngNotZeiKei          As Currency '非課税対象合計

Private Sub Main()
'************************************************************************
'*  関数名      ：Private Sub Main()
'*  版数        ：001
'*  機能概要    ：メイン処理
'*  引数        ：
'*  戻り値      ：
'*  備考        ：
'*  更新履歴    ：2006/08/26 Rev 6.8.26 新規作成 by T.Yoshimura
'*              : Rev 19.6.3 No.18_015 軽減税率対応(s-57) - ②受発注：入力機能 by 松尾み
'************************************************************************
    Dim apZeiritsuData()    As String   'M_ｺﾝﾄﾛｰﾙ(消費税率)検索結果データ
    Dim xTempStr            As String   '一時値
    Dim xCommand            As String

On Error GoTo ErrorHandler
    
    xTempStr = Trim(INIGetSettingString("LOG", PROGRAM_ID, CurDir & "\CONST.INI"))
    If IsNumeric(xTempStr) Then
        agLogFlg = CInt(xTempStr)
    Else
        agLogFlg = 0
    End If
    
    '二重起動チェック
    If Not (cAppDupChk()) Then
        Call csPutLog("Main", "二重起動", ERR_PROGRAM_ID)
        End
    End If
    
    Call csPutLog("Main", "処理開始", PROGRAM_ID, agLogFlg)
    
    'DB接続
    xCommand = Command
    If Not (cfConnectDatabase2(Right(xCommand, 1))) Then
                Call csPutLog("Main", "ﾃﾞｰﾀﾍﾞｰｽ接続失敗", ERR_PROGRAM_ID)
        End
    End If
    adoConn.CommandTimeout = 120    'タイムアウト設定
    agintTranFlg = TRANS_NOTSTART   'トランザクションフラグ初期化
    
    Call csPutLog("Main", "消費税率データ抽出", PROGRAM_ID, agLogFlg)
    
    'M_ｺﾝﾄﾛｰﾙより消費税率データ抽出
    dbSQL = "SELECT 旧消費税率,新消費税率,新消費税開始日,旧軽減税率,新軽減税率,軽減税率開始日 FROM M_ｺﾝﾄﾛｰﾙ WHERE ID=1"
    Select Case cDaoSel2Mem(dbSQL, apZeiritsuData())
        Case SQL_SUCCESS
            agsngZeiritsuOld = CCur(apZeiritsuData(0, 0)) / 100
            agsngZeiritsuNew = CCur(apZeiritsuData(1, 0)) / 100
            agstrDateZeiNew = CStr(apZeiritsuData(2, 0))
            agsngReducedZeiritsuOld = CCur(apZeiritsuData(3, 0)) / 100
            agsngReducedZeiritsuNew = CCur(apZeiritsuData(4, 0)) / 100
            agstrDateReducedZeiNew = CStr(apZeiritsuData(5, 0))
            
        Case SQL_DATA_NONE
            Call csPutLog("Main", "ｺﾝﾄﾛｰﾙﾏｽﾀが設定されていません", ERR_PROGRAM_ID)
            GoTo ErrorHandler
        Case SQL_NG
            Call csPutLog("Main", dbErrDescription & "【SQL】" & dbSQL, ERR_PROGRAM_ID)
            GoTo ErrorHandler
    End Select
    
    'メインの実行処理呼び出し
    If Not (afExecuteDone()) Then
        GoTo ErrorHandler:
    End If
    
    'DB切断
    Call cfCloseDatabase
    
    Call csPutLog("Main", "処理終了", PROGRAM_ID, agLogFlg)
    
Exit Sub

'◆◇ 異常終了 ◇◆
ErrorHandler:
    'トランザクション開始中ならば、ロールバック
    If agintTranFlg = TRANS_STARTED Then
        adoConn.RollbackTrans
        agintTranFlg = TRANS_FINISHED
    End If
    'DB切断
    Call cfCloseDatabase
End Sub


Private Function afExecuteDone() As Boolean
'************************************************************************
'*  関数名      ：Private Function afExecuteDone() AS Boolean
'*  版数        ：001
'*  機能概要    ：実行処理
'*  引数        ：無し
'*  戻り値      ：True:成功、False:失敗
'*  備考        ：
'*  更新履歴    ：2006/08/26 Rev 6.8.26 新規作成 by T.Yoshimura
'************************************************************************
    Dim apSeikyuWorkData()  As String   'WO_FC請求処理(請求書発行対象)検索結果データ
    Dim apFCKanriData()     As String   'M_FC管理検索結果データ
    Dim apTenpoShiireData() As String   '店舗・仕入先検索結果データ
    Dim apSeikyuZenData()   As String   '前月請求書検索結果データ
    Dim apNyukinZenData()   As String   '前月入金検索結果データ
    Dim apstrZeeKigyoCd     As String   '請求先企業CD（FCジー）
    Dim aplngSeikyuNo       As Long     '請求書番号
    Dim apstrSeikyuYM       As String   '請求年月
    Dim apstrYMDFrom        As String   '請求対象年月日F
    Dim apstrYMDTo          As String   '請求対象年月日T
    Dim aplngTenpoKensu     As Long     '店舗件数
    Dim apintFcSimebi       As Integer  'FC請求締日
    Dim aplngZenZandaka     As Currency '[O_FC請求書]用の前回残高
    Dim aplngSeikyuKei      As Currency '[O_FC請求書]用の今回請求額合計
    Dim xCommand            As String   'コマンド引数
    Dim xSakuseiDate        As String   '引継作成日付
    Dim xSessionID          As String   '引継SESSIOID
    Dim xIdxSeikyuWork      As Integer  'INDEX
    Dim xVariant            As Variant  '一時値
    Dim xTempStr            As String   '一時値
    Dim xStartDay           As String   '月度開始日
    Dim xEndDay             As String   '月度終了日
    Dim xstrShiharaiDay     As String   '支払期日
    
    afExecuteDone = False
    
    Call csPutLog("afExecuteDone", "請求データ集計開始", PROGRAM_ID, agLogFlg)
    
    '----------------------------------------------------
    ' コマンドライン引数取得
    '----------------------------------------------------
    xCommand = Command()
    If Trim(xCommand) = "" Then
        Call csPutLog("afExecuteDone", "コマンドラインが取得できません", ERR_PROGRAM_ID)
        Exit Function  'コマンドラインなしは異常 ⇒ 終了
    End If
    xSessionID = Trim(Left(xCommand, 20))            'SESSIONID
    xSakuseiDate = Trim(Mid(xCommand, 21, 19))  '作成日付
    agstrZerKigyoCd = Trim(Mid(xCommand, 40, 8)) '請求元企業CD（FCザー）
    agstrUserId = Trim(Mid(Left(xCommand, Len(xCommand) - 1), 48, 8))     'ユーザID
    agstrUpdateTime = Format(Now, "yyyy/mm/dd hh:nn:ss")    '更新日付用システム日付
    
    '----------------------------------------------------
    ' WO_FC請求処理より集計対象データ抽出
    '----------------------------------------------------
    dbSQL = ""
    dbSQL = dbSQL & "SELECT 請求先企業CD"
    dbSQL = dbSQL & "     , 請求年月"
    dbSQL = dbSQL & "     , 請求対象年月日F"
    dbSQL = dbSQL & "     , 請求対象年月日T"
    dbSQL = dbSQL & "     , 請求書番号"
    dbSQL = dbSQL & "     , 店舗件数"
    dbSQL = dbSQL & "  FROM WO_FC請求処理"
    dbSQL = dbSQL & " WHERE SESSIONID = '" & xSessionID & "'"
    dbSQL = dbSQL & "   AND 作成日時 = '" & xSakuseiDate & "'"
    dbSQL = dbSQL & "   AND 処理対象ﾌﾗｸﾞ = 1"   '処理対象
    dbSQL = dbSQL & "   AND 処理ｽﾃｰﾀｽ = 0"      '処理開始待ち
    Select Case cDaoSel2Mem(dbSQL, apSeikyuWorkData())
        Case SQL_SUCCESS
        Case SQL_DATA_NONE
            Call csPutLog("afExecuteDone", "WO_FC請求処理データなし 【SQL】" & dbSQL, ERR_PROGRAM_ID)
            Exit Function
        Case SQL_NG
            GoTo ErrorHandlerE
    End Select
    
    '▼▼▼▼▼ 請求対象別ループ ▼▼▼▼▼
    For xIdxSeikyuWork = 0 To UBound(apSeikyuWorkData, 2)
        
        apstrZeeKigyoCd = apSeikyuWorkData(0, xIdxSeikyuWork)
        apstrSeikyuYM = apSeikyuWorkData(1, xIdxSeikyuWork)
        apstrYMDFrom = apSeikyuWorkData(2, xIdxSeikyuWork)
        apstrYMDTo = apSeikyuWorkData(3, xIdxSeikyuWork)
        aplngSeikyuNo = apSeikyuWorkData(4, xIdxSeikyuWork)
        aplngTenpoKensu = CLng(apSeikyuWorkData(5, xIdxSeikyuWork))
        
        '----------------------------------------------------
        ' ワークのステータス変更 ⇒ 処理中：1
        '----------------------------------------------------
        dbSQL = ""
        dbSQL = dbSQL & "UPDATE WO_FC請求処理"
        dbSQL = dbSQL & "   SET 処理ｽﾃｰﾀｽ = 1"
        dbSQL = dbSQL & " WHERE SESSIONID = '" & xSessionID & "'"
        dbSQL = dbSQL & "   AND 作成日時 = '" & xSakuseiDate & "'"
        dbSQL = dbSQL & "   AND 請求元企業CD = " & agstrZerKigyoCd
        dbSQL = dbSQL & "   AND 請求先企業CD = " & apstrZeeKigyoCd
        dbSQL = dbSQL & "   AND 処理対象ﾌﾗｸﾞ = 1"
        If Not (cAdoExecSql(dbSQL, False)) Then
            '更新処理エラー
            GoTo ErrorHandlerE
        End If
        
        '----------------------------------------------------
        ' 請求書番号取得
        '----------------------------------------------------
        If IsNumeric(aplngSeikyuNo) And aplngSeikyuNo <> "0" Then
            '更新の場合
            agintUpdFlg = 1
            aplngSeikyuNo = CLng(aplngSeikyuNo)
        Else
            '追加の場合
            agintUpdFlg = 0
            aplngSeikyuNo = 1
            If Not (cDaoGetData("O_FC請求書", "Max(請求書番号)", "企業CD=" & agstrZerKigyoCd, xVariant)) Then
                If dbErrNumber <> 0 Then
                    GoTo ErrorHandlerE
                End If
            Else
                If xVariant <> "" Then
                    aplngSeikyuNo = CLng(xVariant) + 1
                End If
            End If
        End If
        
        '----------------------------------------------------
        ' M_FC管理データ取得
        '----------------------------------------------------
        dbSQL = ""
        dbSQL = dbSQL & "SELECT 締日"
        dbSQL = dbSQL & "     , 仕入請求率"
        dbSQL = dbSQL & "     , 値引率"
        dbSQL = dbSQL & "     , 仕入消費税単位"
        dbSQL = dbSQL & "     , 請求消費税単位"
        dbSQL = dbSQL & "     , 合計端数桁数"
        dbSQL = dbSQL & "     , 合計端数処理区分"
        dbSQL = dbSQL & "     , 消費税端数桁数"
        dbSQL = dbSQL & "     , 消費税端数処理区分"
        dbSQL = dbSQL & "     , ﾛｲﾔﾘﾃｨ掛率"
        dbSQL = dbSQL & "     , ﾛｲﾔﾘﾃｨ上限金額"
        dbSQL = dbSQL & "     , ﾛｲﾔﾘﾃｨ下限金額"
        dbSQL = dbSQL & "     , ﾛｲﾔﾘﾃｨ対象月度"
        dbSQL = dbSQL & "     , ﾛｲﾔﾘﾃｨ対象売上"
        dbSQL = dbSQL & "     , ﾛｲﾔﾘﾃｨ端数桁数"
        dbSQL = dbSQL & "     , ﾛｲﾔﾘﾃｨ端数処理区分"
        dbSQL = dbSQL & "     , 残高管理区分"
        dbSQL = dbSQL & "     , 請求ｻｲﾄ"
        dbSQL = dbSQL & "     , 入金予定日"
        dbSQL = dbSQL & "     , 支払区分"
        dbSQL = dbSQL & "  FROM M_FC管理"
        dbSQL = dbSQL & " WHERE 企業CD = " & agstrZerKigyoCd
        dbSQL = dbSQL & "   AND FCｵｰﾅｰ企業CD = " & apstrZeeKigyoCd
        Select Case cDaoSel2Mem(dbSQL, apFCKanriData())
            Case SQL_SUCCESS
                agintFcGokeiHasuuKeta = CInt(apFCKanriData(5, 0))
                agintFcGokeiHasuuKbn = CInt(apFCKanriData(6, 0))
                agintFcZeiHasuuKeta = CInt(apFCKanriData(7, 0))
                agintFcZeiHasuuKbn = CInt(apFCKanriData(8, 0))
                agintRoyalRitsu = CCur(apFCKanriData(9, 0))
                agintRoyalJogen = CCur(apFCKanriData(10, 0))
                agintRoyalKagen = CCur(apFCKanriData(11, 0))
                agintRoyalGatsudo = CCur(apFCKanriData(12, 0))
                agintRoyalUriage = CCur(apFCKanriData(13, 0))
                agintRoyalHasuuKeta = CCur(apFCKanriData(14, 0))
                agintRoyalHasuuKbn = CCur(apFCKanriData(15, 0))
                apintZankanri = CCur(apFCKanriData(16, 0))
                agintSeikyuSite = CInt(apFCKanriData(17, 0))
                apintNyukinYoteiDay = CInt(apFCKanriData(18, 0))
                apintShiharaiKubun = CInt(apFCKanriData(19, 0))
            Case SQL_DATA_NONE
                Call csPutLog("afExecuteDone", "M_FC管理データなし 【SQL】" & dbSQL, ERR_PROGRAM_ID)
                Exit Function
            Case SQL_NG
                GoTo ErrorHandlerE
        End Select
        
        '----------------------------------------------------
        ' 対象店舗と仕入先データ取得
        '----------------------------------------------------
        dbSQL = ""
        dbSQL = dbSQL & "SELECT W_対象店舗.企業CD"
        dbSQL = dbSQL & "     , W_対象店舗.店舗CD"
        dbSQL = dbSQL & "     , M_企業仕入先.仕入先CD"
        dbSQL = dbSQL & "     , 締日"
        dbSQL = dbSQL & "     , M_店舗詳細.ASPITﾃﾞｰﾀ開始日付"
        dbSQL = dbSQL & "     , ASPITﾃﾞｰﾀ終了日付"
        dbSQL = dbSQL & "     , CASE WHEN M_FC課金対象外仕入先.仕入先CD Is Null"
        dbSQL = dbSQL & "            THEN 1 ELSE 0 END AS 課金対象フラグ"
        dbSQL = dbSQL & "  FROM (SELECT 企業CD"
        dbSQL = dbSQL & "             , 店舗CD"
        dbSQL = dbSQL & "             , 店舗名称"
        dbSQL = dbSQL & "          FROM M_店舗"
        dbSQL = dbSQL & "         WHERE 企業CD = " & agstrZerKigyoCd
        dbSQL = dbSQL & "           AND FCｵｰﾅｰ企業CD = " & apstrZeeKigyoCd
        dbSQL = dbSQL & "         UNION "
        dbSQL = dbSQL & "        SELECT 企業CD"
        dbSQL = dbSQL & "             , 店舗CD"
        dbSQL = dbSQL & "             , 店舗名称"
        dbSQL = dbSQL & "          FROM M_店舗"
        dbSQL = dbSQL & "         WHERE FCｻﾞｰ企業CD = " & agstrZerKigyoCd
        dbSQL = dbSQL & "           AND 企業CD = " & apstrZeeKigyoCd
        dbSQL = dbSQL & "       ) AS W_対象店舗"
        dbSQL = dbSQL & "  LEFT JOIN"
        dbSQL = dbSQL & "       M_店舗仕入先選択"
        dbSQL = dbSQL & "    ON W_対象店舗.企業CD = M_店舗仕入先選択.企業CD"
        dbSQL = dbSQL & "   AND W_対象店舗.店舗CD = M_店舗仕入先選択.店舗CD"
        dbSQL = dbSQL & "  LEFT JOIN"
        dbSQL = dbSQL & "       M_企業仕入先"
        dbSQL = dbSQL & "    ON W_対象店舗.企業CD = M_企業仕入先.企業CD"
        dbSQL = dbSQL & "   AND M_店舗仕入先選択.仕入先CD = M_企業仕入先.仕入先CD"
        dbSQL = dbSQL & "  LEFT JOIN"
        dbSQL = dbSQL & "       (SELECT 仕入先CD"
        dbSQL = dbSQL & "          FROM M_FC課金対象外仕入先"
        dbSQL = dbSQL & "         WHERE 企業CD = " & agstrZerKigyoCd
        dbSQL = dbSQL & "           AND FCｵｰﾅｰ企業CD = " & apstrZeeKigyoCd
        dbSQL = dbSQL & "       ) M_FC課金対象外仕入先"
        dbSQL = dbSQL & "    ON M_企業仕入先.仕入先CD = M_FC課金対象外仕入先.仕入先CD"
        dbSQL = dbSQL & "  LEFT JOIN"
        dbSQL = dbSQL & "       M_店舗詳細"
        dbSQL = dbSQL & "    ON W_対象店舗.企業CD = M_店舗詳細.企業CD"
        dbSQL = dbSQL & "   AND W_対象店舗.店舗CD = M_店舗詳細.店舗CD"
        Select Case cDaoSel2Mem(dbSQL, apTenpoShiireData())
            Case SQL_SUCCESS
            Case SQL_DATA_NONE
                Call csPutLog("afExecuteDone", "M_店舗,M_企業仕入先データなし 【SQL】" & dbSQL, ERR_PROGRAM_ID)
                Exit Function
            Case SQL_NG
                GoTo ErrorHandlerE
        End Select
        
        '◆◇ トランザクション開始 ◇◆
        adoConn.BeginTrans
        agintTranFlg = TRANS_STARTED
        
        '初期化
        agintGyoNo = 1
        aplngZenZandaka = 0
        aglngKingakukei = 0
        aglngShohizeikei = 0
        aglngOldKei = 0
        aglngOldZei = 0
        aglng10PerKei = 0
        aglng10PerZei = 0
        aglng8PerKei = 0
        aglng8PerZei = 0
        aglngNotZeiKei = 0
        
        '----------------------------------------------------
        ' O_FC請求書明細の行削除
        '----------------------------------------------------
        dbSQL = ""
        dbSQL = dbSQL & "DELETE "
        dbSQL = dbSQL & "  FROM O_FC請求書明細"
        dbSQL = dbSQL & " WHERE 企業CD = " & agstrZerKigyoCd
        dbSQL = dbSQL & "   AND 請求書番号 = " & aplngSeikyuNo
        Call csPutLog("afExecuteDone", "O_FC請求書明細の行削除 : dbSQL=" & dbSQL, PROGRAM_ID, agLogFlg)
        If Not (cAdoExecSql(dbSQL, False)) Then
            GoTo ErrorHandlerE
        End If
        
        '----------------------------------------------------
        ' FC個別請求設定データ取得⇒O_FC請求書明細へ登録
        '----------------------------------------------------
        If Not (afTourokuFCKobetsu(apstrZeeKigyoCd, aplngSeikyuNo, apstrSeikyuYM, apFCKanriData, apTenpoShiireData)) Then
            GoTo ErrorHandlerE
        End If

        '----------------------------------------------------
        ' 仕入買掛データ取得⇒消費税・合計をO_FC請求書明細へ登録
        '----------------------------------------------------
            If Not (afTourokuShiireGokei(apstrZeeKigyoCd, aplngSeikyuNo, apstrSeikyuYM, apFCKanriData, apTenpoShiireData)) Then
                GoTo ErrorHandlerE
            End If
        '----------------------------------------------------
        ' 最終合計情報ををO_FC請求書明細へ登録
        '----------------------------------------------------
        If Not (afTourokuSaishukei(apstrZeeKigyoCd, aplngSeikyuNo, apstrSeikyuYM, apFCKanriData)) Then
            GoTo ErrorHandlerE
        End If
        
        '----------------------------------------------------
        ' 前回残高を取得(残高管理をする場合のみ)
        '----------------------------------------------------
        apintFcSimebi = CInt(apFCKanriData(0, 0))
        xTempStr = Format(DateAdd("m", -1, apstrSeikyuYM & "/01"), "yyyy/mm")
        If apintZankanri = 0 Then
            '先月の請求データを取得
            dbSQL = ""
            dbSQL = dbSQL & "SELECT 前回残高"
            dbSQL = dbSQL & "     , 今回請求額合計"
            dbSQL = dbSQL & "  FROM O_FC請求書"
            dbSQL = dbSQL & " WHERE 企業CD = " & agstrZerKigyoCd
            dbSQL = dbSQL & "   AND FCｵｰﾅｰ企業CD = " & apstrZeeKigyoCd
            dbSQL = dbSQL & "   AND LEFT(請求締日,7) = '" & xTempStr & "'"
            Select Case cDaoSel2Mem(dbSQL, apSeikyuZenData())
                Case SQL_SUCCESS
                    '入金額を取得(対象期間の合計)
                    Call csGetGetudoDate(xTempStr, apintFcSimebi, 1, xStartDay, xEndDay)
                    dbSQL = ""
                    dbSQL = dbSQL & "SELECT IsNull(SUM(入金金額), 0)"
                    dbSQL = dbSQL & "     , IsNull(SUM(振込手数料), 0)"
                    dbSQL = dbSQL & "     , IsNull(SUM(調整金額), 0)"
                    dbSQL = dbSQL & "  FROM O_入金"
                    dbSQL = dbSQL & " WHERE 企業CD = " & agstrZerKigyoCd
                    dbSQL = dbSQL & "   AND FCｵｰﾅｰ企業CD = " & apstrZeeKigyoCd
                    dbSQL = dbSQL & "   AND 入金日付 BETWEEN '" & xStartDay & "' AND '" & xEndDay & "'"
                    Select Case cDaoSel2Mem(dbSQL, apNyukinZenData())
                        Case SQL_SUCCESS
                            '入金データあり ⇒ 残高 = 前回残高 + 今回請求額 - 入金金額合計 - 振込手数料合計 - 調整金額合計
                            aplngZenZandaka = CCur(apSeikyuZenData(0, 0)) + CCur(apSeikyuZenData(1, 0)) - CCur(apNyukinZenData(0, 0)) - CCur(apNyukinZenData(1, 0)) - CCur(apNyukinZenData(2, 0))
                        Case SQL_DATA_NONE
                            '入金データなし ⇒ 残高 = 前回残高 + 今回請求額
                            aplngZenZandaka = CCur(apSeikyuZenData(0, 0)) + CCur(apSeikyuZenData(1, 0))
                        Case SQL_NG
                            GoTo ErrorHandlerE
                    End Select
                Case SQL_DATA_NONE
                Case SQL_NG
                    GoTo ErrorHandlerE
            End Select
        End If
        
        '----------------------------------------------------
        ' 支払期日を算出
        '----------------------------------------------------
        If apintNyukinYoteiDay = 99 Then
            '請求年月 + 請求サイトの末日
            xstrShiharaiDay = Format(DateAdd("d", -1, DateAdd("m", (1 + agintSeikyuSite), apstrSeikyuYM & "/01")), "yyyy/mm/dd")
        Else
            '請求年月 + 請求サイトの入金予定日
            xstrShiharaiDay = Format(DateAdd("m", agintSeikyuSite, apstrSeikyuYM & "/" & Right("0" & CStr(apintNyukinYoteiDay), 2)), "yyyy/mm/dd")
        End If
        Select Case apintShiharaiKubun
            Case 1 '土日祝日前
                Do While afIsHolidayOrWeekEnd(xstrShiharaiDay)
                    xstrShiharaiDay = Format(DateAdd("d", -1, xstrShiharaiDay), "yyyy/mm/dd")
                Loop
            Case 2 '土日祝日明け
                Do While afIsHolidayOrWeekEnd(xstrShiharaiDay)
                    xstrShiharaiDay = Format(DateAdd("d", 1, xstrShiharaiDay), "yyyy/mm/dd")
                Loop
        End Select
        
        '----------------------------------------------------
        ' O_FC請求書への登録／更新
        '----------------------------------------------------
        '今回請求額合計 = 今回請求金額 + 今回請求消費税額
        aplngSeikyuKei = aglngKingakukei + aglngShohizeikei
        dbSQL = ""
        If agintUpdFlg = 0 Then
            dbSQL = dbSQL & "INSERT INTO O_FC請求書"
            dbSQL = dbSQL & "     ( 企業CD"
            dbSQL = dbSQL & "     , FCｵｰﾅｰ企業CD"
            dbSQL = dbSQL & "     , 請求書番号"
            dbSQL = dbSQL & "     , 請求締日"
            dbSQL = dbSQL & "     , 前回残高"
            dbSQL = dbSQL & "     , 今回請求金額"
            dbSQL = dbSQL & "     , 今回請求消費税額"
            dbSQL = dbSQL & "     , 今回請求額合計"
            dbSQL = dbSQL & "     , 締区分"
            dbSQL = dbSQL & "     , 発行区分"
            dbSQL = dbSQL & "     , 支払期日"
            dbSQL = dbSQL & "     , ﾕｰｻﾞID"
            dbSQL = dbSQL & "     , 更新日付"
            dbSQL = dbSQL & ") VALUES ("
            dbSQL = dbSQL & "       " & agstrZerKigyoCd
            dbSQL = dbSQL & "     , " & apstrZeeKigyoCd
            dbSQL = dbSQL & "     , " & aplngSeikyuNo
            dbSQL = dbSQL & "     , '" & apstrYMDTo & "'"
            dbSQL = dbSQL & "     , " & aplngZenZandaka
            dbSQL = dbSQL & "     , " & aglngKingakukei
            dbSQL = dbSQL & "     , " & aglngShohizeikei
            dbSQL = dbSQL & "     , " & aplngSeikyuKei
            dbSQL = dbSQL & "     , 0"
            dbSQL = dbSQL & "     , 0"
            dbSQL = dbSQL & "     , '" & xstrShiharaiDay & "'"
            dbSQL = dbSQL & "     , '" & agstrUserId & "'"
            dbSQL = dbSQL & "     , '" & agstrUpdateTime & "'"
            dbSQL = dbSQL & ")"
        Else
            dbSQL = dbSQL & "UPDATE O_FC請求書"
            dbSQL = dbSQL & "   SET 請求締日 = '" & apstrYMDTo & "'"
            dbSQL = dbSQL & "     , 前回残高 = " & aplngZenZandaka
            dbSQL = dbSQL & "     , 今回請求金額 = " & aglngKingakukei
            dbSQL = dbSQL & "     , 今回請求消費税額 = " & aglngShohizeikei
            dbSQL = dbSQL & "     , 今回請求額合計 = " & aplngSeikyuKei
            dbSQL = dbSQL & "     , 発行区分 = 0"
            dbSQL = dbSQL & "     , 支払期日 = '" & xstrShiharaiDay & "'"
            dbSQL = dbSQL & "     , ﾕｰｻﾞID = '" & agstrUserId & "'"
            dbSQL = dbSQL & "     , 更新日付 = '" & agstrUpdateTime & "'"
            dbSQL = dbSQL & " WHERE 企業CD = " & agstrZerKigyoCd
            dbSQL = dbSQL & "   AND 請求書番号 = " & aplngSeikyuNo
        End If
        Call csPutLog("afExecuteDone", "O_FC請求書への登録／更新 : dbSQL=" & dbSQL, PROGRAM_ID, agLogFlg)
        If Not (cAdoExecSql(dbSQL, False)) Then
            GoTo ErrorHandlerE
        End If
        
        '----------------------------------------------------
        ' WO_FC請求処理の更新
        '----------------------------------------------------
        dbSQL = ""
        dbSQL = dbSQL & "UPDATE WO_FC請求処理"
        dbSQL = dbSQL & "   SET 請求額 = " & aglngKingakukei
        dbSQL = dbSQL & "     , 請求書番号 = " & aplngSeikyuNo
        dbSQL = dbSQL & " WHERE SESSIONID = '" & xSessionID & "'"
        dbSQL = dbSQL & "   AND 作成日時 = '" & xSakuseiDate & "'"
        dbSQL = dbSQL & "   AND 請求元企業CD = " & agstrZerKigyoCd
        dbSQL = dbSQL & "   AND 請求先企業CD = " & apstrZeeKigyoCd
        dbSQL = dbSQL & "   AND 処理対象ﾌﾗｸﾞ = 1"
        Call csPutLog("afExecuteDone", "WO_FC請求処理の更新 : dbSQL=" & dbSQL, PROGRAM_ID, agLogFlg)
        If Not (cAdoExecSql(dbSQL, False)) Then
            GoTo ErrorHandlerE
        End If
        
        '◆◇ トランザクションコミット ◇◆
        adoConn.CommitTrans
        agintTranFlg = TRANS_FINISHED
        
        '----------------------------------------------------
        ' ワークのステータス変更 ⇒ 処理済：9
        '----------------------------------------------------
        dbSQL = ""
        dbSQL = dbSQL & "UPDATE WO_FC請求処理"
        dbSQL = dbSQL & "   SET 処理ｽﾃｰﾀｽ = 9"
        dbSQL = dbSQL & " WHERE SESSIONID = '" & xSessionID & "'"
        dbSQL = dbSQL & "   AND 作成日時 = '" & xSakuseiDate & "'"
        dbSQL = dbSQL & "   AND 請求元企業CD = " & agstrZerKigyoCd
        dbSQL = dbSQL & "   AND 請求先企業CD = " & apstrZeeKigyoCd
        dbSQL = dbSQL & "   AND 処理対象ﾌﾗｸﾞ = 1"
        If Not (cAdoExecSql(dbSQL, False)) Then
            GoTo ErrorHandlerE
        End If
        
    Next
    '▲▲▲▲▲ 請求対象別ループ ▲▲▲▲▲
    
    Call csPutLog("afExecuteDone", "請求データ集計終了", PROGRAM_ID, agLogFlg)
    
    '正常終了
    afExecuteDone = True
    
Exit Function

'◆◇ 異常終了 ◇◆
ErrorHandlerE:  '例外(致命的)⇒終了
    
    Call csPutLog("afExecuteDone", "致命的エラー：" & dbErrDescription & " 【SQL】" & dbSQL, ERR_PROGRAM_ID)
    dbErrNumber = 0
    
    'トランザクション開始中ならば、ロールバック
    If agintTranFlg = TRANS_STARTED Then
        adoConn.RollbackTrans
        agintTranFlg = TRANS_FINISHED
    End If
    
    'ワークのステータス変更 ⇒ 例外エラー：3
    'SQL文作成
    dbSQL = "UPDATE WO_FC請求処理 SET 処理ｽﾃｰﾀｽ = 3"
    dbSQL = dbSQL & " "
    dbSQL = dbSQL & "WHERE SESSIONID='" & xSessionID & "'"
    dbSQL = dbSQL & " AND 作成日時='" & xSakuseiDate & "'"
    dbSQL = dbSQL & " AND 処理対象ﾌﾗｸﾞ=1"
    dbSQL = dbSQL & " AND 処理ｽﾃｰﾀｽ IN (0,1)"
    'SQL実行
    Call cAdoExecSql(dbSQL, False)
    
    On Error GoTo 0
    
End Function


Private Function afTourokuFCKobetsu(apstrZeeKigyoCd As String, aplngSeikyuNo As Long, apstrSeikyuYM As String, apFCKanriData() As String, apTenpoShiireData() As String) As Boolean
'************************************************************************
'*  関数名      ：Private Function afTourokuFCKobetsu() AS Boolean
'*  版数        ：001
'*  機能概要    ：個別請求明細をO_FC請求書明細へ登録
'*  引数        ：apstrZeeKigyoCd As String         : 請求先企業CD（FCジー）
'*              ：aplngSeikyuNo As Long             : 請求書番号
'*              ：apstrSeikyuYM As String           : 請求年月
'*              ：apFCKanriData() As String         : M_FC管理検索結果データ
'*              ：apTenpoShiireData() As String     : 店舗・仕入先検索結果データ
'*  戻り値      ：True:成功、False:失敗
'*  備考        ：
'*  更新履歴    ：2006/08/26 Rev 6.8.26 新規作成 by T.Yoshimura
'*              ：2008/07/23 Rev 8.7.23 複数企業処理時、前の企業の値が引き継がれるﾊﾞｸﾞ修正
'*              ：                      請求額が不正(値引でﾏｲﾅｽがある場合)のﾊﾞｸﾞ修正 by 大庭
'*              ：Rev 19.6.3  No.18_015 軽減税率対応(s-57) - ②受発注：入力機能 by 松尾み
'*              ：Rev 19.9.24 No.18_015 軽減税率対応(s-57)・結合障害対応 by 吉村
'************************************************************************
    Dim apintFcSimebi           As Integer  'FC請求締日
    Dim apintFcSeikyuZeiTani    As Integer  'FC請求消費税単位
    
    Dim apstrHiduke          As String   '日付
    Dim apstrTenpoCd         As String   '店舗CD
    Dim apstrKoumoku         As String   '請求項目
    Dim aplngKingaku         As Currency '請求金額
    Dim aplngShohizei        As Currency '消費税
    Dim apintMeisaiKbn       As Integer  '明細区分
    Dim apintHasseiKbn       As Integer  '発生区分
    Dim xFCSetData()         As String   'FC個別請求設定データ
    Dim apintZeiritsuKbn     As Integer  '税率区分
    
    Dim xStartDay           As String   '月度開始日
    Dim xEndDay             As String   '月度終了日
    Dim xMonthDay           As String   'yyyy/mm/99
    
    Dim xIdx                As Integer  '一時INDEX
    Dim xdateTemp           As String   '一時INDEX
    Dim xIdxTenpoShiire     As Integer  '一時INDEX
    Dim xFlgTenpo           As Boolean  '一時Flg
    Dim aplngTenpoKigyoCd   As Currency
    Dim xGokeiFlg           As Boolean
    Dim xBaseDate           As String   '基準日
    Dim xTaxRate            As Currency '消費税率
    
    Dim xcurTempKingaku         As Currency '一時金額値
    Dim xcurKingaku             As Currency '消費税レコード登録用・対象金額
    Dim xcurTax                 As Currency '消費税レコード登録用・消費税額
    Dim xcurOldRate_Kingaku     As Currency '消費税レコード登録用・旧税率対象金額
    Dim xcurOldRate_Tax         As Currency '消費税レコード登録用・旧税率消費税
    Dim xcurStandard_Kingaku    As Currency '消費税レコード登録用・標準税率対象金額
    Dim xcurStandard_Tax        As Currency '消費税レコード登録用・標準税率消費税
    Dim xcurReduced_Kingaku     As Currency '消費税レコード登録用・軽減税率対象金額
    Dim xcurReduced_Tax         As Currency '消費税レコード登録用・軽減税率消費税
    Dim xintTaxRateKubun        As Integer  '消費税レコード登録用・税率区分
    Dim xintOldRateFlag         As Integer  '消費税レコード登録用・旧税率フラグ
    
    afTourokuFCKobetsu = False
    
    '変数初期化
    aglngNebikiKei = 0
    aglngNebikiZei = 0
    aglngSeikyuKei = 0
    aglngSeikyuZei = 0
    apintFcSimebi = CInt(apFCKanriData(0, 0))               'FC請求締日
    apintFcSeikyuZeiTani = CInt(apFCKanriData(4, 0))        'FC請求消費税単位
    xGokeiFlg = False
    
    '月度開始日＆月度終了日取得
    Call csGetGetudoDate(apstrSeikyuYM, apintFcSimebi, 1, xStartDay, xEndDay)
    xMonthDay = apstrSeikyuYM & "/99"
    
    dbSQL = "SELECT 請求内容,請求金額,発生区分,明細区分,税率区分 FROM M_FC個別請求設定"
    dbSQL = dbSQL & " WHERE 企業CD=" & agstrZerKigyoCd
    dbSQL = dbSQL & " AND FCｵｰﾅｰ企業CD=" & apstrZeeKigyoCd
    dbSQL = dbSQL & " AND 請求区分=0"   '固定項目のみ
    
    Select Case cDaoSel2Mem(dbSQL, xFCSetData())
        Case SQL_SUCCESS    '【データあり】
        Case SQL_DATA_NONE  '【データなし】
            afTourokuFCKobetsu = True
            Exit Function
        Case SQL_NG         '【エラー】
            Call csPutLog("afTourokuFCKobetsu", "M_FC個別請求設定データ取得エラー 【SQL】" & dbSQL, ERR_PROGRAM_ID)
            Exit Function
    End Select
    
    Select Case apintFcSeikyuZeiTani
    '@@@@@@@@@@@@@@@@@@@@@@@@@@ FC請求消費税単位 ： 店舗/日
    Case 1
        '[店舗ループSTART]
        For xIdxTenpoShiire = -1 To UBound(apTenpoShiireData, 2)
            If xIdxTenpoShiire = -1 Then
                apstrTenpoCd = 99999                                    '店舗CD(0:企業単位発生項目用)
                aplngTenpoKigyoCd = 0
                xFlgTenpo = True
            Else
                If apstrTenpoCd <> apTenpoShiireData(1, xIdxTenpoShiire) Then
                    apstrTenpoCd = apTenpoShiireData(1, xIdxTenpoShiire)    '店舗CD
                    xFlgTenpo = True
                Else
                    xFlgTenpo = False
                End If
                aplngTenpoKigyoCd = CCur(apTenpoShiireData(0, xIdxTenpoShiire))
            End If
            If xFlgTenpo Then
                '[日付ループSTART]
                xdateTemp = ""
                Do
                    If xdateTemp = "" Then
                        '初回
                        xdateTemp = xStartDay
                    ElseIf xdateTemp < xEndDay Then
                        '１日加算
                        xdateTemp = Format(DateAdd("d", 1, xdateTemp), "yyyy/mm/dd")
                    ElseIf xdateTemp = xEndDay Then
                        '末日
                        xdateTemp = xMonthDay
                    Else
                        '日付ループ終了
                        Exit Do
                    End If
                    
                    apstrHiduke = xdateTemp                             '日付
                    
                    '消費税レコード登録用変数
                    xcurOldRate_Kingaku = 0  '旧税率対象金額
                    xcurOldRate_Tax = 0      '旧税率消費税
                    xcurStandard_Kingaku = 0 '標準税率対象金額
                    xcurStandard_Tax = 0     '標準税率消費税
                    xcurReduced_Kingaku = 0  '軽減税率対象金額
                    xcurReduced_Tax = 0      '軽減税率消費税
                    xintTaxRateKubun = -1    '税率区分(0:空白, 1:標準税率, 2:軽減税率)
                    
                    
                    '[項目ループSTART]
                    aplngShohizei = 0                                   '消費税
                    For xIdx = 0 To UBound(xFCSetData, 2)
                        apstrKoumoku = xFCSetData(0, xIdx)              '請求項目
                        aplngKingaku = CCur(xFCSetData(1, xIdx))        '請求金額
                        apintHasseiKbn = CInt(xFCSetData(2, xIdx))      '発生区分
                        apintMeisaiKbn = CInt(xFCSetData(3, xIdx))      '明細区分
                        apintZeiritsuKbn = CInt(xFCSetData(4, xIdx))    '税率区分
                        If apintHasseiKbn = 0 Or apintHasseiKbn = 1 Then
                            xBaseDate = apstrHiduke
                        Else
                            xBaseDate = xEndDay
                        End If
                        '発生区分ごとに（企業単位or店舗単位）×（日付単位or月単位）の該当パターン時のみ実行
                        If afCheckHasseiKbn(apintHasseiKbn, apstrTenpoCd, apstrHiduke, xMonthDay, apstrHiduke, xStartDay, xEndDay, apTenpoShiireData, xIdxTenpoShiire) Then
                            '請求額合計or値引額合計の積み上げ処理
                            If apintMeisaiKbn = 1 Then
                                aglngNebikiKei = aglngNebikiKei + aplngKingaku
                                xcurTempKingaku = -1 * aplngKingaku
                            Else
                                aglngSeikyuKei = aglngSeikyuKei + aplngKingaku
                                xcurTempKingaku = aplngKingaku
                            End If
                            dbSQL = afGetSqlTourokuFCKobetsu(apstrZeeKigyoCd, aplngSeikyuNo, apstrHiduke, _
                                apstrTenpoCd, apstrKoumoku, 0, aplngKingaku, CCur(aplngShohizei), apintMeisaiKbn, aplngTenpoKigyoCd, apintZeiritsuKbn, xBaseDate)
                            'SQL実行
                            If Not (cAdoExecSql(dbSQL, False)) Then Exit Function
                            agintGyoNo = agintGyoNo + 1
                            
                            '消費税レコード登録用変数への積上げ処理
                            If apstrHiduke < agstrDateReducedZeiNew Then
                                xcurOldRate_Kingaku = xcurOldRate_Kingaku + xcurTempKingaku
                            Else
                                If apintZeiritsuKbn = 1 Then
                                    xcurStandard_Kingaku = xcurStandard_Kingaku + xcurTempKingaku
                                Else
                                    xcurReduced_Kingaku = xcurReduced_Kingaku + xcurTempKingaku
                                End If
                            End If
                            If xintTaxRateKubun >= -1 Then
                                If xintTaxRateKubun = -1 Then
                                    xintTaxRateKubun = apintZeiritsuKbn
                                Else
                                    If xintTaxRateKubun <> apintZeiritsuKbn Then
                                        xintTaxRateKubun = -9
                                    End If
                                End If
                            End If
                            
                            xGokeiFlg = True
                        End If
                    Next    '[項目ループEND]
                    '◆◇ 消費税発生 ◇◆
                    If xGokeiFlg = True Then
                        '旧税率と標準税率と軽減税率の税額を算出 ＆ 対象金額・消費税額を『旧税率+標準+権限』でセット
                        Call asGetGokeiShohizei(xcurOldRate_Kingaku, xcurOldRate_Tax, afGetTaxRate(TAX_OLD_RATE, apstrHiduke), 1)
                        Call asGetGokeiShohizei(xcurStandard_Kingaku, xcurStandard_Tax, afGetTaxRate(TAX_STANDARD, apstrHiduke), 1)
                        Call asGetGokeiShohizei(xcurReduced_Kingaku, xcurReduced_Tax, afGetTaxRate(TAX_REDUCED, apstrHiduke), 1)
                        xcurKingaku = xcurOldRate_Kingaku + xcurStandard_Kingaku + xcurReduced_Kingaku
                        xcurTax = xcurOldRate_Tax + xcurStandard_Tax + xcurReduced_Tax
                        '[O_FC請求書明細]用の請求金額企業計＆消費税企業計・請求額合計消費税・旧税率対象の合計＆合計消費税・10%対象の合計＆合計消費税・8%対象の合計＆合計消費税の積み上げ処理
                        aglngKingakukei = aglngKingakukei + xcurKingaku
                        aglngShohizeikei = aglngShohizeikei + xcurTax
                        aglngSeikyuZei = aglngSeikyuZei + xcurTax
                        aglngOldKei = aglngOldKei + xcurOldRate_Kingaku
                        aglngOldZei = aglngOldZei + xcurOldRate_Tax
                        aglng10PerKei = aglng10PerKei + xcurStandard_Kingaku
                        aglng10PerZei = aglng10PerZei + xcurStandard_Tax
                        aglng8PerKei = aglng8PerKei + xcurReduced_Kingaku
                        aglng8PerZei = aglng8PerZei + xcurReduced_Tax
                        If apstrHiduke < agstrDateReducedZeiNew Then
                            xintOldRateFlag = 1
                        Else
                            xintOldRateFlag = 0
                        End If
                        
                        '[O_FC請求書明細]への"消費税"レコード登録
                        dbSQL = afGetSqlTourokuFCKobetsu_Tax(apstrZeeKigyoCd _
                                                           , aplngSeikyuNo _
                                                           , apstrHiduke _
                                                           , aplngTenpoKigyoCd _
                                                           , apstrTenpoCd _
                                                           , xcurKingaku _
                                                           , xcurTax _
                                                           , xcurOldRate_Kingaku _
                                                           , xcurOldRate_Tax _
                                                           , xcurStandard_Kingaku _
                                                           , xcurStandard_Tax _
                                                           , xcurReduced_Kingaku _
                                                           , xcurReduced_Tax _
                                                           , xintTaxRateKubun _
                                                           , xintOldRateFlag)
                        'SQL実行
                        If Not (cAdoExecSql(dbSQL, False)) Then Exit Function
                        agintGyoNo = agintGyoNo + 1
                        xGokeiFlg = False
                    End If
                Loop    '[日付ループEND]
            End If
        Next    '[店舗ループEND]
        
    '@@@@@@@@@@@@@@@@@@@@@@@@@@ FC請求消費税単位 ： 日
    Case 2
        '[日付ループSTART]
        xdateTemp = ""
        Do
            If xdateTemp = "" Then
                '初回
                xdateTemp = xStartDay
            ElseIf xdateTemp < xEndDay Then
                '１日加算
                xdateTemp = Format(DateAdd("d", 1, xdateTemp), "yyyy/mm/dd")
            ElseIf xdateTemp = xEndDay Then
                '末日
                xdateTemp = xMonthDay
            Else
                '日付ループ終了
                Exit Do
            End If
            
            apstrHiduke = xdateTemp                             '日付
            
            '消費税レコード登録用変数
            xcurOldRate_Kingaku = 0  '旧税率対象金額
            xcurOldRate_Tax = 0      '旧税率消費税
            xcurStandard_Kingaku = 0 '標準税率対象金額
            xcurStandard_Tax = 0     '標準税率消費税
            xcurReduced_Kingaku = 0  '軽減税率対象金額
            xcurReduced_Tax = 0      '軽減税率消費税
            xintTaxRateKubun = -1    '税率区分(0:空白, 1:標準税率, 2:軽減税率)
            
            aplngShohizei = 0                                   '消費税
            '[項目ループSTART]
            For xIdx = 0 To UBound(xFCSetData, 2)
                apstrKoumoku = xFCSetData(0, xIdx)              '請求項目
                aplngKingaku = CCur(xFCSetData(1, xIdx))        '請求金額
                apintHasseiKbn = CInt(xFCSetData(2, xIdx))      '発生区分
                apintMeisaiKbn = CInt(xFCSetData(3, xIdx))      '明細区分
                apintZeiritsuKbn = CInt(xFCSetData(4, xIdx))    '税率区分
                If apintHasseiKbn = 0 Or apintHasseiKbn = 1 Then
                    xBaseDate = apstrHiduke
                Else
                    xBaseDate = xEndDay
                End If
                '[店舗ループSTART]
                For xIdxTenpoShiire = -1 To UBound(apTenpoShiireData, 2)
                    If xIdxTenpoShiire = -1 Then
                        apstrTenpoCd = 99999                    '店舗CD(0:企業単位発生項目用)
                        xFlgTenpo = True
                        aplngTenpoKigyoCd = 0
                    Else
                        If apstrTenpoCd <> apTenpoShiireData(1, xIdxTenpoShiire) Then
                            apstrTenpoCd = apTenpoShiireData(1, xIdxTenpoShiire)    '店舗CD
                            xFlgTenpo = True
                        Else
                            xFlgTenpo = False
                        End If
                        aplngTenpoKigyoCd = CCur(apTenpoShiireData(0, xIdxTenpoShiire))
                    End If
                    If xFlgTenpo Then
                        '発生区分ごとに（企業単位or店舗単位）×（日付単位or月単位）の該当パターン時のみ実行
                        If afCheckHasseiKbn(apintHasseiKbn, apstrTenpoCd, apstrHiduke, xMonthDay, apstrHiduke, xStartDay, xEndDay, apTenpoShiireData, xIdxTenpoShiire) Then
                            '請求額合計or値引額合計の積み上げ処理
                            If apintMeisaiKbn = 1 Then
                                aglngNebikiKei = aglngNebikiKei + aplngKingaku
                                xcurTempKingaku = -1 * aplngKingaku
                            Else
                                aglngSeikyuKei = aglngSeikyuKei + aplngKingaku
                                xcurTempKingaku = aplngKingaku
                            End If
                            dbSQL = afGetSqlTourokuFCKobetsu(apstrZeeKigyoCd, aplngSeikyuNo, apstrHiduke, _
                                apstrTenpoCd, apstrKoumoku, 0, aplngKingaku, CCur(aplngShohizei), apintMeisaiKbn, aplngTenpoKigyoCd, apintZeiritsuKbn, xBaseDate)
                            'SQL実行
                            If Not (cAdoExecSql(dbSQL, False)) Then Exit Function
                            agintGyoNo = agintGyoNo + 1
                            
                            '消費税レコード登録用変数への積上げ処理
                            If apstrHiduke < agstrDateReducedZeiNew Then
                                xcurOldRate_Kingaku = xcurOldRate_Kingaku + xcurTempKingaku
                            Else
                                If apintZeiritsuKbn = 1 Then
                                    xcurStandard_Kingaku = xcurStandard_Kingaku + xcurTempKingaku
                                Else
                                    xcurReduced_Kingaku = xcurReduced_Kingaku + xcurTempKingaku
                                End If
                            End If
                            If xintTaxRateKubun >= -1 Then
                                If xintTaxRateKubun = -1 Then
                                    xintTaxRateKubun = apintZeiritsuKbn
                                Else
                                    If xintTaxRateKubun <> apintZeiritsuKbn Then
                                        xintTaxRateKubun = -9
                                    End If
                                End If
                            End If
                            
                            xGokeiFlg = True
                        End If
                    End If
                Next    '[店舗ループEND]
            Next    '[項目ループEND]
            '◆◇ 消費税発生 ◇◆
            If xGokeiFlg = True Then
                '旧税率と標準税率と軽減税率の税額を算出 ＆ 対象金額・消費税額を『旧税率+標準+権限』でセット
                Call asGetGokeiShohizei(xcurOldRate_Kingaku, xcurOldRate_Tax, afGetTaxRate(TAX_OLD_RATE, apstrHiduke), 1)
                Call asGetGokeiShohizei(xcurStandard_Kingaku, xcurStandard_Tax, afGetTaxRate(TAX_STANDARD, apstrHiduke), 1)
                Call asGetGokeiShohizei(xcurReduced_Kingaku, xcurReduced_Tax, afGetTaxRate(TAX_REDUCED, apstrHiduke), 1)
                xcurKingaku = xcurOldRate_Kingaku + xcurStandard_Kingaku + xcurReduced_Kingaku
                xcurTax = xcurOldRate_Tax + xcurStandard_Tax + xcurReduced_Tax
                '[O_FC請求書明細]用の請求金額企業計＆消費税企業計・請求額合計消費税・旧税率対象の合計＆合計消費税・10%対象の合計＆合計消費税・8%対象の合計＆合計消費税の積み上げ処理
                aglngKingakukei = aglngKingakukei + xcurKingaku
                aglngShohizeikei = aglngShohizeikei + xcurTax
                aglngSeikyuZei = aglngSeikyuZei + xcurTax
                aglngOldKei = aglngOldKei + xcurOldRate_Kingaku
                aglngOldZei = aglngOldZei + xcurOldRate_Tax
                aglng10PerKei = aglng10PerKei + xcurStandard_Kingaku
                aglng10PerZei = aglng10PerZei + xcurStandard_Tax
                aglng8PerKei = aglng8PerKei + xcurReduced_Kingaku
                aglng8PerZei = aglng8PerZei + xcurReduced_Tax
                If apstrHiduke < agstrDateReducedZeiNew Then
                    xintOldRateFlag = 1
                Else
                    xintOldRateFlag = 0
                End If
                
                '[O_FC請求書明細]への"消費税"レコード登録
                dbSQL = afGetSqlTourokuFCKobetsu_Tax(apstrZeeKigyoCd _
                                                   , aplngSeikyuNo _
                                                   , apstrHiduke _
                                                   , aplngTenpoKigyoCd _
                                                   , 0 _
                                                   , xcurKingaku _
                                                   , xcurTax _
                                                   , xcurOldRate_Kingaku _
                                                   , xcurOldRate_Tax _
                                                   , xcurStandard_Kingaku _
                                                   , xcurStandard_Tax _
                                                   , xcurReduced_Kingaku _
                                                   , xcurReduced_Tax _
                                                   , xintTaxRateKubun _
                                                   , xintOldRateFlag)
                'SQL実行
                If Not (cAdoExecSql(dbSQL, False)) Then Exit Function
                agintGyoNo = agintGyoNo + 1
                xGokeiFlg = False
            End If
        Loop    '[日付ループEND]
        
    '@@@@@@@@@@@@@@@@@@@@@@@@@@ FC請求消費税単位 ： 店舗/月
    Case 3
        '[店舗ループSTART]
        For xIdxTenpoShiire = -1 To UBound(apTenpoShiireData, 2)
            If xIdxTenpoShiire = -1 Then
                apstrTenpoCd = 99999                            '店舗CD(0:企業単位発生項目用)
                xFlgTenpo = True
                aplngTenpoKigyoCd = 0
            Else
                If apstrTenpoCd <> apTenpoShiireData(1, xIdxTenpoShiire) Then
                    apstrTenpoCd = apTenpoShiireData(1, xIdxTenpoShiire)    '店舗CD
                    xFlgTenpo = True
                Else
                    xFlgTenpo = False
                End If
                aplngTenpoKigyoCd = CCur(apTenpoShiireData(0, xIdxTenpoShiire))
            End If
             
            If xFlgTenpo Then
                aplngShohizei = 0                               '消費税
                
                '消費税レコード登録用変数
                xcurOldRate_Kingaku = 0    '旧税率対象金額
                xcurOldRate_Tax = 0        '旧税率消費税
                xcurStandard_Kingaku = 0   '標準税率対象金額
                xcurStandard_Tax = 0       '標準税率消費税
                xcurReduced_Kingaku = 0    '軽減税率対象金額
                xcurReduced_Tax = 0        '軽減税率消費税
                xintTaxRateKubun = -1      '税率区分(0:空白, 1:標準税率, 2:軽減税率)
                xintOldRateFlag = -1
                
                
                '[項目ループSTART]
                For xIdx = 0 To UBound(xFCSetData, 2)
                    apstrKoumoku = xFCSetData(0, xIdx)              '請求項目
                    aplngKingaku = CCur(xFCSetData(1, xIdx))        '請求金額
                    apintMeisaiKbn = CInt(xFCSetData(3, xIdx))      '明細区分
                    apintHasseiKbn = CInt(xFCSetData(2, xIdx))      '発生区分
                    apintZeiritsuKbn = CInt(xFCSetData(4, xIdx))    '税率区分

                    '[日付ループSTART]
                    xdateTemp = ""
                    Do
                        If xdateTemp = "" Then
                            '初回
                            xdateTemp = xStartDay
                        ElseIf xdateTemp < xEndDay Then
                            '１日加算
                            xdateTemp = Format(DateAdd("d", 1, xdateTemp), "yyyy/mm/dd")
                        ElseIf xdateTemp = xEndDay Then
                            '末日
                            xdateTemp = xMonthDay
                        Else
                            '日付ループ終了
                            Exit Do
                        End If
                        
                        apstrHiduke = xdateTemp                 '日付
                        If apintHasseiKbn = 0 Or apintHasseiKbn = 1 Then
                            xBaseDate = apstrHiduke
                        Else
                            xBaseDate = xEndDay
                        End If
                        '発生区分ごとに（企業単位or店舗単位）×（日付単位or月単位）の該当パターン時のみ実行
                        If afCheckHasseiKbn(apintHasseiKbn, apstrTenpoCd, apstrHiduke, xMonthDay, apstrHiduke, xStartDay, xEndDay, apTenpoShiireData, xIdxTenpoShiire) Then
                            '請求額合計or値引額合計の積み上げ処理
                            If apintMeisaiKbn = 1 Then
                                aglngNebikiKei = aglngNebikiKei + aplngKingaku
                                xcurTempKingaku = -1 * aplngKingaku
                            Else
                                aglngSeikyuKei = aglngSeikyuKei + aplngKingaku
                                xcurTempKingaku = aplngKingaku
                            End If
                            dbSQL = afGetSqlTourokuFCKobetsu(apstrZeeKigyoCd, aplngSeikyuNo, apstrHiduke, _
                                apstrTenpoCd, apstrKoumoku, 0, aplngKingaku, CCur(aplngShohizei), apintMeisaiKbn, aplngTenpoKigyoCd, apintZeiritsuKbn, xBaseDate)
                            'SQL実行
                            If Not (cAdoExecSql(dbSQL, False)) Then Exit Function
                            agintGyoNo = agintGyoNo + 1
                            
                            '消費税レコード登録用変数への積上げ処理
                            If xEndDay < agstrDateReducedZeiNew Then
                                xcurOldRate_Kingaku = xcurOldRate_Kingaku + xcurTempKingaku
                                If xintOldRateFlag = -1 Then
                                    xintOldRateFlag = 1
                                End If
                            Else
                                If apintZeiritsuKbn = 1 Then
                                    xcurStandard_Kingaku = xcurStandard_Kingaku + xcurTempKingaku
                                Else
                                    xcurReduced_Kingaku = xcurReduced_Kingaku + xcurTempKingaku
                                End If
                                If xintOldRateFlag = -1 Then
                                    xintOldRateFlag = 0
                                End If
                            End If
                            If xintTaxRateKubun >= -1 Then
                                If xintTaxRateKubun = -1 Then
                                    xintTaxRateKubun = apintZeiritsuKbn
                                Else
                                    If xintTaxRateKubun <> apintZeiritsuKbn Then
                                        xintTaxRateKubun = -9
                                    End If
                                End If
                            End If
                            
                            xGokeiFlg = True
                        End If
                    Loop    '[日付ループEND]
                Next    '[項目ループEND]
                '◆◇ 消費税発生 ◇◆
                If xGokeiFlg = True Then
                    '旧税率と標準税率と軽減税率の税額を算出 ＆ 対象金額・消費税額を『旧税率+標準+権限』でセット
                    Call asGetGokeiShohizei(xcurOldRate_Kingaku, xcurOldRate_Tax, afGetTaxRate(TAX_OLD_RATE, xEndDay), 1)
                    Call asGetGokeiShohizei(xcurStandard_Kingaku, xcurStandard_Tax, afGetTaxRate(TAX_STANDARD, xEndDay), 1)
                    Call asGetGokeiShohizei(xcurReduced_Kingaku, xcurReduced_Tax, afGetTaxRate(TAX_REDUCED, xEndDay), 1)
                    xcurKingaku = xcurOldRate_Kingaku + xcurStandard_Kingaku + xcurReduced_Kingaku
                    xcurTax = xcurOldRate_Tax + xcurStandard_Tax + xcurReduced_Tax
                    '[O_FC請求書明細]用の請求金額企業計＆消費税企業計・請求額合計消費税・旧税率対象の合計＆合計消費税・10%対象の合計＆合計消費税・8%対象の合計＆合計消費税の積み上げ処理
                    aglngKingakukei = aglngKingakukei + xcurKingaku
                    aglngShohizeikei = aglngShohizeikei + xcurTax
                    aglngSeikyuZei = aglngSeikyuZei + xcurTax
                    aglngOldKei = aglngOldKei + xcurOldRate_Kingaku
                    aglngOldZei = aglngOldZei + xcurOldRate_Tax
                    aglng10PerKei = aglng10PerKei + xcurStandard_Kingaku
                    aglng10PerZei = aglng10PerZei + xcurStandard_Tax
                    aglng8PerKei = aglng8PerKei + xcurReduced_Kingaku
                    aglng8PerZei = aglng8PerZei + xcurReduced_Tax
                    
                    '[O_FC請求書明細]への"消費税"レコード登録
                    dbSQL = afGetSqlTourokuFCKobetsu_Tax(apstrZeeKigyoCd _
                                                       , aplngSeikyuNo _
                                                       , xMonthDay _
                                                       , aplngTenpoKigyoCd _
                                                       , apstrTenpoCd _
                                                       , xcurKingaku _
                                                       , xcurTax _
                                                       , xcurOldRate_Kingaku _
                                                       , xcurOldRate_Tax _
                                                       , xcurStandard_Kingaku _
                                                       , xcurStandard_Tax _
                                                       , xcurReduced_Kingaku _
                                                       , xcurReduced_Tax _
                                                       , xintTaxRateKubun _
                                                       , xintOldRateFlag)
                    'SQL実行
                    If Not (cAdoExecSql(dbSQL, False)) Then Exit Function
                    agintGyoNo = agintGyoNo + 1
                    xGokeiFlg = False
                End If
            End If
        Next    '[店舗ループEND]
    '@@@@@@@@@@@@@@@@@@@@@@@@@@ FC請求消費税単位 ： 明細,月
    Case 0, 4
        aplngShohizei = 0                               '消費税
        
        If apintFcSeikyuZeiTani = 4 Then
            '消費税レコード登録用変数
            xcurOldRate_Kingaku = 0  '旧税率対象金額
            xcurOldRate_Tax = 0      '旧税率消費税
            xcurStandard_Kingaku = 0 '標準税率対象金額
            xcurStandard_Tax = 0     '標準税率消費税
            xcurReduced_Kingaku = 0  '軽減税率対象金額
            xcurReduced_Tax = 0      '軽減税率消費税
            xintTaxRateKubun = -1    '税率区分(0:空白, 1:標準税率, 2:軽減税率)
            xintOldRateFlag = -1     '旧税率フラグ(1:旧税率)
        End If
        
        '[項目ループSTART]
        For xIdx = 0 To UBound(xFCSetData, 2)
            apstrKoumoku = xFCSetData(0, xIdx)           '請求項目
            aplngKingaku = CCur(xFCSetData(1, xIdx))     '請求金額
            apintHasseiKbn = CInt(xFCSetData(2, xIdx))   '発生区分
            apintMeisaiKbn = CInt(xFCSetData(3, xIdx))   '明細区分
            apintZeiritsuKbn = CInt(xFCSetData(4, xIdx)) '税率区分
            
            '[店舗ループSTART]
            For xIdxTenpoShiire = -1 To UBound(apTenpoShiireData, 2)
                If xIdxTenpoShiire = -1 Then
                    apstrTenpoCd = 99999                '店舗CD(0:企業単位発生項目用)
                    xFlgTenpo = True
                    aplngTenpoKigyoCd = 0
                Else
                    If apstrTenpoCd <> apTenpoShiireData(1, xIdxTenpoShiire) Then
                        apstrTenpoCd = apTenpoShiireData(1, xIdxTenpoShiire)    '店舗CD
                        xFlgTenpo = True
                    Else
                        xFlgTenpo = False
                    End If
                    aplngTenpoKigyoCd = CCur(apTenpoShiireData(0, xIdxTenpoShiire))
                End If
                
                If xFlgTenpo Then
                    '[日付ループSTART]
                    xdateTemp = ""
                    Do
                        If xdateTemp = "" Then
                            '初回
                            xdateTemp = xStartDay
                        ElseIf xdateTemp < xEndDay Then
                            '１日加算
                            xdateTemp = Format(DateAdd("d", 1, xdateTemp), "yyyy/mm/dd")
                        ElseIf xdateTemp = xEndDay Then
                            '末日
                            xdateTemp = xMonthDay
                        Else
                            '日付ループ終了
                            Exit Do
                        End If
                        
                        apstrHiduke = xdateTemp         '日付
                        '発生区分ごとに（企業単位or店舗単位）×（日付単位or月単位）の該当パターン時のみ実行
                        If afCheckHasseiKbn(apintHasseiKbn, apstrTenpoCd, apstrHiduke, xMonthDay, apstrHiduke, xStartDay, xEndDay, apTenpoShiireData, xIdxTenpoShiire) Then
                            
                            '◆◇ 消費税発生 ◇◆
                            If apintHasseiKbn = 0 Or apintHasseiKbn = 1 Then
                                If apstrHiduke <> xMonthDay Then
                                    xBaseDate = apstrHiduke
                                Else
                                    xBaseDate = xEndDay
                                End If
                            Else
                                xBaseDate = xEndDay
                            End If
                            If apintFcSeikyuZeiTani = 0 Then
                                '@@@@@ FC請求消費税単位 ： 明細
                                
                                '税額を算出＆旧税率対象の合計＆合計消費税・10%対象の合計＆合計消費税・8%対象の合計＆合計消費税の積み上げ処理
                                If xBaseDate < agstrDateReducedZeiNew Then
                                    Call asGetGokeiShohizei(aplngKingaku, aplngShohizei, afGetTaxRate(TAX_OLD_RATE, xBaseDate), 1)
                                    If apintMeisaiKbn = 1 Then
                                        aglngOldKei = aglngOldKei - aplngKingaku
                                        aglngOldZei = aglngOldZei - aplngShohizei
                                    Else
                                        aglngOldKei = aglngOldKei + aplngKingaku
                                        aglngOldZei = aglngOldZei + aplngShohizei
                                    End If
                                Else
                                    If apintZeiritsuKbn = 1 Then
                                        Call asGetGokeiShohizei(aplngKingaku, aplngShohizei, afGetTaxRate(TAX_STANDARD, xBaseDate), 1)
                                        If apintMeisaiKbn = 1 Then
                                            aglng10PerKei = aglng10PerKei - aplngKingaku
                                            aglng10PerZei = aglng10PerZei - aplngShohizei
                                        Else
                                            aglng10PerKei = aglng10PerKei + aplngKingaku
                                            aglng10PerZei = aglng10PerZei + aplngShohizei
                                        End If
                                    Else
                                        Call asGetGokeiShohizei(aplngKingaku, aplngShohizei, afGetTaxRate(TAX_REDUCED, xBaseDate), 1)
                                        If apintMeisaiKbn = 1 Then
                                            aglng8PerKei = aglng8PerKei - aplngKingaku
                                            aglng8PerZei = aglng8PerZei - aplngShohizei
                                        Else
                                            aglng8PerKei = aglng8PerKei + aplngKingaku
                                            aglng8PerZei = aglng8PerZei + aplngShohizei
                                        End If
                                    End If
                                End If
                                
                                '[O_FC請求書明細]用の請求金額企業計＆消費税企業計・請求額合計消費税or値引額合計消費税の積み上げ処理(※値引額合計消費税は利用箇所無し)
                                If apintMeisaiKbn = 1 Then
                                    aglngKingakukei = aglngKingakukei - aplngKingaku
                                    aglngShohizeikei = aglngShohizeikei - aplngShohizei
                                    aglngNebikiZei = aglngNebikiZei + aplngShohizei
                                Else
                                    aglngKingakukei = aglngKingakukei + aplngKingaku
                                    aglngShohizeikei = aglngShohizeikei + aplngShohizei
                                    aglngSeikyuZei = aglngSeikyuZei + aplngShohizei
                                End If
                            End If
                            '請求額合計or値引額合計の積み上げ処理
                            If apintMeisaiKbn = 1 Then
                                aglngNebikiKei = aglngNebikiKei + aplngKingaku
                                xcurTempKingaku = -1 * aplngKingaku
                            Else
                                aglngSeikyuKei = aglngSeikyuKei + aplngKingaku
                                xcurTempKingaku = aplngKingaku
                            End If
                            dbSQL = afGetSqlTourokuFCKobetsu(apstrZeeKigyoCd, aplngSeikyuNo, apstrHiduke, _
                                apstrTenpoCd, apstrKoumoku, 0, aplngKingaku, CCur(aplngShohizei), apintMeisaiKbn, aplngTenpoKigyoCd, apintZeiritsuKbn, xBaseDate)
                            'SQL実行
                            If Not (cAdoExecSql(dbSQL, False)) Then Exit Function
                            agintGyoNo = agintGyoNo + 1
                            
                            If apintFcSeikyuZeiTani = 4 Then
                                '消費税レコード登録用変数への積上げ処理
                                If xBaseDate < agstrDateReducedZeiNew Then
                                    xcurOldRate_Kingaku = xcurOldRate_Kingaku + xcurTempKingaku
                                    If xintOldRateFlag = -1 Then
                                        xintOldRateFlag = 1
                                    End If
                                Else
                                    If apintZeiritsuKbn = 1 Then
                                        xcurStandard_Kingaku = xcurStandard_Kingaku + xcurTempKingaku
                                    Else
                                        xcurReduced_Kingaku = xcurReduced_Kingaku + xcurTempKingaku
                                    End If
                                    xintOldRateFlag = 0
                                End If
                                If xintTaxRateKubun >= -1 Then
                                    If xintTaxRateKubun = -1 Then
                                        xintTaxRateKubun = apintZeiritsuKbn
                                    Else
                                        If xintTaxRateKubun <> apintZeiritsuKbn Then
                                            xintTaxRateKubun = -9
                                        End If
                                    End If
                                End If
                            End If
                            
                            xGokeiFlg = True
                        End If
                    Loop    '[日付ループEND]
                End If
            Next    '[店舗ループEND]
        Next    '[項目ループEND]
        If apintFcSeikyuZeiTani = 4 Then
            '@@@@@ FC請求消費税単位 ： 月
            '◆◇ 消費税発生 ◇◆
            If xGokeiFlg = True Then
                '旧税率と標準税率と軽減税率の税額を算出 ＆ 対象金額・消費税額を『旧税率+標準+権限』でセット
                Call asGetGokeiShohizei(xcurOldRate_Kingaku, xcurOldRate_Tax, afGetTaxRate(TAX_OLD_RATE, xEndDay), 1)
                Call asGetGokeiShohizei(xcurStandard_Kingaku, xcurStandard_Tax, afGetTaxRate(TAX_STANDARD, xEndDay), 1)
                Call asGetGokeiShohizei(xcurReduced_Kingaku, xcurReduced_Tax, afGetTaxRate(TAX_REDUCED, xEndDay), 1)
                xcurKingaku = xcurOldRate_Kingaku + xcurStandard_Kingaku + xcurReduced_Kingaku
                xcurTax = xcurOldRate_Tax + xcurStandard_Tax + xcurReduced_Tax
                '[O_FC請求書明細]用の請求金額企業計＆消費税企業計・請求額合計消費税・旧税率対象の合計＆合計消費税・10%対象の合計＆合計消費税・8%対象の合計＆合計消費税の積み上げ処理
                aglngKingakukei = aglngKingakukei + xcurKingaku
                aglngShohizeikei = aglngShohizeikei + xcurTax
                aglngSeikyuZei = aglngSeikyuZei + xcurTax
                aglngOldKei = aglngOldKei + xcurOldRate_Kingaku
                aglngOldZei = aglngOldZei + xcurOldRate_Tax
                aglng10PerKei = aglng10PerKei + xcurStandard_Kingaku
                aglng10PerZei = aglng10PerZei + xcurStandard_Tax
                aglng8PerKei = aglng8PerKei + xcurReduced_Kingaku
                aglng8PerZei = aglng8PerZei + xcurReduced_Tax
                
                dbSQL = afGetSqlTourokuFCKobetsu_Tax(apstrZeeKigyoCd _
                                                   , aplngSeikyuNo _
                                                   , xMonthDay _
                                                   , aplngTenpoKigyoCd _
                                                   , 0 _
                                                   , xcurKingaku _
                                                   , xcurTax _
                                                   , xcurOldRate_Kingaku _
                                                   , xcurOldRate_Tax _
                                                   , xcurStandard_Kingaku _
                                                   , xcurStandard_Tax _
                                                   , xcurReduced_Kingaku _
                                                   , xcurReduced_Tax _
                                                   , xintTaxRateKubun _
                                                   , xintOldRateFlag)
                'SQL実行
                If Not (cAdoExecSql(dbSQL, False)) Then Exit Function
                agintGyoNo = agintGyoNo + 1
                xGokeiFlg = False
            End If
        End If
    Case Else
        'FC請求消費税単位 ： 異常
        Call csPutLog("afTourokuFCKobetsu", "請求消費税単位-異常 : " & apintFcSeikyuZeiTani, PROGRAM_ID, agLogFlg)
    End Select
    
    '
    afTourokuFCKobetsu = True
    
End Function


Private Function afCheckHasseiKbn(xHasseiKbn As Integer, xstrTenpoCd As String, xstrHiduke As String, xstrMonth As String, _
        apstrHiduke As String, xStartDay As String, xEndDay As String, apTenpoShiireData() As String, xIdxTenpoShiire As Integer) As Boolean
'************************************************************************
'*  関数名      ：Private Function afCheckHasseiKbn() AS Boolean
'*  版数        ：001
'*  機能概要    ：発生区分による実行判定
'*  引数        ：
'*  戻り値      ：True : 実行OK  False : 実行NG
'*  備考        ：
'*  更新履歴    ：2006/08/26 Rev 6.8.26 新規作成 by T.Yoshimura
'************************************************************************
    
    afCheckHasseiKbn = False
    
    Select Case xHasseiKbn
    Case 0  '店舗/日
        If xstrTenpoCd <> 99999 Then
            If xstrHiduke <> xstrMonth Then
                If Not (apstrHiduke < apTenpoShiireData(4, xIdxTenpoShiire) Or _
                   apTenpoShiireData(5, xIdxTenpoShiire) < apstrHiduke) Then  '開店前,閉店済店舗は除外
                    afCheckHasseiKbn = True
                End If
            End If
        End If
    Case 1  '日
        If xstrTenpoCd = 99999 Then
            If xstrHiduke <> xstrMonth Then
                afCheckHasseiKbn = True
            End If
        End If
    Case 2  '店舗/月
        If xstrTenpoCd <> 99999 Then
            If Not (xEndDay < apTenpoShiireData(4, xIdxTenpoShiire) Or _
                apTenpoShiireData(5, xIdxTenpoShiire) < xStartDay) Then  '開店前,閉店済店舗は除外
                If xstrHiduke = xstrMonth Then
                    afCheckHasseiKbn = True
                End If
            End If
        End If
    Case 3  '月
        If xstrTenpoCd = 99999 Then
            If xstrHiduke = xstrMonth Then
                afCheckHasseiKbn = True
            End If
        End If
    End Select
    
End Function


Private Function afGetSqlTourokuFCKobetsu(apstrZeeKigyoCd As String, aplngSeikyuNo As Long, apstrHiduke As String, _
    apstrTenpoCd As String, apstrKoumoku As String, apintGokeiKbn As String, _
    aplngKingaku As Currency, aplngShohizei As Currency, apintMeisaiKbn As Integer, aplngTenpoKigyoCd As Currency, _
    apintZeiritsuKbn As Integer, apstrBaseDate As String) As String
'************************************************************************
'*  関数名      ：Private Function afGetSqlTourokuFCKobetsu() AS String
'*  版数        ：001
'*  機能概要    ：SQLの取得
'*  引数        ：
'*  戻り値      ：SQL
'*  備考        ：
'*  更新履歴    ：2006/08/26 Rev 6.8.26 新規作成 by T.Yoshimura
'*              : Rev 19.6.3 No.18_015 軽減税率対応(s-57) - ②受発注：入力機能 by 松尾み
'************************************************************************
Dim xSql
    
    xSql = "INSERT INTO O_FC請求書明細"
    xSql = xSql & "("
    xSql = xSql & " 企業CD"
    xSql = xSql & " ,FCｵｰﾅｰ企業CD"
    xSql = xSql & " ,請求書番号"
    xSql = xSql & " ,行番号"
    xSql = xSql & " ,日付"
    xSql = xSql & " ,対象店舗企業CD"
    xSql = xSql & " ,店舗CD"
    xSql = xSql & " ,仕入先CD"
    xSql = xSql & " ,合計区分"
    xSql = xSql & " ,請求区分"
    xSql = xSql & " ,請求項目"
    xSql = xSql & " ,請求金額"
    xSql = xSql & " ,消費税"
    xSql = xSql & " ,旧税率対象金額"
    xSql = xSql & " ,旧税率消費税"
    xSql = xSql & " ,標準税率対象金額"
    xSql = xSql & " ,標準税率消費税"
    xSql = xSql & " ,軽減税率対象金額"
    xSql = xSql & " ,軽減税率消費税"
    xSql = xSql & " ,非課税対象金額"
    xSql = xSql & " ,明細区分"
    xSql = xSql & " ,税率区分"
    xSql = xSql & " ,旧税率ﾌﾗｸﾞ"
    xSql = xSql & " ,ﾕｰｻﾞID"
    xSql = xSql & " ,更新日付"
    xSql = xSql & ")"
    xSql = xSql & "VALUES "
    xSql = xSql & "(" & agstrZerKigyoCd         '企業CD
    xSql = xSql & "," & apstrZeeKigyoCd         'FCｵｰﾅｰ企業CD
    xSql = xSql & "," & aplngSeikyuNo           '請求書番号
    xSql = xSql & "," & agintGyoNo              '行番号
    xSql = xSql & ",'" & apstrHiduke & "'"      '日付
    xSql = xSql & "," & aplngTenpoKigyoCd       '対象店舗企業CD
    If apstrTenpoCd = 0 Then
        xSql = xSql & ",99999"                  '店舗CD
    Else
        xSql = xSql & "," & apstrTenpoCd        '店舗CD
    End If
    xSql = xSql & ",0"                          '仕入先CD（個別請求明細は0固定）
    xSql = xSql & "," & apintGokeiKbn           '合計区分（0:明細、1:合計）
    xSql = xSql & ",1"                          '請求区分（1:入力）
    xSql = xSql & ",'" & apstrKoumoku & "'"     '請求項目
    xSql = xSql & "," & aplngKingaku            '請求金額
    xSql = xSql & "," & aplngShohizei           '消費税
    If apstrBaseDate < agstrDateReducedZeiNew Then
    '軽減税率開始前
        xSql = xSql & " ," & aplngKingaku       '旧税率対象金額"
        xSql = xSql & " ," & aplngShohizei      '旧税率消費税"
        xSql = xSql & " ,0"                     '標準税率対象金額"
        xSql = xSql & " ,0"                     '標準税率消費税"
        xSql = xSql & " ,0"                     '軽減税率対象金額"
        xSql = xSql & " ,0"                     '軽減税率消費税"
    Else
    '軽減税率開始後
        xSql = xSql & " ,0"                     '旧税率対象金額"
        xSql = xSql & " ,0"                     '旧税率消費税"
        If apintZeiritsuKbn = 1 Then
        '標準
            xSql = xSql & " ," & aplngKingaku        '標準税率対象金額"
            xSql = xSql & " ," & aplngShohizei       '標準税率消費税"
            xSql = xSql & " ,0"                      '軽減税率対象金額"
            xSql = xSql & " ,0"                      '軽減税率消費税"
        Else
        '軽減
            xSql = xSql & " ,0"                      '標準税率対象金額"
            xSql = xSql & " ,0"                      '標準税率消費税"
            xSql = xSql & " ," & aplngKingaku        '軽減税率対象金額"
            xSql = xSql & " ," & aplngShohizei       '軽減税率消費税"
        End If
    End If
    xSql = xSql & " ,0"                         '非課税対象金額"
    xSql = xSql & "," & apintMeisaiKbn          '明細区分
    xSql = xSql & "," & apintZeiritsuKbn        '税率区分  （1:標準税率、2:軽減税率）
    If apstrBaseDate < agstrDateReducedZeiNew Then
        xSql = xSql & ",1"                      '旧税率ﾌﾗｸﾞ（1:軽減税率施行前の税率）
    Else
        xSql = xSql & ",NULL"                   '旧税率ﾌﾗｸﾞ（1:軽減税率施行前の税率）
    End If
    xSql = xSql & ",'" & agstrUserId & "'"      'ﾕｰｻﾞID
    xSql = xSql & ",'" & agstrUpdateTime & "'"  '更新日付
    xSql = xSql & ")"
    Call csPutLog("afTourokuFCKobetsu", "個別請求明細の登録：xSql=" & xSql, PROGRAM_ID, agLogFlg)
    
    afGetSqlTourokuFCKobetsu = xSql
    
End Function


Private Function afGetSqlTourokuFCKobetsu_Tax(vstrFcOwnerKigyoCd As String _
                                            , vlngSeikyuNo As Long _
                                            , vstrDate As String _
                                            , vstrKigyoCd As Currency _
                                            , vstrTenpoCd As String _
                                            , vcurKingaku As Currency _
                                            , vcurTax As Currency _
                                            , vcurOldRate_Kingaku As Currency _
                                            , vcurOldRate_Tax As Currency _
                                            , vcurStandard_Kingaku As Currency _
                                            , vcurStandard_Tax As Currency _
                                            , vcurReduced_Kingaku As Currency _
                                            , vcurReduced_Tax As Currency _
                                            , vintTaxRateKubun As Integer _
                                            , vintOldRateFlag As Integer) As String
'************************************************************************
'*  関数名      ：Private Function afGetSqlTourokuFCKobetsu_Tax() AS String
'*  機能概要    ：消費税登録用のSQLの取得
'*  引数        ：vstrFcOwnerKigyoCd    : 請求先企業CD（FCジー）
'*              ：vlngSeikyuNo          : 請求書番号
'*              ：vstrDate              : 日付
'*              ：vstrKigyoCd           : 対象店舗企業CD
'*              ：vstrTenpoCd           : 店舗CD
'*              ：vcurKingaku           : 請求金額
'*              ：vcurTax               : 消費税
'*              ：vcurOldRate_Kingaku   : 旧税率対象金額
'*              ：vcurOldRate_Tax       : 旧税率消費税
'*              ：vcurStandard_Kingaku  : 標準税率対象金額
'*              ：vcurStandard_Tax      : 標準税率消費税
'*              ：vcurReduced_Kingaku   : 軽減税率対象金額
'*              ：vcurReduced_Tax       : 軽減税率消費税
'*              ：vintTaxRateKubun      : 税率区分
'*              ：vintOldRateFlag       : 旧税率フラグ
'*  戻り値      ：SQL
'*  備考        ：
'*  更新履歴    ：Rev 19.9.24 No.18_015 軽減税率対応(s-57)・結合障害対応 新規作成 by 吉村
'************************************************************************
Dim xTenpoCd
Dim xSql
    If vstrTenpoCd = 0 Then
        xTenpoCd = 99999
    Else
        xTenpoCd = vstrTenpoCd
    End If
    
    xSql = ""
    xSql = xSql & "INSERT INTO [O_FC請求書明細]"
    xSql = xSql & "([企業CD]"
    xSql = xSql & ",[FCｵｰﾅｰ企業CD]"
    xSql = xSql & ",[請求書番号]"
    xSql = xSql & ",[行番号]"
    xSql = xSql & ",[日付]"
    xSql = xSql & ",[対象店舗企業CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[仕入先CD]"
    xSql = xSql & ",[合計区分]"
    xSql = xSql & ",[請求区分]"
    xSql = xSql & ",[請求項目]"
    xSql = xSql & ",[請求金額]"
    xSql = xSql & ",[消費税]"
    xSql = xSql & ",[旧税率対象金額]"
    xSql = xSql & ",[旧税率消費税]"
    xSql = xSql & ",[標準税率対象金額]"
    xSql = xSql & ",[標準税率消費税]"
    xSql = xSql & ",[軽減税率対象金額]"
    xSql = xSql & ",[軽減税率消費税]"
    xSql = xSql & ",[非課税対象金額]"
    xSql = xSql & ",[明細区分]"
    xSql = xSql & ",[税率区分]"
    xSql = xSql & ",[旧税率ﾌﾗｸﾞ]"
    xSql = xSql & ",[ﾕｰｻﾞID]"
    xSql = xSql & ",[更新日付]"
    xSql = xSql & ")"
    xSql = xSql & " VALUES "
    xSql = xSql & "(" & agstrZerKigyoCd         '<企業CD, numeric(8,0),>
    xSql = xSql & "," & vstrFcOwnerKigyoCd      '<FCｵｰﾅｰ企業CD, numeric(8,0),>
    xSql = xSql & "," & vlngSeikyuNo            '<請求書番号, numeric(6,0),>
    xSql = xSql & "," & agintGyoNo              '<行番号, numeric(5,0),>
    xSql = xSql & ",'" & vstrDate & "'"         '<日付, varchar(10),>
    xSql = xSql & "," & vstrKigyoCd             '<対象店舗企業CD, numeric(8,0),>
    xSql = xSql & "," & xTenpoCd                '<店舗CD, numeric(5,0),>
    xSql = xSql & "," & 0                       '<仕入先CD, numeric(8,0),>  （個別請求明細は0固定）
    xSql = xSql & "," & 1                       '<合計区分, numeric(1,0),>  （0:明細、1:合計）
    xSql = xSql & "," & 1                       '<請求区分, numeric(1,0),>  （0:仕入, 1:入力）
    xSql = xSql & ",'" & KOUMOKU_SHOHIZEI & "'" '<請求項目, varchar(50),>
    xSql = xSql & "," & vcurKingaku             '<請求金額, numeric(10,0),>
    xSql = xSql & "," & vcurTax                 '<消費税, numeric(10,0),>
    xSql = xSql & "," & vcurOldRate_Kingaku     '<旧税率対象金額, numeric(10,0),>
    xSql = xSql & "," & vcurOldRate_Tax         '<旧税率消費税, numeric(10,0),>
    xSql = xSql & "," & vcurStandard_Kingaku    '<標準税率対象金額, numeric(10,0),>
    xSql = xSql & "," & vcurStandard_Tax        '<標準税率消費税, numeric(10,0),>
    xSql = xSql & "," & vcurReduced_Kingaku     '<軽減税率対象金額, numeric(10,0),>
    xSql = xSql & "," & vcurReduced_Tax         '<軽減税率消費税, numeric(10,0),>
    xSql = xSql & "," & 0                       '<非課税対象金額, numeric(10,0),>
    xSql = xSql & "," & 0                       '<明細区分, numeric(1,0),>  （0:通常, 1:値引, 2:調整）
    If vintTaxRateKubun < 0 Then
        xSql = xSql & ",NULL"                   '<税率区分, numeric(1,0),>
    Else
        xSql = xSql & "," & vintTaxRateKubun    '<税率区分, numeric(1,0),>
    End If
    If vintOldRateFlag = 1 Then
        xSql = xSql & ",1"                      '<旧税率ﾌﾗｸﾞ, numeric(1,0),>
    Else
        xSql = xSql & ",NULL"                   '<旧税率ﾌﾗｸﾞ, numeric(1,0),>
    End If
    xSql = xSql & ",'" & agstrUserId & "'"      '<ﾕｰｻﾞID, varchar(8),>
    xSql = xSql & ",'" & agstrUpdateTime & "'"  '<更新日付, varchar(19),>
    xSql = xSql & ")"
    Call csPutLog("afTourokuFCKobetsu", "個別請求明細(消費税)の登録：xSql=" & xSql, PROGRAM_ID, agLogFlg)
    
    afGetSqlTourokuFCKobetsu_Tax = xSql
    
End Function

Private Function afTourokuShiireGokei(apstrZeeKigyoCd As String, aplngSeikyuNo As Long, apstrSeikyuYM As String, apFCKanriData() As String, apTenpoShiireData() As String) As Boolean
'************************************************************************
'*  関数名      ：Private Function afTourokuShiireGokei() AS Boolean
'*  版数        ：001
'*  機能概要    ：仕入買掛データ取得⇒消費税・合計をO_FC請求書明細へ登録
'*  引数        ：apstrZeeKigyoCd As String         : 請求先企業CD（FCジー）
'*              ：aplngSeikyuNo As Long             : 請求書番号
'*              ：apstrSeikyuYM As String           : 請求年月
'*              ：apFCKanriData() As String         : M_FC管理検索結果データ
'*              ：apTenpoShiireData() As String     : 店舗・仕入先検索結果データ
'*  戻り値      ：True : 成功  False : 失敗
'*  備考        ：
'*  更新履歴    ：2006/08/26 Rev 6.8.26 新規作成 by T.Yoshimura
'*              ：2008/07/23 Rev 8.7.23 内税食材が対象外となるバグ修正
'*                                      仕入ﾃﾞｰﾀがない場合にｴﾗｰとなるﾊﾞｸﾞ修正 by 大庭
'*              :Rev 19.6.3 No.18_015 軽減税率対応(s-57) - ②受発注：入力機能 by 松尾み
'************************************************************************
Dim apintFcSimebi           As Integer  'FC請求締日
Dim apintFcShiireZeiTani    As Integer  'FC仕入消費税単位
Dim apintFcSeikyuZeiTani    As Integer  'FC請求消費税単位
Dim apstrHiduke     As String           '日付
Dim apstrTenpoCd    As String           '店舗CD
Dim apstrShiireCd   As String           '仕入先CD
Dim xlngGokei       As Currency         '請求金額
Dim aplngShohizei   As Currency         '消費税
Dim xlngKingakuOld  As Currency         '旧税率対象金額
Dim xlngShohizeiOld As Currency         '旧税率消費税
Dim xlngKingakuStandard  As Currency    '標準税率対象金額
Dim xlngShohizeiStandard As Currency    '標準税率消費税
Dim xlngKingakuReduced  As Currency     '軽減税率対象金額
Dim xlngShohizeiReduced As Currency     '軽減税率消費税
Dim xlngKingakuNotZei  As Currency      '非課税対象金額
Dim xIdxTenpoShiire As Integer          'INDEX
Dim xFlgFirst       As Boolean          '一時値
Dim xShime          As Integer          '仕入締日
Dim xDate           As String           '一時値
Dim xFlg            As Integer          '一時値
Dim xStartDay       As String           '一時値
Dim xEndDay         As String           '一時値
Dim xShiireData()   As String           '仕入買掛データ
Dim xShohizeiData() As String           '一時消費税レコードデータ
Dim xIdx            As Integer          '一時INDEX
Dim pWhereCnd       As String           '一時文字列
Dim xShiireFlg      As Boolean
Dim xTaxRate        As Currency         '消費税率
Dim xIncludeTaxFlg        As Boolean    '内税対応ﾌﾗｸﾞ
Dim xShiireDate     As String           '精算仕入日
    
    afTourokuShiireGokei = False
    
    apintFcSimebi = CInt(apFCKanriData(0, 0))               'FC請求締日
    apintFcShiireZeiTani = CInt(apFCKanriData(3, 0))        'FC仕入消費税単位
    apintFcSeikyuZeiTani = CInt(apFCKanriData(4, 0))        'FC請求消費税単位
    
    aglngShiireKei = 0
    aglngShiireZei = 0
    
    xShiireFlg = False
    
    If apintFcShiireZeiTani <= 4 Then
        xShiireDate = "S_仕入伝票HF.精算仕入日"
    Else
        xShiireDate = "'" & apstrSeikyuYM & "/99'"
    End If
    
    'SQL文
    If apintFcShiireZeiTani = 0 Then  '伝票
        dbSQL = "SELECT S_仕入伝票HF.企業CD,S_仕入伝票HF.店舗CD,S_仕入伝票HF.仕入先CD,S_仕入伝票HF.精算仕入日"
        If apstrSeikyuYM >= Left(agstrDateReducedZeiNew, 7) Then
            '軽減税率開始後
            dbSQL = dbSQL & ",CASE WHEN 伝票区分 = 1 THEN -1 ELSE 1 END * (ISNULL(店舗伝票合計金額,0)       - ISNULL(店舗伝票内税消費税金額,0)) AS 請求金額"
            dbSQL = dbSQL & ",CASE WHEN 伝票区分 = 1 THEN -1 ELSE 1 END * (ISNULL(店舗伝票外税消費税金額,0) + ISNULL(店舗伝票内税消費税金額,0)) AS 消費税"
            dbSQL = dbSQL & ",CASE WHEN 伝票区分 = 1 THEN -1 ELSE 1 END * CASE WHEN 旧税率ﾌﾗｸﾞ <> 1 THEN 0 ELSE (ISNULL(店舗伝票合計金額,0)-ISNULL(店舗伝票内税消費税金額,0)-ISNULL(店舗伝票非課税対象金額,0)) END AS 旧税率対象金額"
            dbSQL = dbSQL & ",CASE WHEN 伝票区分 = 1 THEN -1 ELSE 1 END * CASE WHEN 旧税率ﾌﾗｸﾞ  = 1 THEN 0 ELSE (ISNULL(店舗伝票外税対象金額_標準税率対象,0)+ISNULL(店舗伝票内税対象金額_標準税率対象,0)-ISNULL(店舗伝票内税消費税金額_標準税率対象,0)) END AS 標準税率対象金額"
            dbSQL = dbSQL & ",CASE WHEN 伝票区分 = 1 THEN -1 ELSE 1 END * CASE WHEN 旧税率ﾌﾗｸﾞ  = 1 THEN 0 ELSE (ISNULL(店舗伝票外税対象金額_軽減税率対象,0)+ISNULL(店舗伝票内税対象金額_軽減税率対象,0)-ISNULL(店舗伝票内税消費税金額_軽減税率対象,0)) END AS 軽減税率対象金額"
            dbSQL = dbSQL & ",CASE WHEN 伝票区分 = 1 THEN -1 ELSE 1 END * ISNULL(S_仕入伝票ｻﾌﾞHF.店舗伝票非課税対象金額, 0) AS 非課税対象金額 "
        Else
            '軽減税率開始前
            dbSQL = dbSQL & ",CASE 伝票区分 WHEN 0 THEN 店舗伝票合計金額 ELSE -1 * 店舗伝票合計金額 END"
            dbSQL = dbSQL & ",CASE 伝票区分 WHEN 0 THEN 店舗伝票外税対象金額 ELSE -1 * 店舗伝票外税対象金額 END"
            dbSQL = dbSQL & ",0 AS 旧税率対象金額"
            dbSQL = dbSQL & ",0 AS 標準税率対象金額"
            dbSQL = dbSQL & ",0 AS 軽減税率対象金額"
            dbSQL = dbSQL & ",0 AS 非課税対象金額"
        End If
    Else
        Select Case apintFcShiireZeiTani
        Case 1  '店舗/仕入先/日
            dbSQL = "SELECT S_仕入伝票HF.企業CD,S_仕入伝票HF.店舗CD,S_仕入伝票HF.仕入先CD,S_仕入伝票HF.精算仕入日"
        Case 2  '店舗/日
            dbSQL = "SELECT S_仕入伝票HF.企業CD,S_仕入伝票HF.店舗CD,0 AS 仕入先CD,S_仕入伝票HF.精算仕入日"
        Case 3  '仕入先/日
            dbSQL = "SELECT 0 as 企業CD,0 AS 店舗CD,S_仕入伝票HF.仕入先CD,S_仕入伝票HF.精算仕入日"
        Case 4  '日
            dbSQL = "SELECT 0 as 企業CD,0 AS 店舗CD,0 AS 仕入先CD,S_仕入伝票HF.精算仕入日"
        Case 5  '店舗/仕入先/月
            dbSQL = "SELECT S_仕入伝票HF.企業CD,S_仕入伝票HF.店舗CD,S_仕入伝票HF.仕入先CD,'" & apstrSeikyuYM & "/99' AS 精算仕入日"
        Case 6  '店舗/月
            dbSQL = "SELECT S_仕入伝票HF.企業CD,S_仕入伝票HF.店舗CD,0 AS 仕入先CD,'" & apstrSeikyuYM & "/99' AS 精算仕入日"
        Case 7  '仕入先/月
            dbSQL = "SELECT 0 as 企業CD,0 AS 店舗CD,S_仕入伝票HF.仕入先CD,'" & apstrSeikyuYM & "/99' AS 精算仕入日"
        Case 8  '月
            dbSQL = "SELECT 0 as 企業CD,0 AS 店舗CD,0 AS 仕入先CD,'" & apstrSeikyuYM & "/99' AS 精算仕入日"
        End Select
        If apstrSeikyuYM >= Left(agstrDateReducedZeiNew, 7) Then
            '軽減税率開始後
            dbSQL = dbSQL & ",SUM(CASE WHEN 伝票区分 = 1 THEN -1 ELSE 1 END * (ISNULL(店舗伝票合計金額,0)       - ISNULL(店舗伝票内税消費税金額,0))) AS 請求金額"
            dbSQL = dbSQL & ",SUM(CASE WHEN 伝票区分 = 1 THEN -1 ELSE 1 END * (ISNULL(店舗伝票外税消費税金額,0) + ISNULL(店舗伝票内税消費税金額,0))) AS 消費税"
            dbSQL = dbSQL & ",SUM(CASE WHEN 伝票区分 = 1 THEN -1 ELSE 1 END * CASE WHEN 旧税率ﾌﾗｸﾞ <> 1 THEN 0 ELSE (ISNULL(店舗伝票合計金額,0)-ISNULL(店舗伝票内税消費税金額,0)-ISNULL(店舗伝票非課税対象金額,0))  END) AS 旧税率対象金額"
            dbSQL = dbSQL & ",SUM(CASE WHEN 伝票区分 = 1 THEN -1 ELSE 1 END * CASE WHEN 旧税率ﾌﾗｸﾞ  = 1 THEN 0 ELSE (ISNULL(店舗伝票外税対象金額_標準税率対象,0)+ISNULL(店舗伝票内税対象金額_標準税率対象,0)-ISNULL(店舗伝票内税消費税金額_標準税率対象,0)) END) AS 標準税率対象金額"
            dbSQL = dbSQL & ",SUM(CASE WHEN 伝票区分 = 1 THEN -1 ELSE 1 END * CASE WHEN 旧税率ﾌﾗｸﾞ  = 1 THEN 0 ELSE (ISNULL(店舗伝票外税対象金額_軽減税率対象,0)+ISNULL(店舗伝票内税対象金額_軽減税率対象,0)-ISNULL(店舗伝票内税消費税金額_軽減税率対象,0)) END) AS 軽減税率対象金額"
            dbSQL = dbSQL & ",SUM(CASE WHEN 伝票区分 = 1 THEN -1 ELSE 1 END * ISNULL(S_仕入伝票ｻﾌﾞHF.店舗伝票非課税対象金額,0)) AS 非課税対象金額 "
        Else
            '軽減税率開始前
            dbSQL = dbSQL & ",SUM(CASE 伝票区分 WHEN 0 THEN 店舗伝票合計金額 ELSE -1 * 店舗伝票合計金額 END)"
            dbSQL = dbSQL & ",SUM(CASE 伝票区分 WHEN 0 THEN 店舗伝票外税対象金額 ELSE -1 * 店舗伝票外税対象金額 END)"
            dbSQL = dbSQL & ",0 AS 旧税率対象金額"
            dbSQL = dbSQL & ",0 AS 標準税率対象金額"
            dbSQL = dbSQL & ",0 AS 軽減税率対象金額"
            dbSQL = dbSQL & ",0 AS 非課税対象金額"
        End If
    End If
    dbSQL = dbSQL & " FROM S_仕入伝票HF"
    dbSQL = dbSQL & " LEFT JOIN S_仕入伝票ｻﾌﾞHF"
    dbSQL = dbSQL & "   ON S_仕入伝票HF.企業CD = S_仕入伝票ｻﾌﾞHF.企業CD"
    dbSQL = dbSQL & "  AND S_仕入伝票HF.企業伝票番号 = S_仕入伝票ｻﾌﾞHF.企業伝票番号"
    dbSQL = dbSQL & " LEFT JOIN M_企業仕入先"
    dbSQL = dbSQL & "   ON S_仕入伝票HF.企業CD = M_企業仕入先.企業CD"
    dbSQL = dbSQL & "  AND S_仕入伝票HF.仕入先CD = M_企業仕入先.仕入先CD"
    dbSQL = dbSQL & " WHERE S_仕入伝票HF.伝票区分<>2 AND S_仕入伝票HF.支払区分=0"
    xFlgFirst = True
    dbSQL = dbSQL & " AND ("
    For xIdxTenpoShiire = 0 To UBound(apTenpoShiireData, 2)
        If (apTenpoShiireData(3, xIdxTenpoShiire) <> "") And (apTenpoShiireData(6, xIdxTenpoShiire) = "1") Then

            xShime = apTenpoShiireData(3, xIdxTenpoShiire)
            xDate = Format(DateAdd("m", -1, apstrSeikyuYM), "yyyy/mm")
            If xShime = 99 Then
                If apintFcSimebi = 99 Then
                    xDate = apstrSeikyuYM
                End If
            Else
                If xShime <= apintFcSimebi Then
                    xFlg = 0
                Else
                    xFlg = 1
                End If
            End If
            Call csGetGetudoDate(xDate, xShime, xFlg, xStartDay, xEndDay)
            If xFlgFirst Then
                xFlgFirst = False
            Else
                dbSQL = dbSQL & " OR "
            End If
            dbSQL = dbSQL & "(S_仕入伝票HF.企業CD=" & apTenpoShiireData(0, xIdxTenpoShiire)
            dbSQL = dbSQL & " AND 店舗CD=" & apTenpoShiireData(1, xIdxTenpoShiire)
            dbSQL = dbSQL & " AND S_仕入伝票HF.仕入先CD=" & apTenpoShiireData(2, xIdxTenpoShiire)
            dbSQL = dbSQL & " AND 精算仕入日 BETWEEN '" & xStartDay & "' AND '" & xEndDay & "')"
            
            xShiireFlg = True
        End If
    Next
    dbSQL = dbSQL & ")"
    Select Case apintFcShiireZeiTani
    Case 0  '伝票
        dbSQL = dbSQL & " ORDER BY S_仕入伝票HF.企業CD,S_仕入伝票HF.店舗CD,S_仕入伝票HF.仕入先CD,S_仕入伝票HF.精算仕入日,S_仕入伝票HF.企業伝票番号"
    Case 1  '店舗/仕入先/日
        dbSQL = dbSQL & " GROUP BY S_仕入伝票HF.企業CD,S_仕入伝票HF.店舗CD,S_仕入伝票HF.仕入先CD,S_仕入伝票HF.精算仕入日, M_企業仕入先.締日"
        dbSQL = dbSQL & " ORDER BY S_仕入伝票HF.企業CD,S_仕入伝票HF.店舗CD,S_仕入伝票HF.仕入先CD,S_仕入伝票HF.精算仕入日"
    Case 2  '店舗/日
        dbSQL = dbSQL & " GROUP BY S_仕入伝票HF.企業CD,S_仕入伝票HF.店舗CD,S_仕入伝票HF.精算仕入日, M_企業仕入先.締日"
        dbSQL = dbSQL & " ORDER BY S_仕入伝票HF.企業CD,S_仕入伝票HF.店舗CD,S_仕入伝票HF.精算仕入日"
    Case 3  '仕入先/日
        dbSQL = dbSQL & " GROUP BY S_仕入伝票HF.仕入先CD,S_仕入伝票HF.精算仕入日, M_企業仕入先.締日"
        dbSQL = dbSQL & " ORDER BY S_仕入伝票HF.仕入先CD,S_仕入伝票HF.精算仕入日"
    Case 4  '日
        dbSQL = dbSQL & " GROUP BY S_仕入伝票HF.精算仕入日, M_企業仕入先.締日"
        dbSQL = dbSQL & " ORDER BY S_仕入伝票HF.精算仕入日"
    Case 5  '店舗/仕入先/月
        dbSQL = dbSQL & " GROUP BY S_仕入伝票HF.企業CD,S_仕入伝票HF.店舗CD,S_仕入伝票HF.仕入先CD,M_企業仕入先.締日"
        dbSQL = dbSQL & " ORDER BY S_仕入伝票HF.企業CD,S_仕入伝票HF.店舗CD,S_仕入伝票HF.仕入先CD"
    Case 6  '店舗/月
        dbSQL = dbSQL & " GROUP BY S_仕入伝票HF.企業CD,S_仕入伝票HF.店舗CD, M_企業仕入先.締日"
        dbSQL = dbSQL & " ORDER BY S_仕入伝票HF.企業CD,S_仕入伝票HF.店舗CD"
    Case 7  '仕入先/月
        dbSQL = dbSQL & " GROUP BY S_仕入伝票HF.仕入先CD, M_企業仕入先.締日"
        dbSQL = dbSQL & " ORDER BY S_仕入伝票HF.仕入先CD"
    Case 8  '月
        '単一レコード
        dbSQL = dbSQL & " GROUP BY M_企業仕入先.締日"
    End Select
    
    If xShiireFlg = True Then
    
        Select Case cDaoSel2Mem(dbSQL, xShiireData())
        Case SQL_SUCCESS    '【データあり】
        Case SQL_DATA_NONE  '【データなし】
            afTourokuShiireGokei = True
            Exit Function
        Case SQL_NG         '【エラー】
            Call csPutLog("afTourokuShiireGokei", "S_仕入伝票HFデータ取得エラー 【SQL】" & dbSQL, ERR_PROGRAM_ID)
            Exit Function
        End Select
        If Not (IsNumeric(xShiireData(5, xIdx))) Then
            '【データなし】
            afTourokuShiireGokei = True
            Exit Function
        End If
    Else
        '仕入先登録なし
        afTourokuShiireGokei = True
        Exit Function
    End If
    

    For xIdx = 0 To UBound(xShiireData, 2)
        apstrTenpoCd = xShiireData(1, xIdx)
        If apstrTenpoCd = 0 Then
            apstrTenpoCd = 99999
        End If
        apstrShiireCd = xShiireData(2, xIdx)
        apstrHiduke = xShiireData(3, xIdx)
        xlngGokei = CCur(xShiireData(4, xIdx))
        
        xlngKingakuOld = CCur(xShiireData(6, xIdx))
        xlngKingakuStandard = CCur(xShiireData(7, xIdx))
        xlngKingakuReduced = CCur(xShiireData(8, xIdx))
        xlngKingakuNotZei = CCur(xShiireData(9, xIdx))
        
        Call asGetGokeiShohizei(xlngGokei, 0, 0, 0) '請求金額
        
        Call asGetGokeiShohizei(xlngKingakuOld, xlngShohizeiOld, 0.08, 1) '旧税率消費税
        If apstrHiduke < agstrDateZeiNew Then
            xTaxRate = agsngZeiritsuOld
        Else
            xTaxRate = agsngZeiritsuNew
        End If
        Call asGetGokeiShohizei(xlngKingakuStandard, xlngShohizeiStandard, xTaxRate, 1) '標準税率消費税
        If apstrHiduke < agstrDateZeiNew Then
            xTaxRate = agsngReducedZeiritsuOld
        Else
            xTaxRate = agsngReducedZeiritsuNew
        End If
        Call asGetGokeiShohizei(xlngKingakuReduced, xlngShohizeiReduced, xTaxRate, 1) '軽減税率消費税
        Call asGetGokeiShohizei(xlngKingakuNotZei, 0, 0, 0) '非課税金額
        
        If apstrSeikyuYM >= Left(agstrDateReducedZeiNew, 7) Then
            '軽減税率開始後
            aplngShohizei = xlngShohizeiOld + xlngShohizeiStandard + xlngShohizeiReduced '消費税
        Else
            '軽減税率開始前
            xTaxRate = agsngZeiritsuOld
            Call asGetGokeiShohizei(CCur(xShiireData(5, xIdx)), aplngShohizei, xTaxRate, 1) '消費税
        End If
        
        '金額計、消費税計の積み上げ
        aglngShiireKei = aglngShiireKei + xlngGokei
        aglngShiireZei = aglngShiireZei + aplngShohizei
        aglngKingakukei = aglngKingakukei + xlngGokei
        aglngShohizeikei = aglngShohizeikei + aplngShohizei
        aglngOldKei = aglngOldKei + xlngKingakuOld              '旧税率対象
        aglngOldZei = aglngOldZei + xlngShohizeiOld
        aglng10PerKei = aglng10PerKei + xlngKingakuStandard     '10%対象
        aglng10PerZei = aglng10PerZei + xlngShohizeiStandard
        aglng8PerKei = aglng8PerKei + xlngKingakuReduced        '8%対象
        aglng8PerZei = aglng8PerZei + xlngShohizeiReduced
        aglngNotZeiKei = aglngNotZeiKei + xlngKingakuNotZei     '非課税金額
        
        'SQL文作成
        dbSQL = "INSERT INTO O_FC請求書明細"
        dbSQL = dbSQL & "("
        dbSQL = dbSQL & " 企業CD"
        dbSQL = dbSQL & " ,FCｵｰﾅｰ企業CD"
        dbSQL = dbSQL & " ,請求書番号"
        dbSQL = dbSQL & " ,行番号"
        dbSQL = dbSQL & " ,日付"
        dbSQL = dbSQL & " ,対象店舗企業CD"
        dbSQL = dbSQL & " ,店舗CD"
        dbSQL = dbSQL & " ,仕入先CD"
        dbSQL = dbSQL & " ,合計区分"
        dbSQL = dbSQL & " ,請求区分"
        dbSQL = dbSQL & " ,請求項目"
        dbSQL = dbSQL & " ,請求金額"
        dbSQL = dbSQL & " ,消費税"
        dbSQL = dbSQL & " ,旧税率対象金額"
        dbSQL = dbSQL & " ,旧税率消費税"
        dbSQL = dbSQL & " ,標準税率対象金額"
        dbSQL = dbSQL & " ,標準税率消費税"
        dbSQL = dbSQL & " ,軽減税率対象金額"
        dbSQL = dbSQL & " ,軽減税率消費税"
        dbSQL = dbSQL & " ,非課税対象金額"
        dbSQL = dbSQL & " ,明細区分"
        dbSQL = dbSQL & " ,ﾕｰｻﾞID"
        dbSQL = dbSQL & " ,更新日付"
        dbSQL = dbSQL & ")"
        dbSQL = dbSQL & "VALUES "
        dbSQL = dbSQL & "(" & agstrZerKigyoCd           '企業CD
        dbSQL = dbSQL & "," & apstrZeeKigyoCd           'FCｵｰﾅｰ企業CD
        dbSQL = dbSQL & "," & aplngSeikyuNo             '請求書番号
        dbSQL = dbSQL & "," & agintGyoNo                '行番号
        dbSQL = dbSQL & ",'" & apstrHiduke & "'"        '日付
        dbSQL = dbSQL & "," & xShiireData(0, xIdx)      '対象店舗企業CD
        dbSQL = dbSQL & "," & apstrTenpoCd              '店舗CD
        dbSQL = dbSQL & "," & apstrShiireCd             '仕入先CD
        dbSQL = dbSQL & ",1"                            '合計区分（1:合計）
        dbSQL = dbSQL & ",0"                            '請求区分（0:仕入）
        dbSQL = dbSQL & ",'" & KOUMOKU_SHIIREZEI & "'"  '請求項目
        dbSQL = dbSQL & "," & CCur(xlngGokei)           '請求金額
        dbSQL = dbSQL & "," & CCur(aplngShohizei)       '消費税
        dbSQL = dbSQL & "," & CCur(xlngKingakuOld)      '旧税率対象金額
        dbSQL = dbSQL & "," & CCur(xlngShohizeiOld)     '旧税率消費税
        dbSQL = dbSQL & "," & CCur(xlngKingakuStandard) '標準税率対象金額
        dbSQL = dbSQL & "," & CCur(xlngShohizeiStandard) '標準税率消費税
        dbSQL = dbSQL & "," & CCur(xlngKingakuReduced)  '軽減税率対象金額
        dbSQL = dbSQL & "," & CCur(xlngShohizeiReduced) '軽減税率消費税
        dbSQL = dbSQL & "," & CCur(xlngKingakuNotZei)   '非課税対象金額
        dbSQL = dbSQL & ",0"                            '明細区分（0:通常）
        dbSQL = dbSQL & ",'" & agstrUserId & "'"        'ﾕｰｻﾞID
        dbSQL = dbSQL & ",'" & agstrUpdateTime & "'"    '更新日付
        dbSQL = dbSQL & ")"
        Call csPutLog("afTourokuShiireGokei", "仕入買掛消費税の登録：dbSQL=" & dbSQL, PROGRAM_ID, agLogFlg)
        'SQL実行
        If Not (cAdoExecSql(dbSQL, False)) Then Exit Function
        agintGyoNo = agintGyoNo + 1
    Next
    
    afTourokuShiireGokei = True
    
End Function


Private Function afTourokuSaishukei(apstrZeeKigyoCd As String, aplngSeikyuNo As Long, apstrSeikyuYM As String, apFCKanriData() As String) As Boolean
'************************************************************************
'*  関数名      ：Private Function afTourokuSaishukei() AS Boolean
'*  版数        ：001
'*  機能概要    ：最終合計情報ををO_FC請求書明細へ登録
'*  引数        ：apstrZeeKigyoCd As String         : 請求先企業CD（FCジー）
'*              ：aplngSeikyuNo As Long             : 請求書番号
'*              ：apstrSeikyuYM As String           : 請求年月
'*              ：apFCKanriData() As String         : M_FC管理検索結果データ
'*  戻り値      ：True : 成功  False : 失敗
'*  備考        ：
'*  更新履歴    ：2006/08/26 Rev 6.8.26 新規作成 by T.Yoshimura
'*  更新履歴    ：2008/07/23 Rev 8.7.23 ロイヤリティ対応追加 by Oba
'*  更新履歴    ：2008/09/12 Rev 8.9.12 ロイヤリティ消費税対応 by Oba
'*              : Rev 19.6.3 No.18_015 軽減税率対応(s-57) - ②受発注：入力機能 by 松尾み
'************************************************************************
    Dim apintFcSeikyuZeiTani    As Integer  'FC請求消費税単位
    Dim apstrHiduke     As String   '日付
    Dim apstrTenpoCd    As String   '店舗CD
    Dim apstrShiireCd   As String   '仕入先CD
    Dim xTemp() As String
    Dim xDateFr As String
    Dim xDateTo As String
    Dim xUriage As Currency
    Dim xRoyalty As Currency
    Dim xRoyaltyZei As Currency
    Dim xIdx As Integer
    Dim xOldKigyoCd As Long
    Dim xOldTenpoCd As Long
    Dim xWhere As String
    Dim xTenpo As String
    Dim xTaisyoYm As String
    
    afTourokuSaishukei = False
    
    apintFcSeikyuZeiTani = CInt(apFCKanriData(4, 0))
    
    apstrHiduke = apstrSeikyuYM & "/99"
    apstrTenpoCd = 99999
    apstrShiireCd = 0
    
    '@@@@@@@@@@@@@@@@@@@@@@@@@@ 仕入額合計
    'SQL文作成
    dbSQL = "INSERT INTO O_FC請求書明細"
    dbSQL = dbSQL & "("
    dbSQL = dbSQL & " 企業CD"
    dbSQL = dbSQL & " ,FCｵｰﾅｰ企業CD"
    dbSQL = dbSQL & " ,請求書番号"
    dbSQL = dbSQL & " ,行番号"
    dbSQL = dbSQL & " ,日付"
    dbSQL = dbSQL & " ,対象店舗企業CD"
    dbSQL = dbSQL & " ,店舗CD"
    dbSQL = dbSQL & " ,仕入先CD"
    dbSQL = dbSQL & " ,合計区分"
    dbSQL = dbSQL & " ,請求区分"
    dbSQL = dbSQL & " ,請求項目"
    dbSQL = dbSQL & " ,請求金額"
    dbSQL = dbSQL & " ,消費税"
    dbSQL = dbSQL & " ,明細区分"
    dbSQL = dbSQL & " ,ﾕｰｻﾞID"
    dbSQL = dbSQL & " ,更新日付"
    dbSQL = dbSQL & ")"
    dbSQL = dbSQL & "VALUES "
    dbSQL = dbSQL & "(" & agstrZerKigyoCd       '企業CD
    dbSQL = dbSQL & "," & apstrZeeKigyoCd       'FCｵｰﾅｰ企業CD
    dbSQL = dbSQL & "," & aplngSeikyuNo         '請求書番号
    dbSQL = dbSQL & "," & agintGyoNo            '行番号
    dbSQL = dbSQL & ",'" & apstrHiduke & "'"    '日付
    dbSQL = dbSQL & ",0"                        '対象店舗企業CD
    dbSQL = dbSQL & "," & apstrTenpoCd          '店舗CD
    dbSQL = dbSQL & "," & apstrShiireCd         '仕入先CD
    dbSQL = dbSQL & ",1"                        '合計区分（1:合計）
    dbSQL = dbSQL & ",1"                        '請求区分（1:入力）
    dbSQL = dbSQL & ",'" & KOUMOKU_SHIIREKEI & "'"  '請求項目
    dbSQL = dbSQL & "," & aglngShiireKei        '請求金額
    dbSQL = dbSQL & "," & aglngShiireZei        '消費税
    dbSQL = dbSQL & ",0"                        '明細区分（0:通常）
    dbSQL = dbSQL & ",'" & agstrUserId & "'"    'ﾕｰｻﾞID
    dbSQL = dbSQL & ",'" & agstrUpdateTime & "'"
    dbSQL = dbSQL & ")"
    Call csPutLog("afTourokuSaishukei", "仕入額合計の登録：dbSQL=" & dbSQL, PROGRAM_ID, agLogFlg)
    'SQL実行
    If Not (cAdoExecSql(dbSQL, False)) Then Exit Function
    agintGyoNo = agintGyoNo + 1
    
    '@@@@@@@@@@@@@@@@@@@@@@@@@@ ロイヤリティ計算
    
    'ﾛｲﾔﾘﾃｨ掛率が設定されている場合のみ対象
    If agintRoyalRitsu > 0 Then

        '対象店舗抽出
        dbSQL = "SELECT 企業CD,店舗CD,店舗名称 FROM M_店舗"
        dbSQL = dbSQL & "  WHERE 企業CD=" & agstrZerKigyoCd & " AND FCｵｰﾅｰ企業CD = " & apstrZeeKigyoCd
        dbSQL = dbSQL & "  UNION"
        dbSQL = dbSQL & "  SELECT 企業CD,店舗CD,店舗名称 FROM M_店舗"
        dbSQL = dbSQL & "  WHERE FCｻﾞｰ企業CD=" & agstrZerKigyoCd & " AND 企業CD = " & apstrZeeKigyoCd
        
        Select Case cDaoSel2Mem(dbSQL, xTemp())
        
        Case SQL_DATA_NONE
            Exit Function
        Case SQL_NG
            Exit Function
        Case SQL_SUCCESS
        End Select
        
        '対象期間取得
        xTaisyoYm = Format(DateAdd("m", -1 * agintRoyalGatsudo, apstrSeikyuYM & "/01"), "yyyy/MM")
        Call csGetGetudoDate(xTaisyoYm, CInt(apFCKanriData(0, 0)), 1, xDateFr, xDateTo)
        
        '売上ﾃﾞｰﾀ取得
        dbSQL = "select "
        If agintRoyalUriage = 0 Then  'ﾛｲﾔﾘﾃｨ対象売上(0:総売上 1:純売上)
            dbSQL = dbSQL & "isnull(sum(総売上),0) "
        Else
            dbSQL = dbSQL & "isnull(sum(純売上),0) "
        End If
        dbSQL = dbSQL & "From A_日別売上F "
        dbSQL = dbSQL & "where right('0000000'+ convert(varchar,企業CD),8) + right('000'+ convert(varchar,店舗CD),4) in ("
        dbSQL = dbSQL & "  select right('0000000'+ convert(varchar,企業CD),8) + right('000'+ convert(varchar,店舗CD),4) FROM M_店舗"
        dbSQL = dbSQL & "  WHERE 企業CD=" & agstrZerKigyoCd & " AND FCｵｰﾅｰ企業CD = " & apstrZeeKigyoCd
        dbSQL = dbSQL & "  UNION"
        dbSQL = dbSQL & "  select right('0000000'+ convert(varchar,企業CD),8) + right('000'+ convert(varchar,店舗CD),4) FROM M_店舗"
        dbSQL = dbSQL & "  WHERE FCｻﾞｰ企業CD=" & agstrZerKigyoCd & " AND 企業CD = " & apstrZeeKigyoCd
        dbSQL = dbSQL & " )"
        dbSQL = dbSQL & "and 売上日 between '" & xDateFr & "' and '" & xDateTo & "'"
         
        Select Case cDaoSel2Mem(dbSQL, xTemp())
        
        Case SQL_DATA_NONE    '売上データ無→ﾛｲﾔﾘﾃｨ対象外
            
        Case SQL_NG
            Exit Function
            
        Case SQL_SUCCESS
            xUriage = CCur(xTemp(0, 0))
            
            If xUriage > 0 Then  '売上データ有
                xRoyalty = xUriage * agintRoyalRitsu / 100
                           
                Select Case agintRoyalHasuuKbn
                Case 0  '切捨て
                    xRoyalty = RoundDown(xRoyalty, (1 - agintRoyalHasuuKeta))
                Case 1  '四捨五入
                    xRoyalty = Round2(xRoyalty, (1 - agintRoyalHasuuKeta))
                Case 2  '切上げ
                    xRoyalty = RoundUp(xRoyalty, (1 - agintRoyalHasuuKeta))
                End Select
                
                '下限を考慮
                If xRoyalty < agintRoyalKagen Then
                    xRoyalty = agintRoyalKagen
                End If
                
                '上限を考慮
                If agintRoyalJogen <> 0 And xRoyalty > agintRoyalJogen Then
                    xRoyalty = agintRoyalJogen
                End If
                
                '消費税計算  --add 20080912 byOba
                Call csGetGetudoDate(apstrSeikyuYM, CInt(apFCKanriData(0, 0)), 1, xDateFr, xDateTo)
                If xDateTo < agstrDateZeiNew Then
                    xRoyaltyZei = xRoyalty * agsngZeiritsuOld
                Else
                    xRoyaltyZei = xRoyalty * agsngZeiritsuNew
                End If
                
                Select Case agintFcZeiHasuuKbn
                Case 0  '切捨て
                    xRoyaltyZei = RoundDown(xRoyaltyZei, (1 - agintFcZeiHasuuKeta))
                Case 1  '四捨五入
                    xRoyaltyZei = Round2(xRoyaltyZei, (1 - agintFcZeiHasuuKeta))
                Case 2  '切上げ
                    xRoyaltyZei = RoundUp(xRoyaltyZei, (1 - agintFcZeiHasuuKeta))
                End Select
                
                If xDateTo < agstrDateReducedZeiNew Then
                    '旧税率対象合計に加算
                    aglngOldKei = aglngOldKei + xRoyalty
                    aglngOldZei = aglngOldZei + xRoyaltyZei
                Else
                    '10%対象合計に加算
                    aglng10PerKei = aglng10PerKei + xRoyalty
                    aglng10PerZei = aglng10PerZei + xRoyaltyZei
                End If
                
                dbSQL = "INSERT INTO O_FC請求書明細 "
                dbSQL = dbSQL & "("
                dbSQL = dbSQL & " 企業CD"
                dbSQL = dbSQL & " ,FCｵｰﾅｰ企業CD"
                dbSQL = dbSQL & " ,請求書番号"
                dbSQL = dbSQL & " ,行番号"
                dbSQL = dbSQL & " ,日付"
                dbSQL = dbSQL & " ,対象店舗企業CD"
                dbSQL = dbSQL & " ,店舗CD"
                dbSQL = dbSQL & " ,仕入先CD"
                dbSQL = dbSQL & " ,合計区分"
                dbSQL = dbSQL & " ,請求区分"
                dbSQL = dbSQL & " ,請求項目"
                dbSQL = dbSQL & " ,請求金額"
                dbSQL = dbSQL & " ,消費税"
                dbSQL = dbSQL & " ,明細区分"
                dbSQL = dbSQL & " ,旧税率ﾌﾗｸﾞ"
                dbSQL = dbSQL & " ,ﾕｰｻﾞID"
                dbSQL = dbSQL & " ,更新日付"
                dbSQL = dbSQL & ")"
                dbSQL = dbSQL & "VALUES "
                dbSQL = dbSQL & "(" & agstrZerKigyoCd       '企業CD
                dbSQL = dbSQL & "," & apstrZeeKigyoCd       'FCｵｰﾅｰ企業CD
                dbSQL = dbSQL & "," & aplngSeikyuNo         '請求書番号
                dbSQL = dbSQL & "," & agintGyoNo            '行番号
                dbSQL = dbSQL & ",'" & apstrHiduke & "'"    '日付
                dbSQL = dbSQL & ",0"                        '対象店舗企業CD
                dbSQL = dbSQL & "," & apstrTenpoCd          '店舗CD
                dbSQL = dbSQL & "," & apstrShiireCd         '仕入先CD
                dbSQL = dbSQL & ",1"                        '合計区分（1:合計）
                dbSQL = dbSQL & ",1"                        '請求区分（1:入力）
                dbSQL = dbSQL & ",'【ロイヤリティ合計】'"   '請求項目
                dbSQL = dbSQL & "," & xRoyalty              '請求金額
                dbSQL = dbSQL & "," & xRoyaltyZei           '消費税
                dbSQL = dbSQL & ",0"                        '明細区分（0:通常）
                If xDateTo < agstrDateReducedZeiNew Then
                    dbSQL = dbSQL & ",1"                    '旧税率ﾌﾗｸﾞ（1:軽減税率施行前の税率）
                Else
                    dbSQL = dbSQL & ",NULL"                 '旧税率ﾌﾗｸﾞ（1:軽減税率施行前の税率）
                End If
                dbSQL = dbSQL & ",'" & agstrUserId & "'"    'ﾕｰｻﾞID
                dbSQL = dbSQL & ",'" & agstrUpdateTime & "'"
                dbSQL = dbSQL & ")"
                Call csPutLog("afTourokuSaishukei", "ﾛｲﾔﾘﾃｨの登録：dbSQL=" & dbSQL, PROGRAM_ID, agLogFlg)
                'SQL実行
                If Not (cAdoExecSql(dbSQL, False)) Then Exit Function
                agintGyoNo = agintGyoNo + 1
                
                '請求合計に加算
                aglngKingakukei = aglngKingakukei + xRoyalty
                aglngShohizeikei = aglngShohizeikei + xRoyaltyZei
                
            End If
        End Select
    End If
    
    '@@@@@@@@@@@@@@@@@@@@@@@@@@ その他請求額合計
    'SQL文作成
    If apintFcSeikyuZeiTani <> 0 Then
        If aglngNebikiKei > 0 Then
            aglngSeikyuZei = 0
        End If
    End If
    dbSQL = "INSERT INTO O_FC請求書明細 "
    dbSQL = dbSQL & "("
    dbSQL = dbSQL & " 企業CD"
    dbSQL = dbSQL & " ,FCｵｰﾅｰ企業CD"
    dbSQL = dbSQL & " ,請求書番号"
    dbSQL = dbSQL & " ,行番号"
    dbSQL = dbSQL & " ,日付"
    dbSQL = dbSQL & " ,対象店舗企業CD"
    dbSQL = dbSQL & " ,店舗CD"
    dbSQL = dbSQL & " ,仕入先CD"
    dbSQL = dbSQL & " ,合計区分"
    dbSQL = dbSQL & " ,請求区分"
    dbSQL = dbSQL & " ,請求項目"
    dbSQL = dbSQL & " ,請求金額"
    dbSQL = dbSQL & " ,消費税"
    dbSQL = dbSQL & " ,明細区分"
    dbSQL = dbSQL & " ,ﾕｰｻﾞID"
    dbSQL = dbSQL & " ,更新日付"
    dbSQL = dbSQL & ")"
    dbSQL = dbSQL & "VALUES "
    dbSQL = dbSQL & "(" & agstrZerKigyoCd       '企業CD
    dbSQL = dbSQL & "," & apstrZeeKigyoCd       'FCｵｰﾅｰ企業CD
    dbSQL = dbSQL & "," & aplngSeikyuNo         '請求書番号
    dbSQL = dbSQL & "," & agintGyoNo            '行番号
    dbSQL = dbSQL & ",'" & apstrHiduke & "'"    '日付
    dbSQL = dbSQL & ",0"                        '対象店舗企業CD
    dbSQL = dbSQL & "," & apstrTenpoCd          '店舗CD
    dbSQL = dbSQL & "," & apstrShiireCd         '仕入先CD
    dbSQL = dbSQL & ",1"                        '合計区分（1:合計）
    dbSQL = dbSQL & ",1"                        '請求区分（1:入力）
    dbSQL = dbSQL & ",'" & KOUMOKU_SEIKYUKEI & "'"  '請求項目
    dbSQL = dbSQL & "," & aglngSeikyuKei        '請求金額
    dbSQL = dbSQL & "," & aglngSeikyuZei        '消費税
    dbSQL = dbSQL & ",0"                        '明細区分（0:通常）
    dbSQL = dbSQL & ",'" & agstrUserId & "'"    'ﾕｰｻﾞID
    dbSQL = dbSQL & ",'" & agstrUpdateTime & "'"
    dbSQL = dbSQL & ")"
    Call csPutLog("afTourokuSaishukei", "その他請求額合計の登録：dbSQL=" & dbSQL, PROGRAM_ID, agLogFlg)
    'SQL実行
    If Not (cAdoExecSql(dbSQL, False)) Then Exit Function
    agintGyoNo = agintGyoNo + 1
    
    '@@@@@@@@@@@@@@@@@@@@@@@@@@ 値引合計
    'SQL文作成
    If apintFcSeikyuZeiTani <> 0 Then
        aglngNebikiZei = 0
    End If
    dbSQL = "INSERT INTO O_FC請求書明細 "
    dbSQL = dbSQL & "("
    dbSQL = dbSQL & " 企業CD"
    dbSQL = dbSQL & " ,FCｵｰﾅｰ企業CD"
    dbSQL = dbSQL & " ,請求書番号"
    dbSQL = dbSQL & " ,行番号"
    dbSQL = dbSQL & " ,日付"
    dbSQL = dbSQL & " ,対象店舗企業CD"
    dbSQL = dbSQL & " ,店舗CD"
    dbSQL = dbSQL & " ,仕入先CD"
    dbSQL = dbSQL & " ,合計区分"
    dbSQL = dbSQL & " ,請求区分"
    dbSQL = dbSQL & " ,請求項目"
    dbSQL = dbSQL & " ,請求金額"
    dbSQL = dbSQL & " ,消費税"
    dbSQL = dbSQL & " ,明細区分"
    dbSQL = dbSQL & " ,ﾕｰｻﾞID"
    dbSQL = dbSQL & " ,更新日付"
    dbSQL = dbSQL & ")"
    dbSQL = dbSQL & "VALUES "
    dbSQL = dbSQL & "(" & agstrZerKigyoCd       '企業CD
    dbSQL = dbSQL & "," & apstrZeeKigyoCd       'FCｵｰﾅｰ企業CD
    dbSQL = dbSQL & "," & aplngSeikyuNo         '請求書番号
    dbSQL = dbSQL & "," & agintGyoNo            '行番号
    dbSQL = dbSQL & ",'" & apstrHiduke & "'"    '日付
    dbSQL = dbSQL & ",0"                 '対象店舗企業CD
    dbSQL = dbSQL & "," & apstrTenpoCd          '店舗CD
    dbSQL = dbSQL & "," & apstrShiireCd         '仕入先CD
    dbSQL = dbSQL & ",1"                        '合計区分（1:合計）
    dbSQL = dbSQL & ",1"                        '請求区分（1:入力）
    dbSQL = dbSQL & ",'" & KOUMOKU_NEBIKIKEI & "'"  '請求項目
    dbSQL = dbSQL & "," & aglngNebikiKei        '請求金額
    dbSQL = dbSQL & "," & aglngNebikiZei        '消費税
    dbSQL = dbSQL & ",1"                        '明細区分（1:値引）
    dbSQL = dbSQL & ",'" & agstrUserId & "'"    'ﾕｰｻﾞID
    dbSQL = dbSQL & ",'" & agstrUpdateTime & "'"
    dbSQL = dbSQL & ")"
    Call csPutLog("afTourokuSaishukei", "値引合計の登録：dbSQL=" & dbSQL, PROGRAM_ID, agLogFlg)
    'SQL実行
    If Not (cAdoExecSql(dbSQL, False)) Then Exit Function
    agintGyoNo = agintGyoNo + 1
    
    '@@@@@@@@@@@@@@@@@@@@@@@@@@ 旧税率対象合計
    'SQL文作成
    dbSQL = "INSERT INTO O_FC請求書明細  "
    dbSQL = dbSQL & "("
    dbSQL = dbSQL & " 企業CD"
    dbSQL = dbSQL & " ,FCｵｰﾅｰ企業CD"
    dbSQL = dbSQL & " ,請求書番号"
    dbSQL = dbSQL & " ,行番号"
    dbSQL = dbSQL & " ,日付"
    dbSQL = dbSQL & " ,対象店舗企業CD"
    dbSQL = dbSQL & " ,店舗CD"
    dbSQL = dbSQL & " ,仕入先CD"
    dbSQL = dbSQL & " ,合計区分"
    dbSQL = dbSQL & " ,請求区分"
    dbSQL = dbSQL & " ,請求項目"
    dbSQL = dbSQL & " ,請求金額"
    dbSQL = dbSQL & " ,消費税"
    dbSQL = dbSQL & " ,明細区分"
    dbSQL = dbSQL & " ,ﾕｰｻﾞID"
    dbSQL = dbSQL & " ,更新日付"
    dbSQL = dbSQL & ")"
    dbSQL = dbSQL & "VALUES "
    dbSQL = dbSQL & "(" & agstrZerKigyoCd       '企業CD
    dbSQL = dbSQL & "," & apstrZeeKigyoCd       'FCｵｰﾅｰ企業CD
    dbSQL = dbSQL & "," & aplngSeikyuNo         '請求書番号
    dbSQL = dbSQL & "," & agintGyoNo            '行番号
    dbSQL = dbSQL & ",'" & apstrHiduke & "'"    '日付
    dbSQL = dbSQL & ",0"                        '対象店舗企業CD
    dbSQL = dbSQL & "," & apstrTenpoCd          '店舗CD
    dbSQL = dbSQL & "," & apstrShiireCd         '仕入先CD
    dbSQL = dbSQL & ",1"                        '合計区分（1:合計）
    dbSQL = dbSQL & ",1"                        '請求区分（1:入力）
    dbSQL = dbSQL & ",'" & KOUMOKU_OLDKEI & "'"   '請求項目
    dbSQL = dbSQL & "," & aglngOldKei           '請求金額
    dbSQL = dbSQL & "," & aglngOldZei           '消費税
    dbSQL = dbSQL & ",0"                        '明細区分（0:通常）
    dbSQL = dbSQL & ",'" & agstrUserId & "'"    'ﾕｰｻﾞID
    dbSQL = dbSQL & ",'" & agstrUpdateTime & "'"
    dbSQL = dbSQL & ")"
    Call csPutLog("afTourokuSaishukei", "旧税率対象合計の登録：dbSQL=" & dbSQL, PROGRAM_ID, agLogFlg)
    'SQL実行
    If Not (cAdoExecSql(dbSQL, False)) Then Exit Function
    agintGyoNo = agintGyoNo + 1
    
    '@@@@@@@@@@@@@@@@@@@@@@@@@@ 10%対象合計
    'SQL文作成
    dbSQL = "INSERT INTO O_FC請求書明細  "
    dbSQL = dbSQL & "("
    dbSQL = dbSQL & " 企業CD"
    dbSQL = dbSQL & " ,FCｵｰﾅｰ企業CD"
    dbSQL = dbSQL & " ,請求書番号"
    dbSQL = dbSQL & " ,行番号"
    dbSQL = dbSQL & " ,日付"
    dbSQL = dbSQL & " ,対象店舗企業CD"
    dbSQL = dbSQL & " ,店舗CD"
    dbSQL = dbSQL & " ,仕入先CD"
    dbSQL = dbSQL & " ,合計区分"
    dbSQL = dbSQL & " ,請求区分"
    dbSQL = dbSQL & " ,請求項目"
    dbSQL = dbSQL & " ,請求金額"
    dbSQL = dbSQL & " ,消費税"
    dbSQL = dbSQL & " ,明細区分"
    dbSQL = dbSQL & " ,ﾕｰｻﾞID"
    dbSQL = dbSQL & " ,更新日付"
    dbSQL = dbSQL & ")"
    dbSQL = dbSQL & "VALUES "
    dbSQL = dbSQL & "(" & agstrZerKigyoCd       '企業CD
    dbSQL = dbSQL & "," & apstrZeeKigyoCd       'FCｵｰﾅｰ企業CD
    dbSQL = dbSQL & "," & aplngSeikyuNo         '請求書番号
    dbSQL = dbSQL & "," & agintGyoNo            '行番号
    dbSQL = dbSQL & ",'" & apstrHiduke & "'"    '日付
    dbSQL = dbSQL & ",0"                        '対象店舗企業CD
    dbSQL = dbSQL & "," & apstrTenpoCd          '店舗CD
    dbSQL = dbSQL & "," & apstrShiireCd         '仕入先CD
    dbSQL = dbSQL & ",1"                        '合計区分（1:合計）
    dbSQL = dbSQL & ",1"                        '請求区分（1:入力）
    dbSQL = dbSQL & ",'" & KOUMOKU_10PERKEI & "'"   '請求項目
    dbSQL = dbSQL & "," & aglng10PerKei         '請求金額
    dbSQL = dbSQL & "," & aglng10PerZei         '消費税
    dbSQL = dbSQL & ",0"                        '明細区分（0:通常）
    dbSQL = dbSQL & ",'" & agstrUserId & "'"    'ﾕｰｻﾞID
    dbSQL = dbSQL & ",'" & agstrUpdateTime & "'"
    dbSQL = dbSQL & ")"
    Call csPutLog("afTourokuSaishukei", "10%対象合計の登録：dbSQL=" & dbSQL, PROGRAM_ID, agLogFlg)
    'SQL実行
    If Not (cAdoExecSql(dbSQL, False)) Then Exit Function
    agintGyoNo = agintGyoNo + 1
    
    '@@@@@@@@@@@@@@@@@@@@@@@@@@ 8%対象合計
    'SQL文作成
    dbSQL = "INSERT INTO O_FC請求書明細  "
    dbSQL = dbSQL & "("
    dbSQL = dbSQL & " 企業CD"
    dbSQL = dbSQL & " ,FCｵｰﾅｰ企業CD"
    dbSQL = dbSQL & " ,請求書番号"
    dbSQL = dbSQL & " ,行番号"
    dbSQL = dbSQL & " ,日付"
    dbSQL = dbSQL & " ,対象店舗企業CD"
    dbSQL = dbSQL & " ,店舗CD"
    dbSQL = dbSQL & " ,仕入先CD"
    dbSQL = dbSQL & " ,合計区分"
    dbSQL = dbSQL & " ,請求区分"
    dbSQL = dbSQL & " ,請求項目"
    dbSQL = dbSQL & " ,請求金額"
    dbSQL = dbSQL & " ,消費税"
    dbSQL = dbSQL & " ,明細区分"
    dbSQL = dbSQL & " ,ﾕｰｻﾞID"
    dbSQL = dbSQL & " ,更新日付"
    dbSQL = dbSQL & ")"
    dbSQL = dbSQL & "VALUES "
    dbSQL = dbSQL & "(" & agstrZerKigyoCd       '企業CD
    dbSQL = dbSQL & "," & apstrZeeKigyoCd       'FCｵｰﾅｰ企業CD
    dbSQL = dbSQL & "," & aplngSeikyuNo         '請求書番号
    dbSQL = dbSQL & "," & agintGyoNo            '行番号
    dbSQL = dbSQL & ",'" & apstrHiduke & "'"    '日付
    dbSQL = dbSQL & ",0"                        '対象店舗企業CD
    dbSQL = dbSQL & "," & apstrTenpoCd          '店舗CD
    dbSQL = dbSQL & "," & apstrShiireCd         '仕入先CD
    dbSQL = dbSQL & ",1"                        '合計区分（1:合計）
    dbSQL = dbSQL & ",1"                        '請求区分（1:入力）
    dbSQL = dbSQL & ",'" & KOUMOKU_8PERKEI & "'"   '請求項目
    dbSQL = dbSQL & "," & aglng8PerKei          '請求金額
    dbSQL = dbSQL & "," & aglng8PerZei          '消費税
    dbSQL = dbSQL & ",0"                        '明細区分（0:通常）
    dbSQL = dbSQL & ",'" & agstrUserId & "'"    'ﾕｰｻﾞID
    dbSQL = dbSQL & ",'" & agstrUpdateTime & "'"
    dbSQL = dbSQL & ")"
    Call csPutLog("afTourokuSaishukei", "8%対象合計の登録：dbSQL=" & dbSQL, PROGRAM_ID, agLogFlg)
    'SQL実行
    If Not (cAdoExecSql(dbSQL, False)) Then Exit Function
    agintGyoNo = agintGyoNo + 1
    
    '@@@@@@@@@@@@@@@@@@@@@@@@@@ 非課税対象合計
    'SQL文作成
    dbSQL = "INSERT INTO O_FC請求書明細  "
    dbSQL = dbSQL & "("
    dbSQL = dbSQL & " 企業CD"
    dbSQL = dbSQL & " ,FCｵｰﾅｰ企業CD"
    dbSQL = dbSQL & " ,請求書番号"
    dbSQL = dbSQL & " ,行番号"
    dbSQL = dbSQL & " ,日付"
    dbSQL = dbSQL & " ,対象店舗企業CD"
    dbSQL = dbSQL & " ,店舗CD"
    dbSQL = dbSQL & " ,仕入先CD"
    dbSQL = dbSQL & " ,合計区分"
    dbSQL = dbSQL & " ,請求区分"
    dbSQL = dbSQL & " ,請求項目"
    dbSQL = dbSQL & " ,請求金額"
    dbSQL = dbSQL & " ,消費税"
    dbSQL = dbSQL & " ,明細区分"
    dbSQL = dbSQL & " ,ﾕｰｻﾞID"
    dbSQL = dbSQL & " ,更新日付"
    dbSQL = dbSQL & ")"
    dbSQL = dbSQL & "VALUES "
    dbSQL = dbSQL & "(" & agstrZerKigyoCd       '企業CD
    dbSQL = dbSQL & "," & apstrZeeKigyoCd       'FCｵｰﾅｰ企業CD
    dbSQL = dbSQL & "," & aplngSeikyuNo         '請求書番号
    dbSQL = dbSQL & "," & agintGyoNo            '行番号
    dbSQL = dbSQL & ",'" & apstrHiduke & "'"    '日付
    dbSQL = dbSQL & ",0"                        '対象店舗企業CD
    dbSQL = dbSQL & "," & apstrTenpoCd          '店舗CD
    dbSQL = dbSQL & "," & apstrShiireCd         '仕入先CD
    dbSQL = dbSQL & ",1"                        '合計区分（1:合計）
    dbSQL = dbSQL & ",1"                        '請求区分（1:入力）
    dbSQL = dbSQL & ",'" & KOUMOKU_NOTTAXKEI & "'"   '請求項目
    dbSQL = dbSQL & "," & aglngNotZeiKei        '請求金額
    dbSQL = dbSQL & ",0"                        '消費税
    dbSQL = dbSQL & ",0"                        '明細区分（0:通常）
    dbSQL = dbSQL & ",'" & agstrUserId & "'"    'ﾕｰｻﾞID
    dbSQL = dbSQL & ",'" & agstrUpdateTime & "'"
    dbSQL = dbSQL & ")"
    Call csPutLog("afTourokuSaishukei", "非課税対象合計の登録：dbSQL=" & dbSQL, PROGRAM_ID, agLogFlg)
    'SQL実行
    If Not (cAdoExecSql(dbSQL, False)) Then Exit Function
    agintGyoNo = agintGyoNo + 1
    
    '@@@@@@@@@@@@@@@@@@@@@@@@@@ 御請求合計
    'SQL文作成
    dbSQL = "INSERT INTO O_FC請求書明細  "
    dbSQL = dbSQL & "("
    dbSQL = dbSQL & " 企業CD"
    dbSQL = dbSQL & " ,FCｵｰﾅｰ企業CD"
    dbSQL = dbSQL & " ,請求書番号"
    dbSQL = dbSQL & " ,行番号"
    dbSQL = dbSQL & " ,日付"
    dbSQL = dbSQL & " ,対象店舗企業CD"
    dbSQL = dbSQL & " ,店舗CD"
    dbSQL = dbSQL & " ,仕入先CD"
    dbSQL = dbSQL & " ,合計区分"
    dbSQL = dbSQL & " ,請求区分"
    dbSQL = dbSQL & " ,請求項目"
    dbSQL = dbSQL & " ,請求金額"
    dbSQL = dbSQL & " ,消費税"
    dbSQL = dbSQL & " ,明細区分"
    dbSQL = dbSQL & " ,ﾕｰｻﾞID"
    dbSQL = dbSQL & " ,更新日付"
    dbSQL = dbSQL & ")"
    dbSQL = dbSQL & "VALUES "
    dbSQL = dbSQL & "(" & agstrZerKigyoCd       '企業CD
    dbSQL = dbSQL & "," & apstrZeeKigyoCd       'FCｵｰﾅｰ企業CD
    dbSQL = dbSQL & "," & aplngSeikyuNo         '請求書番号
    dbSQL = dbSQL & "," & agintGyoNo            '行番号
    dbSQL = dbSQL & ",'" & apstrHiduke & "'"    '日付
    dbSQL = dbSQL & ",0"                        '対象店舗企業CD
    dbSQL = dbSQL & "," & apstrTenpoCd          '店舗CD
    dbSQL = dbSQL & "," & apstrShiireCd         '仕入先CD
    dbSQL = dbSQL & ",1"                        '合計区分（1:合計）
    dbSQL = dbSQL & ",1"                        '請求区分（1:入力）
    dbSQL = dbSQL & ",'" & KOUMOKU_SOUGOKEI & "'"   '請求項目
    dbSQL = dbSQL & "," & aglngKingakukei       '請求金額
    dbSQL = dbSQL & "," & aglngShohizeikei      '消費税
    dbSQL = dbSQL & ",0"                        '明細区分（0:通常）
    dbSQL = dbSQL & ",'" & agstrUserId & "'"    'ﾕｰｻﾞID
    dbSQL = dbSQL & ",'" & agstrUpdateTime & "'"
    dbSQL = dbSQL & ")"
    Call csPutLog("afTourokuSaishukei", "御請求合計の登録：dbSQL=" & dbSQL, PROGRAM_ID, agLogFlg)
    'SQL実行
    If Not (cAdoExecSql(dbSQL, False)) Then Exit Function
    agintGyoNo = agintGyoNo + 1
    
    afTourokuSaishukei = True
    
End Function

Private Sub asGetGokeiShohizei(ByRef xTaisyo As Currency, ByRef xShohizei As Currency, xTaxRate As Currency, xShohizeiReFlag As Integer)
'************************************************************************
'*  関数名      ：Private Sub asGetGokeiShohizei()
'*  版数        ：001
'*  機能概要    ：消費税計算
'*  引数        ：ByRef xTaisyo As Currency     : 対象金額（IN/OUT）
'*              ：ByRef xShohizei As Currency   : 消費税（OUT）
'*              ：xTaxRate As Currency          : 消費税率（IN）
'*              ：xShohizeiReFlag As Integer    : 消費税返却ﾌﾗｸﾞ（IN）
'*  戻り値      ：True : 成功  False : 失敗
'*  備考        ：
'*  更新履歴    ：2006/08/26 Rev 8.7.25 新規作成    by 大庭
'*　            : Rev 19.6.3 No.18_015 軽減税率対応(s-57) - ②受発注：入力機能 by 松尾み
'************************************************************************
    
    '対象金額端数処理
    Select Case agintFcGokeiHasuuKbn
    Case 0  '切捨て
        xTaisyo = RoundDown(xTaisyo, (1 - agintFcGokeiHasuuKeta))
    Case 1  '四捨五入
        xTaisyo = Round2(xTaisyo, (1 - agintFcGokeiHasuuKeta))
    Case 2  '切上げ
        xTaisyo = RoundUp(xTaisyo, (1 - agintFcGokeiHasuuKeta))
    End Select
    
    If xShohizeiReFlag = 1 Then
        '消費税を求める(対象金額×消費税率）
        xShohizei = xTaisyo * xTaxRate
        
        '消費税端数処理
        Select Case agintFcZeiHasuuKbn
        Case 0  '切捨て
            xShohizei = RoundDown(xShohizei, (1 - agintFcZeiHasuuKeta))
        Case 1  '四捨五入
            xShohizei = Round2(xShohizei, (1 - agintFcZeiHasuuKeta))
        Case 2  '切上げ
            xShohizei = RoundUp(xShohizei, (1 - agintFcZeiHasuuKeta))
        End Select
    End If
    
End Sub

Private Function afGetTaxRate(ByVal vintTaxRateType As Integer, ByVal vstrBaseDate As String) As Currency
'************************************************************************
'*  関数名      ：Private Function afGetTaxRate()
'*  機能概要    ：消費税率取得処理
'*  引数        ：ByVal vintTaxRateType As Integer : 税率種類（0:旧税率、1:標準税率、2:軽減税率）（IN）
'*              ：ByVal vstrBaseDate As String     : 基準日（IN）
'*  戻り値      ：消費税率
'*  備考        ：
'*  更新履歴    ：Rev 19.9.24 No.18_015 軽減税率対応(s-57)・結合障害対応 新規作成 by 吉村
'************************************************************************
    Dim xTaxRate As Currency '税率
    Select Case vintTaxRateType
    Case TAX_OLD_RATE
        '旧税率
        xTaxRate = agsngZeiritsuOld
    Case TAX_STANDARD
        '標準税率
        If vstrBaseDate < agstrDateZeiNew Then
            xTaxRate = agsngZeiritsuOld
        Else
            xTaxRate = agsngZeiritsuNew
        End If
    Case TAX_REDUCED
        '軽減税率
        If vstrBaseDate < agstrDateZeiNew Then
            xTaxRate = agsngReducedZeiritsuOld
        Else
            xTaxRate = agsngReducedZeiritsuNew
        End If
    End Select
    afGetTaxRate = xTaxRate
End Function


Private Function afIsHolidayOrWeekEnd(xDay As String) As Boolean
'************************************************************************
'*  関数名      ：Private Function afIsHolidayOrWeekEnd()
'*  版数        ：001
'*  機能概要    ：指定日が土日祝かどうかを判断
'*  引数        ：xDay : 指定日
'*  戻り値      ：True:土日祝日、False:それ以外
'*  備考        ：
'*  更新履歴    ：2011/02/28 Rev 11.2.28 新規作成 by 鈴木
'************************************************************************
    Dim xTemp() As String
    
    afIsHolidayOrWeekEnd = False
    
    '土日判定
    Select Case Weekday(xDay)
        Case 1, 7  '土日
            afIsHolidayOrWeekEnd = True
        Case Else
            '祝日判定
            dbSQL = ""
            dbSQL = dbSQL & "SELECT 年月日"
            dbSQL = dbSQL & "  FROM M_祝祭日"
            dbSQL = dbSQL & " WHERE 年月日 = '" & xDay & "'"
            Select Case cDaoSel2Mem(dbSQL, xTemp)
                Case SQL_SUCCESS
                    afIsHolidayOrWeekEnd = True
            End Select
    End Select
    
End Function


