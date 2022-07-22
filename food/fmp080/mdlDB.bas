Attribute VB_Name = "mdlDB"
Option Explicit
Option Base 0
'************************************************************************
'*  モジュール名　: mdlDB
'*  機能概要　　　: DB操作処理用モジュール
'*  備考　　　　　:
'*  更新履歴　　　: 2009/11/17 Ver001 新規作成 By 鈴木
'*          　　　: 2010/07/12 Ver002 FDB項目追加に対応
'*          　　　:                   ﾊﾟﾀｰﾝ設定の項目名出力ﾌﾗｸﾞに対応 By 鈴木
'*          　　　: 2010/07/23 Ver003 Finet連携用ﾃﾞｰﾀ抽出に対応 By 土井
'*          　　　: 2010/10/19 Ver004 検索条件項目の追加 By 鈴木
'*          　　　: 2011/01/14 Ver005 SQLの速度改善 By 鈴木
'*          　　　: 2011/08/29 Ver006 情報公開年月日の条件を削除 By 山村
'*  　　　　　　　: 2012/01/30 Ver007 速度アップのためワークテーブルへの中間データ登録を廃止しサブクエリ化 By 酒匂
'*                : Rev 12.11.9  JICFSの条件が効いていない不具合を修正 By 田坂
'*                : Rev 12.11.12 未使用関数を削除 By 田坂
'*                : Rev 14.7.29  食の安心２次対応 by 土井
'*                : Rev 20.11.27 No.165 食の安心情報サービスへのアレルゲン一覧表の機能追加（s-1037） by 鈴木
'*                : Rev 22.6.21  V2A9-278 食の安心情報サービス　アレルゲン項目追加対応（s-1128）by 横尾
'************************************************************************


Public Function afSelectTargetPatternList(vtypePgInfo As TYPE_PG_INFO _
                                        , ByRef rlngListCnt As Long _
                                        , ByRef rtypeTargetList() As TYPE_PATTERN_DATA) As Boolean
'************************************************************************
'*  関数名　　: Public Function afSelectTargetPatternList() AS Boolean
'*  版数　　　: 002
'*  機能概要　: 商品情報抽出対象ﾊﾟﾀｰﾝを取得する
'*  引数　　　: vtypePgInfo     : PG情報
'*      　　　: rlngListCnt     : 抽出対象ﾊﾟﾀｰﾝ件数(OUT)
'*      　　　: rtypeTargetList : 抽出対象ﾊﾟﾀｰﾝのﾃﾞｰﾀﾘｽﾄ(OUT)
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴　: 2009/11/17 Ver 001 版数を001とする By 鈴木
'*          　: 2010/07/12 Ver 002 ﾊﾟﾀｰﾝ設定の項目名出力ﾌﾗｸﾞに対応 By 鈴木
'*          　: 2010/07/23 Rev 10.7.23 Finet連携用ﾃﾞｰﾀ抽出に対応 By 土井
'*          　: 2010/09/16 Rev 10.9.16 食材情報追加対応 By 樋野
'************************************************************************
    Dim xSql As String
    Dim xIdx As Integer
    Dim xarrData() As String

On Error GoTo Err_Proc
    
    '========== ログ出力(TXT) ==========
    Call asPutLog("afSelectTargetPatternList", "抽出対象ﾊﾟﾀｰﾝ取得処理開始")
    
    
    '----------------------------------------------
    '　戻値を設定
    '----------------------------------------------
    afSelectTargetPatternList = False
    Erase rtypeTargetList
    rlngListCnt = 0
    
    
    '----------------------------------------------
    '　処理対象のﾊﾟﾀｰﾝ一覧を取得する(SQL作成)
    '----------------------------------------------
    xSql = ""
    If vtypePgInfo.blnTaskStartFlg Then
        'タスク起動の場合
        '　           ワークに登録された自動出力DLﾊﾟﾀｰﾝ(ﾕｰｻﾞによりDL処理が要求された複数のﾊﾟﾀｰﾝ)
        xSql = xSql & "SELECT WM_商品情報出力処理対象.ﾊﾟﾀｰﾝID"
        xSql = xSql & "     , WM_商品情報出力処理対象.ﾊﾟﾀｰﾝ名"
        xSql = xSql & "     , WM_商品情報出力処理対象.ﾌｧｲﾙ形式"
        xSql = xSql & "     , WM_商品情報出力処理対象.出力形式"
        xSql = xSql & "     , WM_商品情報出力処理対象.出力時刻"
        xSql = xSql & "     , M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ.商品情報ﾌｧｲﾙ名"
        xSql = xSql & "     , M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ.ITF情報ﾌｧｲﾙ名"
        xSql = xSql & "     , M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ.内訳情報ﾌｧｲﾙ名"
        xSql = xSql & "     , M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ.画像添付ﾌｧｲﾙ情報ﾌｧｲﾙ名"
        xSql = xSql & "     , IsNull(M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ.画像ﾌｧｲﾙ名出力ﾊﾟﾀｰﾝ, 0)"
        xSql = xSql & "     , WM_商品情報出力処理対象.SESSIONID"
        xSql = xSql & "     , WM_商品情報出力処理対象.作成日時"
        xSql = xSql & "     , WM_商品情報出力処理対象.DL者企業区分"
        xSql = xSql & "     , WM_商品情報出力処理対象.DL者企業CD"
        xSql = xSql & "     , WM_商品情報出力処理対象.DL者店舗CD"
        xSql = xSql & "     , WM_商品情報出力処理対象.DL者ﾕｰｻﾞID"
        xSql = xSql & "     , IsNull(M_FDB抽出条件管理.FDB出力先ﾊﾟｽ, '')"
        xSql = xSql & "     , IsNull(M_FDB抽出条件管理.最終抽出日時, '')"
        xSql = xSql & "     , IsNull(M_FDB抽出条件管理.条件ﾌﾗｸﾞ, 0)"
        xSql = xSql & "     , 1 AS WKﾃﾞｰﾀﾌﾗｸﾞ"
        xSql = xSql & "     , M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ.項目名出力ﾌﾗｸﾞ"
        xSql = xSql & "     , M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ.企業CD"
        xSql = xSql & "     , M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ.食材情報ﾌｧｲﾙ名"
        xSql = xSql & "     , M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ.ｱﾚﾙｷﾞｰ情報出力ﾊﾟﾀｰﾝ区分"
        xSql = xSql & "     , M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ.ｱﾚﾙｷﾞｰ情報出力文言_含む"
        xSql = xSql & "     , M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ.ｱﾚﾙｷﾞｰ情報出力文言_含まない"
        xSql = xSql & "     , M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ.ｱﾚﾙｷﾞｰ情報出力文言_未入力"
        xSql = xSql & "     , M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ.ｱﾚﾙｷﾞｰ情報出力文言_後日登録"
        xSql = xSql & "  FROM M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ"
        xSql = xSql & "  LEFT JOIN"
        xSql = xSql & "       WM_商品情報出力処理対象"
        xSql = xSql & "    ON M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝID  = WM_商品情報出力処理対象.ﾊﾟﾀｰﾝID"
        xSql = xSql & "  LEFT JOIN"
        xSql = xSql & "       M_FDB抽出条件管理"
        xSql = xSql & "    ON WM_商品情報出力処理対象.DL者企業区分 = M_FDB抽出条件管理.企業区分" '←DL処理を要求したﾕｰｻﾞと結びつける
        xSql = xSql & "   AND WM_商品情報出力処理対象.DL者企業CD   = M_FDB抽出条件管理.企業CD"
        xSql = xSql & " WHERE WM_商品情報出力処理対象.出力時刻     = '" & vtypePgInfo.strArgTaskStartTime & "'"
        xSql = xSql & "   AND M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ.出力形式 =  " & G_CON_OUT_FORMAT_AUTO
        '　           マスタに登録された定期出力DLﾊﾟﾀｰﾝ(特定ﾕｰｻﾞによる要求ではない複数のﾊﾟﾀｰﾝ)
        xSql = xSql & " UNION "
        xSql = xSql & "SELECT M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝID"
        xSql = xSql & "     , M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝ名"
        xSql = xSql & "     , M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ.ﾌｧｲﾙ形式"
        xSql = xSql & "     , M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ.出力形式"
        xSql = xSql & "     , M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ.出力時刻"
        xSql = xSql & "     , M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ.商品情報ﾌｧｲﾙ名"
        xSql = xSql & "     , M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ.ITF情報ﾌｧｲﾙ名"
        xSql = xSql & "     , M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ.内訳情報ﾌｧｲﾙ名"
        xSql = xSql & "     , M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ.画像添付ﾌｧｲﾙ情報ﾌｧｲﾙ名"
        xSql = xSql & "     , IsNull(M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ.画像ﾌｧｲﾙ名出力ﾊﾟﾀｰﾝ, 0)"
        xSql = xSql & "     , '" & G_CON_PROGRAM_ID & "'"           '←SESSIONIDがないので、仮の値をセットしておく
        xSql = xSql & "     , '" & vtypePgInfo.strPgStartTime & "'" '←作成日時がないので、仮の値をセットしておく
        xSql = xSql & "     , M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ.企業区分" '←DL者の指定はないので、ﾊﾟﾀｰﾝ値等をセットしておく
        xSql = xSql & "     , M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ.企業CD"
        xSql = xSql & "     , 0"
        xSql = xSql & "     , ''"
        xSql = xSql & "     , IsNull(M_FDB抽出条件管理.FDB出力先ﾊﾟｽ, '')"
        xSql = xSql & "     , IsNull(M_FDB抽出条件管理.最終抽出日時, '')"
        xSql = xSql & "     , IsNull(M_FDB抽出条件管理.条件ﾌﾗｸﾞ, 0)"
        xSql = xSql & "     , 0 AS WKﾃﾞｰﾀﾌﾗｸﾞ"
        xSql = xSql & "     , M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ.項目名出力ﾌﾗｸﾞ"
        xSql = xSql & "     , M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ.企業CD"
        xSql = xSql & "     , M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ.食材情報ﾌｧｲﾙ名"
        xSql = xSql & "     , M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ.ｱﾚﾙｷﾞｰ情報出力ﾊﾟﾀｰﾝ区分"
        xSql = xSql & "     , M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ.ｱﾚﾙｷﾞｰ情報出力文言_含む"
        xSql = xSql & "     , M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ.ｱﾚﾙｷﾞｰ情報出力文言_含まない"
        xSql = xSql & "     , M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ.ｱﾚﾙｷﾞｰ情報出力文言_未入力"
        xSql = xSql & "     , M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ.ｱﾚﾙｷﾞｰ情報出力文言_後日登録"
        xSql = xSql & "  FROM M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ"
        xSql = xSql & "  LEFT JOIN"
        xSql = xSql & "       M_FDB抽出条件管理"
        xSql = xSql & "    ON M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ.企業区分 = M_FDB抽出条件管理.企業区分" '←ﾏｽﾀにDLﾊﾟﾀｰﾝを登録したﾕｰｻﾞと結びつける
        xSql = xSql & "   AND M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ.企業CD   = M_FDB抽出条件管理.企業CD"
        xSql = xSql & " WHERE M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ.出力時刻 = '" & vtypePgInfo.strArgTaskStartTime & "'"
        xSql = xSql & "   AND M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ.出力形式 =  " & G_CON_OUT_FORMAT_FIX
        xSql = xSql & "   AND M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ.企業区分 <> 0"  '←念のため共通ﾊﾟﾀｰﾝは除外しておく(出力先が分からなくなるため) ※定期の共通パターンは存在しないはず
        xSql = xSql & "   AND M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ.企業CD   <> 0"
    Else
        'ASP起動の場合
        '　           ワークに登録された手動出力DLﾊﾟﾀｰﾝ(ﾕｰｻﾞによりDL処理が要求された一つのﾊﾟﾀｰﾝ)
        xSql = xSql & "SELECT WM_商品情報出力処理対象.ﾊﾟﾀｰﾝID"
        xSql = xSql & "     , WM_商品情報出力処理対象.ﾊﾟﾀｰﾝ名"
        xSql = xSql & "     , WM_商品情報出力処理対象.ﾌｧｲﾙ形式"
        xSql = xSql & "     , WM_商品情報出力処理対象.出力形式"
        xSql = xSql & "     , WM_商品情報出力処理対象.出力時刻"
        xSql = xSql & "     , M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ.商品情報ﾌｧｲﾙ名"
        xSql = xSql & "     , M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ.ITF情報ﾌｧｲﾙ名"
        xSql = xSql & "     , M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ.内訳情報ﾌｧｲﾙ名"
        xSql = xSql & "     , M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ.画像添付ﾌｧｲﾙ情報ﾌｧｲﾙ名"
        xSql = xSql & "     , M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ.画像ﾌｧｲﾙ名出力ﾊﾟﾀｰﾝ"
        xSql = xSql & "     , WM_商品情報出力処理対象.SESSIONID"
        xSql = xSql & "     , WM_商品情報出力処理対象.作成日時"
        xSql = xSql & "     , WM_商品情報出力処理対象.DL者企業区分"
        xSql = xSql & "     , WM_商品情報出力処理対象.DL者企業CD"
        xSql = xSql & "     , WM_商品情報出力処理対象.DL者店舗CD"
        xSql = xSql & "     , WM_商品情報出力処理対象.DL者ﾕｰｻﾞID"
        xSql = xSql & "     , IsNull(M_FDB抽出条件管理.FDB出力先ﾊﾟｽ, '')"
        xSql = xSql & "     , IsNull(M_FDB抽出条件管理.最終抽出日時, '')"
        xSql = xSql & "     , IsNull(M_FDB抽出条件管理.条件ﾌﾗｸﾞ, 0)"
        xSql = xSql & "     , 1 AS WKﾃﾞｰﾀﾌﾗｸﾞ"
        xSql = xSql & "     , M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ.項目名出力ﾌﾗｸﾞ"
        xSql = xSql & "     , M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ.企業CD"
        xSql = xSql & "     , M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ.食材情報ﾌｧｲﾙ名"
        xSql = xSql & "     , M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ.ｱﾚﾙｷﾞｰ情報出力ﾊﾟﾀｰﾝ区分"
        xSql = xSql & "     , M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ.ｱﾚﾙｷﾞｰ情報出力文言_含む"
        xSql = xSql & "     , M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ.ｱﾚﾙｷﾞｰ情報出力文言_含まない"
        xSql = xSql & "     , M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ.ｱﾚﾙｷﾞｰ情報出力文言_未入力"
        xSql = xSql & "     , M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ.ｱﾚﾙｷﾞｰ情報出力文言_後日登録"
        xSql = xSql & "  FROM M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ"
        xSql = xSql & "  LEFT JOIN"
        xSql = xSql & "       WM_商品情報出力処理対象"
        xSql = xSql & "    ON M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝID  = WM_商品情報出力処理対象.ﾊﾟﾀｰﾝID"
        xSql = xSql & "  LEFT JOIN"
        xSql = xSql & "       M_FDB抽出条件管理"
        xSql = xSql & "    ON WM_商品情報出力処理対象.DL者企業区分 = M_FDB抽出条件管理.企業区分" '←DL処理を要求したﾕｰｻﾞと結びつける
        xSql = xSql & "   AND WM_商品情報出力処理対象.DL者企業CD   = M_FDB抽出条件管理.企業CD"
        xSql = xSql & " WHERE WM_商品情報出力処理対象.SESSIONID    = '" & vtypePgInfo.strArgSessionID & "'"
        xSql = xSql & "   AND WM_商品情報出力処理対象.作成日時     = '" & vtypePgInfo.strArgCreateDate & "'"
        xSql = xSql & "   AND M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ.出力形式 =  " & G_CON_OUT_FORMAT_MANUAL
        xSql = xSql & " ORDER BY"
        xSql = xSql & "       M_FDB抽出条件管理.FDB出力先ﾊﾟｽ"
    End If
    
    '----------------------------------------------
    '　SQL実行
    '----------------------------------------------
    Select Case cDaoSel2Mem(xSql, xarrData())
    Case SQL_NG         '【ｴﾗｰ】
        Call asPutDBErrLog("afSelectTargetPatternList", xSql)
        Exit Function
    Case SQL_DATA_NONE  '【ﾃﾞｰﾀなし】
        '処理無し
    Case SQL_SUCCESS    '【ﾃﾞｰﾀあり】
        '件数設定
        If vtypePgInfo.blnTaskStartFlg Then
            rlngListCnt = UBound(xarrData, 2) + 1
        Else
            rlngListCnt = 1
        End If
    End Select
    
    
    '----------------------------------------------
    '　取得データを構造体配列にに格納
    '----------------------------------------------
    If rlngListCnt <> 0 Then
        For xIdx = 0 To CInt(rlngListCnt - 1)
            ReDim Preserve rtypeTargetList(xIdx)
            With rtypeTargetList(xIdx)
                .lngPatternID = CLng(xarrData(0, xIdx))
                .strPatternName = Trim(CStr(xarrData(1, xIdx)))
                .intFileFormat = CInt(xarrData(2, xIdx))
                .intOutputFormat = CInt(xarrData(3, xIdx))
                .strOutputTime = Trim(CStr(xarrData(4, xIdx)))
                .strFileName_Info = Trim(CStr(xarrData(5, xIdx)))
                .strFileName_ITF = Trim(CStr(xarrData(6, xIdx)))
                .strFileName_Uchi = Trim(CStr(xarrData(7, xIdx)))
                .strFileName_Tenpu = Trim(CStr(xarrData(8, xIdx)))
                .intImageNamePt = CInt(xarrData(9, xIdx))
                .strSessionID = Trim(CStr(xarrData(10, xIdx)))
                .strCreateDate = Trim(CStr(xarrData(11, xIdx)))
                .intDLUserKigyoKbn = CInt(xarrData(12, xIdx))
                .lngDLUserKigyoCd = CLng(xarrData(13, xIdx))
                .intDLUserTenpoCd = CInt(xarrData(14, xIdx))
                .strDLUserLogonId = Trim(CStr(xarrData(15, xIdx)))
                'M_FDB抽出情報管理のデータ設定
                .strFDBOutputPathOrigin = CStr(xarrData(16, xIdx))
                .strFDBOutputPath = Trim(CStr(xarrData(16, xIdx)))
                .strLastDLDate = Trim(CStr(xarrData(17, xIdx)))
                .blnAspitRegOnly = Trim(CStr(xarrData(18, xIdx))) = "1"
                If .strFDBOutputPath <> "" Then
                    'DB登録パスの右端に"\"がついている場合除去
                    If Right(.strFDBOutputPath, 1) = "\" Then
                        .strFDBOutputPath = Left(.strFDBOutputPath, Len(.strFDBOutputPath) - 1)
                    End If
                Else
                    'M_FDB抽出情報管理に未登録の場合
                    'FDB出力ﾊﾟｽ = ﾃﾞｰﾀ送信ﾊﾟｽ + 企業CD
                    Select Case .intDLUserKigyoKbn
                        Case 2: .strFDBOutputPath = vtypePgInfo.strSendFilePath & Format(.lngDLUserKigyoCd, "00000000")
                        Case 3: .strFDBOutputPath = vtypePgInfo.strSendFilePath & "FTP" & Format(.lngDLUserKigyoCd, "00000000")
                        Case 6: .strFDBOutputPath = vtypePgInfo.strSendFilePath & "M" & Format(.lngDLUserKigyoCd, "00000000")
                    End Select
                    '最終抽出日時 = 最小値
                    .strLastDLDate = "0000/00/00 00:00:00"
                End If
                .blnFlgWkData = Trim(CStr(xarrData(19, xIdx))) = "1"
                .blnAddHeaderLine = Trim(CStr(xarrData(20, xIdx))) = "1"
                .lngKigyoCD = Trim(CLng(xarrData(21, xIdx)))
                .strFileName_Syoku = Trim(CStr(xarrData(22, xIdx)))
                .strAllerOutputKbn = Trim(CStr(xarrData(23, xIdx)))
                .strAllerWord_Include = Trim(CStr(xarrData(24, xIdx)))
                .strAllerWord_NotInclude = Trim(CStr(xarrData(25, xIdx)))
                .strAllerWord_NotEntered = Trim(CStr(xarrData(26, xIdx)))
                .strAllerWord_RegistLater = Trim(CStr(xarrData(27, xIdx)))
            End With
            
            'ASP起動の場合、処理対象ﾊﾟﾀｰﾝは１つのみ　※M_FDB抽出条件管理.FDB出力先ﾊﾟｽが複数登録されている場合に対応
            If Not vtypePgInfo.blnTaskStartFlg Then
                rlngListCnt = 1
                Exit For
            End If
            
            '定期DLﾊﾟﾀｰﾝの場合、出力先パスの階層を一つ深くする
            If vtypePgInfo.blnTaskStartFlg Then
                If rtypeTargetList(xIdx).blnFlgWkData = False Then
                    rtypeTargetList(xIdx).strFDBOutputPath = rtypeTargetList(xIdx).strFDBOutputPath & "\" & G_CON_TEIKI_OUTPUT_FOLDER
                End If
            End If
            
        Next
    End If
    
    '正常終了
    afSelectTargetPatternList = True
    Exit Function
Err_Proc:
    Call asPutErrLog("afSelectTargetPatternList", Err.Description)
End Function



Public Function afUpdateConditionManage(vtypePgInfo As TYPE_PG_INFO _
                                    , vtypeTargetPattern As TYPE_PATTERN_DATA _
                                    , vstrSelectDate As String) As Boolean
'************************************************************************
'*  関数名    : Public Function afUpdateConditionManage
'*  機能概要  : FDB抽出条件管理マスタの最終更新日時を更新する
'*  引数　　　: vtypePgInfo     : PG情報
'*      　　　: vtypeTargetPattern : 抽出対象ﾊﾟﾀｰﾝのﾃﾞｰﾀ
'*      　　　: vstrSelectDate     : 最終抽出日時
'*  戻り値　　: True:成功 False:失敗
'*  備考      :
'*  更新履歴  : 2009/11/17 Ver 001 版数を001とする By 鈴木
'************************************************************************
    Dim xSql As String
    Dim xarrData() As String
    Dim xblnExists As Boolean
    
On Error GoTo Err_Proc
    
    afUpdateConditionManage = False
    
    '----------------------------------------------
    '　ASP起動の場合、処理を行わない
    '----------------------------------------------
    If Not vtypePgInfo.blnTaskStartFlg Then
        afUpdateConditionManage = True
        Exit Function
    End If
    
    '----------------------------------------------
    '　FDB抽出情報の登録・更新処理を行う
    '----------------------------------------------
    xSql = ""
    If vtypeTargetPattern.strFDBOutputPathOrigin = "" Then
        'M_FDB抽出条件管理が未登録の場合、登録処理を行う
        xSql = xSql & "INSERT INTO M_FDB抽出条件管理"
        xSql = xSql & "     ( 企業区分"
        xSql = xSql & "     , 企業CD"
        xSql = xSql & "     , FDB出力先ﾊﾟｽ"
        xSql = xSql & "     , 最終抽出日時"
        xSql = xSql & "     , 条件ﾌﾗｸﾞ"
        xSql = xSql & "     , ﾕｰｻﾞID"
        xSql = xSql & "     , 更新日付"
        xSql = xSql & ") VALUES ("
        xSql = xSql & "        " & vtypeTargetPattern.intDLUserKigyoKbn
        xSql = xSql & "     ,  " & vtypeTargetPattern.lngDLUserKigyoCd
        xSql = xSql & "     , '" & vtypeTargetPattern.strFDBOutputPath & "'"
        If vtypeTargetPattern.intOutputFormat = G_CON_OUT_FORMAT_FIX Then
            '定期の場合、抽出時刻を最終抽出時刻として登録
            xSql = xSql & "     , '" & vstrSelectDate & "'"
        Else
            '定期以外の場合、最小日時を登録
            xSql = xSql & "     , '0000/00/00 00:00:00'"
        End If
        xSql = xSql & "     ,  " & IIf(vtypeTargetPattern.blnAspitRegOnly, "1", "0")
        xSql = xSql & "     , '" & G_CON_PROGRAM_ID & "'"
        xSql = xSql & "     , '" & Format(Now(), "yyyy/mm/dd hh:nn:ss") & "'"
        xSql = xSql & ")"
    Else
        'M_FDB抽出条件管理が登録済みかつ定期の場合、最終抽出日時を更新
        If vtypeTargetPattern.intOutputFormat = G_CON_OUT_FORMAT_FIX Then
            xSql = xSql & "UPDATE M_FDB抽出条件管理"
            xSql = xSql & "   SET 最終抽出日時 = '" & vstrSelectDate & "'"
            xSql = xSql & "     , ﾕｰｻﾞID       = '" & G_CON_PROGRAM_ID & "'"
            xSql = xSql & "     , 更新日付     = '" & Format(Now(), "yyyy/mm/dd hh:nn:ss") & "'"
            xSql = xSql & " WHERE 企業区分     =  " & vtypeTargetPattern.intDLUserKigyoKbn
            xSql = xSql & "   AND 企業CD       =  " & vtypeTargetPattern.lngDLUserKigyoCd
            xSql = xSql & "   AND FDB出力先ﾊﾟｽ = '" & vtypeTargetPattern.strFDBOutputPathOrigin & "'"
        End If
    End If
    'SQL実行
    If (xSql <> "") Then
        If Not (afExecSql(xSql)) Then
            '========== エラーログ出力(TXT) ==========
            Call asPutDBErrLog("afUpdateConditionManage", xSql)
            Exit Function
        End If
    End If
    
    '正常終了
    afUpdateConditionManage = True
    Exit Function
Err_Proc:
    '========== エラーログ出力(TXT) ==========
    Call asPutErrLog("afUpdateConditionManage")
End Function




'■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■
'                           ﾀﾞｳﾝﾛｰﾄﾞ処理履歴設定
'■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■

Public Function afInsertDownloadHistory( _
        vtypePgInfo As TYPE_PG_INFO, _
        vtypeTargetPattern As TYPE_PATTERN_DATA) As Boolean
'************************************************************************
'*  関数名　　: Public Function afInsertDownloadHistory() AS Boolean
'*  版数　　　: 001
'*  機能概要　: ﾀﾞｳﾝﾛｰﾄﾞ履歴を登録する
'*  引数　　　: vtypePgInfo        : PG情報
'*      　　　: vtypeTargetPattern : 抽出対象ﾊﾟﾀｰﾝのﾃﾞｰﾀ
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴　: 2009/11/17 Ver 001 版数を001とする By 鈴木
'*            : 2010/12/03 Ver 002 出力指示日時の設定方法を変更 By 鈴木
'************************************************************************
    Dim xSql As String
    
On Error GoTo Err_Proc
    
    afInsertDownloadHistory = False
    
    '========== ログ出力(TXT) ==========
    Call asPutLog("afInsertDownloadHistory", "ﾀﾞｳﾝﾛｰﾄﾞ履歴登録処理開始")
    
    '登録
    xSql = ""
    xSql = xSql & "INSERT INTO FD_FDB商品情報ﾀﾞｳﾝﾛｰﾄﾞ履歴 ("
    xSql = xSql & "       企業区分"
    xSql = xSql & "     , 企業CD"
    xSql = xSql & "     , ﾊﾟﾀｰﾝID"
    xSql = xSql & "     , ﾊﾟﾀｰﾝ名"
    xSql = xSql & "     , ﾌｧｲﾙ形式"
    xSql = xSql & "     , 出力形式"
    xSql = xSql & "     , 出力日時"
    xSql = xSql & "     , 出力ﾌｧｲﾙ名"
    xSql = xSql & "     , 出力指示日時"
    xSql = xSql & "     , ﾕｰｻﾞID"
    xSql = xSql & "     , 更新日時"
    xSql = xSql & ") VALUES ("
    xSql = xSql & "        " & vtypeTargetPattern.intDLUserKigyoKbn
    xSql = xSql & "     ,  " & vtypeTargetPattern.lngDLUserKigyoCd
    xSql = xSql & "     ,  " & vtypeTargetPattern.lngPatternID
    xSql = xSql & "     , '" & vtypeTargetPattern.strPatternName & "'"
    xSql = xSql & "     ,  " & vtypeTargetPattern.intFileFormat
    xSql = xSql & "     ,  " & vtypeTargetPattern.intOutputFormat
    xSql = xSql & "     , '" & Format(Now(), "yyyy/mm/dd hh:nn:ss") & "'"
    xSql = xSql & "     , '" & vtypeTargetPattern.strOutputFileFullPath & "'"
    If vtypeTargetPattern.blnFlgWkData Then
        'ワークデータ(手動・自動)の場合
        xSql = xSql & "     , '" & vtypeTargetPattern.strCreateDate & "'"
        xSql = xSql & "     , '" & vtypeTargetPattern.strDLUserLogonId & "'"
    Else
        'マスタデータ(定期)の場合
        xSql = xSql & "     , '" & Format(Now(), "yyyy/mm/dd hh:nn:ss") & "'"
        xSql = xSql & "     , '" & G_CON_PROGRAM_ID & "'"
    End If
    xSql = xSql & "     , '" & Format(Now(), "yyyy/mm/dd hh:nn:ss") & "'"
    xSql = xSql & ")"
    If Not (afExecSql(xSql)) Then
        Call asPutDBErrLog("afInsertDownloadHistory", xSql)
        Exit Function
    End If
    
    '正常終了
    afInsertDownloadHistory = True
    Exit Function
Err_Proc:
    Call asPutErrLog("afInsertDownloadHistory", Err.Description)
End Function



'■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■
'                              FDB情報抽出
'■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■

Public Function afSelectWhereCondition(vtypeTargetPattern As TYPE_PATTERN_DATA _
                                    , ByRef rarrWhereConditionTbl() As String _
                                    , ByRef rintWhereConditionCnt_Maker As Integer _
                                    , ByRef rarrWhereConditionTbl_Maker() As String _
                                    , ByRef rintWhereConditionCnt_JICFS As Integer _
                                    , ByRef rarrWhereConditionTbl_JICFS() As String _
                                    , ByRef rintWhereConditionCnt_Allergen As Integer _
                                    , ByRef rarrWhereConditionTbl_Allergen() As String _
                                    , ByRef rintWhereConditionCnt_Chiku As Integer _
                                    , ByRef rarrWhereConditionTbl_Chiku() As String _
                                    , ByRef rintWhereConditionCnt_Gyotai As Integer _
                                    , ByRef rarrWhereConditionTbl_Gyotai() As String _
                                    , ByRef rintWhereConditionCnt_Tenpo As Integer _
                                    , ByRef rarrWhereConditionTbl_Tenpo() As String _
                                    , ByRef rintWhereConditionCnt_Bumon As Integer _
                                    , ByRef rarrWhereConditionTbl_Bumon() As String) As Boolean
'************************************************************************
'*  関数名　　: Public Function afSelectWhereCondition() AS Boolean
'*  版数　　　: 001
'*  機能概要　: 商品情報抽出時の条件を取得する
'*  引数      : vtypeTargetPattern             : DLﾊﾟﾀｰﾝ情報
'*            : rarrWhereConditionTbl          : 商品情報出力条件の一覧(OUT)
'*            : rintWhereConditionCnt_Maker    : 商品情報出力条件_ﾒｰｶｰの件数(OUT)
'*            : rarrWhereConditionTbl_Maker    : 商品情報出力条件_ﾒｰｶｰの一覧(OUT)
'*            : rintWhereConditionCnt_JICFS    : 商品情報出力条件_JICFSの件数(OUT)
'*            : rarrWhereConditionTbl_JICFS    : 商品情報出力条件_JICFSの一覧(OUT)
'*            : rintWhereConditionCnt_Allergen : 商品情報出力条件_ｱﾚﾙｹﾞﾝの件数(OUT)
'*            : rarrWhereConditionTbl_Allergen : 商品情報出力条件_ｱﾚﾙｹﾞﾝの一覧(OUT)
'*            : rintWhereConditionCnt_Chiku    : 商品情報出力条件_地区の件数(OUT)
'*            : rarrWhereConditionTbl_Chiku    : 商品情報出力条件_地区の一覧(OUT)
'*            : rintWhereConditionCnt_Gyotai   : 商品情報出力条件_業態の件数(OUT)
'*            : rarrWhereConditionTbl_Gyotai   : 商品情報出力条件_業態の一覧(OUT)
'*            : rintWhereConditionCnt_Tenpo    : 商品情報出力条件_店舗の件数(OUT)
'*            : rarrWhereConditionTbl_Tenpo    : 商品情報出力条件_店舗の一覧(OUT)
'*            : rintWhereConditionCnt_Bumon    : 商品情報出力条件_部門の件数(OUT)
'*            : rarrWhereConditionTbl_Bumon    : 商品情報出力条件_部門の一覧(OUT)
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴　: 2009/11/17 Ver 001 版数を001とする By 鈴木
'*            : Rev 14.7.29  食の安心２次対応 by 土井
'*            : Rev 20.11.27 No.165 食の安心情報サービスへのアレルゲン一覧表の機能追加（s-1037） by 鈴木
'************************************************************************
    Dim xSql As String
    
On Error GoTo Err_Proc
    
    afSelectWhereCondition = False
    
    '----------------------------------------------
    '　ワークデータではない場合、処理を抜ける
    '----------------------------------------------
    If Not vtypeTargetPattern.blnFlgWkData Then
        afSelectWhereCondition = True
        Exit Function
    End If
    
    '========== ログ出力(TXT) ==========
    Call asPutLog("afSelectWhereCondition", "商品情報抽出時の条件取得処理開始")
    
    '----------------------------------------------
    '　① WM_FDB商品情報出力条件から抽出条件を取得
    '----------------------------------------------
    xSql = ""
    xSql = xSql & "SELECT 企業CD"
    xSql = xSql & "     , 業者食材CDFROM"
    xSql = xSql & "     , 業者食材CDTO"
    xSql = xSql & "     , 業者食材名称"
    xSql = xSql & "     , 仕入先CD"
    xSql = xSql & "     , 大分類CD"
    xSql = xSql & "     , 企業食材CDFROM"
    xSql = xSql & "     , 企業食材CDTO"
    xSql = xSql & "     , 企業食材名称"
    xSql = xSql & "     , 商品関連付"
    xSql = xSql & "     , 自社登録商品"
    xSql = xSql & "     , 取扱終了食材"
    xSql = xSql & "     , ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞFROM"
    xSql = xSql & "     , ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞTO"
    xSql = xSql & "     , 共通商品ｺｰﾄﾞFROM"
    xSql = xSql & "     , 共通商品ｺｰﾄﾞTO"
    xSql = xSql & "     , 商品名称"
    xSql = xSql & "     , 商品名称条件"
    xSql = xSql & "     , 規格"
    xSql = xSql & "     , 規格条件"
    xSql = xSql & "     , ｱﾚﾙｹﾞﾝ情報"
    xSql = xSql & "     , ｱﾚﾙｹﾞﾝｺﾝﾀﾐ"
    xSql = xSql & "     , 原産国ｺｰﾄﾞ"
    xSql = xSql & "     , 原産国_曖昧"
    xSql = xSql & "     , 原産国条件"
    xSql = xSql & "     , 原材料"
    xSql = xSql & "     , 原材料条件"
    xSql = xSql & "     , 原材料原産地"
    xSql = xSql & "     , 原材料原産地条件"
    xSql = xSql & "     , 主原料の遺伝子組換"
    xSql = xSql & "     , 最終更新日付"
    xSql = xSql & "     , 必須項目_全て"
    xSql = xSql & "     , 必須項目_一部"
    xSql = xSql & "     , 必須項目_取引先"
    xSql = xSql & "     , 店舗区分"
    xSql = xSql & "     , 参照対象"
    xSql = xSql & "     , 取扱食材基準日"
    xSql = xSql & "     , 商品情報登録元_企業"
    xSql = xSql & "     , 商品情報登録元_仕入先"
    xSql = xSql & "     , 商品情報登録元_ﾒｰｶｰ"
    xSql = xSql & "     , IsNull(仕入実績期間区分, -1)"
    xSql = xSql & "     , IsNull(仕入実績期間From, '9999/99/99')"
    xSql = xSql & "     , IsNull(仕入実績期間To, '9999/99/99')"
    xSql = xSql & "  FROM WM_FDB商品情報出力条件"
    xSql = xSql & " WHERE SESSIONID = '" & vtypeTargetPattern.strSessionID & "'"
    xSql = xSql & "   AND 作成日時  = '" & vtypeTargetPattern.strCreateDate & "'"
    'SQL実行
    Select Case cDaoSel2Mem(xSql, rarrWhereConditionTbl())
        Case SQL_NG         '【ｴﾗｰ】
            Call asPutDBErrLog("afSelectWhereCondition", xSql)
            Exit Function
        Case SQL_DATA_NONE  '【ﾃﾞｰﾀなし】
            dbErrDescription = "WM_FDB商品情報出力条件にﾃﾞｰﾀが存在しません。"
            Exit Function
    End Select
    
    '----------------------------------------------
    '　② WM_FDB商品情報出力条件_ﾒｰｶｰから抽出条件を取得
    '----------------------------------------------
    xSql = ""
    xSql = xSql & "SELECT ﾒｰｶｰ名"
    xSql = xSql & "  FROM WM_FDB商品情報出力条件_ﾒｰｶｰ"
    xSql = xSql & " WHERE SESSIONID = '" & vtypeTargetPattern.strSessionID & "'"
    xSql = xSql & "   AND 作成日時  = '" & vtypeTargetPattern.strCreateDate & "'"
    'SQL実行
    Select Case cDaoSel2Mem(xSql, rarrWhereConditionTbl_Maker())
        Case SQL_NG         '【ｴﾗｰ】
            Call asPutDBErrLog("afSelectWhereCondition", xSql)
            Exit Function
        Case SQL_DATA_NONE  '【ﾃﾞｰﾀなし】
            rintWhereConditionCnt_Maker = 0
        Case SQL_SUCCESS    '【ﾃﾞｰﾀあり】
            rintWhereConditionCnt_Maker = UBound(rarrWhereConditionTbl_Maker, 2) + 1
    End Select
    
    '----------------------------------------------
    '　③ WM_FDB商品情報出力条件_JICFSから抽出条件を取得
    '----------------------------------------------
    xSql = ""
    xSql = xSql & "SELECT JICFS大分類CD"
    xSql = xSql & "     , JICFS中分類CD"
    xSql = xSql & "     , JICFS小分類CD"
    xSql = xSql & "     , JICFS細分類CD"
    xSql = xSql & "  FROM WM_FDB商品情報出力条件_JICFS"
    xSql = xSql & " WHERE SESSIONID = '" & vtypeTargetPattern.strSessionID & "'"
    xSql = xSql & "   AND 作成日時  = '" & vtypeTargetPattern.strCreateDate & "'"
    'SQL実行
    Select Case cDaoSel2Mem(xSql, rarrWhereConditionTbl_JICFS())
        Case SQL_NG         '【ｴﾗｰ】
            Call asPutDBErrLog("afSelectWhereCondition", xSql)
            Exit Function
        Case SQL_DATA_NONE  '【ﾃﾞｰﾀなし】
            rintWhereConditionCnt_JICFS = 0
        Case SQL_SUCCESS    '【ﾃﾞｰﾀあり】
            rintWhereConditionCnt_JICFS = UBound(rarrWhereConditionTbl_JICFS, 2) + 1
    End Select
    
    '----------------------------------------------
    '　④ WM_FDB商品情報出力条件_ｱﾚﾙｹﾞﾝから抽出条件を取得
    '----------------------------------------------
    xSql = ""
    xSql = xSql & "SELECT ｱﾚﾙｹﾞﾝ名"
    xSql = xSql & "  FROM WM_FDB商品情報出力条件_ｱﾚﾙｹﾞﾝ"
    xSql = xSql & " WHERE SESSIONID = '" & vtypeTargetPattern.strSessionID & "'"
    xSql = xSql & "   AND 作成日時  = '" & vtypeTargetPattern.strCreateDate & "'"
    'SQL実行
    Select Case cDaoSel2Mem(xSql, rarrWhereConditionTbl_Allergen())
        Case SQL_NG         '【ｴﾗｰ】
            Call asPutDBErrLog("afSelectWhereCondition", xSql)
            Exit Function
        Case SQL_DATA_NONE  '【ﾃﾞｰﾀなし】
            rintWhereConditionCnt_Allergen = 0
        Case SQL_SUCCESS    '【ﾃﾞｰﾀあり】
            rintWhereConditionCnt_Allergen = UBound(rarrWhereConditionTbl_Allergen, 2) + 1
    End Select
    
    '----------------------------------------------
    '　⑤ WM_FDB商品情報出力条件_地区から抽出条件を取得
    '----------------------------------------------
    xSql = ""
    xSql = xSql & "SELECT 地区CD"
    xSql = xSql & "  FROM WM_FDB商品情報出力条件_地区"
    xSql = xSql & " WHERE 作成日時  = '" & vtypeTargetPattern.strCreateDate & "'"
    xSql = xSql & "   AND SESSIONID = '" & vtypeTargetPattern.strSessionID & "'"
    'SQL実行
    Select Case cDaoSel2Mem(xSql, rarrWhereConditionTbl_Chiku())
        Case SQL_NG
            Call asPutDBErrLog("afSelectWhereCondition", xSql)
            Exit Function
        Case SQL_DATA_NONE
            rintWhereConditionCnt_Chiku = 0
        Case SQL_SUCCESS
            rintWhereConditionCnt_Chiku = UBound(rarrWhereConditionTbl_Chiku, 2) + 1
    End Select
    
    '----------------------------------------------
    '　⑥ WM_FDB商品情報出力条件_業態から抽出条件を取得
    '----------------------------------------------
    xSql = ""
    xSql = xSql & "SELECT 業態CD"
    xSql = xSql & "  FROM WM_FDB商品情報出力条件_業態"
    xSql = xSql & " WHERE 作成日時  = '" & vtypeTargetPattern.strCreateDate & "'"
    xSql = xSql & "   AND SESSIONID = '" & vtypeTargetPattern.strSessionID & "'"
    'SQL実行
    Select Case cDaoSel2Mem(xSql, rarrWhereConditionTbl_Gyotai())
        Case SQL_NG
            Call asPutDBErrLog("afSelectWhereCondition", xSql)
            Exit Function
        Case SQL_DATA_NONE
            rintWhereConditionCnt_Gyotai = 0
        Case SQL_SUCCESS
            rintWhereConditionCnt_Gyotai = UBound(rarrWhereConditionTbl_Gyotai, 2) + 1
    End Select
    
    '----------------------------------------------
    '　⑦ WM_FDB商品情報出力条件_店舗から抽出条件を取得
    '----------------------------------------------
    xSql = ""
    xSql = xSql & "SELECT 店舗CD"
    xSql = xSql & "  FROM WM_FDB商品情報出力条件_店舗"
    xSql = xSql & " WHERE 作成日時  = '" & vtypeTargetPattern.strCreateDate & "'"
    xSql = xSql & "   AND SESSIONID = '" & vtypeTargetPattern.strSessionID & "'"
    'SQL実行
    Select Case cDaoSel2Mem(xSql, rarrWhereConditionTbl_Tenpo())
        Case SQL_NG
            Call asPutDBErrLog("afSelectWhereCondition", xSql)
            Exit Function
        Case SQL_DATA_NONE
            rintWhereConditionCnt_Tenpo = 0
        Case SQL_SUCCESS
            rintWhereConditionCnt_Tenpo = UBound(rarrWhereConditionTbl_Tenpo, 2) + 1
    End Select
    
    '----------------------------------------------
    '　⑧ WM_FDB商品情報出力条件_部門から抽出条件を取得
    '----------------------------------------------
    xSql = ""
    xSql = xSql & "SELECT RIGHT('0000' + Convert(Varchar, 部門CD), 4) + 部門名称"
    xSql = xSql & "  FROM WM_FDB商品情報出力条件_部門"
    xSql = xSql & " WHERE 作成日時  = '" & vtypeTargetPattern.strCreateDate & "'"
    xSql = xSql & "   AND SESSIONID = '" & vtypeTargetPattern.strSessionID & "'"
    'SQL実行
    Select Case cDaoSel2Mem(xSql, rarrWhereConditionTbl_Bumon())
        Case SQL_NG
            Call asPutDBErrLog("afSelectWhereCondition", xSql)
            Exit Function
        Case SQL_DATA_NONE
            rintWhereConditionCnt_Bumon = 0
        Case SQL_SUCCESS
            rintWhereConditionCnt_Bumon = UBound(rarrWhereConditionTbl_Bumon, 2) + 1
    End Select
    
    '正常終了
    afSelectWhereCondition = True
    Exit Function
Err_Proc:
    Call asPutErrLog("afSelectWhereCondition", Err.Description)
End Function


Public Function afDeleteWkFDBData(vstrSessionId As String, vstrCreateData As String) As Boolean
'************************************************************************
'*  関数名    : Public Function afDeleteWkFDBData
'*  機能概要  : WK_商品情報の対象ﾃﾞｰﾀを削除する
'*  引数　　　: vstrSessionId  : 削除対象ｾｯｼｮﾝID
'*      　　　: vstrCreateData : 削除対象作成日時
'*  戻り値　　: True:成功 False:失敗
'*  備考      :
'*  更新履歴  : 2009/11/17 Ver 001 版数を001とする By 鈴木
'************************************************************************
    Dim xSql As String
    
On Error GoTo Err_Proc
    
    afDeleteWkFDBData = False
    
    xSql = ""
    xSql = xSql & "DELETE "
    xSql = xSql & "  FROM WM_FDB商品情報"
    xSql = xSql & " WHERE SESSIONID = '" & vstrSessionId & "'"
    xSql = xSql & "   AND 作成日時  = '" & vstrCreateData & "'"
    'SQL実行
    If Not (afExecSql(xSql)) Then
        '========== エラーログ出力(TXT) ==========
        Call asPutDBErrLog("afDeleteWkFDBData", xSql)
        Exit Function
    End If
    
    '正常終了
    afDeleteWkFDBData = True
    Exit Function
Err_Proc:
    '========== エラーログ出力(TXT) ==========
    Call asPutErrLog("afDeleteWkFDBData")
End Function


Public Function afInsertSearchWkFDBData(vintMode As Integer, _
                                    vtypePgInfo As TYPE_PG_INFO, _
                                    vtypeTargetPattern As TYPE_PATTERN_DATA, _
                                    varrWhereConditionTbl() As String, _
                                    vintWhereConditionCnt_Maker As Integer, _
                                    varrWhereConditionTbl_Maker() As String, _
                                    vintWhereConditionCnt_JICFS As Integer, _
                                    varrWhereConditionTbl_JICFS() As String, _
                                    vintWhereConditionCnt_Allergen As Integer, _
                                    varrWhereConditionTbl_Allergen() As String, _
                                    vintWhereConditionCnt_Chiku As Integer, _
                                    varrWhereConditionTbl_Chiku() As String, _
                                    vintWhereConditionCnt_Gyotai As Integer, _
                                    varrWhereConditionTbl_Gyotai() As String, _
                                    vintWhereConditionCnt_Tenpo As Integer, _
                                    varrWhereConditionTbl_Tenpo() As String, _
                                    vintWhereConditionCnt_Bumon As Integer, _
                                    varrWhereConditionTbl_Bumon() As String) As Boolean
'************************************************************************
'*  関数名    : Public Function afInsertSearchWkFDBData As Boolean
'*  機能概要  : ワークの抽出対象商品一覧と抽出条件を元に商品の絞込みを行う
'*  引数　　　: vintMode                       : モード変数(2:仕入先 3:企業(卸/ﾒｰｶｰ登録商品) 4:企業(企業登録商品) 6:ﾒｰｶｰ)
'*      　　　: vtypePgInfo                    : PG情報
'*      　　　: vtypeTargetPattern             : DLﾊﾟﾀｰﾝ情報
'*      　　　: varrWhereConditionTbl          : 検索条件
'*  　　    　: vintWhereConditionCnt_Maker    : 商品情報出力条件_ﾒｰｶｰの件数
'*  　　    　: varrWhereConditionTbl_Maker    : 商品情報出力条件_ﾒｰｶｰの一覧
'*  　　    　: vintWhereConditionCnt_JICFS    : 商品情報出力条件_JICFSの件数
'*  　　    　: varrWhereConditionTbl_JICFS    : 商品情報出力条件_JICFSの一覧
'*  　　    　: vintWhereConditionCnt_Allergen : 商品情報出力条件_ｱﾚﾙｹﾞﾝの件数
'*  　　    　: varrWhereConditionTbl_Allergen : 商品情報出力条件_ｱﾚﾙｹﾞﾝの一覧
'*            : vintWhereConditionCnt_Chiku    : 商品情報出力条件_地区の件数
'*            : varrWhereConditionTbl_Chiku    : 商品情報出力条件_地区の一覧
'*            : vintWhereConditionCnt_Gyotai   : 商品情報出力条件_業態の件数
'*            : varrWhereConditionTbl_Gyotai   : 商品情報出力条件_業態の一覧
'*            : vintWhereConditionCnt_Tenpo    : 商品情報出力条件_店舗の件数
'*            : varrWhereConditionTbl_Tenpo    : 商品情報出力条件_店舗の一覧
'*            : vintWhereConditionCnt_Bumon    : 商品情報出力条件_部門の件数
'*            : varrWhereConditionTbl_Bumon    : 商品情報出力条件_部門の一覧
'*  戻り値　　: True:成功 False:失敗
'*  備考      :
'*  更新履歴  : 2009/11/17 Ver 001 版数を001とする By 鈴木
'*  　　　　  : 2010/09/16 Ver 002 PB/NB公開設定 By 樋野
'*  　　　　　: 2012/01/30 Ver 003 速度アップのためワークテーブルへの中間データ登録を廃止しサブクエリ化 By 酒匂
'*            : Rev 12.11.9  JICFSの条件が効いていない不具合を修正 By 田坂
'*            : Rev 14.7.29  食の安心２次対応 by 土井
'*            : Rev 20.11.27 No.165 食の安心情報サービスへのアレルゲン一覧表の機能追加（s-1037） by 鈴木
'************************************************************************
    Dim xSql As String
    Dim xSqlTemp As String
    Dim xIdx As Integer
    Dim xarrTemp() As String
    Dim xintMustItemCnt As Integer
    Dim xarrMustItemTbl() As String
    Dim xblnFinet As Boolean
    Dim xstrFcKbn As String
    
    '【TODO】抽出SQLの記載を追加
    
On Error GoTo Err_Proc
    
    afInsertSearchWkFDBData = False
    
    '企業(卸/ﾒｰｶｰ登録商品)の場合で自社登録商品ﾌﾗｸﾞが立っている場合、以降の処理を行わない
    If vintMode = 3 And vtypeTargetPattern.blnFlgWkData Then
        'Rev 14.7.29 edit
        '商品情報登録元_企業のみ"1"がたっている場合、以降の処理を行わない
        'If Trim(varrWhereConditionTbl(G_CON_WHERE_SELF_REGIST, 0)) = "1" Then
        If Trim(varrWhereConditionTbl(G_CON_WHERE_INPUT_KIGYO, 0)) = "1" And _
            Trim(varrWhereConditionTbl(G_CON_WHERE_INPUT_SHIIRESAKI, 0)) = "0" And _
            Trim(varrWhereConditionTbl(G_CON_WHERE_INPUT_MAKER, 0)) = "0" Then
            afInsertSearchWkFDBData = True
            Exit Function
        End If
    End If
    
    '----------------------------------------------
    '　必須項目の一覧を取得
    '----------------------------------------------
    xintMustItemCnt = 0
    xSql = ""
    xSql = xSql & "SELECT DISTINCT"
    xSql = xSql & "       CASE WHEN M_FDBﾏｽﾀ項目名管理.登録ﾃｰﾌﾞﾙ名='M_FDB商品情報_ｱﾚﾙｹﾞﾝ他_特定ﾕｰｻﾞ専用'"
    xSql = xSql & "            THEN 'M_FDB商品情報_ｱﾚﾙｹﾞﾝ他'"
    xSql = xSql & "            ELSE M_FDBﾏｽﾀ項目名管理.登録ﾃｰﾌﾞﾙ名 END "
    xSql = xSql & "    + '.[' + M_FDBﾏｽﾀ項目名管理.項目名 + ']'"
    xSql = xSql & "     , M_FDBﾏｽﾀ項目名管理.型区分"
    xSql = xSql & "     , IsNull(M_FDBﾏｽﾀ項目名管理.未入力値, ' ')"
    xSql = xSql & "  FROM WM_FDB商品情報条件設定_項目設定_DL用"
    xSql = xSql & "  LEFT JOIN"
    xSql = xSql & "        (SELECT *"
    xSql = xSql & "              FROM M_FDBﾏｽﾀ項目名管理 WITH(NOLOCK) "
    xSql = xSql & "              UNION ALL "
    xSql = xSql & "              SELECT *"
    xSql = xSql & "              FROM M_FDBﾏｽﾀ項目名管理_特定ﾕｰｻﾞ専用 WITH(NOLOCK) "
    xSql = xSql & "              WHERE EXISTS"
    xSql = xSql & "               (SELECT *"
    xSql = xSql & "                  FROM MNT_FDB特定ﾕｰｻﾞ WITH(NOLOCK)"
    xSql = xSql & "                 WHERE 利用者区分 = " & vtypeTargetPattern.intDLUserKigyoKbn
    xSql = xSql & "                   AND 企業CD = " & vtypeTargetPattern.lngDLUserKigyoCd
    xSql = xSql & "               )"
    xSql = xSql & "        ) AS M_FDBﾏｽﾀ項目名管理"
    xSql = xSql & "    ON WM_FDB商品情報条件設定_項目設定_DL用.ﾏｽﾀ識別CD  = M_FDBﾏｽﾀ項目名管理.ﾏｽﾀ識別CD"
    xSql = xSql & "   AND WM_FDB商品情報条件設定_項目設定_DL用.項目連番   = M_FDBﾏｽﾀ項目名管理.項目連番"
    xSql = xSql & " WHERE WM_FDB商品情報条件設定_項目設定_DL用.SESSIONID = '" & vtypeTargetPattern.strSessionID & "'"
    xSql = xSql & "   AND WM_FDB商品情報条件設定_項目設定_DL用.作成日時  = '" & vtypeTargetPattern.strCreateDate & "'"
    'SQL実行
    Select Case cDaoSel2Mem(xSql, xarrMustItemTbl())
        Case SQL_NG         '【ｴﾗｰ】
            Call asPutDBErrLog("afInsertSearchWkFDBData", xSql)
            Exit Function
        Case SQL_DATA_NONE  '【ﾃﾞｰﾀなし】
            '処理無し
        Case SQL_SUCCESS    '【ﾃﾞｰﾀあり】
            xintMustItemCnt = UBound(xarrMustItemTbl, 2) + 1
    End Select
    
    
    '----------------------------------------------
    '　SQL作成に必要なデータを取得 ⇒ DL者がファイネットに参加しているかどうか
    '----------------------------------------------
    Select Case vintMode '（仕入先or企業の場合のみ）
    Case 2, 3, 4
        Select Case vintMode
        Case 3, 4 '（企業）
            xSql = ""
            xSql = xSql & "SELECT 企業CD"
            xSql = xSql & "  FROM M_企業修正 WITH(NOLOCK)"
            xSql = xSql & " WHERE 企業CD = " & vtypeTargetPattern.lngDLUserKigyoCd
            xSql = xSql & "   AND FDB加入区分 = 1"
        Case 2    '（仕入先）
            xSql = ""
            xSql = xSql & "SELECT 仕入先CD"
            xSql = xSql & "  FROM M_仕入先 WITH(NOLOCK)"
            xSql = xSql & " WHERE 仕入先CD = " & vtypeTargetPattern.lngDLUserKigyoCd
            xSql = xSql & "   AND FINET使用区分 = 1"
        End Select
        'SQL実行
        Select Case cDaoSel2Mem(xSql, xarrTemp())
            Case SQL_NG
                'エラー
                Call asPutDBErrLog("afInsertSearchWkFDBData", xSql)
                Exit Function
            Case SQL_DATA_NONE
                'データ無し ⇒ FINET不参加
                xblnFinet = False
            Case SQL_SUCCESS
                'データ有り ⇒ Finet参加
                xblnFinet = True
        End Select
     End Select
     
    '----------------------------------------------
    '　SQL作成に必要なデータを取得 ⇒ 店舗ﾕｰｻﾞが要求したﾀﾞｳﾝﾛｰﾄﾞの場合、店舗のFC区分を取得
    '----------------------------------------------
     xstrFcKbn = ""
     Select Case vintMode ' （企業の場合のみ）
     Case 3, 4
        If vtypeTargetPattern.blnFlgWkData And (vtypeTargetPattern.intDLUserKigyoKbn = 4) Then
            xSql = ""
            xSql = xSql & "SELECT 真FC区分"
            xSql = xSql & "  FROM M_店舗"
            xSql = xSql & " WHERE 企業CD = " & vtypeTargetPattern.lngDLUserKigyoCd
            xSql = xSql & "   AND 店舗CD = " & vtypeTargetPattern.intDLUserTenpoCd
            'SQL実行
            Select Case cDaoSel2Mem(xSql, xarrTemp())
                Case SQL_NG
                    'エラー
                    Call asPutDBErrLog("afInsertSearchWkFDBData", xSql)
                    Exit Function
                Case SQL_DATA_NONE
                    'データ無し
                Case SQL_SUCCESS
                    'データ有り
                    xstrFcKbn = xarrTemp(0, 0)
            End Select
        End If
    End Select
    
    '----------------------------------------------
    '　ワークの作成を行う
    '----------------------------------------------
    If Not vtypeTargetPattern.blnFlgWkData Then
    'マスタからのパターン
        '◆◇◆◇◆◇◆↓INSERT句↓◆◇◆◇◆◇◆
        xSql = afGetSqlInsertWkFDBData()    '←【共通】INSERT文
        '◆◇◆◇◆◇◆↓SELECT句↓◆◇◆◇◆◇◆
         Select Case vintMode
            Case 2:  '仕入先
                xSql = xSql & afGetSqlSubQuery_Shiire(vtypePgInfo, vtypeTargetPattern, varrWhereConditionTbl, xblnFinet)
            Case 3:  '企業(卸/ﾒｰｶｰ登録商品)
                xSql = xSql & afGetSqlSubQuery_Kigyo(vtypePgInfo, vtypeTargetPattern, varrWhereConditionTbl, xblnFinet, xstrFcKbn)
            Case 4:  '企業(企業登録商品)
                xSql = xSql & afGetSqlSubQuery_KigyoSelfRegist(vtypePgInfo, vtypeTargetPattern, varrWhereConditionTbl, xblnFinet, xstrFcKbn)
            Case 6:  'メーカー
                xSql = xSql & afGetSqlSubQuery_Maker(vtypePgInfo, vtypeTargetPattern, varrWhereConditionTbl)
        End Select
    Else
    'ワークからのパターン
        '◆◇◆◇◆◇◆↓INSERT句↓◆◇◆◇◆◇◆
        xSql = afGetSqlInsertWkFDBData()    '←【共通】INSERT文
        '◆◇◆◇◆◇◆↓SELECT句↓◆◇◆◇◆◇◆
        xSql = xSql & "SELECT DISTINCT"
        xSql = xSql & "       WM_FDB商品情報.SESSIONID"
        xSql = xSql & "     , '" & vtypeTargetPattern.strSearchedWkCreateDate & "'"
        xSql = xSql & "     , WM_FDB商品情報.業者食材CD"
        xSql = xSql & "     , WM_FDB商品情報.業者食材名称"
        xSql = xSql & "     , WM_FDB商品情報.業者CD"
        xSql = xSql & "     , WM_FDB商品情報.業者名称"
        xSql = xSql & "     , WM_FDB商品情報.商品情報業者CD"
        xSql = xSql & "     , WM_FDB商品情報.メーカーコード"
        xSql = xSql & "     , WM_FDB商品情報.メーカープライベートコード"
        xSql = xSql & "     , WM_FDB商品情報.共通商品コード"
        xSql = xSql & "     , WM_FDB商品情報.メーカー名"
        xSql = xSql & "     , WM_FDB商品情報.商品名"
        xSql = xSql & "     , WM_FDB商品情報.JICFS名称"
    '    xSql = xSql & "     , WM_FDB商品情報.希望小売価格"
        xSql = xSql & "     , M_FDB商品情報_価格他.メーカー希望小売価格"
        xSql = xSql & "     , WM_FDB商品情報.内容量"
        xSql = xSql & "     , WM_FDB商品情報.内容量単位 "
        xSql = xSql & "     , WM_FDB商品情報.発売日"
        xSql = xSql & "     , WM_FDB商品情報.最新更新日付"
        xSql = xSql & "     , WM_FDB商品情報.FDBFLG"
        xSql = xSql & "     , WM_FDB商品情報.画像ﾌｧｲﾙ業者CD"
        xSql = xSql & "     , WM_FDB商品情報.画像ﾌｧｲﾙﾌﾗｸﾞ"
        xSql = xSql & "     , WM_FDB商品情報.企業登録ﾌﾗｸﾞ"
        xSql = xSql & "     , NULL"
        xSql = xSql & "     , NULL"
        xSql = xSql & "     , NULL"
        xSql = xSql & "     , NULL"
        xSql = xSql & "     , WM_FDB商品情報.品質非公開ﾌﾗｸﾞ"
        xSql = xSql & "     , WM_FDB商品情報.価格非公開ﾌﾗｸﾞ"
        xSql = xSql & "     , WM_FDB商品情報.[PB/NB分類コード]"   'Ins 10.09.16
        '◆◇◆◇◆◇◆↓From句↓◆◇◆◇◆◇◆
        'xSql = xSql & "  FROM WM_FDB商品情報 WITH(NOLOCK)"  '12.1.30 中間ワーク登録→サブクエリに変更
        xSql = xSql & "  FROM ("
        '処理対象ﾊﾟﾀｰﾝの企業区分別にサブクエリ取得
        Select Case vintMode
            Case 2:  '仕入先
                xSql = xSql & afGetSqlSubQuery_Shiire(vtypePgInfo, vtypeTargetPattern, varrWhereConditionTbl, xblnFinet)
            Case 3:  '企業(卸/ﾒｰｶｰ登録商品)
                xSql = xSql & afGetSqlSubQuery_Kigyo(vtypePgInfo, vtypeTargetPattern, varrWhereConditionTbl, xblnFinet, xstrFcKbn)
            Case 4:  '企業(企業登録商品)
                xSql = xSql & afGetSqlSubQuery_KigyoSelfRegist(vtypePgInfo, vtypeTargetPattern, varrWhereConditionTbl, xblnFinet, xstrFcKbn)
            Case 6:  'メーカー
                xSql = xSql & afGetSqlSubQuery_Maker(vtypePgInfo, vtypeTargetPattern, varrWhereConditionTbl)
        End Select
            xSql = xSql & "  ) AS WM_FDB商品情報 "
        'WM_FDB商品情報とM_FDB商品情報_商品基本他の関連付けSQLを取得
        xSql = xSql & afGetSqlJoinWkToFoodInfo(vintMode, vtypeTargetPattern.lngDLUserKigyoCd)
        '【共通】M_FDB商品情報_商品基本他とその他の商品情報保持テーブルとの関連付けSQLを取得
        xSql = xSql & afGetSqlJoinSearchFdbInfo(IIf(vintMode <> 4, 0, 1), vtypeTargetPattern)
        '◆◇◆◇◆◇◆↓Where句↓◆◇◆◇◆◇◆
        xSql = xSql & " WHERE WM_FDB商品情報.SESSIONID = '" & vtypeTargetPattern.strWkSessionId & "'"
        xSql = xSql & "   AND WM_FDB商品情報.作成日時  = '" & vtypeTargetPattern.strWkCreateDate & "'"
        If vintMode <> 4 Then
            xSql = xSql & "   AND WM_FDB商品情報.企業登録ﾌﾗｸﾞ = 0"
        Else
            xSql = xSql & "   AND WM_FDB商品情報.企業登録ﾌﾗｸﾞ = 1"
        End If
        
        '▽ 業者食材名称
        Dim xstrTxtGFoodName As String
        xstrTxtGFoodName = Trim(varrWhereConditionTbl(G_CON_WHERE_GFOOD_NAME, 0))
        xSql = xSql & afGetSearchSql_GFoodName(xstrTxtGFoodName)
        '▽ 企業食材名称
        Dim xstrTxtShokuzaiName As String
        xstrTxtShokuzaiName = Trim(varrWhereConditionTbl(G_CON_WHERE_KFOOD_NAME, 0))
        xSql = xSql & afGetSearchSql_ShokuzaiName(xstrTxtShokuzaiName)
        '▽ 商品名称
        Dim xstrTxtShohinName As String
        Dim xstrRdoShohinName As String
        xstrTxtShohinName = Trim(varrWhereConditionTbl(G_CON_WHERE_GOODS_NAME, 0))
        xstrRdoShohinName = Trim(varrWhereConditionTbl(G_CON_WHERE_GOODS_NAME_KBN, 0))
        xSql = xSql & afGetSearchSql_ShohinName(xstrTxtShohinName, xstrRdoShohinName)
        '▽ 規格
        Dim xstrTxtKikaku As String
        Dim xstrRdoKikaku As String
        xstrTxtKikaku = Trim(varrWhereConditionTbl(G_CON_WHERE_KIKAKU, 0))
        xstrRdoKikaku = Trim(varrWhereConditionTbl(G_CON_WHERE_KIKAKU_KBN, 0))
        xSql = xSql & afGetSearchSql_Kikaku(xstrTxtKikaku, xstrRdoKikaku)
        '▽ メーカー名
        If vintWhereConditionCnt_Maker <> 0 Then
            Dim xstrMakerName As String
            xstrMakerName = afArrayToCsv(varrWhereConditionTbl_Maker)
            xSql = xSql & afGetSearchSql_MakerName(xstrMakerName)
        End If
        '▽ JICFSカテゴリ
        If vintWhereConditionCnt_JICFS <> 0 Then
            Dim xstrJicfs As String
            For xIdx = 0 To UBound(varrWhereConditionTbl_JICFS, 2)
                If xIdx <> 0 Then
                    xstrJicfs = xstrJicfs & ","
                End If
                '大分類CD
                xstrJicfs = xstrJicfs & varrWhereConditionTbl_JICFS(G_CON_WHERE_JICFS_LARGE_CD, xIdx)
                '中分類CD
                If CInt(varrWhereConditionTbl_JICFS(G_CON_WHERE_JICFS_MIDDLE_CD, xIdx)) <> 0 Then
                    xstrJicfs = xstrJicfs & varrWhereConditionTbl_JICFS(G_CON_WHERE_JICFS_MIDDLE_CD, xIdx)
                End If
                '小分類CD
                If CInt(varrWhereConditionTbl_JICFS(G_CON_WHERE_JICFS_SMALL_CD, xIdx)) <> 0 Then
                    xstrJicfs = xstrJicfs & varrWhereConditionTbl_JICFS(G_CON_WHERE_JICFS_SMALL_CD, xIdx)
                End If
                '細分類CD
                If CInt(varrWhereConditionTbl_JICFS(G_CON_WHERE_JICFS_SUB_CD, xIdx)) <> 0 Then
                    xstrJicfs = xstrJicfs & varrWhereConditionTbl_JICFS(G_CON_WHERE_JICFS_SUB_CD, xIdx)
                End If
            Next
            xSql = xSql & afGetSearchSql_Jicfs(xstrJicfs)
        End If
        '▽ アレルゲン
        If vintWhereConditionCnt_Allergen <> 0 Then
            Dim xstrSelAllergen As String
            Dim xstrChkAllergen As String
            Dim xstrChkContami As String
            xstrSelAllergen = Trim(varrWhereConditionTbl(G_CON_WHERE_ALLERGEN_INFO, 0))
            xstrChkAllergen = afArrayToCsv(varrWhereConditionTbl_Allergen)
            xstrChkContami = Trim(varrWhereConditionTbl(G_CON_WHERE_ALLERGEN_CON, 0))
            xSql = xSql & afGetSearchSql_Allergen(xstrSelAllergen, xstrChkAllergen, xstrChkContami)
        End If
        '▽ 原産国
        Dim xstrSelGensanCu As String
        Dim xstrTxtGensanCu As String
        Dim xstrRdoGensanCu As String
        xstrSelGensanCu = Trim(varrWhereConditionTbl(G_CON_WHERE_GEN_KUNI_CD, 0))
        xstrTxtGensanCu = Trim(varrWhereConditionTbl(G_CON_WHERE_GEN_KUNI_TXT, 0))
        xstrRdoGensanCu = Trim(varrWhereConditionTbl(G_CON_WHERE_GEN_KUNI_KBN, 0))
        xSql = xSql & afGetSearchSql_GensanCu(xstrSelGensanCu, xstrTxtGensanCu, xstrRdoGensanCu, vtypeTargetPattern)
        '▽ 原材料
        Dim xstrTxtGenzairyo As String
        Dim xstrRdoGenzairyo As String
        xstrTxtGenzairyo = Trim(varrWhereConditionTbl(G_CON_WHERE_GEN_RYOU_TXT, 0))
        xstrRdoGenzairyo = Trim(varrWhereConditionTbl(G_CON_WHERE_GEN_RYOU_KBN, 0))
        xSql = xSql & afGetSearchSql_Genzairyo(xstrTxtGenzairyo, xstrRdoGenzairyo)
        '▽ 原材料原産地
        Dim xstrTxtGenzairyoGensanCu As String
        Dim xstrRdoGenzairyoGensanCu As String
        xstrTxtGenzairyoGensanCu = Trim(varrWhereConditionTbl(G_CON_WHERE_GEN_SANTI_TXT, 0))
        xstrRdoGenzairyoGensanCu = Trim(varrWhereConditionTbl(G_CON_WHERE_GEN_SANTI_KBN, 0))
        xSql = xSql & afGetSearchSql_GenzairyoGensanCu(xstrTxtGenzairyoGensanCu, xstrRdoGenzairyoGensanCu)
        '▽ 主原料
        Dim xstrSelShgenryo As String
        xstrSelShgenryo = Trim(varrWhereConditionTbl(G_CON_WHERE_GENE_KBN, 0))
        xSql = xSql & afGetSearchSql_Shgenryo(xstrSelShgenryo)
        '▽ 最終更新日付
        Dim xstrTxtLastUpdateDate As String
        xstrTxtLastUpdateDate = Trim(varrWhereConditionTbl(G_CON_WHERE_LAST_UPDATE, 0))
        xSql = xSql & afGetSearchSql_LastUpdateDate(xstrTxtLastUpdateDate)
        '▽ 必須項目絞込
        Dim vstrChkMustItemInputed As String
        Dim vstrChkMustItemUnInputed As String
        vstrChkMustItemInputed = Trim(varrWhereConditionTbl(G_CON_WHERE_MUST_ITEM_ALL, 0))
        vstrChkMustItemUnInputed = Trim(varrWhereConditionTbl(G_CON_WHERE_MUST_ITEM_PART, 0))
        xSql = xSql & afGetSearchSql_MustItem(vstrChkMustItemInputed, vstrChkMustItemUnInputed, xintMustItemCnt, xarrMustItemTbl)
        '▽ 仕入実績
        xSql = xSql & afGetSearchSql_ShiireJisseki("VM_企業業者食材一覧", _
                                    varrWhereConditionTbl, _
                                    vintWhereConditionCnt_Chiku, _
                                    varrWhereConditionTbl_Chiku, _
                                    vintWhereConditionCnt_Gyotai, _
                                    varrWhereConditionTbl_Gyotai, _
                                    vintWhereConditionCnt_Tenpo, _
                                    varrWhereConditionTbl_Tenpo, _
                                    vintWhereConditionCnt_Bumon, _
                                    varrWhereConditionTbl_Bumon)
    End If
    
    Call asPutLog("afInsertSearchWkFDBData", xSql)

    '----------------------------------------------
    '　SQL実行
    '----------------------------------------------
    If Not (afExecSql(xSql)) Then
        Call asPutDBErrLog("afInsertSearchWkFDBData", xSql)
        Exit Function
    End If
    
    '正常終了
    afInsertSearchWkFDBData = True
    Exit Function
Err_Proc:
    '========== エラーログ出力(TXT) ==========
    Call asPutErrLog("afInsertSearchWkFDBData")
End Function


Public Function afInsertSearchWkFoodData(vtypePgInfo As TYPE_PG_INFO, _
                                        vtypeTargetPattern As TYPE_PATTERN_DATA, _
                                        varrWhereConditionTbl() As String, _
                                        vintWhereConditionCnt_Chiku As Integer, _
                                        varrWhereConditionTbl_Chiku() As String, _
                                        vintWhereConditionCnt_Gyotai As Integer, _
                                        varrWhereConditionTbl_Gyotai() As String, _
                                        vintWhereConditionCnt_Tenpo As Integer, _
                                        varrWhereConditionTbl_Tenpo() As String, _
                                        vintWhereConditionCnt_Bumon As Integer, _
                                        varrWhereConditionTbl_Bumon() As String) As Boolean
'************************************************************************
'*  関数名    : Public Function afInsertSearchWkFoodData As Boolean
'*  機能概要  : 抽出条件を元に食材の絞込みを行う
'*  引数      : vtypePgInfo                    : PG情報
'*            : vtypeTargetPattern             : DLﾊﾟﾀｰﾝ情報
'*            : varrWhereConditionTbl          : 検索条件
'*            : vintWhereConditionCnt_Chiku    : 商品情報出力条件_地区の件数
'*            : varrWhereConditionTbl_Chiku()  : 商品情報出力条件_地区の一覧
'*            : vintWhereConditionCnt_Gyotai   : 商品情報出力条件_業態の件数
'*            : varrWhereConditionTbl_Gyotai() : 商品情報出力条件_業態の一覧
'*            : vintWhereConditionCnt_Tenpo    : 商品情報出力条件_店舗の件数
'*            : varrWhereConditionTbl_Tenpo()  : 商品情報出力条件_店舗の一覧
'*            : vintWhereConditionCnt_Bumon    : 商品情報出力条件_部門の件数
'*            : varrWhereConditionTbl_Bumon()  : 商品情報出力条件_部門の一覧
'*  戻り値    : True:成功 False:失敗
'*  備考      :
'*  更新履歴  : Rev 14.7.29  食の安心２次対応 by 土井
'************************************************************************
    Dim xSql As String
    Dim xSqlTemp As String
    Dim xIdx As Integer
    Dim xarrTemp() As String
    
On Error GoTo Err_Proc
    
    afInsertSearchWkFoodData = False
    
    '----------------------------------------------
    '　ワークの作成を行う（画面指定時のみ）
    '----------------------------------------------
    If vtypeTargetPattern.blnFlgWkData Then
        '◆◇◆◇◆◇◆↓INSERT句↓◆◇◆◇◆◇◆
        'xSql = afGetSqlInsertWkFDBData()    '←【共通】INSERT文
        '◆◇◆◇◆◇◆↓SELECT句↓◆◇◆◇◆◇◆
        Select Case varrWhereConditionTbl(G_CON_WHERE_COM_TYPE, 0)
            Case 2:  '仕入先
                xSql = afGetSqlInsertWkFDBData2()    '←【共通】INSERT文
                xSql = xSql & afGetSqlSubQueryFood_Shiire(vtypePgInfo, _
                                                        vtypeTargetPattern, _
                                                        varrWhereConditionTbl)
            Case 3:  '企業
                xSql = afGetSqlInsertWkFDBData()    '←【共通】INSERT文
                xSql = xSql & afGetSqlSubQueryFood_Kigyo(vtypePgInfo, _
                                                        vtypeTargetPattern, _
                                                        varrWhereConditionTbl, _
                                                        vintWhereConditionCnt_Chiku, _
                                                        varrWhereConditionTbl_Chiku, _
                                                        vintWhereConditionCnt_Gyotai, _
                                                        varrWhereConditionTbl_Gyotai, _
                                                        vintWhereConditionCnt_Tenpo, _
                                                        varrWhereConditionTbl_Tenpo, _
                                                        vintWhereConditionCnt_Bumon, _
                                                        varrWhereConditionTbl_Bumon)
            Case 4:  '店舗
                xSql = afGetSqlInsertWkFDBData()    '←【共通】INSERT文
                xSql = xSql & afGetSqlSubQueryFood_Tenpo(vtypePgInfo, _
                                                        vtypeTargetPattern, _
                                                        varrWhereConditionTbl, _
                                                        vintWhereConditionCnt_Chiku, _
                                                        varrWhereConditionTbl_Chiku, _
                                                        vintWhereConditionCnt_Gyotai, _
                                                        varrWhereConditionTbl_Gyotai, _
                                                        vintWhereConditionCnt_Tenpo, _
                                                        varrWhereConditionTbl_Tenpo, _
                                                        vintWhereConditionCnt_Bumon, _
                                                        varrWhereConditionTbl_Bumon )
        End Select
        Call asPutLog("afInsertSearchWkFoodData", xSql)

        '----------------------------------------------
        '　SQL実行
        '----------------------------------------------
        If Not (afExecSql(xSql)) Then
            Call asPutDBErrLog("afInsertSearchWkFoodData", xSql)
            Exit Function
        End If
    
    End If
    
    '正常終了
    afInsertSearchWkFoodData = True
    Exit Function
Err_Proc:
    '========== エラーログ出力(TXT) ==========
    Call asPutErrLog("afInsertSearchWkFoodData")
End Function


Public Function afDeleteWkFoodData(vstrSessionId As String _
                                , vstrCreateData As String) As Boolean
'************************************************************************
'*  関数名    : Public Function afDeleteWkFoodData As Boolean
'*  機能概要  : 不要
'*  引数　　　: vstrSessionId  : セッションID
'*      　　　: vstrCreateData : 作成日時
'*  戻り値　　: True:成功 False:失敗
'*  備考      :
'*  更新履歴  : Rev 14.7.29　食の安心２次対応 by 土井
'************************************************************************
    Dim xSql As String
    
On Error GoTo Err_Proc
    
    afDeleteWkFoodData = False
    
    xSql = ""
    xSql = xSql & "DELETE  FROM WM_FDB商品情報"
    xSql = xSql & " WHERE SESSIONID  = '" & vstrSessionId & "'"
    xSql = xSql & "   AND 作成日時   = '" & vstrCreateData & "'"
    xSql = xSql & "   AND 業者CD is null"
    
    'SQL実行
    If Not (afExecSql(xSql)) Then
        Call asPutDBErrLog("afDeleteWkFoodData", xSql)
        Exit Function
    End If
    
    '正常終了
    afDeleteWkFoodData = True
    Exit Function
Err_Proc:
    '========== エラーログ出力(TXT) ==========
    Call asPutErrLog("afDeleteWkFoodData")
End Function


Public Function afDeleteWkFoodData2(vstrSessionId As String _
                                , vstrCreateData As String) As Boolean
'************************************************************************
'*  関数名    : Public Function afDeleteWkFoodData2 As Boolean
'*  機能概要  : 不要
'*  引数　　　: vstrSessionId  : セッションID
'*      　　　: vstrCreateData : 作成日時
'*  戻り値　　: True:成功 False:失敗
'*  備考      :
'*  更新履歴  : Rev 14.7.29　食の安心２次対応 by 土井
'************************************************************************
    Dim xSql As String
    
On Error GoTo Err_Proc
    
    afDeleteWkFoodData2 = False
    
    xSql = ""
    xSql = xSql & "DELETE  FROM WM_FDB商品情報"
    xSql = xSql & " WHERE SESSIONID  = '" & vstrSessionId & "'"
    xSql = xSql & "   AND 作成日時   = '" & vstrCreateData & "'"
    xSql = xSql & "   AND 業者食材CD = ''"
    
    'SQL実行
    If Not (afExecSql(xSql)) Then
        Call asPutDBErrLog("afDeleteWkFoodData2", xSql)
        Exit Function
    End If
    
    '正常終了
    afDeleteWkFoodData2 = True
    Exit Function
Err_Proc:
    '========== エラーログ出力(TXT) ==========
    Call asPutErrLog("afDeleteWkFoodData2")
End Function


Public Function afDeleteWkFDBData2(vstrSessionId As String _
                                , vstrCreateData As String _
                                , varrWhereConditionTbl() As String) As Boolean
'************************************************************************
'*  関数名    : Public Function afDeleteWkFDBData2 As Boolean
'*  機能概要  : 不要
'*  引数　　　: vstrSessionId           : セッションID
'*      　　　: vstrCreateData          : 作成日時
'*      　　　: varrWhereConditionTbl   : 検索条件
'*  戻り値　　: True:成功 False:失敗
'*  備考      :
'*  更新履歴  : Rev 14.7.29　食の安心２次対応 by 土井
'************************************************************************
    Dim xSql As String
    
On Error GoTo Err_Proc
    
    afDeleteWkFDBData2 = False
    
    '商品情報登録元_企業 にﾁｪｯｸ無 の場合
    If varrWhereConditionTbl(G_CON_WHERE_INPUT_KIGYO, 0) = "0" Then
        xSql = ""
        xSql = xSql & "DELETE FROM WM_FDB商品情報"
        xSql = xSql & " WHERE SESSIONID  = '" & vstrSessionId & "'"
        xSql = xSql & "   AND 作成日時   = '" & vstrCreateData & "'"
        xSql = xSql & "   AND 企業登録ﾌﾗｸﾞ = 1"
        'SQL実行
        If Not (afExecSql(xSql)) Then
            Call asPutDBErrLog("afDeleteWkFDBData2", xSql)
            Exit Function
        End If
    End If
    
    '商品情報登録元_仕入先 にﾁｪｯｸ無 の場合
    If varrWhereConditionTbl(G_CON_WHERE_INPUT_SHIIRESAKI, 0) = "0" Then
        xSql = ""
        xSql = xSql & "DELETE FROM WM_FDB商品情報"
        xSql = xSql & " WHERE SESSIONID  = '" & vstrSessionId & "'"
        xSql = xSql & "   AND 作成日時   = '" & vstrCreateData & "'"
        xSql = xSql & "   AND 商品情報業者CD <> 0"
        xSql = xSql & "   AND 企業登録ﾌﾗｸﾞ = 0"
        'SQL実行
        If Not (afExecSql(xSql)) Then
            Call asPutDBErrLog("afDeleteWkFDBData2", xSql)
            Exit Function
        End If
    End If
        
    '商品情報登録元_ﾒｰｶｰ にﾁｪｯｸ無 の場合
    If varrWhereConditionTbl(G_CON_WHERE_INPUT_MAKER, 0) = "0" Then
        xSql = ""
        xSql = xSql & "DELETE FROM WM_FDB商品情報"
        xSql = xSql & " WHERE SESSIONID  = '" & vstrSessionId & "'"
        xSql = xSql & "   AND 作成日時   = '" & vstrCreateData & "'"
        xSql = xSql & "   AND 商品情報業者CD = 0"
        xSql = xSql & "   AND FDBFLG = 1"
        'SQL実行
        If Not (afExecSql(xSql)) Then
            Call asPutDBErrLog("afDeleteWkFDBData2", xSql)
            Exit Function
        End If
    End If
    
    '正常終了
    afDeleteWkFDBData2 = True
    Exit Function
Err_Proc:
    '========== エラーログ出力(TXT) ==========
    Call asPutErrLog("afDeleteWkFDBData2")
End Function


Public Function afSelectWkDataCnt(vstrSessionId As String _
                                , vstrCreateData As String _
                                , ByRef rlngDataCnt As Long) As Boolean
'************************************************************************
'*  関数名    : Public Function afSelectWkDataCnt As Boolean
'*  機能概要  : 指定条件のワークデータ件数を取得
'*  引数　　　: vstrSessionId  : セッションID
'*      　　　: vstrCreateData : 作成日時
'*      　　　: rlngDataCnt    : データ件数(OUT)
'*  戻り値　　: True:成功 False:失敗
'*  備考      :
'*  更新履歴  : 2009/11/17 Ver 001 版数を001とする By 鈴木
'************************************************************************
    Dim xSql As String
    Dim xarrTemp() As String
    
On Error GoTo Err_Proc
    
    afSelectWkDataCnt = False
    
    xSql = ""
    xSql = xSql & "SELECT COUNT(*)"
    xSql = xSql & "  FROM WM_FDB商品情報"
    xSql = xSql & " WHERE SESSIONID  = '" & vstrSessionId & "'"
    xSql = xSql & "   AND 作成日時   = '" & vstrCreateData & "'"
    'SQL実行
    Select Case cDaoSel2Mem(xSql, xarrTemp())
        Case SQL_NG         '【ｴﾗｰ】
            Call asPutDBErrLog("afSelectWkDataCnt", xSql)
            Exit Function
        Case SQL_DATA_NONE  '【ﾃﾞｰﾀなし】
            '処理無し
            rlngDataCnt = 0
        Case SQL_SUCCESS    '【ﾃﾞｰﾀあり】
            '件数取得・配列確保
            rlngDataCnt = CLng(xarrTemp(0, 0))
    End Select
    
    '正常終了
    afSelectWkDataCnt = True
    Exit Function
Err_Proc:
    '========== エラーログ出力(TXT) ==========
    Call asPutErrLog("afSelectWkDataCnt")
End Function



Public Function afSelectPatternItemList(vtypeTargetPattern As TYPE_PATTERN_DATA _
                                    , ByRef rtypeOutputFileInfo As TYPE_OUTPUT_FILE_INFO) As Boolean
'************************************************************************
'*  関数名    : Public Function afSelectPatternItemList As Boolean
'*  版数　　　: 002
'*  機能概要  : 指定ﾊﾟﾀｰﾝの項目一覧を取得する
'*  引数　　　: vtypeTargetPattern  : 取得対象ﾊﾟﾀｰﾝ情報
'*      　　　: rtypeOutputFileInfo : 出力ﾌｧｲﾙ情報(OUT)
'*  戻り値　　: True:成功 False:失敗
'*  備考      :
'*  更新履歴  : 2009/11/17 Ver 001 版数を001とする By 鈴木
'*  更新履歴  : 2010/09/16 Ver 002 PB/NB公開判定   By 樋野
'************************************************************************
    Dim xSql As String
    Dim xIdx As Integer
    Dim xarrTemp() As String
    
On Error GoTo Err_Proc
    
    afSelectPatternItemList = False
    
    xSql = ""
    xSql = xSql & " SELECT CASE WHEN M_FDBﾏｽﾀ項目名管理.登録ﾃｰﾌﾞﾙ名='M_FDB商品情報_ｱﾚﾙｹﾞﾝ他_特定ﾕｰｻﾞ専用'"
    xSql = xSql & "        THEN 'M_FDB商品情報_ｱﾚﾙｹﾞﾝ他'"
    xSql = xSql & "        ELSE M_FDBﾏｽﾀ項目名管理.登録ﾃｰﾌﾞﾙ名 END AS 登録ﾃｰﾌﾞﾙ名"
    xSql = xSql & "     , M_FDBﾏｽﾀ項目名管理.項目名"
    xSql = xSql & "     , M_FDBﾏｽﾀ項目名管理.型区分"
    xSql = xSql & "     , M_FDBﾏｽﾀ項目名管理.CSV_ﾀﾞﾌﾞﾙｸｫｰﾄ"
    xSql = xSql & "     , M_FDBﾏｽﾀ項目名管理.ﾁｪｯｸ_日付"
    xSql = xSql & "     , M_FDBﾏｽﾀ項目名管理.ﾁｪｯｸ用桁数"
    '店舗ﾕｰｻﾞが要求したDLの場合、非公開項目設定を加味する
    If (vtypeTargetPattern.blnFlgWkData = True) And (vtypeTargetPattern.intDLUserKigyoKbn = 4) Then
        xSql = xSql & "     , CASE WHEN M_FDB商品情報条件設定_非公開項目.ﾏｽﾀ識別CD Is Not Null AND "
        xSql = xSql & "                 M_FDB商品情報条件設定_非公開項目.ﾏｽﾀ識別CD > 0 " 'Ins 10.09.16
        xSql = xSql & "            THEN 1"
        xSql = xSql & "            ELSE 0"
        xSql = xSql & "        END AS 非公開ﾌﾗｸﾞ"
    Else
        xSql = xSql & "     , 0 AS 非公開ﾌﾗｸﾞ"
    End If
    xSql = xSql & "     , M_FDBﾏｽﾀ項目名管理.品質公開項目"
    xSql = xSql & "     , M_FDBﾏｽﾀ項目名管理.価格公開項目"
    '店舗ﾕｰｻﾞが要求したDLの場合、PB/NB公開商品設定を加味する Ins 10.09.16
    If (vtypeTargetPattern.blnFlgWkData = True) And (vtypeTargetPattern.intDLUserKigyoKbn = 4) Then
        xSql = xSql & "     , 1 AS PBNBﾌﾗｸﾞ "
        xSql = xSql & "     , ISNULL(M_FDB商品情報条件設定_非公開項目.[PB/NB分類ｺｰﾄﾞ],0) AS PBNBｺｰﾄﾞ"
    Else
        xSql = xSql & "     , 0 AS PBNBﾌﾗｸﾞ"
        xSql = xSql & "     , 0 AS PBNBｺｰﾄﾞ"
    End If
    xSql = xSql & "  FROM M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ明細"
    xSql = xSql & "  LEFT JOIN"
    xSql = xSql & "       (SELECT ﾏｽﾀ識別CD"
    xSql = xSql & "             , 項目連番"
    xSql = xSql & "             , 登録テーブル名"
    xSql = xSql & "             , 項目名"
    xSql = xSql & "             , 型区分"
    xSql = xSql & "             , CSV_ﾀﾞﾌﾞﾙｸｫｰﾄ"
    xSql = xSql & "             , ﾁｪｯｸ_日付"
    xSql = xSql & "             , ﾁｪｯｸ用桁数"
    xSql = xSql & "             , 品質公開項目"
    xSql = xSql & "             , 価格公開項目"
    xSql = xSql & "        FROM (SELECT *"
    xSql = xSql & "              FROM M_FDBﾏｽﾀ項目名管理 WITH(NOLOCK) "
    xSql = xSql & "              UNION ALL "
    xSql = xSql & "              SELECT *"
    xSql = xSql & "              FROM M_FDBﾏｽﾀ項目名管理_特定ﾕｰｻﾞ専用 WITH(NOLOCK) "
    xSql = xSql & "              WHERE EXISTS"
    xSql = xSql & "               (SELECT *"
    xSql = xSql & "                  FROM MNT_FDB特定ﾕｰｻﾞ WITH(NOLOCK)"
    xSql = xSql & "                 WHERE 利用者区分 = " & vtypeTargetPattern.intDLUserKigyoKbn
    xSql = xSql & "                   AND 企業CD = " & vtypeTargetPattern.lngDLUserKigyoCd
    xSql = xSql & "               )"
    xSql = xSql & "        ) AS M_FDBﾏｽﾀ項目名管理"
    xSql = xSql & "         UNION ALL"
    xSql = xSql & "        SELECT ﾏｽﾀ識別CD"
    xSql = xSql & "             , 項目連番"
    xSql = xSql & "             , 登録テーブル名"
    xSql = xSql & "             , 項目名"
    xSql = xSql & "             , 1 AS 型区分"
    xSql = xSql & "             , CSV_ﾀﾞﾌﾞﾙｸｫｰﾄ"
    xSql = xSql & "             , 0 AS ﾁｪｯｸ_日付"
    xSql = xSql & "             , 13 AS ﾁｪｯｸ用桁数" 'TODO 桁数をマスタに追加
    xSql = xSql & "             , 0 AS 品質公開項目"
    xSql = xSql & "             , 0 AS 価格公開項目"
    xSql = xSql & "          FROM M_FDBﾏｽﾀ項目名管理_食材ﾏｽﾀ"
    xSql = xSql & "       ) M_FDBﾏｽﾀ項目名管理"
    xSql = xSql & "    ON M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ明細.ﾏｽﾀ識別CD = M_FDBﾏｽﾀ項目名管理.ﾏｽﾀ識別CD"
    xSql = xSql & "   AND M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ明細.項目連番  = M_FDBﾏｽﾀ項目名管理.項目連番"
    '店舗ﾕｰｻﾞが要求したDLの場合、非公開項目設定を加味する
    If (vtypeTargetPattern.blnFlgWkData = True) And (vtypeTargetPattern.intDLUserKigyoKbn = 4) Then
        xSql = xSql & "  LEFT JOIN"
        xSql = xSql & "       (SELECT DISTINCT"
        xSql = xSql & "               ﾏｽﾀ識別CD"
        xSql = xSql & "             , 項目連番"
        xSql = xSql & "             , [PB/NB分類ｺｰﾄﾞ]"        'Ins 10.09.16
        xSql = xSql & "          FROM M_FDB商品情報条件設定_非公開項目"
        xSql = xSql & "         WHERE M_FDB商品情報条件設定_非公開項目.企業CD = " & vtypeTargetPattern.lngDLUserKigyoCd
        xSql = xSql & "           AND (   M_FDB商品情報条件設定_非公開項目.FC区分 = 9"
        xSql = xSql & "                OR M_FDB商品情報条件設定_非公開項目.FC区分 = "
        xSql = xSql & "                      (SELECT 真FC区分"
        xSql = xSql & "                         FROM M_店舗"
        xSql = xSql & "                        WHERE 企業CD = " & vtypeTargetPattern.lngDLUserKigyoCd
        xSql = xSql & "                          AND 店舗CD = " & vtypeTargetPattern.intDLUserTenpoCd
        xSql = xSql & "                      )"
        xSql = xSql & "               )"
        xSql = xSql & "       ) M_FDB商品情報条件設定_非公開項目"
        xSql = xSql & "    ON M_FDBﾏｽﾀ項目名管理.ﾏｽﾀ識別CD = M_FDB商品情報条件設定_非公開項目.ﾏｽﾀ識別CD"
        xSql = xSql & "   AND M_FDBﾏｽﾀ項目名管理.項目連番  = M_FDB商品情報条件設定_非公開項目.項目連番"
    End If
    xSql = xSql & " WHERE M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ明細.ﾊﾟﾀｰﾝID =  " & vtypeTargetPattern.lngPatternID
    xSql = xSql & "   AND (   M_FDBﾏｽﾀ項目名管理.ﾏｽﾀ識別CD IN (" & rtypeOutputFileInfo.strOutputMstKbnCsv & ")"
    xSql = xSql & "        OR M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ明細.常時DLﾌﾗｸﾞ = 1"
    xSql = xSql & "       )"
    xSql = xSql & " ORDER BY"
    xSql = xSql & "       M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ明細.表示順"
    xSql = xSql & "     , M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ明細.ﾏｽﾀ識別CD"
    xSql = xSql & "     , M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ明細.項目連番"
    'SQL実行
    Select Case cDaoSel2Mem(xSql, xarrTemp())
        Case SQL_NG         '【ｴﾗｰ】
            Call asPutDBErrLog("afSelectPatternItemList", xSql)
            Exit Function
        Case SQL_DATA_NONE  '【ﾃﾞｰﾀなし】
            '処理無し
            rtypeOutputFileInfo.intItemCnt = 0
        Case SQL_SUCCESS    '【ﾃﾞｰﾀあり】
            '件数取得・配列確保
            rtypeOutputFileInfo.intItemCnt = UBound(xarrTemp, 2) + 1
            ReDim rtypeOutputFileInfo.arrItem(UBound(xarrTemp, 2))
            '配列に順次データを格納
            For xIdx = 0 To UBound(xarrTemp, 2)
                rtypeOutputFileInfo.arrItem(xIdx).strTableName = xarrTemp(0, xIdx)
                rtypeOutputFileInfo.arrItem(xIdx).strItemName = xarrTemp(1, xIdx)
                rtypeOutputFileInfo.arrItem(xIdx).intTypeKbn = CInt(xarrTemp(2, xIdx))
                rtypeOutputFileInfo.arrItem(xIdx).blnDoubleQuart = (xarrTemp(3, xIdx) = "1")
                rtypeOutputFileInfo.arrItem(xIdx).blnDateType = (xarrTemp(4, xIdx) = "1")
                rtypeOutputFileInfo.arrItem(xIdx).intMaxLength = xarrTemp(5, xIdx)
                rtypeOutputFileInfo.arrItem(xIdx).blnSecret = (xarrTemp(6, xIdx) = "1")
                rtypeOutputFileInfo.arrItem(xIdx).blnPublicItemQuality = (xarrTemp(7, xIdx) = "1")
                rtypeOutputFileInfo.arrItem(xIdx).blnPublicItemValue = (xarrTemp(8, xIdx) = "1")
                rtypeOutputFileInfo.arrItem(xIdx).blnPBNBfg = (xarrTemp(9, xIdx) = "1")     'Ins 10.09.16
                rtypeOutputFileInfo.arrItem(xIdx).intPBNBcd = xarrTemp(10, xIdx)            'Ins 10.09.16
            Next
    End Select
    
    '正常終了
    afSelectPatternItemList = True
    Exit Function
Err_Proc:
    '========== エラーログ出力(TXT) ==========
    Call asPutErrLog("afSelectPatternItemList")
End Function




Public Function afSelectFoodInfoData(vtypePatternData As TYPE_PATTERN_DATA, _
                                    varrWhereConditionTbl() As String, _
                                    ByRef rarrOutputFileInfo() As TYPE_OUTPUT_FILE_INFO) As Boolean
'************************************************************************
'*  関数名    : Public Function afSelectFoodInfoData As Boolean
'*  機能概要  : 商品情報取得
'*  引数　　　: vtypePatternData      : 対象ﾊﾟﾀｰﾝ情報
'*      　　　: varrWhereConditionTbl : 検索条件
'*      　　　: rarrOutputFileInfo    : 出力ﾌｧｲﾙ情報配列(OUT)
'*  戻り値　　: True:成功 False:失敗
'*  備考      :
'*  更新履歴  : 2009/11/17 Ver 001 版数を001とする by 鈴木
'*            : 2010/09/16 Ver 002 PB/NB公開判定   By 樋野
'*            : 2011/01/14 Ver 003 SQLの速度改善   By 鈴木
'*            : Rev 14.7.29 食の安心２次対応 by 土井
'*            : Rev 14.9.4  食の安心３次対応 by 西野
'*            : Rev アレルゲンの文言変換対応 by 鈴木
'************************************************************************
    Dim xSql As String
    Dim xSqlTemp As String
    Dim xIdx As Integer
    Dim xJdx As Integer
    Dim xstrItemName As String
    
On Error GoTo Err_Proc
    
    afSelectFoodInfoData = False
      
    '========== ログ出力(TXT) ==========
    Call asPutLog("afSelectFoodInfoData", "商品情報取得処理開始")
    
    '出力ﾌｧｲﾙ情報別に処理を行う
    For xIdx = 0 To UBound(rarrOutputFileInfo)
        
        '処理対象の出力ﾌｧｲﾙに出力項目が一つ以上ある場合、処理を行う
        If rarrOutputFileInfo(xIdx).intItemCnt > 0 Then
        
            xSql = ""
            '★SQL作成開始★ 卸/ﾒｰｶｰ登録の情報を取得する
            xSql = xSql & "SELECT DISTINCT "
            '設定されている出力項目分、SELECTを記述
            For xJdx = 0 To UBound(rarrOutputFileInfo(xIdx).arrItem)
                If xJdx <> 0 Then
                    xSql = xSql & ", "
                End If
                
                With rarrOutputFileInfo(xIdx).arrItem(xJdx)
                    'アレルゲンの文言変換を加味
                    If (vtypePatternData.strAllerOutputKbn = "2") And (Instr(.strItemName, "アレルギー物質：") = 1) Then
                        '設定文言での出力かつアレルゲン項目の場合、設定文言に変換する
                        xstrItemName = "CASE " & .strTableName & ".[" & .strItemName & "] "
                        xstrItemName = xstrItemName & " WHEN '1' THEN '" & vtypePatternData.strAllerWord_Include & "'"
                        xstrItemName = xstrItemName & " WHEN '2' THEN '" & vtypePatternData.strAllerWord_NotInclude & "'"
                        xstrItemName = xstrItemName & " WHEN '0' THEN '" & vtypePatternData.strAllerWord_NotEntered & "'"
                        xstrItemName = xstrItemName & " WHEN '*' THEN '" & vtypePatternData.strAllerWord_RegistLater & "'"
                        xstrItemName = xstrItemName & " ELSE '" & vtypePatternData.strAllerWord_NotEntered & "' END "
                   
                    ElseIf (InStr(.strItemName, "アレルギー物質：") = 1) Then
                        'DB内のコード値のまま出力（アレルゲン項目の場合、NULLであれば未入力を出力）
                        xstrItemName = "CASE WHEN " & .strTableName & ".[" & .strItemName & "]"
                        xstrItemName = xstrItemName & " IS NULL THEN '未入力'"
                        xstrItemName = xstrItemName & " ELSE " & .strTableName & ".[" & .strItemName & "] END "
                    Else
                        'DB内のコード値のまま出力
                        xstrItemName = .strTableName & ".[" & .strItemName & "]"
                    End If
                    '非公開ﾌﾗｸﾞを加味
                    Select Case True
                        Case .blnSecret
                            '商品情報条件設定の非公開項目設定がされている場合
                            xSql = xSql & "Null"
                        Case .blnPublicItemQuality
                            '品質公開項目の場合、品質非公開ﾌﾗｸﾞが立っている商品であればデータを取得しない
                            xSql = xSql & "CASE WHEN WM_FDB商品情報.品質非公開ﾌﾗｸﾞ = 1"
                            xSql = xSql & "     THEN Null"
                            xSql = xSql & "     ELSE " & xstrItemName
                            xSql = xSql & " END "
                        Case .blnPublicItemValue
                            '価格公開項目の場合、品質非公開ﾌﾗｸﾞが立っている商品であればデータを取得しない
                            xSql = xSql & "CASE WHEN WM_FDB商品情報.価格非公開ﾌﾗｸﾞ = 1"
                            xSql = xSql & "     THEN Null"
                            xSql = xSql & "     ELSE " & xstrItemName
                            xSql = xSql & " END "
                        Case .blnPBNBfg    'Ins 10.09.16
                            'PB/NB判定
                            If .intPBNBcd = 9 Then
                                xSql = xSql & "CASE WHEN WM_FDB商品情報.[PB/NB分類コード] IN (1, 2)"
                            Else
                                xSql = xSql & "CASE WHEN WM_FDB商品情報.[PB/NB分類コード] = " & .intPBNBcd
                            End If
                            xSql = xSql & "     THEN Null"
                            xSql = xSql & "     ELSE " & xstrItemName
                            xSql = xSql & " END "
                        Case Else
                            'その他の場合、データ取得
                            xSql = xSql & xstrItemName
                    End Select
                End With
                '同名項目の場合を考慮して一意な別名を列につける
                xSql = xSql & " AS ROWNO_" & CStr(xJdx)
            Next
            '↓↓↓↓↓↓↓FROM句↓↓↓↓↓↓↓
            xSql = xSql & "  FROM WM_FDB商品情報 WITH(NOLOCK)"
            'WM_FDB商品情報とM_FDB商品情報_商品基本他の関連付けSQLを取得
            If vtypePatternData.intDLUserKigyoKbn = 4 Then
                xSql = xSql & afGetSqlJoinWkToFoodInfo(3, vtypePatternData.lngDLUserKigyoCd)
            Else
                xSql = xSql & afGetSqlJoinWkToFoodInfo(vtypePatternData.intDLUserKigyoKbn, vtypePatternData.lngDLUserKigyoCd)
            End If
            '↓↓↓↓↓↓↓WHERE句↓↓↓↓↓↓↓
            'M_FDB商品情報_商品基本他とその他の商品情報保持テーブルとの関連付けSQLを取得
            xSql = xSql & afGetSqlJoinSearchFdbInfo(0, vtypePatternData)
            xSql = xSql & " WHERE WM_FDB商品情報.SESSIONID    = '" & vtypePatternData.strWkSessionId & "'"
            xSql = xSql & "   AND WM_FDB商品情報.作成日時     = '" & vtypePatternData.strSearchedWkCreateDate & "'"
            xSql = xSql & "   AND WM_FDB商品情報.企業登録ﾌﾗｸﾞ = 0"
            '★★★ データが存在する場合のみ取得する
            xSqlTemp = ""
            'Rev 14.7.29 add
            '抽出条件が参照対象=食材 AND 関連有無<>有 の場合、食材情報のみのデータもDL対象とする
            If vtypePatternData.blnFlgWkData Then
                If varrWhereConditionTbl(G_CON_WHERE_REF_TARGET, 0) = "1" And varrWhereConditionTbl(G_CON_WHERE_RELATION, 0) <> "0" Then
                Else
                    '商品情報データを含む場合(含まない場合はその他のテーブルを考慮)
                    If InStr(rarrOutputFileInfo(xIdx).strOutputMstKbnCsv, CStr(G_CON_INFO_CATEGORY_GOODS)) <> 0 Then
                        xSqlTemp = xSqlTemp & "   M_FDB商品情報_商品基本他.メーカーコード Is Not Null"
                    Else
                        'ITF情報を含む場合
                        If InStr(rarrOutputFileInfo(xIdx).strOutputMstKbnCsv, CStr(G_CON_INFO_CATEGORY_ITF)) <> 0 Then
                            xSqlTemp = xSqlTemp & "   M_FDBITF情報.メーカーコード Is Not Null"
                            'Rev 14.9.4 Add
                            If vtypePatternData.intDLUserKigyoKbn <> 6 Then
                                xSqlTemp = xSqlTemp & "   AND"
                                xSqlTemp = xSqlTemp & "  (M_FDB商品関連.ITFコード Is Null OR M_FDB商品関連.ITFコード = M_FDBITF情報.ITFコード)"
                            End If
                            'Rev 14.9.4 Add
                        End If
                        '内訳情報を含む場合
                        If InStr(rarrOutputFileInfo(xIdx).strOutputMstKbnCsv, CStr(G_CON_INFO_CATEGORY_UCHIWAKE)) <> 0 Then
                            If (xSqlTemp <> "") Then
                                xSqlTemp = xSqlTemp & " OR "
                            End If
                            xSqlTemp = xSqlTemp & "   M_FDB内訳情報.メーカーコード Is Not Null"
                        End If
                        '画像情報を含む場合
                        If InStr(rarrOutputFileInfo(xIdx).strOutputMstKbnCsv, CStr(G_CON_INFO_CATEGORY_IMAGE)) <> 0 Then
                            If (xSqlTemp <> "") Then
                                xSqlTemp = xSqlTemp & " OR "
                            End If
                            xSqlTemp = xSqlTemp & "   M_FDB画像情報.メーカーコード Is Not Null"
                        End If
                        '食材情報を含む場合(メーカーの場合食材テーブルをJOINしないので条件に入れない)
                        If InStr(rarrOutputFileInfo(xIdx).strOutputMstKbnCsv, CStr(G_CON_INFO_CATEGORY_SYOKUZAI)) <> 0 Then
                            If vtypePatternData.intDLUserKigyoKbn <> 6 Then
                                If (xSqlTemp <> "") Then
                                    xSqlTemp = xSqlTemp & " OR "
                                End If
                                'Rev 14.7.29 edit
                                'xSqlTemp = xSqlTemp & "   M_業者企業食材.企業CD Is Not Null"
                                xSqlTemp = xSqlTemp & "   VM_企業業者食材一覧.企業CD Is Not Null"
                            End If
                        End If
                    End If
                End If
            Else
                '商品情報データを含む場合(含まない場合はその他のテーブルを考慮)
                If InStr(rarrOutputFileInfo(xIdx).strOutputMstKbnCsv, CStr(G_CON_INFO_CATEGORY_GOODS)) <> 0 Then
                    xSqlTemp = xSqlTemp & "   M_FDB商品情報_商品基本他.メーカーコード Is Not Null"
                Else
                    'ITF情報を含む場合
                    If InStr(rarrOutputFileInfo(xIdx).strOutputMstKbnCsv, CStr(G_CON_INFO_CATEGORY_ITF)) <> 0 Then
                        xSqlTemp = xSqlTemp & "   M_FDBITF情報.メーカーコード Is Not Null"
                        'Rev 14.9.4 Add
                        If vtypePatternData.intDLUserKigyoKbn <> 6 Then
                            xSqlTemp = xSqlTemp & "   AND"
                            xSqlTemp = xSqlTemp & "  (M_FDB商品関連.ITFコード Is Null OR M_FDB商品関連.ITFコード = M_FDBITF情報.ITFコード)"
                        End If
                        'Rev 14.9.4 Add
                    End If
                    '内訳情報を含む場合
                    If InStr(rarrOutputFileInfo(xIdx).strOutputMstKbnCsv, CStr(G_CON_INFO_CATEGORY_UCHIWAKE)) <> 0 Then
                        If (xSqlTemp <> "") Then
                            xSqlTemp = xSqlTemp & " OR "
                        End If
                        xSqlTemp = xSqlTemp & "   M_FDB内訳情報.メーカーコード Is Not Null"
                    End If
                    '画像情報を含む場合
                    If InStr(rarrOutputFileInfo(xIdx).strOutputMstKbnCsv, CStr(G_CON_INFO_CATEGORY_IMAGE)) <> 0 Then
                        If (xSqlTemp <> "") Then
                            xSqlTemp = xSqlTemp & " OR "
                        End If
                        xSqlTemp = xSqlTemp & "   M_FDB画像情報.メーカーコード Is Not Null"
                    End If
                    '食材情報を含む場合(メーカーの場合食材テーブルをJOINしないので条件に入れない)
                    If InStr(rarrOutputFileInfo(xIdx).strOutputMstKbnCsv, CStr(G_CON_INFO_CATEGORY_SYOKUZAI)) <> 0 Then
                        If vtypePatternData.intDLUserKigyoKbn <> 6 Then
                            If (xSqlTemp <> "") Then
                                xSqlTemp = xSqlTemp & " OR "
                            End If
                            'Rev 14.7.29 edit
                            'xSqlTemp = xSqlTemp & "   M_業者企業食材.企業CD Is Not Null"
                            xSqlTemp = xSqlTemp & "   VM_企業業者食材一覧.企業CD Is Not Null"
                        End If
                    End If
                End If
            End If
            If xSqlTemp <> "" Then
                xSql = xSql & "   AND (" & xSqlTemp & ")"
            End If
            '▽企業CD
            If vtypePatternData.blnFlgWkData Then
                If Trim(varrWhereConditionTbl(G_CON_WHERE_KIGYO_CD, 0)) <> "0" Then
                    'Rev 14.7.29 edit
                    'xSql = xSql & "   AND M_業者企業食材.企業CD = " & varrWhereConditionTbl(G_CON_WHERE_KIGYO_CD, 0)
                    xSql = xSql & "   AND VM_企業業者食材一覧.企業CD = " & varrWhereConditionTbl(G_CON_WHERE_KIGYO_CD, 0)
                End If
            End If
            
            '★★★ DLユーザが企業の場合、M_企業食材の条件を考慮する
            If vtypePatternData.intDLUserKigyoKbn = 3 Or vtypePatternData.intDLUserKigyoKbn = 4 Then
                If vtypePatternData.blnFlgWkData Then
                    '大分類
                    If Trim(varrWhereConditionTbl(G_CON_WHERE_DBUNRUI_CD, 0)) <> "0" Then
                        'Rev 14.7.29 edit
                        'xSql = xSql & "   AND M_企業食材.大分類CD = " & varrWhereConditionTbl(G_CON_WHERE_DBUNRUI_CD, 0)
                        xSql = xSql & "   AND VM_企業業者食材一覧.大分類CD = " & varrWhereConditionTbl(G_CON_WHERE_DBUNRUI_CD, 0)
                    End If
                    '企業食材コード - From
                    If Trim(varrWhereConditionTbl(G_CON_WHERE_KFOOD_CD_FR, 0)) <> "" Then
                        'Rev 14.7.29 edit
                        'xSql = xSql & "   AND M_企業食材.企業食材CD >= '" & varrWhereConditionTbl(G_CON_WHERE_KFOOD_CD_FR, 0) & "'"
                        xSql = xSql & "   AND VM_企業業者食材一覧.企業食材CD >= '" & varrWhereConditionTbl(G_CON_WHERE_KFOOD_CD_FR, 0) & "'"
                    End If
                    '企業食材コード - To
                    If Trim(varrWhereConditionTbl(G_CON_WHERE_KFOOD_CD_TO, 0)) <> "" Then
                        'Rev 14.7.29 edit
                        'xSql = xSql & "   AND M_企業食材.企業食材CD <= '" & varrWhereConditionTbl(G_CON_WHERE_KFOOD_CD_TO, 0) & "'"
                        xSql = xSql & "   AND VM_企業業者食材一覧.企業食材CD <= '" & varrWhereConditionTbl(G_CON_WHERE_KFOOD_CD_TO, 0) & "'"
                    End If
                End If
            End If
            
            'Rev 14.9.4 Add DLユーザがﾒｰｶｰ以外の場合条件付加：商品に関連付けのない食材は商品管理対象であること
            If vtypePatternData.intDLUserKigyoKbn <> 6 Then
                    xSql = xSql & "   AND (M_FDB商品関連.業者CD Is Not Null "                                                    '関連有
                    xSql = xSql & "    OR (M_FDB商品関連.業者CD Is Null AND VM_企業業者食材一覧.業者CD Is Null)"             '商品情報のみ
                    xSql = xSql & "    OR (M_FDB商品情報_商品基本他.メーカーコード Is Null AND VM_企業業者食材一覧.商品情報管理区分=0))" '食材情報のみ
            End If
            'Rev 14.9.4 Add
            
            
            'DL者が企業の場合、企業登録情報も取得する
            If (vtypePatternData.intDLUserKigyoKbn = 3) Or (vtypePatternData.intDLUserKigyoKbn = 4) Then
                xSql = xSql & " UNION "
                xSql = xSql & "SELECT DISTINCT "
                '設定されている出力項目分、SELECTを記述
                For xJdx = 0 To UBound(rarrOutputFileInfo(xIdx).arrItem)
                    If xJdx <> 0 Then
                        xSql = xSql & ","
                    End If
                    
                    With rarrOutputFileInfo(xIdx).arrItem(xJdx)
                        'アレルゲンの文言変換を加味
                        If (vtypePatternData.strAllerOutputKbn = "2") And (Instr(.strItemName, "アレルギー物質：") = 1) Then
                            '設定文言での出力かつアレルゲン項目の場合、設定文言に変換する
                            xstrItemName = "CASE " & .strTableName & ".[" & .strItemName & "] "
                            xstrItemName = xstrItemName & " WHEN '1' THEN '" & vtypePatternData.strAllerWord_Include & "'"
                            xstrItemName = xstrItemName & " WHEN '2' THEN '" & vtypePatternData.strAllerWord_NotInclude & "'"
                            xstrItemName = xstrItemName & " WHEN '0' THEN '" & vtypePatternData.strAllerWord_NotEntered & "'"
                            xstrItemName = xstrItemName & " WHEN '*' THEN '" & vtypePatternData.strAllerWord_RegistLater & "'"
                            xstrItemName = xstrItemName & " ELSE '" & vtypePatternData.strAllerWord_NotEntered & "' END "
                            
                        ElseIf (InStr(.strItemName, "アレルギー物質：") = 1) Then
                            'DB内のコード値のまま出力（アレルゲン項目の場合、NULLであれば未入力を出力）
                            xstrItemName = "CASE WHEN " & .strTableName & ".[" & .strItemName & "]"
                            xstrItemName = xstrItemName & " IS NULL THEN '未入力'"
                            xstrItemName = xstrItemName & " ELSE " & .strTableName & ".[" & .strItemName & "] END "
                        Else
                            'DB内のコード値のまま出力
                            xstrItemName = .strTableName & ".[" & .strItemName & "]"
                        End If
                        '非公開ﾌﾗｸﾞを加味
                        Select Case True
                            Case .blnSecret
                                '商品情報条件設定の非公開項目設定がされている場合
                                xSql = xSql & "Null"
                            
                            Case .blnPBNBfg    'Ins 10.09.16
                                'PB/NB判定
                                If .intPBNBcd = 9 Then
                                    xSql = xSql & "CASE WHEN WM_FDB商品情報.[PB/NB分類コード] IN (1, 2) "
                                Else
                                    xSql = xSql & "CASE WHEN WM_FDB商品情報.[PB/NB分類コード] = " & .intPBNBcd
                                End If
                                xSql = xSql & "     THEN Null"
                                xSql = xSql & "     ELSE " & xstrItemName
                                xSql = xSql & " END "
                            Case Else
                                'その他の場合、データ取得
                                xSql = xSql & xstrItemName
                        End Select
                    End With
                Next
                xSql = xSql & "  FROM WM_FDB商品情報 WITH(NOLOCK)"
                'WM_FDB商品情報とM_FDB商品情報_商品基本他_企業の関連付けSQLを取得
                xSql = xSql & afGetSqlJoinWkToFoodInfo(4, vtypePatternData.lngDLUserKigyoCd)
                'M_FDB商品情報_商品基本他_企業とその他の商品情報保持テーブルとの関連付けSQLを取得
                xSql = xSql & afGetSqlJoinSearchFdbInfo(1, vtypePatternData)
                xSql = xSql & " WHERE WM_FDB商品情報.SESSIONID    = '" & vtypePatternData.strWkSessionId & "'"
                xSql = xSql & "   AND WM_FDB商品情報.作成日時     = '" & vtypePatternData.strSearchedWkCreateDate & "'"
                xSql = xSql & "   AND WM_FDB商品情報.企業登録ﾌﾗｸﾞ = 1"
                'データが存在する場合のみ取得する
                xSql = xSql & "   AND ("
                If InStr(rarrOutputFileInfo(xIdx).strOutputMstKbnCsv, CStr(G_CON_INFO_CATEGORY_GOODS)) <> 0 Then
                    '商品情報データを含む場合
                    xSql = xSql & "   M_FDB商品情報_商品基本他.メーカーコード Is Not Null"
                End If
                If InStr(rarrOutputFileInfo(xIdx).strOutputMstKbnCsv, CStr(G_CON_INFO_CATEGORY_ITF)) <> 0 Then
                    'ITF情報を含む場合
                    If InStr(rarrOutputFileInfo(xIdx).strOutputMstKbnCsv, CStr(G_CON_INFO_CATEGORY_ITF)) >= 2 Then
                        xSql = xSql & " OR "
                    End If
                    xSql = xSql & "   M_FDBITF情報.メーカーコード Is Not Null"
                    'Rev 14.9.4 Add
                    xSql = xSql & "   AND"
                    xSql = xSql & "  (M_FDB商品関連.ITFコード Is Null OR M_FDB商品関連.ITFコード = M_FDBITF情報.ITFコード)"
                    'Rev 14.9.4 Add
                End If
                If InStr(rarrOutputFileInfo(xIdx).strOutputMstKbnCsv, CStr(G_CON_INFO_CATEGORY_UCHIWAKE)) <> 0 Then
                    '内訳情報を含む場合
                    If InStr(rarrOutputFileInfo(xIdx).strOutputMstKbnCsv, CStr(G_CON_INFO_CATEGORY_UCHIWAKE)) >= 2 Then
                        xSql = xSql & " OR "
                    End If
                    xSql = xSql & "   M_FDB内訳情報.メーカーコード Is Not Null"
                End If
                If InStr(rarrOutputFileInfo(xIdx).strOutputMstKbnCsv, CStr(G_CON_INFO_CATEGORY_IMAGE)) <> 0 Then
                    '画像情報を含む場合
                    If InStr(rarrOutputFileInfo(xIdx).strOutputMstKbnCsv, CStr(G_CON_INFO_CATEGORY_IMAGE)) >= 2 Then
                        xSql = xSql & " OR "
                    End If
                    xSql = xSql & "   M_FDB画像情報.メーカーコード Is Not Null"
                End If
                If InStr(rarrOutputFileInfo(xIdx).strOutputMstKbnCsv, CStr(G_CON_INFO_CATEGORY_SYOKUZAI)) <> 0 Then
                    '商品情報データを含む場合
                    If InStr(rarrOutputFileInfo(xIdx).strOutputMstKbnCsv, CStr(G_CON_INFO_CATEGORY_SYOKUZAI)) >= 2 Then
                        xSql = xSql & " OR "
                    End If
                    xSql = xSql & "   M_FDB商品情報_商品基本他.メーカーコード Is Not Null"
                End If
                xSql = xSql & ")"
                'M_企業食材の条件を考慮する
                If vtypePatternData.blnFlgWkData Then
                    'Rev 14.7.29 add
                    If Trim(varrWhereConditionTbl(G_CON_WHERE_REF_TARGET, 0)) = "1" Then
                        xSql = xSql & "   AND VM_企業業者食材一覧.企業CD Is Not Null"
                    End If
                    '大分類
                    If Trim(varrWhereConditionTbl(G_CON_WHERE_DBUNRUI_CD, 0)) <> "0" Then
                        'Rev 14.7.29 edit
                        'xSql = xSql & "   AND M_企業食材.大分類CD = " & varrWhereConditionTbl(G_CON_WHERE_DBUNRUI_CD, 0)
                        xSql = xSql & "   AND VM_企業業者食材一覧.大分類CD = " & varrWhereConditionTbl(G_CON_WHERE_DBUNRUI_CD, 0)
                    End If
                    '企業食材コード - From
                    If Trim(varrWhereConditionTbl(G_CON_WHERE_KFOOD_CD_FR, 0)) <> "" Then
                        'Rev 14.7.29 edit
                        'xSql = xSql & "   AND M_企業食材.企業食材CD >= '" & varrWhereConditionTbl(G_CON_WHERE_KFOOD_CD_FR, 0) & "'"
                        xSql = xSql & "   AND VM_企業業者食材一覧.企業食材CD >= '" & varrWhereConditionTbl(G_CON_WHERE_KFOOD_CD_FR, 0) & "'"
                    End If
                    '企業食材コード - To
                    If Trim(varrWhereConditionTbl(G_CON_WHERE_KFOOD_CD_TO, 0)) <> "" Then
                        'Rev 14.7.29 edit
                        'xSql = xSql & "   AND M_企業食材.企業食材CD <= '" & varrWhereConditionTbl(G_CON_WHERE_KFOOD_CD_TO, 0) & "'"
                        xSql = xSql & "   AND VM_企業業者食材一覧.企業食材CD <= '" & varrWhereConditionTbl(G_CON_WHERE_KFOOD_CD_TO, 0) & "'"
                    End If
                End If
            End If
            
            'Rev 14.9.4 Add DLユーザがﾒｰｶｰ以外の場合条件付加：商品に関連付けのない食材は商品管理対象であること
            If vtypePatternData.intDLUserKigyoKbn <> 6 Then
                    xSql = xSql & "   AND (M_FDB商品関連.業者CD Is Not Null "                                                    '関連有
                    xSql = xSql & "    OR (M_FDB商品関連.業者CD Is Null AND VM_企業業者食材一覧.業者CD Is Null)"             '商品情報のみ
                    xSql = xSql & "    OR (M_FDB商品情報_商品基本他.メーカーコード Is Null AND VM_企業業者食材一覧.商品情報管理区分=0))" '食材情報のみ
            End If
            'Rev 14.9.4 Add
                        
            'SQL実行
            Select Case afSelectDataToArray(xSql, rarrOutputFileInfo(xIdx).arrInfoData)
            'Select Case cDaoSel2Mem(xSql, rarrOutputFileInfo(xIdx).arrInfoData)
                Case SQL_NG         '【ｴﾗｰ】
                    Call asPutDBErrLog("afSelectFoodInfoData", xSql)
                    Exit Function
                Case SQL_DATA_NONE  '【ﾃﾞｰﾀなし】
                    rarrOutputFileInfo(xIdx).blnDataExist = False
                Case SQL_SUCCESS    '【取得処理成功】
                    rarrOutputFileInfo(xIdx).blnDataExist = True
            End Select
            
        End If
        
    Next
    
    
    '正常終了
    afSelectFoodInfoData = True
    Exit Function
Err_Proc:
    '========== エラーログ出力(TXT) ==========
    Call asPutErrLog("afSelectFoodInfoData")
End Function


Public Function afDeletePatternWkData(vtypePatternData As TYPE_PATTERN_DATA) As Boolean
'************************************************************************
'*  関数名　　: Public Function afDeletePatternWkData() AS Boolean
'*  版数　　　: 001
'*  機能概要　: ﾜｰｸのﾊﾟﾀｰﾝ上情報を削除する
'*  引数　　　: vtypePatternData : ﾊﾟﾀｰﾝ情報
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴　: 2009/11/17 Ver 001 版数を001とする By 鈴木
'************************************************************************
    Dim xSql As String
    
On Error GoTo Err_Proc
    
    afDeletePatternWkData = False
    
    'ﾜｰｸ登録ﾊﾟﾀｰﾝの場合のみ処理を実行
    If vtypePatternData.blnFlgWkData Then
        xSql = ""
        xSql = xSql & "DELETE "
        xSql = xSql & "  FROM WM_商品情報出力処理対象"
        xSql = xSql & " WHERE SESSIONID = '" & vtypePatternData.strSessionID & "'"
        xSql = xSql & "   AND 作成日時  = '" & vtypePatternData.strCreateDate & "'"
        xSql = xSql & "   AND 企業区分  =  " & vtypePatternData.intDLUserKigyoKbn
        xSql = xSql & "   AND 企業CD    =  " & vtypePatternData.lngDLUserKigyoCd
        xSql = xSql & "   AND 出力時刻  = '" & vtypePatternData.strOutputTime & "'"
        If Not (afExecSql(xSql)) Then
            Call asPutDBErrLog("afDeletePatternWkData", xSql)
            Exit Function
        End If
    End If
    
    '正常終了
    afDeletePatternWkData = True
    Exit Function
Err_Proc:
    Call asPutErrLog("afDeletePatternWkData", Err.Description)
End Function



'■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■
'                              処理状況設定
'■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■

Public Function afInsertProcStatus(vtypePgInfo As TYPE_PG_INFO) As Boolean
'************************************************************************
'*  関数名　　: Public Function afInsertProcStatus() AS Boolean
'*  版数　　　: 001
'*  機能概要　: W_処理状況にデータを作成する
'*  引数　　　: vtypePgInfo : PG情報
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴　: 2009/11/17 Ver 001 版数を001とする By 鈴木
'************************************************************************
    Dim xSql As String
    
On Error GoTo Err_Proc
    
    afInsertProcStatus = False
    
    'ASP起動時のみ実行
    If Not vtypePgInfo.blnTaskStartFlg Then
        'まず削除
        xSql = ""
        xSql = xSql & "DELETE "
        xSql = xSql & "  FROM W_処理状況"
        xSql = xSql & " WHERE SESSIONID = '" & vtypePgInfo.strArgSessionID & "'"
        xSql = xSql & "   AND 作成日時  = '" & vtypePgInfo.strArgCreateDate & "'"
        If Not (afExecSql(xSql)) Then
            Call asPutDBErrLog("afInsertProcStatus", xSql)
            Exit Function
        End If
        
        '登録
        xSql = ""
        xSql = xSql & "INSERT INTO W_処理状況 ("
        xSql = xSql & "       SESSIONID"
        xSql = xSql & "     , 作成日時"
        xSql = xSql & "     , 処理率"
        xSql = xSql & ") VALUES ("
        xSql = xSql & "       '" & vtypePgInfo.strArgSessionID & "'"
        xSql = xSql & "     , '" & vtypePgInfo.strArgCreateDate & "'"
        xSql = xSql & "     , 0"
        xSql = xSql & ")"
        If Not (afExecSql(xSql)) Then
            Call asPutDBErrLog("afInsertProcStatus", xSql)
            Exit Function
        End If
    End If
    
    '正常終了
    afInsertProcStatus = True
    Exit Function
Err_Proc:
    Call asPutErrLog("afInsertProcStatus", Err.Description)
End Function

Public Function afUpdateProcStatus(vtypePgInfo As TYPE_PG_INFO _
                                , vintStatus As Integer) As Boolean
'************************************************************************
'*  関数名　　: Public Function afUpdateProcStatus() AS Boolean
'*  版数　　　: 001
'*  機能概要　: W_処理状況を更新する
'*  引数　　　: vtypePgInfo : PG情報
'*      　　　: vintStatus  : ｽﾃｰﾀｽ番号
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴　: 2009/11/17 Ver 001 版数を001とする By 鈴木
'************************************************************************
    Dim xSql As String
    
On Error GoTo Err_Proc
    
    afUpdateProcStatus = False
    
    'ASP起動時のみ実行
    If Not vtypePgInfo.blnTaskStartFlg Then
        xSql = ""
        xSql = xSql & "UPDATE W_処理状況"
        xSql = xSql & "   SET 処理率    =  " & vintStatus
        xSql = xSql & " WHERE SESSIONID = '" & vtypePgInfo.strArgSessionID & "'"
        xSql = xSql & "   AND 作成日時  = '" & vtypePgInfo.strArgCreateDate & "'"
        If Not (afExecSql(xSql)) Then
            Call asPutDBErrLog("afUpdateProcStatus", xSql)
            Exit Function
        End If
    End If
    
    '正常終了
    afUpdateProcStatus = True
    Exit Function
Err_Proc:
    Call asPutErrLog("afUpdateProcStatus", Err.Description)
End Function



'■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■
'                                 その他
'■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■

Private Function afExecSql(pSQL As String) As Boolean
'************************************************************************
'*  関数名　　: Public Function afExecSql() As Boolean
'*  版数　　　: 001
'*  機能概要　: SQL実行処理(共通関数のタイムアウト時間設定回避用)
'*  引数　　　: pSQL As String(IN) SQL文
'*  戻り値　　: True : 成功 ,False : 異常終了
'*  備考　　　:
'*  更新履歴　: 2009/11/17 Ver 001 版数を001とする  by 鈴木
'************************************************************************
    Dim cmd As ADODB.Command

On Error GoTo Err_Proc
    
    afExecSql = False
    
    Set cmd = New ADODB.Command
    cmd.ActiveConnection = adoConn
    cmd.CommandTimeout = G_CON_DB_TIMEOUT_MINUTE
    cmd.CommandText = pSQL
    cmd.Execute
    
    afExecSql = True
    
    Exit Function
    
Err_Proc:
    dbErrNumber = Err.Number
    dbErrDescription = Err.Description
    Err.Clear
End Function


Private Function afSelectDataToArray(vstrSelectSql As String _
                                    , ByRef rarrData() As String) As Integer
'************************************************************************
'*  関数名　　: Private Function afSelectDataToArray() AS String
'*  版数　　　: 001
'*  機能概要　: データ抽出SQLの実行結果を配列に格納する
'*          　: 　※抽出データが多く、共通処理も高速に配列格納する必要がある場合に利用
'*  引数　　　: vstrSelectSql : データ抽出SQL文字列
'*      　　　: rarrData      : (OUT)抽出結果格納配列
'*  戻り値　　: SQL_SUCCESS:処理成功、SQL_DATA_NONE:データ無し、SQL_NG:処理失敗
'*  備考　　　:
'*  更新履歴　: 2009/11/17 Ver 001 版数を001とする By 鈴木
'************************************************************************
    Dim xSqlCount As String
    Dim xRs As New Recordset
    Dim xarrTemp() As String
    Dim xlngDataCnt As Long
    Dim xlngFieldCnt As Long
    Dim xIdx1 As Long
    Dim xIdx2 As Long
    Dim xWork As Variant
    
On Error GoTo Err_Proc
    
    afSelectDataToArray = SQL_NG
    
    '配列初期化
    Erase rarrData()
    
    '抽出レコードの件数取得
    xSqlCount = ""
    xSqlCount = xSqlCount & "SELECT COUNT(*)"
    xSqlCount = xSqlCount & "  FROM (" & vstrSelectSql & ") WK_TBL"
    Select Case cDaoSel2Mem(xSqlCount, xarrTemp)
        Case SQL_NG
            Exit Function
        Case Else
            xlngDataCnt = xarrTemp(0, 0)
    End Select
    
    'レコードセットの初期化・SQLの実行
    xRs.ActiveConnection = adoConn
    xRs.Source = vstrSelectSql
    xRs.CursorType = adOpenForwardOnly
    xRs.LockType = adLockReadOnly
    xRs.Open
    
    '抽出件数が0の場合、処理を抜ける
    If xRs.EOF = True Then
        afSelectDataToArray = SQL_DATA_NONE
        xRs.Close
        Set xRs = Nothing
        Exit Function
    End If
    
    '列数を取得
    xlngFieldCnt = xRs.Fields.Count
    
    '配列を確保
    ReDim Preserve rarrData(xlngFieldCnt - 1, xlngDataCnt - 1)
    
    '取得データを順次配列に格納
    xIdx1 = 0
    Do While (Not xRs.EOF)
        
        '項目ごとに配列に格納
        For xIdx2 = 0 To xlngFieldCnt - 1 Step 1
            xWork = xRs.Fields(xIdx2)
            If IsNull(xWork) Then
               rarrData(xIdx2, xIdx1) = ""
            Else
               rarrData(xIdx2, xIdx1) = CStr(xWork)
            End If
        Next xIdx2
        
        '次データへ
        xIdx1 = xIdx1 + 1
        xRs.MoveNext
    Loop
    
    'レコードセットを閉じる
    xRs.Close
    Set xRs = Nothing
    
    '正常終了
    afSelectDataToArray = SQL_SUCCESS
    Exit Function
    
Err_Proc:
    dbErrNumber = Err.Number
    dbErrDescription = Err.Description
    On Error GoTo 0
End Function
