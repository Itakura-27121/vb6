Attribute VB_Name = "mdlSql"
Option Explicit
Option Base 0
'************************************************************************
'*  モジュール名　: mdlSql
'*  機能概要　　　: Sql生成処理用モジュール
'*  備考　　　　　:
'*  更新履歴　　　: 2010/10/18 新規作成 By 鈴木
'*                : Rev 12.11.12 情報公開可能年月日を加味しないように修正 By 田坂
'*                : Rev 14.7.29  食の安心２次対応 by 土井
'*                : Rev 14.9.4   食の安心３次対応 by 西野
'*                : Rev 15.4.21  レスポンス対応  by tamura
'*                : Rev 15.5.19  商品関連有無が画面で選択した企業/仕入先以外で関連付けされたものも対象となるバグ修正 by tamura
'*                : Rev 20.11.27 No.165 食の安心情報サービスへのアレルゲン一覧表の機能追加（s-1037） by 鈴木
'*                : Rev 22.6.21  V2A9-278 食の安心情報サービス　アレルゲン項目追加対応（s-1128）by 横尾
'************************************************************************


Public Function afGetSqlInsertWkFDBData() As String
'************************************************************************
'*  関数名　　: Private Function afGetSqlInsertWkFDBData() AS String
'*  機能概要　: SQL文字列を取得する - FDBﾜｰｸﾃﾞｰﾀ登録のINSERT部分
'*  引数　　　: 無し
'*  戻り値　　: SQL文字列
'*  備考　　　:
'*  更新履歴　: 2009/11/17 Ver 001 版数を001とする By 鈴木
'*  更新履歴　: 2010/09/16 Ver 002 PB/NB分類コード追加 By 樋野
'*  　　　　　: 2012/01/30 Ver 003 速度アップのためワークテーブルへの中間データ登録を廃止しサブクエリ化 By 酒匂
'************************************************************************
    Dim xSql As String
    xSql = ""
    xSql = xSql & "INSERT INTO WM_FDB商品情報 ("
    xSql = xSql & "       SESSIONID"
    xSql = xSql & "     , 作成日時"
    xSql = xSql & "     , 業者食材CD"
    xSql = xSql & "     , 業者食材名称"
    xSql = xSql & "     , 業者CD"
    xSql = xSql & "     , 業者名称"
    xSql = xSql & "     , 商品情報業者CD"
    xSql = xSql & "     , メーカーコード"
    xSql = xSql & "     , メーカープライベートコード"
    xSql = xSql & "     , 共通商品コード"
    xSql = xSql & "     , メーカー名"
    xSql = xSql & "     , 商品名"
    xSql = xSql & "     , JICFS名称"
    xSql = xSql & "     , 希望小売価格"
    xSql = xSql & "     , 内容量"
    xSql = xSql & "     , 内容量単位 "
    xSql = xSql & "     , 発売日"
    xSql = xSql & "     , 最新更新日付"
    xSql = xSql & "     , FDBFLG"
    xSql = xSql & "     , 画像ﾌｧｲﾙ業者CD"
    xSql = xSql & "     , 画像ﾌｧｲﾙﾌﾗｸﾞ"
    xSql = xSql & "     , 企業登録ﾌﾗｸﾞ"
    xSql = xSql & "     , 検索_原産国"
    xSql = xSql & "     , [検索_原材料(個別)]"
    xSql = xSql & "     , [検索_一括表示:原材料名]"
    xSql = xSql & "     , 検索_原材料原産地"
    xSql = xSql & "     , 品質非公開ﾌﾗｸﾞ"
    xSql = xSql & "     , 価格非公開ﾌﾗｸﾞ"
    xSql = xSql & "     , [PB/NB分類コード]"
    xSql = xSql & "       ) "
    afGetSqlInsertWkFDBData = xSql
End Function

Public Function afGetSqlInsertWkFDBData2() As String
'************************************************************************
'*  関数名　　: Private Function afGetSqlInsertWkFDBData2() AS String
'*  機能概要　: SQL文字列を取得する - FDBﾜｰｸﾃﾞｰﾀ登録のINSERT部分
'*  引数　　　: 無し
'*  戻り値　　: SQL文字列
'*  備考　　　:
'*  更新履歴　: 新規作成　by 土井（企業CD追加）
'************************************************************************
    Dim xSql As String
    xSql = ""
    xSql = xSql & "INSERT INTO WM_FDB商品情報 ("
    xSql = xSql & "       SESSIONID"
    xSql = xSql & "     , 作成日時"
    xSql = xSql & "     , 業者食材CD"
    xSql = xSql & "     , 業者食材名称"
    xSql = xSql & "     , 業者CD"
    xSql = xSql & "     , 業者名称"
    xSql = xSql & "     , 商品情報業者CD"
    xSql = xSql & "     , メーカーコード"
    xSql = xSql & "     , メーカープライベートコード"
    xSql = xSql & "     , 共通商品コード"
    xSql = xSql & "     , メーカー名"
    xSql = xSql & "     , 商品名"
    xSql = xSql & "     , JICFS名称"
    xSql = xSql & "     , 希望小売価格"
    xSql = xSql & "     , 内容量"
    xSql = xSql & "     , 内容量単位 "
    xSql = xSql & "     , 発売日"
    xSql = xSql & "     , 最新更新日付"
    xSql = xSql & "     , FDBFLG"
    xSql = xSql & "     , 画像ﾌｧｲﾙ業者CD"
    xSql = xSql & "     , 画像ﾌｧｲﾙﾌﾗｸﾞ"
    xSql = xSql & "     , 企業登録ﾌﾗｸﾞ"
    xSql = xSql & "     , 検索_原産国"
    xSql = xSql & "     , [検索_原材料(個別)]"
    xSql = xSql & "     , [検索_一括表示:原材料名]"
    xSql = xSql & "     , 検索_原材料原産地"
    xSql = xSql & "     , 品質非公開ﾌﾗｸﾞ"
    xSql = xSql & "     , 価格非公開ﾌﾗｸﾞ"
    xSql = xSql & "     , [PB/NB分類コード]"
    xSql = xSql & "     , 企業CD"
    xSql = xSql & "       ) "
    afGetSqlInsertWkFDBData2 = xSql
End Function


Public Function afGetSqlJOINFDBData(vintKigyoFlg As Integer) As String
'************************************************************************
'*  関数名　　  : Private Function afGetSqlJOINFDBData() AS String
'*  機能概要　  : JOIN句生成（条件検索時に使用）
'*  引数　　　  : vintKigyoFlg : 企業登録情報ﾌﾗｸﾞ(0:卸/ﾒｰｶｰ登録情報 1:企業登録情報)
'*  戻り値　　  : SQL文字列
'*  備考　　　  :
'*  更新履歴　  : 2009/11/17 Ver 001 版数を001とする By 鈴木
'*              : 2010/07/12 Ver 002 FDB項目追加に対応 By 鈴木
'*    　　　　　: 2012/01/30 Ver 003 速度アップのためワークテーブルへの中間データ登録を廃止しサブクエリ化 By 酒匂
'************************************************************************
    Dim xSql As String
    xSql = ""
    If vintKigyoFlg = 0 Then
        xSql = xSql & "  LEFT JOIN"
        xSql = xSql & "       M_FDB商品情報_表示1 WITH(NOLOCK)"
        xSql = xSql & "    ON M_FDB商品情報_商品基本他.業者CD                     = M_FDB商品情報_表示1.業者CD"
        xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカーコード             = M_FDB商品情報_表示1.メーカーコード"
        xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカープライベートコード = M_FDB商品情報_表示1.メーカープライベートコード"
        xSql = xSql & "   AND M_FDB商品情報_商品基本他.共通商品コード             = M_FDB商品情報_表示1.共通商品コード"
        xSql = xSql & "  LEFT JOIN"
        xSql = xSql & "       M_FDB商品情報_表示2 WITH(NOLOCK)"
        xSql = xSql & "    ON M_FDB商品情報_商品基本他.業者CD                     = M_FDB商品情報_表示2.業者CD"
        xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカーコード             = M_FDB商品情報_表示2.メーカーコード"
        xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカープライベートコード = M_FDB商品情報_表示2.メーカープライベートコード"
        xSql = xSql & "   AND M_FDB商品情報_商品基本他.共通商品コード             = M_FDB商品情報_表示2.共通商品コード"
        xSql = xSql & "  LEFT JOIN"
        xSql = xSql & "       M_FDB商品情報_品質詳細 WITH(NOLOCK)"
        xSql = xSql & "    ON M_FDB商品情報_商品基本他.業者CD                     = M_FDB商品情報_品質詳細.業者CD"
        xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカーコード             = M_FDB商品情報_品質詳細.メーカーコード"
        xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカープライベートコード = M_FDB商品情報_品質詳細.メーカープライベートコード"
        xSql = xSql & "   AND M_FDB商品情報_商品基本他.共通商品コード             = M_FDB商品情報_品質詳細.共通商品コード"
        xSql = xSql & "  LEFT JOIN"
        xSql = xSql & "       M_FDB商品情報_品質詳細2 WITH(NOLOCK)"
        xSql = xSql & "    ON M_FDB商品情報_商品基本他.業者CD                     = M_FDB商品情報_品質詳細2.業者CD"
        xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカーコード             = M_FDB商品情報_品質詳細2.メーカーコード"
        xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカープライベートコード = M_FDB商品情報_品質詳細2.メーカープライベートコード"
        xSql = xSql & "   AND M_FDB商品情報_商品基本他.共通商品コード             = M_FDB商品情報_品質詳細2.共通商品コード"
        xSql = xSql & "  LEFT JOIN"
        xSql = xSql & "       M_FDB商品情報_価格他 WITH(NOLOCK)"
        xSql = xSql & "    ON M_FDB商品情報_商品基本他.メーカーコード             = M_FDB商品情報_価格他.メーカーコード "
        xSql = xSql & "   AND M_FDB商品情報_商品基本他.業者CD                     = M_FDB商品情報_価格他.業者CD "
        xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカープライベートコード = M_FDB商品情報_価格他.メーカープライベートコード "
        xSql = xSql & "   AND M_FDB商品情報_商品基本他.共通商品コード             = M_FDB商品情報_価格他.共通商品コード "
        xSql = xSql & "  LEFT JOIN"
        xSql = xSql & "       M_FDB画像情報 WITH(NOLOCK)"
        xSql = xSql & "    ON M_FDB画像情報.画像区分 = 'G01' "
        xSql = xSql & "   AND M_FDB商品情報_商品基本他.業者CD                     = M_FDB画像情報.業者CD "
        xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカーコード             = M_FDB画像情報.メーカーコード "
        xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカープライベートコード = M_FDB画像情報.メーカープライベートコード "
        xSql = xSql & "   AND M_FDB商品情報_商品基本他.共通商品コード             = M_FDB画像情報.共通商品コード "
        xSql = xSql & "  LEFT JOIN"
        xSql = xSql & "       M_FDBASPIT使用期間 WITH(NOLOCK)"
        xSql = xSql & "    ON M_FDB商品情報_商品基本他.業者CD                     = M_FDBASPIT使用期間.業者CD"
        xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカーコード             = M_FDBASPIT使用期間.メーカーコード"
        xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカープライベートコード = M_FDBASPIT使用期間.メーカープライベートコード"
        xSql = xSql & "   AND M_FDB商品情報_商品基本他.共通商品コード             = M_FDBASPIT使用期間.共通商品コード"
    Else
        xSql = xSql & "  LEFT JOIN"
        xSql = xSql & "       M_FDB商品情報_表示1_企業 M_FDB商品情報_表示1 WITH(NOLOCK)"
        xSql = xSql & "    ON M_FDB商品情報_商品基本他.企業CD                     = M_FDB商品情報_表示1.企業CD"
        xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカーコード             = M_FDB商品情報_表示1.メーカーコード"
        xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカープライベートコード = M_FDB商品情報_表示1.メーカープライベートコード"
        xSql = xSql & "   AND M_FDB商品情報_商品基本他.共通商品コード             = M_FDB商品情報_表示1.共通商品コード"
        xSql = xSql & "  LEFT JOIN"
        xSql = xSql & "       M_FDB商品情報_表示2_企業 M_FDB商品情報_表示2 WITH(NOLOCK)"
        xSql = xSql & "    ON M_FDB商品情報_商品基本他.企業CD                     = M_FDB商品情報_表示2.企業CD"
        xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカーコード             = M_FDB商品情報_表示2.メーカーコード"
        xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカープライベートコード = M_FDB商品情報_表示2.メーカープライベートコード"
        xSql = xSql & "   AND M_FDB商品情報_商品基本他.共通商品コード             = M_FDB商品情報_表示2.共通商品コード"
        xSql = xSql & "  LEFT JOIN"
        xSql = xSql & "       M_FDB商品情報_品質詳細_企業 M_FDB商品情報_品質詳細 WITH(NOLOCK)"
        xSql = xSql & "    ON M_FDB商品情報_商品基本他.企業CD                     = M_FDB商品情報_品質詳細.企業CD"
        xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカーコード             = M_FDB商品情報_品質詳細.メーカーコード"
        xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカープライベートコード = M_FDB商品情報_品質詳細.メーカープライベートコード"
        xSql = xSql & "   AND M_FDB商品情報_商品基本他.共通商品コード             = M_FDB商品情報_品質詳細.共通商品コード"
        xSql = xSql & "  LEFT JOIN"
        xSql = xSql & "       M_FDB商品情報_品質詳細2_企業 M_FDB商品情報_品質詳細2 WITH(NOLOCK)"
        xSql = xSql & "    ON M_FDB商品情報_商品基本他.企業CD                     = M_FDB商品情報_品質詳細2.企業CD"
        xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカーコード             = M_FDB商品情報_品質詳細2.メーカーコード"
        xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカープライベートコード = M_FDB商品情報_品質詳細2.メーカープライベートコード"
        xSql = xSql & "   AND M_FDB商品情報_商品基本他.共通商品コード             = M_FDB商品情報_品質詳細2.共通商品コード"
        xSql = xSql & "  LEFT JOIN"
        xSql = xSql & "       M_FDB商品情報_価格他_企業 M_FDB商品情報_価格他 WITH(NOLOCK)"
        xSql = xSql & "    ON M_FDB商品情報_商品基本他.メーカーコード             = M_FDB商品情報_価格他.メーカーコード "
        xSql = xSql & "   AND M_FDB商品情報_商品基本他.企業CD                     = M_FDB商品情報_価格他.企業CD "
        xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカープライベートコード = M_FDB商品情報_価格他.メーカープライベートコード "
        xSql = xSql & "   AND M_FDB商品情報_商品基本他.共通商品コード             = M_FDB商品情報_価格他.共通商品コード "
        xSql = xSql & "  LEFT JOIN"
        xSql = xSql & "       M_FDB画像情報_企業 M_FDB画像情報 WITH(NOLOCK)"
        xSql = xSql & "    ON M_FDB画像情報.画像区分 = 'G01' "
        xSql = xSql & "   AND M_FDB商品情報_商品基本他.企業CD                     = M_FDB画像情報.企業CD "
        xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカーコード             = M_FDB画像情報.メーカーコード "
        xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカープライベートコード = M_FDB画像情報.メーカープライベートコード "
        xSql = xSql & "   AND M_FDB商品情報_商品基本他.共通商品コード             = M_FDB画像情報.共通商品コード "
        xSql = xSql & "  LEFT JOIN"
        xSql = xSql & "       M_FDBASPIT使用期間_企業 M_FDBASPIT使用期間 WITH(NOLOCK)"
        xSql = xSql & "    ON M_FDB商品情報_商品基本他.企業CD                     = M_FDBASPIT使用期間.企業CD"
        xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカーコード             = M_FDBASPIT使用期間.メーカーコード"
        xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカープライベートコード = M_FDBASPIT使用期間.メーカープライベートコード"
        xSql = xSql & "   AND M_FDB商品情報_商品基本他.共通商品コード             = M_FDBASPIT使用期間.共通商品コード"
    End If
    afGetSqlJOINFDBData = xSql
End Function


Public Function afGetSqlJOINFDBDataForSubQuery(vintKigyoFlg As Integer) As String
'************************************************************************
'*  関数名　　  : Private Function afGetSqlJOINFDBDataForSubQuery() AS String
'*  機能概要　  : JOIN句生成（サブクエリに使用）
'*  引数　　　  : vintKigyoFlg : 企業登録情報ﾌﾗｸﾞ(0:卸/ﾒｰｶｰ登録情報 1:企業登録情報)
'*  戻り値　　  : SQL文字列
'*  備考　　　  :
'*  更新履歴　  : 2012/01/30 Ver 003 新規作成：速度アップのためワークテーブルへの中間データ登録を廃止しサブクエリ化 By 酒匂
'************************************************************************
    Dim xSql As String
    xSql = ""
    xSql = xSql & "  LEFT JOIN"
    xSql = xSql & "       M_FDB_JICFSコード大分類 WITH(NOLOCK)"
    xSql = xSql & "    ON SUBSTRING(M_FDB商品情報_商品基本他.[ＪＩＣＦＳコード（標準分類）],1,1) = M_FDB_JICFSコード大分類.大分類CD "
    xSql = xSql & "  LEFT JOIN"
    xSql = xSql & "       M_FDB_JICFSコード中分類 WITH(NOLOCK)"
    xSql = xSql & "    ON SUBSTRING(M_FDB商品情報_商品基本他.[ＪＩＣＦＳコード（標準分類）],1,1) = M_FDB_JICFSコード中分類.大分類CD "
    xSql = xSql & "   AND SUBSTRING(M_FDB商品情報_商品基本他.[ＪＩＣＦＳコード（標準分類）],2,1) = M_FDB_JICFSコード中分類.中分類CD "
    xSql = xSql & "  LEFT JOIN"
    xSql = xSql & "       M_FDB_JICFSコード小分類 WITH(NOLOCK)"
    xSql = xSql & "    ON SUBSTRING(M_FDB商品情報_商品基本他.[ＪＩＣＦＳコード（標準分類）],1,1) = M_FDB_JICFSコード小分類.大分類CD "
    xSql = xSql & "   AND SUBSTRING(M_FDB商品情報_商品基本他.[ＪＩＣＦＳコード（標準分類）],2,1) = M_FDB_JICFSコード小分類.中分類CD "
    xSql = xSql & "   AND SUBSTRING(M_FDB商品情報_商品基本他.[ＪＩＣＦＳコード（標準分類）],3,2) = M_FDB_JICFSコード小分類.小分類CD "
    xSql = xSql & "  LEFT JOIN"
    xSql = xSql & "       M_FDB_JICFSコード細分類 WITH(NOLOCK)"
    xSql = xSql & "    ON SUBSTRING(M_FDB商品情報_商品基本他.[ＪＩＣＦＳコード（標準分類）],1,1) = M_FDB_JICFSコード細分類.大分類CD "
    xSql = xSql & "   AND SUBSTRING(M_FDB商品情報_商品基本他.[ＪＩＣＦＳコード（標準分類）],2,1) = M_FDB_JICFSコード細分類.中分類CD "
    xSql = xSql & "   AND SUBSTRING(M_FDB商品情報_商品基本他.[ＪＩＣＦＳコード（標準分類）],3,2) = M_FDB_JICFSコード細分類.小分類CD "
    xSql = xSql & "   AND SUBSTRING(M_FDB商品情報_商品基本他.[ＪＩＣＦＳコード（標準分類）],5,2) = M_FDB_JICFSコード細分類.細分類CD "
    xSql = xSql & "  LEFT JOIN"
    xSql = xSql & "       M_FDB内容量単位 WITH(NOLOCK)"
    xSql = xSql & "    ON M_FDB商品情報_商品基本他.内容量単位コード = M_FDB内容量単位.単位CD"
     If vintKigyoFlg = 0 Then
        xSql = xSql & "  LEFT JOIN"
        xSql = xSql & "       M_FDB画像情報 WITH(NOLOCK)"
        xSql = xSql & "    ON M_FDB画像情報.画像区分 = 'G01' "
        xSql = xSql & "   AND M_FDB商品情報_商品基本他.業者CD                     = M_FDB画像情報.業者CD "
        xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカーコード             = M_FDB画像情報.メーカーコード "
        xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカープライベートコード = M_FDB画像情報.メーカープライベートコード "
        xSql = xSql & "   AND M_FDB商品情報_商品基本他.共通商品コード             = M_FDB画像情報.共通商品コード "
        xSql = xSql & "  LEFT JOIN"
        xSql = xSql & "       M_FDBASPIT使用期間 WITH(NOLOCK)"
        xSql = xSql & "    ON M_FDB商品情報_商品基本他.業者CD                     = M_FDBASPIT使用期間.業者CD"
        xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカーコード             = M_FDBASPIT使用期間.メーカーコード"
        xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカープライベートコード = M_FDBASPIT使用期間.メーカープライベートコード"
        xSql = xSql & "   AND M_FDB商品情報_商品基本他.共通商品コード             = M_FDBASPIT使用期間.共通商品コード"
     Else
        xSql = xSql & "  LEFT JOIN"
        xSql = xSql & "       M_FDB画像情報_企業 M_FDB画像情報 WITH(NOLOCK)"
        xSql = xSql & "    ON M_FDB画像情報.画像区分 = 'G01' "
        xSql = xSql & "   AND M_FDB商品情報_商品基本他.企業CD                     = M_FDB画像情報.企業CD "
        xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカーコード             = M_FDB画像情報.メーカーコード "
        xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカープライベートコード = M_FDB画像情報.メーカープライベートコード "
        xSql = xSql & "   AND M_FDB商品情報_商品基本他.共通商品コード             = M_FDB画像情報.共通商品コード "
        xSql = xSql & "  LEFT JOIN"
        xSql = xSql & "       M_FDBASPIT使用期間_企業 M_FDBASPIT使用期間 WITH(NOLOCK)"
        xSql = xSql & "    ON M_FDB商品情報_商品基本他.企業CD                     = M_FDBASPIT使用期間.企業CD"
        xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカーコード             = M_FDBASPIT使用期間.メーカーコード"
        xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカープライベートコード = M_FDBASPIT使用期間.メーカープライベートコード"
        xSql = xSql & "   AND M_FDB商品情報_商品基本他.共通商品コード             = M_FDBASPIT使用期間.共通商品コード"
     End If
    afGetSqlJOINFDBDataForSubQuery = xSql
End Function

Public Function afGetSqlCommonWhere(varrWhereConditionTbl() As String) As String
'************************************************************************
'*  関数名　　: Private Function afGetSqlCommonWhere() AS String
'*  機能概要　: SQL文字列を取得する - FDBﾜｰｸﾃﾞｰﾀ登録のWhere部分
'*  引数　　　: varrWhereConditionTbl : 商品情報抽出条件
'*  戻り値　　: SQL文字列
'*  備考　　　:
'*  更新履歴　: 2009/11/17 Ver 001 版数を001とする By 鈴木
'************************************************************************
    Dim xSql As String
    xSql = ""
    'メーカープライベートコード - From
    If Trim(varrWhereConditionTbl(G_CON_WHERE_MAKERP_CD_FR, 0)) <> "" Then
        xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカープライベートコード >= '" & Trim(varrWhereConditionTbl(G_CON_WHERE_MAKERP_CD_FR, 0)) & "'"
    End If
    'メーカープライベートコード - To
    If Trim(varrWhereConditionTbl(G_CON_WHERE_MAKERP_CD_TO, 0)) <> "" Then
        xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカープライベートコード <= '" & Trim(varrWhereConditionTbl(G_CON_WHERE_MAKERP_CD_TO, 0)) & "'"
    End If
    '共通商品コード - From
    If Trim(varrWhereConditionTbl(G_CON_WHERE_COMMON_CD_FR, 0)) <> "" Then
        xSql = xSql & "   AND M_FDB商品情報_商品基本他.共通商品コード >= '" & Trim(varrWhereConditionTbl(G_CON_WHERE_COMMON_CD_FR, 0)) & "'"
    End If
    '共通商品コード - To
    If Trim(varrWhereConditionTbl(G_CON_WHERE_COMMON_CD_TO, 0)) <> "" Then
        xSql = xSql & "   AND M_FDB商品情報_商品基本他.共通商品コード <= '" & Trim(varrWhereConditionTbl(G_CON_WHERE_COMMON_CD_TO, 0)) & "'"
    End If
    '最終更新日付
    If Trim(varrWhereConditionTbl(G_CON_WHERE_LAST_UPDATE, 0)) <> "" Then
        xSql = xSql & " AND CASE WHEN IsNull(M_FDB商品情報_商品基本他.最新変更日付, '') <> ''"
        xSql = xSql & "          THEN M_FDB商品情報_商品基本他.最新変更日付"
        xSql = xSql & "          ELSE CASE WHEN IsNull(M_FDB商品情報_商品基本他.更新日付, '') <> ''"
        xSql = xSql & "                    THEN M_FDB商品情報_商品基本他.更新日付"
        xSql = xSql & "                    ELSE '9999/99/99'"
        xSql = xSql & "                END "
        xSql = xSql & "      END >= '" & Trim(varrWhereConditionTbl(G_CON_WHERE_LAST_UPDATE, 0)) & "'"
    End If
    
    afGetSqlCommonWhere = xSql
End Function


Public Function afGetSqlJoinWkToFoodInfo( _
        vintMode As Integer, _
        vlngKigyouCd As Long) As String
'************************************************************************
'*  関数名　　: Public Function afGetSqlJoinWkToFoodInfo() AS String
'*  機能概要　: WKﾃｰﾌﾞﾙと商品情報をJOINするSQLを取得する
'*  引数　　　: vintMode     : モード変数(2:仕入先 3:企業(卸/ﾒｰｶｰ登録商品) 4:企業(企業登録商品) 6:ﾒｰｶｰ)
'*      　　　: vlngKigyouCd : 企業CD
'*  戻り値　　: SQL文字列
'*  備考　　　:
'*  更新履歴　: 2009/11/17 Ver 001 版数を001とする By 鈴木
'*            : Rev 14.7.29  食の安心２次対応 by 土井
'*            : Rev 14.9.4   食の安心３次対応 by 西野
'*            : Rev 15.4.21  レスポンス対応 by tamura
'************************************************************************
    Dim xSql As String
    xSql = ""
    Select Case vintMode
        Case 2  '【仕入先ﾓｰﾄﾞ】
            ' WM_FDB商品情報 ← M_FDB商品情報_***
            '                ← M_FDB商品関連 ← M_業者企業食材
            xSql = xSql & "  LEFT JOIN"
            xSql = xSql & "       M_FDB商品情報_商品基本他 WITH(NOLOCK)"
            xSql = xSql & "    ON WM_FDB商品情報.商品情報業者CD             = M_FDB商品情報_商品基本他.業者CD "
            xSql = xSql & "   AND WM_FDB商品情報.メーカーコード             = M_FDB商品情報_商品基本他.メーカーコード "
            xSql = xSql & "   AND WM_FDB商品情報.メーカープライベートコード = M_FDB商品情報_商品基本他.メーカープライベートコード "
            xSql = xSql & "   AND WM_FDB商品情報.共通商品コード             = M_FDB商品情報_商品基本他.共通商品コード "
            xSql = xSql & "  LEFT JOIN"
            xSql = xSql & "       M_FDB商品関連 WITH(NOLOCK)"
            xSql = xSql & "    ON WM_FDB商品情報.商品情報業者CD             = CASE WHEN M_FDB商品関連.FDBFLG =1 THEN 0 ELSE M_FDB商品関連.業者CD END"
            xSql = xSql & "   AND WM_FDB商品情報.メーカーコード             = M_FDB商品関連.メーカーコード"
            xSql = xSql & "   AND WM_FDB商品情報.メーカープライベートコード = M_FDB商品関連.メーカープライベートコード"
            xSql = xSql & "   AND WM_FDB商品情報.共通商品コード             = M_FDB商品関連.共通商品コード"
            xSql = xSql & "  LEFT JOIN VM_企業業者食材一覧 WITH (NOLOCK)  "
            xSql = xSql & "    ON WM_FDB商品情報.業者CD = VM_企業業者食材一覧.業者CD  "
            xSql = xSql & "   AND WM_FDB商品情報.業者食材CD = VM_企業業者食材一覧.業者食材CD  "
            xSql = xSql & "   AND VM_企業業者食材一覧.業者CD = " & vlngKigyouCd
            xSql = xSql & "   AND EXISTS  "
            xSql = xSql & "         (SELECT M_企業仕入先.企業CD,仕入先CD "
            xSql = xSql & "            FROM M_企業仕入先 "
            xSql = xSql & "           INNER JOIN M_企業修正 "
            xSql = xSql & "                   ON M_企業仕入先.企業CD = M_企業修正.企業CD "
            xSql = xSql & "           WHERE M_企業修正.食の安心情報ｻｰﾋﾞｽ使用区分 = 1 "
            xSql = xSql & "           AND VM_企業業者食材一覧.企業CD = M_企業仕入先.企業CD "
            xSql = xSql & "           AND VM_企業業者食材一覧.業者CD = M_企業仕入先.仕入先CD "
            xSql = xSql & "         ) "
            
        Case 3  '【企業(自社登録以外)ﾓｰﾄﾞ】
            ' WM_FDB商品情報 ← M_FDB商品情報_***
            '                ← M_業者企業食材 ← M_企業食材
            xSql = xSql & "  LEFT JOIN"
            xSql = xSql & "       M_FDB商品情報_商品基本他 WITH(NOLOCK)"
            xSql = xSql & "    ON WM_FDB商品情報.商品情報業者CD             = M_FDB商品情報_商品基本他.業者CD "
            xSql = xSql & "   AND WM_FDB商品情報.メーカーコード             = M_FDB商品情報_商品基本他.メーカーコード "
            xSql = xSql & "   AND WM_FDB商品情報.メーカープライベートコード = M_FDB商品情報_商品基本他.メーカープライベートコード "
            xSql = xSql & "   AND WM_FDB商品情報.共通商品コード             = M_FDB商品情報_商品基本他.共通商品コード "
            xSql = xSql & "  LEFT JOIN"
            xSql = xSql & "       (SELECT *"
            xSql = xSql & "          FROM VM_企業業者食材一覧 WITH(NOLOCK)"
            xSql = xSql & "         WHERE VM_企業業者食材一覧.企業CD = " & vlngKigyouCd
            xSql = xSql & "           AND 企業反映日付 <> '' "
            xSql = xSql & "       ) VM_企業業者食材一覧"
            xSql = xSql & "    ON WM_FDB商品情報.業者CD     = VM_企業業者食材一覧.業者CD "
            xSql = xSql & "   AND WM_FDB商品情報.業者食材CD = VM_企業業者食材一覧.業者食材CD "
            xSql = xSql & "  LEFT JOIN"
            xSql = xSql & "              (SELECT CASE WHEN M_FDB商品関連.企業CD <> 0 THEN M_FDB商品関連.企業CD ELSE " & vlngKigyouCd & " END AS 企業CD,"
            xSql = xSql & "                      M_FDB商品関連.業者CD,"
            xSql = xSql & "                      CASE WHEN M_FDB商品関連.FDBFLG = 0 THEN M_FDB商品関連.業者CD ELSE 0 END AS 変換業者CD,"
            xSql = xSql & "                      M_FDB商品関連.FDBFLG,"
            xSql = xSql & "                      M_FDB商品関連.業者食材CD,"
            xSql = xSql & "                      M_FDB商品関連.メーカーコード,"
            xSql = xSql & "                      M_FDB商品関連.メーカープライベートコード,"
            xSql = xSql & "                      M_FDB商品関連.共通商品コード,"
            xSql = xSql & "                      M_FDB商品関連.ITFコード"
            xSql = xSql & "                 FROM (SELECT MAX(企業CD) AS 企業CD,"
            xSql = xSql & "                              業者CD,"
            xSql = xSql & "                              業者食材CD"
            xSql = xSql & "                         FROM M_FDB商品関連 WITH(NOLOCK)"
            xSql = xSql & "                        WHERE 企業CD = 0 OR 企業CD = " & vlngKigyouCd
            xSql = xSql & "                        GROUP BY 業者CD,業者食材CD"
            xSql = xSql & "                       )TBL_FDB商品関連"
            xSql = xSql & "            LEFT JOIN M_FDB商品関連 WITH(NOLOCK)"
            xSql = xSql & "                   ON TBL_FDB商品関連.業者CD            = M_FDB商品関連.業者CD"
            xSql = xSql & "                  AND TBL_FDB商品関連.企業CD            = M_FDB商品関連.企業CD"
            xSql = xSql & "                  AND TBL_FDB商品関連.業者食材CD        = M_FDB商品関連.業者食材CD"
            xSql = xSql & "               UNION"
            xSql = xSql & "               SELECT M_FDB商品関連_企業.企業CD,"
            xSql = xSql & "                      M_FDB商品関連_企業.業者CD,"
            xSql = xSql & "                      CASE WHEN M_FDB商品関連_企業.FDBFLG = 0 THEN M_FDB商品関連_企業.業者CD ELSE 0 END AS 変換業者CD,"
            xSql = xSql & "                      M_FDB商品関連_企業.FDBFLG,"
            xSql = xSql & "                      M_FDB商品関連_企業.業者食材CD,"
            xSql = xSql & "                      M_FDB商品関連_企業.メーカーコード,"
            xSql = xSql & "                      M_FDB商品関連_企業.メーカープライベートコード,"
            xSql = xSql & "                      M_FDB商品関連_企業.共通商品コード,"
            xSql = xSql & "                      M_FDB商品関連_企業.ITFコード"
            xSql = xSql & "                 FROM M_FDB商品関連_企業 WITH(NOLOCK)"
            xSql = xSql & "                WHERE 企業CD = 0 OR 企業CD = " & vlngKigyouCd
            xSql = xSql & "        )M_FDB商品関連"
            xSql = xSql & "    ON WM_FDB商品情報.商品情報業者CD             = M_FDB商品関連.変換業者CD"
            xSql = xSql & "   AND WM_FDB商品情報.メーカーコード             = M_FDB商品関連.メーカーコード"
            xSql = xSql & "   AND WM_FDB商品情報.メーカープライベートコード = M_FDB商品関連.メーカープライベートコード"
            xSql = xSql & "   AND WM_FDB商品情報.共通商品コード             = M_FDB商品関連.共通商品コード"
            xSql = xSql & "   AND WM_FDB商品情報.業者食材CD                 = M_FDB商品関連.業者食材CD"
            'Rev 14.9.4 Add
        Case 4 '【企業(自社登録)ﾓｰﾄﾞ】
            ' WM_FDB商品情報 ← M_FDB商品情報_***
            '                ← M_業者企業食材 ← M_企業食材
            xSql = xSql & "  LEFT JOIN"
            xSql = xSql & "       M_FDB商品情報_商品基本他_企業 M_FDB商品情報_商品基本他 WITH(NOLOCK)"
            xSql = xSql & "    ON WM_FDB商品情報.商品情報業者CD             = M_FDB商品情報_商品基本他.企業CD "
            xSql = xSql & "   AND WM_FDB商品情報.メーカーコード             = M_FDB商品情報_商品基本他.メーカーコード "
            xSql = xSql & "   AND WM_FDB商品情報.メーカープライベートコード = M_FDB商品情報_商品基本他.メーカープライベートコード "
            xSql = xSql & "   AND WM_FDB商品情報.共通商品コード             = M_FDB商品情報_商品基本他.共通商品コード "
            xSql = xSql & "  LEFT JOIN "
            xSql = xSql & "       (SELECT *"
            xSql = xSql & "          FROM VM_企業業者食材一覧 WITH(NOLOCK)"
            xSql = xSql & "         WHERE VM_企業業者食材一覧.企業CD = " & vlngKigyouCd
            xSql = xSql & "           AND 企業反映日付 <> '' "
            xSql = xSql & "       ) VM_企業業者食材一覧"
            xSql = xSql & "    ON WM_FDB商品情報.業者CD     = VM_企業業者食材一覧.業者CD "
            xSql = xSql & "   AND WM_FDB商品情報.業者食材CD = VM_企業業者食材一覧.業者食材CD "
            xSql = xSql & "  LEFT JOIN"
            xSql = xSql & "       M_FDB商品関連_企業 M_FDB商品関連 WITH(NOLOCK)"
            xSql = xSql & "    ON WM_FDB商品情報.商品情報業者CD             = CASE WHEN M_FDB商品関連.FDBFLG =1 THEN 0 ELSE M_FDB商品関連.業者CD END"
            xSql = xSql & "   AND WM_FDB商品情報.メーカーコード             = M_FDB商品関連.メーカーコード"
            xSql = xSql & "   AND WM_FDB商品情報.メーカープライベートコード = M_FDB商品関連.メーカープライベートコード"
            xSql = xSql & "   AND WM_FDB商品情報.共通商品コード             = M_FDB商品関連.共通商品コード"
            'Rev 14.9.4 Add
        Case 6 '【ﾒｰｶｰﾓｰﾄﾞ】
            ' WM_FDB商品情報 ← M_FDB商品情報_***
            xSql = xSql & "  LEFT JOIN"
            xSql = xSql & "       M_FDB商品情報_商品基本他 WITH(NOLOCK)"
            xSql = xSql & "    ON WM_FDB商品情報.商品情報業者CD             = M_FDB商品情報_商品基本他.業者CD "
            xSql = xSql & "   AND WM_FDB商品情報.メーカーコード             = M_FDB商品情報_商品基本他.メーカーコード "
            xSql = xSql & "   AND WM_FDB商品情報.メーカープライベートコード = M_FDB商品情報_商品基本他.メーカープライベートコード "
            xSql = xSql & "   AND WM_FDB商品情報.共通商品コード             = M_FDB商品情報_商品基本他.共通商品コード "
    End Select
    afGetSqlJoinWkToFoodInfo = xSql
End Function


Public Function afGetSqlJoinTableFdbToFood( _
        vintMode As Integer, _
        vlngKigyoCode As Long, _
        vintFlgKigyoRegist As Integer, _
        vlngConditionKigyoCode As Long)
'************************************************************************
'*  関数名      : Public Function afGetSqlJoinTableFdbToFood()
'*  機能概要    : FDB商品情報と食材情報の関連付け用のサブクエリを取得する
'*  引数        : vintMode                : 処理モード(2:仕入先 3:企業)
'*              : vlngKigyoCode           : 企業コード
'*              : vintFlgKigyoRegist      : 企業登録フラグ(0:仕入先/メーカー登録情報 1:企業登録情報 2:両方)
'*              : vlngConditionKigyoCode  : 企業コード(画面選択企業/仕入先CD vintMode=2の場合、選択企業 vintMode=3の場合、選択仕入先 となる。全て選択時は、0)
'*  戻り値      : SQL文字列
'*  備考        :
'*  更新履歴    : 2010/11/17 Ver 001 新規作成  by 鈴木
'*              : Rev 15.4.21  レスポンス対応  by tamura
'*              : Rev 15.5.19  商品関連有無が画面で選択した企業/仕入先以外で関連付けされたものも対象となるバグ修正 by tamura
'************************************************************************
    Dim xSql
    afGetSqlJoinTableFdbToFood = ""
    
    'SQLを作成
    xSql = ""
    Select Case CStr(vintMode)
        Case "2"    '仕入先の場合
            xSql = xSql & "SELECT 企業CD"
            xSql = xSql & "     , 業者CD"
            xSql = xSql & "     , 業者食材CD"
            xSql = xSql & "     , CASE WHEN FDBFLG = 1"
            xSql = xSql & "            THEN 0"
            xSql = xSql & "            ELSE 業者CD"
            xSql = xSql & "        END AS 変換業者CD"
            xSql = xSql & "     , メーカーコード"
            xSql = xSql & "     , メーカープライベートコード"
            xSql = xSql & "     , 共通商品コード"
            xSql = xSql & "     , 0 AS 企業登録FLG"
            xSql = xSql & "  FROM M_FDB商品関連 WITH(NOLOCK)"
            xSql = xSql & " WHERE 業者CD = " & vlngKigyoCode
            '選択企業名称が全て以外の場合
            If vlngConditionKigyoCode <> 0 Then
                xSql = xSql & "   AND (M_FDB商品関連.企業CD = " & vlngConditionKigyoCode
                xSql = xSql & "        OR M_FDB商品関連.企業CD = 0)"
            End If
        Case "3"    '企業の場合
            xSql = xSql & "SELECT IsNull(M_FDB商品関連_企業.企業CD                    , M_FDB商品関連.企業CD                    ) AS 企業CD"
            xSql = xSql & "     , IsNull(M_FDB商品関連_企業.業者CD                    , M_FDB商品関連.業者CD                    ) AS 業者CD"
            xSql = xSql & "     , IsNull(M_FDB商品関連_企業.業者食材CD                , M_FDB商品関連.業者食材CD                ) AS 業者食材CD"
            xSql = xSql & "     , IsNull(M_FDB商品関連_企業.変換業者CD                , M_FDB商品関連.変換業者CD                ) AS 変換業者CD"
            xSql = xSql & "     , IsNull(M_FDB商品関連_企業.メーカーコード            , M_FDB商品関連.メーカーコード            ) AS メーカーコード"
            xSql = xSql & "     , IsNull(M_FDB商品関連_企業.メーカープライベートコード, M_FDB商品関連.メーカープライベートコード) AS メーカープライベートコード"
            xSql = xSql & "     , IsNull(M_FDB商品関連_企業.共通商品コード            , M_FDB商品関連.共通商品コード            ) AS 共通商品コード"
            xSql = xSql & "     , IsNull(M_FDB商品関連_企業.企業登録FLG               , M_FDB商品関連.企業登録FLG               ) AS 企業登録FLG"
            xSql = xSql & "  FROM (SELECT 企業CD"
            xSql = xSql & "             , 業者CD"
            xSql = xSql & "             , 業者食材CD"
            xSql = xSql & "             , CASE WHEN FDBFLG = 1"
            xSql = xSql & "                    THEN 0"
            xSql = xSql & "                    ELSE CASE WHEN TBLFLG = 0"
            xSql = xSql & "                              THEN 業者CD"
            xSql = xSql & "                              ELSE 企業CD"
            xSql = xSql & "                          END"
            xSql = xSql & "                END AS 変換業者CD"
            xSql = xSql & "             , メーカーコード"
            xSql = xSql & "             , メーカープライベートコード"
            xSql = xSql & "             , 共通商品コード"
            xSql = xSql & "             , CASE WHEN TBLFLG = 0 THEN 0 ELSE 1 END AS 企業登録FLG"
            xSql = xSql & "          FROM M_FDB商品関連_企業 WITH(NOLOCK)"
            xSql = xSql & "         WHERE 企業CD = " & vlngKigyoCode
            '選択仕入先名称が全て以外の場合
            If vlngConditionKigyoCode <> 0 Then
                xSql = xSql & "   AND M_FDB商品関連_企業.業者CD = " & vlngConditionKigyoCode
            End If
            xSql = xSql & "       ) M_FDB商品関連_企業"
            xSql = xSql & "  FULL JOIN"
            xSql = xSql & "       (SELECT " & vlngKigyoCode & " AS 企業CD"
            xSql = xSql & "             , M_FDB商品関連.業者CD"
            xSql = xSql & "             , M_FDB商品関連.業者食材CD"
            xSql = xSql & "             , CASE WHEN M_FDB商品関連.FDBFLG = 1 THEN 0 ELSE M_FDB商品関連.業者CD END AS 変換業者CD"
            xSql = xSql & "             , M_FDB商品関連.メーカーコード"
            xSql = xSql & "             , M_FDB商品関連.メーカープライベートコード"
            xSql = xSql & "             , M_FDB商品関連.共通商品コード"
            xSql = xSql & "             , 0 AS 企業登録FLG"
            xSql = xSql & "          FROM M_FDB商品関連 WITH(NOLOCK)"
            xSql = xSql & "         INNER JOIN"
            xSql = xSql & "               (SELECT 業者CD"
            xSql = xSql & "                     , MAX(企業CD) AS 企業CD"
            xSql = xSql & "                     , 業者食材CD"
            xSql = xSql & "                  FROM M_FDB商品関連 WITH(NOLOCK)"
            xSql = xSql & "                 WHERE 企業CD = 0 OR 企業CD = " & vlngKigyoCode
            xSql = xSql & "                 GROUP BY"
            xSql = xSql & "                       業者CD"
            xSql = xSql & "                     , 業者食材CD"
            xSql = xSql & "               ) WK_TBL"
            xSql = xSql & "            ON M_FDB商品関連.業者CD = WK_TBL.業者CD"
            xSql = xSql & "           AND M_FDB商品関連.企業CD = WK_TBL.企業CD"
            xSql = xSql & "           AND M_FDB商品関連.業者食材CD = WK_TBL.業者食材CD"
            xSql = xSql & "       ) M_FDB商品関連"
            xSql = xSql & "    ON M_FDB商品関連_企業.変換業者CD                 = M_FDB商品関連.変換業者CD"
            xSql = xSql & "   AND M_FDB商品関連_企業.メーカーコード             = M_FDB商品関連.メーカーコード"
            xSql = xSql & "   AND M_FDB商品関連_企業.メーカープライベートコード = M_FDB商品関連.メーカープライベートコード"
            xSql = xSql & "   AND M_FDB商品関連_企業.共通商品コード             = M_FDB商品関連.共通商品コード"
            Select Case CStr(vintFlgKigyoRegist)
                Case "0"
                    xSql = xSql & " WHERE IsNull(M_FDB商品関連_企業.企業登録FLG, M_FDB商品関連.企業登録FLG) = 0"
                Case "1"
                    xSql = xSql & " WHERE IsNull(M_FDB商品関連_企業.企業登録FLG, M_FDB商品関連.企業登録FLG) = 1"
            End Select
    End Select
    
    'SQLを返却
    afGetSqlJoinTableFdbToFood = xSql
    
End Function


Public Function afGetSqlJoinSearchFdbInfo(vintKigyoFlg, vtypeTargetPattern As TYPE_PATTERN_DATA) As String
'************************************************************************
'*  関数名　　  : Private Function afGetSqlJoinSearchFdbInfo() AS String
'*  機能概要　  : SQLの検索用FDB情報テーブルJOIN部を取得する
'*  引数　　　  : vintKigyoFlg : 企業登録情報ﾌﾗｸﾞ(0:卸/ﾒｰｶｰ登録情報 1:企業登録情報)
'*              : vtypeTargetPattern   : DLﾊﾟﾀｰﾝ情報
'*  戻り値　　  : SQL文字列
'*  備考　　　  :
'*  更新履歴　  : 2009/11/17 Ver 001 版数を001とする By 鈴木
'*              : 2010/07/12 Ver 002 FDB項目追加に対応 By 鈴木
'************************************************************************
    Dim xSql As String
    Dim xIdx As Integer
    Dim xarrFdbTable(12) As String
    xarrFdbTable(0) = "M_FDB商品情報_ｱﾚﾙｹﾞﾝ他"
    xarrFdbTable(1) = "M_FDB商品情報_価格他"
    xarrFdbTable(2) = "M_FDB商品情報_品質詳細"
    xarrFdbTable(3) = "M_FDB商品情報_品質詳細2"
    xarrFdbTable(4) = "M_FDB商品情報_品質一般"
    xarrFdbTable(5) = "M_FDB商品情報_表示1"
    xarrFdbTable(6) = "M_FDB商品情報_表示2"
    xarrFdbTable(7) = "M_FDB商品情報_表示用栄養成分"
    xarrFdbTable(8) = "M_FDB商品情報_計算用栄養成分"
    xarrFdbTable(9) = "M_FDBASPIT使用期間"
    xarrFdbTable(10) = "M_FDBITF情報"
    xarrFdbTable(11) = "M_FDB内訳情報"
    xarrFdbTable(12) = "M_FDB画像情報"
    xSql = ""
    For xIdx = 0 To UBound(xarrFdbTable)
   
        xSql = xSql & "  LEFT JOIN"
        If xIdx = 0 Then
            xSql = xSql & " ( SELECT "
            xSql = xSql & "      M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[メーカーコード] "
            xSql = xSql & "     ,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[メーカープライベートコード] "
            xSql = xSql & "     ,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[共通商品コード] "
            xSql = xSql & "     ,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[アレルギー物質：小麦] "
            xSql = xSql & "     ,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[アレルギー物質：そば] "
            xSql = xSql & "     ,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[アレルギー物質：卵] "
            xSql = xSql & "     ,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[アレルギー物質：乳] "
            xSql = xSql & "     ,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[アレルギー物質：落花生] "
            xSql = xSql & "     ,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[推奨以下のアレルギー物質確認実施] "
            xSql = xSql & "     ,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[アレルギー物質：あわび] "
            xSql = xSql & "     ,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[アレルギー物質：いか] "
            xSql = xSql & "     ,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[アレルギー物質：いくら] "
            xSql = xSql & "     ,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[アレルギー物質：えび] "
            xSql = xSql & "     ,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[アレルギー物質：オレンジ] "
            xSql = xSql & "     ,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[アレルギー物質：かに] "
            xSql = xSql & "     ,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[アレルギー物質：キウイフルーツ] "
            xSql = xSql & "     ,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[アレルギー物質：牛肉] "
            xSql = xSql & "     ,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[アレルギー物質：くるみ] "
            xSql = xSql & "     ,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[アレルギー物質：さけ] "
            xSql = xSql & "     ,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[アレルギー物質：さば] "
            xSql = xSql & "     ,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[アレルギー物質：大豆] "
            xSql = xSql & "     ,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[アレルギー物質：鶏肉] "
            xSql = xSql & "     ,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[アレルギー物質：豚肉] "
            xSql = xSql & "     ,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[アレルギー物質：まつたけ] "
            xSql = xSql & "     ,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[アレルギー物質：もも] "
            xSql = xSql & "     ,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[アレルギー物質：やまいも] "
            xSql = xSql & "     ,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[アレルギー物質：りんご] "
            xSql = xSql & "     ,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[アレルギー物質：ゼラチン] "
            xSql = xSql & "     ,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[アレルギー物質：バナナ] "
            xSql = xSql & "     ,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[アレルギー物質：魚介類] "
            xSql = xSql & "     ,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[主原料の遺伝子組み換え区分] "
            xSql = xSql & "     ,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[主原料の遺伝子組み換え表示の有無] "
            xSql = xSql & "     ,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[主原料の遺伝子組み換え義務表示] "
            xSql = xSql & "     ,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[アレルギー物質：カシューナッツ] "
            xSql = xSql & "     ,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[アレルギー物質：ごま] "
            xSql = xSql & "     ,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他_特定ﾕｰｻﾞ専用.[アレルギー物質：アーモンド] "
            xSql = xSql & "     ,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[ﾕｰｻﾞID] "
            xSql = xSql & "     ,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[更新日付] "
            
            If vintKigyoFlg <> 1 Then
                '卸/ﾒｰｶｰ登録
                xSql = xSql & " ,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[業者CD] "
                xSql = xSql & " FROM M_FDB商品情報_ｱﾚﾙｹﾞﾝ他 WITH(NOLOCK) "
            Else
                '企業登録
                xSql = xSql & " ,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[企業CD] "
                xSql = xSql & " FROM M_FDB商品情報_ｱﾚﾙｹﾞﾝ他_企業 M_FDB商品情報_ｱﾚﾙｹﾞﾝ他 WITH(NOLOCK) "
            End If
            
            xSql = xSql & " LEFT JOIN "

            If vintKigyoFlg <> 1 Then
                '卸/ﾒｰｶｰ登録
                xSql = xSql & " M_FDB商品情報_ｱﾚﾙｹﾞﾝ他_特定ﾕｰｻﾞ専用 WITH(NOLOCK) "
                xSql = xSql & " ON M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.業者CD= M_FDB商品情報_ｱﾚﾙｹﾞﾝ他_特定ﾕｰｻﾞ専用.業者CD "
            Else
                '企業登録
                xSql = xSql & " M_FDB商品情報_ｱﾚﾙｹﾞﾝ他_特定ﾕｰｻﾞ専用_企業 M_FDB商品情報_ｱﾚﾙｹﾞﾝ他_特定ﾕｰｻﾞ専用 WITH(NOLOCK) "
                xSql = xSql & " ON M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.企業CD= M_FDB商品情報_ｱﾚﾙｹﾞﾝ他_特定ﾕｰｻﾞ専用.企業CD "

            End If
        
            xSql = xSql & "   AND M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.メーカーコード             = M_FDB商品情報_ｱﾚﾙｹﾞﾝ他_特定ﾕｰｻﾞ専用.メーカーコード "
            xSql = xSql & "   AND M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.メーカープライベートコード = M_FDB商品情報_ｱﾚﾙｹﾞﾝ他_特定ﾕｰｻﾞ専用.メーカープライベートコード "
            xSql = xSql & "   AND M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.共通商品コード             = M_FDB商品情報_ｱﾚﾙｹﾞﾝ他_特定ﾕｰｻﾞ専用.共通商品コード "
            xSql = xSql & "   AND EXISTS"
            xSql = xSql & "     (SELECT *"
            xSql = xSql & "      FROM MNT_FDB特定ﾕｰｻﾞ WITH(NOLOCK)"
            xSql = xSql & "      WHERE 利用者区分 = " & vtypeTargetPattern.intDLUserKigyoKbn
            xSql = xSql & "      AND 企業CD = " & vtypeTargetPattern.lngDLUserKigyoCd
            xSql = xSql & "      )"
            
            xSql = xSql & " ) AS M_FDB商品情報_ｱﾚﾙｹﾞﾝ他 "
            
            If vintKigyoFlg <> 1 Then
                '卸/ﾒｰｶｰ登録
                xSql = xSql & "    ON M_FDB商品情報_商品基本他.業者CD                     = M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.業者CD "
            Else
                '企業登録
                xSql = xSql & "    ON M_FDB商品情報_商品基本他.企業CD                     = M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.企業CD "
            End If
        
        Else
        
            If vintKigyoFlg <> 1 Then
                '卸/ﾒｰｶｰ登録
                xSql = xSql & "       " & xarrFdbTable(xIdx) & " WITH(NOLOCK)"
                xSql = xSql & "    ON M_FDB商品情報_商品基本他.業者CD                     = " & xarrFdbTable(xIdx) & ".業者CD "
            Else
                '企業登録
                xSql = xSql & "       " & xarrFdbTable(xIdx) & "_企業 " & xarrFdbTable(xIdx) & " WITH(NOLOCK)"
                xSql = xSql & "    ON M_FDB商品情報_商品基本他.企業CD                     = " & xarrFdbTable(xIdx) & ".企業CD "
            End If
        
        End If
        xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカーコード             = " & xarrFdbTable(xIdx) & ".メーカーコード "
        xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカープライベートコード = " & xarrFdbTable(xIdx) & ".メーカープライベートコード "
        xSql = xSql & "   AND M_FDB商品情報_商品基本他.共通商品コード             = " & xarrFdbTable(xIdx) & ".共通商品コード "

    Next
    
    afGetSqlJoinSearchFdbInfo = xSql
End Function


Public Function afGetSearchSql_GFoodName(vstrInputText As String)
'************************************************************************
'*  関数名　　: afGetSearchSql_GFoodName()
'*  機能概要　: 業者食材名称の検索条件SQLを取得する
'*  引数　　　: vstrInputText : あいまい検索テキスト入力
'*  戻り値　　: " AND (条件) "という型式のSQL文
'*  備考　　　:
'*  更新履歴　: 2010/10/18 Ver 001 新規作成  by 鈴木
'*            : Rev 14.7.29  食の安心２次対応 by 土井
'************************************************************************
    Dim xSql As String
    
    'SQL文を生成
    xSql = ""
    If vstrInputText <> "" Then
        xSql = xSql & " AND (   VM_企業業者食材一覧.業者食材名称   Like '%" & vstrInputText & "%'"
        xSql = xSql & "      OR VM_企業業者食材一覧.業者食材ｶﾅ名称 Like '%" & vstrInputText & "%'"
        xSql = xSql & "     )"
    End If
    
    'SQL文を返却
    afGetSearchSql_GFoodName = xSql
    
End Function

Public Function afGetSearchSql_ShokuzaiName(vstrInputText As String)
'************************************************************************
'*  関数名　　: afGetSearchSql_ShokuzaiName()
'*  機能概要　: 企業食材名称の検索条件SQLを取得する
'*  引数　　　: vstrInputText : あいまい検索テキスト入力
'*  戻り値　　: " AND (条件) "という型式のSQL文
'*  備考　　　:
'*  更新履歴　: 2010/10/18 Ver 001 新規作成  by 鈴木
'*            : Rev 14.7.29  食の安心２次対応 by 土井
'************************************************************************
    Dim xSql As String
    
    'SQL文を生成
    xSql = ""
    If vstrInputText <> "" Then
        xSql = xSql & " AND (   VM_企業業者食材一覧.企業食材名称   Like '%" & vstrInputText & "%'"
        xSql = xSql & "      OR VM_企業業者食材一覧.企業食材ｶﾅ名称 Like '%" & vstrInputText & "%'"
        xSql = xSql & "     )"
    End If
    
    'SQL文を返却
    afGetSearchSql_ShokuzaiName = xSql
    
End Function

Public Function afGetSearchSql_ShohinName(vstrInputText As String, vstrSearchKubun As String)
'************************************************************************
'*  関数名      : afGetSearchSql_ShohinName()
'*  機能概要    : 商品名称の検索条件SQLを取得する
'*  引数        : vstrInputText   : あいまい検索テキスト入力
'*              : vstrSearchKubun : 検索区分
'*  戻り値      : " AND (条件) "という型式のSQL文
'*  備考        :
'*  更新履歴    : 2010/10/18 Ver 001 新規作成  by 鈴木
'************************************************************************
    Dim xSql As String
    Dim xSqlTemp As String
    Dim xSqlSearch As String
    
    'SQL文を生成
    xSql = ""
    xSqlTemp = ""
    xSqlSearch = ""
    If vstrInputText <> "" Then
        Select Case vstrSearchKubun
            Case G_CON_SEARCH_KUBUN_AND, G_CON_SEARCH_KUBUN_OR 'ANDまたはOR
                xSqlTemp = xSqlTemp & "(   M_FDB商品情報_商品基本他.[メーカー正式商品名]         Like '%" & G_CON_SEARCH_REPLACE & "%'"
                xSqlTemp = xSqlTemp & " OR M_FDB商品情報_商品基本他.[メーカー正式商品名（カナ）] Like '%" & G_CON_SEARCH_REPLACE & "%'"
                xSqlTemp = xSqlTemp & " OR M_FDB商品情報_商品基本他.[商品名(漢字)]               Like '%" & G_CON_SEARCH_REPLACE & "%'"
                xSqlTemp = xSqlTemp & " OR M_FDB商品情報_商品基本他.[商品名・長]                 Like '%" & G_CON_SEARCH_REPLACE & "%'"
                xSqlTemp = xSqlTemp & " OR M_FDB商品情報_商品基本他.[商品名・短]                 Like '%" & G_CON_SEARCH_REPLACE & "%'"
                xSqlTemp = xSqlTemp & " OR M_FDB商品情報_商品基本他.[商品カナ名・長]             Like '%" & G_CON_SEARCH_REPLACE & "%'"
                xSqlTemp = xSqlTemp & " OR M_FDB商品情報_商品基本他.[商品カナ名・短]             Like '%" & G_CON_SEARCH_REPLACE & "%'"
                xSqlTemp = xSqlTemp & ")"
            Case G_CON_SEARCH_KUBUN_NONE '含まない
                xSqlTemp = xSqlTemp & "(    M_FDB商品情報_商品基本他.[メーカー正式商品名]         Not Like '%" & G_CON_SEARCH_REPLACE & "%'"
                xSqlTemp = xSqlTemp & " AND M_FDB商品情報_商品基本他.[メーカー正式商品名（カナ）] Not Like '%" & G_CON_SEARCH_REPLACE & "%'"
                xSqlTemp = xSqlTemp & " AND M_FDB商品情報_商品基本他.[商品名(漢字)]               Not Like '%" & G_CON_SEARCH_REPLACE & "%'"
                xSqlTemp = xSqlTemp & " AND M_FDB商品情報_商品基本他.[商品名・長]                 Not Like '%" & G_CON_SEARCH_REPLACE & "%'"
                xSqlTemp = xSqlTemp & " AND M_FDB商品情報_商品基本他.[商品名・短]                 Not Like '%" & G_CON_SEARCH_REPLACE & "%'"
                xSqlTemp = xSqlTemp & " AND M_FDB商品情報_商品基本他.[商品カナ名・長]             Not Like '%" & G_CON_SEARCH_REPLACE & "%'"
                xSqlTemp = xSqlTemp & " AND M_FDB商品情報_商品基本他.[商品カナ名・短]             Not Like '%" & G_CON_SEARCH_REPLACE & "%'"
                xSqlTemp = xSqlTemp & ")"
        End Select
        '入力あいまい検索文字列の半角・全角スペースを区切り文字に置換
        vstrInputText = Replace(vstrInputText, " ", ",")    '半角スペース → 『,』
        vstrInputText = Replace(vstrInputText, "　", ",")   '全角スペース → 『,』
        xSqlSearch = afGetMultiSerchSql(vstrInputText, xSqlTemp, vstrSearchKubun)
        If xSqlSearch <> "" Then
            xSql = xSql & " AND ( " & xSqlSearch & " ) "
        End If
    End If
    
    'SQL文を返却
    afGetSearchSql_ShohinName = xSql
    
End Function

Public Function afGetSearchSql_Kikaku(vstrInputText As String, vstrSearchKubun As String)
'************************************************************************
'*  関数名      : afGetSearchSql_Kikaku()
'*  機能概要    : 規格の検索条件SQLを取得する
'*  引数        : vstrInputText   : あいまい検索テキスト入力
'*              : vstrSearchKubun : 検索区分
'*  戻り値      : " AND (条件) "という型式のSQL文
'*  備考        :
'*  更新履歴    : 2010/10/18 Ver 001 新規作成  by 鈴木
'************************************************************************
    Dim xSql As String
    Dim xSqlTemp As String
    Dim xSqlSearch As String
    
    'SQL文を生成
    xSql = ""
    xSqlTemp = ""
    xSqlSearch = ""
    If vstrInputText <> "" Then
        Select Case vstrSearchKubun
            Case G_CON_SEARCH_KUBUN_AND, G_CON_SEARCH_KUBUN_OR 'ANDまたはOR
                xSqlTemp = xSqlTemp & "(   M_FDB商品情報_商品基本他.[メーカー正式商品名]         Like '%" & G_CON_SEARCH_REPLACE & "%'"
                xSqlTemp = xSqlTemp & " OR M_FDB商品情報_商品基本他.[メーカー正式商品名（カナ）] Like '%" & G_CON_SEARCH_REPLACE & "%'"
                xSqlTemp = xSqlTemp & " OR M_FDB商品情報_商品基本他.[商品名(漢字)]               Like '%" & G_CON_SEARCH_REPLACE & "%'"
                xSqlTemp = xSqlTemp & " OR M_FDB商品情報_商品基本他.[商品名・長]                 Like '%" & G_CON_SEARCH_REPLACE & "%'"
                xSqlTemp = xSqlTemp & " OR M_FDB商品情報_商品基本他.[商品名・短]                 Like '%" & G_CON_SEARCH_REPLACE & "%'"
                xSqlTemp = xSqlTemp & " OR M_FDB商品情報_商品基本他.[商品カナ名・長]             Like '%" & G_CON_SEARCH_REPLACE & "%'"
                xSqlTemp = xSqlTemp & " OR M_FDB商品情報_商品基本他.[商品カナ名・短]             Like '%" & G_CON_SEARCH_REPLACE & "%'"
                xSqlTemp = xSqlTemp & " OR M_FDB商品情報_表示1.[一括表示：内容量]                Like '%" & G_CON_SEARCH_REPLACE & "%'"
                xSqlTemp = xSqlTemp & ")"
            Case G_CON_SEARCH_KUBUN_NONE '含まない
                xSqlTemp = xSqlTemp & "(    M_FDB商品情報_商品基本他.[メーカー正式商品名]         Not Like '%" & G_CON_SEARCH_REPLACE & "%'"
                xSqlTemp = xSqlTemp & " AND M_FDB商品情報_商品基本他.[メーカー正式商品名（カナ）] Not Like '%" & G_CON_SEARCH_REPLACE & "%'"
                xSqlTemp = xSqlTemp & " AND M_FDB商品情報_商品基本他.[商品名(漢字)]               Not Like '%" & G_CON_SEARCH_REPLACE & "%'"
                xSqlTemp = xSqlTemp & " AND M_FDB商品情報_商品基本他.[商品名・長]                 Not Like '%" & G_CON_SEARCH_REPLACE & "%'"
                xSqlTemp = xSqlTemp & " AND M_FDB商品情報_商品基本他.[商品名・短]                 Not Like '%" & G_CON_SEARCH_REPLACE & "%'"
                xSqlTemp = xSqlTemp & " AND M_FDB商品情報_商品基本他.[商品カナ名・長]             Not Like '%" & G_CON_SEARCH_REPLACE & "%'"
                xSqlTemp = xSqlTemp & " AND M_FDB商品情報_商品基本他.[商品カナ名・短]             Not Like '%" & G_CON_SEARCH_REPLACE & "%'"
                xSqlTemp = xSqlTemp & " AND M_FDB商品情報_表示1.[一括表示：内容量]                Not Like '%" & G_CON_SEARCH_REPLACE & "%'"
                xSqlTemp = xSqlTemp & ")"
        End Select
        '入力あいまい検索文字列の半角・全角スペースを区切り文字に置換
        vstrInputText = Replace(vstrInputText, " ", ",")    '半角スペース → 『,』
        vstrInputText = Replace(vstrInputText, "　", ",")   '全角スペース → 『,』
        xSqlSearch = afGetMultiSerchSql(vstrInputText, xSqlTemp, vstrSearchKubun)
        If xSqlSearch <> "" Then
            xSql = xSql & " AND ( " & xSqlSearch & " ) "
        End If
    End If
    
    'SQL文を返却
    afGetSearchSql_Kikaku = xSql
    
End Function

Public Function afGetSearchSql_MakerName(vstrSelectCsv As String)
'************************************************************************
'*  関数名      : afGetSearchSql_MakerName()
'*  機能概要    : メーカー名の検索条件SQLを取得する
'*  引数        : vstrSelectCsv : 選択メーカー名のCSV
'*  戻り値      : " AND (条件) "という型式のSQL文
'*  備考        :
'*  更新履歴    : 2010/10/18 Ver 001 新規作成  by 鈴木
'************************************************************************
    Dim xSql As String
    Dim xSqlTemp As String
    Dim xSqlSearch As String
    
    'SQL文を生成
    xSql = ""
    xSqlTemp = ""
    xSqlSearch = ""
    If vstrSelectCsv <> "" Then
        xSqlTemp = xSqlTemp & "( M_FDB商品情報_商品基本他.[メーカー名（正式メーカー名）] = '" & G_CON_SEARCH_REPLACE & "'"
        xSqlTemp = xSqlTemp & ")"
        xSqlSearch = afGetMultiSerchSql(vstrSelectCsv, xSqlTemp, G_CON_SEARCH_KUBUN_OR)
        If xSqlSearch <> "" Then
            xSql = xSql & " AND ( " & xSqlSearch & " ) "
        End If
    End If
    
    'SQL文を返却
    afGetSearchSql_MakerName = xSql
    
End Function

Public Function afGetSearchSql_Jicfs(vstrSelectCsv As String)
'************************************************************************
'*  関数名      : afGetSearchSql_Jicfs()
'*  機能概要    : JICFSの検索条件SQLを取得する
'*  引数        : vstrSelectCsv : 選択JICFSコードのCSV
'*  戻り値      : " AND (条件) "という型式のSQL文
'*  備考        :
'*  更新履歴    : 2010/10/18 Ver 001 新規作成  by 鈴木
'************************************************************************
    Dim xSql As String
    Dim xSqlTemp As String
    Dim xSqlSearch As String
    
    'SQL文を生成
    xSql = ""
    xSqlTemp = ""
    xSqlSearch = ""
    If vstrSelectCsv <> "" Then
        xSqlTemp = xSqlTemp & "( M_FDB商品情報_商品基本他.[ＪＩＣＦＳコード（標準分類）] Like '" & G_CON_SEARCH_REPLACE & "%'"
        xSqlTemp = xSqlTemp & ")"
        xSqlSearch = afGetMultiSerchSql(vstrSelectCsv, xSqlTemp, G_CON_SEARCH_KUBUN_OR)
        If xSqlSearch <> "" Then
            xSql = xSql & " AND ( " & xSqlSearch & " ) "
        End If
    End If
    
    'SQL文を返却
    afGetSearchSql_Jicfs = xSql
    
End Function

Public Function afGetSearchSql_ShiireJisseki(vstrTableName As String, _
                                    varrWhereConditionTbl() As String, _
                                    vintWhereConditionCnt_Chiku As Integer, _
                                    varrWhereConditionTbl_Chiku() As String, _
                                    vintWhereConditionCnt_Gyotai As Integer, _
                                    varrWhereConditionTbl_Gyotai() As String, _
                                    vintWhereConditionCnt_Tenpo As Integer, _
                                    varrWhereConditionTbl_Tenpo() As String, _
                                    vintWhereConditionCnt_Bumon As Integer, _
                                    varrWhereConditionTbl_Bumon() As String)
'************************************************************************
'*  関数名      : afGetSearchSql_ShiireJisseki()
'*  機能概要    : 仕入実績の検索条件SQLを取得する
'*  引数        : vstrTableName                  : 抽出対象テーブル名
'*              : varrWhereConditionTbl()        : 検索条件
'*              : vintWhereConditionCnt_Chiku    : 商品情報出力条件_地区の件数
'*              : varrWhereConditionTbl_Chiku()  : 商品情報出力条件_地区の一覧
'*              : vintWhereConditionCnt_Gyotai   : 商品情報出力条件_業態の件数
'*              : varrWhereConditionTbl_Gyotai() : 商品情報出力条件_業態の一覧
'*              : vintWhereConditionCnt_Tenpo    : 商品情報出力条件_店舗の件数
'*              : varrWhereConditionTbl_Tenpo()  : 商品情報出力条件_店舗の一覧
'*              : vintWhereConditionCnt_Bumon    : 商品情報出力条件_部門の件数
'*              : varrWhereConditionTbl_Bumon()  : 商品情報出力条件_部門の一覧
'*  戻り値      : " AND (条件) "という型式のSQL文
'*  備考        : 
'*              : Rev 20.11.27 新規作成 by 鈴木
'************************************************************************
    Dim xSql           As String
    Dim vstrKikanKubun As String
    Dim vstrKikanFrom  As String
    Dim vstrKikanTo    As String
    Dim varrChikuCsv   As String
    Dim varrGyotaiCsv  As String
    Dim varrTenpoCsv   As String
    Dim varrBumonCsv   As String
    
    afGetSearchSql_ShiireJisseki = ""
    
    vstrKikanKubun = Trim(varrWhereConditionTbl(G_CON_WHERE_SHIIREKIKAN_KBN, 0))
    vstrKikanFrom = Trim(varrWhereConditionTbl(G_CON_WHERE_SHIIREKIKAN_FROM, 0))
    vstrKikanTo = Trim(varrWhereConditionTbl(G_CON_WHERE_SHIIREKIKAN_TO, 0))
    If vintWhereConditionCnt_Chiku <> 0 Then
        varrChikuCsv = afArrayToCsv(varrWhereConditionTbl_Chiku)
    End If
    If vintWhereConditionCnt_Gyotai <> 0 Then
        varrGyotaiCsv = afArrayToCsv(varrWhereConditionTbl_Gyotai)
    End If
    If vintWhereConditionCnt_Tenpo <> 0 Then
        varrTenpoCsv = afArrayToCsv(varrWhereConditionTbl_Tenpo)
    End If
    If vintWhereConditionCnt_Bumon <> 0 Then
        varrBumonCsv = afArrayToCsv(varrWhereConditionTbl_Bumon)
    End If
    
    '区分が想定外⇒抽出不要
    If vstrKikanKubun <> "0" And vstrKikanKubun <> "1" Then
        Exit Function
    End If
    '値指定でFrom指定無し⇒抽出不要
    If vstrKikanKubun = "0" And vstrKikanFrom = "9999/99/99" Then
        Exit Function
    End If
    '期間指定でFrom、Toともに指定無し⇒抽出不要
    If vstrKikanKubun = "1" And vstrKikanFrom = "9999/99/99" And vstrKikanTo = "9999/99/99" Then
        Exit Function
    End If
    
    'SQL文を生成
    xSql = ""
    xSql = xSql & " AND EXISTS"
    xSql = xSql & "     (SELECT *"
    xSql = xSql & "        FROM S_仕入伝票HF WITH(NOLOCK)"
    xSql = xSql & "        LEFT JOIN"
    xSql = xSql & "             S_仕入伝票MF WITH(NOLOCK)"
    xSql = xSql & "          ON S_仕入伝票MF.企業CD = S_仕入伝票HF.企業CD"
    xSql = xSql & "         AND S_仕入伝票MF.企業伝票番号 = S_仕入伝票HF.企業伝票番号"
    xSql = xSql & "       INNER JOIN"
    xSql = xSql & "             M_店舗 WITH(NOLOCK)"
    xSql = xSql & "          ON M_店舗.企業CD = S_仕入伝票HF.企業CD"
    xSql = xSql & "         AND M_店舗.店舗CD = S_仕入伝票HF.店舗CD"
    xSql = xSql & "        LEFT JOIN"
    xSql = xSql & "             M_部門 WITH(NOLOCK)"
    xSql = xSql & "          ON M_部門.企業CD = S_仕入伝票HF.企業CD"
    xSql = xSql & "         AND M_部門.店舗CD = S_仕入伝票HF.店舗CD"
    xSql = xSql & "         AND M_部門.部門CD = S_仕入伝票HF.部門CD"
    xSql = xSql & "       WHERE S_仕入伝票HF.企業CD = ” & vstrTableName & ”.企業CD"
    xSql = xSql & "         AND S_仕入伝票HF.仕入先CD = ” & vstrTableName & ”.業者CD"
    If vstrKikanKubun = "0" Then
        xSql = xSql & "         AND S_仕入伝票HF.精算仕入日 = '" & vstrKikanFrom & "'"
    Else
        If vstrKikanFrom <> "9999/99/99" Then
            xSql = xSql & "         AND S_仕入伝票HF.精算仕入日 >= '" & vstrKikanFrom & "'"
        End If
        If vstrKikanTo <> "9999/99/99" Then
            xSql = xSql & "         AND S_仕入伝票HF.精算仕入日 <= '" & vstrKikanTo & "'"
        End If
    End If
    If varrChikuCsv <> "" Then
    xSql = xSql & "         AND M_店舗.地区CD IN (" & varrChikuCsv & ")"
    End If
    If varrGyotaiCsv <> "" Then
    xSql = xSql & "         AND M_店舗.業態CD IN (" & varrGyotaiCsv & ")"
    End If
    If varrTenpoCsv <> "" Then
    xSql = xSql & "         AND M_店舗.店舗CD IN (" & varrTenpoCsv & ")"
    End If
    If varrBumonCsv <> "" Then
    xSql = xSql & "         AND Right(('0000' + Convert(Varchar, M_部門.部門CD)), 4) + M_部門.部門名称 IN ('" & Replace(varrBumonCsv, ",", "','") & "')"
    End If
    xSql = xSql & "         AND S_仕入伝票MF.業者食材CD = ” & vstrTableName & ”.業者食材CD"
    xSql = xSql & "         AND S_仕入伝票MF.仕入数量 <> 0"
    xSql = xSql & "     ) "
    
    'SQL文を返却
    afGetSearchSql_ShiireJisseki = xSql
    
End Function

Public Function afGetSearchSql_Allergen(vstrSelAllergen As String, vstrChkAllergen As String, vstrChkContami As String)
'************************************************************************
'*  関数名      : afGetSearchSql_Allergen()
'*  機能概要    : アレルゲンの検索条件SQLを取得する
'*  引数        : vstrSelAllergen : アレルゲン検索区分
'*              : vstrChkAllergen : 選択アレルゲン
'*              : vstrChkContami  : コンタミ検索チェック
'*  戻り値      : " AND (条件) "という型式のSQL文
'*  備考        :
'*  更新履歴    : 2010/10/18 Ver 001 新規作成  by 鈴木
'************************************************************************
    Dim xSql As String
    Dim xSqlTemp As String
    Dim xSqlSearchA As String
    Dim xSqlSearchC As String
    
    'SQL文を生成
    xSql = ""
    xSqlTemp = ""
    xSqlSearchA = ""
    xSqlSearchC = ""
    If (vstrSelAllergen <> "9") And (vstrChkAllergen <> "") Then
        '★ 通常条件
        xSqlTemp = ""
        If vstrSelAllergen = "0" Then
            'アレルゲン検索条件が『未入力』の場合、Nullデータも含む
            xSqlTemp = xSqlTemp & "(   M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[アレルギー物質：" & G_CON_SEARCH_REPLACE & "] = '0'"
            xSqlTemp = xSqlTemp & " OR M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[アレルギー物質：" & G_CON_SEARCH_REPLACE & "] Is Null"
            xSqlTemp = xSqlTemp & ")"
        Else
            xSqlTemp = xSqlTemp & "( M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[アレルギー物質：" & G_CON_SEARCH_REPLACE & "] = '" & vstrSelAllergen & "'"
            xSqlTemp = xSqlTemp & ")"
        End If
        If vstrSelAllergen = "2" Then
            xSqlSearchA = afGetMultiSerchSql(vstrChkAllergen, xSqlTemp, G_CON_SEARCH_KUBUN_AND)
        Else
            xSqlSearchA = afGetMultiSerchSql(vstrChkAllergen, xSqlTemp, G_CON_SEARCH_KUBUN_OR)
        End If
        
        '★ コンタミ注意喚起条件
        xSqlTemp = ""
        If vstrChkContami = "1" Then
            xSqlTemp = xSqlTemp & "( M_FDB商品情報_品質詳細.製造工場のアレルゲンコンタミ注意喚起 Like '%" & G_CON_SEARCH_REPLACE & "%'"
            xSqlTemp = xSqlTemp & ")"
            xSqlSearchC = afGetMultiSerchSql(vstrChkAllergen, xSqlTemp, G_CON_SEARCH_KUBUN_OR)
        End If
        
        'SQL文を結合
        If (xSqlSearchA <> "") And (xSqlSearchC <> "") Then
            xSql = xSql & " AND (( " & xSqlSearchA & " ) OR ( " & xSqlSearchC & " )) "
        ElseIf (xSqlSearchA = "") And (xSqlSearchC <> "") Then
            xSql = xSql & " AND ( " & xSqlSearchC & " ) "
        ElseIf (xSqlSearchA <> "") And (xSqlSearchC = "") Then
            xSql = xSql & " AND ( " & xSqlSearchA & " ) "
        End If
        
    End If
    
    'SQL文を返却
    afGetSearchSql_Allergen = xSql
    
End Function

Public Function afGetSearchSql_GensanCu(vstrSelGensanCu As String, vstrTxtGensanCu As String, vstrChkGensanCu As String, vtypeTargetPattern As TYPE_PATTERN_DATA)
'************************************************************************
'*  関数名      : afGetSearchSql_GensanCu()
'*  機能概要    : 原産国の検索条件SQLを取得する
'*  引数        : vstrSelGensanCu : 原産国選択
'*              : vstrTxtGensanCu : 原産国入力
'*              : vstrChkGensanCu : 検索区分
'*              : vtypeTargetPattern   : DLﾊﾟﾀｰﾝ情報
'*  戻り値      : " AND (条件) "という型式のSQL文
'*  備考        :
'*  更新履歴    : 2010/10/18 Ver 001 新規作成  by 鈴木
'************************************************************************
    Dim xIdx As Integer
    Dim xSql As String
    Dim xSqlTemp As String
    Dim xintTempDataCnt As Integer
    Dim xarrTempDataTbl() As String
    
    'SQL文を生成
    xSql = ""
    If (vstrSelGensanCu <> "0") Or (vstrTxtGensanCu <> "") Then
        xSql = xSql & " AND ( "
        
        '★ 原産国選択による条件
        Select Case vstrSelGensanCu
            Case "0"
                '『全て』選択 → 条件無し
            Case "-1"
                '『未入力』選択 → 原産国コード未入力データ
                xSql = xSql & " (   M_FDB商品情報_表示1.原産国コード = '' "
                xSql = xSql & "  OR M_FDB商品情報_表示1.原産国コード Is Null"
                xSql = xSql & " ) "
            Case Else
                '選択している場合 → 選択国で絞り込み
                If vstrChkGensanCu <> "1" Then
                    xSql = xSql & " M_FDB商品情報_表示1.原産国コード = '" & vstrSelGensanCu & "'"
                Else
                    '『含まない』にチェック有の場合、コード未入力のデータは含まない
                    xSql = xSql & " (    M_FDB商品情報_表示1.原産国コード <> '" & vstrSelGensanCu & "'"
                    xSql = xSql & "  AND M_FDB商品情報_表示1.原産国コード <> ''"
                    xSql = xSql & "  AND M_FDB商品情報_表示1.原産国コード Is Not Null"
                    xSql = xSql & " ) "
                End If
        End Select
        
        '★ あいまい入力による条件
        If vstrTxtGensanCu <> "" Then
            '原産国選択による条件との連結が必要な場合、ORを付加
            If vstrSelGensanCu <> "0" Then
                xSql = xSql & " OR ("
            Else
                xSql = xSql & " ( "
            End If
            
            '****** 検索SQL作成用の情報を取得 ******
            Dim xstrCountryCdCsv
            Dim xstrCountryWordCsv
            '検索対象となる国コード一覧を取得
            Erase xarrTempDataTbl
            xSqlTemp = ""
            xSqlTemp = xSqlTemp & "SELECT DISTINCT"
            xSqlTemp = xSqlTemp & "       国ｺｰﾄﾞ"
            xSqlTemp = xSqlTemp & "  FROM M_FDB原材料産地検索"
            xSqlTemp = xSqlTemp & " WHERE 検索ｷｰﾜｰﾄﾞ LIKE '%" & vstrTxtGensanCu & "%'"
            xSqlTemp = xSqlTemp & " UNION "
            xSqlTemp = xSqlTemp & "SELECT M_FDBマスタコードリスト.コード値"
            xSqlTemp = xSqlTemp & "  FROM M_FDBマスタコードリスト"
            xSqlTemp = xSqlTemp & " INNER JOIN"
            xSqlTemp = xSql & "         (SELECT *"
            xSqlTemp = xSql & "              FROM M_FDBマスタ項目名管理 WITH(NOLOCK) "
            xSqlTemp = xSql & "              UNION ALL "
            xSqlTemp = xSql & "              SELECT *"
            xSqlTemp = xSql & "              FROM M_FDBマスタ項目名管理_特定ﾕｰｻﾞ専用 WITH(NOLOCK) "
            xSqlTemp = xSql & "              WHERE EXISTS"
            xSqlTemp = xSql & "               (SELECT *"
            xSqlTemp = xSql & "                  FROM MNT_FDB特定ﾕｰｻﾞ WITH(NOLOCK)"
            xSqlTemp = xSql & "                 WHERE 利用者区分 = " & vtypeTargetPattern.intDLUserKigyoKbn
            xSqlTemp = xSql & "                   AND 企業CD = " & vtypeTargetPattern.lngDLUserKigyoCd
            xSqlTemp = xSql & "               )"
            xSqlTemp = xSql & "        ) AS M_FDBマスタ項目名管理"
            xSqlTemp = xSqlTemp & "    ON M_FDBマスタコードリスト.ﾏｽﾀ識別CD = M_FDBマスタ項目名管理.ﾏｽﾀ識別CD"
            xSqlTemp = xSqlTemp & "   AND M_FDBマスタコードリスト.項目連番  = M_FDBマスタ項目名管理.項目連番"
            xSqlTemp = xSqlTemp & " WHERE M_FDBマスタ項目名管理.項目名 = '原産国コード' "
            xSqlTemp = xSqlTemp & "   AND M_FDBマスタコードリスト.コード名称 LIKE '%" & vstrTxtGensanCu & "%'"
            Select Case cDaoSel2Mem(xSqlTemp, xarrTempDataTbl())
                Case SQL_NG         '【ｴﾗｰ】
                    Call asPutDBErrLog("afGetSearchSql_GensanCu", xSql)
                    Exit Function
                Case SQL_DATA_NONE  '【ﾃﾞｰﾀなし】
                    xstrCountryCdCsv = ""
                Case SQL_SUCCESS    '【ﾃﾞｰﾀあり】
                    '国ｺｰﾄﾞのCsv文字列を作成
                    xstrCountryCdCsv = ""
                    For xIdx = 0 To UBound(xarrTempDataTbl, 2)
                        If xstrCountryCdCsv <> "" Then
                            xstrCountryCdCsv = xstrCountryCdCsv & ","
                        End If
                        xstrCountryCdCsv = xstrCountryCdCsv & xarrTempDataTbl(0, xIdx)
                    Next
            End Select
            '検索対象となる国検索ｷｰﾜｰﾄﾞ一覧を取得
            If xstrCountryCdCsv <> "" Then
                Erase xarrTempDataTbl
                xSqlTemp = ""
                xSqlTemp = xSqlTemp & "SELECT DISTINCT"
                xSqlTemp = xSqlTemp & "       検索ｷｰﾜｰﾄﾞ"
                xSqlTemp = xSqlTemp & "  FROM M_FDB原材料産地検索"
                xSqlTemp = xSqlTemp & " WHERE 国ｺｰﾄﾞ IN (" & xstrCountryCdCsv & ")"
                Select Case cDaoSel2Mem(xSqlTemp, xarrTempDataTbl())
                    Case SQL_NG         '【ｴﾗｰ】
                        Call asPutDBErrLog("afGetSearchSql_GensanCu", xSql)
                        Exit Function
                    Case SQL_DATA_NONE  '【ﾃﾞｰﾀなし】
                        xstrCountryWordCsv = vstrTxtGensanCu
                    Case SQL_SUCCESS    '【ﾃﾞｰﾀあり】
                        '国検索ｷｰﾜｰﾄﾞのCsv文字列を作成(もともと入力された文字列を含む)
                        xstrCountryWordCsv = vstrTxtGensanCu
                        For xIdx = 0 To UBound(xarrTempDataTbl, 2)
                            xstrCountryWordCsv = xstrCountryWordCsv & "," & xarrTempDataTbl(0, xIdx)
                        Next
                End Select
            Else
                xstrCountryWordCsv = vstrTxtGensanCu
            End If
            
            '****** 検索SQL作成 ******
            Dim xstrJoinWord    '条件連結子
            Dim xstrSqlLike     'Like条件文字列
            Dim xstrSqlIn       'In条件文字列
            If vstrChkGensanCu <> "1" Then
                '通常の場合
                xstrJoinWord = " OR "
                xstrSqlLike = " Like "
                xstrSqlIn = " In "
            Else
                '『含まない』にチェックがある場合
                xstrJoinWord = " AND "
                xstrSqlLike = " Not Like "
                xstrSqlIn = " Not In "
            End If
            '国ｺｰﾄﾞによる検索実行
            If xstrCountryCdCsv <> "" Then
                xSql = xSql & " M_FDB商品情報_表示1.原産国ｺｰﾄﾞ " & xstrSqlIn & " (" & xstrCountryCdCsv & ") "
            End If
            '検索ｷｰﾜｰﾄﾞによる検索実行
            If xstrCountryWordCsv <> "" Then
                '国ｺｰﾄﾞによる検索と連結が必要な場合、条件連結子を付加
                If xstrCountryCdCsv <> "" Then
                    xSql = xSql & xstrJoinWord
                End If
                '検索ｷｰﾜｰﾄﾞCSVを配列化し、順次条件として設定
                Dim xarrCountryWord
                xarrCountryWord = Split(xstrCountryWordCsv, ",")
                '▽▽▽ 検索ｷｰﾜｰﾄﾞの分だけループ ▽▽▽
                For xIdx = 0 To UBound(xarrCountryWord)
                    If xIdx <> 0 Then
                        xSql = xSql & xstrJoinWord
                    End If
'                    xSql = xSql & " WM_FDB商品情報.検索_原産国 " & xstrSqlLike & " '%" & xarrCountryWord(xIdx) & "%' "
                    xSql = xSql & " M_FDB商品情報_表示1.原産国 " & xstrSqlLike & " '%" & xarrCountryWord(xIdx) & "%' "
                Next
                '△△△ ループここまで △△△
            End If
            xSql = xSql & " ) "
        End If
        xSql = xSql & " ) "
    End If
    
    'SQL文を返却
    afGetSearchSql_GensanCu = xSql
    
End Function

Public Function afGetSearchSql_Genzairyo(vstrTxtGenzairyo As String, vstrRdoGenzairyo As String)
'************************************************************************
'*  関数名      : afGetSearchSql_Genzairyo()
'*  機能概要    : 原材料の検索条件SQLを取得する
'*  引数        : vstrTxtGenzairyo : 原材料
'*              : vstrRdoGenzairyo : 検索区分
'*  戻り値      : " AND (条件) "という型式のSQL文
'*  備考        :
'*  更新履歴    : 2010/10/18 Ver 001 新規作成  by 鈴木
'************************************************************************
    Dim xSql As String
    Dim xSqlTemp As String
    Dim xSqlSearch As String
    
    'SQL文を生成
    xSql = ""
    xSqlTemp = ""
    xSqlSearch = ""
    If vstrTxtGenzairyo <> "" Then
        Select Case vstrRdoGenzairyo
            Case G_CON_SEARCH_KUBUN_AND, G_CON_SEARCH_KUBUN_OR 'ANDまたはOR
                 xSqlTemp = xSqlTemp & "(   M_FDB商品情報_品質詳細.[原材料(個別)]    Like '%" & G_CON_SEARCH_REPLACE & "%'"
                xSqlTemp = xSqlTemp & " OR M_FDB商品情報_表示1.[一括表示:原材料名] Like '%" & G_CON_SEARCH_REPLACE & "%'"
                xSqlTemp = xSqlTemp & ")"
            Case G_CON_SEARCH_KUBUN_NONE '含まない
                xSqlTemp = xSqlTemp & "(    M_FDB商品情報_品質詳細.[原材料(個別)]    Not Like '%" & G_CON_SEARCH_REPLACE & "%'"
                xSqlTemp = xSqlTemp & " AND M_FDB商品情報_表示1.[一括表示:原材料名] Not Like '%" & G_CON_SEARCH_REPLACE & "%'"
                xSqlTemp = xSqlTemp & ")"
        End Select
        '入力あいまい検索文字列の半角・全角スペースを区切り文字に置換
        vstrTxtGenzairyo = Replace(vstrTxtGenzairyo, " ", ",")    '半角スペース → 『,』
        vstrTxtGenzairyo = Replace(vstrTxtGenzairyo, "　", ",")   '全角スペース → 『,』
        xSqlSearch = afGetMultiSerchSql(vstrTxtGenzairyo, xSqlTemp, vstrRdoGenzairyo)
        If xSqlSearch <> "" Then
            xSql = xSql & " AND ( " & xSqlSearch & " ) "
        End If
    End If
    
    'SQL文を返却
    afGetSearchSql_Genzairyo = xSql
    
End Function

Public Function afGetSearchSql_GenzairyoGensanCu(vstrTxtGenzairyoGensanCu As String, vstrRdoGenzairyoGensanCu As String)
'************************************************************************
'*  関数名      : afGetSearchSql_GenzairyoGensanCu()
'*  機能概要    : 原材料原産地の検索条件SQLを取得する
'*  引数        : vstrTxtGenzairyoGensanCu : 原材料原産地
'*              : vstrRdoGenzairyoGensanCu : 検索区分
'*  戻り値      : " AND (条件) "という型式のSQL文
'*  備考        :
'*  更新履歴    : 2010/10/18 Ver 001 新規作成  by 鈴木
'************************************************************************
    Dim xIdx As Integer
    Dim xSql As String
    Dim xSqlTemp As String
    Dim xintTempDataCnt As Integer
    Dim xarrTempDataTbl() As String
    
    'SQL文を生成
    xSql = ""
    xSqlTemp = ""
    If vstrTxtGenzairyoGensanCu <> "" Then
        '入力原材料文字列をスペースを区切りとして配列化
        Dim xarrMaterialCountry
        Dim xblnOutputFlg_MaterialCountry As Boolean
        vstrTxtGenzairyoGensanCu = Replace(vstrTxtGenzairyoGensanCu, " ", ",")      '半角スペース → 『,』
        vstrTxtGenzairyoGensanCu = Replace(vstrTxtGenzairyoGensanCu, "　", ",")     '全角スペース → 『,』
        xarrMaterialCountry = Split(vstrTxtGenzairyoGensanCu, ",")
        '検索SQL作成用に検索ｷｰﾜｰﾄﾞを取得
        Erase xarrTempDataTbl
        xSqlTemp = ""
        xblnOutputFlg_MaterialCountry = False
        For xIdx = 0 To UBound(xarrMaterialCountry)
            If xarrMaterialCountry(xIdx) <> "" Then
                If xblnOutputFlg_MaterialCountry Then
                    xSqlTemp = xSqlTemp & " UNION "
                End If
                xSqlTemp = xSqlTemp & "SELECT DISTINCT"
                xSqlTemp = xSqlTemp & "       検索ｷｰﾜｰﾄﾞ"
                xSqlTemp = xSqlTemp & "  FROM M_FDB原材料産地検索"
                xSqlTemp = xSqlTemp & " WHERE 国ｺｰﾄﾞ IN (SELECT 国ｺｰﾄﾞ"
                xSqlTemp = xSqlTemp & "                    FROM M_FDB原材料産地検索"
                xSqlTemp = xSqlTemp & "                   WHERE 検索ｷｰﾜｰﾄﾞ Like '%" & xarrMaterialCountry(xIdx) & "%')"
                xblnOutputFlg_MaterialCountry = True
            End If
        Next
        Select Case cDaoSel2Mem(xSqlTemp, xarrTempDataTbl())
            Case SQL_NG         '【ｴﾗｰ】
                Call asPutDBErrLog("afGetSearchSql_GenzairyoGensanCu", xSql)
                Exit Function
            Case SQL_DATA_NONE  '【ﾃﾞｰﾀなし】
            Case SQL_SUCCESS    '【ﾃﾞｰﾀあり】
                '入力原材料文字列の配列に取得検索ｷｰﾜｰﾄﾞを付加する
                For xIdx = 0 To UBound(xarrTempDataTbl, 2)
                    ReDim Preserve xarrMaterialCountry(UBound(xarrMaterialCountry) + 1)
                    xarrMaterialCountry(UBound(xarrMaterialCountry)) = xarrTempDataTbl(0, xIdx)
                Next
        End Select
        '検索SQL作成準備
        Dim xstrJoinWord
        If vstrRdoGenzairyoGensanCu = G_CON_SEARCH_KUBUN_OR Then
            '『OR』の場合
            xstrJoinWord = " OR "
        Else
            '『AND』、『含まない』の場合
            xstrJoinWord = " AND "
        End If
        xblnOutputFlg_MaterialCountry = False
        '検索SQL作成
        xSql = xSql & " AND ( "
        For xIdx = 0 To UBound(xarrMaterialCountry)
            If Trim(xarrMaterialCountry(xIdx)) <> "" Then
                '2つめ以降の条件の場合、条件連結
                If xblnOutputFlg_MaterialCountry Then
                    xSql = xSql & xstrJoinWord
                End If
                '検索条件記入
                If vstrRdoGenzairyoGensanCu <> G_CON_SEARCH_KUBUN_NONE Then
                    xSql = xSql & " (M_FDB商品情報_表示2.産地表示対象原材料の産地 + ' ' + M_FDB商品情報_表示1.[一括表示:原料原産地名]) " & _
                                     "Like '%" & xarrMaterialCountry(xIdx) & "%'"
                Else
                    '『含まない』の場合、Not Likeで検索
                    xSql = xSql & " (M_FDB商品情報_表示2.産地表示対象原材料の産地 + ' ' + M_FDB商品情報_表示1.[一括表示:原料原産地名]) " & _
                                     "Not Like '%" & xarrMaterialCountry(xIdx) & "%'"
               
                End If
                xblnOutputFlg_MaterialCountry = True
            End If
        Next
        xSql = xSql & " ) "
    End If
    
    'SQL文を返却
    afGetSearchSql_GenzairyoGensanCu = xSql
    
End Function

Public Function afGetSearchSql_Shgenryo(vstrSelShgenryo As String)
'************************************************************************
'*  関数名      : afGetSearchSql_Shgenryo()
'*  機能概要    : 主原料の検索条件SQLを取得する
'*  引数        : vstrSelShgenryo : 主原料
'*  戻り値      : " AND (条件) "という型式のSQL文
'*  備考        :
'*  更新履歴    : 2010/10/18 Ver 001 新規作成  by 鈴木
'************************************************************************
    Dim xSql As String
    
    'SQL文を生成
    xSql = ""
    If vstrSelShgenryo <> "0" Then
        xSql = xSql & " AND ( "
        If vstrSelShgenryo = "-1" Then
            xSql = xSql & "    M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.主原料の遺伝子組み換え区分 Is Null "
            xSql = xSql & " OR M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.主原料の遺伝子組み換え区分 = ''"
        Else
            xSql = xSql & " M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.主原料の遺伝子組み換え区分 = '" & vstrSelShgenryo & "'"
        End If
        xSql = xSql & " ) "
    End If
    
    'SQL文を返却
    afGetSearchSql_Shgenryo = xSql
    
End Function

Public Function afGetSearchSql_LastUpdateDate(vstrTxtLastUpdateDate As String)
'************************************************************************
'*  関数名      : afGetSearchSql_LastUpdateDate()
'*  機能概要    : 最終更新日付の検索条件SQLを取得する
'*  引数        : vstrTxtLastUpdateDate : 最終更新日付
'*  戻り値      : " AND (条件) "という型式のSQL文
'*  備考        :
'*  更新履歴    : 2010/10/18 Ver 001 新規作成  by 鈴木
'************************************************************************
    Dim xSql As String
    
    'SQL文を生成
    xSql = ""
    If vstrTxtLastUpdateDate <> "" Then
        xSql = xSql & " AND CASE WHEN IsNull(M_FDB商品情報_商品基本他.最新変更日付, '') <> ''"
        xSql = xSql & "          THEN M_FDB商品情報_商品基本他.最新変更日付"
        xSql = xSql & "          ELSE CASE WHEN IsNull(M_FDB商品情報_商品基本他.更新日付, '') <> ''"
        xSql = xSql & "                    THEN M_FDB商品情報_商品基本他.更新日付"
        xSql = xSql & "                    ELSE '9999/99/99'"
        xSql = xSql & "                END "
        xSql = xSql & "      END >= '" & vstrTxtLastUpdateDate & "'"
    End If
    
    'SQL文を返却
    afGetSearchSql_LastUpdateDate = xSql
    
End Function

Public Function afGetSearchSql_MustItem(vstrChkMustItemInputed As String, vstrChkMustItemUnInputed As String, vintMustItemCnt As Integer, varrMustItemTbl() As String)
'************************************************************************
'*  関数名      : afGetSearchSql_MustItem()
'*  機能概要    : 必須項目絞込の検索条件SQLを取得する
'*  引数        : vstrChkMustItemInputed   : 全て入力済みのチェック
'*              : vstrChkMustItemUnInputed : 一部未入力のチェック
'*              : vintMustItemCnt          : 必須項目数
'*              : varrMustItemTbl          : 必須項目配列
'*  戻り値      : " AND (条件) "という型式のSQL文
'*  備考        :
'*  更新履歴    : 2010/10/18 Ver 001 新規作成  by 鈴木
'************************************************************************
    Dim xIdx As Integer
    Dim xSql As String
    
    'SQL文を生成
    xSql = ""
    If ((vstrChkMustItemInputed = "1" And vstrChkMustItemUnInputed = "0") _
            Or (vstrChkMustItemInputed = "0" And vstrChkMustItemUnInputed = "1")) Then
        '『全て入力済み』、『一部未入力』のどちらか一方にチェックがある場合のみ
        
        If vintMustItemCnt > 0 Then
            '必須項目設定が存在する場合
            xSql = xSql & " AND ( "
            For xIdx = 0 To vintMustItemCnt - 1
                Dim xstrItemName
                xstrItemName = varrMustItemTbl(0, xIdx)
                If vstrChkMustItemInputed = "1" Then
                    '『全て入力済み』の場合
                    If xIdx <> 0 Then
                        xSql = xSql & " AND "
                    End If
                    xSql = xSql & " ( "
                    xSql = xSql & xstrItemName & " Is Not Null "
                    If Trim(CStr(varrMustItemTbl(2, xIdx))) <> "" Then
                        '未入力値の設定がある場合、その値でチェックを行う
                        xSql = xSql & " AND "
                        xSql = xSql & xstrItemName & " <> " & varrMustItemTbl(2, xIdx)
                    End If
                    If Trim(CStr(varrMustItemTbl(1, xIdx))) = "1" Then
                        '文字型の場合、空文字もチェック
                        xSql = xSql & " AND "
                        xSql = xSql & xstrItemName & " <> '' "
                    End If
                    xSql = xSql & " ) "
                Else
                    '『一部未入力』の場合
                    If xIdx <> 0 Then
                        xSql = xSql & " OR "
                    End If
                    xSql = xSql & " ( "
                    xSql = xSql & xstrItemName & " Is Null "
                    If Trim(CStr(varrMustItemTbl(2, xIdx))) <> "" Then
                        '未入力値の設定がある場合、その値でチェックを行う
                        xSql = xSql & " OR "
                        xSql = xSql & xstrItemName & " = " & varrMustItemTbl(2, xIdx)
                    End If
                    If Trim(CStr(varrMustItemTbl(1, xIdx))) = "1" Then
                        '文字型の場合、空文字もチェック
                        xSql = xSql & " OR "
                        xSql = xSql & xstrItemName & " = '' "
                    End If
                    xSql = xSql & " ) "
                End If
            Next
            xSql = xSql & " ) "
        Else
            '必須項目設定が存在しないかつ『一部未入力』にチェックがある場合、抽出を行わない
            xSql = xSql & " AND 1 = 0"
        End If
    End If
    
    'SQL文を返却
    afGetSearchSql_MustItem = xSql
    
End Function


Public Function afGetMultiSerchSql(vstrInputString As String, vstrSourceSql As String, vstrSearchKubun As String)
'************************************************************************
'*  関数名　　: afGetMultiSerchSql()
'*  機能概要　: 複数単語指定の検索条件SQL文の生成を行う
'*  引数　　　: vstrInputString : 画面の入力文字列(スペース区切りで複数文字列指定可)
'*      　　　: vstrSourceSql   : 元となる検索条件SQL文(検索条件置換文字列を含む)
'*      　　　: vstrSearchKubun : 検索区分(0:AND, 1:OR, 2:含まない)
'*  戻り値　　: 検索条件SQL文
'*  備考　　　:
'*  更新履歴　: 2010/10/18 Ver 001 新規作成  by 鈴木
'************************************************************************
    Dim xIdx As Integer
    Dim xSqlReturn As String
    Dim xSearchTxt As String
    
    afGetMultiSerchSql = ""
    
    '未入力チェック
    vstrInputString = Trim(CStr(vstrInputString))
    If vstrInputString = "" Then
        Exit Function
    End If
    
    '複数入力検索条件を指定方法で連結
    xSqlReturn = ""
    For xIdx = 0 To UBound(Split(vstrInputString, ","))
        xSearchTxt = Split(vstrInputString, ",")(xIdx)
        If xSearchTxt <> "" Then
            If xSqlReturn <> "" Then
                If vstrSearchKubun = G_CON_SEARCH_KUBUN_OR Then
                    xSqlReturn = xSqlReturn & " OR "
                Else
                    xSqlReturn = xSqlReturn & " AND "
                End If
            End If
            xSqlReturn = xSqlReturn & Replace(vstrSourceSql, G_CON_SEARCH_REPLACE, xSearchTxt)
        End If
    Next
    
    '作成した文字列の返却
    afGetMultiSerchSql = xSqlReturn
    
End Function

Public Function afArrayToCsv(varrTbl() As String)
'************************************************************************
'*  関数名　　: afArrayToCsv()
'*  機能概要　: 配列をCSV文字列に変換する
'*  引数　　　: varrTbl : 文字配列
'*  戻り値　　: CSV文字列
'*  備考　　　:
'*  更新履歴　: 2010/10/18 Ver 001 新規作成  by 鈴木
'************************************************************************
    Dim xIdx As Integer
    Dim xstrReturn As String
    
    xstrReturn = ""
    
    For xIdx = 0 To UBound(varrTbl, 2)
        If xIdx <> 0 Then
           xstrReturn = xstrReturn & ","
        End If
        xstrReturn = xstrReturn & Trim(varrTbl(0, xIdx))
    Next
    
    afArrayToCsv = xstrReturn
End Function


Public Function afGetSqlSubQuery_Shiire(vtypePgInfo As TYPE_PG_INFO _
                                    , vtypeTargetPattern As TYPE_PATTERN_DATA _
                                    , varrWhereConditionTbl() As String _
                                    , vblnFinet As Boolean _
                                    ) As String
'************************************************************************
'*  関数名    : Public Function afGetSqlSubQuery_Shiire
'*  機能概要  : 検索対象の元となるサブクエリを取得(仕入先)
'*  引数　　　: vtypePgInfo           : PG情報
'*      　　　: vtypeTargetPattern    : DLﾊﾟﾀｰﾝ情報
'*      　　　: varrWhereConditionTbl : 検索条件
'*      　　　: vblnFinet　　　　　　 : true ﾌｧｲﾈｯﾄ参加　false ﾌｧｲﾈｯﾄ不参加
'*  戻り値　　: サブクエリSQL
'*  備考      :
'*  更新履歴  : 2012/01/30 Ver 003 新規作成：速度アップのためワークテーブルへの中間データ登録を廃止しサブクエリ化 By 酒匂
'*  　　　　　: 2012/02/10 Ver 004 ASPIT使用終了日より１年ダウンロード可能に変更 by 酒匂
'*  　　　　　: Rev 14.7.29  食の安心２次対応 by 土井
'*  　　　　　: Rev 14.9.4   食の安心３次対応 by 西野
'*            : Rev 15.4.21  レスポンス対応  by tamura
'*            : Rev 15.5.19  商品関連有無が画面で選択した企業/仕入先以外で関連付けされたものも対象となるバグ修正 by tamura
'************************************************************************
    Dim xSql As String
    Dim xIdx As Integer
    Dim xarrTemp() As String
    
    '----------------------------------------------
    '　SQL作成
    '----------------------------------------------
    '◆◇◆◇◆◇◆↓SELECT句↓(ﾏｽﾀから取得したDLﾊﾟﾀｰﾝの場合そのままINSERTに使うので項目をあわせておく)◆◇◆◇◆◇◆
    xSql = xSql & "SELECT DISTINCT"
    xSql = xSql & "       '" & vtypeTargetPattern.strWkSessionId & "' AS SESSIONID"
    xSql = xSql & "     , '" & vtypeTargetPattern.strWkCreateDate & "' AS 作成日時"
    xSql = xSql & "     , ISNULL(M_業者企業食材.業者食材CD, '') AS 業者食材CD"
    xSql = xSql & "     , ISNULL(M_業者企業食材.業者食材名称, '') AS 業者食材名称"
    xSql = xSql & "     , ISNULL(M_業者企業食材.業者CD, 0) AS 業者CD"
    xSql = xSql & "     , ISNULL(M_仕入先.仕入先略称, '') AS 業者名称"
    xSql = xSql & "     , M_FDB商品情報_商品基本他.業者CD AS 商品情報業者CD"
    xSql = xSql & "     , M_FDB商品情報_商品基本他.メーカーコード"
    xSql = xSql & "     , M_FDB商品情報_商品基本他.メーカープライベートコード"
    xSql = xSql & "     , M_FDB商品情報_商品基本他.共通商品コード"
    xSql = xSql & "     , M_FDB商品情報_商品基本他.[メーカー名（正式メーカー名）] AS メーカー名"
    xSql = xSql & "     , M_FDB商品情報_商品基本他.[商品名・長] AS 商品名"
    xSql = xSql & "     , CASE WHEN IsNull(M_FDB_JICFSコード大分類.大分類名称, '') <> ''"
    xSql = xSql & "            THEN M_FDB_JICFSコード大分類.大分類名称 + '/' + M_FDB_JICFSコード中分類.中分類名称 + '/' + M_FDB_JICFSコード小分類.小分類名称 + '/' + M_FDB_JICFSコード細分類.細分類名称"
    xSql = xSql & "            ELSE '' END AS JICFS名称"
    xSql = xSql & "     , 0 AS 希望小売価格"
    xSql = xSql & "     , M_FDB商品情報_商品基本他.内容量 AS 内容量"
    xSql = xSql & "     , M_FDB内容量単位.単位名称 AS 内容量単位"
    xSql = xSql & "     , M_FDB商品情報_商品基本他.メーカー発売日 AS 発売日"
    xSql = xSql & "     , M_FDB商品情報_商品基本他.最新変更日付 AS 最新更新日付"
    xSql = xSql & "     , CASE WHEN M_FDB商品情報_商品基本他.業者CD = 0"
    xSql = xSql & "            THEN 1"
    xSql = xSql & "            ELSE 0 END AS FDBFLG"
    xSql = xSql & "     , CASE WHEN M_FDB画像情報.業者CD Is Not Null"
    xSql = xSql & "            THEN M_FDB画像情報.業者CD"
    xSql = xSql & "            ELSE 0 END AS 画像ﾌｧｲﾙ業者CD"
    xSql = xSql & "     , CASE WHEN M_FDB画像情報.画像ファイル Is Not Null"
    xSql = xSql & "            THEN 1"
    xSql = xSql & "            ELSE 0 END AS 画像ﾌｧｲﾙﾌﾗｸﾞ"
    xSql = xSql & "     , 0 AS 企業登録ﾌﾗｸﾞ"
    xSql = xSql & "     , NULL AS 検索_原産国"
    xSql = xSql & "     , NULL AS [検索_原材料(個別)]"
    xSql = xSql & "     , NULL AS [検索_一括表示:原材料名]"
    xSql = xSql & "     , NULL AS 検索_原材料原産地"
    xSql = xSql & "     , CASE WHEN M_FDB商品情報_商品基本他.業者CD = 0"
    xSql = xSql & "            THEN M_FDBﾒｰｶｰ登録商品.品質非公開ﾌﾗｸﾞ"
    xSql = xSql & "            ELSE 0 END AS 品質非公開ﾌﾗｸﾞ"
    xSql = xSql & "     , CASE WHEN M_FDB商品情報_商品基本他.業者CD = 0"
    xSql = xSql & "            THEN M_FDBﾒｰｶｰ登録商品.価格非公開ﾌﾗｸﾞ"
    xSql = xSql & "            ELSE 0 END AS 価格非公開ﾌﾗｸﾞ"
    '店舗ﾕｰｻﾞが要求したDLの場合、PB/NB公開商品設定を加味する
    If (vtypeTargetPattern.blnFlgWkData = True) And (vtypeTargetPattern.intDLUserKigyoKbn = 4) Then
        xSql = xSql & "     , M_企業食材.商品区分 AS [PB/NB分類コード]"
    Else
        xSql = xSql & "     , 0 AS [PB/NB分類コード]"
    End If
    
    '◆◇◆◇◆◇◆↓From句↓◆◇◆◇◆◇◆
    xSql = xSql & "  FROM M_FDB商品情報_商品基本他 WITH(NOLOCK)"
    xSql = xSql & "  LEFT JOIN" '※M_FDBﾒｰｶｰ登録商品で指定業者CDが0と自社CDと両方のデータがある場合、自社CDのデータを優先して取得する
    xSql = xSql & "       (SELECT M_FDBﾒｰｶｰ登録商品.*"
    xSql = xSql & "          FROM M_FDBﾒｰｶｰ登録商品 WITH(NOLOCK)"
    xSql = xSql & "         WHERE EXISTS"
    xSql = xSql & "               (SELECT *"
    xSql = xSql & "                  FROM M_FDBﾒｰｶｰ登録商品 WK_TBL WITH(NOLOCK) "
    xSql = xSql & "                 WHERE M_FDBﾒｰｶｰ登録商品.メーカーコード             = WK_TBL.メーカーコード"
    xSql = xSql & "                   AND M_FDBﾒｰｶｰ登録商品.メーカープライベートコード = WK_TBL.メーカープライベートコード"
    xSql = xSql & "                   AND M_FDBﾒｰｶｰ登録商品.共通商品コード             = WK_TBL.共通商品コード"
    xSql = xSql & "                   AND (   WK_TBL.指定業者CD = " & vtypeTargetPattern.lngDLUserKigyoCd
    xSql = xSql & "                        OR WK_TBL.指定業者CD = 0"
    xSql = xSql & "                       )"
    xSql = xSql & "                   AND M_FDBﾒｰｶｰ登録商品.指定業者CD = WK_TBL.指定業者CD"
    xSql = xSql & "               )"
    xSql = xSql & "               AND "
    xSql = xSql & "                       NOT EXISTS "
    xSql = xSql & "                   ( "
    xSql = xSql & "                       SELECT * "
    xSql = xSql & "                       FROM M_FDBﾒｰｶｰ登録商品 WK_TBL WITH(NOLOCK) "
    xSql = xSql & "                       WHERE "
    xSql = xSql & "                               M_FDBﾒｰｶｰ登録商品.メーカーコード = WK_TBL.メーカーコード "
    xSql = xSql & "                           AND M_FDBﾒｰｶｰ登録商品.メーカープライベートコード = WK_TBL.メーカープライベートコード "
    xSql = xSql & "                           AND M_FDBﾒｰｶｰ登録商品.共通商品コード = WK_TBL.共通商品コード "
    xSql = xSql & "                           AND "
    xSql = xSql & "                           ( "
    xSql = xSql & "                               WK_TBL.指定業者CD = " & vtypeTargetPattern.lngDLUserKigyoCd
    xSql = xSql & "                               OR WK_TBL.指定業者CD = 0 "
    xSql = xSql & "                           ) "
    xSql = xSql & "                       AND "
    xSql = xSql & "                               M_FDBﾒｰｶｰ登録商品.指定業者CD < WK_TBL.指定業者CD "
    xSql = xSql & "                   ) "
    xSql = xSql & "       ) M_FDBﾒｰｶｰ登録商品"
    xSql = xSql & "    ON M_FDB商品情報_商品基本他.業者CD                     = 0"
    xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカーコード             = M_FDBﾒｰｶｰ登録商品.メーカーコード"
    xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカープライベートコード = M_FDBﾒｰｶｰ登録商品.メーカープライベートコード "
    xSql = xSql & "   AND M_FDB商品情報_商品基本他.共通商品コード             = M_FDBﾒｰｶｰ登録商品.共通商品コード"
    xSql = xSql & "  LEFT JOIN"
    xSql = xSql & "       M_ﾒｰｶｰ WITH(NOLOCK)"
    xSql = xSql & "    ON M_FDB商品情報_商品基本他.業者CD = 0"
    xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカーコード = M_ﾒｰｶｰ.ﾒｰｶｰCD"
    xSql = xSql & "  LEFT JOIN"
    xSql = xSql & "       M_ﾕｰｻﾞ関連付け"
    xSql = xSql & "    ON M_ﾒｰｶｰ.ASPITﾒｰｶｰCD = M_ﾕｰｻﾞ関連付け.関連企業CD"
    xSql = xSql & "  LEFT JOIN"
    xSql = xSql & "       ("
    If vtypeTargetPattern.blnFlgWkData Then
        xSql = xSql & afGetSqlJoinTableFdbToFood(2, vtypeTargetPattern.lngDLUserKigyoCd, 0, CLng(varrWhereConditionTbl(G_CON_WHERE_KIGYO_CD, 0)))
    Else
        xSql = xSql & afGetSqlJoinTableFdbToFood(2, vtypeTargetPattern.lngDLUserKigyoCd, 0, 0)
    End If
    xSql = xSql & "       ) M_FDB商品関連"
    xSql = xSql & "    ON M_FDB商品情報_商品基本他.業者CD                     = M_FDB商品関連.変換業者CD"
    xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカーコード             = M_FDB商品関連.メーカーコード"
    xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカープライベートコード = M_FDB商品関連.メーカープライベートコード"
    xSql = xSql & "   AND M_FDB商品情報_商品基本他.共通商品コード             = M_FDB商品関連.共通商品コード"
    xSql = xSql & "  LEFT JOIN"
    xSql = xSql & "       (SELECT *"
    xSql = xSql & "          FROM M_業者企業食材 WITH(NOLOCK)"
    xSql = xSql & "         WHERE 業者CD = " & vtypeTargetPattern.lngDLUserKigyoCd
    xSql = xSql & "       ) M_業者企業食材"
    xSql = xSql & "    ON M_FDB商品関連.業者CD = M_業者企業食材.業者CD"
    xSql = xSql & "   AND M_FDB商品関連.業者食材CD = M_業者企業食材.業者食材CD"
    xSql = xSql & "  LEFT JOIN"
    xSql = xSql & "       M_仕入先 WITH(NOLOCK)"
    xSql = xSql & "    ON M_業者企業食材.業者CD = M_仕入先.仕入先CD "
    xSql = xSql & afGetSqlJOINFDBDataForSubQuery(0)   '← 【共通】FDB情報を保持する各種ﾃｰﾌﾞﾙをJOIN
    '◆◇◆◇◆◇◆↓Where句↓◆◇◆◇◆◇◆
    xSql = xSql & " WHERE ("
    '                         自社登録情報
    xSql = xSql & "           M_FDB商品情報_商品基本他.業者CD = " & vtypeTargetPattern.lngDLUserKigyoCd
    '自社登録商品のみフラグが立っていない場合のみ以下の条件を追加
    '                         メーカーがASPIT上で登録して、公開設定されている情報
    xSql = xSql & "        OR (    M_FDB商品情報_商品基本他.業者CD  = 0"
    xSql = xSql & "            AND M_FDBﾒｰｶｰ登録商品.ﾌｧｲﾈｯﾄﾌﾗｸﾞ     = 0"
    xSql = xSql & "            AND M_FDBﾒｰｶｰ登録商品.非公開ﾌﾗｸﾞ     = 0"
    xSql = xSql & "            AND CASE WHEN IsNull(M_FDBASPIT使用期間.ASPIT使用開始日, '') = ''"
    xSql = xSql & "                     THEN '0000/00/00'"
    xSql = xSql & "                     ELSE M_FDBASPIT使用期間.ASPIT使用開始日"
    xSql = xSql & "                 END <= '" & Format(Now(), "yyyy/mm/dd") & "'"
    xSql = xSql & "            AND CASE WHEN IsNull(M_FDBASPIT使用期間.ASPIT使用終了日, '') = ''"
    xSql = xSql & "                     THEN '9999/99/99'"
    xSql = xSql & "                     ELSE M_FDBASPIT使用期間.ASPIT使用終了日"
    xSql = xSql & "                 END >= '" & Format(DateAdd("yyyy", -1, Now()), "yyyy/mm/dd") & "'"
    xSql = xSql & "           )"
    '                         関連づいているメーカーがASPIT上で登録した情報
    xSql = xSql & "        OR (    M_ﾕｰｻﾞ関連付け.ﾕｰｻﾞID = '" & vtypeTargetPattern.strDLUserLogonId & "'"
    xSql = xSql & "            AND M_ﾕｰｻﾞ関連付け.企業CD =  " & vtypeTargetPattern.lngDLUserKigyoCd
    xSql = xSql & "           )"
    If ((vtypePgInfo.blnTaskStartFlg = False) Or (vtypeTargetPattern.blnAspitRegOnly = False)) And (vblnFinet = True) Then
        '                         ASP起動またはAspitのみﾌﾗｸﾞが立っていないかつ、DL者がファイネットに参加している場合のみ
        '                         ファイネットからの登録情報を抽出対象に含む
        xSql = xSql & "        OR (    M_FDB商品情報_商品基本他.業者CD    = 0"
        xSql = xSql & "            AND M_FDBﾒｰｶｰ登録商品.ﾌｧｲﾈｯﾄﾌﾗｸﾞ       = 1"
        xSql = xSql & "            AND M_FDBﾒｰｶｰ登録商品.非公開ﾌﾗｸﾞ       = 0"
        xSql = xSql & "            AND M_FDBﾒｰｶｰ登録商品.ASPITﾒｰｶｰCD      = 0"
        xSql = xSql & "            AND M_FDBﾒｰｶｰ登録商品.企業公開商品ﾌﾗｸﾞ = 0"
        xSql = xSql & "           )"
    End If
    If ((vtypePgInfo.blnTaskStartFlg = False) Or (vtypeTargetPattern.blnAspitRegOnly = False)) And (vblnFinet = False) Then
        '                         ASP起動またはAspitのみﾌﾗｸﾞが立っていないかつ、DL者がファイネットに未参加の場合のみ
        '                         企業が仕入に公開している商品情報を抽出対象に含む(ただし関連付がある商品に限る)
        xSql = xSql & "        OR (    M_FDB商品情報_商品基本他.業者CD    = 0"
        xSql = xSql & "            AND M_FDBﾒｰｶｰ登録商品.ﾌｧｲﾈｯﾄﾌﾗｸﾞ       = 1"
        xSql = xSql & "            AND M_FDBﾒｰｶｰ登録商品.非公開ﾌﾗｸﾞ       = 0"
        xSql = xSql & "            AND M_FDBﾒｰｶｰ登録商品.ASPITﾒｰｶｰCD      = 0"
        xSql = xSql & "            AND M_FDBﾒｰｶｰ登録商品.企業公開商品ﾌﾗｸﾞ = 1"
        xSql = xSql & "            AND M_FDB商品関連.業者CD IS NOT NULL"
        xSql = xSql & "           )"
    End If
    xSql = xSql & "       )"
    '定期出力時のみの抽出条件
    If vtypeTargetPattern.intOutputFormat = G_CON_OUT_FORMAT_FIX Then
        '最終抽出日時
        xSql = xSql & "   AND CASE WHEN IsNull(M_FDB商品情報_商品基本他.更新日付, '') = ''"
        xSql = xSql & "            THEN '9999/99/99'"
        xSql = xSql & "            ELSE M_FDB商品情報_商品基本他.更新日付"
        xSql = xSql & "        END > '" & vtypeTargetPattern.strLastDLDate & "'"
        'バッチ起動日時
        xSql = xSql & "   AND CASE WHEN IsNull(M_FDB商品情報_商品基本他.更新日付, '') = ''"
        xSql = xSql & "            THEN '0000/00/00'"
        xSql = xSql & "            ELSE M_FDB商品情報_商品基本他.更新日付"
        xSql = xSql & "        END <= '" & vtypePgInfo.strPgStartTime & "'"
    End If
    '↓↓↓↓↓ INDEXが効く項目のみ先に絞り込んでおく ※ﾜｰｸ取得ﾊﾟﾀｰﾝのみ ↓↓↓↓↓
    If vtypeTargetPattern.blnFlgWkData Then
        Dim xblnFlgGFood As Boolean
        xblnFlgGFood = False
        '企業名称
        If Trim(varrWhereConditionTbl(G_CON_WHERE_KIGYO_CD, 0)) <> "0" Then
            xSql = xSql & "   AND M_業者企業食材.企業CD = " & varrWhereConditionTbl(G_CON_WHERE_KIGYO_CD, 0)
            xblnFlgGFood = True
        End If
        '業者食材コード - From
        If Trim(varrWhereConditionTbl(G_CON_WHERE_GFOOD_CD_FR, 0)) <> "" Then
            xSql = xSql & "   AND M_業者企業食材.業者食材CD >= '" & Trim(varrWhereConditionTbl(G_CON_WHERE_GFOOD_CD_FR, 0)) & "'"
            xblnFlgGFood = True
        End If
        '業者食材コード - To
        If Trim(varrWhereConditionTbl(G_CON_WHERE_GFOOD_CD_TO, 0)) <> "" Then
            xSql = xSql & "   AND M_業者企業食材.業者食材CD <= '" & Trim(varrWhereConditionTbl(G_CON_WHERE_GFOOD_CD_TO, 0)) & "'"
            xblnFlgGFood = True
        End If
        '業者食材名称
        If Trim(varrWhereConditionTbl(G_CON_WHERE_GFOOD_NAME, 0)) <> "" Then
            xSql = xSql & "   AND (M_業者企業食材.業者食材名称 LIKE '%" & Trim(varrWhereConditionTbl(G_CON_WHERE_GFOOD_NAME, 0)) & "%'"
            xSql = xSql & "    OR  M_業者企業食材.業者食材ｶﾅ名称 LIKE '%" & Trim(varrWhereConditionTbl(G_CON_WHERE_GFOOD_NAME, 0)) & "%')"
            xblnFlgGFood = True
        End If
        '食材取扱基準日
        If (Trim(varrWhereConditionTbl(G_CON_WHERE_FOOD_BASEDATE, 0)) <> "") Then
            xSql = xSql & "   AND IsNull(M_業者企業食材.取扱開始日, '0000/00/00') <= '" & Format(varrWhereConditionTbl(G_CON_WHERE_FOOD_BASEDATE, 0), "yyyy/mm/dd") & "'"
            xSql = xSql & "   AND IsNull(M_業者企業食材.取扱終了日, '9999/99/99') >= '" & Format(varrWhereConditionTbl(G_CON_WHERE_FOOD_BASEDATE, 0), "yyyy/mm/dd") & "'"
            xblnFlgGFood = True
        End If
        'FDB商品関連有無
        Select Case Trim(varrWhereConditionTbl(G_CON_WHERE_RELATION, 0))
            Case "0"
                '関連付け"有"の場合
                xSql = xSql & "   AND M_業者企業食材.業者CD Is Not Null"
            Case "1"
                '関連付け"無"の場合
                xSql = xSql & "   AND M_FDB商品関連.メーカーコード Is Null"
            Case Else
                '関連付け"全て"の場合
                xSql = xSql & "   AND (   M_業者企業食材.業者CD Is Not Null"
                xSql = xSql & "        OR M_FDB商品関連.メーカーコード Is Null"
                xSql = xSql & "       )"
        End Select
        '【共通】検索処理
        xSql = xSql & afGetSqlCommonWhere(varrWhereConditionTbl)
    
    Else
        xSql = xSql & "   AND (   M_業者企業食材.業者CD Is Not Null"
        xSql = xSql & "        OR M_FDB商品関連.メーカーコード Is Null"
        xSql = xSql & "       )"
    End If

    '正常終了
    afGetSqlSubQuery_Shiire = xSql
End Function


Public Function afGetSqlSubQuery_Kigyo(vtypePgInfo As TYPE_PG_INFO _
                                    , vtypeTargetPattern As TYPE_PATTERN_DATA _
                                    , varrWhereConditionTbl() As String _
                                    , vblnFinet As Boolean _
                                    , vstrFcKbn As String _
                                    ) As String
'************************************************************************
'*  関数名    : Public Function afGetSqlSubQuery_Kigyo As Boolean
'*  機能概要  : 検索対象の元となるサブクエリを取得(企業(卸/ﾒｰｶｰ登録商品))
'*  引数　　　: vtypePgInfo           : PG情報
'*      　　　: vtypeTargetPattern    : DLﾊﾟﾀｰﾝ情報
'*      　　　: varrWhereConditionTbl : 検索条件
'*      　　　: vblnFinet　　　　　　 : true ﾌｧｲﾈｯﾄ参加　false ﾌｧｲﾈｯﾄ不参加
'*      　　　: vstrFcKbn　　　　　　 : 店舗ﾕｰｻﾞが要求したﾀﾞｳﾝﾛｰﾄﾞの場合、店舗のFC区分
'*  戻り値　　: サブクエリSQL
'*  備考      :
'*  更新履歴  : 2012/01/30 Ver 003 新規作成：速度アップのためワークテーブルへの中間データ登録を廃止しサブクエリ化 By 酒匂
'*  　　　　　: 2012/02/10 Ver 004 ASPIT使用終了日より１年ダウンロード可能に変更 by 酒匂
'*  　　　　　: Rev 14.7.29  食の安心２次対応 by 土井
'*            : Rev 15.5.19  商品関連有無が画面で選択した企業/仕入先以外で関連付けされたものも対象となるバグ修正 by tamura
'************************************************************************
    Dim xSql As String
    Dim xarrTemp() As String
   
    '◆◇◆◇◆◇◆↓SELECT句↓(ﾏｽﾀから取得したDLﾊﾟﾀｰﾝの場合そのままINSERTに使うので項目をあわせておく)◆◇◆◇◆◇◆
    xSql = xSql & "SELECT DISTINCT"
    xSql = xSql & "       '" & vtypeTargetPattern.strWkSessionId & "' AS SESSIONID"
    xSql = xSql & "     , '" & vtypeTargetPattern.strWkCreateDate & "' AS 作成日時"
    xSql = xSql & "     , ISNULL(M_業者企業食材.業者食材CD, '') AS 業者食材CD"
    xSql = xSql & "     , ISNULL(M_業者企業食材.業者食材名称, '') AS 業者食材名称"
    xSql = xSql & "     , ISNULL(M_業者企業食材.業者CD, 0) AS 業者CD"
    xSql = xSql & "     , ISNULL(M_仕入先.仕入先略称, '') AS 業者名称"
    xSql = xSql & "     , M_FDB商品情報_商品基本他.業者CD AS 商品情報業者CD"
    xSql = xSql & "     , M_FDB商品情報_商品基本他.メーカーコード AS メーカーコード"
    xSql = xSql & "     , M_FDB商品情報_商品基本他.メーカープライベートコード AS メーカープライベートコード"
    xSql = xSql & "     , M_FDB商品情報_商品基本他.共通商品コード AS 共通商品コード"
    xSql = xSql & "     , M_FDB商品情報_商品基本他.[メーカー名（正式メーカー名）] AS メーカー名"
    xSql = xSql & "     , M_FDB商品情報_商品基本他.[商品名・長] AS 商品名"
    xSql = xSql & "     , CASE WHEN IsNull(M_FDB_JICFSコード大分類.大分類名称, '') <> ''"
    xSql = xSql & "            THEN M_FDB_JICFSコード大分類.大分類名称 + '/' + M_FDB_JICFSコード中分類.中分類名称 + '/' + M_FDB_JICFSコード小分類.小分類名称 + '/' + M_FDB_JICFSコード細分類.細分類名称"
    xSql = xSql & "            ELSE '' END AS JICFS名称"
    xSql = xSql & "     , 0 AS 希望小売価格"
    xSql = xSql & "     , M_FDB商品情報_商品基本他.内容量 AS 内容量"
    xSql = xSql & "     , M_FDB内容量単位.単位名称 AS 内容量単位"
    xSql = xSql & "     , M_FDB商品情報_商品基本他.メーカー発売日 AS 発売日"
    xSql = xSql & "     , M_FDB商品情報_商品基本他.最新変更日付 AS 最新更新日付"
    xSql = xSql & "     , CASE WHEN M_FDB商品情報_商品基本他.業者CD = 0"
    xSql = xSql & "            THEN 1"
    xSql = xSql & "            ELSE 0 END AS FDBFLG"
    xSql = xSql & "     , CASE WHEN M_FDB画像情報.業者CD Is Not Null"
    xSql = xSql & "            THEN M_FDB画像情報.業者CD"
    xSql = xSql & "            ELSE 0 END AS 画像ﾌｧｲﾙ業者CD"
    xSql = xSql & "     , CASE WHEN M_FDB画像情報.画像ファイル Is Not Null"
    xSql = xSql & "            THEN 1"
    xSql = xSql & "            ELSE 0 END AS 画像ﾌｧｲﾙﾌﾗｸﾞ"
    xSql = xSql & "     , 0 AS 企業登録ﾌﾗｸﾞ"
    xSql = xSql & "     , NULL AS 検索_原産国"
    xSql = xSql & "     , NULL AS [検索_原材料(個別)]"
    xSql = xSql & "     , NULL AS [検索_一括表示:原材料名]"
    xSql = xSql & "     , NULL AS 検索_原材料原産地"
    xSql = xSql & "     , M_FDB公開商品.品質非公開ﾌﾗｸﾞ AS 品質非公開ﾌﾗｸﾞ"
    xSql = xSql & "     , M_FDB公開商品.価格非公開ﾌﾗｸﾞ AS 価格非公開ﾌﾗｸﾞ"
    '店舗ﾕｰｻﾞが要求したDLの場合、PB/NB公開商品設定を加味する
    If (vtypeTargetPattern.blnFlgWkData = True) And (vtypeTargetPattern.intDLUserKigyoKbn = 4) Then
        xSql = xSql & "     , M_企業食材.商品区分 AS [PB/NB分類コード]"
    Else
        xSql = xSql & "     , 0 AS [PB/NB分類コード]"
    End If
    '◆◇◆◇◆◇◆↓From句↓◆◇◆◇◆◇◆
    xSql = xSql & "  FROM (SELECT M_FDB公開商品.*"
    xSql = xSql & "          FROM M_FDB公開商品 WITH(NOLOCK)"
    xSql = xSql & "         WHERE EXISTS"
    xSql = xSql & "               (SELECT *"
    xSql = xSql & "                  FROM M_FDB公開商品 WK_TBL WITH(NOLOCK) "
    xSql = xSql & "                 WHERE M_FDB公開商品.業者CD                     = WK_TBL.業者CD"
    xSql = xSql & "                   AND M_FDB公開商品.メーカーコード             = WK_TBL.メーカーコード"
    xSql = xSql & "                   AND M_FDB公開商品.メーカープライベートコード = WK_TBL.メーカープライベートコード"
    xSql = xSql & "                   AND M_FDB公開商品.共通商品コード             = WK_TBL.共通商品コード"
    xSql = xSql & "                   AND (   WK_TBL.企業CD = " & vtypeTargetPattern.lngDLUserKigyoCd
    xSql = xSql & "                        OR WK_TBL.企業CD = 0"
    xSql = xSql & "                       )"
    xSql = xSql & "                HAVING M_FDB公開商品.企業CD = MAX(WK_TBL.企業CD)"
    xSql = xSql & "               )"
    xSql = xSql & "       ) M_FDB公開商品"
    xSql = xSql & " INNER JOIN"
    xSql = xSql & "       M_FDB商品情報_商品基本他"
    xSql = xSql & "    ON M_FDB公開商品.業者CD                     = M_FDB商品情報_商品基本他.業者CD"
    xSql = xSql & "   AND M_FDB公開商品.メーカーコード             = M_FDB商品情報_商品基本他.メーカーコード"
    xSql = xSql & "   AND M_FDB公開商品.メーカープライベートコード = M_FDB商品情報_商品基本他.メーカープライベートコード "
    xSql = xSql & "   AND M_FDB公開商品.共通商品コード             = M_FDB商品情報_商品基本他.共通商品コード"
    xSql = xSql & "  LEFT JOIN"
    xSql = xSql & "       M_FDBﾒｰｶｰ登録商品 WITH(NOLOCK)"
    xSql = xSql & "    ON M_FDB商品情報_商品基本他.業者CD                     = 0"
    xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカーコード             = M_FDBﾒｰｶｰ登録商品.メーカーコード"
    xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカープライベートコード = M_FDBﾒｰｶｰ登録商品.メーカープライベートコード "
    xSql = xSql & "   AND M_FDB商品情報_商品基本他.共通商品コード             = M_FDBﾒｰｶｰ登録商品.共通商品コード"
    xSql = xSql & "  LEFT JOIN"
    xSql = xSql & "       ("
    If vtypeTargetPattern.blnFlgWkData Then
        xSql = xSql & afGetSqlJoinTableFdbToFood(3, vtypeTargetPattern.lngDLUserKigyoCd, 0, CLng(varrWhereConditionTbl(G_CON_WHERE_SHIIRE_CD, 0)))
    Else
        xSql = xSql & afGetSqlJoinTableFdbToFood(3, vtypeTargetPattern.lngDLUserKigyoCd, 0, 0)
    End If
    xSql = xSql & "       ) M_FDB商品関連"
    xSql = xSql & "    ON M_FDB商品情報_商品基本他.業者CD                     = M_FDB商品関連.変換業者CD"
    xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカーコード             = M_FDB商品関連.メーカーコード "
    xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカープライベートコード = M_FDB商品関連.メーカープライベートコード "
    xSql = xSql & "   AND M_FDB商品情報_商品基本他.共通商品コード             = M_FDB商品関連.共通商品コード "
    xSql = xSql & afGetSqlJOINFDBDataForSubQuery(0)   '← 【共通】FDB情報を保持する各種ﾃｰﾌﾞﾙをJOIN
    xSql = xSql & "  LEFT JOIN "
    xSql = xSql & "       M_業者企業食材 WITH(NOLOCK)"
    xSql = xSql & "    ON M_FDB商品関連.企業CD     = M_業者企業食材.企業CD "
    xSql = xSql & "   AND M_FDB商品関連.業者CD     = M_業者企業食材.業者CD "
    xSql = xSql & "   AND M_FDB商品関連.業者食材CD = M_業者企業食材.業者食材CD "
    xSql = xSql & "  LEFT JOIN"
    xSql = xSql & "       M_仕入先 WITH(NOLOCK)"
    xSql = xSql & "    ON M_業者企業食材.業者CD = M_仕入先.仕入先CD "
    xSql = xSql & "  LEFT JOIN"
    xSql = xSql & "       M_企業食材 WITH(NOLOCK)"
    xSql = xSql & "    ON M_業者企業食材.企業CD     = M_企業食材.企業CD"
    xSql = xSql & "   AND M_業者企業食材.企業食材CD = M_企業食材.企業食材CD"
    '店舗ログイン時のみの表示条件
    If vtypeTargetPattern.blnFlgWkData And (vtypeTargetPattern.intDLUserKigyoKbn = 4) Then
        '非表示設定商品を取得
        xSql = xSql & "  LEFT JOIN"
        xSql = xSql & "       M_FDB商品情報条件設定_非公開商品"
        xSql = xSql & "    ON M_FDB商品情報_商品基本他.業者CD                     = M_FDB商品情報条件設定_非公開商品.業者CD"
        xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカーコード             = M_FDB商品情報条件設定_非公開商品.メーカーコード"
        xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカープライベートコード = M_FDB商品情報条件設定_非公開商品.メーカープライベートコード"
        xSql = xSql & "   AND M_FDB商品情報_商品基本他.共通商品コード             = M_FDB商品情報条件設定_非公開商品.共通商品コード"
        xSql = xSql & "   AND M_FDB商品情報条件設定_非公開商品.企業CD             = " & vtypeTargetPattern.lngDLUserKigyoCd
        xSql = xSql & "   AND M_FDB商品情報条件設定_非公開商品.企業登録ﾌﾗｸﾞ       = 0"
        xSql = xSql & "   AND M_FDB商品情報条件設定_非公開商品.FC区分            IN (9," & vstrFcKbn & ")"
        '自店舗で使用可能な食材のみ表示
        xSql = xSql & " INNER JOIN"
        xSql = xSql & "       VM_企業店舗食材"
        xSql = xSql & "    ON M_業者企業食材.業者食材CD = VM_企業店舗食材.業者食材CD"
        xSql = xSql & "   AND VM_企業店舗食材.企業CD    = " & vtypeTargetPattern.lngDLUserKigyoCd
        xSql = xSql & "   AND VM_企業店舗食材.店舗CD    = " & vtypeTargetPattern.intDLUserTenpoCd
    End If
    '◆◇◆◇◆◇◆↓Where句↓◆◇◆◇◆◇◆
    'ASPIT使用期間内の商品のみ対象
    xSql = xSql & " WHERE CASE WHEN IsNull(M_FDBASPIT使用期間.ASPIT使用開始日, '') = ''"
    xSql = xSql & "            THEN '0000/00/00'"
    xSql = xSql & "            ELSE M_FDBASPIT使用期間.ASPIT使用開始日"
    xSql = xSql & "        END <= '" & Format(Now(), "yyyy/mm/dd") & "'"
    xSql = xSql & "   AND CASE WHEN IsNull(M_FDBASPIT使用期間.ASPIT使用終了日, '') = ''"
    xSql = xSql & "            THEN '9999/99/99'"
    xSql = xSql & "            ELSE M_FDBASPIT使用期間.ASPIT使用終了日"
    xSql = xSql & "        END >= '" & Format(DateAdd("yyyy", -1, Now()), "yyyy/mm/dd") & "'"
    '↓↓↓↓↓ INDEXが効く項目のみ先に絞り込んでおく ※ﾜｰｸ取得ﾊﾟﾀｰﾝのみ ↓↓↓↓↓
    If vtypeTargetPattern.blnFlgWkData Then
        '仕入先名称
        If Trim(varrWhereConditionTbl(G_CON_WHERE_SHIIRE_CD, 0)) <> "0" Then
            xSql = xSql & "   AND M_業者企業食材.業者CD = " & varrWhereConditionTbl(G_CON_WHERE_SHIIRE_CD, 0)
        End If
        '食材取扱基準日
        If Trim(varrWhereConditionTbl(G_CON_WHERE_FOOD_BASEDATE, 0)) <> "" Then
            xSql = xSql & "   AND IsNull(M_業者企業食材.取扱開始日, '0000/00/00') <= '" & Format(varrWhereConditionTbl(G_CON_WHERE_FOOD_BASEDATE, 0), "yyyy/mm/dd") & "'"
            xSql = xSql & "   AND IsNull(M_業者企業食材.取扱終了日, '9999/99/99') >= '" & Format(varrWhereConditionTbl(G_CON_WHERE_FOOD_BASEDATE, 0), "yyyy/mm/dd") & "'"
        End If
        '大分類
        If Trim(varrWhereConditionTbl(G_CON_WHERE_DBUNRUI_CD, 0)) <> "0" Then
            xSql = xSql & "   AND M_企業食材.大分類CD = " & varrWhereConditionTbl(G_CON_WHERE_DBUNRUI_CD, 0)
        End If
        '企業食材コード - From
        If Trim(varrWhereConditionTbl(G_CON_WHERE_KFOOD_CD_FR, 0)) <> "" Then
            xSql = xSql & "   AND M_企業食材.企業食材CD >= '" & varrWhereConditionTbl(G_CON_WHERE_KFOOD_CD_FR, 0) & "'"
        End If
        '企業食材コード - To
        If Trim(varrWhereConditionTbl(G_CON_WHERE_KFOOD_CD_TO, 0)) <> "" Then
            xSql = xSql & "   AND M_企業食材.企業食材CD <= '" & varrWhereConditionTbl(G_CON_WHERE_KFOOD_CD_TO, 0) & "'"
        End If
        'FDB商品関連有無
        Select Case Trim(varrWhereConditionTbl(G_CON_WHERE_RELATION, 0))
            Case "0"
                '関連付け"有"の場合
                xSql = xSql & "   AND M_業者企業食材.企業CD Is Not Null"
            Case "1"
                '関連付け"無"の場合
                xSql = xSql & "   AND M_FDB商品関連.メーカーコード Is Null"
            Case Else
                '関連付け"全て"の場合
                xSql = xSql & "   AND (   M_業者企業食材.企業CD Is Not Null"
                xSql = xSql & "        OR M_FDB商品関連.メーカーコード Is Null"
                xSql = xSql & "       )"
        End Select
        '店舗ログイン時、非表示設定商品は対象外
        If (vtypeTargetPattern.intDLUserKigyoKbn = 4) Then
            xSql = xSql & "   AND M_FDB商品情報条件設定_非公開商品.業者CD Is Null "
        End If
        '【共通】検索実行
        xSql = xSql & afGetSqlCommonWhere(varrWhereConditionTbl)
    
    Else
        '定期バッチの場合
        xSql = xSql & "   AND (   M_業者企業食材.企業CD Is Not Null"
        xSql = xSql & "        OR M_FDB商品関連.メーカーコード Is Null"
        xSql = xSql & "       )"
    End If
    
    '正常終了
    afGetSqlSubQuery_Kigyo = xSql

End Function


Public Function afGetSqlSubQuery_KigyoSelfRegist(vtypePgInfo As TYPE_PG_INFO _
                                    , vtypeTargetPattern As TYPE_PATTERN_DATA _
                                    , varrWhereConditionTbl() As String _
                                    , vblnFinet As Boolean _
                                    , vstrFcKbn As String _
                                    ) As String
'************************************************************************
'*  関数名    : Public Function afGetSqlSubQuery_KigyoSelfRegist As Boolean
'*  機能概要  : 検索対象の元となるサブクエリを取得(企業(企業登録商品))
'*  引数　　　: vtypePgInfo           : PG情報
'*      　　　: vtypeTargetPattern    : DLﾊﾟﾀｰﾝ情報
'*      　　　: varrWhereConditionTbl : 検索条件
'*      　　　: vblnFinet　　　　　　 : true ﾌｧｲﾈｯﾄ参加　false ﾌｧｲﾈｯﾄ不参加
'*      　　　: vstrFcKbn　　　　　　 : 店舗ﾕｰｻﾞが要求したﾀﾞｳﾝﾛｰﾄﾞの場合、店舗のFC区分
'*  戻り値　　: サブクエリSQL
'*  備考      :
'*  更新履歴  : 2012/01/30 Ver 003 新規作成：速度アップのためワークテーブルへの中間データ登録を廃止しサブクエリ化 By 酒匂
'*  　　　　　: 2012/02/10 Ver 004 ASPIT使用終了日より１年ダウンロード可能に変更 by 酒匂
'*  　　　　　: Rev 14.7.29  食の安心２次対応 by 土井
'*            : Rev 15.5.19  商品関連有無が画面で選択した企業/仕入先以外で関連付けされたものも対象となるバグ修正 by tamura
'************************************************************************
    Dim xSql As String
    Dim xarrTemp() As String

    '◆◇◆◇◆◇◆↓SELECT句↓(ﾏｽﾀから取得したDLﾊﾟﾀｰﾝの場合そのままINSERTに使うので項目をあわせておく)◆◇◆◇◆◇◆
    xSql = xSql & "SELECT DISTINCT"
    xSql = xSql & "       '" & vtypeTargetPattern.strWkSessionId & "' AS SESSIONID"
    xSql = xSql & "     , '" & vtypeTargetPattern.strWkCreateDate & "' AS 作成日時"
    xSql = xSql & "     , IsNull(M_業者企業食材.業者食材CD, '') AS 業者食材CD"
    xSql = xSql & "     , IsNull(M_業者企業食材.業者食材名称, '') AS 業者食材名称"
    xSql = xSql & "     , IsNull(M_業者企業食材.業者CD, 0) AS 業者CD"
    xSql = xSql & "     , M_仕入先.仕入先略称 AS 業者名称"
    xSql = xSql & "     , M_FDB商品情報_商品基本他.企業CD AS 商品情報業者CD"
    xSql = xSql & "     , M_FDB商品情報_商品基本他.メーカーコード AS メーカーコード"
    xSql = xSql & "     , M_FDB商品情報_商品基本他.メーカープライベートコード AS メーカープライベートコード"
    xSql = xSql & "     , M_FDB商品情報_商品基本他.共通商品コード AS 共通商品コード"
    xSql = xSql & "     , M_FDB商品情報_商品基本他.[メーカー名（正式メーカー名）] AS メーカー名"
    xSql = xSql & "     , M_FDB商品情報_商品基本他.[商品名・長] AS 商品名"
    xSql = xSql & "     , CASE WHEN IsNull(M_FDB_JICFSコード大分類.大分類名称, '') <> ''"
    xSql = xSql & "            THEN M_FDB_JICFSコード大分類.大分類名称 + '/' + M_FDB_JICFSコード中分類.中分類名称 + '/' + M_FDB_JICFSコード小分類.小分類名称 + '/' + M_FDB_JICFSコード細分類.細分類名称"
    xSql = xSql & "            ELSE '' END AS JICFS名称"
    xSql = xSql & "     , 0 AS 希望小売価格"
    xSql = xSql & "     , M_FDB商品情報_商品基本他.内容量 AS 内容量"
    xSql = xSql & "     , M_FDB内容量単位.単位名称 AS 内容量単位"
    xSql = xSql & "     , M_FDB商品情報_商品基本他.メーカー発売日 AS 発売日"
    xSql = xSql & "     , M_FDB商品情報_商品基本他.最新変更日付 AS 最新更新日付"
    xSql = xSql & "     , 0 AS FDBFLG"
    xSql = xSql & "     , CASE WHEN M_FDB画像情報.企業CD Is Not Null"
    xSql = xSql & "            THEN M_FDB画像情報.企業CD"
    xSql = xSql & "            ELSE 0 END AS 画像ﾌｧｲﾙ業者CD"
    xSql = xSql & "     , CASE WHEN M_FDB画像情報.画像ファイル Is Not Null"
    xSql = xSql & "            THEN 1"
    xSql = xSql & "            ELSE 0 END AS 画像ﾌｧｲﾙﾌﾗｸﾞ"
    xSql = xSql & "     , 1 AS 企業登録ﾌﾗｸﾞ"
    xSql = xSql & "     , NULL AS 検索_原産国"
    xSql = xSql & "     , NULL AS [検索_原材料(個別)]"
    xSql = xSql & "     , NULL AS [検索_一括表示:原材料名]"
    xSql = xSql & "     , NULL AS 検索_原材料原産地"
    xSql = xSql & "     , 0 AS 品質非公開ﾌﾗｸﾞ"
    xSql = xSql & "     , 0 AS 価格非公開ﾌﾗｸﾞ"
    '店舗ﾕｰｻﾞが要求したDLの場合、PB/NB公開商品設定を加味する
    If (vtypeTargetPattern.blnFlgWkData = True) And (vtypeTargetPattern.intDLUserKigyoKbn = 4) Then
        xSql = xSql & "     , M_企業食材.商品区分 AS [PB/NB分類コード]"
    Else
        xSql = xSql & "     , 0 AS [PB/NB分類コード]"
    End If
    '◆◇◆◇◆◇◆↓From句↓◆◇◆◇◆◇◆
    xSql = xSql & "  FROM M_FDB商品情報_商品基本他_企業 M_FDB商品情報_商品基本他 WITH(NOLOCK)"
    xSql = xSql & "  LEFT JOIN"
    xSql = xSql & "       ("
    If vtypeTargetPattern.blnFlgWkData Then
        xSql = xSql & afGetSqlJoinTableFdbToFood(3, vtypeTargetPattern.lngDLUserKigyoCd, 1, CLng(varrWhereConditionTbl(G_CON_WHERE_SHIIRE_CD, 0)))
    Else
        xSql = xSql & afGetSqlJoinTableFdbToFood(3, vtypeTargetPattern.lngDLUserKigyoCd, 1, 0)
    End If
    xSql = xSql & "       ) M_FDB商品関連"
    xSql = xSql & "    ON M_FDB商品情報_商品基本他.企業CD                     = M_FDB商品関連.変換業者CD "
    xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカーコード             = M_FDB商品関連.メーカーコード"
    xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカープライベートコード = M_FDB商品関連.メーカープライベートコード"
    xSql = xSql & "   AND M_FDB商品情報_商品基本他.共通商品コード             = M_FDB商品関連.共通商品コード"
    xSql = xSql & afGetSqlJOINFDBDataForSubQuery(1)   '← 【共通】FDB情報を保持する各種ﾃｰﾌﾞﾙをJOIN(企業登録)
    xSql = xSql & "  LEFT JOIN "
    xSql = xSql & "       M_業者企業食材 WITH(NOLOCK)"
    xSql = xSql & "    ON M_FDB商品関連.企業CD     = M_業者企業食材.企業CD "
    xSql = xSql & "   AND M_FDB商品関連.業者CD     = M_業者企業食材.業者CD "
    xSql = xSql & "   AND M_FDB商品関連.業者食材CD = M_業者企業食材.業者食材CD "
    xSql = xSql & "  LEFT JOIN"
    xSql = xSql & "       M_仕入先 WITH(NOLOCK)"
    xSql = xSql & "    ON M_業者企業食材.業者CD = M_仕入先.仕入先CD "
    xSql = xSql & "  LEFT JOIN"
    xSql = xSql & "       M_企業食材 WITH(NOLOCK)"
    xSql = xSql & "    ON M_業者企業食材.企業CD     = M_企業食材.企業CD"
    xSql = xSql & "   AND M_業者企業食材.企業食材CD = M_企業食材.企業食材CD"
    '★ 店舗ﾕｰｻﾞが要求したﾀﾞｳﾝﾛｰﾄﾞの場合、非表示商品は出力しない
    If vtypeTargetPattern.blnFlgWkData And (vtypeTargetPattern.intDLUserKigyoKbn = 4) Then
        xSql = xSql & "  LEFT JOIN"
        xSql = xSql & "       M_FDB商品情報条件設定_非公開商品"
        xSql = xSql & "    ON M_FDB商品情報_商品基本他.企業CD                     = M_FDB商品情報条件設定_非公開商品.業者CD"
        xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカーコード             = M_FDB商品情報条件設定_非公開商品.メーカーコード"
        xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカープライベートコード = M_FDB商品情報条件設定_非公開商品.メーカープライベートコード"
        xSql = xSql & "   AND M_FDB商品情報_商品基本他.共通商品コード             = M_FDB商品情報条件設定_非公開商品.共通商品コード"
        xSql = xSql & "   AND M_FDB商品情報条件設定_非公開商品.企業CD             = " & vtypeTargetPattern.lngDLUserKigyoCd
        xSql = xSql & "   AND M_FDB商品情報条件設定_非公開商品.企業登録ﾌﾗｸﾞ       = 1"
        If vstrFcKbn <> "" Then
            xSql = xSql & "   AND M_FDB商品情報条件設定_非公開商品.FC区分            IN (9," & vstrFcKbn & ")"
        End If
        '自店舗で使用可能な食材のみ表示
        xSql = xSql & " INNER JOIN"
        xSql = xSql & "       VM_企業店舗食材"
        xSql = xSql & "    ON M_業者企業食材.業者食材CD = VM_企業店舗食材.業者食材CD"
        xSql = xSql & "   AND VM_企業店舗食材.企業CD    = " & vtypeTargetPattern.lngDLUserKigyoCd
        xSql = xSql & "   AND VM_企業店舗食材.店舗CD    = " & vtypeTargetPattern.intDLUserTenpoCd
    End If
    '◆◇◆◇◆◇◆↓Where句↓◆◇◆◇◆◇◆
    xSql = xSql & " WHERE ("
    '                         自社登録情報
    xSql = xSql & "           M_FDB商品情報_商品基本他.企業CD = " & vtypeTargetPattern.lngDLUserKigyoCd
    '                         自社取扱商品と結びついている商品情報
    xSql = xSql & "        OR M_業者企業食材.企業CD = " & vtypeTargetPattern.lngDLUserKigyoCd
    xSql = xSql & "       )"
    If vtypeTargetPattern.blnFlgWkData And (vtypeTargetPattern.intDLUserKigyoKbn = 4) Then
        xSql = xSql & "   AND M_FDB商品情報条件設定_非公開商品.業者CD Is Null "
    End If
    '定期出力時のみの抽出条件
    If vtypeTargetPattern.intOutputFormat = G_CON_OUT_FORMAT_FIX Then
        '最終抽出日時
        xSql = xSql & "   AND CASE WHEN IsNull(M_FDB商品情報_商品基本他.更新日付, '') = ''"
        xSql = xSql & "            THEN '9999/99/99'"
        xSql = xSql & "            ELSE M_FDB商品情報_商品基本他.更新日付"
        xSql = xSql & "        END > '" & vtypeTargetPattern.strLastDLDate & "'"
        'バッチ起動日時
        xSql = xSql & "   AND CASE WHEN IsNull(M_FDB商品情報_商品基本他.更新日付, '') = ''"
        xSql = xSql & "            THEN '0000/00/00'"
        xSql = xSql & "            ELSE M_FDB商品情報_商品基本他.更新日付"
        xSql = xSql & "        END <= '" & vtypePgInfo.strPgStartTime & "'"
    End If
    '↓↓↓↓↓ INDEXが効く項目のみ先に絞り込んでおく ※ﾜｰｸ取得ﾊﾟﾀｰﾝのみ ↓↓↓↓↓
    If vtypeTargetPattern.blnFlgWkData Then
        Dim xblnFlgGFood As Boolean
        xblnFlgGFood = False
        '仕入先名称
        If Trim(varrWhereConditionTbl(G_CON_WHERE_SHIIRE_CD, 0)) <> "0" Then
            xSql = xSql & "   AND M_業者企業食材.業者CD = " & varrWhereConditionTbl(G_CON_WHERE_SHIIRE_CD, 0)
            xblnFlgGFood = True
        End If
        '大分類
        If Trim(varrWhereConditionTbl(G_CON_WHERE_DBUNRUI_CD, 0)) <> "0" Then
            xSql = xSql & "   AND M_企業食材.大分類CD = " & varrWhereConditionTbl(G_CON_WHERE_DBUNRUI_CD, 0)
            xblnFlgGFood = True
        End If
        '企業食材コード - From
        If Trim(varrWhereConditionTbl(G_CON_WHERE_KFOOD_CD_FR, 0)) <> "" Then
            xSql = xSql & "   AND M_企業食材.企業食材CD >= '" & varrWhereConditionTbl(G_CON_WHERE_KFOOD_CD_FR, 0) & "'"
            xblnFlgGFood = True
        End If
        '企業食材コード - To
        If Trim(varrWhereConditionTbl(G_CON_WHERE_KFOOD_CD_TO, 0)) <> "" Then
            xSql = xSql & "   AND M_企業食材.企業食材CD <= '" & varrWhereConditionTbl(G_CON_WHERE_KFOOD_CD_TO, 0) & "'"
            xblnFlgGFood = True
        End If
        'FDB商品関連有無
        Select Case Trim(varrWhereConditionTbl(G_CON_WHERE_RELATION, 0))
            Case "0"
                '関連付け"有"の場合
                xSql = xSql & "   AND M_業者企業食材.企業CD Is Not Null"
            Case "1"
                '関連付け"無"の場合
                xSql = xSql & "   AND M_FDB商品関連.メーカーコード Is Null"
            Case Else
                '関連付け"全て"の場合
                xSql = xSql & "   AND (   M_業者企業食材.企業CD Is Not Null"
                xSql = xSql & "        OR M_FDB商品関連.メーカーコード Is Null"
                xSql = xSql & "       )"
        End Select
        '食材取扱基準日
        If (Trim(varrWhereConditionTbl(G_CON_WHERE_FOOD_BASEDATE, 0)) <> "") And (xblnFlgGFood = True) Then
            xSql = xSql & "   AND IsNull(M_業者企業食材.取扱開始日, '0000/00/00') <= '" & Format(varrWhereConditionTbl(G_CON_WHERE_FOOD_BASEDATE, 0), "yyyy/mm/dd") & "'"
            xSql = xSql & "   AND IsNull(M_業者企業食材.取扱終了日, '9999/99/99') >= '" & Format(varrWhereConditionTbl(G_CON_WHERE_FOOD_BASEDATE, 0), "yyyy/mm/dd") & "'"
        End If
        '【共通】検索実行
        xSql = xSql & afGetSqlCommonWhere(varrWhereConditionTbl)
    
    Else
        xSql = xSql & "   AND (   M_業者企業食材.企業CD Is Not Null"
        xSql = xSql & "        OR M_FDB商品関連.メーカーコード Is Null"
        xSql = xSql & "       )"
    End If
    
    afGetSqlSubQuery_KigyoSelfRegist = xSql

End Function


Public Function afGetSqlSubQuery_Maker(vtypePgInfo As TYPE_PG_INFO _
                                    , vtypeTargetPattern As TYPE_PATTERN_DATA _
                                    , varrWhereConditionTbl() As String) As String
'************************************************************************
'*  関数名    : Public Function afGetSqlSubQuery_Maker As Boolean
'*  機能概要  : 検索対象の元となるサブクエリを取得(メーカー)
'*  引数　　　: vtypePgInfo           : PG情報
'*      　　　: vtypeTargetPattern    : DLﾊﾟﾀｰﾝ情報
'*      　　　: varrWhereConditionTbl : 検索条件
'*  戻り値　　: サブクエリSQL
'*  備考      :
'*  更新履歴  : 2012/01/30 Ver 003 新規作成：速度アップのためワークテーブルへの中間データ登録を廃止しサブクエリ化 By 酒匂
'*            : Rev 12.11.12 情報公開可能年月日を加味しないように修正 By 田坂
'************************************************************************
    Dim xSql As String
    Dim xIdx As Integer
    
    '◆◇◆◇◆◇◆↓SELECT句↓(ﾏｽﾀから取得したDLﾊﾟﾀｰﾝの場合そのままINSERTに使うので項目をあわせておく)◆◇◆◇◆◇◆
    xSql = xSql & "SELECT DISTINCT"
    xSql = xSql & "       '" & vtypeTargetPattern.strWkSessionId & "' AS SESSIONID"
    xSql = xSql & "     , '" & vtypeTargetPattern.strWkCreateDate & "' AS 作成日時"
    xSql = xSql & "     , '' AS 業者食材CD"
    xSql = xSql & "     , '' AS 業者食材名称"
    xSql = xSql & "     , 0 AS 業者CD"
    xSql = xSql & "     , '' AS 業者名称"
    xSql = xSql & "     , M_FDB商品情報_商品基本他.業者CD AS 商品情報業者CD"
    xSql = xSql & "     , M_FDB商品情報_商品基本他.メーカーコード AS メーカーコード"
    xSql = xSql & "     , M_FDB商品情報_商品基本他.メーカープライベートコード AS メーカープライベートコード"
    xSql = xSql & "     , M_FDB商品情報_商品基本他.共通商品コード AS 共通商品コード"
    xSql = xSql & "     , M_FDB商品情報_商品基本他.[メーカー名（正式メーカー名）] AS メーカー名"
    xSql = xSql & "     , M_FDB商品情報_商品基本他.[商品名・長] AS 商品名"
    xSql = xSql & "     , CASE WHEN IsNull(M_FDB_JICFSコード大分類.大分類名称, '') <> ''"
    xSql = xSql & "            THEN M_FDB_JICFSコード大分類.大分類名称 + '/' + M_FDB_JICFSコード中分類.中分類名称 + '/' + M_FDB_JICFSコード小分類.小分類名称 + '/' + M_FDB_JICFSコード細分類.細分類名称"
    xSql = xSql & "            ELSE '' END AS JICFS名称 "
    xSql = xSql & "     , 0 AS 希望小売価格"
    xSql = xSql & "     , M_FDB商品情報_商品基本他.内容量 AS 内容量"
    xSql = xSql & "     , M_FDB内容量単位.単位名称 AS 内容量単位"
    xSql = xSql & "     , M_FDB商品情報_商品基本他.メーカー発売日 AS 発売日"
    xSql = xSql & "     , M_FDB商品情報_商品基本他.最新変更日付 AS 最新更新日付"
    xSql = xSql & "     , CASE WHEN M_FDB商品情報_商品基本他.業者CD = 0"
    xSql = xSql & "            THEN 1"
    xSql = xSql & "            ELSE 0 END AS FDBFLG"
    xSql = xSql & "     , CASE WHEN M_FDB画像情報.業者CD Is Not Null"
    xSql = xSql & "            THEN M_FDB画像情報.業者CD"
    xSql = xSql & "            ELSE 0 END AS 画像ﾌｧｲﾙ業者CD"
    xSql = xSql & "     , CASE WHEN M_FDB画像情報.画像ファイル Is Not Null"
    xSql = xSql & "            THEN 1"
    xSql = xSql & "            ELSE 0 END AS 画像ﾌｧｲﾙﾌﾗｸﾞ"
    xSql = xSql & "     , 0 AS 企業登録ﾌﾗｸﾞ"
    xSql = xSql & "     , NULL AS 検索_原産国"
    xSql = xSql & "     , NULL AS [検索_原材料(個別)]"
    xSql = xSql & "     , NULL AS [検索_一括表示:原材料名]"
    xSql = xSql & "     , NULL AS 検索_原材料原産地"
    xSql = xSql & "     , 0 AS 品質非公開ﾌﾗｸﾞ"
    xSql = xSql & "     , 0 AS 価格非公開ﾌﾗｸﾞ"
    xSql = xSql & "     , 0 AS [PB/NB分類コード]"
    '◆◇◆◇◆◇◆↓From句↓◆◇◆◇◆◇◆
    xSql = xSql & "  FROM M_FDB商品情報_商品基本他 WITH(NOLOCK)"
    xSql = xSql & " INNER JOIN"
    xSql = xSql & "       M_ﾒｰｶｰ WITH(NOLOCK)"
    xSql = xSql & "    ON M_FDB商品情報_商品基本他.業者CD = 0"
    xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカーコード = M_ﾒｰｶｰ.ﾒｰｶｰCD"
    xSql = xSql & "  LEFT JOIN"
    xSql = xSql & "       M_FDBﾒｰｶｰ登録商品 WITH(NOLOCK)"
    xSql = xSql & "    ON M_FDB商品情報_商品基本他.業者CD = 0"
    xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカーコード = M_FDBﾒｰｶｰ登録商品.メーカーコード"
    xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカープライベートコード = M_FDBﾒｰｶｰ登録商品.メーカープライベートコード "
    xSql = xSql & "   AND M_FDB商品情報_商品基本他.共通商品コード = M_FDBﾒｰｶｰ登録商品.共通商品コード"
    xSql = xSql & afGetSqlJOINFDBDataForSubQuery(0)   '← 【共通】FDB情報を保持する各種ﾃｰﾌﾞﾙをJOIN
    '◆◇◆◇◆◇◆↓Where句↓◆◇◆◇◆◇◆
    xSql = xSql & " WHERE M_ﾒｰｶｰ.ASPITﾒｰｶｰCD = " & vtypeTargetPattern.lngDLUserKigyoCd
    
    '定期出力時のみの抽出条件
    If vtypeTargetPattern.intOutputFormat = G_CON_OUT_FORMAT_FIX Then
        'Aspitのみﾌﾗｸﾞが立っている場合、Aspit登録商品のみ抽出
        If vtypeTargetPattern.blnAspitRegOnly Then
            xSql = xSql & "   AND M_FDBﾒｰｶｰ登録商品.ﾌｧｲﾈｯﾄﾌﾗｸﾞ = 0"
        End If
        '最終抽出日時
        xSql = xSql & "   AND CASE WHEN IsNull(M_FDB商品情報_商品基本他.更新日付, '') = ''"
        xSql = xSql & "            THEN '9999/99/99'"
        xSql = xSql & "            ELSE M_FDB商品情報_商品基本他.更新日付"
        xSql = xSql & "        END > '" & vtypeTargetPattern.strLastDLDate & "'"
        'バッチ起動日時
        xSql = xSql & "   AND CASE WHEN IsNull(M_FDB商品情報_商品基本他.更新日付, '') = ''"
        xSql = xSql & "            THEN '0000/00/00'"
        xSql = xSql & "            ELSE M_FDB商品情報_商品基本他.更新日付"
        xSql = xSql & "        END <= '" & vtypePgInfo.strPgStartTime & "'"
    End If
    '↓↓↓↓↓ INDEXが効く項目のみ先に絞り込んでおく ※ﾜｰｸ取得ﾊﾟﾀｰﾝのみ ↓↓↓↓↓
    If vtypeTargetPattern.blnFlgWkData Then
        '【共通】検索実行
        xSql = xSql & afGetSqlCommonWhere(varrWhereConditionTbl)
    End If
    
    '正常終了
    afGetSqlSubQuery_Maker = xSql

End Function


Public Function afGetSqlSubQueryFood_Kigyo(vtypePgInfo As TYPE_PG_INFO _
                                    , vtypeTargetPattern As TYPE_PATTERN_DATA _
                                    , varrWhereConditionTbl() As String _
                                    , vintWhereConditionCnt_Chiku As Integer _
                                    , varrWhereConditionTbl_Chiku() As String _
                                    , vintWhereConditionCnt_Gyotai As Integer _
                                    , varrWhereConditionTbl_Gyotai() As String _
                                    , vintWhereConditionCnt_Tenpo As Integer _
                                    , varrWhereConditionTbl_Tenpo() As String _
                                    , vintWhereConditionCnt_Bumon As Integer _
                                    , varrWhereConditionTbl_Bumon() As String) As String
'************************************************************************
'*  関数名    : Public Function afGetSqlSubQueryFood_Kigyo
'*  機能概要  : 検索対象の元となるサブクエリを取得(企業)
'*  引数　　　: vtypePgInfo           : PG情報
'*      　　　: vtypeTargetPattern    : DLﾊﾟﾀｰﾝ情報
'*      　　　: varrWhereConditionTbl : 検索条件
'*  戻り値　　: サブクエリSQL
'*  備考      :
'*  更新履歴  : Rev 14.7.29  食の安心２次対応 by 土井
'************************************************************************
    Dim xSql As String
    Dim xIdx As Integer
    Dim xarrTemp() As String
    
    '----------------------------------------------
    '　SQL作成
    '----------------------------------------------
    '◆◇◆◇◆◇◆↓SELECT句↓(ﾏｽﾀから取得したDLﾊﾟﾀｰﾝの場合そのままINSERTに使うので項目をあわせておく)◆◇◆◇◆◇◆
    xSql = xSql & "SELECT DISTINCT"
    xSql = xSql & "       '" & vtypeTargetPattern.strWkSessionId & "' AS SESSIONID"
    xSql = xSql & "     , '" & vtypeTargetPattern.strSearchedWkCreateDate & "' AS 作成日時"
    xSql = xSql & "     , M_業者企業食材.業者食材CD AS 業者食材CD"
    xSql = xSql & "     , M_業者企業食材.業者食材名称 AS 業者食材名称"
    xSql = xSql & "     , M_業者企業食材.業者CD AS 業者CD"
    xSql = xSql & "     , M_企業仕入先.仕入先略称 AS 業者名称"
    xSql = xSql & "     , 0 AS 商品情報業者CD"
    xSql = xSql & "     , '' AS メーカーコード"
    xSql = xSql & "     , '' AS メーカープライベートコード"
    xSql = xSql & "     , '' AS 共通商品コード"
    xSql = xSql & "     , '' AS メーカー名"
    xSql = xSql & "     , '' AS 商品名"
    xSql = xSql & "     , '' AS JICFS名称"
    xSql = xSql & "     , 0 AS 希望小売価格"
    xSql = xSql & "     , '' AS 内容量"
    xSql = xSql & "     , '' AS 内容量単位"
    xSql = xSql & "     , '' AS 発売日"
    xSql = xSql & "     , '' AS 最新更新日付"
    xSql = xSql & "     , 0 AS FDBFLG"
    xSql = xSql & "     , 0 AS 画像ﾌｧｲﾙ業者CD"
    xSql = xSql & "     , 0 AS 画像ﾌｧｲﾙﾌﾗｸﾞ"
    xSql = xSql & "     , 0 AS 企業登録ﾌﾗｸﾞ"
    xSql = xSql & "     , NULL AS 検索_原産国"
    xSql = xSql & "     , NULL AS [検索_原材料(個別)]"
    xSql = xSql & "     , NULL AS [検索_一括表示:原材料名]"
    xSql = xSql & "     , NULL AS 検索_原材料原産地"
    xSql = xSql & "     , 0 AS 品質非公開ﾌﾗｸﾞ"
    xSql = xSql & "     , 0 AS 価格非公開ﾌﾗｸﾞ"
    xSql = xSql & "     , 0 AS [PB/NB分類コード]"
    '◆◇◆◇◆◇◆↓From句↓◆◇◆◇◆◇◆
    '商品管理対象区分=0 かつ 商品情報と関連付いていない食材を抽出
    xSql = xSql & "  FROM M_業者企業食材 WITH(NOLOCK)"
    xSql = xSql & " INNER JOIN M_企業食材"
    xSql = xSql & "    ON M_業者企業食材.企業CD = M_企業食材.企業CD AND M_業者企業食材.企業食材CD = M_企業食材.企業食材CD"
    xSql = xSql & "  LEFT JOIN M_企業仕入先"
    xSql = xSql & "    ON M_業者企業食材.企業CD = M_企業仕入先.企業CD AND M_業者企業食材.業者CD = M_企業仕入先.仕入先CD"
    '◆◇◆◇◆◇◆↓Where句↓◆◇◆◇◆◇◆
    xSql = xSql & " WHERE M_業者企業食材.企業CD = " & vtypeTargetPattern.lngDLUserKigyoCd
    xSql = xSql & "   AND M_業者企業食材.商品情報管理区分 = 0"
    '商品情報と関連付いていない食材
    xSql = xSql & " AND NOT EXISTS ("
    xSql = xSql & " SELECT * FROM M_FDB商品関連 WHERE 業者CD=M_業者企業食材.業者CD AND (企業CD=0 OR 企業CD=M_業者企業食材.企業CD) AND 業者食材CD=M_業者企業食材.業者食材CD"
    xSql = xSql & " )"
    xSql = xSql & " AND NOT EXISTS ("
    xSql = xSql & " SELECT * FROM M_FDB商品関連_企業 WHERE 業者CD=M_業者企業食材.業者CD AND 企業CD=M_企業食材.企業CD AND 業者食材CD=M_業者企業食材.業者食材CD"
    xSql = xSql & " )"
    If vtypeTargetPattern.blnFlgWkData Then
    '画面から抽出の場合、検索条件の情報は加味する
        '仕入先名称
        If Trim(varrWhereConditionTbl(G_CON_WHERE_SHIIRE_CD, 0)) <> "0" Then
            xSql = xSql & "   AND M_業者企業食材.業者CD = " & varrWhereConditionTbl(G_CON_WHERE_SHIIRE_CD, 0)
        End If
        '企業食材コード - From
        If Trim(varrWhereConditionTbl(G_CON_WHERE_KFOOD_CD_FR, 0)) <> "" Then
            xSql = xSql & "   AND M_業者企業食材.企業食材CD >= '" & Trim(varrWhereConditionTbl(G_CON_WHERE_KFOOD_CD_FR, 0)) & "'"
        End If
        '企業食材コード - To
        If Trim(varrWhereConditionTbl(G_CON_WHERE_KFOOD_CD_TO, 0)) <> "" Then
            xSql = xSql & "   AND M_業者企業食材.企業食材CD <= '" & Trim(varrWhereConditionTbl(G_CON_WHERE_KFOOD_CD_TO, 0)) & "'"
        End If
        '企業食材名称
        If Trim(varrWhereConditionTbl(G_CON_WHERE_KFOOD_NAME, 0)) <> "" Then
            xSql = xSql & "   AND (M_企業食材.企業食材名称 LIKE '%" & Trim(varrWhereConditionTbl(G_CON_WHERE_KFOOD_NAME, 0)) & "%'"
            xSql = xSql & "    OR  M_企業食材.企業食材ｶﾅ名称 LIKE '%" & Trim(varrWhereConditionTbl(G_CON_WHERE_KFOOD_NAME, 0)) & "%')"
        End If
        '大分類
        If Trim(varrWhereConditionTbl(G_CON_WHERE_DBUNRUI_CD, 0)) <> "0" Then
            xSql = xSql & "   AND M_企業食材.大分類CD = " & Trim(varrWhereConditionTbl(G_CON_WHERE_DBUNRUI_CD, 0))
        End If
        '食材取扱基準日
        If (Trim(varrWhereConditionTbl(G_CON_WHERE_FOOD_BASEDATE, 0)) <> "") Then
            xSql = xSql & "   AND IsNull(M_業者企業食材.取扱開始日, '0000/00/00') <= '" & Format(varrWhereConditionTbl(G_CON_WHERE_FOOD_BASEDATE, 0), "yyyy/mm/dd") & "'"
            xSql = xSql & "   AND IsNull(M_業者企業食材.取扱終了日, '9999/99/99') >= '" & Format(varrWhereConditionTbl(G_CON_WHERE_FOOD_BASEDATE, 0), "yyyy/mm/dd") & "'"
        End If
        xSql = xSql & afGetSearchSql_ShiireJisseki("M_業者企業食材", _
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

    '正常終了
    afGetSqlSubQueryFood_Kigyo = xSql
End Function


Public Function afGetSqlSubQueryFood_Tenpo(vtypePgInfo As TYPE_PG_INFO _
                                    , vtypeTargetPattern As TYPE_PATTERN_DATA _
                                    , varrWhereConditionTbl() As String _
                                    , vintWhereConditionCnt_Chiku As Integer _
                                    , varrWhereConditionTbl_Chiku() As String _
                                    , vintWhereConditionCnt_Gyotai As Integer _
                                    , varrWhereConditionTbl_Gyotai() As String _
                                    , vintWhereConditionCnt_Tenpo As Integer _
                                    , varrWhereConditionTbl_Tenpo() As String _
                                    , vintWhereConditionCnt_Bumon As Integer _
                                    , varrWhereConditionTbl_Bumon() As String) As String
'************************************************************************
'*  関数名    : Public Function afGetSqlSubQueryFood_Tenpo
'*  機能概要  : 検索対象の元となるサブクエリを取得(店舗)
'*  引数　　　: vtypePgInfo           : PG情報
'*      　　　: vtypeTargetPattern    : DLﾊﾟﾀｰﾝ情報
'*      　　　: varrWhereConditionTbl : 検索条件
'*  戻り値　　: サブクエリSQL
'*  備考      :
'*  更新履歴  : Rev 14.7.29  食の安心２次対応 by 土井
'************************************************************************
    Dim xSql As String
    Dim xIdx As Integer
    Dim xarrTemp() As String
    
    '----------------------------------------------
    '　SQL作成
    '----------------------------------------------
    '◆◇◆◇◆◇◆↓SELECT句↓(ﾏｽﾀから取得したDLﾊﾟﾀｰﾝの場合そのままINSERTに使うので項目をあわせておく)◆◇◆◇◆◇◆
    xSql = xSql & "SELECT DISTINCT"
    xSql = xSql & "       '" & vtypeTargetPattern.strWkSessionId & "' AS SESSIONID"
    xSql = xSql & "     , '" & vtypeTargetPattern.strSearchedWkCreateDate & "' AS 作成日時"
    xSql = xSql & "     , M_業者企業食材.業者食材CD AS 業者食材CD"
    xSql = xSql & "     , M_業者企業食材.業者食材名称 AS 業者食材名称"
    xSql = xSql & "     , M_業者企業食材.業者CD AS 業者CD"
    xSql = xSql & "     , M_企業仕入先.仕入先略称 AS 業者名称"
    xSql = xSql & "     , 0 AS 商品情報業者CD"
    xSql = xSql & "     , '' AS メーカーコード"
    xSql = xSql & "     , '' AS メーカープライベートコード"
    xSql = xSql & "     , '' AS 共通商品コード"
    xSql = xSql & "     , '' AS メーカー名"
    xSql = xSql & "     , '' AS 商品名"
    xSql = xSql & "     , '' AS JICFS名称"
    xSql = xSql & "     , 0 AS 希望小売価格"
    xSql = xSql & "     , '' AS 内容量"
    xSql = xSql & "     , '' AS 内容量単位"
    xSql = xSql & "     , '' AS 発売日"
    xSql = xSql & "     , '' AS 最新更新日付"
    xSql = xSql & "     , 0 AS FDBFLG"
    xSql = xSql & "     , 0 AS 画像ﾌｧｲﾙ業者CD"
    xSql = xSql & "     , 0 AS 画像ﾌｧｲﾙﾌﾗｸﾞ"
    xSql = xSql & "     , 0 AS 企業登録ﾌﾗｸﾞ"
    xSql = xSql & "     , NULL AS 検索_原産国"
    xSql = xSql & "     , NULL AS [検索_原材料(個別)]"
    xSql = xSql & "     , NULL AS [検索_一括表示:原材料名]"
    xSql = xSql & "     , NULL AS 検索_原材料原産地"
    xSql = xSql & "     , 0 AS 品質非公開ﾌﾗｸﾞ"
    xSql = xSql & "     , 0 AS 価格非公開ﾌﾗｸﾞ"
    xSql = xSql & "     , 0 AS [PB/NB分類コード]"
    '◆◇◆◇◆◇◆↓From句↓◆◇◆◇◆◇◆
    '商品管理対象区分=0 かつ 商品情報と関連付いていない食材を抽出
    xSql = xSql & "  FROM M_業者企業食材 WITH(NOLOCK)"
    xSql = xSql & " INNER JOIN M_企業食材"
    xSql = xSql & "    ON (CASE WHEN M_企業食材.新仕入先開始日 >= CONVERT(CHAR,SYSDATETIME(),111) THEN M_企業食材.旧食材ID ELSE M_企業食材.新食材ID END) = M_業者企業食材.食材ID "
    xSql = xSql & "  LEFT JOIN M_企業仕入先"
    xSql = xSql & "    ON M_業者企業食材.企業CD = M_企業仕入先.企業CD AND M_業者企業食材.業者CD = M_企業仕入先.仕入先CD"
    '◆◇◆◇◆◇◆↓Where句↓◆◇◆◇◆◇◆
    xSql = xSql & " WHERE M_業者企業食材.企業CD = " & vtypeTargetPattern.lngDLUserKigyoCd
    xSql = xSql & "   AND M_業者企業食材.商品情報管理区分 = 0"
    '商品情報と関連付いていない食材
    xSql = xSql & " AND NOT EXISTS ("
    xSql = xSql & " SELECT * FROM M_FDB商品関連 WHERE 業者CD=M_業者企業食材.業者CD AND (企業CD=0 OR 企業CD=M_業者企業食材.企業CD) AND 業者食材CD=M_業者企業食材.業者食材CD"
    xSql = xSql & " )"
    xSql = xSql & " AND NOT EXISTS ("
    xSql = xSql & " SELECT * FROM M_FDB商品関連_企業 WHERE 業者CD=M_業者企業食材.業者CD AND 企業CD=M_企業食材.企業CD AND 業者食材CD=M_業者企業食材.業者食材CD"
    xSql = xSql & " )"
    If vtypeTargetPattern.blnFlgWkData Then
    '画面から抽出の場合、検索条件の情報は加味する
        '仕入先名称
        If Trim(varrWhereConditionTbl(G_CON_WHERE_SHIIRE_CD, 0)) <> "0" Then
            xSql = xSql & "   AND M_業者企業食材.業者CD = " & varrWhereConditionTbl(G_CON_WHERE_SHIIRE_CD, 0)
        End If
        '企業食材コード - From
        If Trim(varrWhereConditionTbl(G_CON_WHERE_KFOOD_CD_FR, 0)) <> "" Then
            xSql = xSql & "   AND M_業者企業食材.企業食材CD >= '" & Trim(varrWhereConditionTbl(G_CON_WHERE_KFOOD_CD_FR, 0)) & "'"
        End If
        '企業食材コード - To
        If Trim(varrWhereConditionTbl(G_CON_WHERE_KFOOD_CD_TO, 0)) <> "" Then
            xSql = xSql & "   AND M_業者企業食材.企業食材CD <= '" & Trim(varrWhereConditionTbl(G_CON_WHERE_KFOOD_CD_TO, 0)) & "'"
        End If
        '企業食材名称
        If Trim(varrWhereConditionTbl(G_CON_WHERE_KFOOD_NAME, 0)) <> "" Then
            xSql = xSql & "   AND (M_企業食材.企業食材名称 LIKE '%" & Trim(varrWhereConditionTbl(G_CON_WHERE_KFOOD_NAME, 0)) & "%'"
            xSql = xSql & "    OR  M_企業食材.企業食材ｶﾅ名称 LIKE '%" & Trim(varrWhereConditionTbl(G_CON_WHERE_KFOOD_NAME, 0)) & "%')"
        End If
        '大分類
        If Trim(varrWhereConditionTbl(G_CON_WHERE_DBUNRUI_CD, 0)) <> "0" Then
            xSql = xSql & "   AND M_企業食材.大分類CD = " & Trim(varrWhereConditionTbl(G_CON_WHERE_DBUNRUI_CD, 0))
        End If
        '食材取扱基準日
        If (Trim(varrWhereConditionTbl(G_CON_WHERE_FOOD_BASEDATE, 0)) <> "") Then
            xSql = xSql & "   AND IsNull(M_業者企業食材.取扱開始日, '0000/00/00') <= '" & Format(varrWhereConditionTbl(G_CON_WHERE_FOOD_BASEDATE, 0), "yyyy/mm/dd") & "'"
            xSql = xSql & "   AND IsNull(M_業者企業食材.取扱終了日, '9999/99/99') >= '" & Format(varrWhereConditionTbl(G_CON_WHERE_FOOD_BASEDATE, 0), "yyyy/mm/dd") & "'"
        End If
        '仕入実績
        xSql = xSql & afGetSearchSql_ShiireJisseki("M_業者企業食材", _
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

    '正常終了
    afGetSqlSubQueryFood_Tenpo = xSql
End Function


Public Function afGetSqlSubQueryFood_Shiire(vtypePgInfo As TYPE_PG_INFO _
                                    , vtypeTargetPattern As TYPE_PATTERN_DATA _
                                    , varrWhereConditionTbl() As String) As String
'************************************************************************
'*  関数名    : Public Function afGetSqlSubQueryFood_Shiire
'*  機能概要  : 検索対象の元となるサブクエリを取得(仕入先)
'*  引数　　　: vtypePgInfo           : PG情報
'*      　　　: vtypeTargetPattern    : DLﾊﾟﾀｰﾝ情報
'*      　　　: varrWhereConditionTbl : 検索条件
'*  戻り値　　: サブクエリSQL
'*  備考      :
'*  更新履歴  : Rev 14.7.29  食の安心２次対応 by 土井
'************************************************************************
    Dim xSql As String
    Dim xIdx As Integer
    Dim xarrTemp() As String
    
    '----------------------------------------------
    '　SQL作成
    '----------------------------------------------
    '◆◇◆◇◆◇◆↓SELECT句↓(ﾏｽﾀから取得したDLﾊﾟﾀｰﾝの場合そのままINSERTに使うので項目をあわせておく)◆◇◆◇◆◇◆
    xSql = xSql & "SELECT DISTINCT"
    xSql = xSql & "       '" & vtypeTargetPattern.strWkSessionId & "' AS SESSIONID"
    xSql = xSql & "     , '" & vtypeTargetPattern.strSearchedWkCreateDate & "' AS 作成日時"
    xSql = xSql & "     , M_業者企業食材.業者食材CD AS 業者食材CD"
    xSql = xSql & "     , M_業者企業食材.業者食材名称 AS 業者食材名称"
    xSql = xSql & "     , M_業者企業食材.業者CD AS 業者CD"
    xSql = xSql & "     , M_企業仕入先.仕入先略称 AS 業者名称"
    xSql = xSql & "     , 0 AS 商品情報業者CD"
    xSql = xSql & "     , '' AS メーカーコード"
    xSql = xSql & "     , '' AS メーカープライベートコード"
    xSql = xSql & "     , '' AS 共通商品コード"
    xSql = xSql & "     , '' AS メーカー名"
    xSql = xSql & "     , '' AS 商品名"
    xSql = xSql & "     , '' AS JICFS名称"
    xSql = xSql & "     , 0 AS 希望小売価格"
    xSql = xSql & "     , '' AS 内容量"
    xSql = xSql & "     , '' AS 内容量単位"
    xSql = xSql & "     , '' AS 発売日"
    xSql = xSql & "     , '' AS 最新更新日付"
    xSql = xSql & "     , 0 AS FDBFLG"
    xSql = xSql & "     , 0 AS 画像ﾌｧｲﾙ業者CD"
    xSql = xSql & "     , 0 AS 画像ﾌｧｲﾙﾌﾗｸﾞ"
    xSql = xSql & "     , 0 AS 企業登録ﾌﾗｸﾞ"
    xSql = xSql & "     , NULL AS 検索_原産国"
    xSql = xSql & "     , NULL AS [検索_原材料(個別)]"
    xSql = xSql & "     , NULL AS [検索_一括表示:原材料名]"
    xSql = xSql & "     , NULL AS 検索_原材料原産地"
    xSql = xSql & "     , 0 AS 品質非公開ﾌﾗｸﾞ"
    xSql = xSql & "     , 0 AS 価格非公開ﾌﾗｸﾞ"
    xSql = xSql & "     , 0 AS [PB/NB分類コード]"
    xSql = xSql & "     , M_業者企業食材.企業CD AS 企業CD"
    '◆◇◆◇◆◇◆↓From句↓◆◇◆◇◆◇◆
    '商品管理対象区分=0 かつ 商品情報と関連付いていない食材を抽出
    xSql = xSql & "  FROM M_業者企業食材 WITH(NOLOCK)"
    xSql = xSql & " INNER JOIN M_企業仕入先"
    xSql = xSql & "    ON M_業者企業食材.企業CD = M_企業仕入先.企業CD AND M_業者企業食材.業者CD = M_企業仕入先.仕入先CD"
    xSql = xSql & " INNER JOIN M_企業修正"
    xSql = xSql & "    ON M_企業修正.企業CD = M_企業仕入先.企業CD AND M_企業修正.食の安心情報ｻｰﾋﾞｽ使用区分 = 1"
    xSql = xSql & "  LEFT JOIN M_企業食材"
    xSql = xSql & "    ON M_業者企業食材.企業CD = M_企業食材.企業CD AND M_業者企業食材.企業食材CD = M_企業食材.企業食材CD"
    '◆◇◆◇◆◇◆↓Where句↓◆◇◆◇◆◇◆
    xSql = xSql & " WHERE M_業者企業食材.業者CD = " & vtypeTargetPattern.lngDLUserKigyoCd
    xSql = xSql & "   AND M_業者企業食材.商品情報管理区分 = 0"
    '商品情報と関連付いていない食材
    xSql = xSql & " AND NOT EXISTS ("
    xSql = xSql & " SELECT * FROM M_FDB商品関連 WHERE 業者CD=M_業者企業食材.業者CD AND (企業CD=0 OR 企業CD=M_業者企業食材.企業CD) AND 業者食材CD=M_業者企業食材.業者食材CD"
    xSql = xSql & " )"
    If vtypeTargetPattern.blnFlgWkData Then
    '画面から抽出の場合、検索条件の情報は加味する
        '企業名称
        If Trim(varrWhereConditionTbl(G_CON_WHERE_KIGYO_CD, 0)) <> "0" Then
            xSql = xSql & "   AND M_業者企業食材.企業CD = " & varrWhereConditionTbl(G_CON_WHERE_KIGYO_CD, 0)
        End If
        '業者食材コード - From
        If Trim(varrWhereConditionTbl(G_CON_WHERE_GFOOD_CD_FR, 0)) <> "" Then
            xSql = xSql & "   AND M_業者企業食材.業者食材CD >= '" & Trim(varrWhereConditionTbl(G_CON_WHERE_GFOOD_CD_FR, 0)) & "'"
        End If
        '業者食材コード - To
        If Trim(varrWhereConditionTbl(G_CON_WHERE_GFOOD_CD_TO, 0)) <> "" Then
            xSql = xSql & "   AND M_業者企業食材.業者食材CD <= '" & Trim(varrWhereConditionTbl(G_CON_WHERE_GFOOD_CD_TO, 0)) & "'"
        End If
        '業者食材名称
        If Trim(varrWhereConditionTbl(G_CON_WHERE_GFOOD_NAME, 0)) <> "" Then
            xSql = xSql & "   AND (M_業者企業食材.業者食材名称 LIKE '%" & Trim(varrWhereConditionTbl(G_CON_WHERE_GFOOD_NAME, 0)) & "%'"
            xSql = xSql & "    OR  M_業者企業食材.業者食材ｶﾅ名称 LIKE '%" & Trim(varrWhereConditionTbl(G_CON_WHERE_GFOOD_NAME, 0)) & "%')"
        End If
        '食材取扱基準日
        If (Trim(varrWhereConditionTbl(G_CON_WHERE_FOOD_BASEDATE, 0)) <> "") Then
            xSql = xSql & "   AND IsNull(M_業者企業食材.取扱開始日, '0000/00/00') <= '" & Format(varrWhereConditionTbl(G_CON_WHERE_FOOD_BASEDATE, 0), "yyyy/mm/dd") & "'"
            xSql = xSql & "   AND IsNull(M_業者企業食材.取扱終了日, '9999/99/99') >= '" & Format(varrWhereConditionTbl(G_CON_WHERE_FOOD_BASEDATE, 0), "yyyy/mm/dd") & "'"
        End If
    End If

    '正常終了
    afGetSqlSubQueryFood_Shiire = xSql
End Function

