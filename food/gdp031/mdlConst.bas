Attribute VB_Name = "mdlConst"
Option Explicit
Option Base 0
'************************************************************************
'*  モジュール名　: 定数・構造体定義用モジュール
'*  版数　　　　　: 001
'*  機能概要　　　:
'*  備考　　　　　:
'*  更新履歴　　　: 2009/08/10 Rev 9.8.11 新規作成 By 鈴木
'*                : Rev 23.5.15  V2A9-617 請求締処理の追加対応（s-1244） by 横尾
'*                : Rev 23.7.5   V2A9-467 アスピットからの請求書におけるレイアウト変更（s-1211） by 横尾
'*                : Rev 25.1.20  V2A9-983 (食の安心リニューアル関連)ASPITからの請求における利用料計算機能追加 (s-1296) by 伊藤
'*                : Rev 25.4.30  V2A9-983 (食の安心リニューアル関連)ASPITからの請求における利用料計算機能追加 (s-1296) by 伊藤
'************************************************************************

'■定数

'バッチ起動時のDB種別
Public Const G_CON_BATCH_DB_TYPE As Integer = 1

'プログラム名
Public Const G_CON_NAME_PRGM As String = "gdp031"
Public Const G_CON_NAME_ERR As String = "Err_gdp031"

'企業区分
Public Const G_CON_KIGYO_KBN_SHIIRE As Integer = 2  '仕入先
Public Const G_CON_KIGYO_KBN_KIGYO As Integer = 3   '企業
Public Const G_CON_KIGYO_KBN_MAKER As Integer = 6   'メーカー

'課金区分
Public Const G_CON_KAKIN_KBN_UNIFORM            As Integer = 0  '一律
Public Const G_CON_KAKIN_KBN_FIX                As Integer = 1  '固定
Public Const G_CON_KAKIN_KBN_PASS               As Integer = 2  '通過金額
Public Const G_CON_KAKIN_KBN_LINE               As Integer = 3  '発注行数
Public Const G_CON_KAKIN_KBN_FAX                As Integer = 4  'FAX枚数
Public Const G_CON_KAKIN_KBN_SAFETY_GOODS       As Integer = 5  '食の安心情報(商品数)
Public Const G_CON_KAKIN_KBN_MULTI              As Integer = 9  '複合
'計算用課金区分
Public Const G_CON_KAKIN_KBN_SAFETY_FIX         As Integer = 7  '食の安心情報(固定額) ※計算用
Public Const G_CON_KAKIN_KBN_SAFETY_FIX_MAKER   As Integer = 8  '食の安心情報(メーカー固定額) ※計算用
Public Const G_CON_KAKIN_KBN_MULTI_MAKER        As Integer = 10 'メーカー複合課金　※計算用

'新料金体系商品数区分（1：自社管理食材数 2：関連付け商品数）
Public Const G_CON_SHOHIN_KBN_JISHA             As Integer = 1  '自社管理食材数
Public Const G_CON_SHOHIN_KBN_KANREN            As Integer = 2  '関連付け商品数

'調整金額10、調整金額項目名10
Public Const G_CON_CHOSEI_MONEY10 As Integer = 100
Public Const G_CON_CHOSEI_NAME10  As String = "ＷＥＢ発行値引き"

'食の安心情報値引
Public Const G_CON_MEISAI_NAME_NEBIKI_SAFETY  As String = "食の安心情報値引き"

'自社管理食材数・関連付け商品数
Public Const G_CON_MEISAI_NAME_JISHA_SAFETY  As String = "自社管理食材数"
Public Const G_CON_MEISAI_NAME_KANREN_SAFETY  As String = "関連付け商品数"
Public Const G_CON_MEISAI_NAME_JISHA_NEBIKI_SAFETY  As String = "自社管理食材数値引き"
Public Const G_CON_MEISAI_NAME_KANREN_NEBIKI_SAFETY  As String = "関連付け商品数値引き"
Public Const G_CON_MEISAI_NAME_JISHA_KOTEIKINGAKU_SAFETY  As String = "自社管理食材数固定金額"
Public Const G_CON_MEISAI_NAME_KANREN_KOTEIKINGAKU_SAFETY  As String = "関連付け商品数固定金額"

'■構造体

'引数
Public Type G_TYPE_ARGUMENT
    blnBatchStartFlg    As Boolean  'バッチ起動フラグ
    intKigyoKbn         As Integer  '企業区分
    intSkipKbn          As Integer  'スキップ区分
    strSkipKigyoCd      As String   'スキップ企業CD
    strSessionId        As String   'セッションID
    strSakuseiDate      As String   '作成日時
    intDBType           As Integer  'DB接続種別
End Type

'税率情報
Public Type G_TYPE_ZEIRITSU
    strRate             As String   '消費税率
    strNewRate          As String   '新消費税率
    strNewRateStartDate As String   '新消費税率適用開始日
End Type

'請求全体に関わる情報
Public Type G_TYPE_SEIKYU_INFO
    strSimeFrom         As String   '締年月初日
    strSimeTo           As String   '締年月末日
    strSimeId           As String   '締IDを求める
    strSimeName         As String   '締名称を求める
End Type

'積み上げ課金額・値引額
Public Type G_TYPE_KAKIN_SUMMARY
    lngKakin_Aspit      As Long     '課金額(ASPIT)
    lngKakin_Safety     As Long     '課金額(食の安心情報)
    lngNebiki_Aspit     As Long     '値引額(ASPIT)
    lngNebiki_Safety    As Long     '値引額(食の安心情報)
End Type


