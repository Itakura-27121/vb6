Attribute VB_Name = "mdlConst"
Option Explicit
Option Base 0
'************************************************************************
'*  モジュール名  : mdlConst
'*  機能概要      : グローバル定数・変数・構造体格納用モジュール
'*  備考          : 
'*  更新履歴      : 2009/11/17 新規作成 By 鈴木
'*                : 2010/07/12 ﾊﾟﾀｰﾝ設定の項目名出力ﾌﾗｸﾞに対応 By 鈴木
'*                : Rev 10.7.23  Finet連携用ﾃﾞｰﾀ抽出に対応 By 土井
'*                : Rev 10.9.16  Finet連携用ﾃﾞｰﾀ抽出に対応 By 樋野
'*                : Rev 10.10.19 検索置換文字列、検索区分の定数を追加 By 鈴木
'*                : Rev 12.3.21 抽出数上限エラーを追加 By 鈴木
'*                : Rev 14.7.29 食の安心２次対象 by 土井
'*                : Rev 20.11.27 No.165 食の安心情報サービスへのアレルゲン一覧表の機能追加（s-1037） by 鈴木
'************************************************************************

'■ 定数
Public Const G_CON_PROGRAM_ID = "fmp080"
Public Const G_CON_PROGRAM_ID_ERR = "Err_fmp080"
'DBTimeOut時間(秒)
Public Const G_CON_DB_TIMEOUT_MINUTE = 150
'バッチ起動時のDB種別
Public Const G_CON_BATCH_DB_TYPE As Integer = 1
'処理状況
Public Const G_CON_STATUS_NODATA = 500          '抽出対象データ無し
Public Const G_CON_STATUS_CNT_LIMIT = 600       '抽出可能上限数オーバー
Public Const G_CON_STATUS_MST_DEL = 800         '他ﾕｰｻﾞによるﾏｽﾀ削除
Public Const G_CON_STATUS_ERR = 999             'エラー
'DLﾊﾟﾀｰﾝのﾌｧｲﾙ形式
Public Const G_CON_FILE_FORMAT_CSV = 0          '可変長(CSV)
Public Const G_CON_FILE_FORMAT_DAT = 1          '固定長(DAT)
'DLﾊﾟﾀｰﾝの出力形式
Public Const G_CON_OUT_FORMAT_MANUAL = 0        '手動
Public Const G_CON_OUT_FORMAT_AUTO = 1          '自動
Public Const G_CON_OUT_FORMAT_FIX = 2           '定期
'画像ﾌｧｲﾙ名ﾊﾟﾀｰﾝ
Public Const G_CON_IMAGE_FNAME_CD = 0           'ｺｰﾄﾞ
Public Const G_CON_IMAGE_FNAME_CD_NM = 1        'ｺｰﾄﾞ+商品名
Public Const G_CON_IMAGE_FNAME_NONE = 9         'ﾌｧｲﾙ出力しない
'商品情報抽出条件
Public Const G_CON_WHERE_KIGYO_CD = 0           '企業CD(0:全て その他:選択企業CD)
Public Const G_CON_WHERE_GFOOD_CD_FR = 1        '業者食材CDFROM
Public Const G_CON_WHERE_GFOOD_CD_TO = 2        '業者食材CDTO
Public Const G_CON_WHERE_GFOOD_NAME = 3         '業者食材名称
Public Const G_CON_WHERE_SHIIRE_CD = 4          '仕入先CD(0:全て その他:選択仕入先CD)
Public Const G_CON_WHERE_DBUNRUI_CD = 5         '大分類CD(0:全て その他:選択大分類CD)
Public Const G_CON_WHERE_KFOOD_CD_FR = 6        '企業食材CDFROM
Public Const G_CON_WHERE_KFOOD_CD_TO = 7        '企業食材CDTO
Public Const G_CON_WHERE_KFOOD_NAME = 8         '企業食材名称
Public Const G_CON_WHERE_RELATION = 9           '商品関連付(0:有 1:無 2:全て)
Public Const G_CON_WHERE_SELF_REGIST = 10       '自社登録商品(0:全て 1:自社登録商品情報のみ)
Public Const G_CON_WHERE_ADD_NON_HANDLING = 11  '取扱終了食品(0:含まない 1:含む)
Public Const G_CON_WHERE_MAKERP_CD_FR = 12      'ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞFROM
Public Const G_CON_WHERE_MAKERP_CD_TO = 13      'ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞTO
Public Const G_CON_WHERE_COMMON_CD_FR = 14      '共通商品ｺｰﾄﾞFROM
Public Const G_CON_WHERE_COMMON_CD_TO = 15      '共通商品ｺｰﾄﾞTO
Public Const G_CON_WHERE_GOODS_NAME = 16        '商品名称
Public Const G_CON_WHERE_GOODS_NAME_KBN = 17    '商品名称条件(0:AND 1:OR 2:含まない)
Public Const G_CON_WHERE_KIKAKU = 18            '規格
Public Const G_CON_WHERE_KIKAKU_KBN = 19        '規格条件(0:AND 1:OR 2:含まない)
Public Const G_CON_WHERE_ALLERGEN_INFO = 20     'ｱﾚﾙｹﾞﾝ情報(0:未入力 1:含む 2:含まない 9:全て)
Public Const G_CON_WHERE_ALLERGEN_CON = 21      'ｱﾚﾙｹﾞﾝｺﾝﾀﾐ(0:off 1:on)
Public Const G_CON_WHERE_GEN_KUNI_CD = 22       '原産国ｺｰﾄﾞ(-1:未入力 0:未選択 その他:選択国ｺｰﾄﾞ)
Public Const G_CON_WHERE_GEN_KUNI_TXT = 23      '原産国_曖昧
Public Const G_CON_WHERE_GEN_KUNI_KBN = 24      '原産国条件(0:off 1:on)
Public Const G_CON_WHERE_GEN_RYOU_TXT = 25      '原材料
Public Const G_CON_WHERE_GEN_RYOU_KBN = 26      '原材料条件(0:AND 1:OR 2:含まない)
Public Const G_CON_WHERE_GEN_SANTI_TXT = 27     '原材料原産地
Public Const G_CON_WHERE_GEN_SANTI_KBN = 28     '原材料原産地条件(0:AND 1:OR 2:含まない)
Public Const G_CON_WHERE_GENE_KBN = 29          '主原料の遺伝子組換(-1:未入力 0:全て その他:選択値)
Public Const G_CON_WHERE_LAST_UPDATE = 30       '最終更新日付
Public Const G_CON_WHERE_MUST_ITEM_ALL = 31     '必須項目_全て(0:off 1:on)
Public Const G_CON_WHERE_MUST_ITEM_PART = 32    '必須項目_一部(0:off 1:on)
Public Const G_CON_WHERE_MUST_ITEM_OTHER = 33   '必須項目_取引先(0:off 1:on)
Public Const G_CON_WHERE_COM_TYPE = 34          '店舗区分
Public Const G_CON_WHERE_REF_TARGET = 35        '参照対象
Public Const G_CON_WHERE_FOOD_BASEDATE = 36     '取扱食材基準日
Public Const G_CON_WHERE_INPUT_KIGYO = 37       '商品情報登録元_企業
Public Const G_CON_WHERE_INPUT_SHIIRESAKI = 38  '商品情報登録元_仕入先
Public Const G_CON_WHERE_INPUT_MAKER = 39       '商品情報登録元_ﾒｰｶｰ
Public Const G_CON_WHERE_SHIIREKIKAN_KBN = 40   '仕入実績期間区分
Public Const G_CON_WHERE_SHIIREKIKAN_FROM = 41  '仕入実績期間From
Public Const G_CON_WHERE_SHIIREKIKAN_TO = 42    '仕入実績期間To

'商品情報抽出条件_JICFS
Public Const G_CON_WHERE_JICFS_LARGE_CD = 0     '大分類CD
Public Const G_CON_WHERE_JICFS_MIDDLE_CD = 1    '中分類CD
Public Const G_CON_WHERE_JICFS_SMALL_CD = 2     '小分類CD
Public Const G_CON_WHERE_JICFS_SUB_CD = 3       '細分類CD
'ﾏｽﾀ項目のｶﾃｺﾞﾘCD
Public Const G_CON_INFO_CATEGORY_GOODS = 0      '商品情報
Public Const G_CON_INFO_CATEGORY_ITF = 1        'ITF情報
Public Const G_CON_INFO_CATEGORY_UCHIWAKE = 2   '内訳情報
Public Const G_CON_INFO_CATEGORY_IMAGE = 3      '画像・添付ﾌｧｲﾙ情報
Public Const G_CON_INFO_CATEGORY_SYOKUZAI = 9   '食材情報   Ins 10.09.16
'ワーク操作時、仮作成日時
'Public Const G_CON_WK_TEMP_CREATE_DATE = "9999/99/99 99:99:99"
'定期出力の場合の出力先フォルダ
Public Const G_CON_TEIKI_OUTPUT_FOLDER = "YOYAKU"
'検索置換文字列(add 2010/10/19)
Public Const G_CON_SEARCH_REPLACE = "___REPLACE___"
'検索区分(add 2010/10/19)
Public Const G_CON_SEARCH_KUBUN_AND = "0"       '検索条件区分(AND)
Public Const G_CON_SEARCH_KUBUN_OR = "1"        '検索条件区分(OR)
Public Const G_CON_SEARCH_KUBUN_NONE = "2"      '検索条件区分(含まない)

Public Enum TEST
    TEST1 = 1
    TEST2 = 2
End Enum

'■ 構造体

'PG情報
Public Type TYPE_PG_INFO
    blnTaskStartFlg     As Boolean   'タスク起動フラグ(True:タスク起動 False:ASP起動)
    strArgSessionID     As String    '(引数)セッションID
    strArgCreateDate    As String    '(引数)作成日時
    strArgTaskStartTime As String    '(引数)タスク起動時間(hh:nn - 30分区切り)
    strPgStartTime      As String    'PG処理開始時間
    strPgEndTime        As String    'PG処理終了時間
    strSendFilePath     As String    'ﾃﾞｰﾀ送信ﾌｧｲﾙﾊﾟｽ名("\"で終わる)
    intDBType           As Integer   '接続DB種別
End Type

'DLﾊﾟﾀｰﾝ別情報
Public Type TYPE_PATTERN_DATA
    lngPatternID            As Long      'ﾊﾟﾀｰﾝID
    strPatternName          As String    'ﾊﾟﾀｰﾝ名
    strSessionID            As String    'ﾜｰｸのSESSIONID(ﾏｽﾀﾃﾞｰﾀの場合空文字)
    strCreateDate           As String    'ﾜｰｸの作成日時(ﾏｽﾀﾃﾞｰﾀの場合空文字)
    intFileFormat           As Integer   'ﾌｧｲﾙ形式
    intOutputFormat         As Integer   '出力形式
    strOutputTime           As String    '出力時間
    strFileName_Info        As String    'ﾌｧｲﾙ名称(商品情報)
    strFileName_ITF         As String    'ﾌｧｲﾙ名称(ITF情報)
    strFileName_Uchi        As String    'ﾌｧｲﾙ名称(内訳情報)
    strFileName_Tenpu       As String    'ﾌｧｲﾙ名称(画像・添付ﾌｧｲﾙ情報)
    strFileName_Syoku       As String    'ﾌｧｲﾙ名称(食材情報)  Ins 10.09.16
    intImageNamePt          As Integer   '画像ﾌｧｲﾙ名ﾊﾟﾀｰﾝ
    blnFlgWkData            As Boolean   'ワークデータフラグ
    intDLUserKigyoKbn       As Integer   'DL者の企業区分
    lngDLUserKigyoCd        As Long      'DL者の企業CD
    intDLUserTenpoCd        As Integer   'DL者の店舗CD
    strDLUserLogonId        As String    'DL者のﾕｰｻﾞID
    strLastDLDate           As String    '最終抽出日時
    blnAspitRegOnly         As String    'Aspit登録ﾃﾞｰﾀのみﾌﾗｸﾞ(True時、Aspit登録商品情報のみを抽出)
    strFDBOutputPathOrigin  As String    'FDB出力先ﾊﾟｽ(DB登録まま)
    strFDBOutputPath        As String    'FDB出力先ﾊﾟｽ("\"で終わらない様に調整)
    strWorkPath             As String    '作業用ﾌｫﾙﾀﾞ名("\"で終わらない)
    strOutputFileName       As String    '出力ﾌｧｲﾙ名(lzh形式)
    strOutputFileFullPath   As String    '出力ﾌｧｲﾙﾌﾙﾊﾟｽ(lzh形式)
    lngTargetFoodInfoCnt    As Long      '対象商品情報件数
    blnFlgSuccess           As Boolean   '処理成功ﾌﾗｸﾞ
    strErrMsg               As String    '処理エラーメッセージ
    strWkSessionId          As String    'ワーク作成用セッションID
    strWkCreateDate         As String    'ワーク作成用作成日時
    strSearchedWkCreateDate As String    'ワーク作成用作成日時(検索条件適用済み)
    blnAddHeaderLine        As Boolean   'ヘッダ行を出力するかどうか
    lngKigyoCD              As Long      'パターン企業コード  Rev 10.7.23
    strAllerOutputKbn        As String    'ｱﾚﾙｷﾞｰ情報出力ﾊﾟﾀｰﾝ区分
    strAllerWord_Include     As String    'ｱﾚﾙｷﾞｰ情報出力文言_含む
    strAllerWord_NotInclude  As String    'ｱﾚﾙｷﾞｰ情報出力文言_含まない
    strAllerWord_NotEntered  As String    'ｱﾚﾙｷﾞｰ情報出力文言_未入力
    strAllerWord_RegistLater As String    'ｱﾚﾙｷﾞｰ情報出力文言_後日登録
End Type

'マスタ項目別情報
Public Type TYPE_MASTER_ITEM_INFO
    strTableName         As String  'テーブル名
    strItemName          As String  '列名
    intTypeKbn           As Integer '型区分(0:数値 1:文字)
    blnDoubleQuart       As Boolean 'ダブルクォート出力フラグ(CSV出力時にﾀﾞﾌﾞﾙｸｫｰﾄで括るかどうか)
    blnDateType          As Boolean '日付データフラグ(CSV出力時に"/"を除去するかどうか)
    intMaxLength         As String  '最大桁数
    blnSecret            As Boolean '非公開ﾌﾗｸﾞ(商品情報条件設定の非公開項目)
    blnPublicItemQuality As Boolean '品質公開項目ﾌﾗｸﾞ(ﾏｽﾀ項目名管理の品質公開項目)
    blnPublicItemValue   As Boolean '価格公開項目ﾌﾗｸﾞ(ﾏｽﾀ項目名管理の価格公開項目)
    blnPBNBfg            As Boolean 'PB/NBフラグ
    intPBNBcd            As Integer 'PBNB判定
End Type

'出力ﾌｧｲﾙ情報
Public Type TYPE_OUTPUT_FILE_INFO
    strFileName         As String     'ファイル名
    intFileType         As Integer    'ファイル形式
    strOutputMstKbnCsv  As String     '出力対象ﾏｽﾀ区分のCSV
    intItemCnt          As Integer    '出力項目数
    arrItem()           As TYPE_MASTER_ITEM_INFO  '出力項目情報
    arrInfoData()       As String     '出力商品情報一覧
    blnDataExist        As Boolean    '出力データ存在フラグ
End Type


