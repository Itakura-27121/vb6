Attribute VB_Name = "modGlobal"
Option Explicit

Public Enum eARASPSampleError
    ERR_UNKNOWN = 1000
    ERR_INVALID_REPORT_SPECIFIED = 1001
    ERR_REPORTSPECIFIC = 1002
    ERR_WINAPICALLFAILED = 1003
End Enum

Public g_bEnhancedLogging       As Boolean

'共通引継ぎパラメータ
Public g_sSQL                   As String       'SQL文字列
Public g_sRptPath               As String       'レポート保存パス
Public g_strDatePtn             As String       '日付表示パターン
Public g_strTimePtn             As String       '時刻表示パターン
Public g_strPagePtn             As String       'ページ番号表示パターン
Public g_sSessionId             As String       'SESSIONID
Public g_sRecordTime            As String       '作成日時
Public g_sKigyoCd               As String       '企業CD
Public g_sKigyoNM               As String       '企業名
Public g_sBiko                  As String       '備考(etc)

Public g_sConnectString         As String       '接続文字列
Public g_sCommandTime           As String       'タイムアウトになる時間

'AP単位引継ぎパラメータ
Public g_sSiteibi               As String       '指定日文字列

'レポートオブジェクト
Public rpt                      As Object
Public wk_NoData                As Boolean

Public strMonNm(1 To 12)        As String       '月名称(1～12)

Public Const conTitleHeight     As Long = 570   '明細タイトルの高さ
Public Const conTitleWidth      As Long = 14800 '明細タイトルの長さ
Public Const conDetailHeight    As Long = 250   '明細の高さ
Public Const conDetailSpace     As Long = 1230  '明細の幅
Public Const conDetailTop       As Long = 300   '明細のTOP

Public Enum eSetRpt
    rptNormal = 0                               '正常
    rptNothing = 1                              '指定レポート無し
    rptFatal = 99                               '異常
End Enum

'☆☆☆☆☆☆　　発注管理　　☆☆☆☆☆☆　　発注管理　　☆☆☆☆☆☆　　発注管理　　☆☆☆☆☆☆
Public gmr270_sKigyoNm          As String
Public gmr270_sTenpoNm          As String
Public gmr270_sJyokenKbn        As String
Public gmr270_sBiko             As String

Public gmr270_sCodePrn          As String       'コード出力区分 → 追加

Public ghr060_sSiteibi          As String       '指定日
Public ghr060_sDay              As Long         '日付指定
Public ghr060_sKubun            As Long         '出力区分
Public ghr060_sSysDate          As String       'ｼｽﾃﾑ日付

'☆☆☆☆☆☆　　受注管理　　☆☆☆☆☆☆　　受注管理　　☆☆☆☆☆☆　　受注管理　　☆☆☆☆☆☆
Public gjr030_sKigyoCD          As Long         '企業ｺｰﾄﾞ
Public gjr030_sKigyoName        As String       '企業名称
Public gjr030_sSysDate          As String       'ｼｽﾃﾑ日付
Public gjr030_sHattyubi         As String       '発注日
Public gjr030_sChgPage          As Integer      '改ページﾌﾗｸﾞ

Public gjr080_sSysDate          As String       'ｼｽﾃﾑ日付
Public gjr080_sEigyosyoCD       As Long         '営業所ｺｰﾄﾞ
Public gjr080_sEigyosyoName     As String       '営業所名称

Public gjr110_sTaisyobi         As String       '対象年月日
Public gjr110_sHyouji           As Integer      '表示条件

Public gur050_sYMD              As String       '対象年月日
Public gur050_sKigyoNM          As String       '企業名称
Public gur050_sDispKbn          As Integer      '表示条件
Public gur050_sOutKbn           As Integer      '出力条件
Public gur050_sZandaka          As Integer      '残高表示条件
Public gur050_sDispMoneyKbn     As Integer      '金額表示区分

'☆☆☆☆☆☆　　買掛管理　　☆☆☆☆☆☆　　買掛管理　　☆☆☆☆☆☆　　買掛管理　　☆☆☆☆☆☆
Public gkr020_sSysDate          As String       'ｼｽﾃﾑ日付
Public gkr020_sSiharaiDate      As String       '支払予定日
Public gkr020_sKigyoName        As String       '企業名称

Public gkr030_sKigyoNM          As String       '企業名称
Public gkr030_sTaisyobi         As String       '対象日
Public gkr030_sSysDate          As String       'SYSDATE

Public gkr040_sKigyoNm          As String
Public gkr040_sYMD              As String

Public gkr160_sYMD              As String

Public gkr200_sKigyoNM          As String       '企業名称
Public gkr200_sTaisyobi         As String       '対象日
Public gkr200_sSysDate          As String       'SYSDATE

'☆☆☆☆☆☆　　仕入管理　　☆☆☆☆☆☆　　仕入管理　　☆☆☆☆☆☆　　仕入管理　　☆☆☆☆☆☆
Public gsr070_sNengappi         As String
Public gsr070_sShuturyokuTani   As String
Public gsr070_sTenpoKbn         As String
Public gsr070_sKamokuKbn        As String

Public gsr080_sKeyTani          As String       '出力単位
Public gsr080_sFlg              As String       '引継フラグ
Public gsr080_sKikan            As String       '期間

Public gsr090_sKikan            As String       '対象期間
Public gsr090_sKeyTani          As String       'キー単位
Public gsr090_sFlg              As String       '店舗／本部フラグ

Public gsr100_sKikanFrom        As String       '対象期間From
Public gsr100_sKikanTo          As String       '対象期間To
Public gsr100_sSyuFlg           As String       '本部／店舗区分
Public gsr100_sSyuTani          As String

Public gsr110_sKikanFrom        As String
Public gsr110_sKikanTo          As String
Public gsr110_sSyukeiFlg        As String

Public gsr160_sKikan            As String       '対象期間
Public gsr160_sTani             As String       '出力単位

'☆☆☆☆☆☆　　在庫管理　　☆☆☆☆☆☆　　在庫管理　　☆☆☆☆☆☆　　在庫管理　　☆☆☆☆☆☆
Public ggr120_sJyoken           As Integer      '検索条件(売上出庫・入力出庫・全出庫)
Public ggr120_sTenpoBumon       As Integer      '検索条件(店舗別・部門別)
Public ggr120_sTaisyoYMD        As String       '対象期間(FROM・TO)

Public ggr140_1_sJyoken         As Long         '検索条件(店舗別・部門別)
Public ggr140_1_sKigyoCD        As Long         '企業ｺｰﾄﾞ
Public ggr140_1_sKigyoNM        As String       '企業名称
Public ggr140_1_sNengetu        As String       '対象年月

Public ggr140_2_sJyoken         As Long         '検索条件(店舗別・部門別)
Public ggr140_2_sKigyoCD        As Long         '企業ｺｰﾄﾞ
Public ggr140_2_sKigyoNM        As String       '企業名称
Public ggr140_2_sNengetu        As String       '対象年月
Public ggr140_2_sTenpoCD        As String       '店舗ｺｰﾄﾞ
Public ggr140_2_sTenpoNM        As String       '店舗名称
Public ggr140_2_sBumonCD        As String       '部門ｺｰﾄﾞ
Public ggr140_2_sBumonNM        As String       '部門名称
Public ggr140_2_sSyokuzaiCD     As String       '食材ｺｰﾄﾞ
Public ggr140_2_sSyokuzaiNM     As String       '食材名称
Public ggr140_2_sZenzan_Su      As Currency     '前月残数量
Public ggr140_2_sZenzan_Kin     As Currency     '前月残金額
Public ggr140_2_sTouzan_Kin     As Currency     '当月残金額

Public ggr170_sKensakuJyouken   As Long         '検索条件
Public ggr170_sNengetu          As String       '対象年月

Public ggr180_sKensakuJyouken   As Long         '検索条件
Public ggr180_sNengetu          As String       '対象年月
Public ggr180_sSQL_GK           As String       '総合計SQL

Public ggr190_sKensakuJyouken   As Long         '検索条件
Public ggr190_sRZaikoKbn        As Long         '理論在庫表示区分

Public ggr210_sTanaoroshibi     As String       '棚卸日

Public ggr220_sTanaoroshibi     As String       '棚卸日

Public ggr240_sJyoken           As String       '検索条件
Public ggr240_sTanni            As String       '出力単位
Public ggr240_sTaisyoYMD        As String       '対象日
Public ggr240_sZenTanaYMD       As String       '前回棚卸日
Public ggr240_sKonTanaYMD       As String       '今回棚卸日

'☆☆☆☆☆☆　　売掛管理　　☆☆☆☆☆☆　　売掛管理　　☆☆☆☆☆☆　　売掛管理　　☆☆☆☆☆☆
Public gcr040_sKigyoCD          As Long         '企業ｺｰﾄﾞ
Public gcr040_sKigyoNM          As String       '企業名称
Public gcr040_sTaisyobi         As String       '対象日データ

Public gcf020_sKigyoNM          As String       '企業名称
Public gcf020_sKigyoYubin       As String       '企業郵便番号
Public gcf020_sKigyoAddress1    As String       '企業住所1
Public gcf020_sKigyoAddress2    As String       '企業住所2
Public gcf020_sKigyoTel         As String       '企業電話番号

Public gcr050_sKigyoNM          As String       '企業名称
Public gcr050_sTaisyobi         As String       '対象日

Public gcr060_sKigyoNM          As String       '企業名称
Public gcr060_sTaisyobi         As String       '対象日

'☆☆☆☆☆☆　　勤怠管理　　☆☆☆☆☆☆　　勤怠管理　　☆☆☆☆☆☆　　勤怠管理　　☆☆☆☆☆☆
Public gbr020_sKigyoCd          As Long         '企業CD
Public gbr020_sSyainCd          As Long         '社員CD
Public gbr020_sNengetufrom      As String       '年月から
Public gbr020_sNengetuto        As String       '年月まで
Public gbr020_sNengetufromPA    As String       '年月から
Public gbr020_sNengetutoPA      As String       '年月まで
Public gbr020_sTenpoCd          As Long         '店舗CD
Public gbr020_sNengetu          As String       '月度
Public gbr020_sHasu             As Integer      '端数処理
Public gbr020_sShokujiTanka     As Long         '食事単価

Public gbr030_sKigyoCd          As Long         '企業CD
Public gbr030_sSyainCd          As Long         '社員CD
Public gbr030_sNengetu          As String       '年月
Public gbr030_sTenpoCd          As Long         '店舗CD
Public gbr030_sHasu             As Integer      '端数処理
Public gbr030_1_sFlg            As Integer
Public gbr030_2_sFlg            As Integer
Public gbr030_1_sOuen           As Double
Public gbr030_1_sJinken         As Double
Public gbr030_1_sOenShokujiKingaku  As Long
Public gbr030_2_sOuen           As Double
Public gbr030_2_sJinken         As Double
Public gbr030_sFlg              As Integer
Public gbr030_sNengetuDo        As String       '月度
Public gbr030_sNengetuDoPA      As String       '月度PA
Public gbr030_sJugyoinKBN       As Integer      '社員区分
Public gbr030_sTankaKaishi      As String       '単価開始時間文字列
Public gbr030_sShokujiTanka     As Long         '食事単価
Public agintTimeTable(95, 5)    As Integer      'ﾀｲﾑﾃｰﾌﾞﾙ

Public gbr040_sKigyoCd          As Long         '企業CD
Public gbr040_sKigyoNm          As String       '企業名
Public gbr040_sNengetu          As String       '年月
Public gbr040_sHasu             As Integer      '端数処理

Public gbr100_sKigyoCd          As Long         '企業CD
Public gbr100_sKigyoNm          As String       '企業名
Public gbr100_sNengetu          As String       '年月
Public gbr100_sStaDay           As String       '出力開始年月
Public gbr100_sEndDay           As String       '出力終了年月

Public gbr100_sBreak            As String       '店舗ブレーク切替フラグ
Public gbr100_sJyugyoin         As String       '従業員区分

'☆☆☆☆☆☆　　シフト管理　　☆☆☆☆☆☆　　シフト管理　　☆☆☆☆☆☆　　シフト管理　　☆☆☆☆☆☆
Public ger070_sKigyoCD          As Long         '企業ｺｰﾄﾞ
Public ger070_sKigyoNM          As String       '企業名称
Public ger070_sNengetu          As String       '対象日
Public ger070_sStartTime        As Integer      '企業開始時間
Public ger070_sHasuFlg          As Integer      '金額計算端数

Public ger080_sKigyoCD          As Long         '企業ｺｰﾄﾞ
Public ger080_sKigyoNM          As String       '企業名称
Public ger080_sNengetu          As String       '対象日
Public ger080_sStartTime        As Integer      '企業開始時間
Public ger080_sHasuFlg          As Integer      '金額計算端数

Public ger090_sKigyoCD          As Long         '企業ｺｰﾄﾞ
Public ger090_sKigyoNM          As String       '企業名称
Public ger090_sNengetu          As String       '対象日
Public ger090_sHasuFlg          As Integer      '金額計算端数

Public ger100_sKigyoCD          As Long         '企業ｺｰﾄﾞ
Public ger100_sKigyoNM          As String       '企業名称
Public ger100_sNengetu          As String       '対象日
Public ger100_sStartTime        As Integer      '企業開始時間
Public ger100_sSai              As Integer      '差異 0:なし 1: あり

'☆☆☆☆☆☆　　損益管理　　☆☆☆☆☆☆　　損益管理　　☆☆☆☆☆☆　　損益管理　　☆☆☆☆☆☆
Public gfr020_sTaisyobi         As String       '対象日データ
Public gfr020_sKigyoCD          As Long         '企業ｺｰﾄﾞ
Public gfr020_sKigyoNM          As String       '企業名称
Public gfr020_sTenpoCd          As Currency     '店舗CD
Public gfr020_sFrom             As String       'From日付
Public gfr020_sTO               As String       'To日付
Public gfr020_sSYS              As String       'SYS日付
Public gfr020_sKubun            As Integer      '本・支店区分

Public gfr030_sTaisyobi         As String       '対象日データ
Public gfr030_sKigyoCD          As Long         '企業ｺｰﾄﾞ
Public gfr030_sKigyoNM          As String       '企業名称
Public gfr030_sFrom             As String       'From日付
Public gfr030_sTO               As String       'To日付
Public gfr030_sKubun            As Integer      '本・支店区分
Public gfr030_sBetu             As Integer      '検索条件

Public gfr050_sKigyoCD          As Long         '企業ｺｰﾄﾞ
Public gfr050_sKigyoNM          As String       '企業名称
Public gfr050_sFrom             As String       '対象日From
Public gfr050_sTO               As String       '対象日To

Public gfr060_sNengetu          As String       '対象年月

Public gfr070_sNengetu          As String       '対象年月

Public gfr080_sTaisyobi         As String       '対象日データ
Public gfr080_sKigyoCD          As Long         '企業ｺｰﾄﾞ
Public gfr080_sKigyoNM          As String       '企業名称
Public gfr080_sBetu             As Integer      '検索条件

Public gfr090_sKigyoCD          As Long         '企業ｺｰﾄﾞ
Public gfr090_sKigyoNM          As String       '企業名称
Public gfr090_sTaisyouNendo     As Long         '対象年度

Public gfr100_sTaisyobi         As String       '対象日データ
Public gfr100_sKigyoCD          As Long         '企業ｺｰﾄﾞ
Public gfr100_sKigyoNM          As String       '企業名称
Public gfr100_sBetu             As Integer      '検索条件

'☆☆☆☆☆☆　　売上管理　　☆☆☆☆☆☆　　売上管理　　☆☆☆☆☆☆　　売上管理　　☆☆☆☆☆☆
Public gar010_sKigyoCD          As String       '企業CD
Public gar010_sKigyoNM          As String       '企業名称
Public gar010_sTenpoData        As String       '選択店舗ﾃﾞｰﾀ
Public gar010_sTenpoCnt         As String       '選択店舗件数
Public gar010_sTaisyobi         As String       '対象期間ﾍｯﾀﾞ
Public gar010_sUriageF          As String       '対象日付FROM
Public gar010_sUriageT          As String       '対象日付TO
Public gar010_sRuikeiF          As String       '累計日付FROM
Public gar010_sRuikeiT          As String       '累計日付TO
Public gar010_sJyoken           As String       '検索条件
Public gar010_sRuikeiFlg        As String       '累計ﾌﾗｸﾞ
Public gar010_sGokeiFlg         As String       '総合計ﾌﾗｸﾞ
  
Public gar020_sDate             As String       '売上日ﾍｯﾀﾞ格納用
Public gar020_sKigyoCD          As String       '企業ｺｰﾄﾞ格納用
Public gar020_sKigyoNM          As String       '企業名称格納用
Public gar020_sShitei           As String       '対象指定格納用
Public gar020_sRuikeiFlg        As String       '累計ﾌﾗｸﾞ

Public gar030_sTaisyobi         As String       '売上日ﾍｯﾀﾞ格納用
Public gar030_sKigyoCD          As String       '企業ｺｰﾄﾞ格納用
Public gar030_sKigyoNM          As String       '企業名称格納用
Public gar030_sShitei           As String       '対象指定格納用
Public gar030_sSort             As String       'ｿｰﾄ順格納用
Public gar030_sTJun             As String       '時間順
Public gar030_sFlg              As Integer      '
Public gar030_sInterval         As Long         '日付間隔   2001/11/14 miyagi
Public gar030_sSumInterval      As Long         '日付間隔合計   2001/11/14 miyagi

Public gar040_sTaisyobi         As String       '対象日データ
Public gar040_sKigyoCD          As Long         '企業ｺｰﾄﾞ
Public gar040_sKigyoNM          As String       '企業名称
Public gar040_sSort             As Integer      'ｿｰﾄ順
Public gar040_sTenpoCd          As Currency     '店舗CD
Public gar040_sTenpoNm          As String
Public gar040_sGoukin           As String       '合計金額
Public gar040_sGoukinS          As Currency
Public gar040_sGenka            As String       '原価金額
Public gar040_sGenkaS           As Currency
Public gar040_sSuryo            As String       '数量
Public gar040_sSuryoS           As Currency
Public gar040_sFlg              As Integer      '?
Public gar040_sTenkiFlg         As String       '天気表示ﾌﾗｸﾞ 2001/11/09 Add

Public gar050_sDate             As String       '売上日ﾍｯﾀﾞ格納用
Public gar050_sKigyoCD          As String       '企業ｺｰﾄﾞ格納用
Public gar050_sKigyoNM          As String       '企業名称格納用
Public gar050_sShitei           As String       '対象指定格納用
Public gar050_sSort             As String       'ｿｰﾄ順格納用
Public gar050_sYoubi            As String       '曜日名格納用
Public gar050_sZenDispKbn       As Integer      '前年表示区分
Public gar050_sKizonKbn         As Integer      '前年比較計算区分

Public gar150_sTaisyobi         As String       '対象日データ
Public gar150_sKigyoCD          As Long         '企業ｺｰﾄﾞ
Public gar150_sKigyoNM          As String       '企業名称
Public gar150_sGoukumi          As String       '合計組数
Public gar150_sSort             As Integer      'ｿｰﾄ順
Public gar150_sTenpoCd          As Currency     '店舗CD
Public gar150_sSQL_GK           As String
Public gar150_sGouKumiS         As Currency     '合計組数の合計

Public gar160_sTaisyobi         As String       '対象日データ
Public gar160_sKigyoCD          As Long         '企業ｺｰﾄﾞ
Public gar160_sKigyoNM          As String       '企業名称
Public gar160_sSort             As Integer      'ｿｰﾄ順
Public gar160_sPrevTani         As Integer      'ﾌﾟﾚﾋﾞｭｰ単位
Public gar160_sTenpoTani        As Integer      '地区別／業態別
Public gar160_sSQL_GK           As String
Public gar160_sRankA            As Integer      'ABCﾗﾝｸA
Public gar160_sRankB            As Integer      'ABCﾗﾝｸB
Public gar160_sRankValue        As String       'ﾗﾝｸ

Public gar170_sTaisyobi         As String       '対象日データ
Public gar170_sKigyoCD          As Long         '企業ｺｰﾄﾞ
Public gar170_sKigyoNM          As String       '企業名称
Public gar170_sSort             As Integer      'ｿｰﾄ順
Public gar170_sTenpoCd          As Currency     '店舗CD
Public gar170_sSQL_GK           As String
Public gar170_sRankA            As Integer      'ABCﾗﾝｸA
Public gar170_sRankB            As Integer      'ABCﾗﾝｸB
Public gar170_sRankValue        As String       'ﾗﾝｸ

Public gar180_sTaisyobi         As String       '対象日データ
Public gar180_sKigyoCD          As Long         '企業ｺｰﾄﾞ
Public gar180_sKigyoNM          As String       '企業名称
Public gar180_sSort             As Integer      'ｿｰﾄ順
Public gar180_sRuikei           As Integer      '日計／累計
Public gar180_sSQL_GK           As String
Public gar180_sKbn              As Integer
Public gar180_sGkKbn            As Integer

Public gar190_sTaisyobi         As String       '対象日データ
Public gar190_sKigyoCD          As Long         '企業ｺｰﾄﾞ
Public gar190_sKigyoNM          As String       '企業名称
Public gar190_sSort             As Integer      'ｿｰﾄ順
Public gar190_sSQL_GK           As String

Public gar200_sTaisyobi         As String       '対象日データ
Public gar200_sKigyoCD          As Long         '企業ｺｰﾄﾞ
Public gar200_sKigyoNM          As String       '企業名称
Public gar200_sSort             As Integer      'ｿｰﾄ順
Public gar200_sSQL_GK           As String

Public gar210_sTaisyobi         As String       '対象日データ

Public gar220_sKigyoCD          As Long         '企業ｺｰﾄﾞ
Public gar220_sKigyoNM          As String       '企業名称
Public gar220_sDateF            As String       '開始年月日
Public gar220_sDateT            As String       '終了年月日
Public gar220_sTaisyoYM         As String       '対象年月度
Public gar220_sSQL_Goke         As String       '合計用ＳＱＬ

Public gar230_sTaisyobi         As String       '対象日データ
Public gar230_sKigyoCD          As Long         '企業ｺｰﾄﾞ
Public gar230_sKigyoNM          As String       '企業名称
Public gar230_sSort             As Integer      'ｿｰﾄ順
Public gar230_sZennen           As String       '前年日付from-to

Public gar240_sTaisyobi         As String       '対象日データ
Public gar240_sKigyoCD          As Long         '企業ｺｰﾄﾞ
Public gar240_sKigyoNM          As String       '企業名称
Public gar240_sSQL_GK           As String
Public gar240_sOuenSyain        As Currency     '社員応援時間
Public gar240_sOuenPA           As Currency     'PA応援時間

Public gar310_sTaisyobi         As String       '対象日データ
Public gar310_sKigyoCD          As Long         '企業ｺｰﾄﾞ
Public gar310_sKigyoNM          As String       '企業名称
Public gar310_sDateF            As String       '対象日From
Public gar310_sDateT            As String       '対象日To
Public gar310_sSQL_GK           As String

Public gar380_sTaisyobi         As String       '対象日データ
Public gar380_sKigyoCD          As Long         '企業ｺｰﾄﾞ
Public gar380_sKigyoNM          As String       '企業名称
Public gar380_sSort             As Integer      'ｿｰﾄ順
Public gar380_sPrevTani         As Integer      'ﾌﾟﾚﾋﾞｭｰ単位
Public gar380_sTenpoTani        As Integer      '地区別／業態別
Public gar380_sSQL_GK           As String
Public gar380_sRankA            As Integer      'ABCﾗﾝｸA
Public gar380_sRankB            As Integer      'ABCﾗﾝｸB
Public gar380_sRankValue        As String       'ﾗﾝｸ

Public gar420_sTaisyobi         As String       '対象日データ
Public gar420_sKigyoCD          As Long         '企業ｺｰﾄﾞ
Public gar420_sKigyoNM          As String       '企業名称
Public gar420_sKbn              As String       '分析区分

'☆☆☆☆☆☆　　顧客管理　　☆☆☆☆☆☆　　顧客管理　　☆☆☆☆☆☆　　顧客管理　　☆☆☆☆☆☆
Public gir110_sKigyoCD          As Long         '企業ｺｰﾄﾞ
Public gir110_sKigyoNM          As String       '企業名称
Public gir110_sNengetu          As String       '対象日

Public gir120_sKigyoCD          As Long         '企業ｺｰﾄﾞ
Public gir120_sKigyoNM          As String       '企業名称
Public gir120_sNengetu          As String       '対象日

Public gir130_sKigyoCD          As Long         '企業ｺｰﾄﾞ
Public gir130_sKigyoNM          As String       '企業名称
Public gir130_sNengetu          As String       '対象日

Public gir140_sKigyoCD          As Long         '企業ｺｰﾄﾞ
Public gir140_sKigyoNM          As String       '企業名称
Public gir140_sNengetu          As String       '対象日

Public gir150_sKigyoCD          As Long         '企業ｺｰﾄﾞ
Public gir150_sKigyoNM          As String       '企業名称
Public gir150_sNengetu          As String       '対象日

Public gir160_sKigyoCD          As Long         '企業ｺｰﾄﾞ
Public gir160_sKigyoNM          As String       '企業名称
Public gir160_sNengetu          As String       '対象日

Public gir170_sKigyoCD          As Long         '企業ｺｰﾄﾞ
Public gir170_sKigyoNM          As String       '企業名称
Public gir170_sNengetu          As String       '対象日

Public gir250_sKigyoCD          As Long         '企業ｺｰﾄﾞ
Public gir250_sKigyoNM          As String       '企業名称
Public gir250_sSort             As Integer      'ソート対象項目
Public gir250_sStep             As Integer      '昇順or降順

Public gir260_sMaxCnt           As Long         '対象レコード件数
Public gir260_sPrint            As Integer      'プリント開始位置

Public Sub OutputError(errorNumber As eARASPSampleError, Optional ExtraInfo As String)

    If Not IsMissing(ExtraInfo) Then
        ExtraInfo = vbCrLf + "  [ExtendedInfo: " + ExtraInfo + "]"
    Else
        ExtraInfo = "追加情報はありません。"
    End If
    
    Select Case errorNumber
    Case ERR_UNKNOWN
        App.LogEvent " ｴﾗｰNO. : " + CStr(errorNumber + vbObjectError) + _
                     " ReportServer : 認識できないｴﾗｰが発生しました。" + ExtraInfo, vbLogEventTypeError
        '以下のステートメントを実行すると、サーバーのコンソールにダイアログを表示します。
        'Err.Raise errorNumber + vbObjectError, "ReportServer", "An Unknown Error occured." + ExtraInfo
    Case ERR_INVALID_REPORT_SPECIFIED
        App.LogEvent " ｴﾗｰNO. : " + CStr(errorNumber + vbObjectError) + _
                     " 無効なﾚﾎﾟｰﾄです。", ExtraInfo
        '以下のステートメントを実行すると、サーバーのコンソールにダイアログを表示します。
        'Err.Raise errorNumber + vbObjectError, "無効なﾚﾎﾟｰﾄです。", ExtraInfo
    Case ERR_REPORTSPECIFIC
        App.LogEvent " ｴﾗｰNO. : " + CStr(errorNumber + vbObjectError) + _
                     " ﾒｿｯﾄﾞの実行に失敗しました。ﾚﾎﾟｰﾄ実行中のｴﾗｰです。" + ExtraInfo, vbLogEventTypeError
        '以下のステートメントを実行すると、サーバーのコンソールにダイアログを表示します。
        'Err.Raise errorNumber + vbObjectError, "", "ﾒｿｯﾄﾞの実行に失敗しました。ﾚﾎﾟｰﾄ実行中のｴﾗｰです。" + ExtraInfo
    Case ERR_WINAPICALLFAILED
        App.LogEvent " ｴﾗｰNO. : " + CStr(errorNumber + vbObjectError) + _
                     " Windows API 関数の実行に失敗しました。" + ExtraInfo, vbLogEventTypeError
        '以下のステートメントを実行すると、サーバーのコンソールにダイアログを表示します。
        'Err.Raise errorNumber + vbObjectError, "<Unknown>", "Windows API 関数の実行に失敗しました。" + ExtraInfo
    End Select

End Sub

Public Function OutputProgressInfo(sInformation As String) As String

    If g_bEnhancedLogging = True Then
        App.LogEvent sInformation, vbLogEventTypeInformation
    End If
    OutputProgressInfo = sInformation

End Function

Public Function GetRandomFileName(sDirTarget As String, sPrefix As String, sExtention As String) As String

    Dim sFName As String
    Dim iRnd As Long
    Dim iUpperBound As Long, iLowerbound As Long
    
    '指定のディレクトリに指定の拡張子で、テンポラリファイル名を作成します。
    Do
        Randomize
        iUpperBound = 99
        iLowerbound = 0
        iRnd = Int((iUpperBound - iLowerbound + 1) * Rnd + iLowerbound)
        
        sFName = CStr(iRnd) + CStr(DatePart("d", Now())) + CStr(DatePart("h", Now())) + CStr(DatePart("n", Now()))
        
        sFName = sPrefix + sFName + "." + sExtention
        
    Loop Until (Dir(sDirTarget + "\" + sFName) = "")
        
    GetRandomFileName = sDirTarget + sFName

End Function

Public Function fncGetDate() As String

    Dim strDate As String
    
    Select Case g_strDatePtn
    Case "0"
        strDate = ""
    Case "1"
        strDate = Format(Date, "yyyy/mm/dd")
    Case "2"
        strDate = Format(Date, "yy/mm/dd")
    Case "4"
        strDate = Format(Date, "yy年mm月dd日")
    Case Else
        strDate = Format(Date, "yyyy年mm月dd日")
    End Select
    
    Select Case g_strTimePtn
    Case "0"
        fncGetDate = strDate
    Case "2"
        fncGetDate = strDate & " " & Format(Time, "AM/PM hh:mm")
    Case Else
        fncGetDate = strDate & " " & Format(Time, "hh:mm")
    End Select

End Function

Public Sub subConnectDB(rpt As Object)

    rpt.Adoconn.DataSourceName = ""
    rpt.Adoconn.Provider = ""
    rpt.Adoconn.UserID = ""
    rpt.Adoconn.Password = ""
    
    rpt.Adoconn.ConnectionString = g_sConnectString

End Sub

Public Sub subSetPage(rpt As ActiveReport)

    Dim ctlPage         As Object
    Dim ctlTotalPage    As Object
    Dim lblSplit        As Object
    
    Select Case g_strPagePtn
    Case "0"
    
    Case "1"
        'ページ№
        Set ctlPage = rpt.Sections("PageFooter").Controls.Add("DDActiveReports.Field")
        
        With ctlPage
            .Name = "lblPage"
            .SummaryRunning = ddSRAll
            .SummaryType = ddSMPageCount
            .Alignment = ddTXCenter
            .Left = rpt.PrintWidth / 2 - .Width / 2
            .Top = rpt.Sections("PageFooter").Height - 360
        End With
    Case Else
        'ページ№
        Set ctlPage = rpt.Sections("PageFooter").Controls.Add("DDActiveReports.Field")
        
        With ctlPage
            .Name = "lblPage"
            .SummaryRunning = ddSRAll
            .SummaryType = ddSMPageCount
            .Alignment = ddTXRight
            .Left = rpt.PrintWidth / 2 - .Width - 120
            .Top = rpt.Sections("PageFooter").Height - 360
        End With
        
        '"/"
        Set lblSplit = rpt.Sections("PageFooter").Controls.Add("DDActiveReports.Label")
        
        With lblSplit
            .Name = "lblSplit"
            .Caption = "/"
            .Width = 240
            .Left = rpt.PrintWidth / 2 - 120
            .Top = rpt.Sections("PageFooter").Height - 360
        End With
        
        '総ページ
        Set ctlTotalPage = rpt.Sections("PageFooter").Controls.Add("DDActiveReports.Field")
        
        With ctlTotalPage
            .Name = "txtTotalPage"
            .SummaryType = ddSMPageCount
            .Alignment = ddTXLeft
            .Left = rpt.PrintWidth / 2 + 120
            .Top = rpt.Sections("PageFooter").Height - 360
        End With
    End Select
    
End Sub
