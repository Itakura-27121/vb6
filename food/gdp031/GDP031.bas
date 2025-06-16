Attribute VB_Name = "GDP031"
Option Explicit
Option Base 0
'************************************************************************
'*  モジュール名  : 請求締め処理指示
'*  機能概要      : 請求締め処理を実行する
'*  備考          : ★★★ メモ ★★★
'*                : ・請求計算実行処理「afExecSeikyu()」内で、
'*                :   "INSERT INTO D_仕入伝票MF"
'*                :   "INSERT INTO D_仕入伝票HF"
'*                : ・履歴明細データ作成処理「afCreateRirekiMeisai()」内で、
'*                :   "INSERT INTO D_請求書履歴明細"
'*                : ・履歴データ作成処理「afCreateRireki()」内で、
'*                :   "INSERT INTO D_請求書履歴" or
'*                :   "UPDATE D_請求書履歴"
'*  更新履歴      : Rev 4.12.23  新規作成(ベースASV080)  by toho大森
'*                : Rev 5.2.2    下限金額設定計算不具合対応  by toho大森
'*                : Rev 5.2.3    小数の料率での請求額計算・請求額丸め不具合対応  by toho大森
'*                : Rev 5.2.8    Rev 5.2.3に対するVBのバグ対応(Round2採用)・下限丸め調整明細表示対応  by toho大森
'*                : Rev 5.2.25   伝票合計金額計上不具合を修正  by toho大森
'*                : Rev 5.3.2    トランザクション処理の見直し  by toho大森
'*                : Rev 5.5.17   個別請求の場合、複数計上される不具合を修正  by toho大森
'*                : Rev 5.10.25  請求マスタの備考欄を請求履歴へ引用  by toho大森
'*                :              請求マスタの支払日による企業毎の支払日計算対応  by toho大森
'*                :              請求下限額対応  by toho大森
'*                :              請求マスタの備考を履歴にコピー  by toho大森
'*                :              前回請求額その他項目追加対応  by toho大森
'*                :              企業店舗[仕入先営業所]個別請求管理対応  by toho大森
'*                :              上位企業管理対応  by toho大森
'*                :              請求期間選択追加対応  by toho大森
'*                :              システム明細項目追加対応  by toho大森
'*                : Rev 5.12.7   課金税差額追加対応  by toho大森
'*                : Rev 5.12.9   単価料率追加対応  by toho大森
'*                : Rev 6.1.6    差額計算不具合対応  by toho大森
'*                : Rev 6.1.29   上位設定の営業所(店舗)対応
'*                :              請求先指定対応（営業所集約、企業集約等）
'*                :              一番大きなﾙｰﾌﾟ部を企業単位から、請求書発行単位に変更(大幅改版) By 山村
'*                : Rev 6.6.5    前回再計算時の値引額計算部バグ修正 by 山村
'*                : Rev 6.9.5    個別設定の上位設定がある場合に元々の上位に加味されないように修正 by 山村
'*                : Rev 7.5.24   内税、非課税取引している伝票に関して仕入通過額から内税分を引くように変更
'*                :              個別の請求予定日対応         by 山村
'*                : Rev 8.11.10  入金予定日に土日祝日を考慮  by 大庭
'*                : Rev 9.5.8    請求先にメーカーを追加
'*                :              商品数による課金区分を追加
'*                :              課金区分の複数指定対応
'*                :              取引先請求時、下位企業毎の前月再計算フラグ処理を追加
'*                :              バッチ起動対応
'*                :              システム別の上限・下限金額を追加 by 鈴木
'*                : Rev 9.11.27  仕入先請求に食の安心情報利用基本料金を追加
'*                :              メーカー請求の仕入先への集約を追加
'*                :              出力ログの変更 by 鈴木
'*                : Rev 10.7.1   2重起動チェックを廃止
'*                : Rev 10.10.10 店舗明細出力、食の安心の値引き削除、前月通過額の差額表示、ｼｽﾃﾑの単価表示、個別明細の追加（請求履歴明細
'*                : Rev 10.12.8  D_仕入伝票のDELETE処理を移動 (afGetPassMoney → afGetSeikyuNo)
'*                : Rev 11.1.6   仕入先の個別(企業)の固定設定が有効になっていないバグ修正
'*                : Rev 11.2.2   営業所CD=0のﾃﾞｰﾀが対象外となっているﾊﾞｸﾞ修正 By 土井
'*                : Rev 11.3.3   食の安心商品数を前月再集計の対象外とする By 鈴木
'*                : Rev 11.4.21  前月の請求額が下限以下の場合でも通過額の再集計として帳票に差額を表示するように修正 By 鈴木
'*                : Rev 11.12.26 処理企業の順番によって、前月商品課金数の取得が正しく行われないバグ修正 By 鈴木
'*                : Rev 15.8.18  請求書履歴登録時にユーザマスタ情報を登録する By 森川
'*              　: Rev 16.5.19  前月課金税差額計算値のログを追加 By 田坂
'*              　: Rev 16.11.11 エラー時動作改善 By 鈴木
'*              　: Rev 17.5.30  No.17_024  請求業務改善（WEB割の自動処理）(s-664) By 西野
'*                : Rev 19.9.24  No.18_015 軽減税率対応(s-57) by 吉村
'*                : Rev 23.3.30  V2A9-573【保守対応】請求締め処理でエラーがでる(help-9123) by 松尾
'*                : Rev 23.5.15  V2A9-617 請求締処理の追加対応（s-1244） by 横尾
'*                : Rev 23.7.5   V2A9-467 アスピットからの請求書におけるレイアウト変更（s-1211） by 横尾
'*                : Rev 24.12.3  help-12884 ～請求処理＿異常終了～ by 廣瀬
'*                : Rev 25.1.20  V2A9-983 (食の安心リニューアル関連)ASPITからの請求における利用料計算機能追加 (s-1296) by 伊藤
'*                : Rev 25.4.30  V2A9-983 (食の安心リニューアル関連)ASPITからの請求における利用料計算機能追加 (s-1296) by 伊藤
'************************************************************************


'■ メインループ用変数・定数宣言(WD_請求処理の検索結果)
Private apstrMainLoopData() As String
    'ループカウンタ
    Private apMainLoopIdx       As Long
    '配列用定数
    Private Const P_CON_MAIN_KIGYO_CD     As Integer = 0  '企業CD
    Private Const P_CON_MAIN_KIGYO_KBN    As Integer = 1  '企業区分
    Private Const P_CON_MAIN_SHIME_MONTH  As Integer = 2  '締年月
    Private Const P_CON_MAIN_TENPO_CD     As Integer = 3  '店舗CD
    Private Const P_CON_MAIN_SHIME_KBN    As Integer = 4  '締区分
    '一時保持変数
    Private apMainKigyoCd       As Long         '企業CD
    Private apMainKigyoKbn      As Integer      '企業区分
    Private apMainTenpoCd       As Long         '店舗CD
    Private apMainShimeKbn      As Integer      '締区分

'■ D_請求(D_請求個別)ﾃﾞｰﾀ　請求書発行単位データ用変数・定数宣言
Private apstrDSeikyuMainMst()   As String
    Private apintMainKakinKbn   As Integer  '請求先ﾒｲﾝ課金区分
    'ﾏｽﾀ用定数
    Private Const P_CON_MST_YOTEI_M                 As Integer = 0  '請求予定月
    Private Const P_CON_MST_YOTEI_D                 As Integer = 1  '請求予定日
    Private Const P_CON_MST_KIKAN_KBN               As Integer = 2  '請求期間区分
    Private Const P_CON_MST_SEIKYU_STA_M            As Integer = 3  '請求開始月
    Private Const P_CON_MST_KEIYAKU_STA_D           As Integer = 4  '契約開始日
    Private Const P_CON_MST_KEIYAKU_END_D           As Integer = 5  '契約終了日
    Private Const P_CON_MST_KANYUKIN                As Integer = 6  '加入金
    Private Const P_CON_MST_KAKIN_NOW               As Integer = 7  '現課金区分
    Private Const P_CON_MST_LIMIT_LOW_SEIKYU_NOW    As Integer = 8  '現請求下限額
    Private Const P_CON_MST_LIMIT_LOW_ASPIT_NOW     As Integer = 9  '現下限金額
    Private Const P_CON_MST_LIMIT_HIGH_ASPIT_NOW    As Integer = 10 '現上限金額
    Private Const P_CON_MST_LIMIT_LOW_SAFETY_NOW    As Integer = 11 '現下限金額(食の安心情報)
    Private Const P_CON_MST_LIMIT_HIGH_SAFETY_NOW   As Integer = 12 '現上限金額(食の安心情報)
    Private Const P_CON_MST_NEW_RYOKIN_TAIKEI_NOW   As Integer = 13 '現新料金体系ﾌﾗｸﾞ
    Private Const P_CON_MST_JISHA_RIYORYO_NOW       As Integer = 14 '現自社管理食材数利用料
    Private Const P_CON_MST_JISHA_KAKIN_NOW         As Integer = 15 '現自社管理食材数課金単価
    Private Const P_CON_MST_JISHA_LIMIT_HIGH_NOW    As Integer = 16 '現自社管理食材数上限金額
    Private Const P_CON_MST_KANREN_RIYORYO_NOW      As Integer = 17 '現関連付け商品数利用料
    Private Const P_CON_MST_KANREN_KAKIN_NOW        As Integer = 18 '現関連付け商品数課金単価
    Private Const P_CON_MST_KANREN_LIMIT_HIGH_NOW   As Integer = 19 '現関連付け商品数上限金額
    Private Const P_CON_MST_NEWKAKIN_STA_D          As Integer = 20 '新課金開始日
    Private Const P_CON_MST_KAKIN_NEW               As Integer = 21 '新課金区分
    Private Const P_CON_MST_LIMIT_LOW_SEIKYU_NEW    As Integer = 22 '新請求下限額
    Private Const P_CON_MST_LIMIT_LOW_ASPIT_NEW     As Integer = 23 '新下限金額
    Private Const P_CON_MST_LIMIT_HIGH_ASPIT_NEW    As Integer = 24 '新上限金額
    Private Const P_CON_MST_LIMIT_LOW_SAFETY_NEW    As Integer = 25 '新下限金額(食の安心情報)
    Private Const P_CON_MST_LIMIT_HIGH_SAFETY_NEW   As Integer = 26 '新上限金額(食の安心情報)
    Private Const P_CON_MST_NEW_RYOKIN_TAIKEI_NEW   As Integer = 27 '新新料金体系ﾌﾗｸﾞ
    Private Const P_CON_MST_JISHA_RIYORYO_NEW       As Integer = 28 '新自社管理食材数利用料
    Private Const P_CON_MST_JISHA_KAKIN_NEW         As Integer = 29 '新自社管理食材数課金単価
    Private Const P_CON_MST_JISHA_LIMIT_HIGH_NEW    As Integer = 30 '新自社管理食材数上限金額
    Private Const P_CON_MST_KANREN_RIYORYO_NEW      As Integer = 31 '新関連付け商品数利用料
    Private Const P_CON_MST_KANREN_KAKIN_NEW        As Integer = 32 '新関連付け商品数課金単価
    Private Const P_CON_MST_KANREN_LIMIT_HIGH_NEW   As Integer = 33 '新関連付け商品数上限金額

'■ サブループ用変数・定数宣言(D_請求(D_請求個別 営業所・店舗)の検索結果)
Private apstrSubLoopData() As String
    'ループカウンタ
    Private aplngSubLoopIdx         As Long
    '配列用定数
    Private Const P_CON_SUB_KIGYO_CD                As Integer = 0  '企業CD
    Private Const P_CON_SUB_TENPO_CD                As Integer = 20 '店舗CD
    Private Const P_CON_SUB_TAIKIGYO_CD             As Integer = 21 '企業CD(仕入先-企業のみ発生)
    Private Const P_CON_SUB_MEISYO                  As Integer = 23 'ｻﾌﾞ名称
    Private Const P_CON_SUB_SAFETY_TANKA            As Integer = 24 '現商品数課金単価
    Private Const P_CON_SUB_SAFETY_TANKA_NEW        As Integer = 25 '新商品数課金単価
    Private Const P_CON_SUB_SAFETY_LIMIT_LOW        As Integer = 26 '現商品下限金額
    Private Const P_CON_SUB_SAFETY_LIMIT_HIGH       As Integer = 27 '現商品上限金額
    Private Const P_CON_SUB_SAFETY_LIMIT_LOW_NEW    As Integer = 28 '新商品下限金額
    Private Const P_CON_SUB_SAFETY_LIMIT_HIGH_NEW   As Integer = 29 '新商品上限金額
    Private Const P_CON_SUB_SAFETY_FIX_NOW          As Integer = 30 '現食の安心情報基本料
    Private Const P_CON_SUB_SAFETY_FIX_NEW          As Integer = 31 '新食の安心情報基本料
    Private Const P_CON_SUB_LOW_MAKER_FLG           As Integer = 32 '下位ﾒｰｶｰﾌﾗｸﾞ(仕入先請求のみ使用)

'■ 詳細ループ用変数・定数宣言(M_企業仕入先単位の検索結果)
Private apstrSyosaiLoopData()   As String
    'ループカウンタ
    Private aplngSyosaiLoopIdx  As Long
    'ｻﾌﾞﾙｰﾌﾟ用定数
    Private Const P_CON_SYOSAI_SHIRE_CD               As Integer = 0  '仕入先CD
    Private Const P_CON_SYOSAI_SHIME_DAY              As Integer = 20 '締日
    Private Const P_CON_SYOSAI_KIGYO_CD               As Integer = 21 '企業CD
    Private Const P_CON_SYOSAI_EIGYO_CD               As Integer = 22 '営業所CD
    Private Const P_CON_SYOSAI_SAFETY_TANKA           As Integer = 24 '現商品数課金単価
    Private Const P_CON_SYOSAI_SAFETY_TANKA_NEW       As Integer = 25 '新商品数課金単価
    Private Const P_CON_SYOSAI_SAFETY_LIMIT_LOW       As Integer = 26 '現商品下限金額
    Private Const P_CON_SYOSAI_SAFETY_LIMIT_HIGH      As Integer = 27 '現商品上限金額
    Private Const P_CON_SYOSAI_SAFETY_LIMIT_LOW_NEW   As Integer = 28 '新商品下限金額
    Private Const P_CON_SYOSAI_SAFETY_LIMIT_HIGH_NEW  As Integer = 29 '新商品上限金額
    Private Const P_CON_SYOSAI_SAFETY_FIX_NOW         As Integer = 30 '現商品固定金額
    Private Const P_CON_SYOSAI_SAFETY_FIX_NEW         As Integer = 31 '新商品固定金額
    Private Const P_CON_SYOSAI_FLG_ZENGETSU_CALC      As Integer = 32 '前月再集計ﾌﾗｸﾞ
    Private Const P_CON_SYOSAI_KIGYO_NM               As Integer = 33 '企業名称

'■ 履歴明細登録データ用変数・定数宣言
Private apstrSeikyuMeisai()     As String   '請求履歴明細登録用
Private apstrSeikyuEigyo()      As String   '請求履歴明細Temp営業所用
Private apstrSeikyuKigyo()      As String   '請求履歴明細Temp下位企業用
Private apstrSeikyuShiire()     As String   '請求履歴明細Temp仕入先(企業請求)用
    'ﾃﾞｰﾀ登録用定数
    Private Const P_CON_MEISAI_SEIKYU_NO          As Integer = 0  '請求書番号
    Private Const P_CON_MEISAI_LINE_NO            As Integer = 1  '行番号
    Private Const P_CON_MEISAI_KIKAN_FROM         As Integer = 2  '請求期間自
    Private Const P_CON_MEISAI_KIKAN_TO           As Integer = 3  '請求期間至
    Private Const P_CON_MEISAI_JIKIGYO_CD         As Integer = 4  '自企業CD
    Private Const P_CON_MEISAI_KIGYO_CD           As Integer = 5  '企業CD
    Private Const P_CON_MEISAI_TENPO_CD           As Integer = 6  '店舗CD
    Private Const P_CON_MEISAI_P_CON_MEISAI_NM    As Integer = 7  '明細名称
    Private Const P_CON_MEISAI_MONEY_MEISAI       As Integer = 8  '明細金額
    Private Const P_CON_MEISAI_MONEY_SEIKYU       As Integer = 9  '請求金額
    Private Const P_CON_MEISAI_RATE               As Integer = 10 '単価料率
    Private Const P_CON_MEISAI_FLG_MEISAI         As Integer = 11 '明細ﾌﾗｸﾞ
    Private Const P_CON_MEISAI_FLG_KOBETU         As Integer = 12 '個別ﾌﾗｸﾞ
    Private Const P_CON_MEISAI_FLG_CHOSEI         As Integer = 13 '調整ﾌﾗｸﾞ
    Private Const P_CON_MEISAI_FLG_ZENGETSU       As Integer = 14 '前月ﾌﾗｸﾞ
    Private Const P_CON_MEISAI_KAKIN_KBN          As Integer = 15 '課金区分
    Private Const P_CON_MEISAI_FLG_ZENGETSU_CALC  As Integer = 16 '前月再集計ﾌﾗｸﾞ
    Private Const P_CON_MEISAI_KOBETU_MEISAI      As Integer = 17 '個別明細 '2010/10/26　追加 HIGASIJI
    Private Const P_CON_MEISAI_MONEY_SEIKYU_MOTO  As Integer = 18 '元請求金額  '配列の企業区分前までの判定に使用
    Private Const P_CON_MEISAI_KIGYO_KBN          As Integer = 19 '企業区分　'配列の最大値判定に使用
   
    'D_請求書履歴登録用変数
    Private apRireki_varSeikyuNo                        As Variant  '請求書番号
    Private apRireki_strNyukinYoteiDay                  As String   '入金予定日
    Private apRireki_intKaikakeFlg                      As Integer  '買掛ﾌﾗｸﾞ(0：未 1：済)
    Private apRireki_lngMoneyKakin                      As Long     '今回課金額
    Private apRireki_lngMoneyShiireTotal                As Currency '総仕入額

    'D_請求書履歴(前回)
    Private apZenRireki_varSeikyuNo                     As String   '前回請求書番号
    Private apZenRireki_lngMoneyKakin                   As Long     '前回課金額
    Private apZenRireki_lngMoneySaikeisan               As Long     '前回課金額(再計算)
    Private apZenRireki_lngMoneySaikeisan_Aspit         As Long     '前回課金額(再計算・商品数課金以外)
    Private apZenRireki_lngMoneySaikeisan_Safety        As Long     '前回課金額(再計算・商品数課金)
    Private apZenRireki_lngMoneySaikeisan_Aspit_Temp    As Long     '前回課金額(再計算・一時保存用変数)
    Private apZenRireki_lngMoneySeikyu                  As Long     '前回請求額
    Private apZenRireki_lngMoneySyohiZei                As Long     '前回消費税
    Private apZenRireki_lngMoneySeikyu_Sonota           As Long     '前回その他請求額(調整,加入金等)
    Private apZenRireki_lngMoneySeikyu_Shiiresaki       As Long     '前回仕入先分請求額(企業請求時)

    'D_請求書履歴明細登録用変数
    Private apMeisai_strSeikyuKikan_From                As String   '請求期間自
    Private apMeisai_strSeikyuKikan_To                  As String   '請求期間至
    Private apMeisai_strSeikyuKikan_From_Temp           As String   '請求期間自(一時保存)
    Private apMeisai_strSeikyuKikan_To_Temp             As String   '請求期間至(一時保存)
    Private apMeisai_lngMoneyNebiki                     As Long     '値引額集計値
    Private apMeisai_lngLimitLow_Aspit                  As Long     '下限調整額(商品数課金以外)
    Private apMeisai_lngLimitLow_Safety                 As Long     '下限調整額(食の安心情報)
    Private apMeisai_lngJKigyoCd                        As Long     '集計企業CD
    Private apMeisai_lngTenpoCd                         As Long     '店舗CD
    Private apMeisai_lngKigyoCd                         As Long     '対企業CD
    Private apMeisai_strMeisaiNm                        As String   '明細名称

    '課金情報
    Private apKakinInfo_intKakinKbn                     As Integer  '課金区分
    Private apKakinInfo_lngKakingaku                    As Long     '課金金額(請求額)
    Private apKakinInfo_varRate                         As Variant  '料率
    Private apKakinInfo_lngTanka_Line                   As Long     '単価:発注行課金
    Private apKakinInfo_lngTanka_Fax                    As Long     '単価:FAX枚数課金
    Private apKakinInfo_lngTanka_Goods                  As Long     '単価:商品数課金
    Private apKakinInfo_lngLimitLow_Aspit               As Long     '下限金額(Aspit)
    Private apKakinInfo_lngLimitHight_Aspit             As Long     '上限金額(Aspit)
    Private apKakinInfo_lngLimitLow_Seikyu              As Long     '請求下限額
    Private apKakinInfo_lngMoneyKotei                   As Long     '固定金額
    Private apKakinInfo_lngLimitLow_Safety              As Long     '下限金額(食の安心情報)
    Private apKakinInfo_lngLimitHigh_Safety             As Long     '上限金額(食の安心情報)
    Private apKakinInfo_lngSafetyBase                   As Long     '食の安心情報基本料
    Private apKakinInfo_lngTuukasagaku                  As Long     '通過額の差額
    Private apKakinInfo_lngBkypTuukasagaku              As Long     '通過額の保存
    Private apKakinInfo_intIsRyokinTaikei               As Integer  '新料金体系ﾌﾗｸﾞ
    Private apKakinInfo_lngJisha_Riyoryo                As Long     '自社管理食材数利用料
    Private apKakinInfo_lngJisha_Tanka                  As Long     '自社管理食材数課金単価
    Private apKakinInfo_lngJisha_LimitHight             As Long     '自社管理食材数上限金額
    Private apKakinInfo_lngKanren_Riyoryo               As Long     '関連付け商品数数利用料
    Private apKakinInfo_lngKanren_Tanka                 As Long     '関連付け商品数数課金単価
    Private apKakinInfo_lngKanren_LimitHight            As Long     '関連付け商品数数上限金額
    
    '仕入先請求時の個別請求用変数
    Private apKobetsu_lngMoney_Meisai                   As Long     '仕入先請求時の個別請求明細額
    Private apKobetsu_lngMoney_Nebiki                   As Long     '仕入先請求時の個別請求値引額
    Private apKobetsu_lngMoney_Nebiki_Sum               As Long     '仕入先請求時の個別請求値引額の総計
    
    'その他変数・フラグ
    Private apstrLogFlg         As String       'ﾛｸﾞ吐出しﾌﾗｸﾞ(INIより取得)
    Private apintZenkaiKbn      As Integer      '前回区分 (0:当月,1:前回)
    Private apintKobetuFlg      As Integer      '個別設定有無ﾌﾗｸﾞ(0：企業 1：業者企業 2：店舗)
    Private apintUpdFlg         As Integer      '更新ﾌﾗｸﾞ(0:追加, 1:更新)
    Private apstrUpdateTime     As String       '更新日付
    Private apintSyuyakuKbn     As Integer      '集約区分(0:集約無し, 1:集約あり， -1:集約対象)
    Private apintEigyoKakinKbn  As Integer      '営業所課金区分 (0:課金区分が固定以外, 1:課金区分固定)
    Private apintZenkaiChkFlg   As Integer      '前回ﾁｪｯｸﾌﾗｸﾞ
    Private apintChoseiKbn      As Integer      '調整区分
    Private apblnFlgShiireSum   As Boolean      '企業請求時の集約仕入先計算フラグ
    Private apblnFlgMoveArray   As Boolean      '配列移動フラグ
    Private apstrReducedTaxRateStartDate As String  '[M_ｺﾝﾄﾛｰﾙ].[軽減税率開始日]
    Private apstrPrefixName     As String       '当月データ用税率別プレフィックス
    Private apstrZenPrefixName  As String       '前回データ用税率別プレフィックス
    Private apcurZenTaxRate     As Currency     '前回データ用消費税率
    
    'コマンドライン引数
    Public aptypeParam          As G_TYPE_ARGUMENT
    '請求情報
    Private aptypeSeikyuInfo    As G_TYPE_SEIKYU_INFO
    '税率データ
    Private aptypeZeiritsu      As G_TYPE_ZEIRITSU
    '課金額・値引額積み上げ情報
    Private aptypeKakinSum      As G_TYPE_KAKIN_SUMMARY
    
    'エラー企業存在フラグ
    Private apErrFlag           As Boolean
    '起動時間
    Private agstrStartTime      As String
    

'ﾒｲﾝ処理
Private Sub Main()
'************************************************************************
'*  関数名      : Sub Main()
'*  機能概要    : メイン処理
'*  引数        : なし
'*  備考        :
'*  更新履歴    : 2009/11/24 Ver 001 版数を001とする by 鈴木
'*              : Rev 19.9.24  No.18_015 軽減税率対応(s-57) by 吉村
'************************************************************************
    Dim xblnResult    As Boolean    '結果保持変数
    Dim xintWkDataCnt As Integer    '請求対象ワークデータ件数
    Dim xarrCmdLine() As String     'コマンドライン引数の配列
    
    
    '----------------------------------------------
    '　初期処理
    '----------------------------------------------
    '変数初期化
    apblnFlgShiireSum = False
    apErrFlag = False
    'ログ吐きフラグを取得
    apstrLogFlg = Trim(INIGetSettingString("LOG", G_CON_NAME_PRGM, CurDir & "\CONST.INI"))
    '起動時間取得
    agstrStartTime = Format(Now, "yyyy/mm/dd hh:nn:ss")
    
    Call asPutLog("Main", "処理開始")
    
        
    '----------------------------------------------
    '　引数取得
    '----------------------------------------------
    '引数がない場合はエラー
    If Trim(Command()) = "" Then
        Call asPutLog("Main", "ｺﾏﾝﾄﾞﾗｲﾝが取得できません")
        Exit Sub
    End If
    '引数を配列化
    xarrCmdLine = Split(Command, ",")
    With aptypeParam
        Select Case Len(xarrCmdLine(0))
            Case 1
                '第一引数：一桁 ⇒ バッチ起動
                .intKigyoKbn = CInt(Trim(xarrCmdLine(0)))
                '第三引数まである場合のみ、第二引数と第三引数を取得
                If UBound(xarrCmdLine) = 2 Then
                    .intSkipKbn = CInt(Trim(xarrCmdLine(1)))
                    .strSkipKigyoCd = Replace(Trim(xarrCmdLine(2)), ":", ",")
                End If
                .blnBatchStartFlg = True
                .strSakuseiDate = Format(Now, "yyyy/mm/dd hh:nn:ss")
                .strSessionId = "0"
                .intDBType = G_CON_BATCH_DB_TYPE
                
            Case Else
                '第一引数：一桁より大 ⇒ ASP起動
                .intKigyoKbn = 0
                .blnBatchStartFlg = False
                .strSakuseiDate = Trim(xarrCmdLine(0))
                .strSessionId = Trim(xarrCmdLine(1))
                .intDBType = CInt(Trim(xarrCmdLine(2)))
                
        End Select
    End With
    
    '========== ログ出力 ==========
    Call asPutLog("Main", "引数：" & Command())
    
    
    '----------------------------------------------
    '　DB接続・設定
    '----------------------------------------------
    If Not (cfConnectDatabase2(aptypeParam.intDBType)) Then
        Call asPutLog("Main", "ﾃﾞｰﾀﾍﾞｰｽ接続失敗")
        Call asPutLog("Main", Err.Description)
        Exit Sub
    End If
    adoConn.CommandTimeout = 180    'ﾀｲﾑｱｳﾄ設定
    
    
    '----------------------------------------------
    '　請求ｺﾝﾄﾛｰﾙﾏｽﾀから税率情報を取得
    '----------------------------------------------
    If Not afGetZeiritsuInfo(aptypeZeiritsu) Then
        Call asPutLog("Main", "税率情報取得失敗")
        Call cfCloseDatabase
        Exit Sub
    End If
    
    '----------------------------------------------
    '　[M_ｺﾝﾄﾛｰﾙ].[軽減税率開始日]を取得
    '----------------------------------------------
    If Not afGetReducedTaxRateStartDate(apstrReducedTaxRateStartDate) Then
        Call asPutLog("Main", "軽減税率開始日取得失敗")
        Call cfCloseDatabase
        Exit Sub
    End If
    
    '----------------------------------------------
    '　バッチ起動の場合、請求対象ワークデータを作成する
    '----------------------------------------------
    If aptypeParam.blnBatchStartFlg Then
        Dim xShimeYM As String
        
        '請求年月取得
        If Not afGetDemandYM(aptypeParam.intKigyoKbn, xShimeYM) Then
            Call asPutLog("Main", "請求年月取得失敗")
            Call cfCloseDatabase
            Exit Sub
        End If
        
        '請求対象ワークテーブルの作成
        Select Case aptypeParam.intKigyoKbn
            Case KBN_TORIHIKISAKI: xblnResult = afInsertWorkTable_Shiire(xShimeYM, aptypeParam.intSkipKbn, aptypeParam.strSkipKigyoCd)
            Case KBN_KIGYO:        xblnResult = afInsertWorkTable_Kigyo(xShimeYM, aptypeParam.intSkipKbn, aptypeParam.strSkipKigyoCd)
            Case KBN_MAKER:        xblnResult = afInsertWorkTable_Maker(xShimeYM, aptypeParam.intSkipKbn, aptypeParam.strSkipKigyoCd)
        End Select
        If Not xblnResult Then
            Call asPutLog("Main", "請求対象ワークテーブル作成失敗")
            Call cfCloseDatabase
            Exit Sub
        End If
        
    End If
    
    '----------------------------------------------
    '　請求計算対象データをワークから取得する
    '----------------------------------------------
    If Not afSelectSeikyuWkData(aptypeParam, xintWkDataCnt, apstrMainLoopData) Then
        Call asPutLog("Main", "請求データ取得失敗")
        Call cfCloseDatabase
        Exit Sub
    End If
    If xintWkDataCnt = 0 Then
        '請求対象データ無し
        Call asPutLog("Main", "処理対象のデータがありませんでした")
        Exit Sub
    End If
    
    
    '----------------------------------------------
    '　取得データを変数にセットする
    '----------------------------------------------
    With aptypeSeikyuInfo
        '締年月初日
        .strSimeFrom = apstrMainLoopData(P_CON_MAIN_SHIME_MONTH, apMainLoopIdx) + "/" + "01"
        '締年月末日
        .strSimeTo = Format(DateAdd("d", -1, DateAdd("m", 1, .strSimeFrom)), "yyyy/mm/dd")
        '締ID
        .strSimeId = apstrMainLoopData(P_CON_MAIN_KIGYO_KBN, 0) + Replace(.strSimeTo, "/", "")
        '締名称
        .strSimeName = Format(apstrMainLoopData(P_CON_MAIN_SHIME_MONTH, 0), "yyyy" & "年" & "mm" & "月締分")
        Select Case apstrMainLoopData(P_CON_MAIN_KIGYO_KBN, 0)
            Case KBN_KIGYO:        .strSimeName = .strSimeName & "(企業)"
            Case KBN_TORIHIKISAKI: .strSimeName = .strSimeName & "(取引先)"
            Case KBN_MAKER:        .strSimeName = .strSimeName & "(メーカー)"
        End Select
    End With
    
    
    '========== ログ出力 ==========
    Call asPutLog("Main", "出力請求書毎ループ処理開始")
    
    '----------------------------------------------
    '　請求計算実行処理(対象データごとに実行)
    '----------------------------------------------
    Dim xShoriKigyoCd As String
    Dim xErrFlag As Boolean
    xShoriKigyoCd = ""
    For apMainLoopIdx = 0 To UBound(apstrMainLoopData, 2)
        
        '請求先企業CDのブレイク判定
        If xShoriKigyoCd <> apstrMainLoopData(P_CON_MAIN_KIGYO_CD, apMainLoopIdx) Then
            
            '初回以外、ステータス更新
            If xShoriKigyoCd <> "" Then
                If xErrFlag = True Then
                    '処理ステータスをエラーに設定
                    If Not afUpdateWkStatus_Err(aptypeParam, xShoriKigyoCd) Then
                        Call asPutLog("Main", "処理ｽﾃｰﾀｽ更新エラー(エラー)")
                    End If
                Else
                    '処理ステータスを処理済に設定
                    If Not afUpdateWkStatus_End(aptypeParam, xShoriKigyoCd) Then
                        Call asPutLog("Main", "処理ｽﾃｰﾀｽ更新エラー(処理済)")
                    End If
                End If
            End If
            
            '変数初期化
            xShoriKigyoCd = apstrMainLoopData(P_CON_MAIN_KIGYO_CD, apMainLoopIdx)
            xErrFlag = False
            
            '処理ステータスを処理中に設定
            If Not afUpdateWkStatus_Start(aptypeParam, xShoriKigyoCd) Then
                Call asPutLog("Main", "処理ｽﾃｰﾀｽ更新エラー(処理中)")
            End If
            
        End If
        
        'トランザクション開始
        adoConn.BeginTrans
        
        '★☆★☆★ 請求メイン処理実行 ★☆★☆★
        If Not afMain_Seikyu() Then
            'ロールバック
            adoConn.RollbackTrans
            
            Call asPutLog("Main", "請求メイン処理エラー")
            xErrFlag = True
            apErrFlag = True
        Else
            'コミット
            adoConn.CommitTrans
        End If
        
    Next
    
    '最終企業のステータス更新
    If xShoriKigyoCd <> "" Then
        If xErrFlag = True Then
            '処理ステータスをエラーに設定
            If Not afUpdateWkStatus_Err(aptypeParam, xShoriKigyoCd) Then
                Call asPutLog("Main", "処理ｽﾃｰﾀｽ更新エラー(エラー)")
            End If
        Else
            '処理ステータスを処理済に設定
            If Not afUpdateWkStatus_End(aptypeParam, xShoriKigyoCd) Then
                Call asPutLog("Main", "処理ｽﾃｰﾀｽ更新エラー(処理済)")
            End If
        End If
    End If
    
    '処理結果メール登録
    Call asSetLogData(aptypeParam)
    Call csLMailSet(agstrLogData())
    
    'DB切断
    Call cfCloseDatabase
    
    '========== ログ出力 ==========
    Call asPutLog("Main", "処理終了")
    
End Sub



Private Function afMain_Seikyu() As Boolean
'************************************************************************
'*  関数名　　: Private Function afMain_Seikyu() AS Boolean
'*  機能概要　: 請求メイン処理
'*  引数　　　: 無し
'*  戻り値　　: True : 成功  False : 失敗
'*  備考　　　:
'*  更新履歴　: 2004/12/23 Ver 001 版数を001とする  by toho大森
'*          　: 2005/02/02 Ver 002 下限金額設定計算不具合対応  by toho大森
'*          　: 2005/02/03 Ver 003 小数の料率での請求額計算・請求額丸め不具合対応  by toho大森
'*          　: 2005/02/08 Ver 004 Ver 003に対するVBのバグ対応(Round2採用)  by toho大森
'*          　: 2005/03/02 Ver 005 トランザクション処理の見直し  by toho大森
'*          　: 2005/10/25 Ver 006 請求マスタの支払日による企業毎の支払日計算対応  by toho大森
'*          　:                    請求下限額対応  by toho大森
'*          　:                    請求マスタの備考を履歴にコピー  by toho大森
'*          　:                    前回請求額その他項目追加対応  by toho大森
'*          　:                    企業店舗[仕入先営業所]個別請求管理対応  by toho大森
'*          　:                    上位企業管理対応  by toho大森
'*          　:                    請求期間選択追加対応  by toho大森
'*          　:                    システム明細項目追加対応  by toho大森
'*          　: 2006/01/25 Ver 007 全般改版  by 山村
'*          　: 2009/05/08 Ver 008 バッチ起動対応
'*          　:                    システム別の下限・上限金額に対応
'*          　:                    商品数課金区分追加 by 鈴木
'*          　: Rev 17.5.30  No.17_024 請求業務改善（WEB割の自動処理）(s-664) By 西野
'************************************************************************
    Dim xIdx As Integer
    Dim xblnExistsSyuyaku As Boolean
    Dim xarrTempTbl() As String
    
On Error GoTo Err_Proc
    
    afMain_Seikyu = False
    
    
    '----------------------------------------------
    '　変数に値をセット
    '----------------------------------------------
    'システム日付のセット：SQLにて利用
    apstrUpdateTime = Format(Now, "yyyy/mm/dd hh:nn:ss")
    'メインデータをセット
    apMainKigyoCd = apstrMainLoopData(P_CON_MAIN_KIGYO_CD, apMainLoopIdx)
    apMainKigyoKbn = apstrMainLoopData(P_CON_MAIN_KIGYO_KBN, apMainLoopIdx)
    apMainTenpoCd = apstrMainLoopData(P_CON_MAIN_TENPO_CD, apMainLoopIdx)
    apMainShimeKbn = apstrMainLoopData(P_CON_MAIN_SHIME_KBN, apMainLoopIdx)
    apRireki_intKaikakeFlg = 1
    
    
    '========== ログ出力 ==========
    Call asPutLog("afMain_Seikyu", "◆◇◆ 請求メイン処理開始 ◆◇◆")
    Call asPutLog("afMain_Seikyu", "　　請求先企業区分：" & apMainKigyoKbn)
    Call asPutLog("afMain_Seikyu", "　　請求先企業CD  ：" & apMainKigyoCd)
    Call asPutLog("afMain_Seikyu", "　　請求先店舗CD  ：" & apMainTenpoCd)
    
    '----------------------------------------------
    '　請求書番号取得
    '----------------------------------------------
    If Not afGetSeikyuNo(apMainKigyoKbn, apMainKigyoCd, apMainTenpoCd, aptypeSeikyuInfo.strSimeTo, apRireki_varSeikyuNo, apintUpdFlg) Then
        Call asPutLog("afMain_Seikyu", "請求書番号取得処理エラー")
        Exit Function
    End If
    
    
    '----------------------------------------------
    '　企業請求の場合、集約対象仕入先の請求処理を先に行う
    '----------------------------------------------
    If apstrMainLoopData(P_CON_MAIN_KIGYO_KBN, apMainLoopIdx) = KBN_KIGYO Then
        
        '企業請求の仕入先計算用変数を初期化
        Erase apstrSeikyuShiire
        apZenRireki_lngMoneySeikyu_Shiiresaki = 0
        
        'SQL文作成
        dbSQL = ""
        dbSQL = dbSQL & "SELECT 集約企業CD"
        dbSQL = dbSQL & "  FROM D_請求集約"
        dbSQL = dbSQL & " WHERE 企業CD   = " & apstrMainLoopData(P_CON_MAIN_KIGYO_CD, apMainLoopIdx)
        dbSQL = dbSQL & "   AND 店舗CD   = " & apstrMainLoopData(P_CON_MAIN_TENPO_CD, apMainLoopIdx)
        dbSQL = dbSQL & "   AND 企業区分 = 3"
        dbSQL = dbSQL & " ORDER BY 集約企業CD"
        'SQL実行
        Select Case cDaoSel2Mem(dbSQL, xarrTempTbl())
            Case SQL_NG         '【ｴﾗｰ】
                Call asPutDBErrLog("afMain_Seikyu", dbSQL)
                Exit Function
            Case SQL_DATA_NONE  '【ﾃﾞｰﾀなし】
                apblnFlgShiireSum = False
            Case SQL_SUCCESS    '【ﾃﾞｰﾀあり】
                apblnFlgShiireSum = True
        End Select
        
        '集約対象仕入先が存在する場合、そちらの請求処理を実行
        If apblnFlgShiireSum Then
            
            '========== ログ出力 ==========
            Call asPutLog("afMain_Seikyu", "集約対象仕入先の請求処理開始")
               
            For xIdx = 0 To UBound(xarrTempTbl, 2)
                
                '========== ログ出力 ==========
                Call asPutLog("afMain_Seikyu", "処理対象仕入先CD：" & xarrTempTbl(0, xIdx))
                
                'メインデータをに集約対象の情報をセット
                apMainKigyoCd = xarrTempTbl(0, xIdx)
                apMainKigyoKbn = 2
                apMainTenpoCd = 0
                
                '★☆★☆★ 請求計算実行処理 ★☆★☆★
                If Not afExecSeikyu() Then
                    Call asPutLog("afMain_Seikyu", "請求計算実行処理エラー")
                    Exit Function
                End If
            Next
            
        End If
        
        'メインデータを元に戻す
        apblnFlgShiireSum = False
        apMainKigyoCd = apstrMainLoopData(P_CON_MAIN_KIGYO_CD, apMainLoopIdx)
        apMainKigyoKbn = apstrMainLoopData(P_CON_MAIN_KIGYO_KBN, apMainLoopIdx)
        apMainTenpoCd = apstrMainLoopData(P_CON_MAIN_TENPO_CD, apMainLoopIdx)
        
    End If
    
    
    '----------------------------------------------
    '　★☆★☆★ 請求計算実行処理 ★☆★☆★
    '----------------------------------------------
    If Not afExecSeikyu() Then
        Call asPutLog("afMain_Seikyu", "請求計算実行処理エラー")
        Exit Function
    End If
    
    
    '----------------------------------------------
    '　請求処理で取得したデータを請求履歴・請求履歴明細に登録
    '----------------------------------------------
    '履歴明細データ作成
    If Not afCreateRirekiMeisai() Then
        Call asPutLog("afMain_Seikyu", "履歴明細データ作成処理エラー")
        Exit Function
    End If
    '履歴データ作成
    If Not afCreateRireki() Then
        Call asPutLog("afMain_Seikyu", "履歴データ作成処理エラー")
        Exit Function
    End If
    '調整項目10の更新処理
    If Not afUpdSeikyuRireki() Then
        Call asPutLog("afMain_Seikyu", "調整項目10の更新エラー")
        Exit Function
    End If

    '正常終了
    afMain_Seikyu = True
    Exit Function
Err_Proc:
    Call asPutErrLog("afMain_Seikyu")
End Function



Private Function afExecSeikyu()
'************************************************************************
'*  関数名　　: afExecSeikyu
'*  機能概要　: 請求計算実行処理
'*  引数　　　: 無し
'*  戻り値　　: True : 成功  False : 失敗
'*  備考　　　:
'*  更新履歴　: 2006/01/28 Ver 001 初版  by 山村
'*          　: 2007/05/23 Ver 002 個別の請求予定日が設定されている場合は、そちらを優先するように機能追加  by 山村
'*          　: 2009/05/08 Ver 003 複数課金区分に対応
'*          　:                    システム別の下限・上限額設定に対応 by 鈴木
'*          　: 2010/10/19 Ver 004 前回分で通過額の差額がある場合は　金額表示 by東嶋
'*            : Rev 19.9.24  No.18_015 軽減税率対応(s-57) by 吉村
'*            : Rev 25.1.20  V2A9-983 (食の安心リニューアル関連)ASPITからの請求における利用料計算機能追加 (s-1296) by 伊藤
'************************************************************************
    Dim xIdx            As Integer
    Dim xSeiShimeDay    As String      '請求締年月
    Dim xlngMoneySeikyu As Long        '請求課金額小計
    Dim xRyouritu As Variant '料率一時保持
On Error GoTo Err_Proc
    
    afExecSeikyu = False
    
    '========== ログ出力 ==========
    Call asPutLog("afExecSeikyu", "請求計算実行処理開始")
    
    '----------------------------------------------
    '　請求マスタから課金情報ﾃﾞｰﾀを取得  '　Ｄ_請求個別　集約　企業設定も含む
    '----------------------------------------------
    If apMainTenpoCd = 0 Then
        dbSQL = ""
        dbSQL = dbSQL & "SELECT 請求予定月"
        dbSQL = dbSQL & "     , 請求予定日"
        dbSQL = dbSQL & "     , 請求期間区分"
        dbSQL = dbSQL & "     , 請求開始月"
        dbSQL = dbSQL & "     , 契約開始日"
        dbSQL = dbSQL & "     , 契約終了日"
        dbSQL = dbSQL & "     , CASE 初回ﾌﾗｸﾞ WHEN 1 THEN 加入金 ELSE 0 END"
        dbSQL = dbSQL & "     , 現課金区分"
        dbSQL = dbSQL & "     , 現請求下限額"
        dbSQL = dbSQL & "     , 現下限金額"
        dbSQL = dbSQL & "     , 現上限金額"
        dbSQL = dbSQL & "     , 現商品下限金額"
        dbSQL = dbSQL & "     , 現商品上限金額"
        dbSQL = dbSQL & "     , ISNULL(現新料金体系ﾌﾗｸﾞ, 0)"
        dbSQL = dbSQL & "     , ISNULL(現自社管理食材数利用料, 0)"
        dbSQL = dbSQL & "     , ISNULL(現自社管理食材数課金単価, 0)"
        dbSQL = dbSQL & "     , ISNULL(現自社管理食材数上限金額, 0)"
        dbSQL = dbSQL & "     , ISNULL(現関連付け商品数利用料, 0)"
        dbSQL = dbSQL & "     , ISNULL(現関連付け商品数課金単価, 0)"
        dbSQL = dbSQL & "     , ISNULL(現関連付け商品数上限金額, 0)"
        dbSQL = dbSQL & "     , 新課金開始日"
        dbSQL = dbSQL & "     , 新課金区分"
        dbSQL = dbSQL & "     , 新請求下限額"
        dbSQL = dbSQL & "     , 新下限金額"
        dbSQL = dbSQL & "     , 新上限金額"
        dbSQL = dbSQL & "     , 新商品下限金額"
        dbSQL = dbSQL & "     , 新商品上限金額"
        dbSQL = dbSQL & "     , ISNULL(新新料金体系ﾌﾗｸﾞ, 0)"
        dbSQL = dbSQL & "     , ISNULL(新自社管理食材数利用料, 0)"
        dbSQL = dbSQL & "     , ISNULL(新自社管理食材数課金単価, 0)"
        dbSQL = dbSQL & "     , ISNULL(新自社管理食材数上限金額, 0)"
        dbSQL = dbSQL & "     , ISNULL(新関連付け商品数利用料, 0)"
        dbSQL = dbSQL & "     , ISNULL(新関連付け商品数課金単価, 0)"
        dbSQL = dbSQL & "     , ISNULL(新関連付け商品数上限金額, 0)"
        dbSQL = dbSQL & "  FROM D_請求 "
        dbSQL = dbSQL & " WHERE 企業CD = " & apMainKigyoCd
        dbSQL = dbSQL & "   AND 企業区分 = " & apMainKigyoKbn
        dbSQL = dbSQL & "   AND 契約開始日 <= '" & aptypeSeikyuInfo.strSimeTo & "' AND 契約終了日>='" & aptypeSeikyuInfo.strSimeTo & "'"
        dbSQL = dbSQL & "   AND ((停止区分=0) OR (停止区分=1 AND 停止日付>'" & aptypeSeikyuInfo.strSimeFrom & "'))"
    Else
        '個別請求の場合
        dbSQL = ""
        dbSQL = dbSQL & "SELECT D_請求.請求予定月"
        dbSQL = dbSQL & "     , CASE WHEN D_請求個別.請求予定日 = 0"
        dbSQL = dbSQL & "            THEN D_請求.請求予定日"
        dbSQL = dbSQL & "            ELSE D_請求個別.請求予定日 END"
        dbSQL = dbSQL & "     , D_請求.請求期間区分"
        dbSQL = dbSQL & "     , D_請求.請求開始月"
        dbSQL = dbSQL & "     , D_請求.契約開始日"
        dbSQL = dbSQL & "     , D_請求.契約終了日"
        dbSQL = dbSQL & "     , 0 加入金"
        dbSQL = dbSQL & "     , D_請求個別.現課金区分"
        dbSQL = dbSQL & "     , D_請求個別.現請求下限額"
        dbSQL = dbSQL & "     , D_請求個別.現下限金額"
        dbSQL = dbSQL & "     , D_請求個別.現上限金額"
        dbSQL = dbSQL & "     , D_請求個別.現商品下限金額"
        dbSQL = dbSQL & "     , D_請求個別.現商品上限金額"
        dbSQL = dbSQL & "     , ISNULL(D_請求個別.現新料金体系ﾌﾗｸﾞ, 0)"
        dbSQL = dbSQL & "     , ISNULL(D_請求個別.現自社管理食材数利用料, 0)"
        dbSQL = dbSQL & "     , ISNULL(D_請求個別.現自社管理食材数課金単価, 0)"
        dbSQL = dbSQL & "     , ISNULL(D_請求個別.現自社管理食材数上限金額, 0)"
        dbSQL = dbSQL & "     , ISNULL(D_請求個別.現関連付け商品数利用料, 0)"
        dbSQL = dbSQL & "     , ISNULL(D_請求個別.現関連付け商品数課金単価, 0)"
        dbSQL = dbSQL & "     , ISNULL(D_請求個別.現関連付け商品数上限金額, 0)"
        dbSQL = dbSQL & "     , D_請求個別.新課金開始日"
        dbSQL = dbSQL & "     , D_請求個別.新課金区分"
        dbSQL = dbSQL & "     , D_請求個別.新請求下限額"
        dbSQL = dbSQL & "     , D_請求個別.新下限金額"
        dbSQL = dbSQL & "     , D_請求個別.新上限金額"
        dbSQL = dbSQL & "     , D_請求個別.新商品下限金額"
        dbSQL = dbSQL & "     , D_請求個別.新商品上限金額"
        dbSQL = dbSQL & "     , ISNULL(D_請求個別.新新料金体系ﾌﾗｸﾞ, 0)"
        dbSQL = dbSQL & "     , ISNULL(D_請求個別.新自社管理食材数利用料, 0)"
        dbSQL = dbSQL & "     , ISNULL(D_請求個別.新自社管理食材数課金単価, 0)"
        dbSQL = dbSQL & "     , ISNULL(D_請求個別.新自社管理食材数上限金額, 0)"
        dbSQL = dbSQL & "     , ISNULL(D_請求個別.新関連付け商品数利用料, 0)"
        dbSQL = dbSQL & "     , ISNULL(D_請求個別.新関連付け商品数課金単価, 0)"
        dbSQL = dbSQL & "     , ISNULL(D_請求個別.新関連付け商品数上限金額, 0)"
        dbSQL = dbSQL & "  FROM D_請求個別"
        dbSQL = dbSQL & " INNER JOIN D_請求"
        dbSQL = dbSQL & "    ON D_請求個別.企業区分 = D_請求.企業区分"
        dbSQL = dbSQL & "   AND D_請求個別.企業CD   = D_請求.企業CD"
        dbSQL = dbSQL & " WHERE D_請求個別.企業CD   = " & apMainKigyoCd
        dbSQL = dbSQL & "   AND D_請求個別.企業区分 = " & apMainKigyoKbn
        dbSQL = dbSQL & "   AND D_請求個別.店舗CD   = " & apMainTenpoCd
        dbSQL = dbSQL & "   AND D_請求.契約開始日  <='" & aptypeSeikyuInfo.strSimeTo & "' AND D_請求.契約終了日>='" & aptypeSeikyuInfo.strSimeTo & "'"
        dbSQL = dbSQL & "   AND ((D_請求.停止区分 = 0) OR (D_請求.停止区分 = 1 AND D_請求.停止日付 > '" & aptypeSeikyuInfo.strSimeFrom & "'))"
    End If
    'SQL実行
    Select Case cDaoSel2Mem(dbSQL, apstrDSeikyuMainMst())
        Case SQL_DATA_NONE  '【ﾃﾞｰﾀなし】
            Call asPutErrLog("afExecSeikyu", "請求マスタが削除されているか変更されています")
            afExecSeikyu = True
            Exit Function
        Case SQL_NG         '【ｴﾗｰ】
            Call asPutDBErrLog("afExecSeikyu", dbSQL)
            Exit Function
    End Select
    
    
    '----------------------------------------------
    '　取得データを変数に格納
    '----------------------------------------------
    '課金区分
    If apstrDSeikyuMainMst(P_CON_MST_NEWKAKIN_STA_D, 0) > aptypeSeikyuInfo.strSimeTo Then
        apintMainKakinKbn = apstrDSeikyuMainMst(P_CON_MST_KAKIN_NOW, 0)
    Else
        apintMainKakinKbn = apstrDSeikyuMainMst(P_CON_MST_KAKIN_NEW, 0)
    End If
    '入金予定日
    If CInt(apstrDSeikyuMainMst(P_CON_MST_YOTEI_D, 0)) = 99 Then
        '請求予定日=99:末日の場合
        apRireki_strNyukinYoteiDay = Format(DateAdd("d", -1, DateAdd("m", CInt(apstrDSeikyuMainMst(P_CON_MST_YOTEI_M, 0)) + 2, aptypeSeikyuInfo.strSimeFrom)), "yyyy/mm/dd")
    Else
        'それ以外の場合
        apRireki_strNyukinYoteiDay = Format(DateAdd("m", CInt(apstrDSeikyuMainMst(P_CON_MST_YOTEI_M, 0)) + 1, apstrMainLoopData(P_CON_MAIN_SHIME_MONTH, apMainLoopIdx) & "/" & apstrDSeikyuMainMst(P_CON_MST_YOTEI_D, 0)), "yyyy/mm/dd")
    End If
    '平日までずらす
    Call asShiftDayToWeekDay(apRireki_strNyukinYoteiDay)
    
    '========== ログ出力 ==========
    Call asPutLog("afExecSeikyu", "請求先の請求マスタ値取得")
    Call asPutLog("afExecSeikyu", "　　請求先課金区分：" & apintMainKakinKbn)
    Call asPutLog("afExecSeikyu", "　　入金予定日　　：" & apRireki_strNyukinYoteiDay)
    
    
    '----------------------------------------------
    '　変数初期化
    '----------------------------------------------
    apintChoseiKbn = 0
    apintZenkaiChkFlg = 1
    apMeisai_strMeisaiNm = ""
    apblnFlgMoveArray = True
    '前回請求関連
    apZenRireki_varSeikyuNo = ""
    apZenRireki_lngMoneyKakin = 0
    apZenRireki_lngMoneySeikyu = 0
    apZenRireki_lngMoneySaikeisan = 0
    apZenRireki_lngMoneySyohiZei = 0
    apZenRireki_lngMoneySeikyu_Sonota = 0
    '配列初期化
    Erase apstrSeikyuMeisai
    
    
    '----------------------------------------------
    '　請求額計算処理(前回分→今回分)
    '----------------------------------------------
    For apintZenkaiKbn = 1 To 0 Step -1
        'apintZenkaiKbn :1 ⇒ 前月請求の再集計
        '               :0 ⇒ 当月請求の再集計
        
        '----------------------------------------------
        '　変数初期化
        '----------------------------------------------
        xlngMoneySeikyu = 0
        apintKobetuFlg = 0
        apRireki_lngMoneyShiireTotal = 0
        apRireki_lngMoneyKakin = 0
        apMeisai_lngMoneyNebiki = 0
        apMeisai_lngLimitLow_Aspit = 0
        apMeisai_lngLimitLow_Safety = 0
        apZenRireki_lngMoneySaikeisan_Aspit = 0
        apZenRireki_lngMoneySaikeisan_Safety = 0
        apZenRireki_lngMoneySaikeisan_Aspit_Temp = 0
        apKobetsu_lngMoney_Meisai = 0
        apKobetsu_lngMoney_Nebiki = 0
        apKobetsu_lngMoney_Nebiki_Sum = 0
        With aptypeKakinSum
            .lngKakin_Aspit = 0
            .lngKakin_Safety = 0
            .lngNebiki_Aspit = 0
            .lngNebiki_Safety = 0
        End With
        Erase apstrSeikyuEigyo
        Erase apstrSeikyuKigyo
                
        '----------------------------------------------
        '　明細配列に行挿入
        '----------------------------------------------
        If apintZenkaiKbn = 1 Then
            '前回分の場合 ⇒ 前月再集計額のヘッダ行挿入
            Call asSetSpaceLine(apstrSeikyuMeisai, "前月再集計額", 1)
        Else
            '今回分の場合 ⇒ 前月分と今月分の間に１行空行挿入
            Call asSetSpaceLine(apstrSeikyuMeisai, "", 1)
        End If
        
        '----------------------------------------------
        '　★☆★☆★ 請求額計算処理実行 ★☆★☆★
        '----------------------------------------------
        If Not afCalcSeikyuMoney() Then
            Call asPutLog("afExecSeikyu", "請求額計算処理エラー")
            Exit Function
        End If
        
        '----------------------------------------------
        '　企業請求の場合、仕入先集約分の配列操作を行う
        '----------------------------------------------
        If apstrMainLoopData(P_CON_MAIN_KIGYO_KBN, apMainLoopIdx) = KBN_KIGYO Then
            '企業請求計算時
            If apblnFlgShiireSum Then
                '仕入先集約分計算時
                If apZenRireki_varSeikyuNo <> "" Or apintZenkaiKbn = 0 Then
                    '前回履歴が存在する、または今回請求計算の場合
                    apMeisai_lngJKigyoCd = apstrMainLoopData(P_CON_MAIN_KIGYO_CD, apMainLoopIdx)
                    apMeisai_lngKigyoCd = apMainKigyoCd
                    apMeisai_lngTenpoCd = 0
                    '*********  前回分で通過額の差額がある場合は　金額表示 higasiji
                    apMeisai_strMeisaiNm = "《" & apstrSubLoopData(P_CON_SUB_MEISYO, 0) & " 分》"
                    xRyouritu = apKakinInfo_varRate '明細の率計算のため一時的に保持
                    apKakinInfo_varRate = "Null"
                    apKakinInfo_intKakinKbn = apintMainKakinKbn
                    apintChoseiKbn = 0
                    apMeisai_strSeikyuKikan_From = apMeisai_strSeikyuKikan_From_Temp
                    apMeisai_strSeikyuKikan_To = apMeisai_strSeikyuKikan_To_Temp
                    
                    If apintZenkaiKbn = 1 Then
                        '前回請求計算時
                        apZenRireki_lngMoneySeikyu_Shiiresaki = apZenRireki_lngMoneySeikyu_Shiiresaki + apZenRireki_lngMoneySaikeisan
                        
                        '******** 通過額の差額を求める
                        apKakinInfo_lngTuukasagaku = 0 '通過差額のリセット
                        Call afGetTsuukaSagaku(apZenRireki_varSeikyuNo, CStr(apRireki_varSeikyuNo), CLng(apMeisai_lngKigyoCd), apMeisai_strSeikyuKikan_From, apMeisai_strSeikyuKikan_To, apMeisai_lngJKigyoCd)
                        
                        '前回請求時と差額があった場合は　通過額、請求額の差額表示
                        If apKakinInfo_lngTuukasagaku <> 0 Then
                            apMeisai_strMeisaiNm = apMeisai_strMeisaiNm & " 通過額差額：" & Format(apKakinInfo_lngTuukasagaku, "##,###,###,##0")
                            Call asSetMeisaiLine(apstrSeikyuShiire, "Null", CStr(Round2((apKakinInfo_lngTuukasagaku * xRyouritu) / 100, 0)))
                        End If
                        
                    Else
                    
                        '配列に格納
                        apMeisai_strMeisaiNm = apMeisai_strMeisaiNm & " 通過額：" & Format(apKakinInfo_lngBkypTuukasagaku, "##,###,###,##0")
                        Call asSetMeisaiLine(apstrSeikyuShiire, "Null", CStr(apRireki_lngMoneyKakin + apMeisai_lngMoneyNebiki))
                        apKakinInfo_lngBkypTuukasagaku = 0
                    End If
                    
                End If
            Else
                '企業分計算時、集約分のデータを統合
                Call asMoveArray(apstrSeikyuShiire, apstrSeikyuMeisai, 2, 0)
            End If
        End If
        '変数を元に戻す
        apMeisai_strSeikyuKikan_From = ""
        apMeisai_strSeikyuKikan_To = ""
        apKakinInfo_varRate = "Null"
        apMeisai_lngJKigyoCd = apMainKigyoCd
        apMeisai_lngTenpoCd = apMainTenpoCd
        apMeisai_lngKigyoCd = 0
        
        
        '----------------------------------------------
        '　請求額調整用の変数を取得する
        '----------------------------------------------
        '請求集計の対象期間の判断
        If apintZenkaiKbn = 0 Then    '今回
            xSeiShimeDay = DateAdd("d", -1, DateAdd("m", 1, aptypeSeikyuInfo.strSimeFrom))
        Else                '前回
            '請求期間区分(0:毎月 1:半年 2:一年)
            Select Case apstrDSeikyuMainMst(P_CON_MST_KIKAN_KBN, 0)
                Case 0: xSeiShimeDay = DateAdd("d", -1, aptypeSeikyuInfo.strSimeFrom)
                Case 1: xSeiShimeDay = DateAdd("d", -1, DateAdd("m", -5, aptypeSeikyuInfo.strSimeFrom))
                Case 2: xSeiShimeDay = DateAdd("d", -1, DateAdd("m", -11, aptypeSeikyuInfo.strSimeFrom))
            End Select
        End If
        '請求対象期間により適用する課金調整額を変更
        If xSeiShimeDay < apstrDSeikyuMainMst(P_CON_MST_NEWKAKIN_STA_D, 0) Then
            '締年月 + 末日 < 新課金開始日 ⇒ 現課金調整額
            apKakinInfo_lngLimitLow_Aspit = apstrDSeikyuMainMst(P_CON_MST_LIMIT_LOW_ASPIT_NOW, 0)               '下限金額(Aspit)
            apKakinInfo_lngLimitHight_Aspit = apstrDSeikyuMainMst(P_CON_MST_LIMIT_HIGH_ASPIT_NOW, 0)            '上限金額(Aspit)
            apKakinInfo_lngLimitLow_Seikyu = apstrDSeikyuMainMst(P_CON_MST_LIMIT_LOW_SEIKYU_NOW, 0)        '請求下限額
            apKakinInfo_lngLimitLow_Safety = apstrDSeikyuMainMst(P_CON_MST_LIMIT_LOW_SAFETY_NOW, 0)          '下限金額(食の安心情報)
            apKakinInfo_lngLimitHigh_Safety = apstrDSeikyuMainMst(P_CON_MST_LIMIT_HIGH_SAFETY_NOW, 0)        '上限金額(食の安心情報)
            If apMainKigyoKbn = 2 Then
                '仕入先請求
                apKakinInfo_intIsRyokinTaikei = apstrDSeikyuMainMst(P_CON_MST_NEW_RYOKIN_TAIKEI_NOW, 0)          '新料金体系ﾌﾗｸﾞ
                apKakinInfo_lngJisha_Riyoryo = apstrDSeikyuMainMst(P_CON_MST_JISHA_RIYORYO_NOW, 0)               '自社管理食材数利用料
                apKakinInfo_lngJisha_Tanka = apstrDSeikyuMainMst(P_CON_MST_JISHA_KAKIN_NOW, 0)                   '自社管理食材数課金単価
                apKakinInfo_lngJisha_LimitHight = apstrDSeikyuMainMst(P_CON_MST_JISHA_LIMIT_HIGH_NOW, 0)         '自社管理食材数上限金額
                apKakinInfo_lngKanren_Riyoryo = apstrDSeikyuMainMst(P_CON_MST_KANREN_RIYORYO_NOW, 0)             '関連付け商品数利用料
                apKakinInfo_lngKanren_Tanka = apstrDSeikyuMainMst(P_CON_MST_KANREN_KAKIN_NOW, 0)                 '関連付け商品数課金単価
                apKakinInfo_lngKanren_LimitHight = apstrDSeikyuMainMst(P_CON_MST_KANREN_LIMIT_HIGH_NOW, 0)       '関連付け商品数上限金額
            End If
        Else
            '締年月 + 末日 >= 新課金開始日 ⇒ 新課金調整額
            apKakinInfo_lngLimitLow_Aspit = apstrDSeikyuMainMst(P_CON_MST_LIMIT_LOW_ASPIT_NEW, 0)           '下限金額(Aspit)
            apKakinInfo_lngLimitHight_Aspit = apstrDSeikyuMainMst(P_CON_MST_LIMIT_HIGH_ASPIT_NEW, 0)        '上限金額(Aspit)
            apKakinInfo_lngLimitLow_Seikyu = apstrDSeikyuMainMst(P_CON_MST_LIMIT_LOW_SEIKYU_NEW, 0)    '請求下限額
            apKakinInfo_lngLimitLow_Safety = apstrDSeikyuMainMst(P_CON_MST_LIMIT_LOW_SAFETY_NEW, 0)      '下限金額(食の安心情報)
            apKakinInfo_lngLimitHigh_Safety = apstrDSeikyuMainMst(P_CON_MST_LIMIT_HIGH_SAFETY_NEW, 0)    '上限金額(食の安心情報)
            If apMainKigyoKbn = 2 Then 
                '仕入先請求
                apKakinInfo_intIsRyokinTaikei = apstrDSeikyuMainMst(P_CON_MST_NEW_RYOKIN_TAIKEI_NEW, 0)         '新料金体系ﾌﾗｸﾞ
                apKakinInfo_lngJisha_Riyoryo = apstrDSeikyuMainMst(P_CON_MST_JISHA_RIYORYO_NEW, 0)              '自社管理食材数利用料
                apKakinInfo_lngJisha_Tanka = apstrDSeikyuMainMst(P_CON_MST_JISHA_KAKIN_NEW, 0)                  '自社管理食材数課金単価
                apKakinInfo_lngJisha_LimitHight = apstrDSeikyuMainMst(P_CON_MST_JISHA_LIMIT_HIGH_NEW, 0)        '自社管理食材数上限金額
                apKakinInfo_lngKanren_Riyoryo = apstrDSeikyuMainMst(P_CON_MST_KANREN_RIYORYO_NEW, 0)            '関連付け商品数利用料
                apKakinInfo_lngKanren_Tanka = apstrDSeikyuMainMst(P_CON_MST_KANREN_KAKIN_NEW, 0)                '関連付け商品数課金単価
                apKakinInfo_lngKanren_LimitHight = apstrDSeikyuMainMst(P_CON_MST_KANREN_LIMIT_HIGH_NEW, 0)      '関連付け商品数上限金額
            End If
        End If
        
        '========== ログ出力 ==========
        Call asPutLog("afExecSeikyu", "課金調整額取得" & IIf((apintZenkaiKbn = 1), "(前回)", "(今回)"))
        Call asPutLog("afExecSeikyu", "　　通過金課金請求下限額    ：" & apKakinInfo_lngLimitLow_Seikyu)
        Call asPutLog("afExecSeikyu", "　　ASPIT課金下限金額       ：" & apKakinInfo_lngLimitLow_Aspit)
        Call asPutLog("afExecSeikyu", "　　ASPIT課金上限金額       ：" & apKakinInfo_lngLimitHight_Aspit)
        If apKakinInfo_intIsRyokinTaikei Then
            Call asPutLog("afExecSeikyu", "　　自社管理食材数上限金額：" & apKakinInfo_lngJisha_LimitHight)
            Call asPutLog("afExecSeikyu", "　　関連付け商品数上限金額：" & apKakinInfo_lngKanren_LimitHight)
        Else
            Call asPutLog("afExecSeikyu", "　　食の安心情報課金下限金額：" & apKakinInfo_lngLimitLow_Safety)
            Call asPutLog("afExecSeikyu", "　　食の安心情報課金上限金額：" & apKakinInfo_lngLimitHigh_Safety)
        End If
        
        
        '----------------------------------------------
        '　請求額調整処理実行
        '----------------------------------------------
        If apintZenkaiKbn = 1 Then
            '◆◇◆ 前回分 ◆◇◆
            If apintZenkaiChkFlg = 1 Then
                '前回再集計対象データが存在する場合のみ実行
                
                '========== ログ出力 ==========
                Call asPutLog("afExecSeikyu", "課金調整対象額(前回)")
                Call asPutLog("afExecSeikyu", "　　通過金額          ：" & apRireki_lngMoneyShiireTotal)
                Call asPutLog("afExecSeikyu", "　　ASPIT課金額       ：" & apZenRireki_lngMoneySaikeisan_Aspit)
                Call asPutLog("afExecSeikyu", "　　食の安心情報課金額：" & apZenRireki_lngMoneySaikeisan_Safety)
                
                '●○● 通過額 ●○●
                If (apRireki_lngMoneyShiireTotal <> 0) And (apRireki_lngMoneyShiireTotal < apKakinInfo_lngLimitLow_Seikyu) Then
                    '通過金額が請求下限額に満たない場合料率課金の明細を0にする
                    For xIdx = 0 To cGetArrayCount(apstrSeikyuMeisai) - 1
                        '明細の全行をチェック
                        If (apstrSeikyuMeisai(P_CON_MEISAI_FLG_ZENGETSU, xIdx) = "1") And (apstrSeikyuMeisai(P_CON_MEISAI_KAKIN_KBN, xIdx) = "2") Then
                            '前回データかつ課金区分が2の行が対象
                            If CStr(apstrSeikyuMeisai(P_CON_MEISAI_MONEY_SEIKYU, xIdx)) <> "Null" Then
                                '通常時
                                apZenRireki_lngMoneySaikeisan_Aspit = apZenRireki_lngMoneySaikeisan_Aspit - apstrSeikyuMeisai(P_CON_MEISAI_MONEY_SEIKYU, xIdx)
                                apstrSeikyuMeisai(P_CON_MEISAI_MONEY_SEIKYU, xIdx) = "Null"
                            Else
                                '下位企業請求計算で前回請求差額があり、既に明細データがNullになっている場合
                                apZenRireki_lngMoneySaikeisan_Aspit = apZenRireki_lngMoneySaikeisan_Aspit - apZenRireki_lngMoneySaikeisan_Aspit_Temp
                                apZenRireki_lngMoneySaikeisan_Aspit_Temp = 0
                            End If
                        End If
                    Next
                    apintChoseiKbn = 1
                    '========== ログ出力 ==========
                    Call asPutLog("afExecSeikyu", "【調整】通過額が請求下限額を下回っています")
                    Call asPutLog("afExecSeikyu", "　　　　調整後ASPIT課金額：" & apZenRireki_lngMoneySaikeisan_Aspit)
                End If
                
                '●○● 食の安心情報課金額 ●○●
                If apZenRireki_lngMoneySaikeisan_Safety <> 0 And apKakinInfo_intIsRyokinTaikei = 0 Then
                    '調整対象食の安心情報課金額が0ではない場合
                    
                    If (apZenRireki_lngMoneySaikeisan_Safety < apKakinInfo_lngLimitLow_Safety) Then
                        '下限額を下回る場合、請求額を下限額に合わせる
                        apZenRireki_lngMoneySaikeisan_Safety = apKakinInfo_lngLimitLow_Safety
                        apintChoseiKbn = 1
                        '========== ログ出力 ==========
                        Call asPutLog("afExecSeikyu", "【調整】食の安心情報課金額が下限額を下回っています")
                        Call asPutLog("afExecSeikyu", "　　　　調整後食の安心情報課金額：" & apZenRireki_lngMoneySaikeisan_Safety)
                    End If
                    
                    If (apZenRireki_lngMoneySaikeisan_Safety > apKakinInfo_lngLimitHigh_Safety) And (apKakinInfo_lngLimitHigh_Safety <> 0) Then
                        '上限額を上回る場合、請求額を上限額に合わせる(値引)　'値引きは請求額に含めて計算する
                        aptypeKakinSum.lngKakin_Safety = aptypeKakinSum.lngKakin_Safety - (apZenRireki_lngMoneySaikeisan_Safety - apKakinInfo_lngLimitHigh_Safety) '追加項目課金小計から値引き金を引く　2010/10/20
                        aptypeKakinSum.lngNebiki_Safety = apKakinInfo_lngLimitHigh_Safety - apZenRireki_lngMoneySaikeisan_Safety
                        '========== ログ出力 ==========
                        Call asPutLog("afExecSeikyu", "【調整】食の安心情報課金額が上限額を上回っています")
                        Call asPutLog("afExecSeikyu", "　　　　値引額　　　　　　　　　：" & aptypeKakinSum.lngNebiki_Safety)
                        Call asPutLog("afExecSeikyu", "　　　　値引後食の安心情報課金額：" & apKakinInfo_lngLimitHigh_Safety)
                        
                        If apMainKigyoCd = apMeisai_lngJKigyoCd Then
                            '自社課金分のみデータ出力用変数に集計値をセット
                            apMeisai_strSeikyuKikan_From = apMeisai_strSeikyuKikan_From_Temp
                            apMeisai_strSeikyuKikan_To = apMeisai_strSeikyuKikan_To_Temp
                            apMeisai_strMeisaiNm = G_CON_MEISAI_NAME_NEBIKI_SAFETY
                            apKakinInfo_intKakinKbn = 0
                            
                            '明細行作成
                            Call asSetMeisaiLine(apstrSeikyuMeisai, "0", CStr(aptypeKakinSum.lngNebiki_Safety))
                        End If
                    
                    End If
                    
                End If
                
                '●○● ASPIT課金額 ●○●
                If apZenRireki_lngMoneySaikeisan_Aspit <> 0 Then
                    '調整対象Aspit課金額が0ではない場合
                    
                    If (apZenRireki_lngMoneySaikeisan_Aspit < apKakinInfo_lngLimitLow_Aspit) Then
                        '下限額を下回る場合、請求額を下限額に合わせる
                        apZenRireki_lngMoneySaikeisan_Aspit = apKakinInfo_lngLimitLow_Aspit
                        apintChoseiKbn = 1
                        '========== ログ出力 ==========
                        Call asPutLog("afExecSeikyu", "【調整】ASPIT課金額が下限額を下回っています")
                        Call asPutLog("afExecSeikyu", "　　　　調整後ASPIT課金額：" & apZenRireki_lngMoneySaikeisan_Aspit)
                    End If
                    
                    If (apZenRireki_lngMoneySaikeisan_Aspit > apKakinInfo_lngLimitHight_Aspit) And (apKakinInfo_lngLimitHight_Aspit <> 0) Then
                        '上限額を上回る場合、請求額を上限額に合わせる(値引) aspit課金額の上限
                        
                        aptypeKakinSum.lngNebiki_Aspit = aptypeKakinSum.lngNebiki_Aspit - (apZenRireki_lngMoneySaikeisan_Aspit - apKakinInfo_lngLimitHight_Aspit)
                        '========== ログ出力 ==========
                        Call asPutLog("afExecSeikyu", "【調整】ASPIT課金額が上限額を上回っています")
                        Call asPutLog("afExecSeikyu", "　　　　値引額　　　　　　　　　：" & (apZenRireki_lngMoneySaikeisan_Aspit - apKakinInfo_lngLimitHight_Aspit))
                        Call asPutLog("afExecSeikyu", "　　　　値引後ASPIT課金額：" & apKakinInfo_lngLimitHight_Aspit)
                    End If
                End If
                
                apZenRireki_lngMoneySaikeisan = apZenRireki_lngMoneySaikeisan_Safety + apZenRireki_lngMoneySaikeisan_Aspit
                apMeisai_lngMoneyNebiki = aptypeKakinSum.lngNebiki_Aspit
            End If
            
            apMeisai_strMeisaiNm = "請求差額計"
            apKakinInfo_intKakinKbn = 0
            apZenRireki_lngMoneySaikeisan = apZenRireki_lngMoneySaikeisan + apMeisai_lngMoneyNebiki
            xlngMoneySeikyu = apZenRireki_lngMoneySaikeisan + apZenRireki_lngMoneySeikyu_Shiiresaki + apZenRireki_lngMoneySeikyu_Sonota - apZenRireki_lngMoneySeikyu
            
            '========== ログ出力 ==========
            Call asPutLog("afExecSeikyu", "前月再計算請求金額：" & apZenRireki_lngMoneySaikeisan)
            Call asPutLog("afExecSeikyu", "前月請求額との差額：" & xlngMoneySeikyu)
            
        Else
            '◆◇◆ 今回分 ◆◇◆
            Dim xIntChoseiKbn_Aspit As Integer
            Dim xIntChoseiKbn_Safety As Integer
            Dim xlngTyouseiTaishou_Aspit As Long
            Dim xlngTyouseiTaishou_Safety As Long
            xIntChoseiKbn_Aspit = 0
            xIntChoseiKbn_Safety = 0
            '課金調整の対象金額を設定する
            xlngTyouseiTaishou_Aspit = aptypeKakinSum.lngKakin_Aspit + aptypeKakinSum.lngNebiki_Aspit
            xlngTyouseiTaishou_Safety = aptypeKakinSum.lngKakin_Safety + aptypeKakinSum.lngNebiki_Safety
            
            '========== ログ出力 ==========
            Call asPutLog("afExecSeikyu", "課金調整対象額(今回)")
            Call asPutLog("afExecSeikyu", "　　通過金額          ：" & apRireki_lngMoneyShiireTotal)
            Call asPutLog("afExecSeikyu", "　　ASPIT課金額       ：" & xlngTyouseiTaishou_Aspit)
            Call asPutLog("afExecSeikyu", "　　食の安心情報課金額：" & xlngTyouseiTaishou_Safety)
            
            '●○● 通過額 ●○●
            If (apRireki_lngMoneyShiireTotal <> 0) And (apRireki_lngMoneyShiireTotal < apKakinInfo_lngLimitLow_Seikyu) Then
                '通過金額が請求下限額に満たない場合料率課金の明細を0にする
                For xIdx = 0 To cGetArrayCount(apstrSeikyuMeisai) - 1
                    If CInt(apstrSeikyuMeisai(P_CON_MEISAI_FLG_ZENGETSU, xIdx)) = 0 Then
                        If (CInt(apstrSeikyuMeisai(P_CON_MEISAI_KAKIN_KBN, xIdx)) = G_CON_KAKIN_KBN_PASS) Then
                            If IsNumeric(apstrSeikyuMeisai(P_CON_MEISAI_MONEY_SEIKYU, xIdx)) Then
                                aptypeKakinSum.lngKakin_Aspit = aptypeKakinSum.lngKakin_Aspit - CLng(apstrSeikyuMeisai(P_CON_MEISAI_MONEY_SEIKYU, xIdx))
                                xlngTyouseiTaishou_Aspit = xlngTyouseiTaishou_Aspit - CLng(apstrSeikyuMeisai(P_CON_MEISAI_MONEY_SEIKYU, xIdx))
                            End If
                            apstrSeikyuMeisai(P_CON_MEISAI_MONEY_SEIKYU, xIdx) = "Null"
                        End If
                    End If
                Next
                xIntChoseiKbn_Aspit = 1
                '========== ログ出力 ==========
                Call asPutLog("afExecSeikyu", "【調整】通過額が請求下限額を下回っています")
                Call asPutLog("afExecSeikyu", "　　　　調整後ASPIT課金額：" & aptypeKakinSum.lngKakin_Aspit)
            End If
            
            '●○● 食の安心情報課金額 ●○●
            If xlngTyouseiTaishou_Safety <> 0 And apKakinInfo_intIsRyokinTaikei = 0 Then
                '調整対象食の安心情報課金額が0ではない場合
                
                If (xlngTyouseiTaishou_Safety < apKakinInfo_lngLimitLow_Safety) Then
                    '下限額を下回る場合、請求額を下限額に合わせる
                    aptypeKakinSum.lngKakin_Safety = apKakinInfo_lngLimitLow_Safety
                    '値引額をクリア
                    aptypeKakinSum.lngNebiki_Safety = 0
                    '調整フラグを立てる
                    xIntChoseiKbn_Safety = 1
                    '========== ログ出力 ==========
                    Call asPutLog("afExecSeikyu", "【調整】食の安心情報課金額が下限額を下回っています")
                    Call asPutLog("afExecSeikyu", "　　　　調整後食の安心情報課金額：" & aptypeKakinSum.lngKakin_Safety)
                End If
                
                If (xlngTyouseiTaishou_Safety > apKakinInfo_lngLimitHigh_Safety) And (apKakinInfo_lngLimitHigh_Safety <> 0) Then
                    '上限額を上回る場合、値引額を設定する aa
                    
                    aptypeKakinSum.lngKakin_Safety = aptypeKakinSum.lngKakin_Safety - (xlngTyouseiTaishou_Safety - apKakinInfo_lngLimitHigh_Safety) '追加項目課金小計から値引き金を引く　2010/10/20

                    aptypeKakinSum.lngNebiki_Safety = apKakinInfo_lngLimitHigh_Safety - xlngTyouseiTaishou_Safety
                    xlngTyouseiTaishou_Safety = apKakinInfo_lngLimitHigh_Safety
                    '========== ログ出力 ==========
                    Call asPutLog("afExecSeikyu", "【調整A】食の安心情報課金額が上限額を上回っています")
                    Call asPutLog("afExecSeikyu", "　　　　値引額　　　　　　　　　：" & aptypeKakinSum.lngNebiki_Safety)
                    Call asPutLog("afExecSeikyu", "　　　　値引後食の安心情報課金額：" & apKakinInfo_lngLimitHigh_Safety)
                    
                    If apMainKigyoCd = apMeisai_lngJKigyoCd Then
                        '自社課金分のみデータ出力用変数に集計値をセット
                        apMeisai_strSeikyuKikan_From = apMeisai_strSeikyuKikan_From_Temp
                        apMeisai_strSeikyuKikan_To = apMeisai_strSeikyuKikan_To_Temp
                        apMeisai_strMeisaiNm = G_CON_MEISAI_NAME_NEBIKI_SAFETY
                        apKakinInfo_intKakinKbn = 0
                        
                        '明細行作成
                        Call asSetMeisaiLine(apstrSeikyuMeisai, "0", CStr(aptypeKakinSum.lngNebiki_Safety))
                   End If
            
                End If
                
            End If
            
            '●○● ASPIT課金額 ●○●
            If xlngTyouseiTaishou_Aspit <> 0 Then
                '調整対象Aspit課金額が0ではない場合
                
                If (xlngTyouseiTaishou_Aspit < apKakinInfo_lngLimitLow_Aspit) Then
                    '下限額を下回る場合、請求額を下限額に合わせる
                    aptypeKakinSum.lngKakin_Aspit = apKakinInfo_lngLimitLow_Aspit
                    '値引額をクリア
                    apKobetsu_lngMoney_Nebiki_Sum = 0
                    aptypeKakinSum.lngNebiki_Aspit = 0
                    '調整フラグを立てる
                    xIntChoseiKbn_Aspit = 1
                    '========== ログ出力 ==========
                    Call asPutLog("afExecSeikyu", "【調整】ASPIT課金額が下限額を下回っています")
                    Call asPutLog("afExecSeikyu", "　　　　調整後ASPIT課金額：" & aptypeKakinSum.lngKakin_Aspit)
                End If
                
                If (xlngTyouseiTaishou_Aspit > apKakinInfo_lngLimitHight_Aspit) And (apKakinInfo_lngLimitHight_Aspit) Then
                    '商品数以外の請求額が上限を上回る場合
                    aptypeKakinSum.lngNebiki_Aspit = aptypeKakinSum.lngNebiki_Aspit - (xlngTyouseiTaishou_Aspit - apKakinInfo_lngLimitHight_Aspit)
                    xlngTyouseiTaishou_Aspit = apKakinInfo_lngLimitHight_Aspit
                    '========== ログ出力 ==========
                    Call asPutLog("afExecSeikyu", "【調整】ASPIT課金額が上限額を上回っています")
                    Call asPutLog("afExecSeikyu", "　　　　値引額　　　　　　　　　：" & (xlngTyouseiTaishou_Aspit - apKakinInfo_lngLimitHight_Aspit))
                    Call asPutLog("afExecSeikyu", "　　　　値引後食の安心情報課金額：" & apKakinInfo_lngLimitHight_Aspit)
                End If
                
            End If
            
            'データ出力用変数に集計値をセット aaw
            apMeisai_strSeikyuKikan_From = ""
            apMeisai_strSeikyuKikan_To = ""
            apMeisai_strMeisaiNm = "課金額小計"
            apKakinInfo_intKakinKbn = 0
            apRireki_lngMoneyKakin = (aptypeKakinSum.lngKakin_Safety + aptypeKakinSum.lngKakin_Aspit) - (apKobetsu_lngMoney_Nebiki_Sum)
            apMeisai_lngMoneyNebiki = (aptypeKakinSum.lngNebiki_Aspit) + (apKobetsu_lngMoney_Nebiki_Sum)
            xlngMoneySeikyu = apRireki_lngMoneyKakin
            
            '========== ログ出力 ==========
            Call asPutLog("afExecSeikyu", "請求額集計値")
            Call asPutLog("afExecSeikyu", "　　Aspit課金額       ：" & aptypeKakinSum.lngKakin_Aspit)
            Call asPutLog("afExecSeikyu", "　　Aspit値引額       ：" & aptypeKakinSum.lngNebiki_Aspit)
            Call asPutLog("afExecSeikyu", "　　食の安心情報課金額：" & aptypeKakinSum.lngKakin_Safety)
            Call asPutLog("afExecSeikyu", "　　食の安心情報課値引：" & aptypeKakinSum.lngNebiki_Safety)
            Call asPutLog("afExecSeikyu", "　　課金額小計        ：" & xlngMoneySeikyu)
            Call asPutLog("afExecSeikyu", "　　値引額小計        ：" & apMeisai_lngMoneyNebiki)
            
            '調整がある場合、商品数課金とそれ以外の明細をそれぞれ非表示にする
            If (xIntChoseiKbn_Aspit = 1) Or (xIntChoseiKbn_Safety = 1) Then
                For xIdx = 0 To cGetArrayCount(apstrSeikyuMeisai) - 1
                    If CInt(apstrSeikyuMeisai(P_CON_MEISAI_FLG_ZENGETSU, xIdx)) = 0 Then
                        Select Case apMainKigyoKbn
                            Case 2  '★仕入先請求
                                If (CInt(apstrSeikyuMeisai(P_CON_MEISAI_KAKIN_KBN, xIdx)) <> G_CON_KAKIN_KBN_SAFETY_GOODS) _
                                        And (CInt(apstrSeikyuMeisai(P_CON_MEISAI_KAKIN_KBN, xIdx)) <> G_CON_KAKIN_KBN_SAFETY_FIX) _
                                        And (CInt(apstrSeikyuMeisai(P_CON_MEISAI_KAKIN_KBN, xIdx)) <> G_CON_KAKIN_KBN_SAFETY_FIX_MAKER) _
                                        And (CInt(apstrSeikyuMeisai(P_CON_MEISAI_KAKIN_KBN, xIdx)) <> G_CON_KAKIN_KBN_MULTI_MAKER) Then
                                    'ASPIT課金明細の行
                                    If (xIntChoseiKbn_Aspit = 1) Then
                                        '請求金額をクリア
                                        apstrSeikyuMeisai(P_CON_MEISAI_FLG_CHOSEI, xIdx) = xIntChoseiKbn_Aspit
                                        apstrSeikyuMeisai(P_CON_MEISAI_MONEY_SEIKYU, xIdx) = "Null"
                                    End If
                                Else
                                    '食の安心情報課金明細の行
                                    If (xIntChoseiKbn_Safety = 1) Then
                                        '請求金額をクリア
                                        apstrSeikyuMeisai(P_CON_MEISAI_FLG_CHOSEI, xIdx) = xIntChoseiKbn_Safety
                                        apstrSeikyuMeisai(P_CON_MEISAI_MONEY_SEIKYU, xIdx) = "Null"
                                    End If
                                End If
                                
                            Case 6  '★メーカー請求
                                apstrSeikyuMeisai(P_CON_MEISAI_FLG_CHOSEI, xIdx) = xIntChoseiKbn_Safety
                                apstrSeikyuMeisai(P_CON_MEISAI_MONEY_SEIKYU, xIdx) = "Null"
                                
                        End Select
                    End If
                Next
            End If
            
        End If
        
        '----------------------------------------------
        '　明細行作成***
        '----------------------------------------------
        Call asSetMeisaiLine(apstrSeikyuMeisai, "Null", CStr(xlngMoneySeikyu))
        
    Next
    
    '正常終了
    afExecSeikyu = True
    Exit Function
Err_Proc:
    Call asPutErrLog("afExecSeikyu")
End Function



Private Function afCalcSeikyuMoney() As Boolean
'************************************************************************
'*  関数名　　: Private Function afCalcSeikyuMoney() AS Boolean
'*  版数　　　: 001
'*  機能概要　: 請求金額計算処理
'*  引数　　　: 無し
'*  戻り値　　: True : 成功  False : 失敗
'*  備考　　　:
'*  更新履歴　: 2006/01/18 Ver 001 個別設定を含め共通化  by 山村
'*          　: 2009/05/08 Ver 002 メーカー請求対応 by 鈴木
'*            : Rev 19.9.24  No.18_015 軽減税率対応(s-57) by 吉村
'************************************************************************
    Dim xZeirituDay As String   '税算出日(請求期間締日)
    Dim xTemp()     As String   'Temp

On Error GoTo Err_Proc

    afCalcSeikyuMoney = False
    
    '========== ログ出力 ==========
    If apintZenkaiKbn = 0 Then
        Call asPutLog("afCalcSeikyuMoney", "<<< 請求金額計算処理開始 -- 今回分 >>>")
    Else
        Call asPutLog("afCalcSeikyuMoney", "<<< 請求金額計算処理開始 -- 前回分 >>>")
    End If
    
    
    '----------------------------------------------
    '　税算出日(請求期間締日)を取得
    '----------------------------------------------
    If apintZenkaiKbn = 0 Then
        xZeirituDay = aptypeSeikyuInfo.strSimeTo
    Else
        Select Case apstrDSeikyuMainMst(P_CON_MST_KIKAN_KBN, 0)
            Case 0: xZeirituDay = Format(DateAdd("d", -1, aptypeSeikyuInfo.strSimeFrom), "yyyy/mm/dd")
            Case 1: xZeirituDay = Format(DateAdd("d", -1, DateAdd("m", -5, aptypeSeikyuInfo.strSimeFrom)), "yyyy/mm/dd")
            Case 2: xZeirituDay = Format(DateAdd("d", -1, DateAdd("m", -11, aptypeSeikyuInfo.strSimeFrom)), "yyyy/mm/dd")
        End Select
    End If
    
    '----------------------------------------------
    '　税率を設定
    '----------------------------------------------
    If xZeirituDay < aptypeZeiritsu.strNewRateStartDate Then
        GDP030_cgcurZei = CCur(aptypeZeiritsu.strRate) / 100
        If apintZenkaiKbn = 1 Then
            apcurZenTaxRate = GDP030_cgcurZei
            apstrZenPrefixName = "旧税率"
        Else
            apstrPrefixName = "旧税率"
        End If
    Else
        GDP030_cgcurZei = CCur(aptypeZeiritsu.strNewRate) / 100
        If apintZenkaiKbn = 1 Then
            apcurZenTaxRate = GDP030_cgcurZei
            apstrZenPrefixName = "10%"
        Else
            apstrPrefixName = "10%"
        End If
    End If
    
    
    '----------------------------------------------
    '　前回分の請求計算の場合、前回データを取得
    '----------------------------------------------
    If apintZenkaiKbn <> 0 Then
        
        '========== ログ出力 ==========
        Call asPutLog("afCalcSeikyuMoney", "前回データ取得処理開始")
        
        'D_請求書履歴より前回請求情報の取得
        dbSQL = ""
        dbSQL = dbSQL & "SELECT 請求書番号"
        dbSQL = dbSQL & "     , 買掛締ﾌﾗｸﾞ"
        dbSQL = dbSQL & "     , 課金額"
        dbSQL = dbSQL & "     , 当月請求金額"
        dbSQL = dbSQL & "     , 当月消費税"
        dbSQL = dbSQL & "  FROM D_請求書履歴"
        dbSQL = dbSQL & " WHERE 企業区分   = " & apstrMainLoopData(P_CON_MAIN_KIGYO_KBN, apMainLoopIdx)
        dbSQL = dbSQL & "   AND 企業CD     = " & apstrMainLoopData(P_CON_MAIN_KIGYO_CD, apMainLoopIdx)
        dbSQL = dbSQL & "   AND 店舗CD     = " & apstrMainLoopData(P_CON_MAIN_TENPO_CD, apMainLoopIdx)
        dbSQL = dbSQL & "   AND 締日       = '" & xZeirituDay & "'"
        dbSQL = dbSQL & "   AND 買掛締ﾌﾗｸﾞ = 0"
        'SQL実行
        Select Case cDaoSel2Mem(dbSQL, xTemp())
            Case SQL_NG         '【ｴﾗｰ】
                Call asPutDBErrLog("afCalcSeikyuMoney", dbSQL)
                Exit Function
                
            Case SQL_DATA_NONE  '【ﾃﾞｰﾀなし】
                apintZenkaiChkFlg = 0
                Call asPutLog("afCalcSeikyuMoney", "再計算対象前回データなし")
                afCalcSeikyuMoney = True
                Exit Function
        End Select
        
        '前回請求情報変数に値をセット
        apZenRireki_varSeikyuNo = xTemp(0, 0)
        apZenRireki_lngMoneyKakin = xTemp(2, 0)
        apZenRireki_lngMoneySeikyu = xTemp(3, 0)
        apZenRireki_lngMoneySyohiZei = xTemp(4, 0)
        apZenRireki_lngMoneySeikyu_Sonota = apZenRireki_lngMoneySeikyu - apZenRireki_lngMoneyKakin
        
        '企業請求の仕入先分の場合、前回請求情報から前回請求額を取得
        If apblnFlgShiireSum Then
            'SQL文作成
            dbSQL = ""
            dbSQL = dbSQL & "SELECT 請求金額"
            dbSQL = dbSQL & "  FROM D_請求書履歴明細"
            dbSQL = dbSQL & " WHERE 請求書番号 = '" & apZenRireki_varSeikyuNo & "'"
            dbSQL = dbSQL & "   AND 企業CD     = " & apMainKigyoCd
            dbSQL = dbSQL & "   AND 自企業CD   = " & apstrMainLoopData(P_CON_MAIN_KIGYO_CD, apMainLoopIdx)
            dbSQL = dbSQL & "   AND 前月ﾌﾗｸﾞ   = 0"
            'SQL実行
            Select Case cDaoSel2Mem(dbSQL, xTemp())
                Case SQL_NG         '【ｴﾗｰ】
                    Call asPutDBErrLog("afCalcSeikyuMoney", dbSQL)
                    Exit Function
                Case SQL_DATA_NONE  '【ﾃﾞｰﾀなし】
                    Call asPutLog("afCalcSeikyuMoney", "前回請求なし")
                    apZenRireki_varSeikyuNo = ""
                    afCalcSeikyuMoney = True
                    Exit Function
            End Select
            
            '前回請求情報変数に値をセット
            apZenRireki_lngMoneyKakin = CCur(xTemp(0, 0))
            apZenRireki_lngMoneySeikyu = CCur(xTemp(0, 0))
            apZenRireki_lngMoneySyohiZei = 0
            apZenRireki_lngMoneySeikyu_Sonota = 0
            
            '========== ログ出力 ==========
            Call asPutLog("afCalcSeikyuMoney", "　　(企業請求の仕入先分)")
            Call asPutLog("afCalcSeikyuMoney", "　　前回請求書番号：" & apZenRireki_varSeikyuNo)
            Call asPutLog("afCalcSeikyuMoney", "　　前回請求額    ：" & apZenRireki_lngMoneySeikyu)
        Else
            '========== ログ出力 ==========
            Call asPutLog("afCalcSeikyuMoney", "　　前回請求書番号：" & apZenRireki_varSeikyuNo)
            Call asPutLog("afCalcSeikyuMoney", "　　前回課金額    ：" & apZenRireki_lngMoneyKakin)
            Call asPutLog("afCalcSeikyuMoney", "　　前回請求額    ：" & apZenRireki_lngMoneySeikyu)
            Call asPutLog("afCalcSeikyuMoney", "　　前回消費税    ：" & apZenRireki_lngMoneySyohiZei)
        End If
        
    End If
    
    
    '----------------------------------------------
    '　請求マスタデータの取得
    '----------------------------------------------
    'SQL文作成
    Call asCreateSQL
    'SQL文実行
    Select Case cDaoSel2Mem(dbSQL, apstrSubLoopData())
        Case SQL_NG         '【ｴﾗｰ】
            Call asPutDBErrLog("afCalcSeikyuMoney", dbSQL)
            Exit Function
        Case SQL_DATA_NONE  '【ﾃﾞｰﾀなし】
            Call asPutErrLog("afCalcSeikyuMoney", "請求ﾏｽﾀが変更されています")
            Call asPutErrLog("afCalcSeikyuMoney", dbSQL)
            Exit Function
    End Select
    '仕入先の場合、下位メーカーの請求マスタも取得しておく (企業請求時以外）'修正2010/10/27 higasiji
    If apMainKigyoKbn = KBN_TORIHIKISAKI And apstrMainLoopData(P_CON_MAIN_KIGYO_KBN, apMainLoopIdx) <> 3 Then
        If Not afGetShiireLowMaker(apstrSubLoopData) Then
            Call asPutLog("afCalcSeikyuMoney", "下位メーカー取得処理エラー")
            Exit Function
        End If
    End If
    
    '========== ログ出力 ==========
    Call asPutLog("afCalcSeikyuMoney", "請求マスタデータから個別請求を含むデータを取得")
    Call asPutLog("afCalcSeikyuMoney", "　　取得件数：" & (UBound(apstrSubLoopData, 2) + 1))
    
    '----------------------------------------------
    '　取得ﾚｺｰﾄﾞ分処理を繰り返す
    '----------------------------------------------
    For aplngSubLoopIdx = 0 To UBound(apstrSubLoopData, 2)
        
        Call asPutLog("afCalcSeikyuMoney", "課金データ取得処理")
        Call asPutLog("afCalcSeikyuMoney", "　　企業CD  ：" & apstrSubLoopData(P_CON_SUB_KIGYO_CD, aplngSubLoopIdx))
        Call asPutLog("afCalcSeikyuMoney", "　　店舗CD  ：" & apstrSubLoopData(P_CON_SUB_TENPO_CD, aplngSubLoopIdx))
        Call asPutLog("afCalcSeikyuMoney", "　　対企業CD：" & apstrSubLoopData(P_CON_SUB_TAIKIGYO_CD, aplngSubLoopIdx))
        
        '課金情報をセット
        Call asSetKakinData(apstrSubLoopData, aplngSubLoopIdx)
        
        Select Case apMainKigyoKbn
            Case KBN_TORIHIKISAKI   '【取引先】
                '課金データ取得処理(取引先専用)
                If Not afGetSiiresakiData() Then
                    Call asPutLog("afCalcSeikyuMoney", "課金データ取得処理エラー")
                    Exit Function
                End If
                
                '配列セット
                If CInt(apstrSubLoopData(P_CON_SUB_LOW_MAKER_FLG, aplngSubLoopIdx)) = 1 Then
                    '下位メーカーの場合
                    apMeisai_strMeisaiNm = "【" & apstrSubLoopData(P_CON_SUB_MEISYO, aplngSubLoopIdx) & "　分】"
                    Call asMoveArray_Shiire_LowRank_Maker(apstrSubLoopData, aplngSubLoopIdx, apstrSeikyuEigyo, apstrSeikyuKigyo)
                    If apintZenkaiKbn = 1 Then
                        Call asMoveArray_Zen(apstrSeikyuKigyo, apstrSeikyuMeisai, apblnFlgMoveArray)
                        apblnFlgMoveArray = True
                    Else
                        Call asMoveArray(apstrSeikyuKigyo, apstrSeikyuMeisai, 6)
                    End If
                ElseIf apstrSubLoopData(P_CON_SUB_KIGYO_CD, aplngSubLoopIdx) = apMainKigyoCd Then
                    '上位企業(請求先)の場合
                    If CLng(apstrSubLoopData(P_CON_SUB_TENPO_CD, aplngSubLoopIdx)) = apMainTenpoCd Then
                        '営業所設定無し(店舗設定無し)
                        If apintZenkaiKbn = 1 Then
                            Call asMoveArray_Zen(apstrSeikyuEigyo, apstrSeikyuMeisai)
                        Else
                            Call asMoveArray(apstrSeikyuEigyo, apstrSeikyuMeisai, 2)
                        End If
                    Else
                        apMeisai_strMeisaiNm = "【" & apstrSubLoopData(P_CON_SUB_MEISYO, aplngSubLoopIdx) & "　分】"
                        Call asMoveArray_Shiire_LowRank(apstrSubLoopData, aplngSubLoopIdx, apstrSeikyuEigyo, apstrSeikyuKigyo)
                        If apintZenkaiKbn = 1 Then
                            Call asMoveArray_Zen(apstrSeikyuKigyo, apstrSeikyuMeisai)
                        Else
                            Call asMoveArray(apstrSeikyuKigyo, apstrSeikyuMeisai, 2)
                        End If
                    End If
                Else
                    '下位企業の場合
                    If apstrSubLoopData(P_CON_SUB_TENPO_CD, aplngSubLoopIdx) = "0" Then
                        '営業所設定無し(店舗設定無し)
                        If Trim(apstrSubLoopData(P_CON_SUB_MEISYO, aplngSubLoopIdx)) = "" Then
                            apMeisai_strMeisaiNm = "【" & afGetKigyouName(2, apstrSubLoopData(P_CON_SUB_KIGYO_CD, aplngSubLoopIdx)) & "　分】"
                        Else
                            apMeisai_strMeisaiNm = "【" & apstrSubLoopData(P_CON_SUB_MEISYO, aplngSubLoopIdx) & "　分】"
                        End If
                        Call asMoveArray_Shiire_LowRank(apstrSubLoopData, aplngSubLoopIdx, apstrSeikyuEigyo, apstrSeikyuKigyo)
                        If apintZenkaiKbn = 1 Then
                            Call asMoveArray_Zen(apstrSeikyuKigyo, apstrSeikyuMeisai)
                        Else
                            Call asMoveArray(apstrSeikyuKigyo, apstrSeikyuMeisai, 2)
                        End If
                    Else
                        apMeisai_strMeisaiNm = "【" & apstrSubLoopData(P_CON_SUB_MEISYO, aplngSubLoopIdx) & "　分】"
                        Call asMoveArray_Shiire_LowRank(apstrSubLoopData, aplngSubLoopIdx, apstrSeikyuEigyo, apstrSeikyuKigyo)
                        If apintZenkaiKbn = 1 Then
                            Call asMoveArray_Zen(apstrSeikyuKigyo, apstrSeikyuMeisai)
                        Else
                            Call asMoveArray(apstrSeikyuKigyo, apstrSeikyuMeisai, 2)
                        End If
                    End If
                End If
                
            Case KBN_KIGYO  '【企業】
                '課金データ取得処理
                If Not (afGetJisseki()) Then
                    Call asPutLog("afCalcSeikyuMoney", "課金データ取得処理エラー")
                    Exit Function
                End If
                
                '配列セット
                If apintZenkaiKbn = 1 Then
                    Call asMoveArray_Zen(apstrSeikyuEigyo, apstrSeikyuMeisai)
                Else
                    Call asMoveArray(apstrSeikyuEigyo, apstrSeikyuMeisai, 3)
                End If
                
            Case KBN_MAKER  '【メーカー】
                '課金データ取得処理
                Select Case apKakinInfo_intKakinKbn
                    Case G_CON_KAKIN_KBN_FIX
                        '課金区分が固定の場合
                        If Not afGetJisseki(G_CON_KAKIN_KBN_SAFETY_FIX_MAKER) Then
                            Call asPutLog("afCalcSeikyuMoney", "課金データ取得処理エラー")
                            Exit Function
                        End If
                    Case G_CON_KAKIN_KBN_MULTI
                        '課金区分が複合の場合
                        If Not afGetJisseki(G_CON_KAKIN_KBN_SAFETY_FIX_MAKER) Then
                            Call asPutLog("afCalcSeikyuMoney", "課金データ取得処理エラー")
                            Exit Function
                        End If
                        If Not afGetJisseki(G_CON_KAKIN_KBN_SAFETY_GOODS) Then
                            Call asPutLog("afCalcSeikyuMoney", "課金データ取得処理エラー")
                            Exit Function
                        End If
                    Case Else
                        '上記以外の場合
                        If Not afGetJisseki() Then
                            Call asPutLog("afCalcSeikyuMoney", "課金データ取得処理エラー")
                            Exit Function
                        End If
                End Select
                '配列セット
                If apintZenkaiKbn = 1 Then
                    Call asMoveArray_Zen(apstrSeikyuEigyo, apstrSeikyuMeisai)
                Else
                    Call asMoveArray(apstrSeikyuEigyo, apstrSeikyuMeisai, 6)
                End If
                
        End Select
    Next
    
    
    '正常終了
    afCalcSeikyuMoney = True
    Exit Function
Err_Proc:
    Call asPutErrLog("afCalcSeikyuMoney")
End Function


Private Function afGetSiiresakiData() As Boolean
'************************************************************************
'*  関数名　　: Private Function afGetSiiresakiData() AS Boolean
'*  版数　　　: 001
'*  機能概要　: 仕入先課金データ取得処理
'*  引数　　　: 無し
'*  戻り値　　: True : 成功  False : 失敗
'*  備考　　　:
'*  更新履歴　: 2006/01/18 Ver 001 初版  by 山村
'*          　: 2009/05/08 Ver 002 下位企業毎の前月再計算フラグ処理を追加
'*          　:                    複合課金区分に対応
'*          　:                    商品数課金区分を追加 by 鈴木
'*          　: Rev 25.1.20  V2A9-983 (食の安心リニューアル関連)ASPITからの請求における利用料計算機能追加 (s-1296) by 伊藤
'************************************************************************
    Dim xTemp() As String
    Dim xblnExistLowKigyo As Boolean
    Dim xblnExistLowMaker As Boolean
    Dim xblnExecCalc As Boolean
    
    afGetSiiresakiData = False
    
    '========== ログ出力 ==========
    Call asPutLog("afGetSiiresakiData", "課金データ取得処理開始")
    
    '----------------------------------------------
    '　変数の初期化
    '----------------------------------------------
    apintEigyoKakinKbn = 0
    apKobetsu_lngMoney_Meisai = 0
    apKobetsu_lngMoney_Nebiki = 0
    
    '----------------------------------------------
    '　下位メーカー請求の場合、メーカー課金データのみを取得
    '----------------------------------------------
    If CInt(apstrSubLoopData(P_CON_SUB_LOW_MAKER_FLG, aplngSubLoopIdx)) = 1 Then
        '========== ログ出力 ==========
        Call asPutLog("afGetSiiresakiData", "下位メーカー課金データ取得処理開始")
        
        apMainKigyoKbn = KBN_MAKER
        
        Select Case apKakinInfo_intKakinKbn
            Case G_CON_KAKIN_KBN_FIX
                '★課金区分:固定
                apintEigyoKakinKbn = G_CON_KAKIN_KBN_SAFETY_FIX_MAKER
                If Not (afGetJisseki(G_CON_KAKIN_KBN_SAFETY_FIX_MAKER)) Then
                    Call asPutLog("afGetSiiresakiData", "課金データ取得処理エラー")
                    Exit Function
                End If
                
            Case G_CON_KAKIN_KBN_SAFETY_GOODS
                '★課金区分:食の安心情報(商品数)
                apintEigyoKakinKbn = G_CON_KAKIN_KBN_SAFETY_GOODS
                If Not (afGetJisseki()) Then
                    Call asPutLog("afGetSiiresakiData", "課金データ取得処理エラー")
                    Exit Function
                End If
                
            Case G_CON_KAKIN_KBN_MULTI
                '★課金区分:複合
                apintEigyoKakinKbn = G_CON_KAKIN_KBN_SAFETY_FIX_MAKER
                If Not (afGetJisseki(G_CON_KAKIN_KBN_SAFETY_FIX_MAKER)) Then
                    Call asPutLog("afGetSiiresakiData", "課金データ取得処理エラー")
                    Exit Function
                End If
                apintEigyoKakinKbn = G_CON_KAKIN_KBN_SAFETY_GOODS
                If Not (afGetJisseki(G_CON_KAKIN_KBN_SAFETY_GOODS)) Then
                    Call asPutLog("afGetSiiresakiData", "課金データ取得処理エラー")
                    Exit Function
                End If
                apKakinInfo_intKakinKbn = G_CON_KAKIN_KBN_MULTI
                
        End Select
        apintEigyoKakinKbn = 0
        apMainKigyoKbn = KBN_TORIHIKISAKI
        
        afGetSiiresakiData = True
        Exit Function
    End If
    
    
    '----------------------------------------------
    '　上位企業の課金データを取得
    '　　　※企業請求の仕入先計算時は下位企業の請求処理のみ行う
    '----------------------------------------------
    If apMainKigyoKbn = apstrMainLoopData(P_CON_MAIN_KIGYO_KBN, apMainLoopIdx) Then
        
        '========== ログ出力 ==========
        Call asPutLog("afGetSiiresakiData", "上位企業課金データ取得処理開始")
        
        Select Case apKakinInfo_intKakinKbn
            Case G_CON_KAKIN_KBN_FIX
                '★課金区分:固定
                apintEigyoKakinKbn = G_CON_KAKIN_KBN_FIX
                If Not (afGetJisseki(G_CON_KAKIN_KBN_FIX)) Then
                    Call asPutLog("afGetSiiresakiData", "課金データ取得処理エラー")
                    Exit Function
                End If
                
            Case G_CON_KAKIN_KBN_SAFETY_GOODS
                '★課金区分:食の安心情報(商品数)

                '食の安心情報固定金額項目データ作成
                apintEigyoKakinKbn = G_CON_KAKIN_KBN_SAFETY_FIX
                If Not (afGetJisseki(G_CON_KAKIN_KBN_SAFETY_FIX)) Then
                    Call asPutLog("afGetSiiresakiData", "課金データ取得処理エラー")
                    Exit Function
                End If
                If apKakinInfo_intIsRyokinTaikei Then
                    '自社管理食材数項目データ作成
                    apintEigyoKakinKbn = G_CON_KAKIN_KBN_SAFETY_GOODS
                    If Not (afGetJisseki(G_CON_KAKIN_KBN_SAFETY_GOODS, G_CON_SHOHIN_KBN_JISHA)) Then
                        Call asPutLog("afGetSiiresakiData", "課金データ取得処理エラー")
                        Exit Function
                    End If

                    '自社管理食材数値引き
                    Call afGetJishaKanrenNebikiData(G_CON_SHOHIN_KBN_JISHA, apKakinInfo_lngJisha_LimitHight)

                    '関連付け商品数項目データ作成
                    If Not (afGetJisseki(G_CON_KAKIN_KBN_SAFETY_GOODS, G_CON_SHOHIN_KBN_KANREN)) Then
                        Call asPutLog("afGetSiiresakiData", "課金データ取得処理エラー")
                        Exit Function
                    End If

                    '関連付け商品数値引き
                    Call afGetJishaKanrenNebikiData(G_CON_SHOHIN_KBN_KANREN, apKakinInfo_lngKanren_LimitHight)

                Else
                    apintEigyoKakinKbn = G_CON_KAKIN_KBN_SAFETY_GOODS
                    If Not (afGetJisseki(G_CON_KAKIN_KBN_SAFETY_GOODS)) Then
                        Call asPutLog("afGetSiiresakiData", "課金データ取得処理エラー")
                        Exit Function
                    End If
                End If
                
                
            Case G_CON_KAKIN_KBN_MULTI
                '★課金区分:複合
                apintEigyoKakinKbn = G_CON_KAKIN_KBN_SAFETY_FIX
                If Not (afGetJisseki(G_CON_KAKIN_KBN_SAFETY_FIX)) Then
                    Call asPutLog("afGetSiiresakiData", "課金データ取得処理エラー")
                    Exit Function
                End If
                If apKakinInfo_intIsRyokinTaikei Then
                    '自社管理食材数項目データ作成
                    apintEigyoKakinKbn = G_CON_KAKIN_KBN_SAFETY_GOODS
                    If Not (afGetJisseki(G_CON_KAKIN_KBN_SAFETY_GOODS, G_CON_SHOHIN_KBN_JISHA)) Then
                        Call asPutLog("afGetSiiresakiData", "課金データ取得処理エラー")
                        Exit Function
                    End If

                    '自社管理食材数値引き
                    Call afGetJishaKanrenNebikiData(G_CON_SHOHIN_KBN_JISHA, apKakinInfo_lngJisha_LimitHight)

                    '関連付け商品数項目データ作成
                    If Not (afGetJisseki(G_CON_KAKIN_KBN_SAFETY_GOODS, G_CON_SHOHIN_KBN_KANREN)) Then
                        Call asPutLog("afGetSiiresakiData", "課金データ取得処理エラー")
                        Exit Function
                    End If

                    '関連付け商品数値引き
                    Call afGetJishaKanrenNebikiData(G_CON_SHOHIN_KBN_KANREN, apKakinInfo_lngKanren_LimitHight)

                Else
                    apintEigyoKakinKbn = G_CON_KAKIN_KBN_SAFETY_GOODS
                    If Not (afGetJisseki(G_CON_KAKIN_KBN_SAFETY_GOODS)) Then
                        Call asPutLog("afGetSiiresakiData", "課金データ取得処理エラー")
                        Exit Function
                    End If
                End If
                apintEigyoKakinKbn = G_CON_KAKIN_KBN_FIX
                If Not (afGetJisseki(G_CON_KAKIN_KBN_FIX)) Then
                    Call asPutLog("afGetSiiresakiData", "課金データ取得処理エラー")
                    Exit Function
                End If
                apKakinInfo_intKakinKbn = G_CON_KAKIN_KBN_MULTI
                
        End Select
        apintEigyoKakinKbn = 0
    End If
    

    '----------------------------------------------
    '　下位企業の課金データを取得
    '----------------------------------------------
    
    '========== ログ出力 ==========
    Call asPutLog("afGetSiiresakiData", "下位企業課金データ取得処理開始")
    
    'SQL文作成
    dbSQL = ""
    dbSQL = dbSQL & " SELECT M_企業仕入先.仕入先CD"
    dbSQL = dbSQL & "      , IsNull(D_請求個別.新課金開始日      , '" & apstrSubLoopData(1, aplngSubLoopIdx) & "')"
    dbSQL = dbSQL & "      , IsNull(D_請求個別.現課金区分        , " & apstrSubLoopData(2, aplngSubLoopIdx) & ")"
    dbSQL = dbSQL & "      , IsNull(D_請求個別.現課金金額        , " & apstrSubLoopData(3, aplngSubLoopIdx) & ")"
    dbSQL = dbSQL & "      , IsNull(D_請求個別.現料率            , " & apstrSubLoopData(4, aplngSubLoopIdx) & ")"
    dbSQL = dbSQL & "      , IsNull(D_請求個別.現発注行課金単価  , " & apstrSubLoopData(5, aplngSubLoopIdx) & ")"
    dbSQL = dbSQL & "      , IsNull(D_請求個別.現FAX枚数課金単価 , " & apstrSubLoopData(6, aplngSubLoopIdx) & ")"
    dbSQL = dbSQL & "      , IsNull(D_請求個別.現下限金額        , 0)"
    dbSQL = dbSQL & "      , IsNull(D_請求個別.現上限金額        , 999999999)"
    dbSQL = dbSQL & "      , IsNull(D_請求個別.現固定金額        , 0)"
    dbSQL = dbSQL & "      , IsNull(D_請求個別.現請求下限額      , 0)"
    dbSQL = dbSQL & "      , IsNull(D_請求個別.新課金区分        , " & apstrSubLoopData(11, aplngSubLoopIdx) & ")"
    dbSQL = dbSQL & "      , IsNull(D_請求個別.新課金金額        , " & apstrSubLoopData(12, aplngSubLoopIdx) & ")"
    dbSQL = dbSQL & "      , IsNull(D_請求個別.新料率            , " & apstrSubLoopData(13, aplngSubLoopIdx) & ")"
    dbSQL = dbSQL & "      , IsNull(D_請求個別.新発注行課金単価  , " & apstrSubLoopData(14, aplngSubLoopIdx) & ")"
    dbSQL = dbSQL & "      , IsNull(D_請求個別.新FAX枚数課金単価 , " & apstrSubLoopData(15, aplngSubLoopIdx) & ")"
    dbSQL = dbSQL & "      , IsNull(D_請求個別.新下限金額        , 0)"
    dbSQL = dbSQL & "      , IsNull(D_請求個別.新上限金額        , 999999999)"
    dbSQL = dbSQL & "      , IsNull(D_請求個別.新固定金額        , 0)"
    dbSQL = dbSQL & "      , IsNull(D_請求個別.新請求下限額      , 0)"
    dbSQL = dbSQL & "      , M_企業仕入先.締日"
    dbSQL = dbSQL & "      , M_企業仕入先.企業CD"
    dbSQL = dbSQL & "      , " & apstrSubLoopData(P_CON_SUB_TENPO_CD, aplngSubLoopIdx) & " 営業所CD"
    dbSQL = dbSQL & "      , IsNull(D_請求個別.企業CD            , 0)"
    dbSQL = dbSQL & "      , IsNull(D_請求個別.現商品数課金単価  , " & apstrSubLoopData(P_CON_SUB_SAFETY_TANKA, aplngSubLoopIdx) & ")"
    dbSQL = dbSQL & "      , IsNull(D_請求個別.新商品数課金単価  , " & apstrSubLoopData(P_CON_SUB_SAFETY_TANKA_NEW, aplngSubLoopIdx) & ")"
    dbSQL = dbSQL & "      , IsNull(D_請求個別.現商品下限金額    , " & apstrSubLoopData(P_CON_SUB_SAFETY_LIMIT_LOW, aplngSubLoopIdx) & ")"
    dbSQL = dbSQL & "      , IsNull(D_請求個別.現商品上限金額    , " & apstrSubLoopData(P_CON_SUB_SAFETY_LIMIT_HIGH, aplngSubLoopIdx) & ")"
    dbSQL = dbSQL & "      , IsNull(D_請求個別.新商品下限金額    , " & apstrSubLoopData(P_CON_SUB_SAFETY_LIMIT_LOW_NEW, aplngSubLoopIdx) & ")"
    dbSQL = dbSQL & "      , IsNull(D_請求個別.新商品上限金額    , " & apstrSubLoopData(P_CON_SUB_SAFETY_LIMIT_HIGH_NEW, aplngSubLoopIdx) & ")"
    dbSQL = dbSQL & "      , IsNull(D_請求個別.現商品固定金額    , " & apstrSubLoopData(P_CON_SUB_SAFETY_FIX_NOW, aplngSubLoopIdx) & ")"
    dbSQL = dbSQL & "      , IsNull(D_請求個別.新商品固定金額    , " & apstrSubLoopData(P_CON_SUB_SAFETY_FIX_NEW, aplngSubLoopIdx) & ")"
    If apstrMainLoopData(P_CON_MAIN_KIGYO_KBN, apMainLoopIdx) <> apMainKigyoKbn Then
        '企業請求時の仕入先ﾃﾞｰﾀ取得時　前月再集計ﾌﾗｸﾞは1
        dbSQL = dbSQL & "      , 1"
    Else
        dbSQL = dbSQL & "      , ISNULL(WD_請求処理.前月再集計ﾌﾗｸﾞ, 1)"
    End If
    dbSQL = dbSQL & "      , M_企業.企業名称"
    dbSQL = dbSQL & "  FROM M_企業仕入先"
    dbSQL = dbSQL & "  LEFT JOIN"
    dbSQL = dbSQL & "       D_請求個別"
    dbSQL = dbSQL & "    ON M_企業仕入先.企業CD   = D_請求個別.業者企業CD"
    dbSQL = dbSQL & "   AND M_企業仕入先.仕入先CD = D_請求個別.企業CD"
    dbSQL = dbSQL & "  LEFT JOIN"
    dbSQL = dbSQL & "       M_企業"
    dbSQL = dbSQL & "    ON M_企業仕入先.企業CD = M_企業.企業CD"
    dbSQL = dbSQL & "  LEFT JOIN"
    dbSQL = dbSQL & "       (SELECT DISTINCT"
    dbSQL = dbSQL & "               請求先企業CD"
    dbSQL = dbSQL & "             , 企業CD"
    dbSQL = dbSQL & "             , 前月再集計ﾌﾗｸﾞ"
    dbSQL = dbSQL & "          FROM WD_請求処理"
    dbSQL = dbSQL & "         WHERE WD_請求処理.SESSIONID = '" & aptypeParam.strSessionId & "'"
    dbSQL = dbSQL & "           AND WD_請求処理.作成日時  = '" & aptypeParam.strSakuseiDate & "'"
    dbSQL = dbSQL & "       ) WD_請求処理"
    dbSQL = dbSQL & "    ON M_企業仕入先.仕入先CD = WD_請求処理.請求先企業CD"
    dbSQL = dbSQL & "   AND M_企業仕入先.企業CD   = WD_請求処理.企業CD"
    dbSQL = dbSQL & " WHERE M_企業仕入先.仕入先CD = " & apstrSubLoopData(P_CON_SUB_KIGYO_CD, aplngSubLoopIdx)
    If apstrSubLoopData(P_CON_SUB_TAIKIGYO_CD, aplngSubLoopIdx) <> 0 Then
        dbSQL = dbSQL & "  AND M_企業仕入先.企業CD = " & apstrSubLoopData(P_CON_SUB_TAIKIGYO_CD, aplngSubLoopIdx)
    ElseIf apstrMainLoopData(P_CON_MAIN_KIGYO_KBN, apMainLoopIdx) <> apMainKigyoKbn Then
        '企業請求時の仕入先ﾃﾞｰﾀ取得時　自企業分のみ
        dbSQL = dbSQL & "  AND M_企業仕入先.企業CD = " & apstrMainLoopData(P_CON_MAIN_KIGYO_CD, apMainLoopIdx)
    End If
    'SQL実行
    Select Case cDaoSel2Mem(dbSQL, apstrSyosaiLoopData())
        Case SQL_NG         '【ｴﾗｰ】
            Call asPutDBErrLog("afGetSiiresakiData", dbSQL)
            Exit Function
        Case SQL_DATA_NONE  '【ﾃﾞｰﾀなし】
            xblnExistLowKigyo = False
        Case SQL_SUCCESS    '【ﾃﾞｰﾀあり】
            xblnExistLowKigyo = True
    End Select
    
    '========== ログ出力 ==========
    If xblnExistLowKigyo Then
        Call asPutLog("afGetSiiresakiData", "　　取得下位企業数:" & UBound(apstrSyosaiLoopData, 2) + 1)
    Else
        Call asPutLog("afGetSiiresakiData", "　　取得下位企業数なし")
    End If
    
    
    '----------------------------------------------
    '　取得した下位企業ごとに課金ﾃﾞｰﾀ取得処理
    '----------------------------------------------
    If xblnExistLowKigyo Then
        
        '========== ログ出力 ==========
        Call asPutLog("afGetSiiresakiData", "下位企業別請求計算処理開始")
        
        '▼▼▼▼▼ 下位企業毎ﾙｰﾌﾟ処理 - ここから ▼▼▼▼▼
        For aplngSyosaiLoopIdx = 0 To UBound(apstrSyosaiLoopData, 2)
            
            '========== ログ出力 ==========
            Call asPutLog("afGetSiiresakiData", "下位企業CD:" & apstrSyosaiLoopData(P_CON_SYOSAI_KIGYO_CD, aplngSyosaiLoopIdx))
            
            '個別設定有無ﾌﾗｸﾞの設定(0：企業, 1：業者企業, 2：店舗)
            If apstrSubLoopData(P_CON_SUB_TENPO_CD, aplngSubLoopIdx) <> "0" Then
                apintKobetuFlg = 2
            ElseIf apstrSyosaiLoopData(23, aplngSyosaiLoopIdx) <> "0" Then
                apintKobetuFlg = 1
            End If
            
            '集約区分の設定(0:集約無し, 1:集約あり, -1:集約対象)
            dbSQL = " SELECT 企業CD"
            dbSQL = dbSQL & " FROM D_請求集約"
            dbSQL = dbSQL & " WHERE 企業CD=" & apstrSubLoopData(P_CON_SUB_KIGYO_CD, aplngSubLoopIdx)
            dbSQL = dbSQL & "   AND 店舗CD=" & apstrSubLoopData(P_CON_SUB_TENPO_CD, aplngSubLoopIdx)
            dbSQL = dbSQL & "   AND 企業区分=2"
            dbSQL = dbSQL & "   AND 集約企業CD=" & apstrSyosaiLoopData(P_CON_SYOSAI_KIGYO_CD, aplngSyosaiLoopIdx)
            Select Case cDaoSel2Mem(dbSQL, xTemp())
                Case SQL_NG         '【ｴﾗｰ】
                    Call asPutDBErrLog("afGetSiiresakiData", dbSQL)
                    Exit Function
                Case SQL_SUCCESS    '【ﾃﾞｰﾀあり】
                    apintSyuyakuKbn = 1
                Case SQL_DATA_NONE  '【ﾃﾞｰﾀなし】
                    dbSQL = " SELECT 企業CD"
                    dbSQL = dbSQL & " FROM D_請求集約"
                    dbSQL = dbSQL & " WHERE 企業CD=" & apstrSubLoopData(P_CON_SUB_KIGYO_CD, aplngSubLoopIdx)
                    dbSQL = dbSQL & "   AND 店舗CD<>" & apstrSubLoopData(P_CON_SUB_TENPO_CD, aplngSubLoopIdx)
                    dbSQL = dbSQL & "   AND 企業区分=2"
                    dbSQL = dbSQL & "   AND 集約企業CD=" & apstrSyosaiLoopData(P_CON_SYOSAI_KIGYO_CD, aplngSyosaiLoopIdx)
                    Select Case cDaoSel2Mem(dbSQL, xTemp())
                        Case SQL_NG         '【ｴﾗｰ】
                            Call asPutDBErrLog("afGetSiiresakiData", dbSQL)
                            Exit Function
                        Case SQL_SUCCESS    '【ﾃﾞｰﾀあり】
                            '企業請求時は計算しない
                            apintSyuyakuKbn = -1
                        Case SQL_DATA_NONE  '【ﾃﾞｰﾀなし】
                            apintSyuyakuKbn = 0
                    End Select
            End Select
            
            If apintSyuyakuKbn <> -1 Then
                dbSQL = " SELECT 企業CD"
                dbSQL = dbSQL & " FROM D_請求集約"
                dbSQL = dbSQL & " WHERE 企業CD=" & apstrSyosaiLoopData(P_CON_SYOSAI_KIGYO_CD, aplngSyosaiLoopIdx)
                dbSQL = dbSQL & "   AND 企業区分=3"
                dbSQL = dbSQL & "   AND 集約企業CD=" & apMainKigyoCd
                Select Case cDaoSel2Mem(dbSQL, xTemp())
                    Case SQL_NG         '【ｴﾗｰ】
                        Call asPutDBErrLog("afGetSiiresakiData", dbSQL)
                        Exit Function
                    Case SQL_SUCCESS    '【ﾃﾞｰﾀあり】
                        '企業請求時は計算しない
                        xblnExecCalc = apMainKigyoKbn <> CInt(apstrMainLoopData(P_CON_MAIN_KIGYO_KBN, apMainLoopIdx))
                    Case SQL_DATA_NONE
                        xblnExecCalc = True
                End Select
            Else
                xblnExecCalc = False
            End If
            
            If xblnExecCalc Then
                
                '課金情報ｾｯﾄ
                 Call asSetKakinData(apstrSyosaiLoopData, aplngSyosaiLoopIdx, true)
                
                '個別設定別処理
                If apintKobetuFlg = 1 Then
                    '個別設定(企業)の場合
                    apKobetsu_lngMoney_Meisai = 0
                    apKobetsu_lngMoney_Nebiki = 0
                    
                    Select Case apKakinInfo_intKakinKbn
                        Case G_CON_KAKIN_KBN_SAFETY_GOODS
                        'Case G_CON_KAKIN_KBN_SAFETY_GOODS, G_CON_KAKIN_KBN_FIX
                            '課金区分が商品数の場合、処理は何もしない
                        Case G_CON_KAKIN_KBN_MULTI
                            '課金区分が複合の場合
                            '課金ﾃﾞｰﾀ取得(固定)
                            If Not (afGetJisseki(G_CON_KAKIN_KBN_FIX)) Then
                                Call asPutLog("afGetSiiresakiData", "課金データ取得処理エラー")
                                Exit Function
                            End If
                            '課金ﾃﾞｰﾀ取得(通過金額)
                            If Not (afGetJisseki(G_CON_KAKIN_KBN_PASS)) Then
                                Call asPutLog("afGetSiiresakiData", "課金データ取得処理エラー")
                                Exit Function
                            End If
                            '課金ﾃﾞｰﾀ取得(発注行数)
                            If Not (afGetJisseki(G_CON_KAKIN_KBN_LINE)) Then
                                Call asPutLog("afGetSiiresakiData", "課金データ取得処理エラー")
                                Exit Function
                            End If
                            '課金ﾃﾞｰﾀ取得(FAX枚数)
                            If Not (afGetJisseki(G_CON_KAKIN_KBN_FAX)) Then
                                Call asPutLog("afGetSiiresakiData", "課金データ取得処理エラー")
                                Exit Function
                            End If
                        Case Else
                            'それ以外の場合、指定課金区分で計算を行う
                            If Not (afGetJisseki()) Then
                                Call asPutLog("afGetSiiresakiData", "課金データ取得処理エラー")
                                Exit Function
                            End If
                    End Select
                    
                    '個別の金額調整を行う
                    apKakinInfo_intKakinKbn = 1
                    apMeisai_strMeisaiNm = apstrSyosaiLoopData(P_CON_SYOSAI_KIGYO_NM, aplngSyosaiLoopIdx)
                    If (apKobetsu_lngMoney_Meisai < apKakinInfo_lngLimitLow_Aspit) And (apKobetsu_lngMoney_Meisai <> 0) Then
                        '個別請求額が下限より低い場合
                        apintChoseiKbn = 1
                        '========== ログ出力 ==========
                        Call asPutLog("afGetSiiresakiData", "【請求額→下限額】 請求額：" & apKobetsu_lngMoney_Meisai & ",下限額：" & apKakinInfo_lngLimitLow_Aspit)
                        '調整明細データ挿入
                        Call asSetMeisaiLineKobetsuTyousei(apstrSeikyuEigyo, apKakinInfo_lngLimitLow_Aspit)
                    End If
                    If (apKobetsu_lngMoney_Meisai > apKakinInfo_lngLimitHight_Aspit) And (apKakinInfo_lngLimitHight_Aspit <> 0) Then
                        '個別請求額が上限金額を超える場合
                        apKobetsu_lngMoney_Nebiki = -(apKobetsu_lngMoney_Meisai - apKakinInfo_lngLimitHight_Aspit)
                        apKobetsu_lngMoney_Nebiki_Sum = apKobetsu_lngMoney_Nebiki_Sum + apKobetsu_lngMoney_Nebiki
                        Call asPutLog("afGetSiiresakiData", "【値引】 請求額：" & apKobetsu_lngMoney_Meisai & ",上限額：" & apKakinInfo_lngLimitHight_Aspit & ",値引額：" & apKobetsu_lngMoney_Nebiki)
                        '調整明細データ挿入
                        Call asSetMeisaiLineKobetsuTyousei(apstrSeikyuEigyo, apKobetsu_lngMoney_Nebiki)
                    End If
                Else
                    Select Case apKakinInfo_intKakinKbn
                        Case G_CON_KAKIN_KBN_FIX, G_CON_KAKIN_KBN_SAFETY_GOODS
                            '課金区分が固定・商品数の場合、処理は何もしない
                        Case G_CON_KAKIN_KBN_MULTI
                            '課金区分が複合の場合、固定・商品数以外の課金区分で計算を行う
                            '課金ﾃﾞｰﾀ取得(通過金額)
                            If Not (afGetJisseki(G_CON_KAKIN_KBN_PASS)) Then
                                Call asPutErrLog("afGetSiiresakiData", "課金データ取得処理エラー")
                                Exit Function
                            End If
                            '課金ﾃﾞｰﾀ取得(発注行数)
                            If Not (afGetJisseki(G_CON_KAKIN_KBN_LINE)) Then
                                Call asPutErrLog("afGetSiiresakiData", "課金データ取得処理エラー")
                                Exit Function
                            End If
                            '課金ﾃﾞｰﾀ取得(FAX枚数)
                            If Not (afGetJisseki(G_CON_KAKIN_KBN_FAX)) Then
                                Call asPutErrLog("afGetSiiresakiData", "課金データ取得処理エラー")
                                Exit Function
                            End If
                        Case Else
                            'それ以外の場合、指定課金区分で計算を行う
                            If Not (afGetJisseki()) Then
                                Call asPutErrLog("afGetSiiresakiData", "課金データ取得処理エラー")
                                Exit Function
                            End If
                    End Select
                    
                End If
            Else
                '========== ログ出力 ==========
                Call asPutLog("afGetSiiresakiData", "処理無し")
            End If
            
        Next
        '▲▲▲▲▲ 下位企業毎ﾙｰﾌﾟ処理 - ここまで ▲▲▲▲▲
    End If
    
    
    '正常終了
    afGetSiiresakiData = True

End Function



Private Sub asSetKakinData(ByRef pArray() As String, ByVal pIdx As Integer, Optional vIsExistLowKigyo As Boolean = false)
'************************************************************************
'*  関数名　　: Private Sub asSetKakinData()
'*  版数　　　: 001
'*  機能概要　: 新現各項目値(課金区分等)のﾃﾞｰﾀをｾｯﾄ
'*  引数　　　: pArray:ｾｯﾄ内容格納配列
'*  　　　　　: vIsExistLowKigyo : true：下位企業別請求計算時 false：それ以外
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/12/23 Ver 001 版数を001とする  by toho大森
'*          　: 2005/10/25 Ver 002 請求下限額対応  by toho大森
'*          　: 2006/01/19 Ver 003 簡略化  by 山村
'*          　: 2006/01/18 Ver 001 初版  by 山村
'*          　: 2009/05/08 Ver 002 商品数課金区分を追加 by 鈴木
'*          　: Rev 25.1.20  V2A9-983 (食の安心リニューアル関連)ASPITからの請求における利用料計算機能追加 (s-1296) by 伊藤
'************************************************************************
    Dim xSeiDay As String

    '========== ログ出力 ==========
    Call asPutLog("asSetKakinData", "課金情報設定処理開始")
    
    '請求集計の対象期間の判断
    If apintZenkaiKbn = 0 Then    '今回
        xSeiDay = DateAdd("d", -1, DateAdd("m", 1, aptypeSeikyuInfo.strSimeFrom))
    Else                '前回
        '請求期間区分
        Select Case apstrDSeikyuMainMst(P_CON_MST_KIKAN_KBN, 0)
        Case 0      '毎月
            xSeiDay = DateAdd("d", -1, aptypeSeikyuInfo.strSimeFrom)
        Case 1      '半年
            xSeiDay = DateAdd("d", -1, DateAdd("m", -5, aptypeSeikyuInfo.strSimeFrom))
        Case 2      '一年
            xSeiDay = DateAdd("d", -1, DateAdd("m", -11, aptypeSeikyuInfo.strSimeFrom))
        End Select
    End If
       
    If xSeiDay < pArray(1, pIdx) Then
        '締年月 + 末日 < 新課金開始日 ⇒ 現
        apKakinInfo_intKakinKbn = pArray(2, pIdx)           '課金区分
        apKakinInfo_lngKakingaku = pArray(3, pIdx)          '課金金額
        apKakinInfo_varRate = pArray(4, pIdx)               '料率
        apKakinInfo_lngTanka_Line = pArray(5, pIdx)         '発注行課金単価
        apKakinInfo_lngTanka_Fax = pArray(6, pIdx)          'FAX枚数課金単価
        apKakinInfo_lngLimitLow_Aspit = pArray(7, pIdx)     '下限金額
        apKakinInfo_lngLimitHight_Aspit = pArray(8, pIdx)   '上限金額
        apKakinInfo_lngMoneyKotei = pArray(9, pIdx)         '固定金額
        apKakinInfo_lngLimitLow_Seikyu = pArray(10, pIdx)   '請求下限額：追加
        apKakinInfo_lngTanka_Goods = pArray(24, pIdx)       '商品数課金単価
        apKakinInfo_lngLimitLow_Safety = pArray(26, pIdx)   '商品数下限金額
        apKakinInfo_lngLimitHigh_Safety = pArray(27, pIdx)  '商品数上限金額
        apKakinInfo_lngSafetyBase = pArray(30, pIdx)        '食の安心情報の基本料
        If apMainKigyoKbn = 2 And Not vIsExistLowKigyo Then
            apKakinInfo_intIsRyokinTaikei = pArray(33, pIdx)    '新料金体系ﾌﾗｸﾞ
            apKakinInfo_lngJisha_Riyoryo = pArray(34, pIdx)     '自社管理食材数利用料
            apKakinInfo_lngJisha_Tanka = pArray(35, pIdx)       '自社管理食材数課金単価
            apKakinInfo_lngJisha_LimitHight = pArray(36, pIdx)  '自社管理食材数上限金額
            apKakinInfo_lngKanren_Riyoryo = pArray(37, pIdx)     '関連付け商品数利用料
            apKakinInfo_lngKanren_Tanka = pArray(38, pIdx)      '関連付け商品数課金単価
            apKakinInfo_lngKanren_LimitHight = pArray(39, pIdx) '関連付け商品数上限金額
        End If
    Else
        '締年月 + 末日 >= 新課金開始日 ⇒ 新課金区分
        apKakinInfo_intKakinKbn = pArray(11, pIdx)          '課金区分
        apKakinInfo_lngKakingaku = pArray(12, pIdx)         '課金金額
        apKakinInfo_varRate = pArray(13, pIdx)              '料率
        apKakinInfo_lngTanka_Line = pArray(14, pIdx)        '発注行課金単価
        apKakinInfo_lngTanka_Fax = pArray(15, pIdx)         'FAX枚数課金単価
        apKakinInfo_lngLimitLow_Aspit = pArray(16, pIdx)    '下限金額
        apKakinInfo_lngLimitHight_Aspit = pArray(17, pIdx)  '上限金額
        apKakinInfo_lngMoneyKotei = pArray(18, pIdx)        '固定金額
        apKakinInfo_lngLimitLow_Seikyu = pArray(19, pIdx)   '請求下限額：追加
        apKakinInfo_lngTanka_Goods = pArray(25, pIdx)       '商品数課金単価
        apKakinInfo_lngLimitLow_Safety = pArray(28, pIdx)   '商品数下限金額
        apKakinInfo_lngLimitHigh_Safety = pArray(29, pIdx)  '商品数上限金額
        apKakinInfo_lngSafetyBase = pArray(31, pIdx)        '食の安心情報の基本料
        If apMainKigyoKbn = 2 And Not vIsExistLowKigyo Then
            apKakinInfo_intIsRyokinTaikei = pArray(40, pIdx)    '新料金体系ﾌﾗｸﾞ
            apKakinInfo_lngJisha_Riyoryo = pArray(41, pIdx)     '自社管理食材数利用料
            apKakinInfo_lngJisha_Tanka = pArray(42, pIdx)       '自社管理食材数課金単価
            apKakinInfo_lngJisha_LimitHight = pArray(43, pIdx)  '自社管理食材数上限金額
            apKakinInfo_lngKanren_Riyoryo = pArray(44, pIdx)     '関連付け商品数利用料
            apKakinInfo_lngKanren_Tanka = pArray(45, pIdx)      '関連付け商品数課金単価
            apKakinInfo_lngKanren_LimitHight = pArray(46, pIdx) '関連付け商品数上限金額
        End If
    End If
    
    '========== ログ出力 ==========
    Call asPutLog("asSetKakinData", "　　課金区分       :" & apKakinInfo_intKakinKbn)
    Select Case apKakinInfo_intKakinKbn
        Case G_CON_KAKIN_KBN_UNIFORM
            Call asPutLog("asSetKakinData", "　　課金金額       :" & apKakinInfo_lngKakingaku)
            Call asPutLog("asSetKakinData", "　　下限金額       :" & apKakinInfo_lngLimitLow_Aspit)
            Call asPutLog("asSetKakinData", "　　上限金額       :" & apKakinInfo_lngLimitHight_Aspit)
        Case G_CON_KAKIN_KBN_FIX
            Call asPutLog("asSetKakinData", "　　固定金額       :" & apKakinInfo_lngMoneyKotei)
            Call asPutLog("asSetKakinData", "　　下限金額       :" & apKakinInfo_lngLimitLow_Aspit)
            Call asPutLog("asSetKakinData", "　　上限金額       :" & apKakinInfo_lngLimitHight_Aspit)
        Case G_CON_KAKIN_KBN_PASS
            Call asPutLog("asSetKakinData", "　　料率           :" & apKakinInfo_varRate)
            Call asPutLog("asSetKakinData", "　　請求下限額     :" & apKakinInfo_lngLimitLow_Seikyu)
            Call asPutLog("asSetKakinData", "　　下限金額       :" & apKakinInfo_lngLimitLow_Aspit)
            Call asPutLog("asSetKakinData", "　　上限金額       :" & apKakinInfo_lngLimitHight_Aspit)
        Case G_CON_KAKIN_KBN_LINE
            Call asPutLog("asSetKakinData", "　　発注行課金単価 :" & apKakinInfo_lngTanka_Line)
            Call asPutLog("asSetKakinData", "　　下限金額       :" & apKakinInfo_lngLimitLow_Aspit)
            Call asPutLog("asSetKakinData", "　　上限金額       :" & apKakinInfo_lngLimitHight_Aspit)
        Case G_CON_KAKIN_KBN_FAX
            Call asPutLog("asSetKakinData", "　　FAX枚数課金単価:" & apKakinInfo_lngTanka_Fax)
            Call asPutLog("asSetKakinData", "　　下限金額       :" & apKakinInfo_lngLimitLow_Aspit)
            Call asPutLog("asSetKakinData", "　　上限金額       :" & apKakinInfo_lngLimitHight_Aspit)
        Case G_CON_KAKIN_KBN_SAFETY_GOODS
            If apKakinInfo_intIsRyokinTaikei And Not vIsExistLowKigyo Then
                Call asPutLog("asSetKakinData", "　　自社管理食材数利用料:" & apKakinInfo_lngJisha_Riyoryo)
                Call asPutLog("asSetKakinData", "　　自社管理食材数課金単価:" & apKakinInfo_lngJisha_Tanka)
                Call asPutLog("asSetKakinData", "　　自社管理食材数上限金額:" & apKakinInfo_lngJisha_LimitHight)
                Call asPutLog("asSetKakinData", "　　関連付け商品数利用料:" & apKakinInfo_lngKanren_Riyoryo)
                Call asPutLog("asSetKakinData", "　　関連付け商品数課金単価:" & apKakinInfo_lngKanren_Tanka)
                Call asPutLog("asSetKakinData", "　　関連付け商品数上限金額:" & apKakinInfo_lngKanren_LimitHight)
            Else
                Call asPutLog("asSetKakinData", "　　商品数課金単価 :" & apKakinInfo_lngTanka_Goods)
                Call asPutLog("asSetKakinData", "　　商品数固定金額 :" & apKakinInfo_lngSafetyBase)
                Call asPutLog("asSetKakinData", "　　商品数下限金額 :" & apKakinInfo_lngLimitLow_Safety)
                Call asPutLog("asSetKakinData", "　　商品数上限金額 :" & apKakinInfo_lngLimitHigh_Safety)
            End If
        Case G_CON_KAKIN_KBN_MULTI
            Call asPutLog("asSetKakinData", "　　課金金額       :" & apKakinInfo_lngKakingaku)
            Call asPutLog("asSetKakinData", "　　固定金額       :" & apKakinInfo_lngMoneyKotei)
            Call asPutLog("asSetKakinData", "　　料率           :" & apKakinInfo_varRate)
            Call asPutLog("asSetKakinData", "　　発注行課金単価 :" & apKakinInfo_lngTanka_Line)
            Call asPutLog("asSetKakinData", "　　FAX枚数課金単価:" & apKakinInfo_lngTanka_Fax)
            Call asPutLog("asSetKakinData", "　　請求下限額     :" & apKakinInfo_lngLimitLow_Seikyu)
            Call asPutLog("asSetKakinData", "　　下限金額       :" & apKakinInfo_lngLimitLow_Aspit)
            Call asPutLog("asSetKakinData", "　　上限金額       :" & apKakinInfo_lngLimitHight_Aspit)
            If apKakinInfo_intIsRyokinTaikei And Not vIsExistLowKigyo Then
                Call asPutLog("asSetKakinData", "　　自社管理食材数利用料:" & apKakinInfo_lngJisha_Riyoryo)
                Call asPutLog("asSetKakinData", "　　自社管理食材数課金単価:" & apKakinInfo_lngJisha_Tanka)
                Call asPutLog("asSetKakinData", "　　自社管理食材数上限金額:" & apKakinInfo_lngJisha_LimitHight)
                Call asPutLog("asSetKakinData", "　　関連付け商品数利用料:" & apKakinInfo_lngKanren_Riyoryo)
                Call asPutLog("asSetKakinData", "　　関連付け商品数課金単価:" & apKakinInfo_lngKanren_Tanka)
                Call asPutLog("asSetKakinData", "　　関連付け商品数上限金額:" & apKakinInfo_lngKanren_LimitHight)
            Else
                Call asPutLog("asSetKakinData", "　　商品数課金単価 :" & apKakinInfo_lngTanka_Goods)
                Call asPutLog("asSetKakinData", "　　商品数固定金額 :" & apKakinInfo_lngSafetyBase)
                Call asPutLog("asSetKakinData", "　　商品数下限金額 :" & apKakinInfo_lngLimitLow_Safety)
                Call asPutLog("asSetKakinData", "　　商品数上限金額 :" & apKakinInfo_lngLimitHigh_Safety)
            End If
    End Select
    
End Sub

Private Function afGetJisseki(Optional vintKakinKbn As Integer = 0, Optional vintShohinKbn AS Integer = 0) As Boolean
'************************************************************************
'*  関数名　　: Private Function afGetJisseki() AS Boolean
'*  版数　　　: 001
'*  機能概要　: 企業CD別に集計(仕入先請求機能)
'*  引数　　　: vintKakinKbn : 課金区分(省略時は現在メイン変数に設定されている値を使用する)
'*  　　　　　: vintShohinKbn : 新料金体系商品数区分(1：自社管理食材数 2：関連付け商品数)
'*  戻り値　　: True : 成功  False : 失敗
'*  備考　　　:
'*  更新履歴　: 2004/12/23 Ver 001 版数を001とする  by toho大森
'*          　: 2005/02/25 Ver 002 伝票合計金額計上不具合を修正  by toho大森
'*          　: 2005/05/17 Ver 003 個別請求の場合、複数計上される不具合を修正  by toho大森
'*          　: 2006/01/19 Ver 004 対象期間を都度求めるよう修正  by 山村
'*            : 2009/05/08 Ver 005 商品数による課金区分を追加
'*            :                    取引先請求時、下位企業毎の前月再計算フラグ処理を追加 by 鈴木
'*            : Rev 19.9.24  No.18_015 軽減税率対応(s-57)・afGetPassMoney()の引数修正 by 吉村
'*            : Rev 25.1.20  V2A9-983 (食の安心リニューアル関連)ASPITからの請求における利用料計算機能追加 (s-1296) by 伊藤
'*            : Rev 25.4.30  V2A9-983 (食の安心リニューアル関連)ASPITからの請求における利用料計算機能追加 (s-1296) by 伊藤
'************************************************************************
    Dim xMeisaiNum  As Long     '明細数
    Dim xintResult  As Integer  '結果フラグ
    Dim xintEscape  As Integer
    Dim xSystemFlg As Integer   'ｼｽﾃﾑ明細出力ﾌﾗｸﾞ
    
On Error GoTo Err_Proc

    afGetJisseki = False
    
    '引数の課金区分をセット
    xintEscape = apKakinInfo_intKakinKbn
    If vintKakinKbn <> 0 Then
        apKakinInfo_intKakinKbn = vintKakinKbn
    End If
    
    '========== ログ出力 ==========
    Call asPutLog("afGetJisseki", "明細額算出処理開始")
    Call asPutLog("afGetJisseki", "　　処理課金区分:" & apKakinInfo_intKakinKbn)
    If (apKakinInfo_intKakinKbn >= 2) And (apMainKigyoKbn = 2) And (apKakinInfo_intKakinKbn <> 5) And (apKakinInfo_intKakinKbn <> 6) And (apKakinInfo_intKakinKbn <> 7) Then
        '仕入先請求で対企業の請求区分の場合
        Call asPutLog("afGetJisseki", "　　対企業CD    :" & apstrSyosaiLoopData(P_CON_SUB_TAIKIGYO_CD, aplngSyosaiLoopIdx))
        Call csGetGetudoDate(apstrMainLoopData(P_CON_MAIN_SHIME_MONTH, apMainLoopIdx), CInt(apstrSyosaiLoopData(P_CON_SYOSAI_SHIME_DAY, aplngSyosaiLoopIdx)), 1, apMeisai_strSeikyuKikan_From, apMeisai_strSeikyuKikan_To)
    Else
        'それ以外の場合
        apMeisai_strSeikyuKikan_From = aptypeSeikyuInfo.strSimeFrom
        apMeisai_strSeikyuKikan_To = aptypeSeikyuInfo.strSimeTo
    End If
    
    
    '----------------------------------------------
    '　請求計算の対象期間を設定
    '----------------------------------------------
    If apintZenkaiKbn = 0 Then
    '◆今回
        Select Case CInt(apstrDSeikyuMainMst(P_CON_MST_KIKAN_KBN, 0))
            Case 0      '請求期間区分が毎月
            Case 1      '請求期間区分が半年
                apMeisai_strSeikyuKikan_From = Format(DateAdd("m", -6, DateAdd("d", 1, apMeisai_strSeikyuKikan_To)), "YYYY/MM/DD")
            Case 2      '請求期間区分が一年
                apMeisai_strSeikyuKikan_From = Format(DateAdd("m", -12, DateAdd("d", 1, apMeisai_strSeikyuKikan_To)), "YYYY/MM/DD")
        End Select
    Else
        '◆前回
        Select Case CInt(apstrDSeikyuMainMst(P_CON_MST_KIKAN_KBN, 0))
        Case 0      '請求期間区分が毎月
            apMeisai_strSeikyuKikan_To = Format(DateAdd("d", -1, apMeisai_strSeikyuKikan_From), "YYYY/MM/DD")
            apMeisai_strSeikyuKikan_From = Format(DateAdd("m", -1, apMeisai_strSeikyuKikan_From), "YYYY/MM/DD")
        Case 1      '請求期間区分が半年
            apMeisai_strSeikyuKikan_From = Format(DateAdd("m", -12, DateAdd("d", 1, apMeisai_strSeikyuKikan_To)), "YYYY/MM/DD")
            apMeisai_strSeikyuKikan_To = Format(DateAdd("d", -1, DateAdd("m", -6, DateAdd("d", 1, apMeisai_strSeikyuKikan_To))), "YYYY/MM/DD")
        Case 2      '請求期間区分が一年(今回＝11ヶ月前の更に12ヶ月前)
            apMeisai_strSeikyuKikan_From = Format(DateAdd("m", -24, DateAdd("d", 1, apMeisai_strSeikyuKikan_To)), "YYYY/MM/DD")
            apMeisai_strSeikyuKikan_To = Format(DateAdd("d", -1, DateAdd("m", -12, DateAdd("d", 1, apMeisai_strSeikyuKikan_To))), "YYYY/MM/DD")
        End Select
    End If
    If apstrDSeikyuMainMst(P_CON_MST_KEIYAKU_STA_D, 0) <> "" And apstrDSeikyuMainMst(P_CON_MST_KEIYAKU_STA_D, 0) > apMeisai_strSeikyuKikan_From Then
        apMeisai_strSeikyuKikan_From = apstrDSeikyuMainMst(P_CON_MST_KEIYAKU_STA_D, 0)
    End If
    '終了日(apMeisai_strSeikyuKikan_To)がセット済みで締年月末日と相違する場合、終了日をセット
    If apstrDSeikyuMainMst(P_CON_MST_KEIYAKU_END_D, 0) <> "" And apstrDSeikyuMainMst(P_CON_MST_KEIYAKU_END_D, 0) < apMeisai_strSeikyuKikan_To Then
        apMeisai_strSeikyuKikan_To = apstrDSeikyuMainMst(P_CON_MST_KEIYAKU_END_D, 0)
    End If
    apMeisai_strSeikyuKikan_From_Temp = apMeisai_strSeikyuKikan_From
    apMeisai_strSeikyuKikan_To_Temp = apMeisai_strSeikyuKikan_To
    
    
    '----------------------------------------------
    '　前月再計算を行わない場合、前回再集計データを取得する
    '----------------------------------------------
    If (apMainKigyoKbn = KBN_TORIHIKISAKI) _
        And (apZenRireki_varSeikyuNo <> "") _
        And (apintZenkaiKbn = 1) _
        And (apKakinInfo_intKakinKbn <> G_CON_KAKIN_KBN_UNIFORM) _
        And (apKakinInfo_intKakinKbn <> G_CON_KAKIN_KBN_FIX) _
        And (apKakinInfo_intKakinKbn <> G_CON_KAKIN_KBN_SAFETY_GOODS) _
        And (apKakinInfo_intKakinKbn <> G_CON_KAKIN_KBN_SAFETY_FIX) Then
        '取引先請求かつ、前回請求データが存在するかつ、前月計算かつ、変動要素のある課金区分の場合
        
        If (apstrSyosaiLoopData(P_CON_SYOSAI_FLG_ZENGETSU_CALC, aplngSyosaiLoopIdx) <> 1) Then
            
            Call asPutLog("afGetJisseki", "前月データ取得処理開始")
            
            '前月再計算ﾌﾗｸﾞが立っていない場合
            Dim xstrMeisaiGaku As String
            Dim xstrSeikyuGaku As String
            
            Select Case afGetZengetsuMeisai(apZenRireki_varSeikyuNo _
                                        , apKakinInfo_intKakinKbn _
                                        , apstrSyosaiLoopData(P_CON_SYOSAI_KIGYO_CD, aplngSyosaiLoopIdx) _
                                        , apstrSubLoopData(P_CON_SUB_TENPO_CD, aplngSubLoopIdx) _
                                        , xstrMeisaiGaku, xstrSeikyuGaku)
                Case SQL_SUCCESS    '【ﾃﾞｰﾀあり】
                    apMeisai_lngJKigyoCd = apstrSyosaiLoopData(P_CON_SYOSAI_SHIRE_CD, aplngSyosaiLoopIdx)       '自企業CDをｾｯﾄ
                    apMeisai_lngTenpoCd = apstrSyosaiLoopData(P_CON_SYOSAI_EIGYO_CD, aplngSyosaiLoopIdx)        '店舗CDをｾｯﾄ
                    apMeisai_lngKigyoCd = apstrSyosaiLoopData(P_CON_SYOSAI_KIGYO_CD, aplngSyosaiLoopIdx)        '対企業CDをｾｯﾄ
                    apMeisai_strMeisaiNm = afGetKigyouName(3, CStr(apMeisai_lngKigyoCd))
                    apKobetsu_lngMoney_Meisai = apKobetsu_lngMoney_Meisai + CLng(xstrSeikyuGaku)
                    Call asSetMeisaiLine(apstrSeikyuEigyo, xstrMeisaiGaku, xstrSeikyuGaku, 0)
                    Call asPutLog("afGetJisseki", "　　指定課金区分の前月明細金額:" & xstrMeisaiGaku)
                    Call asPutLog("afGetJisseki", "　　指定課金区分の前月請求金額:" & xstrSeikyuGaku)
                Case SQL_DATA_NONE  '【ﾃﾞｰﾀなし】
                    Call asPutLog("afGetJisseki", "前月データ取得なし")
                Case SQL_NG         '【ｴﾗｰ】
                    Call asPutDBErrLog("afGetJisseki", dbSQL)
                    Exit Function
            End Select
            
            '★ 正常終了で処理を抜ける ★
            afGetJisseki = True
            apKakinInfo_intKakinKbn = xintEscape
            Exit Function
            
        End If
    End If
    
    '----------------------------------------------
    '　課金区分別に明細データの取得処理を行う
    '----------------------------------------------
    Select Case apKakinInfo_intKakinKbn
        Case G_CON_KAKIN_KBN_PASS
            '【2:基本(取引先時)】 ⇒ 通過金額取得
            
            '最終買掛締日を取得
            If apRireki_intKaikakeFlg = 1 Then
                Dim xLastShimeDate As String
                xintResult = afGetLastKaikejimeDate(apstrSyosaiLoopData(P_CON_SYOSAI_KIGYO_CD, aplngSyosaiLoopIdx) _
                                                , apstrSyosaiLoopData(P_CON_SYOSAI_SHIRE_CD, aplngSyosaiLoopIdx) _
                                                , xLastShimeDate)
                If xintResult Then
                    If xLastShimeDate < apMeisai_strSeikyuKikan_To Then
                        '最終買掛締日 < 請求対象期間(TO)の場合、買掛締ﾌﾗｸﾞを立てない
                        apRireki_intKaikakeFlg = 0
                    End If
                End If
            End If
            
            '通過金額取得
            xintResult = afGetPassMoney(CStr(apRireki_varSeikyuNo) _
                                    , apintZenkaiKbn _
                                    , apstrMainLoopData(P_CON_MAIN_KIGYO_KBN, apMainLoopIdx) _
                                    , apintSyuyakuKbn _
                                    , apstrReducedTaxRateStartDate _
                                    , apstrSyosaiLoopData(P_CON_SYOSAI_KIGYO_CD, aplngSyosaiLoopIdx) _
                                    , apstrSyosaiLoopData(P_CON_SYOSAI_SHIRE_CD, aplngSyosaiLoopIdx) _
                                    , apstrSyosaiLoopData(P_CON_SYOSAI_EIGYO_CD, aplngSyosaiLoopIdx) _
                                    , apstrMainLoopData(P_CON_MAIN_KIGYO_CD, apMainLoopIdx) _
                                    , apstrMainLoopData(P_CON_MAIN_TENPO_CD, apMainLoopIdx) _
                                    , apMeisai_strSeikyuKikan_From, apMeisai_strSeikyuKikan_To _
                                    , apstrUpdateTime _
                                    , xMeisaiNum)
            Select Case xintResult
                Case SQL_DATA_NONE  '【ﾃﾞｰﾀなし】
                    '★ 正常終了で処理を抜ける ★
                    afGetJisseki = True
                    apKakinInfo_intKakinKbn = xintEscape
                    apKakinInfo_lngBkypTuukasagaku = xMeisaiNum  'データ無し時はクリア
                    Exit Function
                Case SQL_NG         '【ｴﾗｰ】
                    Call asPutLog("afGetJisseki", "通過金額取得処理失敗")
                    Exit Function
            End Select
            
    
        Case G_CON_KAKIN_KBN_LINE, G_CON_KAKIN_KBN_FAX
            '【3:行数(取引先時)】,【4:FAX(取引先時)】 ⇒ 明細数取得
            xintResult = afGetFaxOrLineNum(apKakinInfo_intKakinKbn _
                                , apstrMainLoopData(P_CON_MAIN_KIGYO_KBN, apMainLoopIdx) _
                                , apintSyuyakuKbn _
                                , apstrSyosaiLoopData(P_CON_SYOSAI_KIGYO_CD, aplngSyosaiLoopIdx) _
                                , apstrSyosaiLoopData(P_CON_SYOSAI_SHIRE_CD, aplngSyosaiLoopIdx) _
                                , apstrSyosaiLoopData(P_CON_SYOSAI_EIGYO_CD, aplngSyosaiLoopIdx) _
                                , apstrMainLoopData(P_CON_MAIN_KIGYO_CD, apMainLoopIdx) _
                                , apstrMainLoopData(P_CON_MAIN_TENPO_CD, apMainLoopIdx) _
                                , apMeisai_strSeikyuKikan_From, apMeisai_strSeikyuKikan_To, xMeisaiNum)
            Select Case xintResult
                Case SQL_DATA_NONE  '【ﾃﾞｰﾀなし】
                    '★ 正常終了で処理を抜ける ★
                    afGetJisseki = True
                    apKakinInfo_intKakinKbn = xintEscape
                    Exit Function
                Case SQL_NG         '【ｴﾗｰ】
                    Call asPutLog("afGetJisseki", "明細数取得処理失敗")
                    Exit Function
            End Select
        
        Case G_CON_KAKIN_KBN_SAFETY_GOODS
            '【5:食の安全情報の商品数(取引先・メーカー時)】 ⇒ 商品数取得
            If apKakinInfo_intIsRyokinTaikei Then
                Select Case vintShohinKbn
                    Case G_CON_SHOHIN_KBN_JISHA
                        If apKakinInfo_lngJisha_Tanka = 0 And apKakinInfo_lngJisha_LimitHight = 0 Then
                            '自社管理食材数固定金額の場合
                            xMeisaiNum = 0
                        Else
                            '自社管理食材数取得 
                            xintResult = afGetJishaGoodsNum(apstrSubLoopData(P_CON_SUB_KIGYO_CD, aplngSubLoopIdx), aptypeSeikyuInfo.strSimeTo, xMeisaiNum)
                            Select Case xintResult
                                Case SQL_DATA_NONE  '【ﾃﾞｰﾀなし】
                                    '★ 正常終了で処理を抜ける ★
                                    afGetJisseki = True
                                    apKakinInfo_intKakinKbn = xintEscape
                                    Exit Function
                                Case SQL_NG         '【ｴﾗｰ】
                                    Call asPutLog("afGetJisseki", "自社管理食材数取得処理失敗")
                                    Exit Function
                            End Select
                        End If
                        
                    Case G_CON_SHOHIN_KBN_KANREN
                        If apKakinInfo_lngKanren_Tanka = 0 And apKakinInfo_lngKanren_LimitHight = 0 Then
                            '関連付け商品数固定金額の場合
                            xMeisaiNum = 0
                        Else
                            '関連付け商品数取得
                            xintResult = afGetKanrenGoodsNum(apstrSubLoopData(P_CON_SUB_KIGYO_CD, aplngSubLoopIdx), aptypeSeikyuInfo.strSimeTo, xMeisaiNum)
                            Select Case xintResult
                                Case SQL_DATA_NONE  '【ﾃﾞｰﾀなし】
                                    '★ 正常終了で処理を抜ける ★
                                    afGetJisseki = True
                                    apKakinInfo_intKakinKbn = xintEscape
                                    Exit Function
                                Case SQL_NG         '【ｴﾗｰ】
                                    Call asPutLog("afGetJisseki", "関連付け商品数取得処理失敗")
                                    Exit Function
                            End Select
                        End If
                End Select
            Else
                xintResult = afGetGoodsNum(apMainKigyoKbn _
                                        , apstrSubLoopData(P_CON_SUB_KIGYO_CD, aplngSubLoopIdx) _
                                        , apMeisai_strSeikyuKikan_From, apMeisai_strSeikyuKikan_To, xMeisaiNum)
                Select Case xintResult
                    Case SQL_DATA_NONE  '【ﾃﾞｰﾀなし】
                        '★ 正常終了で処理を抜ける ★
                        afGetJisseki = True
                        apKakinInfo_intKakinKbn = xintEscape
                        Exit Function
                    Case SQL_NG         '【ｴﾗｰ】
                        Call asPutLog("afGetJisseki", "商品数取得処理失敗")
                        Exit Function
                End Select
            End If
        
        Case Else
            xMeisaiNum = 0
    End Select
    
    
    '----------------------------------------------
    '　課金区分別にデータセット処理を行う
    '----------------------------------------------
    Select Case apKakinInfo_intKakinKbn
        Case G_CON_KAKIN_KBN_UNIFORM
            '【一律(企業時のみ)】
            apMeisai_lngJKigyoCd = apstrSubLoopData(P_CON_SUB_KIGYO_CD, aplngSubLoopIdx)      '自企業CDをｾｯﾄ
            apMeisai_lngTenpoCd = apstrSubLoopData(P_CON_SUB_TENPO_CD, aplngSubLoopIdx)         '店舗CDをｾｯﾄ
            If (apMeisai_lngJKigyoCd = apMainKigyoCd) And (apMeisai_lngTenpoCd = 0) Then
                apMeisai_strMeisaiNm = "課金額"    '明細名称をｾｯﾄ
            Else
                If apMeisai_lngTenpoCd = 0 Then
                    apMeisai_strMeisaiNm = "【" & afGetKigyouName(3, apstrSubLoopData(P_CON_SUB_KIGYO_CD, aplngSubLoopIdx)) & "　分】"
                Else
                    apMeisai_strMeisaiNm = "【" & apstrSubLoopData(P_CON_SUB_MEISYO, aplngSubLoopIdx) & "　分】"
                    xSystemFlg = 1 'apstrSubLoopData(P_CON_SUB_TAIKIGYO_CD, aplngSubLoopIdx)  '明細出力確認
                End If
            End If
            
        Case G_CON_KAKIN_KBN_FIX, G_CON_KAKIN_KBN_SAFETY_FIX_MAKER
            '【固定(取引先・メーカー)】
            apMeisai_strMeisaiNm = "基本料金"
            Select Case apMainKigyoKbn
                Case 6      'メーカー
                    apMeisai_lngJKigyoCd = apstrSubLoopData(P_CON_SUB_KIGYO_CD, aplngSubLoopIdx)              '企業CDをｾｯﾄ
                    apMeisai_lngTenpoCd = apstrSubLoopData(P_CON_SUB_TENPO_CD, aplngSubLoopIdx)                 '店舗CDをｾｯﾄ
                Case Else   '仕入先
                    If apintEigyoKakinKbn <> 1 Then
                        apMeisai_lngJKigyoCd = apstrSyosaiLoopData(P_CON_SYOSAI_SHIRE_CD, aplngSyosaiLoopIdx)   '自企業CDをｾｯﾄ
                        apMeisai_lngTenpoCd = apstrSyosaiLoopData(P_CON_SYOSAI_EIGYO_CD, aplngSyosaiLoopIdx)    '店舗CDをｾｯﾄ
                        apMeisai_lngKigyoCd = apstrSyosaiLoopData(P_CON_SYOSAI_KIGYO_CD, aplngSyosaiLoopIdx)    '対企業CDをｾｯﾄ
                        If apstrMainLoopData(P_CON_MAIN_KIGYO_CD, apMainLoopIdx) <> apMainKigyoCd Or apstrMainLoopData(P_CON_MAIN_KIGYO_KBN, apMainLoopIdx) <> apMainKigyoKbn Then
                            apMeisai_strMeisaiNm = "【" & afGetKigyouName(2, apstrSubLoopData(P_CON_SUB_KIGYO_CD, aplngSubLoopIdx)) & "　分】:基本料金"      '明細名称をｾｯﾄ
                        End If
                    Else
                        apMeisai_lngJKigyoCd = apstrSubLoopData(P_CON_SUB_KIGYO_CD, aplngSubLoopIdx)          '自企業CDをｾｯﾄ
                        apMeisai_lngTenpoCd = apstrSubLoopData(P_CON_SUB_TENPO_CD, aplngSubLoopIdx)             '店舗CDをｾｯﾄ
                        apMeisai_lngKigyoCd = 0
                    End If
            End Select
            If apstrSubLoopData(P_CON_SUB_TENPO_CD, aplngSubLoopIdx) <> "0" And apstrSubLoopData(P_CON_SUB_TENPO_CD, aplngSubLoopIdx) <> apMainTenpoCd Then
                'apMeisai_strMeisaiNm = "【" & apstrSubLoopData(P_CON_SUB_MEISYO, aplngSubLoopIdx) & "　分】"
                apMeisai_strMeisaiNm = "基本料金"
            End If
            
        Case G_CON_KAKIN_KBN_PASS, G_CON_KAKIN_KBN_LINE, G_CON_KAKIN_KBN_FAX
            '【基本(取引先時)】,【行数(取引先時)】,【FAX(取引先時)】
            apMeisai_lngJKigyoCd = apstrSyosaiLoopData(P_CON_SYOSAI_SHIRE_CD, aplngSyosaiLoopIdx)       '自企業CDをｾｯﾄ
            apMeisai_lngTenpoCd = apstrSyosaiLoopData(P_CON_SYOSAI_EIGYO_CD, aplngSyosaiLoopIdx)        '店舗CDをｾｯﾄ
            apMeisai_lngKigyoCd = apstrSyosaiLoopData(P_CON_SYOSAI_KIGYO_CD, aplngSyosaiLoopIdx)        '対企業CDをｾｯﾄ
            apMeisai_strMeisaiNm = afGetKigyouName(3, CStr(apMeisai_lngKigyoCd))
            
        Case G_CON_KAKIN_KBN_SAFETY_GOODS
            '【食の安心情報の商品数(取引先・メーカー時)】
            Select Case apMainKigyoKbn
                Case 6      'ﾒｰｶｰ
                    apMeisai_lngJKigyoCd = apstrSubLoopData(P_CON_SUB_KIGYO_CD, aplngSubLoopIdx)      '自企業CDをｾｯﾄ
                    apMeisai_lngTenpoCd = apstrSubLoopData(P_CON_SUB_TENPO_CD, aplngSubLoopIdx)         '店舗CDをｾｯﾄ
                    apMeisai_strMeisaiNm = "商品数"
                Case 2      '仕入先
                    If apintEigyoKakinKbn = 5 Then
                        apMeisai_lngJKigyoCd = apstrSubLoopData(P_CON_SUB_KIGYO_CD, aplngSubLoopIdx)  '自企業CDをｾｯﾄ
                        apMeisai_lngTenpoCd = apstrSubLoopData(P_CON_SUB_TENPO_CD, aplngSubLoopIdx)     '店舗CDをｾｯﾄ
                        apMeisai_lngKigyoCd = 0                                                '対企業CDをｾｯﾄ
                        If apKakinInfo_intIsRyokinTaikei Then
                            Select Case vintShohinKbn
                                Case G_CON_SHOHIN_KBN_JISHA
                                    If apKakinInfo_lngJisha_Tanka = 0 And apKakinInfo_lngJisha_LimitHight = 0 Then
                                        '自社管理食材数固定金額の場合
                                        apMeisai_strMeisaiNm = G_CON_MEISAI_NAME_JISHA_KOTEIKINGAKU_SAFETY
                                    Else
                                        apMeisai_strMeisaiNm = G_CON_MEISAI_NAME_JISHA_SAFETY
                                    End If
                                    '自社管理食材数の請求対象期間：表示しない
                                    apMeisai_strSeikyuKikan_From = ""
                                    apMeisai_strSeikyuKikan_To = ""
                                Case G_CON_SHOHIN_KBN_KANREN
                                    If apKakinInfo_lngKanren_Tanka = 0 And apKakinInfo_lngKanren_LimitHight = 0 Then
                                        '関連付け商品数固定金額の場合
                                        apMeisai_strMeisaiNm = G_CON_MEISAI_NAME_KANREN_KOTEIKINGAKU_SAFETY
                                    Else
                                        apMeisai_strMeisaiNm = G_CON_MEISAI_NAME_KANREN_SAFETY
                                    End If
                                    '関連付け商品数の請求対象期間：表示しない
                                    apMeisai_strSeikyuKikan_From = ""
                                    apMeisai_strSeikyuKikan_To = ""
                            End Select
                        Else
                            apMeisai_strMeisaiNm = "商品数"
                        End If
                    End If
                Case Else   '企業
                    apMeisai_lngJKigyoCd = apstrSyosaiLoopData(P_CON_SYOSAI_SHIRE_CD, aplngSyosaiLoopIdx)       '自企業CDをｾｯﾄ
                    apMeisai_lngTenpoCd = apstrSyosaiLoopData(P_CON_SYOSAI_EIGYO_CD, aplngSyosaiLoopIdx)        '店舗CDをｾｯﾄ
                    apMeisai_lngKigyoCd = apstrSyosaiLoopData(P_CON_SYOSAI_KIGYO_CD, aplngSyosaiLoopIdx)        '対企業CDをｾｯﾄ
                    apMeisai_strMeisaiNm = "商品数"
            End Select
            
            '商品数は前月再計算の対象としない為、前月計算の場合請求書履歴から商品数を取得しなおす
            If apintZenkaiKbn = 1 Then
                Call asPutLog("afGetJisseki", "再計算対象外の為、前月課金対象商品数を請求履歴から取得して上書き")
                Select Case afZenGetGoodsNum(CStr(apZenRireki_varSeikyuNo), CStr(apMeisai_lngJKigyoCd), CStr(apMeisai_lngKigyoCd), CStr(apMeisai_lngTenpoCd), xMeisaiNum, apKakinInfo_intIsRyokinTaikei, vintShohinKbn)
                    Case SQL_DATA_NONE  '【ﾃﾞｰﾀなし】
                        xMeisaiNum = 0
                    Case SQL_NG         '【ｴﾗｰ】
                        Call asPutLog("afGetJisseki", "前月商品数取得処理失敗")
                        Exit Function
                End Select
            End If
            
        Case G_CON_KAKIN_KBN_SAFETY_FIX
            '【食の安心情報の固定金額(取引先)】
            apMeisai_strMeisaiNm = "食の安心情報基本料金"
            apMeisai_lngJKigyoCd = apstrSubLoopData(P_CON_SUB_KIGYO_CD, aplngSubLoopIdx)          '自企業CDをｾｯﾄ
            apMeisai_lngTenpoCd = apstrSubLoopData(P_CON_SUB_TENPO_CD, aplngSubLoopIdx)             '店舗CDをｾｯﾄ
            apMeisai_lngKigyoCd = 0                                                             '対企業CDをｾｯﾄ
            
    End Select
    apKakinInfo_lngBkypTuukasagaku = xMeisaiNum
    '◆ 明細データ作成 ◆
    If Not afCreateMeisai(xMeisaiNum, vintShohinKbn) Then Exit Function
    
    '◆ 店舗ｼｽﾃﾑ明細データ作成 ◆
    If xSystemFlg = 1 Then
        If Not afSetTenpoSystemKoumokLine(apstrSeikyuEigyo, apMeisai_lngJKigyoCd, apMeisai_lngTenpoCd) Then Exit Function
    End If
    
    
    '正常終了
    afGetJisseki = True
    apKakinInfo_intKakinKbn = xintEscape
    Exit Function
Err_Proc:
    Call asPutErrLog("afGetJisseki")
End Function

Private Function afCreateMeisai(plngMoneyMeisai As Long, Optional vintShohinKbn AS Integer = 0) As Boolean
'************************************************************************
'*  関数名　　: Private function afCreateMeisai()
'*  版数　　　: 001
'*  機能概要　: D_請求書履歴明細にﾃﾞｰﾀ登録
'*  引数　　　: plngMoneyMeisai : 明細額
'*  　　　　　: vintShohinKbn   : 新料金体系商品数区分(1：自社管理食材数 2：関連付け商品数)
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/12/23 Ver 001 版数を001とする  by toho大森
'*          　: 2005/02/03 Ver 002 小数の料率での請求額計算・請求額丸め不具合対応  by toho大森
'*          　: 2005/02/08 Ver 003 Ver 002に対するVBのバグ対応(Round2採用)・下限丸め調整明細表示対応  by toho大森
'*          　: 2005/10/25 Ver 004 請求下限額対応  by toho大森
'*          　: 2006/01/20 Ver 005 共通化(大幅改版)  by 山村
'*          　: 2009/05/08 Ver 006 複合課金区分に対応
'*          　:                    商品数課金区分を追加 by 鈴木
'*          　: Rev 25.1.20  V2A9-983 (食の安心リニューアル関連)ASPITからの請求における利用料計算機能追加 (s-1296) by 伊藤
'************************************************************************
    Dim xlngMoneySeikyu As Long
    
afCreateMeisai = False
    
    '========== ログ出力 ==========
    'Call asPutLog("asCreateMeisai", "明細金額設定処理開始")
    
    apintChoseiKbn = 0
    
    Select Case apKakinInfo_intKakinKbn      '課金区分
        Case G_CON_KAKIN_KBN_UNIFORM
            '一律
            xlngMoneySeikyu = apKakinInfo_lngKakingaku
            apKobetsu_lngMoney_Meisai = apKobetsu_lngMoney_Meisai + apKakinInfo_lngKakingaku
        Case G_CON_KAKIN_KBN_FIX, G_CON_KAKIN_KBN_SAFETY_FIX_MAKER
            '固定
            xlngMoneySeikyu = apKakinInfo_lngMoneyKotei
            apKobetsu_lngMoney_Meisai = apKobetsu_lngMoney_Meisai + apKakinInfo_lngMoneyKotei
        Case G_CON_KAKIN_KBN_PASS
            '基本
            apRireki_lngMoneyShiireTotal = apRireki_lngMoneyShiireTotal + plngMoneyMeisai
            If plngMoneyMeisai < apKakinInfo_lngLimitLow_Seikyu Then
                '通過金額が請求下限額に満たない場合は課金０
                apRireki_lngMoneyShiireTotal = apRireki_lngMoneyShiireTotal - plngMoneyMeisai
                xlngMoneySeikyu = 0
                apintChoseiKbn = 1
                Call asPutLog("asCreateMeisai", "【請求下限額→0】 仕入額：" & plngMoneyMeisai & ",請求下限額：" & apKakinInfo_lngLimitLow_Seikyu)
            Else
                xlngMoneySeikyu = Round2((plngMoneyMeisai * apKakinInfo_varRate) / 100, 0)
                apKobetsu_lngMoney_Meisai = apKobetsu_lngMoney_Meisai + Round2((plngMoneyMeisai * apKakinInfo_varRate) / 100, 0)
            End If
        Case G_CON_KAKIN_KBN_LINE
            '行数
            xlngMoneySeikyu = Round2((plngMoneyMeisai * apKakinInfo_lngTanka_Line), 0)
            apKobetsu_lngMoney_Meisai = apKobetsu_lngMoney_Meisai + Round2((plngMoneyMeisai * apKakinInfo_lngTanka_Line), 0)
        Case G_CON_KAKIN_KBN_FAX
            'FAX
            xlngMoneySeikyu = Round2((plngMoneyMeisai * apKakinInfo_lngTanka_Fax), 0)
            apKobetsu_lngMoney_Meisai = apKobetsu_lngMoney_Meisai + Round2((plngMoneyMeisai * apKakinInfo_lngTanka_Fax), 0)
        Case G_CON_KAKIN_KBN_SAFETY_GOODS
            If apKakinInfo_intIsRyokinTaikei Then
                '自社管理食材数・関連付け商品数の請求金額
                If vintShohinKbn = G_CON_SHOHIN_KBN_JISHA Then
                    If apKakinInfo_lngJisha_Tanka = 0 And apKakinInfo_lngJisha_LimitHight = 0 Then
                        '課金単価・上限金額が0の場合、自社管理食材数利用料を設定
                        xlngMoneySeikyu = apKakinInfo_lngJisha_Riyoryo
                    Else
                        '自社管理食材数 * 自社管理食材数課金単価
                        xlngMoneySeikyu = Round2((plngMoneyMeisai * apKakinInfo_lngJisha_Tanka), 0)
                    End If
                ElseIf vintShohinKbn = G_CON_SHOHIN_KBN_KANREN Then
                    If apKakinInfo_lngKanren_Tanka = 0 And apKakinInfo_lngKanren_LimitHight = 0 Then
                        '課金単価・上限金額が0の場合、関連付け商品数数利用料を設定
                        xlngMoneySeikyu = apKakinInfo_lngKanren_Riyoryo
                    Else
                        '関連付け商品数 * 関連付け商品数課金単価
                        xlngMoneySeikyu = Round2((plngMoneyMeisai * apKakinInfo_lngKanren_Tanka), 0)
                    End If
                End If
            Else
                '食の安心情報 - 商品数
                xlngMoneySeikyu = Round2((plngMoneyMeisai * apKakinInfo_lngTanka_Goods), 0)
            End If
            
        Case G_CON_KAKIN_KBN_SAFETY_FIX
            '食の安心情報 - 基本料金
            xlngMoneySeikyu = apKakinInfo_lngSafetyBase
    End Select
    
    '========== ログ出力 ==========
    Call asPutLog("asCreateMeisai", "　　明細金額:" & plngMoneyMeisai)
    Call asPutLog("asCreateMeisai", "　　請求金額:" & xlngMoneySeikyu)
    
    '◆◇ D_請求書履歴明細にﾃﾞｰﾀ登録 ◇◆
    Call asSetMeisaiLine(apstrSeikyuEigyo, CStr(plngMoneyMeisai), CStr(xlngMoneySeikyu), 1, 0, 0, vintShohinKbn)
    
    afCreateMeisai = True
    
End Function

Private Function afCreateRirekiMeisai() As Boolean
'************************************************************************
'*  関数名　　: Private Function afCreateRirekiMeisai() AS Boolean
'*  版数　　　: 001
'*  機能概要　: 明細データ作成
'*  引数　　　: 無し
'*  戻り値　　: True : 成功  False : 失敗
'*  備考      : 実装が複雑で分かりにくいので、GDP030請求締処理.xlsの
'*            : 「メモ（afCreateRirekiMeisai()について）」にメモを残す
'*  更新履歴　: 2006/01/18 Ver 001 初版  by 山村
'*          　: 2009/05/08 Ver 002 システム別の上限・下限金額を追加
'*            :                    取引先請求時、下位企業毎の前月再計算フラグ処理を追加 by 鈴木
'*            : Rev 19.9.24 No.18_015 軽減税率対応(s-57)  by 吉村
'************************************************************************
    Dim xLoopIdx As Integer
    Dim xFieldNm As String
    Dim xField As String
    Dim xLineNo As Long
    Dim xColIdx As Integer
    Dim xZenFlg As Integer
    Dim xCurLine As Integer
    Dim xMaxLoopIdx As Integer
    Dim xSql As String
    Dim xTemp() As String

On Error GoTo Err_Proc
    
    afCreateRirekiMeisai = False
    
    Call asPutLog("afCreateRirekiMeisai", "D_請求書履歴明細へデータ登録処理")
    
    '明細行登録
    xCurLine = 0
    xLineNo = cGetArrayCount(apstrSeikyuMeisai)
    For xLoopIdx = 0 To xLineNo - 1
        '計算用課金区分を元に戻す
        Select Case CInt(apstrSeikyuMeisai(P_CON_MEISAI_KAKIN_KBN, xLoopIdx))
            Case G_CON_KAKIN_KBN_SAFETY_FIX         '7:食の安心情報(固定額) ※計算用 =========> 5:食の安心情報(商品数)
                apstrSeikyuMeisai(P_CON_MEISAI_KAKIN_KBN, xLoopIdx) = CStr(G_CON_KAKIN_KBN_SAFETY_GOODS)
            Case G_CON_KAKIN_KBN_SAFETY_FIX_MAKER   '8:食の安心情報(メーカー固定額) ※計算用 => 1:固定
                apstrSeikyuMeisai(P_CON_MEISAI_KAKIN_KBN, xLoopIdx) = CStr(G_CON_KAKIN_KBN_FIX)
            Case G_CON_KAKIN_KBN_MULTI_MAKER        '10:メーカー複合課金　※計算用 ===========> 9:複合
                apstrSeikyuMeisai(P_CON_MEISAI_KAKIN_KBN, xLoopIdx) = CStr(G_CON_KAKIN_KBN_MULTI)
        End Select
        
        '前月再集計ﾌﾗｸﾞがたっていない前月データは明細登録をしない
        dbSQL = ""
        If (apstrSeikyuMeisai(P_CON_MEISAI_FLG_ZENGETSU, xLoopIdx) <> "1") Or (apstrSeikyuMeisai(P_CON_MEISAI_FLG_ZENGETSU_CALC, xLoopIdx) <> "0") Then
            If apstrSeikyuMeisai(P_CON_MEISAI_MONEY_MEISAI, xLoopIdx) <> "0" Or apstrSeikyuMeisai(P_CON_MEISAI_FLG_ZENGETSU, xLoopIdx) = "0" Then
                xCurLine = xCurLine + 1
                dbSQL = dbSQL & "INSERT INTO D_請求書履歴明細("
                dbSQL = dbSQL & "       請求書番号"
                dbSQL = dbSQL & "     , 行番号"
                dbSQL = dbSQL & "     , 請求期間自"
                dbSQL = dbSQL & "     , 請求期間至"
                dbSQL = dbSQL & "     , 自企業CD"
                dbSQL = dbSQL & "     , 企業CD"
                dbSQL = dbSQL & "     , 店舗CD"
                dbSQL = dbSQL & "     , 明細名称"
                dbSQL = dbSQL & "     , 明細金額"
                dbSQL = dbSQL & "     , 請求金額"
                dbSQL = dbSQL & "     , 元請求金額"
                dbSQL = dbSQL & "     , 単価料率"
                dbSQL = dbSQL & "     , 明細ﾌﾗｸﾞ"
                dbSQL = dbSQL & "     , 個別ﾌﾗｸﾞ"
                dbSQL = dbSQL & "     , 調整ﾌﾗｸﾞ"
                dbSQL = dbSQL & "     , 前月ﾌﾗｸﾞ"
                dbSQL = dbSQL & "     , 課金区分"
                dbSQL = dbSQL & "     , 企業区分"
                dbSQL = dbSQL & "     , 個別明細"
                dbSQL = dbSQL & "     , 消費税率"
                dbSQL = dbSQL & "     , 更新日付"
                dbSQL = dbSQL & ") VALUES ("
                dbSQL = dbSQL & "       '" & apstrSeikyuMeisai(P_CON_MEISAI_SEIKYU_NO, xLoopIdx) & "'"  '請求番号
                If xLoopIdx = (xLineNo - 1) Then
                    '課金小計は行番号固定
                    dbSQL = dbSQL & "     ,  " & CON_KAKINKEI  '行番号＝9972
                    xCurLine = xCurLine - 1
                ElseIf apstrSeikyuMeisai(P_CON_MEISAI_P_CON_MEISAI_NM, xLoopIdx) = G_CON_MEISAI_NAME_NEBIKI_SAFETY And aptypeKakinSum.lngNebiki_Safety <> 0 Then
                    '食の安心情報値引は行番号固定
                    dbSQL = dbSQL & "     ,  " & CON_NEBIKI_SAFETY  '行番号＝9971
                    xCurLine = xCurLine - 1
                Else
                    dbSQL = dbSQL & "     ,  " & xCurLine   '行番号
                End If
                dbSQL = dbSQL & "     , '" & apstrSeikyuMeisai(P_CON_MEISAI_KIKAN_FROM, xLoopIdx) & "'"         '請求期間自
                dbSQL = dbSQL & "     , '" & apstrSeikyuMeisai(P_CON_MEISAI_KIKAN_TO, xLoopIdx) & "'"           '請求期間至
                dbSQL = dbSQL & "     ,  " & apstrSeikyuMeisai(P_CON_MEISAI_JIKIGYO_CD, xLoopIdx)               '自企業CD
                dbSQL = dbSQL & "     ,  " & apstrSeikyuMeisai(P_CON_MEISAI_KIGYO_CD, xLoopIdx)                 '企業CD
                dbSQL = dbSQL & "     ,  " & apstrSeikyuMeisai(P_CON_MEISAI_TENPO_CD, xLoopIdx)                 '店舗CD
                dbSQL = dbSQL & "     , '" & apstrSeikyuMeisai(P_CON_MEISAI_P_CON_MEISAI_NM, xLoopIdx) & "'"    '明細名称
                dbSQL = dbSQL & "     ,  " & apstrSeikyuMeisai(P_CON_MEISAI_MONEY_MEISAI, xLoopIdx)             '明細金額
                dbSQL = dbSQL & "     ,  " & apstrSeikyuMeisai(P_CON_MEISAI_MONEY_SEIKYU, xLoopIdx)             '請求金額
                dbSQL = dbSQL & "     ,  " & apstrSeikyuMeisai(P_CON_MEISAI_MONEY_SEIKYU_MOTO, xLoopIdx)        '元請求金額
                dbSQL = dbSQL & "     ,  " & apstrSeikyuMeisai(P_CON_MEISAI_RATE, xLoopIdx)                     '単価料率
                dbSQL = dbSQL & "     ,  " & apstrSeikyuMeisai(P_CON_MEISAI_FLG_MEISAI, xLoopIdx)               '明細ﾌﾗｸﾞ
                dbSQL = dbSQL & "     ,  " & apstrSeikyuMeisai(P_CON_MEISAI_FLG_KOBETU, xLoopIdx)               '個別ﾌﾗｸﾞ
                dbSQL = dbSQL & "     ,  " & apstrSeikyuMeisai(P_CON_MEISAI_FLG_CHOSEI, xLoopIdx)               '調整ﾌﾗｸﾞ"
                dbSQL = dbSQL & "     ,  " & apstrSeikyuMeisai(P_CON_MEISAI_FLG_ZENGETSU, xLoopIdx)             '前月ﾌﾗｸﾞ
                dbSQL = dbSQL & "     ,  " & apstrSeikyuMeisai(P_CON_MEISAI_KAKIN_KBN, xLoopIdx)                '課金ﾌﾗｸﾞ
                dbSQL = dbSQL & "     ,  " & apstrSeikyuMeisai(P_CON_MEISAI_KIGYO_KBN, xLoopIdx)                '企業区分
                dbSQL = dbSQL & "     ,  " & IIf(apstrSeikyuMeisai(P_CON_MEISAI_KOBETU_MEISAI, xLoopIdx) = "", 0, apstrSeikyuMeisai(P_CON_MEISAI_KOBETU_MEISAI, xLoopIdx))            '個別明細
                dbSQL = dbSQL & "     ,  0 "    '消費税率
                dbSQL = dbSQL & "     , '" & apstrUpdateTime & "'"
                dbSQL = dbSQL & ")"
                
                'SQL実行
                If Not (cAdoExecSql(dbSQL, False)) Then
                    Call asPutDBErrLog("afCreateRirekiMeisai", dbSQL)
                    Exit Function
                End If
            End If
        End If
    Next
    

    '値引き額・下限調整額を挿入
    '0:値引き(ASPIT)
    '1:下限調整(ASPIT)
    '2:下限調整(食の安心情報)
    For xLoopIdx = 0 To 2
        '値引き(ASPIT)が0円の場合、次データへ
        If (xLoopIdx = 0) And (aptypeKakinSum.lngNebiki_Aspit = 0) Then xLoopIdx = xLoopIdx + 1
        '下限調整(ASPIT)が0円の場合、次データへ
        If (xLoopIdx = 1) And (apMeisai_lngLimitLow_Aspit = 0) Then xLoopIdx = xLoopIdx + 1
        '下限調整(食の安心情報)が0円の場合、処理を抜ける
        If (xLoopIdx = 2) And (apMeisai_lngLimitLow_Safety = 0) Then Exit For
        
        '登録SQL作成
        xCurLine = xCurLine + 1
        dbSQL = ""
        dbSQL = dbSQL & "INSERT INTO D_請求書履歴明細("
        dbSQL = dbSQL & "       請求書番号"
        dbSQL = dbSQL & "     , 行番号"
        dbSQL = dbSQL & "     , 請求期間自"
        dbSQL = dbSQL & "     , 請求期間至"
        dbSQL = dbSQL & "     , 自企業CD"
        dbSQL = dbSQL & "     , 企業CD"
        dbSQL = dbSQL & "     , 店舗CD"
        dbSQL = dbSQL & "     , 明細金額"
        dbSQL = dbSQL & "     , 明細名称"
        dbSQL = dbSQL & "     , 請求金額"
        dbSQL = dbSQL & "     , 元請求金額"
        dbSQL = dbSQL & "     , 課金区分"
        dbSQL = dbSQL & "     , 単価料率"
        dbSQL = dbSQL & "     , 明細ﾌﾗｸﾞ"
        dbSQL = dbSQL & "     , 個別ﾌﾗｸﾞ"
        dbSQL = dbSQL & "     , 調整ﾌﾗｸﾞ"
        dbSQL = dbSQL & "     , 前月ﾌﾗｸﾞ"
        dbSQL = dbSQL & "     , 消費税率"
        dbSQL = dbSQL & "     , 更新日付"
        dbSQL = dbSQL & ") VALUES ("
        dbSQL = dbSQL & "       '" & apstrSeikyuMeisai(P_CON_MEISAI_SEIKYU_NO, 0) & "'"     '請求番号
        dbSQL = dbSQL & "     ,  " & xCurLine                                               '行番号
        dbSQL = dbSQL & "     , '" & apstrSeikyuMeisai(P_CON_MEISAI_KIKAN_FROM, 0) & "'"    '請求期間自
        dbSQL = dbSQL & "     , '" & apstrSeikyuMeisai(P_CON_MEISAI_KIKAN_TO, 0) & "'"      '請求期間至
        dbSQL = dbSQL & "     ,  " & apstrSeikyuMeisai(P_CON_MEISAI_JIKIGYO_CD, 0)          '自企業CD
        dbSQL = dbSQL & "     ,  " & apstrSeikyuMeisai(P_CON_MEISAI_KIGYO_CD, 0)            '企業CD
        dbSQL = dbSQL & "     ,  " & apstrSeikyuMeisai(P_CON_MEISAI_TENPO_CD, 0)            '店舗CD
        dbSQL = dbSQL & "     , 0"                                                          '明細金額
        Select Case xLoopIdx
            Case 0
                dbSQL = dbSQL & "     , '値引き(ASPIT)'"                                    '明細名称
                dbSQL = dbSQL & "     ,  " & aptypeKakinSum.lngNebiki_Aspit                 '請求金額
                dbSQL = dbSQL & "     ,  " & aptypeKakinSum.lngNebiki_Aspit                 '元請求金額
                dbSQL = dbSQL & "     , 1"                                                  '課金区分
            Case 1
                dbSQL = dbSQL & "     , '課金調整額(ASPIT)'"
                dbSQL = dbSQL & "     ,  " & apMeisai_lngLimitLow_Aspit
                dbSQL = dbSQL & "     ,  " & apMeisai_lngLimitLow_Aspit
                dbSQL = dbSQL & "     , 1"
            Case 2
                dbSQL = dbSQL & "     , '課金調整額(食の安心情報)'"
                dbSQL = dbSQL & "     ,  " & apMeisai_lngLimitLow_Safety
                dbSQL = dbSQL & "     ,  " & apMeisai_lngLimitLow_Safety
                dbSQL = dbSQL & "     , 5"
        End Select
        dbSQL = dbSQL & "     , 0"      '単価料率
        dbSQL = dbSQL & "     , 9"      '明細ﾌﾗｸﾞ
        dbSQL = dbSQL & "     , 0"      '個別ﾌﾗｸﾞ
        dbSQL = dbSQL & "     , 0"      '調整ﾌﾗｸﾞ
        dbSQL = dbSQL & "     , 0"      '前月ﾌﾗｸﾞ
        dbSQL = dbSQL & "     , NULL"   '消費税率
        dbSQL = dbSQL & "     , '" & apstrUpdateTime & "'"  '更新日付
        dbSQL = dbSQL & ")"
        'SQL実行
        If Not (cAdoExecSql(dbSQL, False)) Then
            Call asPutDBErrLog("afCreateRirekiMeisai", dbSQL)
            Exit Function
        End If
    Next
        
    '今回分計算時
    '履歴明細残作成(消費税、加入金等)
    '★ 請求書履歴明細にデータ追加：調整項目等 ★①
    If (apintUpdFlg = 0) Then
        
        '軽減税率開始後の場合は「旧税率対象合計」～「10%消費税」のレコード分拡張
        If apstrReducedTaxRateStartDate <= aptypeSeikyuInfo.strSimeTo Then
            xMaxLoopIdx = 30
        Else
            xMaxLoopIdx = 26
        End If
        For xLoopIdx = 0 To xMaxLoopIdx
            xZenFlg = 0
            xLineNo = (conSystem1) + xLoopIdx
            Select Case xLoopIdx
            Case 0 To 9
                If CLng(apstrMainLoopData(P_CON_MAIN_TENPO_CD, apMainLoopIdx)) <> 0 Then '***店舗ＣＤの判断の判断（個別の判断）
                    xFieldNm = "D_請求個別.ｼｽﾃﾑ明細項目名" & xLoopIdx + 1
                    xField = "D_請求個別.ｼｽﾃﾑ明細項目金額" & xLoopIdx + 1
                Else
                    xFieldNm = "case D_請求.ｼｽﾃﾑ明細項目名" & xLoopIdx + 1
                    xFieldNm = xFieldNm & " when '' then '' "
                    xFieldNm = xFieldNm & " else D_請求.ｼｽﾃﾑ明細項目名" & xLoopIdx + 1 & " + '(@' + " & "replace("
                    xFieldNm = xFieldNm & " REPLACE(convert(VARCHAR, cast(D_請求.ｼｽﾃﾑ明細項目単価" & xLoopIdx + 1 & " as money),1),'.00',''), ' ','') + '円 × ' + "      '①項目名の明細格納"
                    xFieldNm = xFieldNm & "replace(str(D_請求.ｼｽﾃﾑ明細項目店舗数" & xLoopIdx + 1 & "),' ','') + '店舗)' end"        '①項目名の明細格納"
                    xField = "D_請求.ｼｽﾃﾑ明細項目金額" & xLoopIdx + 1
                End If
            Case 10
                xFieldNm = "''"
                xField = 0
            Case 11
                xFieldNm = "'値引き'"
                xField = apMeisai_lngMoneyNebiki
            Case 12
                xFieldNm = "'加入金額'"
                xField = apstrDSeikyuMainMst(P_CON_MST_KANYUKIN, 0)
            Case 13 To 14
                xFieldNm = "D_請求.調整項目名" & xLoopIdx - 12
                xField = "D_請求.調整金額" & xLoopIdx - 12
            Case 23
                xFieldNm = "'マスタ登録料'"
                xField = "0"
            Case 24
                xFieldNm = "'操作指導料'"
                xField = "0"
            Case 25
                xFieldNm = "'消費税'"
                xField = "Round(SUM(請求金額)*" & GDP030_cgcurZei & ",0)"
            Case 26
                xLineNo = conSyohizei
                xZenFlg = 1
                xFieldNm = "'消費税'"
                '前月消費税との差額
                xField = Round2((apZenRireki_lngMoneySaikeisan + apZenRireki_lngMoneySeikyu_Shiiresaki + apZenRireki_lngMoneySeikyu_Sonota) * GDP030_cgcurZei, 0) - Round2(apZenRireki_lngMoneySeikyu * GDP030_cgcurZei, 0)
            Case Else
                xFieldNm = "''"
                xField = "0"
            End Select
            
            If apstrReducedTaxRateStartDate <= aptypeSeikyuInfo.strSimeTo Then
                '軽減税率開始後の場合、↑の内容を上書き
                Select Case xLoopIdx
                Case 25
                    '税率別対象合計
                    xLineNo = 9999
                    xZenFlg = 0
                    xFieldNm = "'" & apstrPrefixName & "対象合計'"
                    xField = "SUM(請求金額)"
                Case 26
                    '税率別対象合計前月差額
                    xLineNo = 9999
                    xZenFlg = 1
                    xFieldNm = "'" & apstrZenPrefixName & "対象合計'"
                    xField = (apZenRireki_lngMoneySaikeisan + apZenRireki_lngMoneySeikyu_Shiiresaki + apZenRireki_lngMoneySeikyu_Sonota) - apZenRireki_lngMoneySeikyu
                Case 27
                    '税率別消費税
                    xLineNo = 10000
                    xZenFlg = 0
                    xFieldNm = "'" & apstrPrefixName & "消費税'"
                    xField = "Round(SUM(請求金額)*" & GDP030_cgcurZei & ",0)"
                Case 28
                    '税率別消費税前月差額
                    xLineNo = 10000
                    xZenFlg = 1
                    xFieldNm = "'" & apstrZenPrefixName & "消費税'"
                    xField = Round2((apZenRireki_lngMoneySaikeisan + apZenRireki_lngMoneySeikyu_Shiiresaki + apZenRireki_lngMoneySeikyu_Sonota) * apcurZenTaxRate, 0) - Round2(apZenRireki_lngMoneySeikyu * apcurZenTaxRate, 0)
                Case 29
                    '消費税
                    xLineNo = 10001
                    xZenFlg = 0
                    xFieldNm = "'消費税'"
                    xField = "Round(SUM(請求金額)*" & GDP030_cgcurZei & ",0)"
                Case 30
                    '消費税前月差額
                    xLineNo = 10001
                    xZenFlg = 1
                    xFieldNm = "'消費税'"
                    xField = Round2((apZenRireki_lngMoneySaikeisan + apZenRireki_lngMoneySeikyu_Shiiresaki + apZenRireki_lngMoneySeikyu_Sonota) * apcurZenTaxRate, 0) - Round2(apZenRireki_lngMoneySeikyu * apcurZenTaxRate, 0)
                Case Else
                    'そのまま
                End Select
            End If
            
            'SQL文作成
            dbSQL = "INSERT INTO D_請求書履歴明細 ("
            dbSQL = dbSQL & " 請求書番号,行番号"
            dbSQL = dbSQL & ",請求期間自,請求期間至,企業CD,店舗CD,明細金額"
            dbSQL = dbSQL & ",明細名称,請求金額,元請求金額,明細ﾌﾗｸﾞ,個別ﾌﾗｸﾞ,課金区分,前月ﾌﾗｸﾞ,消費税率,更新日付) "
            dbSQL = dbSQL & "SELECT "
            dbSQL = dbSQL & " " & apRireki_varSeikyuNo     '請求書番号
            dbSQL = dbSQL & "," & xLineNo           '行番号
            dbSQL = dbSQL & ",'','',0,0,0"
            dbSQL = dbSQL & "," & xFieldNm          '明細名称"
            dbSQL = dbSQL & "," & xField            '請求金額
            dbSQL = dbSQL & "," & xField            '元請求金額
            dbSQL = dbSQL & ",1,0,Null," & xZenFlg
            dbSQL = dbSQL & ",NULL"     '消費税率
            dbSQL = dbSQL & ",'" & apstrUpdateTime & "'"
            If xLoopIdx < 25 Then
                  If CLng(apstrMainLoopData(P_CON_MAIN_TENPO_CD, apMainLoopIdx)) <> 0 Then
                    dbSQL = dbSQL & " FROM D_請求 "
                    dbSQL = dbSQL & " INNER JOIN (SELECT * FROM D_請求個別 "
                    dbSQL = dbSQL & "             WHERE 企業区分=" & apstrMainLoopData(P_CON_MAIN_KIGYO_KBN, apMainLoopIdx)
                    dbSQL = dbSQL & "               AND 企業CD=" & apstrMainLoopData(P_CON_MAIN_KIGYO_CD, apMainLoopIdx)
                    dbSQL = dbSQL & "               AND 店舗CD=" & apstrMainLoopData(P_CON_MAIN_TENPO_CD, apMainLoopIdx) & ") D_請求個別"
                    dbSQL = dbSQL & "    ON D_請求.企業区分=D_請求個別.企業区分"
                    dbSQL = dbSQL & "   AND D_請求.企業CD=D_請求個別.企業CD"
                    dbSQL = dbSQL & " WHERE D_請求.企業区分=" & apstrMainLoopData(P_CON_MAIN_KIGYO_KBN, apMainLoopIdx)
                    dbSQL = dbSQL & "   AND D_請求.企業CD=" & apstrMainLoopData(P_CON_MAIN_KIGYO_CD, apMainLoopIdx)
                Else
                    dbSQL = dbSQL & " FROM D_請求 "
                    dbSQL = dbSQL & " WHERE D_請求.企業区分=" & apstrMainLoopData(P_CON_MAIN_KIGYO_KBN, apMainLoopIdx)
                    dbSQL = dbSQL & "   AND D_請求.企業CD=" & apstrMainLoopData(P_CON_MAIN_KIGYO_CD, apMainLoopIdx)
                End If
            Else
                Select Case xZenFlg
                Case 0
                    '当月の消費税関連レコード
                    dbSQL = dbSQL & " FROM D_請求書履歴明細 "
                    dbSQL = dbSQL & " WHERE 請求書番号='" & apRireki_varSeikyuNo & "'"
                    dbSQL = dbSQL & "   AND 前月ﾌﾗｸﾞ=0"
                    dbSQL = dbSQL & "   AND (D_請求書履歴明細.行番号=" & CON_KAKINKEI
                    dbSQL = dbSQL & "      OR D_請求書履歴明細.行番号 BETWEEN " & conkihonRyokin & " AND " & conSousa & ")"
                Case 1
                    '前月との差額
                    dbSQL = dbSQL & " FROM D_請求 "
                    dbSQL = dbSQL & " WHERE D_請求.企業区分=" & apstrMainLoopData(P_CON_MAIN_KIGYO_KBN, apMainLoopIdx)
                    dbSQL = dbSQL & "   AND D_請求.企業CD=" & apstrMainLoopData(P_CON_MAIN_KIGYO_CD, apMainLoopIdx)
                End Select
            End If

            'SQL実行
            If Not (cAdoExecSql(dbSQL, False)) Then
                Call asPutDBErrLog("afCreateRirekiMeisai", dbSQL)
                Exit Function
            End If
        Next
    Else
        '軽減税率開始後の場合は「旧税率対象合計」～「10%消費税」のレコード分拡張
        If apstrReducedTaxRateStartDate <= aptypeSeikyuInfo.strSimeTo Then
            xMaxLoopIdx = 16
        Else
            xMaxLoopIdx = 12
        End If
        For xLoopIdx = 0 To xMaxLoopIdx
            xLineNo = (conSystem1) + xLoopIdx
            Select Case xLoopIdx
            Case 0 To 9
                If CLng(apstrMainLoopData(P_CON_MAIN_TENPO_CD, apMainLoopIdx)) <> 0 Then '***店舗ＣＤの判断の判断（個別の判断）
                    xFieldNm = "D_請求.ｼｽﾃﾑ明細項目名" & xLoopIdx + 1
                    xField = "D_請求.ｼｽﾃﾑ明細項目金額" & xLoopIdx + 1
                Else
                    xFieldNm = "case D_請求.ｼｽﾃﾑ明細項目名" & xLoopIdx + 1
                    xFieldNm = xFieldNm & " when '' then '' "
                    xFieldNm = xFieldNm & " else D_請求.ｼｽﾃﾑ明細項目名" & xLoopIdx + 1 & " + '(@' + " & "replace("
                    xFieldNm = xFieldNm & " REPLACE(convert(VARCHAR, cast(D_請求.ｼｽﾃﾑ明細項目単価" & xLoopIdx + 1 & " as money),1),'.00',''), ' ','') + '円 × ' + "      '①項目名の明細格納"
                    xFieldNm = xFieldNm & "replace(str(D_請求.ｼｽﾃﾑ明細項目店舗数" & xLoopIdx + 1 & "),' ','') + '店舗)' end"        '①項目名の明細格納"
                    xField = "D_請求.ｼｽﾃﾑ明細項目金額" & xLoopIdx + 1
                End If
            Case 10
                xFieldNm = "'値引き'"
                xField = apMeisai_lngMoneyNebiki
                xLineNo = conNebiki
            Case 11
                xFieldNm = "'消費税'"
                xField = "Round(請求合計*" & GDP030_cgcurZei & ",0)"
                xLineNo = conSyohizei
                xZenFlg = 0
            Case 12
                xFieldNm = "'消費税'"
                xField = Round2((apZenRireki_lngMoneySaikeisan + apZenRireki_lngMoneySeikyu_Shiiresaki + apZenRireki_lngMoneySeikyu_Sonota) * GDP030_cgcurZei, 0) - Round2(apZenRireki_lngMoneySeikyu * GDP030_cgcurZei, 0) & "+D_請求書履歴.前月調整金税差額"
                xLineNo = conSyohizei
                xZenFlg = 1
            End Select
            
            If apstrReducedTaxRateStartDate <= aptypeSeikyuInfo.strSimeTo Then
                '軽減税率開始後の場合、↑の内容を上書き
                Select Case xLoopIdx
                Case 11
                    '税率別対象合計
                    xFieldNm = "'" & apstrPrefixName & "対象合計'"
                    xField = "請求合計"
                    xLineNo = 9999
                    xZenFlg = 0
                Case 12
                    '税率別対象合計前月差額
                    xFieldNm = "'" & apstrZenPrefixName & "対象合計'"
                    xField = (apZenRireki_lngMoneySaikeisan + apZenRireki_lngMoneySeikyu_Shiiresaki + apZenRireki_lngMoneySeikyu_Sonota) - apZenRireki_lngMoneySeikyu & " + D_請求書履歴.前月調整金差額"
                    xLineNo = 9999
                    xZenFlg = 1
                Case 13
                    '税率別消費税
                    xFieldNm = "'" & apstrPrefixName & "消費税'"
                    xField = "Round(請求合計*" & GDP030_cgcurZei & ",0)"
                    xLineNo = 10000
                    xZenFlg = 0
                Case 14
                    '税率別消費税前月差額
                    xFieldNm = "'" & apstrZenPrefixName & "消費税'"
                    xField = Round2((apZenRireki_lngMoneySaikeisan + apZenRireki_lngMoneySeikyu_Shiiresaki + apZenRireki_lngMoneySeikyu_Sonota) * apcurZenTaxRate, 0) - Round2(apZenRireki_lngMoneySeikyu * apcurZenTaxRate, 0) & "+D_請求書履歴.前月調整金税差額"
                    xLineNo = 10000
                    xZenFlg = 1
                Case 15
                    '消費税
                    xFieldNm = "'消費税'"
                    xField = "Round(請求合計*" & GDP030_cgcurZei & ",0)"
                    xLineNo = 10001
                    xZenFlg = 0
                Case 16
                    '消費税前月差額
                    xFieldNm = "'消費税'"
                    xField = Round2((apZenRireki_lngMoneySaikeisan + apZenRireki_lngMoneySeikyu_Shiiresaki + apZenRireki_lngMoneySeikyu_Sonota) * apcurZenTaxRate, 0) - Round2(apZenRireki_lngMoneySeikyu * apcurZenTaxRate, 0) & "+D_請求書履歴.前月調整金税差額"
                    xLineNo = 10001
                    xZenFlg = 1
                End Select
            End If
            
            'SQL文作成
            dbSQL = "UPDATE D_請求書履歴明細 SET "
            dbSQL = dbSQL & " 明細名称 = " & xFieldNm
            dbSQL = dbSQL & ",請求金額 = " & xField
            dbSQL = dbSQL & ",元請求金額 = " & xField
            dbSQL = dbSQL & ",課金区分 = Null"
            dbSQL = dbSQL & ",消費税率 = Null"
            dbSQL = dbSQL & ",更新日付 = '" & apstrUpdateTime & "' "
            If xLoopIdx < 11 Then
                dbSQL = dbSQL & " FROM D_請求書履歴明細 "
                dbSQL = dbSQL & " INNER JOIN D_請求書履歴 "
                dbSQL = dbSQL & "    ON D_請求書履歴明細.請求書番号=D_請求書履歴.請求書番号"
                If CLng(apstrMainLoopData(P_CON_MAIN_TENPO_CD, apMainLoopIdx)) <> 0 Then
                    dbSQL = dbSQL & " INNER JOIN (SELECT * FROM D_請求個別 "
                    dbSQL = dbSQL & "             WHERE 企業区分=" & apstrMainLoopData(P_CON_MAIN_KIGYO_KBN, apMainLoopIdx)
                    dbSQL = dbSQL & "               AND 企業CD=" & apstrMainLoopData(P_CON_MAIN_KIGYO_CD, apMainLoopIdx)
                    dbSQL = dbSQL & "               AND 店舗CD=" & apstrMainLoopData(P_CON_MAIN_TENPO_CD, apMainLoopIdx) & ") D_請求"
                    dbSQL = dbSQL & "    ON D_請求書履歴.企業区分=D_請求.企業区分"
                    dbSQL = dbSQL & "   AND D_請求書履歴.企業CD=D_請求.企業CD"
                Else
                    dbSQL = dbSQL & " INNER JOIN D_請求 "
                    dbSQL = dbSQL & "    ON D_請求書履歴.企業区分=D_請求.企業区分"
                    dbSQL = dbSQL & "   AND D_請求書履歴.企業CD=D_請求.企業CD"
                End If
                dbSQL = dbSQL & " WHERE D_請求書履歴明細.請求書番号='" & apRireki_varSeikyuNo & "'"
                dbSQL = dbSQL & "   AND D_請求書履歴明細.行番号=" & xLineNo
            Else
                Select Case xZenFlg
                Case 0
                    '当月の消費税関連レコード
                    dbSQL = dbSQL & " FROM D_請求書履歴明細 "
                    dbSQL = dbSQL & " INNER JOIN (SELECT SUM(請求金額) 請求合計,請求書番号 FROM D_請求書履歴明細 "
                    dbSQL = dbSQL & "             WHERE (D_請求書履歴明細.請求書番号='" & apRireki_varSeikyuNo & "'"
                    dbSQL = dbSQL & "               AND D_請求書履歴明細.行番号<>" & conSyohizei
                    dbSQL = dbSQL & "               AND (D_請求書履歴明細.行番号=" & CON_KAKINKEI
                    dbSQL = dbSQL & "               OR D_請求書履歴明細.行番号 BETWEEN " & conkihonRyokin & " AND " & conSousa & ")"
                    dbSQL = dbSQL & "               AND D_請求書履歴明細.前月ﾌﾗｸﾞ=0)"
                    dbSQL = dbSQL & "             GROUP BY 請求書番号) WK_請求合計"
                    dbSQL = dbSQL & "    ON D_請求書履歴明細.請求書番号=WK_請求合計.請求書番号"
                    dbSQL = dbSQL & " WHERE D_請求書履歴明細.請求書番号='" & apRireki_varSeikyuNo & "'"
                    dbSQL = dbSQL & "   AND D_請求書履歴明細.行番号=" & xLineNo
                    dbSQL = dbSQL & "   AND D_請求書履歴明細.前月ﾌﾗｸﾞ=0"
                Case 1
                    '前月との差額
                    dbSQL = dbSQL & " FROM D_請求書履歴明細 "
                    dbSQL = dbSQL & " INNER JOIN D_請求書履歴 "
                    dbSQL = dbSQL & "    ON D_請求書履歴明細.請求書番号=D_請求書履歴.請求書番号"
                    dbSQL = dbSQL & " WHERE D_請求書履歴明細.請求書番号='" & apRireki_varSeikyuNo & "'"
                    dbSQL = dbSQL & "   AND D_請求書履歴明細.行番号=" & xLineNo
                    dbSQL = dbSQL & "   AND D_請求書履歴明細.前月ﾌﾗｸﾞ=1"
                End Select
            End If

            'SQL実行
            If Not (cAdoExecSql(dbSQL, False)) Then
                Call asPutDBErrLog("afCreateRirekiMeisai", dbSQL)
                Exit Function
            End If
        Next
    End If
    
    If apstrReducedTaxRateStartDate <= aptypeSeikyuInfo.strSimeTo Then
        '軽減税率開始後＝＞消費税関連項目の対応
        
        '・[D_請求書履歴明細].[消費税率]の更新処理
        Call asPutLog("afCreateRirekiMeisai", "[D_請求書履歴明細].[消費税率]の更新処理 請求書番号:" & apRireki_varSeikyuNo)
        
        'SQL作成
        xSql = ""
        xSql = xSql & "UPDATE [D_請求書履歴明細] SET"
        xSql = xSql & " [消費税率] = CASE WHEN [請求期間至] >= '" & aptypeZeiritsu.strNewRateStartDate & "' THEN " & aptypeZeiritsu.strNewRate & " ELSE " & aptypeZeiritsu.strRate & " END"
        xSql = xSql & " WHERE [請求書番号] = '" & apRireki_varSeikyuNo & "'"
        xSql = xSql & " AND [明細ﾌﾗｸﾞ] = 0"
        xSql = xSql & " AND [請求期間至] > ''"
        
        If Not (cAdoExecSql(xSql, False)) Then
            Call asPutDBErrLog("afCreateRirekiMeisai", xSql)
            Exit Function
        End If
    End If
    
    '正常終了
    afCreateRirekiMeisai = True
    Exit Function
Err_Proc:
    Call asPutErrLog("afCreateRirekiMeisai")
End Function

Private Function afCreateRireki() As Boolean
'************************************************************************
'*  関数名　　: Private Function afCreateRireki() As Boolean
'*  機能概要　: D_請求書履歴にﾃﾞｰﾀ登録
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/01/06 Ver 001 版数を001とする  by toho大森
'*          　: 2005/02/02 Ver 002 下限金額設定計算不具合対応  by toho大森
'*          　: 2005/10/25 Ver 003 請求マスタの備考欄を請求履歴へ引用  by toho大森
'*          　: 2006/01/23 Ver 004 共通化のため大幅改版  by 山村
'*          　: Rev 15.8.18  請求書履歴登録時にユーザマスタ情報を登録する By 森川
'*          　: Rev 16.5.19  前月課金税差額計算値のログを追加 By 田坂
'*            : Rev 19.9.24 No.18_015 軽減税率対応(s-57)  by 吉村
'************************************************************************
    afCreateRireki = False
   Dim apstrTogetuSeikyuData() As String
    
    '========== ログ出力 ==========
    Call asPutLog("afCreateRireki", "D_請求書履歴へデータ登録処理")
    Call asPutLog("afCreateRireki", "前月課金税差額")
    Call asPutLog("afCreateRireki", "　　前回課金額(再計算)             ：" & apZenRireki_lngMoneySaikeisan)
    Call asPutLog("afCreateRireki", "　　前回仕入先分請求額(企業請求時) ：" & apZenRireki_lngMoneySeikyu_Shiiresaki)
    Call asPutLog("afCreateRireki", "　　前回その他請求額(調整,加入金等)：" & apZenRireki_lngMoneySeikyu_Sonota)
    Call asPutLog("afCreateRireki", "　　消費税率                       ：" & GDP030_cgcurZei)
    Call asPutLog("afCreateRireki", "　　消費税率（前月）               ：" & apcurZenTaxRate)
    Call asPutLog("afCreateRireki", "　　前回請求額                     ：" & apZenRireki_lngMoneySeikyu)
    Call asPutLog("afCreateRireki", "　　前月課金税差額計算値           ：" & Round2((apZenRireki_lngMoneySaikeisan + apZenRireki_lngMoneySeikyu_Shiiresaki + apZenRireki_lngMoneySeikyu_Sonota) * apcurZenTaxRate, 0) - Round2(apZenRireki_lngMoneySeikyu * apcurZenTaxRate, 0))
    
On Error GoTo Err_Proc
    
    '◆◇ D_請求書履歴にﾃﾞｰﾀ登録 ◇◆
    If apintUpdFlg = 0 Then

        'SQL文作成
        dbSQL = ""
        dbSQL = dbSQL & "INSERT INTO D_請求書履歴 "
        dbSQL = dbSQL & "(請求書番号"
        dbSQL = dbSQL & ",締ID"
        dbSQL = dbSQL & ",締名称"
        dbSQL = dbSQL & ",企業区分"
        dbSQL = dbSQL & ",企業CD"
        dbSQL = dbSQL & ",店舗CD"
        dbSQL = dbSQL & ",課金区分"
        dbSQL = dbSQL & ",利用期間自"
        dbSQL = dbSQL & ",利用期間至"
        dbSQL = dbSQL & ",入金予定日"
        dbSQL = dbSQL & ",仕入確定額"
        dbSQL = dbSQL & ",当月請求金額"
        dbSQL = dbSQL & ",当月消費税"
        dbSQL = dbSQL & ",前月請求金額"
        dbSQL = dbSQL & ",前月再計算請求金額"
        dbSQL = dbSQL & ",前月課金差額"
        dbSQL = dbSQL & ",前月課金税差額"
        dbSQL = dbSQL & ",発行ﾌﾗｸﾞ"
        dbSQL = dbSQL & ",締日"
        dbSQL = dbSQL & ",加入金額"
        dbSQL = dbSQL & ",課金額"
        dbSQL = dbSQL & ",調整金額1"
        dbSQL = dbSQL & ",調整項目名1"
        dbSQL = dbSQL & ",調整金額2"
        dbSQL = dbSQL & ",調整項目名2"
        dbSQL = dbSQL & ",ﾏｽﾀ登録料"
        dbSQL = dbSQL & ",操作指導料"
        dbSQL = dbSQL & ",更新日付"
        dbSQL = dbSQL & ",買掛締ﾌﾗｸﾞ"
        dbSQL = dbSQL & ",処理区分"
        dbSQL = dbSQL & ",備考1"
        dbSQL = dbSQL & ",得意先CD"
        dbSQL = dbSQL & ",郵便番号"
        dbSQL = dbSQL & ",社名"
        dbSQL = dbSQL & ",住所1"
        dbSQL = dbSQL & ",住所2"
        dbSQL = dbSQL & ",部署"
        dbSQL = dbSQL & ",代表者名"
        dbSQL = dbSQL & ",役職"
        dbSQL = dbSQL & ",自動引落区分"
        dbSQL = dbSQL & ",請求処理日"
        dbSQL = dbSQL & ") "
        dbSQL = dbSQL & "SELECT "
        dbSQL = dbSQL & " '" & apRireki_varSeikyuNo & "' AS 請求書番号"
        dbSQL = dbSQL & "," & aptypeSeikyuInfo.strSimeId & " AS 締ID"
        dbSQL = dbSQL & ",'" & aptypeSeikyuInfo.strSimeName & "' AS 締名称"
        dbSQL = dbSQL & ",企業区分"
        dbSQL = dbSQL & ",企業CD"
        dbSQL = dbSQL & "," & apMainTenpoCd & " AS 店舗CD"
        dbSQL = dbSQL & "," & apintMainKakinKbn & " AS 課金区分"
        '開始日(apMeisai_strSeikyuKikan_From)がセット済みで締年月初日と相違する場合、開始日をセット
        If apstrDSeikyuMainMst(P_CON_MST_KEIYAKU_STA_D, 0) <> "" And apstrDSeikyuMainMst(P_CON_MST_KEIYAKU_STA_D, 0) > aptypeSeikyuInfo.strSimeFrom Then
            dbSQL = dbSQL & ",'" & apstrDSeikyuMainMst(P_CON_MST_KEIYAKU_STA_D, 0) & "' AS 利用期間自"
        Else
            dbSQL = dbSQL & ",'" & aptypeSeikyuInfo.strSimeFrom & "' AS 利用期間自"
        End If
        '終了日(apMeisai_strSeikyuKikan_To)がセット済みで締年月末日と相違する場合、終了日をセット
        If apstrDSeikyuMainMst(P_CON_MST_KEIYAKU_END_D, 0) <> "" And apstrDSeikyuMainMst(P_CON_MST_KEIYAKU_END_D, 0) < aptypeSeikyuInfo.strSimeTo Then
            dbSQL = dbSQL & ",'" & apstrDSeikyuMainMst(P_CON_MST_KEIYAKU_END_D, 0) & "' AS 利用期間至"
        Else
            dbSQL = dbSQL & ",'" & aptypeSeikyuInfo.strSimeTo & "' AS 利用期間至"
        End If
        dbSQL = dbSQL & ",'" & apRireki_strNyukinYoteiDay & "' AS 入金予定日"
        dbSQL = dbSQL & "," & apRireki_lngMoneyShiireTotal & " AS 仕入確定額"
        dbSQL = dbSQL & ",加入金+課金額+調整金額1+調整金額2 AS 当月請求金額"
        dbSQL = dbSQL & ",ROUND((加入金+課金額+調整金額1+調整金額2)*" & GDP030_cgcurZei & ",0) AS 当月消費税"
        dbSQL = dbSQL & "," & apZenRireki_lngMoneySeikyu + apZenRireki_lngMoneySyohiZei & " AS 前月請求金額"
        dbSQL = dbSQL & "," & Round2((apZenRireki_lngMoneySaikeisan + apZenRireki_lngMoneySeikyu_Sonota) * (1 + apcurZenTaxRate), 0) & " AS 前月再計算請求金額"
        dbSQL = dbSQL & ",前月課金差額"
        dbSQL = dbSQL & ",前月消費税差額 AS 前月課金税差額"
        dbSQL = dbSQL & ",0 AS 発行ﾌﾗｸﾞ"
        dbSQL = dbSQL & ",'" & aptypeSeikyuInfo.strSimeTo & "' AS 締日"
        dbSQL = dbSQL & ",加入金 AS 加入金額"
        dbSQL = dbSQL & ",課金額"
        dbSQL = dbSQL & ",調整金額1"
        dbSQL = dbSQL & ",調整項目名1"
        dbSQL = dbSQL & ",調整金額2"
        dbSQL = dbSQL & ",調整項目名2"
        dbSQL = dbSQL & ",0 AS ﾏｽﾀ登録料"
        dbSQL = dbSQL & ",0 AS 操作指導料"
        dbSQL = dbSQL & ",'" & apstrUpdateTime & "' AS 更新日付"
        dbSQL = dbSQL & "," & apRireki_intKaikakeFlg & " AS 買掛締ﾌﾗｸﾞ"
        dbSQL = dbSQL & "," & apMainShimeKbn & " AS 処理区分"
        dbSQL = dbSQL & ",備考 AS 備考1"
        dbSQL = dbSQL & ",得意先CD"
        dbSQL = dbSQL & ",郵便番号"
        dbSQL = dbSQL & ",社名"
        dbSQL = dbSQL & ",住所1"
        dbSQL = dbSQL & ",住所2"
        dbSQL = dbSQL & ",部署"
        dbSQL = dbSQL & ",代表者名"
        dbSQL = dbSQL & ",役職"
        dbSQL = dbSQL & ",自動引落区分"
        dbSQL = dbSQL & ",'" & Left(apstrUpdateTime, 10) & "' AS 請求処理日"
        dbSQL = dbSQL & " FROM "
        dbSQL = dbSQL & "(SELECT"
        dbSQL = dbSQL & " D_請求.企業区分"
        dbSQL = dbSQL & ",D_請求.企業CD"
        dbSQL = dbSQL & "," & apstrDSeikyuMainMst(P_CON_MST_KANYUKIN, 0) & " 加入金"
        dbSQL = dbSQL & "," & apRireki_lngMoneyKakin + apMeisai_lngMoneyNebiki & " 課金額"
        dbSQL = dbSQL & "," & apZenRireki_lngMoneySaikeisan + apZenRireki_lngMoneySeikyu_Shiiresaki - apZenRireki_lngMoneyKakin & " 前月課金差額"
        dbSQL = dbSQL & "," & Round2((apZenRireki_lngMoneySaikeisan + apZenRireki_lngMoneySeikyu_Shiiresaki + apZenRireki_lngMoneySeikyu_Sonota) * apcurZenTaxRate, 0) - Round2(apZenRireki_lngMoneySeikyu * apcurZenTaxRate, 0) & " 前月消費税差額"
        dbSQL = dbSQL & ",D_請求.調整項目名1"
        dbSQL = dbSQL & ",D_請求.調整項目名2"
        dbSQL = dbSQL & ",D_請求.調整金額1"
        dbSQL = dbSQL & ",D_請求.調整金額2"
        dbSQL = dbSQL & ",D_請求.備考"
        If apMainTenpoCd = 0 Then
            'D_請求の情報を取得する場合
            dbSQL = dbSQL & ",ISNULL(D_請求.得意先CD,0) AS 得意先CD"
            dbSQL = dbSQL & ",D_請求.郵便番号"
            dbSQL = dbSQL & ",CASE WHEN ISNULL(D_請求.社名,'') > '' THEN D_請求.社名 ELSE TMP_名称.名称 END AS 社名"
            dbSQL = dbSQL & ",D_請求.住所1"
            dbSQL = dbSQL & ",D_請求.住所2"
            dbSQL = dbSQL & ",D_請求.部署"
            dbSQL = dbSQL & ",D_請求.代表者名"
            dbSQL = dbSQL & ",D_請求.役職"
            dbSQL = dbSQL & ",D_請求.自動引落区分"
        Else
            'D_請求個別の情報を取得する場合
            dbSQL = dbSQL & ",CASE WHEN D_請求個別.得意先CD IS NOT NULL THEN D_請求個別.得意先CD ELSE ISNULL(D_請求.得意先CD,0) END AS 得意先CD"
            dbSQL = dbSQL & ",CASE WHEN ISNULL(D_請求個別.社名,'') > '' THEN D_請求個別.郵便番号 ELSE D_請求.郵便番号 END AS 郵便番号"
            dbSQL = dbSQL & ",CASE WHEN ISNULL(D_請求個別.社名,'') > '' THEN D_請求個別.社名 ELSE (CASE WHEN ISNULL(D_請求.社名,'') > '' THEN D_請求.社名 ELSE TMP_名称.名称 END) END AS 社名"
            dbSQL = dbSQL & ",CASE WHEN ISNULL(D_請求個別.社名,'') > '' THEN D_請求個別.住所1 ELSE D_請求.住所1 END AS 住所1"
            dbSQL = dbSQL & ",CASE WHEN ISNULL(D_請求個別.社名,'') > '' THEN D_請求個別.住所2 ELSE D_請求.住所2 END AS 住所2"
            dbSQL = dbSQL & ",CASE WHEN ISNULL(D_請求個別.社名,'') > '' THEN D_請求個別.部署 ELSE D_請求.部署 END AS 部署"
            dbSQL = dbSQL & ",CASE WHEN ISNULL(D_請求個別.社名,'') > '' THEN ISNULL(D_請求個別.代表者名,'') ELSE D_請求.代表者名 END AS 代表者名"
            dbSQL = dbSQL & ",CASE WHEN ISNULL(D_請求個別.社名,'') > '' THEN D_請求個別.役職 ELSE D_請求.役職 END AS 役職"
            dbSQL = dbSQL & ",D_請求個別.自動引落区分"
        End If
        dbSQL = dbSQL & " FROM D_請求 "
        If apMainTenpoCd <> 0 Then
            dbSQL = dbSQL & " LEFT JOIN D_請求個別 "
            dbSQL = dbSQL & " ON D_請求個別.企業区分 = D_請求.企業区分 "
            dbSQL = dbSQL & " AND D_請求個別.企業CD = D_請求.企業CD "
            dbSQL = dbSQL & " AND D_請求個別.店舗CD = " & apMainTenpoCd
        End If
        dbSQL = dbSQL & " LEFT JOIN "
        dbSQL = dbSQL & "(SELECT"
        Select Case apMainKigyoKbn
        Case KBN_KIGYO
            dbSQL = dbSQL & " M_企業.企業CD AS コード"
            dbSQL = dbSQL & ",M_企業.企業名称 AS 名称"
            dbSQL = dbSQL & " FROM M_企業"
        Case KBN_TORIHIKISAKI
            dbSQL = dbSQL & " M_仕入先.仕入先CD AS コード"
            dbSQL = dbSQL & ",M_仕入先.仕入先名称 AS 名称"
            dbSQL = dbSQL & " FROM M_仕入先"
        Case Else
            dbSQL = dbSQL & " M_ﾒｰｶｰ.ASPITﾒｰｶｰCD AS コード"
            dbSQL = dbSQL & ",M_ﾒｰｶｰ.ﾒｰｶｰ名称 AS 名称"
            dbSQL = dbSQL & " FROM M_ﾒｰｶｰ"
        End Select
        dbSQL = dbSQL & ") AS TMP_名称"
        dbSQL = dbSQL & " ON TMP_名称.コード = D_請求.企業CD"
        dbSQL = dbSQL & " WHERE D_請求.企業区分=" & apMainKigyoKbn
        dbSQL = dbSQL & " AND D_請求.企業CD=" & apMainKigyoCd
        dbSQL = dbSQL & ") AS WD_請求 "
    Else
        dbSQL = "Update D_請求書履歴 SET "
        dbSQL = dbSQL & " 課金区分 = " & apintMainKakinKbn
        dbSQL = dbSQL & ",発行ﾌﾗｸﾞ = 0"     '発行ﾌﾗｸﾞの初期化
        dbSQL = dbSQL & ",買掛締ﾌﾗｸﾞ = " & apRireki_intKaikakeFlg
        dbSQL = dbSQL & ",仕入確定額 = " & apRireki_lngMoneyShiireTotal
        dbSQL = dbSQL & ",当月請求金額 = CASE WHEN D_請求書履歴.前月調整区分1=0 THEN D_請求書履歴.調整金額1 ELSE 0 END"
        dbSQL = dbSQL & "             + CASE WHEN D_請求書履歴.前月調整区分2=0 THEN D_請求書履歴.調整金額2 ELSE 0 END"
        dbSQL = dbSQL & "             + CASE WHEN D_請求書履歴.前月調整区分3=0 THEN D_請求書履歴.調整金額3 ELSE 0 END"
        dbSQL = dbSQL & "             + CASE WHEN D_請求書履歴.前月調整区分4=0 THEN D_請求書履歴.調整金額4 ELSE 0 END"
        dbSQL = dbSQL & "             + CASE WHEN D_請求書履歴.前月調整区分5=0 THEN D_請求書履歴.調整金額5 ELSE 0 END"
        dbSQL = dbSQL & "             + CASE WHEN D_請求書履歴.前月調整区分6=0 THEN D_請求書履歴.調整金額6 ELSE 0 END"
        dbSQL = dbSQL & "             + CASE WHEN D_請求書履歴.前月調整区分7=0 THEN D_請求書履歴.調整金額7 ELSE 0 END"
        dbSQL = dbSQL & "             + CASE WHEN D_請求書履歴.前月調整区分8=0 THEN D_請求書履歴.調整金額8 ELSE 0 END"
        dbSQL = dbSQL & "             + CASE WHEN D_請求書履歴.前月調整区分9=0 THEN D_請求書履歴.調整金額9 ELSE 0 END"
        dbSQL = dbSQL & "             + CASE WHEN D_請求書履歴.前月調整区分10=0 THEN D_請求書履歴.調整金額10 ELSE 0 END"
        dbSQL = dbSQL & "              + D_請求書履歴.ﾏｽﾀ登録料 + D_請求書履歴.操作指導料 + D_請求書履歴.加入金額 + " & apRireki_lngMoneyKakin + apMeisai_lngMoneyNebiki
        dbSQL = dbSQL & ",当月消費税   =ROUND((D_請求書履歴.ﾏｽﾀ登録料 + D_請求書履歴.操作指導料 + D_請求書履歴.加入金額"
        dbSQL = dbSQL & "             + CASE WHEN D_請求書履歴.前月調整区分1=0 THEN D_請求書履歴.調整金額1 ELSE 0 END"
        dbSQL = dbSQL & "             + CASE WHEN D_請求書履歴.前月調整区分2=0 THEN D_請求書履歴.調整金額2 ELSE 0 END"
        dbSQL = dbSQL & "             + CASE WHEN D_請求書履歴.前月調整区分3=0 THEN D_請求書履歴.調整金額3 ELSE 0 END"
        dbSQL = dbSQL & "             + CASE WHEN D_請求書履歴.前月調整区分4=0 THEN D_請求書履歴.調整金額4 ELSE 0 END"
        dbSQL = dbSQL & "             + CASE WHEN D_請求書履歴.前月調整区分5=0 THEN D_請求書履歴.調整金額5 ELSE 0 END"
        dbSQL = dbSQL & "             + CASE WHEN D_請求書履歴.前月調整区分6=0 THEN D_請求書履歴.調整金額6 ELSE 0 END"
        dbSQL = dbSQL & "             + CASE WHEN D_請求書履歴.前月調整区分7=0 THEN D_請求書履歴.調整金額7 ELSE 0 END"
        dbSQL = dbSQL & "             + CASE WHEN D_請求書履歴.前月調整区分8=0 THEN D_請求書履歴.調整金額8 ELSE 0 END"
        dbSQL = dbSQL & "             + CASE WHEN D_請求書履歴.前月調整区分9=0 THEN D_請求書履歴.調整金額9 ELSE 0 END"
        dbSQL = dbSQL & "             + CASE WHEN D_請求書履歴.前月調整区分10=0 THEN D_請求書履歴.調整金額10 ELSE 0 END"
        dbSQL = dbSQL & "             + " & apRireki_lngMoneyKakin + apMeisai_lngMoneyNebiki & ") * " & GDP030_cgcurZei & ",0)"
        dbSQL = dbSQL & ",課金額 = " & apRireki_lngMoneyKakin + apMeisai_lngMoneyNebiki
        dbSQL = dbSQL & ",前月請求金額 = " & apZenRireki_lngMoneySeikyu + apZenRireki_lngMoneySyohiZei
        dbSQL = dbSQL & ",前月再計算請求金額 = D_請求書履歴.前月調整金税差額 + " & Round2((apZenRireki_lngMoneySaikeisan + apZenRireki_lngMoneySeikyu_Shiiresaki + apZenRireki_lngMoneySeikyu_Sonota) * (1 + apcurZenTaxRate), 0)
        dbSQL = dbSQL & "             + CASE WHEN D_請求書履歴.前月調整区分1=1 THEN D_請求書履歴.調整金額1 ELSE 0 END"
        dbSQL = dbSQL & "             + CASE WHEN D_請求書履歴.前月調整区分2=1 THEN D_請求書履歴.調整金額2 ELSE 0 END"
        dbSQL = dbSQL & "             + CASE WHEN D_請求書履歴.前月調整区分3=1 THEN D_請求書履歴.調整金額3 ELSE 0 END"
        dbSQL = dbSQL & "             + CASE WHEN D_請求書履歴.前月調整区分4=1 THEN D_請求書履歴.調整金額4 ELSE 0 END"
        dbSQL = dbSQL & "             + CASE WHEN D_請求書履歴.前月調整区分5=1 THEN D_請求書履歴.調整金額5 ELSE 0 END"
        dbSQL = dbSQL & "             + CASE WHEN D_請求書履歴.前月調整区分6=1 THEN D_請求書履歴.調整金額6 ELSE 0 END"
        dbSQL = dbSQL & "             + CASE WHEN D_請求書履歴.前月調整区分7=1 THEN D_請求書履歴.調整金額7 ELSE 0 END"
        dbSQL = dbSQL & "             + CASE WHEN D_請求書履歴.前月調整区分8=1 THEN D_請求書履歴.調整金額8 ELSE 0 END"
        dbSQL = dbSQL & "             + CASE WHEN D_請求書履歴.前月調整区分9=1 THEN D_請求書履歴.調整金額9 ELSE 0 END"
        dbSQL = dbSQL & "             + CASE WHEN D_請求書履歴.前月調整区分10=1 THEN D_請求書履歴.調整金額10 ELSE 0 END"
        dbSQL = dbSQL & ",前月課金差額 = " & apZenRireki_lngMoneySaikeisan + apZenRireki_lngMoneySeikyu_Shiiresaki - apZenRireki_lngMoneyKakin
        dbSQL = dbSQL & "             + CASE WHEN D_請求書履歴.前月調整区分1=1 THEN D_請求書履歴.調整金額1 ELSE 0 END"
        dbSQL = dbSQL & "             + CASE WHEN D_請求書履歴.前月調整区分2=1 THEN D_請求書履歴.調整金額2 ELSE 0 END"
        dbSQL = dbSQL & "             + CASE WHEN D_請求書履歴.前月調整区分3=1 THEN D_請求書履歴.調整金額3 ELSE 0 END"
        dbSQL = dbSQL & "             + CASE WHEN D_請求書履歴.前月調整区分4=1 THEN D_請求書履歴.調整金額4 ELSE 0 END"
        dbSQL = dbSQL & "             + CASE WHEN D_請求書履歴.前月調整区分5=1 THEN D_請求書履歴.調整金額5 ELSE 0 END"
        dbSQL = dbSQL & "             + CASE WHEN D_請求書履歴.前月調整区分6=1 THEN D_請求書履歴.調整金額6 ELSE 0 END"
        dbSQL = dbSQL & "             + CASE WHEN D_請求書履歴.前月調整区分7=1 THEN D_請求書履歴.調整金額7 ELSE 0 END"
        dbSQL = dbSQL & "             + CASE WHEN D_請求書履歴.前月調整区分8=1 THEN D_請求書履歴.調整金額8 ELSE 0 END"
        dbSQL = dbSQL & "             + CASE WHEN D_請求書履歴.前月調整区分9=1 THEN D_請求書履歴.調整金額9 ELSE 0 END"
        dbSQL = dbSQL & "             + CASE WHEN D_請求書履歴.前月調整区分10=1 THEN D_請求書履歴.調整金額10 ELSE 0 END"
        dbSQL = dbSQL & ",前月課金税差額 = D_請求書履歴.前月調整金税差額 + " & Round2((apZenRireki_lngMoneySaikeisan + apZenRireki_lngMoneySeikyu_Shiiresaki + apZenRireki_lngMoneySeikyu_Sonota) * apcurZenTaxRate, 0) - Round2(apZenRireki_lngMoneySeikyu * apcurZenTaxRate, 0)
        dbSQL = dbSQL & ",入金予定日 = '" & apRireki_strNyukinYoteiDay & "'"
        dbSQL = dbSQL & ",処理区分 = " & apMainShimeKbn
        dbSQL = dbSQL & ",得意先CD = ISNULL(TMP_請求マスタ情報.得意先CD,0)"
        dbSQL = dbSQL & ",郵便番号 = TMP_請求マスタ情報.郵便番号"
        dbSQL = dbSQL & ",社名 = CASE WHEN ISNULL(TMP_請求マスタ情報.社名,'') = '' THEN TMP_名称.名称 ELSE TMP_請求マスタ情報.社名 END"
        dbSQL = dbSQL & ",住所1 = TMP_請求マスタ情報.住所1"
        dbSQL = dbSQL & ",住所2 = TMP_請求マスタ情報.住所2"
        dbSQL = dbSQL & ",部署 = TMP_請求マスタ情報.部署"
        dbSQL = dbSQL & ",代表者名 = TMP_請求マスタ情報.代表者名"
        dbSQL = dbSQL & ",役職 = TMP_請求マスタ情報.役職"
        dbSQL = dbSQL & ",自動引落区分 = TMP_請求マスタ情報.自動引落区分"
        dbSQL = dbSQL & ",請求処理日 = '" & Left(apstrUpdateTime, 10) & "'"
        dbSQL = dbSQL & ",更新日付 = '" & apstrUpdateTime & "'"
        dbSQL = dbSQL & " FROM D_請求書履歴"
        If apMainTenpoCd = 0 Then
            'D_請求の情報を取得する場合
            dbSQL = dbSQL & " LEFT JOIN D_請求"
            dbSQL = dbSQL & " AS TMP_請求マスタ情報"
            dbSQL = dbSQL & " ON TMP_請求マスタ情報.企業区分 = D_請求書履歴.企業区分"
            dbSQL = dbSQL & " AND TMP_請求マスタ情報.企業CD = D_請求書履歴.企業CD"
        Else
            'D_請求個別の情報を取得する場合
            dbSQL = dbSQL & " LEFT JOIN ("
            dbSQL = dbSQL & "   SELECT"
            dbSQL = dbSQL & "    D_請求個別.企業区分"
            dbSQL = dbSQL & "   ,D_請求個別.企業CD"
            dbSQL = dbSQL & "   ,D_請求個別.店舗CD"
            dbSQL = dbSQL & "   ,CASE WHEN D_請求個別.得意先CD IS NULL THEN ISNULL(D_請求.得意先CD,0) ELSE D_請求個別.得意先CD END AS 得意先CD"
            dbSQL = dbSQL & "   ,CASE WHEN ISNULL(D_請求個別.社名,'') = '' THEN D_請求.郵便番号 ELSE D_請求個別.郵便番号 END AS 郵便番号"
            dbSQL = dbSQL & "   ,CASE WHEN ISNULL(D_請求個別.社名,'') = '' THEN D_請求.社名 ELSE D_請求個別.社名 END AS 社名"
            dbSQL = dbSQL & "   ,CASE WHEN ISNULL(D_請求個別.社名,'') = '' THEN D_請求.住所1 ELSE D_請求個別.住所1 END AS 住所1"
            dbSQL = dbSQL & "   ,CASE WHEN ISNULL(D_請求個別.社名,'') = '' THEN D_請求.住所2 ELSE D_請求個別.住所2 END AS 住所2"
            dbSQL = dbSQL & "   ,CASE WHEN ISNULL(D_請求個別.社名,'') = '' THEN D_請求.部署 ELSE D_請求個別.部署 END AS 部署"
            dbSQL = dbSQL & "   ,CASE WHEN ISNULL(D_請求個別.社名,'') = '' THEN D_請求.代表者名 ELSE ISNULL(D_請求個別.代表者名,'') END AS 代表者名"
            dbSQL = dbSQL & "   ,CASE WHEN ISNULL(D_請求個別.社名,'') = '' THEN D_請求.役職 ELSE D_請求個別.役職 END AS 役職"
            dbSQL = dbSQL & "   ,D_請求個別.自動引落区分"
            dbSQL = dbSQL & "   FROM D_請求個別"
            dbSQL = dbSQL & "   LEFT JOIN D_請求"
            dbSQL = dbSQL & "   ON D_請求.企業区分 = D_請求個別.企業区分"
            dbSQL = dbSQL & "   AND D_請求.企業CD = D_請求個別.企業CD"
            dbSQL = dbSQL & " ) AS TMP_請求マスタ情報"
            dbSQL = dbSQL & " ON TMP_請求マスタ情報.企業区分 = D_請求書履歴.企業区分"
            dbSQL = dbSQL & " AND TMP_請求マスタ情報.企業CD = D_請求書履歴.企業CD"
            dbSQL = dbSQL & " AND TMP_請求マスタ情報.店舗CD = D_請求書履歴.店舗CD"
        End If
        dbSQL = dbSQL & " LEFT JOIN "
        dbSQL = dbSQL & "(SELECT"
        Select Case apMainKigyoKbn
        Case KBN_KIGYO
            dbSQL = dbSQL & " M_企業.企業CD AS コード"
            dbSQL = dbSQL & ",M_企業.企業名称 AS 名称"
            dbSQL = dbSQL & " FROM M_企業"
        Case KBN_TORIHIKISAKI
            dbSQL = dbSQL & " M_仕入先.仕入先CD AS コード"
            dbSQL = dbSQL & ",M_仕入先.仕入先名称 AS 名称"
            dbSQL = dbSQL & " FROM M_仕入先"
        Case Else
            dbSQL = dbSQL & " M_ﾒｰｶｰ.ASPITﾒｰｶｰCD AS コード"
            dbSQL = dbSQL & ",M_ﾒｰｶｰ.ﾒｰｶｰ名称 AS 名称"
            dbSQL = dbSQL & " FROM M_ﾒｰｶｰ"
        End Select
        dbSQL = dbSQL & ") AS TMP_名称"
        dbSQL = dbSQL & " ON TMP_名称.コード = D_請求書履歴.企業CD"
        dbSQL = dbSQL & " WHERE D_請求書履歴.請求書番号 = '" & apRireki_varSeikyuNo & "'"
    End If
    
    If Not (cAdoExecSql(dbSQL, False)) Then
        Call asPutDBErrLog("afCreateRireki", dbSQL)
        Exit Function
    End If
    
    If apintUpdFlg = 0 And apstrDSeikyuMainMst(P_CON_MST_KANYUKIN, 0) <> "0" Then
        
        dbSQL = ""
        dbSQL = "UPDATE D_請求 SET 初回ﾌﾗｸﾞ=0"
        dbSQL = dbSQL & " WHERE 企業区分=" & apMainKigyoKbn
        dbSQL = dbSQL & "   AND 企業CD=" & apMainKigyoCd
        If Not (cAdoExecSql(dbSQL, False)) Then
            Call asPutDBErrLog("afCreateRireki", dbSQL)
            Exit Function
        End If
    
    End If

    afCreateRireki = True
    Exit Function
Err_Proc:
    Call asPutErrLog("afCreateRireki")
End Function



Private Sub asShiftDayToWeekDay(ByRef rstrDay As String)
'************************************************************************
'*  関数名　　: Private Sub asShiftDayToWeekDay()
'*  版数　　　: 001
'*  機能概要　: 指定年月日を平日までシフト
'*  引数　　　: rstrDay : 対象年月日(OUT)
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/11/27 Ver 001 版数を001とする  by 鈴木
'************************************************************************
    Dim xIdx As Integer
    Dim xintShiftDay As Integer
    Dim xSyukusai() As String
    
    '祝祭日の一覧を取得
    dbSQL = ""
    dbSQL = dbSQL & "SELECT 年月日"
    dbSQL = dbSQL & "  FROM M_祝祭日"
    dbSQL = dbSQL & " WHERE 年月日 >= '" & rstrDay & "'"
    dbSQL = dbSQL & " ORDER BY 年月日"
    Select Case cDaoSel2Mem(dbSQL, xSyukusai())
        Case SQL_NG         '【ｴﾗｰ】
            Call asPutDBErrLog("asShiftDayToWeekDay", dbSQL)
            Exit Sub
        Case SQL_DATA_NONE  '【ﾃﾞｰﾀなし】
            'ﾀﾞﾐｰの配列セット
            ReDim xSyukusai(0, 0)
            xSyukusai(0, 0) = "9999/99/99"
    End Select

    '指定日が平日になるまで未来にずらす
    Do
        xintShiftDay = 0
        Select Case Weekday(rstrDay)
            Case 7
                '土曜の場合 ⇒ 2日ずらす
                xintShiftDay = 2
            Case 1
                '日曜の場合 ⇒ 1日ずらす
                xintShiftDay = 1
            Case Else
                '土日以外の場合 ⇒ 祝祭日か判定し、そうである場合1日ずらす
                For xIdx = 0 To UBound(xSyukusai, 2)
                    Select Case True
                        Case xSyukusai(0, xIdx) < rstrDay
                            '次の祝日へ
                        Case xSyukusai(0, xIdx) = rstrDay
                            '指定日が祝祭日
                            xintShiftDay = 1
                            Exit For
                        Case xSyukusai(0, xIdx) > rstrDay
                            '指定日以降になったのでループを抜ける
                            Exit For
                    End Select
                Next
        End Select
        
        '平日の場合処理を抜ける
        If xintShiftDay = 0 Then Exit Do
        
        '入金予定日をずらす
        rstrDay = Format(DateAdd("d", xintShiftDay, rstrDay), "yyyy/mm/dd")
    Loop

End Sub



Private Sub asMoveArray(ByRef pMoveFromAry() As String _
                        , ByRef pMoveToAry() As String _
                        , ByVal pKigyoKbn As String _
                        , Optional ByVal pDelFlg As Integer = 1 _
                        , Optional ByVal pAddFlg As Integer = 1)
'************************************************************************
'*  関数名　　: asMoveArray
'*  版数　　　: 001
'*  機能概要　: 配列の設定
'*  引数　　　: pMoveFromAry : 移動元配列
'*      　　　: pMoveToAry   : 移動先配列
'*      　　　: pKigyoKbn    : 企業区分
'*      　　　: pDelFlg      : 移動元配列削除ﾌﾗｸﾞ
'*      　　　: pAddFlg      : 積み上げフラグ
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2006/01/26 Ver 001 初版  by 山村
'*          　: 2009/05/08 Ver 002 システム別の下限・上限金額に対応 by 鈴木
'*          　: 2009/11/27 Ver 003 ログ出力を追加 by 鈴木
'************************************************************************
    Dim xIdx        As Integer  'ﾙｰﾌﾟｶｳﾝﾀ
    Dim xRow        As Integer  'ｶｳﾝﾀ
    Dim xCol        As Integer  'ｶｳﾝﾀ
    
    '========== ログ出力 ==========
    If pAddFlg = 1 Then
        Call asPutLog("asMoveArray", "配列移動・課金積上げループ処理開始")
    Else
        Call asPutLog("asMoveArray", "配列移動ループ処理開始")
    End If
    
    xRow = cGetArrayCount(pMoveToAry)
    
    '▼▼▼▼▼ 移動元配列によるループ - ここから ▼▼▼▼▼
    For xIdx = 0 To (cGetArrayCount(pMoveFromAry) - 1)
        
        If apintZenkaiKbn = pMoveFromAry(P_CON_MEISAI_FLG_ZENGETSU, xIdx) Then
            '前月ﾌﾗｸﾞが一致したものだけ移動先配列の末尾にデータ追加
            ReDim Preserve pMoveToAry(P_CON_MEISAI_KIGYO_KBN, xRow)
            For xCol = 0 To P_CON_MEISAI_MONEY_SEIKYU_MOTO
                pMoveToAry(xCol, xRow) = pMoveFromAry(xCol, xIdx)
                'Debug.Print pMoveFromAry(xCol, xIdx)
                If pAddFlg = 1 Then
                    If IsNumeric(pMoveFromAry(xCol, xIdx)) And xCol = P_CON_MEISAI_MONEY_SEIKYU Then
                        Select Case apMainKigyoKbn
                            Case KBN_TORIHIKISAKI  '★ 仕入先請求 ★
                                If (CInt(pMoveFromAry(P_CON_MEISAI_KAKIN_KBN, xIdx)) <> G_CON_KAKIN_KBN_SAFETY_GOODS) _
                                        And (CInt(pMoveFromAry(P_CON_MEISAI_KAKIN_KBN, xIdx)) <> G_CON_KAKIN_KBN_SAFETY_FIX) _
                                        And (CInt(pMoveFromAry(P_CON_MEISAI_KAKIN_KBN, xIdx)) <> G_CON_KAKIN_KBN_SAFETY_FIX_MAKER) _
                                        And (CInt(pMoveFromAry(P_CON_MEISAI_KAKIN_KBN, xIdx)) <> G_CON_KAKIN_KBN_MULTI_MAKER) Then
                                    'ASPIT課金
                                    aptypeKakinSum.lngKakin_Aspit = aptypeKakinSum.lngKakin_Aspit + pMoveFromAry(P_CON_MEISAI_MONEY_SEIKYU, xIdx)
                                Else
                                    '食の安心情報課金
                                    aptypeKakinSum.lngKakin_Safety = aptypeKakinSum.lngKakin_Safety + pMoveFromAry(P_CON_MEISAI_MONEY_SEIKYU, xIdx)
                                End If
                            
                            Case KBN_KIGYO  '★ 企業請求 ★
                                'ASPIT課金のみ
                                aptypeKakinSum.lngKakin_Aspit = aptypeKakinSum.lngKakin_Aspit + pMoveFromAry(P_CON_MEISAI_MONEY_SEIKYU, xIdx)
                            
                            Case KBN_MAKER  '★ メーカー請求 ★
                                '食の安心情報課金のみ
                                aptypeKakinSum.lngKakin_Safety = aptypeKakinSum.lngKakin_Safety + pMoveFromAry(P_CON_MEISAI_MONEY_SEIKYU, xIdx)
                                
                        End Select
                        '全体化金額
                        apRireki_lngMoneyKakin = apRireki_lngMoneyKakin + CLng(pMoveFromAry(P_CON_MEISAI_MONEY_SEIKYU, xIdx))
                        
                        '========== ログ出力 ==========
                        Call asPutLog("asMoveArray", "明細金額の積み上げ処理")
                        Call asPutLog("asMoveArray", "　　課金区分            ：" & pMoveFromAry(P_CON_MEISAI_KAKIN_KBN, xIdx))
                        Call asPutLog("asMoveArray", "　　明細金額            ：" & pMoveFromAry(P_CON_MEISAI_MONEY_SEIKYU, xIdx))
                        Call asPutLog("asMoveArray", "　　課金額(ASPIT)       ：" & aptypeKakinSum.lngKakin_Aspit)
                        Call asPutLog("asMoveArray", "　　課金額(食の安心情報)：" & aptypeKakinSum.lngKakin_Safety)
                        Call asPutLog("asMoveArray", "　　課金額(合計)        ：" & apRireki_lngMoneyKakin)
                        
                    End If
                End If
            Next
            pMoveToAry(P_CON_MEISAI_KIGYO_KBN, xRow) = pKigyoKbn
            xRow = xRow + 1
        End If
        
    Next
    '▲▲▲▲▲ 移動元配列によるループ - ここまで ▲▲▲▲▲
    
    If pDelFlg = 1 Then
        Erase pMoveFromAry
    End If
    
End Sub

Private Sub asMoveArray_Zen(ByRef pMoveFromAry() As String _
                            , ByRef pMoveToAry() As String _
                            , Optional ByVal pblnFlgMove As Boolean = True)
'************************************************************************
'*  関数名　　: asMoveArray_Zen
'*  版数　　　: 001
'*  機能概要　: 前月用配列の設定
'*  引数　　　: pMoveFromAry : 移動元配列
'*      　　　: pMoveToAry   : 移動先配列
'*      　　　: pblnFlgMove  : 配列移動ﾌﾗｸﾞ(True:移動を行う、False:金額積み上げのみで移動は行わない)
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2006/01/26 Ver 001 初版  by 山村
'*          　: 2009/05/08 Ver 002 システム別の下限・上限金額に対応
'*          　:                    複数課金区分に対応 by 鈴木
'*          　: 2009/11/04 Ver 003 下限額調整が行われた場合の前月通過額表示のバグ対応 by 鈴木
'*          　: 2009/11/27 Ver 004 ログ出力を追加 by 鈴木
'************************************************************************
    Dim xIdx          As Integer    'ﾙｰﾌﾟｶｳﾝﾀ
    Dim xRow          As Integer
    Dim xCol          As Integer
    Dim xlngZenSeikyu As Long       '前月請求額
    Dim xarrTempTbl() As String
    
    '========== ログ出力 ==========
    If pblnFlgMove Then
        Call asPutLog("asMoveArray_Zen", "配列移動・課金積上げループ処理開始(前月)")
    Else
        Call asPutLog("asMoveArray_Zen", "課金積上げループ処理開始(前月)")
    End If
    
    '▼▼▼▼▼ 移動元配列によるループ - ここから ▼▼▼▼▼
    For xIdx = 0 To cGetArrayCount(pMoveFromAry) - 1
        
        '----------------------------------------------
        '　明細金額に数値入力がある場合、集計用変数に積み上げる
        '----------------------------------------------
        If IsNumeric(pMoveFromAry(P_CON_MEISAI_MONEY_SEIKYU, xIdx)) Then
            Select Case apMainKigyoKbn
                Case KBN_TORIHIKISAKI  '★ 仕入先請求 ★
                    If (CInt(pMoveFromAry(P_CON_MEISAI_KAKIN_KBN, xIdx)) <> G_CON_KAKIN_KBN_SAFETY_GOODS) _
                            And (CInt(pMoveFromAry(P_CON_MEISAI_KAKIN_KBN, xIdx)) <> G_CON_KAKIN_KBN_SAFETY_FIX) _
                            And (CInt(pMoveFromAry(P_CON_MEISAI_KAKIN_KBN, xIdx)) <> G_CON_KAKIN_KBN_SAFETY_FIX_MAKER) Then
                        'ASPIT課金(課金区分が食の安心以外)
                        apZenRireki_lngMoneySaikeisan_Aspit = apZenRireki_lngMoneySaikeisan_Aspit + pMoveFromAry(P_CON_MEISAI_MONEY_SEIKYU, xIdx)
                    Else
                        '食の安心情報課金
                        apZenRireki_lngMoneySaikeisan_Safety = apZenRireki_lngMoneySaikeisan_Safety + pMoveFromAry(P_CON_MEISAI_MONEY_SEIKYU, xIdx)
                    End If
                
                Case KBN_KIGYO  '★ 企業請求 ★
                    'ASPIT課金のみ
                    apZenRireki_lngMoneySaikeisan_Aspit = apZenRireki_lngMoneySaikeisan_Aspit + pMoveFromAry(P_CON_MEISAI_MONEY_SEIKYU, xIdx)
                
                Case KBN_MAKER  '★ メーカー請求 ★
                    '食の安心情報課金のみ
                    apZenRireki_lngMoneySaikeisan_Safety = apZenRireki_lngMoneySaikeisan_Safety + pMoveFromAry(P_CON_MEISAI_MONEY_SEIKYU, xIdx)

            End Select
            '前月課金額再計算の変数に積み上げ
            apZenRireki_lngMoneySaikeisan = apZenRireki_lngMoneySaikeisan + pMoveFromAry(P_CON_MEISAI_MONEY_SEIKYU, xIdx)
            
            '========== ログ出力 ==========
            Call asPutLog("asMoveArray_Zen", "明細金額の積み上げ処理")
            Call asPutLog("asMoveArray_Zen", "　　課金区分                ：" & pMoveFromAry(P_CON_MEISAI_KAKIN_KBN, xIdx))
            Call asPutLog("asMoveArray_Zen", "　　明細金額                ：" & pMoveFromAry(P_CON_MEISAI_MONEY_SEIKYU, xIdx))
            Call asPutLog("asMoveArray_Zen", "　　再計算金額(ASPIT)       ：" & apZenRireki_lngMoneySaikeisan_Aspit)
            Call asPutLog("asMoveArray_Zen", "　　再計算金額(食の安心情報)：" & apZenRireki_lngMoneySaikeisan_Safety)
            Call asPutLog("asMoveArray_Zen", "　　再計算金額              ：" & apZenRireki_lngMoneySaikeisan)
            
        End If
        
        
        '----------------------------------------------
        '　課金区分が通過額の場合、前月明細額を取得
        '----------------------------------------------
        If CInt(pMoveFromAry(P_CON_MEISAI_KAKIN_KBN, xIdx)) = 2 Then
            xlngZenSeikyu = 0
            dbSQL = ""
            dbSQL = dbSQL & "SELECT 明細金額"
            dbSQL = dbSQL & "  FROM D_請求書履歴明細"
            dbSQL = dbSQL & " WHERE 自企業CD   =  " & pMoveFromAry(P_CON_MEISAI_JIKIGYO_CD, xIdx)
            dbSQL = dbSQL & "   AND 企業CD     =  " & pMoveFromAry(P_CON_MEISAI_KIGYO_CD, xIdx)
            dbSQL = dbSQL & "   AND 店舗CD     =  " & pMoveFromAry(P_CON_MEISAI_TENPO_CD, xIdx)
            dbSQL = dbSQL & "   AND 請求書番号 = '" & apZenRireki_varSeikyuNo & "'"
            dbSQL = dbSQL & "   AND 前月ﾌﾗｸﾞ   = 0"
            dbSQL = dbSQL & "   AND 課金区分   = 2"
            dbSQL = dbSQL & "   AND 請求金額 Is Not Null"
            'SQL実行
            Select Case cDaoSel2Mem(dbSQL, xarrTempTbl)
                Case SQL_NG         '【ｴﾗｰ】
                    Call asPutDBErrLog("asMoveArray_Zen", dbSQL)
                    Exit Sub
                Case SQL_SUCCESS    '【ﾃﾞｰﾀあり】
                    xlngZenSeikyu = CLng(xarrTempTbl(0, 0))
            End Select
            
            If xlngZenSeikyu <> 0 Then
                '前月明細が存在する場合、再計算した明細との差をとる
                pMoveFromAry(P_CON_MEISAI_MONEY_MEISAI, xIdx) = pMoveFromAry(P_CON_MEISAI_MONEY_MEISAI, xIdx) - xlngZenSeikyu
            Else
                '前月明細額が取得できなかった場合、前月に下限額調整が行われているかチェック
                dbSQL = ""
                dbSQL = dbSQL & "SELECT *"
                dbSQL = dbSQL & "  FROM D_請求書履歴明細"
                dbSQL = dbSQL & " WHERE 請求書番号 = '" & apZenRireki_varSeikyuNo & "'"
                'dbSQL = dbSQL & "   AND 明細名称   = '課金調整額(ASPIT)'"  ← 2011/04/21 ｺﾒﾝﾄｱｳﾄ by 鈴木
                Select Case cDaoSel2Mem(dbSQL, apstrSyosaiLoopData())
                    Case SQL_NG         '【ｴﾗｰ】
                        Call asPutDBErrLog("asMoveArray_Zen", dbSQL)
                        Exit Sub
                    Case SQL_SUCCESS    '【ﾃﾞｰﾀあり】
                        dbSQL = ""
                        dbSQL = dbSQL & "SELECT 明細金額"
                        dbSQL = dbSQL & "  FROM D_請求書履歴明細"
                        dbSQL = dbSQL & " WHERE 自企業CD   =  " & pMoveFromAry(P_CON_MEISAI_JIKIGYO_CD, xIdx)
                        dbSQL = dbSQL & "   AND 企業CD     =  " & pMoveFromAry(P_CON_MEISAI_KIGYO_CD, xIdx)
                        dbSQL = dbSQL & "   AND 店舗CD     =  " & pMoveFromAry(P_CON_MEISAI_TENPO_CD, xIdx)
                        dbSQL = dbSQL & "   AND 請求書番号 = '" & apZenRireki_varSeikyuNo & "'"
                        dbSQL = dbSQL & "   AND 前月ﾌﾗｸﾞ   = 0"
                        dbSQL = dbSQL & "   AND 課金区分   = 2"
                        dbSQL = dbSQL & "   AND 元請求金額 Is Not Null"
                        'SQL実行
                        Select Case cDaoSel2Mem(dbSQL, xarrTempTbl)
                            Case SQL_NG         '【ｴﾗｰ】
                                Call asPutDBErrLog("asMoveArray_Zen", dbSQL)
                                Exit Sub
                            Case SQL_SUCCESS    '【ﾃﾞｰﾀあり】
                                xlngZenSeikyu = CLng(xarrTempTbl(0, 0))
                        End Select
                        '再計算明細との差をとる BB
                        pMoveFromAry(P_CON_MEISAI_MONEY_MEISAI, xIdx) = pMoveFromAry(P_CON_MEISAI_MONEY_MEISAI, xIdx) - xlngZenSeikyu
                End Select
            End If
            
            '========== ログ出力 ==========
            Call asPutLog("asMoveArray_Zen", "前月の明細額を取得")
            Call asPutLog("asMoveArray_Zen", "　　前月明細金額      ：" & xlngZenSeikyu)
            Call asPutLog("asMoveArray_Zen", "　　前月明細金額との差：" & pMoveFromAry(P_CON_MEISAI_MONEY_MEISAI, xIdx))
            
        End If
        
        
        '----------------------------------------------
        '　移動元配列から移動先配列にデータをコピー
        '----------------------------------------------
        If pblnFlgMove Then
            
            If CInt(pMoveFromAry(P_CON_MEISAI_KAKIN_KBN, xIdx)) = 2 Or CInt(pMoveFromAry(P_CON_MEISAI_KAKIN_KBN, xIdx)) = 9 Then
                '課金区分が料率・複合の場合
                If IsNumeric(pMoveFromAry(P_CON_MEISAI_MONEY_MEISAI, xIdx)) Then
                    '明細金額に数値入力がある場合
                    'If pMoveFromAry(P_CON_MEISAI_MONEY_MEISAI, xIdx) <> 0 Then  ← 2011/05/06 ｺﾒﾝﾄｱｳﾄ by 鈴木
                        '前月仕入額に差異がある場合
                        If IsNumeric(pMoveFromAry(P_CON_MEISAI_MONEY_SEIKYU, xIdx)) Then
                            apZenRireki_lngMoneySaikeisan_Aspit_Temp = apZenRireki_lngMoneySaikeisan_Aspit_Temp + pMoveFromAry(P_CON_MEISAI_MONEY_SEIKYU, xIdx)
                            pMoveFromAry(P_CON_MEISAI_MONEY_SEIKYU, xIdx) = "Null"
                        End If
                        pMoveFromAry(P_CON_MEISAI_MONEY_SEIKYU_MOTO, xIdx) = "Null"
                        '移動先配列の末尾にデータ追加
                        xRow = cGetArrayCount(pMoveToAry)
                        ReDim Preserve pMoveToAry(P_CON_MEISAI_KIGYO_KBN, xRow)
                        For xCol = 0 To P_CON_MEISAI_MONEY_SEIKYU_MOTO
                            pMoveToAry(xCol, xRow) = pMoveFromAry(xCol, xIdx)
                        Next
                        pMoveToAry(P_CON_MEISAI_KIGYO_KBN, xRow) = "0"
                    'End If  ← 2011/05/06 ｺﾒﾝﾄｱｳﾄ by 鈴木
                Else
                    '移動先配列の末尾にデータ追加
                    xRow = cGetArrayCount(pMoveToAry)
                    ReDim Preserve pMoveToAry(P_CON_MEISAI_KIGYO_KBN, xRow)
                    For xCol = 0 To P_CON_MEISAI_MONEY_SEIKYU_MOTO
                        pMoveToAry(xCol, xRow) = pMoveFromAry(xCol, xIdx)
                    Next
                    pMoveToAry(P_CON_MEISAI_KIGYO_KBN, xRow) = "0"
                End If
            End If
            
        End If
        
        
        
'*********************************** del-start Ver004 By 鈴木 システム別の上限・下限金額を追加
'        If CInt(pMoveFromAry(P_CON_MEISAI_KAKIN_KBN, xIdx)) = 2 Or CInt(pMoveFromAry(P_CON_MEISAI_KAKIN_KBN, xIdx)) = 9 Then
'            If CInt(pMoveFromAry(P_CON_MEISAI_KAKIN_KBN, xIdx)) = 2 Then
'                xZenShiire = 0
'                xWhere = ""
'                xWhere = xWhere & "     自企業CD   = " & pMoveFromAry(P_CON_MEISAI_JIKIGYO_CD, xIdx)
'                xWhere = xWhere & " AND 企業CD     =  " & pMoveFromAry(P_CON_MEISAI_KIGYO_CD, xIdx)
'                xWhere = xWhere & " AND 店舗CD     =  " & pMoveFromAry(P_CON_MEISAI_TENPO_CD, xIdx)
'                xWhere = xWhere & " AND 請求書番号 = '" & apZenRireki_varSeikyuNo & "'"
'                xWhere = xWhere & " AND 前月ﾌﾗｸﾞ   = 0"
'                xWhere = xWhere & " AND 課金区分   = 2"
'                xWhere = xWhere & " AND 請求金額 Is Not Null"
'                If Not (cDaoGetData("D_請求書履歴明細", "明細金額", xWhere, xZenShiire, False)) Then
'                    '【ｴﾗｰ】
'                    If dbErrNumber <> 0 Then
'                        Call csPutLog("asMoveArray_Zen", dbErrDescription, G_CON_NAME_ERR)
'                        Exit Sub
'                    End If
'                Else
'                    If xZenShiire <> 0 Then
'                        pMoveFromAry(P_CON_MEISAI_MONEY_MEISAI, xIdx) = pMoveFromAry(P_CON_MEISAI_MONEY_MEISAI, xIdx) - xZenShiire
'                    Else
'                        '前月に調整が行われた、または通過額がなかった場合
'                        '前月に下限額調整が行われているかチェック
'                        dbSQL = ""
'                        dbSQL = dbSQL & "SELECT *"
'                        dbSQL = dbSQL & "  FROM D_請求書履歴明細"
'                        dbSQL = dbSQL & " WHERE 請求書番号 = '" & apZenRireki_varSeikyuNo & "'"
'                        dbSQL = dbSQL & "   AND 明細名称   = '課金調整額(ASPIT)'"
'                        'SQL実行
'                        Select Case cDaoSel2Mem(dbSQL, apstrSyosaiLoopData())
'                        Case SQL_SUCCESS    '【ﾃﾞｰﾀあり】
'                            '行われている場合、前月通過金額を取得し明細金額から引く
'                            xWhere = ""
'                            xWhere = xWhere & "     自企業CD   = " & pMoveFromAry(P_CON_MEISAI_JIKIGYO_CD, xIdx)
'                            xWhere = xWhere & " AND 企業CD     =  " & pMoveFromAry(P_CON_MEISAI_KIGYO_CD, xIdx)
'                            xWhere = xWhere & " AND 店舗CD     =  " & pMoveFromAry(P_CON_MEISAI_TENPO_CD, xIdx)
'                            xWhere = xWhere & " AND 請求書番号 = '" & apZenRireki_varSeikyuNo & "'"
'                            xWhere = xWhere & " AND 前月ﾌﾗｸﾞ   = 0"
'                            xWhere = xWhere & " AND 課金区分   = 2"
'                            xWhere = xWhere & " AND 元請求金額 Is Not Null"
'                            If Not (cDaoGetData("D_請求書履歴明細", "明細金額", xWhere, xZenShiire, False)) Then
'                                '【ｴﾗｰ】
'                                If dbErrNumber <> 0 Then
'                                    Call csPutLog("asMoveArray_Zen", dbErrDescription, G_CON_NAME_ERR)
'                                    Exit Sub
'                                End If
'                            Else
'                                pMoveFromAry(P_CON_MEISAI_MONEY_MEISAI, xIdx) = pMoveFromAry(P_CON_MEISAI_MONEY_MEISAI, xIdx) - xZenShiire
'                            End If
'
'                        Case SQL_DATA_NONE  '【ﾃﾞｰﾀなし】
'                            '行われていない場合、そのまま
'                        Case SQL_NG         '【ｴﾗｰ】
'                            Call csPutLog("asMoveArray_Zen", dbErrDescription & "【SQL】" & dbSQL, G_CON_NAME_ERR)
'                            Exit Sub
'                        End Select
'                    End If
'                End If
'            End If
'
'            If IsNumeric(pMoveFromAry(P_CON_MEISAI_MONEY_MEISAI, xIdx)) Then
'                If pMoveFromAry(P_CON_MEISAI_MONEY_MEISAI, xIdx) <> 0 Then
'                    '前月仕入額に差異がある場合のみ
'                    If IsNumeric(pMoveFromAry(P_CON_MEISAI_MONEY_SEIKYU, xIdx)) Then
'                        apZenRireki_lngMoneySaikeisan_Aspit_Temp = apZenRireki_lngMoneySaikeisan_Aspit_Temp + pMoveFromAry(P_CON_MEISAI_MONEY_SEIKYU, xIdx)
'                        pMoveFromAry(P_CON_MEISAI_MONEY_SEIKYU, xIdx) = "Null"
'                    End If
'                    pMoveFromAry(P_CON_MEISAI_MONEY_SEIKYU_MOTO, xIdx) = "Null"
'                    '前月分を移行する場合課金が料率の場合のみ
'                    ReDim Preserve pMoveToAry(P_CON_MEISAI_MONEY_SEIKYU_MOTO, xRow)
'                    For xCol = 0 To P_CON_MEISAI_MONEY_SEIKYU_MOTO
'                        pMoveToAry(xCol, xRow) = pMoveFromAry(xCol, xIdx)
'                    Next
'                    xRow = xRow + 1
'                End If
'            Else
'                '前月分を移行する場合課金が料率の場合のみ
'                ReDim Preserve pMoveToAry(P_CON_MEISAI_MONEY_SEIKYU_MOTO, xRow)
'                For xCol = 0 To P_CON_MEISAI_MONEY_SEIKYU_MOTO
'                    pMoveToAry(xCol, xRow) = pMoveFromAry(xCol, xIdx)
'                Next
'                xRow = xRow + 1
'            End If
'        End If
'*********************************** del-end   Ver004 By 鈴木

    Next
    '▲▲▲▲▲ 移動元配列によるループ - ここまで ▲▲▲▲▲
    
    Erase pMoveFromAry
    
End Sub



Private Sub asMoveArray_Shiire_LowRank_Maker(ByRef pMstAry() As String _
                                            , ByVal pIdx As Integer _
                                            , ByRef pLowerAry() As String _
                                            , ByRef pUpperAry() As String)
'************************************************************************
'*  関数名　　: asMoveArray_Shiire_LowRank_Maker
'*  版数　　　: 001
'*  機能概要　: 下位メーカー配列の設定
'*  引数　　　: pMstAry   : 請求マスタ保持配列
'*      　　　: pIdx      : 請求マスタインデックス
'*      　　　: pLowerAry :
'*      　　　: pUpperAry : 移動先配列
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2006/01/26 Ver 001 初版  by 山村
'*          　: 2009/05/08 Ver 002 システム別の下限・上限金額に対応
'*          　:                    複数課金区分に対応 by 鈴木
'*          　: 2009/11/27 Ver 003 ログ出力を追加 by 鈴木
'************************************************************************
    Dim xIdx                    As Integer  'ﾙｰﾌﾟｶｳﾝﾀ
    Dim xlngMoneyKakin_Safety   As Long     '課金額(食の安心情報)
    Dim xblnChosei_Safety       As Boolean  '調整ﾌﾗｸﾞ(食の安心情報)
    Dim xlngZenKobetsuKakinGaku As Long     '前回個別課金額
    
    apintChoseiKbn = 0
    xlngMoneyKakin_Safety = 0
    xblnChosei_Safety = False
    
    '========== ログ出力 ==========
    Call asPutLog("asMoveArray_Shiire_LowRank_Maker", "配列移動ループ処理開始(下位メーカー)")
    
    '課金情報ｾｯﾄ
    Call asSetKakinData(pMstAry, pIdx)
    
    '----------------------------------------------
    '　課金額を変数に保持
    '----------------------------------------------
    '課金額を積上げ
    For xIdx = 0 To cGetArrayCount(pLowerAry) - 1
        If IsNumeric(pLowerAry(P_CON_MEISAI_MONEY_SEIKYU, xIdx)) Then
            xlngMoneyKakin_Safety = xlngMoneyKakin_Safety + CLng(pLowerAry(P_CON_MEISAI_MONEY_SEIKYU, xIdx))
        End If
    Next
    
    '========== ログ出力 ==========
    Call asPutLog("asMoveArray_Shiire_LowRank_Maker", "対象データ課金額を取得")
    Call asPutLog("asMoveArray_Shiire_LowRank_Maker", "　　食の安心情報課金額：" & xlngMoneyKakin_Safety)
    
    '----------------------------------------------
    '　課金額調整の有無をチェック
    '----------------------------------------------
    '● 食の安心情報課金額 ●
    If (xlngMoneyKakin_Safety <> 0) Then
        '食の安心情報課金額が0ではない場合
        
        If (xlngMoneyKakin_Safety < apKakinInfo_lngLimitLow_Safety) Then
            '下限額を下回る場合、請求額を下限額に合わせる
            xlngMoneyKakin_Safety = apKakinInfo_lngLimitLow_Safety
            apintChoseiKbn = 1
            xblnChosei_Safety = True
            '下限額を下回る場合、配列の食の安心情報課金をNull化
            For xIdx = 0 To cGetArrayCount(pLowerAry) - 1
                '食の安心情報課金の明細行
                pLowerAry(P_CON_MEISAI_MONEY_SEIKYU, xIdx) = "Null"
            Next
            '========== ログ出力 ==========
            Call asPutLog("asMoveArray_Shiire_LowRank_Maker", "【調整】通過額が請求下限額を下回っています")
            Call asPutLog("asMoveArray_Shiire_LowRank_Maker", "　　　　調整後食の安心情報課金額：" & apKakinInfo_lngLimitLow_Safety)
        End If
        
        If (xlngMoneyKakin_Safety > apKakinInfo_lngLimitHigh_Safety) And (apKakinInfo_lngLimitHigh_Safety <> 0) Then
            '上限額を上回る場合、請求額を上限額に合わせる(値引)　bbapKakinInfo_lngLimitHigh_Safety＝上限金額　　xlngMoneyKakin_Safety=食の安心情報課金金額
            '
            xlngMoneyKakin_Safety = xlngMoneyKakin_Safety - (xlngMoneyKakin_Safety - apKakinInfo_lngLimitHigh_Safety) 'コメントアウト 2010/10/21 higasiji
            aptypeKakinSum.lngNebiki_Safety = apKakinInfo_lngLimitHigh_Safety - xlngMoneyKakin_Safety
            
            
            xblnChosei_Safety = True ''請求額の入替えようﾌﾗｸﾞ
            '上限額を上回る場合、配列の食の安心情報課金をNull化
            For xIdx = 0 To cGetArrayCount(pLowerAry) - 1
                '食の安心情報課金の明細行
                pLowerAry(P_CON_MEISAI_MONEY_SEIKYU, xIdx) = "Null"
            Next
            '========== ログ出力 ==========
            Call asPutLog("asMoveArray_Shiire_LowRank_Maker", "【調整B】食の安心情報課金額が上限額を上回っています")
            Call asPutLog("asMoveArray_Shiire_LowRank_Maker", "　　　　値引額　　　　　　　　　：" & aptypeKakinSum.lngNebiki_Safety)
            Call asPutLog("asMoveArray_Shiire_LowRank_Maker", "　　　　値引後食の安心情報課金額：" & apKakinInfo_lngLimitHigh_Safety)
            
            If apMainKigyoCd = apMeisai_lngJKigyoCd Then
                '自社課金分のみデータ出力用変数に集計値をセット
                apMeisai_strSeikyuKikan_From = apMeisai_strSeikyuKikan_From_Temp
                apMeisai_strSeikyuKikan_To = apMeisai_strSeikyuKikan_To_Temp
                apMeisai_strMeisaiNm = G_CON_MEISAI_NAME_NEBIKI_SAFETY
                apKakinInfo_intKakinKbn = 5
    
                '明細行作成
                Call asSetMeisaiLine(apstrSeikyuMeisai, "0", CStr(aptypeKakinSum.lngNebiki_Safety))
            End If
            
        End If
        
    End If
    
    
    '----------------------------------------------
    '　前回個別請求額と同じ場合、配列移動フラグを立てない
    '----------------------------------------------
    apblnFlgMoveArray = True
    If apintZenkaiKbn = 1 Then
        If afGetZengetsuKakinKobetsu(apZenRireki_varSeikyuNo, apMeisai_lngJKigyoCd, 6, xlngZenKobetsuKakinGaku) Then
            If xlngZenKobetsuKakinGaku = xlngMoneyKakin_Safety Then
                apblnFlgMoveArray = False
            End If
        End If
    End If
    
    
    '----------------------------------------------
    '　調整後の課金額が存在する場合、明細出力
    '----------------------------------------------
    If xlngMoneyKakin_Safety <> 0 Then
        apMeisai_strSeikyuKikan_From = ""
        apMeisai_strSeikyuKikan_To = ""
        apKakinInfo_varRate = "Null"
        apKakinInfo_intKakinKbn = 9
        apMeisai_lngKigyoCd = 0
        apMeisai_lngTenpoCd = apstrSubLoopData(P_CON_SUB_TENPO_CD, aplngSubLoopIdx)
        
        'メーカー名称明細行追加
        If xblnChosei_Safety Then
            '課金区分が複合の場合、明細金額集約時に営業所・下位企業の複合と判別がつくように課金区分を変えておく
            If apKakinInfo_intKakinKbn = G_CON_KAKIN_KBN_MULTI Then
                apKakinInfo_intKakinKbn = G_CON_KAKIN_KBN_MULTI_MAKER
            End If
            
            '明細行追加
            Call asSetMeisaiLine(pUpperAry, "Null", CStr(xlngMoneyKakin_Safety), apintZenkaiKbn)
            
            '課金区分を元に戻す
            If apKakinInfo_intKakinKbn = G_CON_KAKIN_KBN_MULTI_MAKER Then
                apKakinInfo_intKakinKbn = G_CON_KAKIN_KBN_MULTI
            End If
            
        Else
            Call asSetMeisaiLine(pUpperAry, "Null", "Null", apintZenkaiKbn, 9)
        End If
        
        '配列移行
        Call asMoveArray(pLowerAry, pUpperAry, 1, 0, 0)
    End If
    
    Erase pLowerAry
    
End Sub


Private Sub asMoveArray_Shiire_LowRank(ByRef pMstAry() As String _
                                    , ByVal pIdx As Integer _
                                    , ByRef pLowerAry() As String _
                                    , ByRef pUpperAry() As String)
'************************************************************************
'*  関数名　　: asMoveArray_Shiire_LowRank
'*  版数　　　: 001
'*  機能概要　: 営業所・下位企業配列の設定
'*  引数　　　: pMstAry   : 請求マスタ保持配列
'*      　　　: pIdx      : 請求マスタインデックス
'*      　　　: pLowerAry :
'*      　　　: pUpperAry : 移動先配列
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2006/01/26 Ver 001 初版  by 山村
'*          　: 2009/05/08 Ver 002 システム別の下限・上限金額に対応
'*          　:                    複数課金区分に対応 by 鈴木
'*          　: 2009/11/27 Ver 003 ログ出力を追加 by 鈴木
'*          　: 2024/12/03 Ver 004 "Null"にした料率を元に戻す処理を追加 by 廣瀬
'************************************************************************
    Dim xIdx                    As Integer  'ﾙｰﾌﾟｶｳﾝﾀ
    Dim xlngMoneyKakin_Aspit    As Long     '課金額(ASPIT)
    Dim xlngMoneyKakin_Safety   As Long     '課金額(食の安心情報)
    Dim xlngMoneyTuuka          As Long     '通過額
    Dim xblnChosei_Aspit        As Boolean  '調整ﾌﾗｸﾞ(ASPIT)
    Dim xblnChosei_Safety       As Boolean  '調整ﾌﾗｸﾞ(食の安心情報)
    Dim xvarKakinInfo_varRate   As Variant  '料率保持用
    
    apintChoseiKbn = 0
    xlngMoneyKakin_Safety = 0
    xlngMoneyKakin_Safety = 0
    xlngMoneyTuuka = 0
    xblnChosei_Aspit = False
    xblnChosei_Safety = False
    
    '========== ログ出力 ==========
    Call asPutLog("asMoveArray_Shiire_LowRank", "配列移動ループ処理開始(仕入先営業所・下位企業)")
    
    '課金情報ｾｯﾄ
    Call asSetKakinData(pMstAry, pIdx)
    
    '----------------------------------------------
    '　課金額を変数に保持
    '----------------------------------------------
    '課金額を積上げ
    For xIdx = 0 To cGetArrayCount(pLowerAry) - 1
        If IsNumeric(pLowerAry(P_CON_MEISAI_MONEY_SEIKYU, xIdx)) Then
            If (CInt(pLowerAry(P_CON_MEISAI_KAKIN_KBN, xIdx)) <> G_CON_KAKIN_KBN_SAFETY_GOODS) _
                    And (CInt(pLowerAry(P_CON_MEISAI_KAKIN_KBN, xIdx)) <> G_CON_KAKIN_KBN_SAFETY_FIX) Then
                'ASPIT課金区分
                xlngMoneyKakin_Safety = xlngMoneyKakin_Safety + CLng(pLowerAry(P_CON_MEISAI_MONEY_SEIKYU, xIdx))
                '料率課金の場合、通過額を取得
                If CInt(pLowerAry(P_CON_MEISAI_KAKIN_KBN, xIdx)) = 2 Then
                    If IsNumeric(pLowerAry(P_CON_MEISAI_MONEY_MEISAI, xIdx)) Then
                        xlngMoneyTuuka = xlngMoneyTuuka + CLng(pLowerAry(P_CON_MEISAI_MONEY_MEISAI, xIdx))
                    End If
                End If
            Else
                '食の安心情報課金
                xlngMoneyKakin_Safety = xlngMoneyKakin_Safety + CLng(pLowerAry(P_CON_MEISAI_MONEY_SEIKYU, xIdx))
            End If
        End If
    Next
    
    '========== ログ出力 ==========
    Call asPutLog("asMoveArray_Shiire_LowRank", "対象データ課金額を取得")
    Call asPutLog("asMoveArray_Shiire_LowRank", "　　通過額            ：" & xlngMoneyTuuka)
    Call asPutLog("asMoveArray_Shiire_LowRank", "　　ASPIT課金額       ：" & xlngMoneyKakin_Aspit)
    Call asPutLog("asMoveArray_Shiire_LowRank", "　　食の安心情報課金額：" & xlngMoneyKakin_Safety)
    
    
    '----------------------------------------------
    '　課金額調整の有無をチェック
    '----------------------------------------------
    '● 通過額 ●
    If xlngMoneyTuuka < apKakinInfo_lngLimitLow_Seikyu Then
        '通過金額が請求下限額に満たない場合、配列の料率課金をNull化
        For xIdx = 0 To cGetArrayCount(pLowerAry) - 1
            If CInt(pLowerAry(P_CON_MEISAI_KAKIN_KBN, xIdx)) = G_CON_KAKIN_KBN_PASS Then
                '通過金額課金の明細行
                If IsNumeric(pLowerAry(P_CON_MEISAI_MONEY_SEIKYU, xIdx)) Then
                    '積み上げた金額から通過額請求分を引く
                    xlngMoneyKakin_Safety = xlngMoneyKakin_Safety - CCur(pLowerAry(P_CON_MEISAI_MONEY_SEIKYU, xIdx))
                End If
                '請求金額をNull化
                pLowerAry(P_CON_MEISAI_MONEY_SEIKYU, xIdx) = "Null"
            End If
        Next
        apintChoseiKbn = 1
        '========== ログ出力 ==========
        Call asPutLog("asMoveArray_Shiire_LowRank", "【調整】通過額が請求下限額を下回っています")
        Call asPutLog("asMoveArray_Shiire_LowRank", "　　　　調整後ASPIT課金額：" & xlngMoneyKakin_Safety)
    End If
    
    '● ASPIT課金額 ●
    If (xlngMoneyKakin_Safety <> 0) Then
        'Aspit課金額が0ではない場合
        
        If (xlngMoneyKakin_Safety < apKakinInfo_lngLimitLow_Aspit) And (apKakinInfo_lngLimitLow_Aspit <> 0) Then
            '下限額を下回る場合、請求額を下限額に合わせる
            xlngMoneyKakin_Safety = apKakinInfo_lngLimitLow_Aspit
            apintChoseiKbn = 1
            xblnChosei_Aspit = True
            '配列のAspit課金をNull化
            For xIdx = 0 To cGetArrayCount(pLowerAry) - 1
                If (CInt(pLowerAry(P_CON_MEISAI_KAKIN_KBN, xIdx)) <> G_CON_KAKIN_KBN_SAFETY_GOODS) _
                        And (CInt(pLowerAry(P_CON_MEISAI_KAKIN_KBN, xIdx)) <> G_CON_KAKIN_KBN_SAFETY_FIX) Then
                    'ASPIT課金の明細行
                    pLowerAry(P_CON_MEISAI_MONEY_SEIKYU, xIdx) = "Null"
                End If
            Next
            '========== ログ出力 ==========
            Call asPutLog("asMoveArray_Shiire_LowRank", "【調整】ASPIT課金額が下限額を下回っています")
            Call asPutLog("asMoveArray_Shiire_LowRank", "　　　　調整後ASPIT課金額：" & apKakinInfo_lngLimitLow_Aspit)
        End If
        
        If (xlngMoneyKakin_Safety > apKakinInfo_lngLimitHight_Aspit) And (apKakinInfo_lngLimitHight_Aspit <> 0) Then
            '上限額を上回る場合、請求額を上限額に合わせる(値引)
            aptypeKakinSum.lngNebiki_Aspit = aptypeKakinSum.lngNebiki_Aspit - (xlngMoneyKakin_Safety - apKakinInfo_lngLimitHight_Aspit)
            '========== ログ出力 ==========
            Call asPutLog("asMoveArray_Shiire_LowRank", "【調整】ASPIT課金額が上限額を上回っています")
            Call asPutLog("asMoveArray_Shiire_LowRank", "　　　　値引額　　　　　 ：" & (xlngMoneyKakin_Safety - apKakinInfo_lngLimitHight_Aspit))
            Call asPutLog("asMoveArray_Shiire_LowRank", "　　　　値引後ASPIT課金額：" & apKakinInfo_lngLimitHight_Aspit)
        End If
        
    End If
    
    '● 食の安心情報課金額 ●
    If (xlngMoneyKakin_Safety <> 0 And apKakinInfo_intIsRyokinTaikei = 0) Then
        '食の安心情報課金額が0ではない場合
        
        If (xlngMoneyKakin_Safety < apKakinInfo_lngLimitLow_Safety) Then
            '下限額を下回る場合、請求額を下限額に合わせる
            xlngMoneyKakin_Safety = apKakinInfo_lngLimitLow_Safety
            apintChoseiKbn = 1
            xblnChosei_Safety = True
            '下限額を下回る場合、配列の食の安心情報課金をNull化
            For xIdx = 0 To cGetArrayCount(pLowerAry) - 1
                If (CInt(pLowerAry(P_CON_MEISAI_KAKIN_KBN, xIdx)) = G_CON_KAKIN_KBN_SAFETY_GOODS) _
                        Or (CInt(pLowerAry(P_CON_MEISAI_KAKIN_KBN, xIdx)) = G_CON_KAKIN_KBN_SAFETY_FIX) Then
                    '食の安心情報課金の明細行
                    pLowerAry(P_CON_MEISAI_MONEY_SEIKYU, xIdx) = "Null"
                End If
            Next
            '========== ログ出力 ==========
            Call asPutLog("asMoveArray_Shiire_LowRank", "【調整】通過額が請求下限額を下回っています")
            Call asPutLog("asMoveArray_Shiire_LowRank", "　　　　調整後食の安心情報課金額：" & apKakinInfo_lngLimitLow_Safety)
        End If
        
        If (xlngMoneyKakin_Safety > apKakinInfo_lngLimitHigh_Safety) And (apKakinInfo_lngLimitHigh_Safety <> 0) Then
            '上限額を上回る場合、請求額を上限額に合わせる(値引) bb
            
            aptypeKakinSum.lngNebiki_Safety = apKakinInfo_lngLimitHigh_Safety - xlngMoneyKakin_Safety
            
            '========== ログ出力 ==========
            Call asPutLog("asMoveArray_Shiire_LowRank", "【調整】食の安心情報課金額が上限額を上回っています")
            Call asPutLog("asMoveArray_Shiire_LowRank", "　　　　値引額　　　　　　　　　：" & aptypeKakinSum.lngNebiki_Safety)
            Call asPutLog("asMoveArray_Shiire_LowRank", "　　　　値引後食の安心情報課金額：" & apKakinInfo_lngLimitHigh_Safety)
            
            If apMainKigyoCd = apMeisai_lngJKigyoCd Then
                '自社課金分のみデータ出力用変数に集計値をセット
                apMeisai_strSeikyuKikan_From = apMeisai_strSeikyuKikan_From_Temp
                apMeisai_strSeikyuKikan_To = apMeisai_strSeikyuKikan_To_Temp
                apMeisai_strMeisaiNm = G_CON_MEISAI_NAME_NEBIKI_SAFETY
                apKakinInfo_intKakinKbn = 5
                        
                '明細行作成
                Call asSetMeisaiLine(apstrSeikyuMeisai, "0", CStr(aptypeKakinSum.lngNebiki_Safety))
          End If
           
        End If
        
    End If
    
    '----------------------------------------------
    '　調整後の通過額・課金額が存在する場合、明細出力
    '----------------------------------------------
    If (xlngMoneyKakin_Safety <> 0) Or (xlngMoneyKakin_Safety <> 0) Or (xlngMoneyTuuka <> 0) Then
        If apintEigyoKakinKbn = 0 Then
            apMeisai_strSeikyuKikan_From = ""
            apMeisai_strSeikyuKikan_To = ""
            xvarKakinInfo_varRate = apKakinInfo_varRate
            apKakinInfo_varRate = "Null"
            apKakinInfo_intKakinKbn = 9
            apMeisai_lngKigyoCd = 0
            apMeisai_lngTenpoCd = apstrSubLoopData(P_CON_SUB_TENPO_CD, aplngSubLoopIdx)
            
            '営業所・企業名称明細行追加
            If xblnChosei_Safety Or xblnChosei_Aspit Then
                Dim xlngMoneySeikyu
                If xblnChosei_Aspit Then
                    xlngMoneySeikyu = xlngMoneySeikyu + xlngMoneyKakin_Safety
                End If
                If xblnChosei_Safety Then
                    xlngMoneySeikyu = xlngMoneySeikyu + xlngMoneyKakin_Safety
                End If
                Call asSetMeisaiLine(pUpperAry, "Null", CStr(xlngMoneySeikyu), apintZenkaiKbn)
            Else
                Call asSetMeisaiLine(pUpperAry, "Null", "Null", apintZenkaiKbn, 9)
            End If

            apKakinInfo_varRate = xvarKakinInfo_varRate
            
        End If

        '配列移行
        Call asMoveArray(pLowerAry, pUpperAry, 1, 0, 0)
        
    End If

    Erase pLowerAry
    
End Sub


Private Sub asSetMeisaiLine(ByRef pSetAry() As String _
                            , pstrMoneyMeisai As String _
                            , pstrMoneySeikyu As String _
                            , Optional pIntZengetsuFlg As Integer = 1 _
                            , Optional pIntMeisaiFlg As Integer = 0 _
                            , Optional PINTKOBETUMEISSAI As Integer = 0 _
                            , Optional vintShohinKbn AS Integer = 0 _
                            , Optional vIsShohinNebiki AS boolean = false)
'************************************************************************
'*  関数名　　: Private Sub asSetMeisaiLine()
'*  版数　　　: 001
'*  機能概要　: 配列にデータ挿入
'*  引数　　　: pSetAry         : 配列
'*      　　　: pstrMoneyMeisai : 明細金額
'*      　　　: pstrMoneySeikyu : 請求金額
'*      　　　: pIntZengetsuFlg : 前月再計算ﾌﾗｸﾞ
'*      　　　: pIntMeisaiFlg   : 明細フラグ　0
'*      　　　: PINTKOBETUMEISSAI: 個別明細用ﾌﾗｸﾞ　請求発行時使用（１＝　金額表示を　（@＊＊＊＊)　と表示
'*      　　　: vintShohinKbn   : 新料金体系商品数区分(1：自社管理食材数 2：関連付け商品数)
'*      　　　: vIsShohinNebiki : 新料金体系値引きﾌﾗｸﾞ(true：自社管理食材数または関連付け商品数値引き false：それ以外)
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/01/24 Ver 001 初版  by 山村
'*          　: 2009/05/08 Ver 002 商品数課金区分を追加、複数課金区分に対応 by 鈴木
'*          　: 2010/10/26 Ver 003 個別明細のﾌﾗｸﾞを追加 BY 東嶋
'*          　: Rev 25.1.20  V2A9-983 (食の安心リニューアル関連)ASPITからの請求における利用料計算機能追加 (s-1296) by 伊藤
'************************************************************************
    Dim xCnt As Integer     'ｶｳﾝﾀ

    xCnt = cGetArrayCount(pSetAry)
    ReDim Preserve pSetAry(P_CON_MEISAI_KIGYO_KBN, xCnt)
    
    pSetAry(P_CON_MEISAI_SEIKYU_NO, xCnt) = apRireki_varSeikyuNo
    pSetAry(P_CON_MEISAI_LINE_NO, xCnt) = ""
    pSetAry(P_CON_MEISAI_KIKAN_FROM, xCnt) = apMeisai_strSeikyuKikan_From
    pSetAry(P_CON_MEISAI_KIKAN_TO, xCnt) = apMeisai_strSeikyuKikan_To
    pSetAry(P_CON_MEISAI_JIKIGYO_CD, xCnt) = apMeisai_lngJKigyoCd
    pSetAry(P_CON_MEISAI_KIGYO_CD, xCnt) = apMeisai_lngKigyoCd
    pSetAry(P_CON_MEISAI_TENPO_CD, xCnt) = apMeisai_lngTenpoCd
    pSetAry(P_CON_MEISAI_P_CON_MEISAI_NM, xCnt) = apMeisai_strMeisaiNm
    pSetAry(P_CON_MEISAI_MONEY_MEISAI, xCnt) = IIf(pIntMeisaiFlg = 0, pstrMoneyMeisai, "Null")
    pSetAry(P_CON_MEISAI_MONEY_SEIKYU, xCnt) = IIf(pIntMeisaiFlg = 0, pstrMoneySeikyu, "Null")
    Select Case apKakinInfo_intKakinKbn
    Case G_CON_KAKIN_KBN_PASS  '料率
        pSetAry(P_CON_MEISAI_RATE, xCnt) = IIf(pIntMeisaiFlg = 0, apKakinInfo_varRate, 0)
    Case G_CON_KAKIN_KBN_FAX  'FAX
        pSetAry(P_CON_MEISAI_RATE, xCnt) = IIf(pIntMeisaiFlg = 0, apKakinInfo_lngTanka_Fax, 0)
    Case G_CON_KAKIN_KBN_LINE  '発注行数
        pSetAry(P_CON_MEISAI_RATE, xCnt) = IIf(pIntMeisaiFlg = 0, apKakinInfo_lngTanka_Line, 0)
    Case G_CON_KAKIN_KBN_SAFETY_GOODS  '商品数
        If apKakinInfo_intIsRyokinTaikei Then
            '自社管理食材数・関連付け商品数課金単価
            If vIsShohinNebiki Then
                '値引き
                pSetAry(P_CON_MEISAI_RATE, xCnt) = "Null"
            ElseIf vintShohinKbn = G_CON_SHOHIN_KBN_JISHA Then
                pSetAry(P_CON_MEISAI_RATE, xCnt) = IIf(pIntMeisaiFlg = 0, apKakinInfo_lngJisha_Tanka, 0)
            ElseIf vintShohinKbn = G_CON_SHOHIN_KBN_KANREN Then
                pSetAry(P_CON_MEISAI_RATE, xCnt) = IIf(pIntMeisaiFlg = 0, apKakinInfo_lngKanren_Tanka, 0)
            End If
        Else
            pSetAry(P_CON_MEISAI_RATE, xCnt) = IIf(pIntMeisaiFlg = 0, apKakinInfo_lngTanka_Goods, 0)
        End If
    Case Else
        pSetAry(P_CON_MEISAI_RATE, xCnt) = "Null"
    End Select
    pSetAry(P_CON_MEISAI_FLG_MEISAI, xCnt) = 0
    pSetAry(P_CON_MEISAI_FLG_KOBETU, xCnt) = 0
    pSetAry(P_CON_MEISAI_FLG_CHOSEI, xCnt) = apintChoseiKbn
    pSetAry(P_CON_MEISAI_FLG_ZENGETSU, xCnt) = apintZenkaiKbn
    pSetAry(P_CON_MEISAI_KAKIN_KBN, xCnt) = IIf(pIntMeisaiFlg = 0, apKakinInfo_intKakinKbn, 9)
    pSetAry(P_CON_MEISAI_FLG_ZENGETSU_CALC, xCnt) = pIntZengetsuFlg
    pSetAry(P_CON_MEISAI_MONEY_SEIKYU_MOTO, xCnt) = IIf(pIntMeisaiFlg = 0, pstrMoneySeikyu, "Null")
    pSetAry(P_CON_MEISAI_KIGYO_KBN, xCnt) = "0"
    pSetAry(P_CON_MEISAI_KOBETU_MEISAI, xCnt) = CStr(PINTKOBETUMEISSAI)
        
End Sub



Private Sub asSetMeisaiLineKobetsuTyousei(ByRef pSetAry() As String, pKingaku As Long, Optional pIntZengetsuFlg As Integer = 1)
'************************************************************************
'*  関数名　　: Private Sub asSetMeisaiLineKobetsuTyousei()
'*  版数　　　: 001
'*  機能概要　: 配列にデータ挿入(個別請求の調整データ)
'*  引数　　　: pArray:配列
'*      　　　: pKingaku:出力対象金額
'*      　　　: pIntZengetsuFlg:前月再計算ﾌﾗｸﾞ
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/05/08 Ver 001 初版 by 鈴木
'************************************************************************
    Dim xCnt As Integer     'ｶｳﾝﾀ

    xCnt = cGetArrayCount(pSetAry)
    ReDim Preserve pSetAry(P_CON_MEISAI_KIGYO_KBN, xCnt)
    
    pSetAry(P_CON_MEISAI_SEIKYU_NO, xCnt) = apRireki_varSeikyuNo
    pSetAry(P_CON_MEISAI_LINE_NO, xCnt) = ""
    pSetAry(P_CON_MEISAI_KIKAN_FROM, xCnt) = apMeisai_strSeikyuKikan_From
    pSetAry(P_CON_MEISAI_KIKAN_TO, xCnt) = apMeisai_strSeikyuKikan_To
    pSetAry(P_CON_MEISAI_JIKIGYO_CD, xCnt) = apMeisai_lngJKigyoCd
    pSetAry(P_CON_MEISAI_KIGYO_CD, xCnt) = apMeisai_lngKigyoCd
    pSetAry(P_CON_MEISAI_TENPO_CD, xCnt) = apMeisai_lngTenpoCd
    pSetAry(P_CON_MEISAI_MONEY_MEISAI, xCnt) = 0
    pSetAry(P_CON_MEISAI_MONEY_SEIKYU, xCnt) = pKingaku
    pSetAry(P_CON_MEISAI_RATE, xCnt) = "Null"
    pSetAry(P_CON_MEISAI_FLG_KOBETU, xCnt) = 0
    pSetAry(P_CON_MEISAI_FLG_CHOSEI, xCnt) = 0
    pSetAry(P_CON_MEISAI_FLG_ZENGETSU, xCnt) = apintZenkaiKbn
    pSetAry(P_CON_MEISAI_FLG_ZENGETSU_CALC, xCnt) = pIntZengetsuFlg
    pSetAry(P_CON_MEISAI_MONEY_SEIKYU_MOTO, xCnt) = pKingaku
    pSetAry(P_CON_MEISAI_FLG_MEISAI, xCnt) = 9
    pSetAry(P_CON_MEISAI_KAKIN_KBN, xCnt) = apKakinInfo_intKakinKbn
    If pKingaku < 0 Then
        '値引きの場合
        pSetAry(P_CON_MEISAI_P_CON_MEISAI_NM, xCnt) = apMeisai_strMeisaiNm & "：値引額(ASPIT)"
    Else
        '下限調整の場合
        pSetAry(P_CON_MEISAI_P_CON_MEISAI_NM, xCnt) = apMeisai_strMeisaiNm & "：調整課金額(ASPIT)"
    End If
    
    '下限額調整の場合、該当企業、営業所の明細を非表示にする
    If (pKingaku > 0) And (xCnt > 0) Then
        Do While ((pSetAry(P_CON_MEISAI_JIKIGYO_CD, xCnt) = pSetAry(P_CON_MEISAI_JIKIGYO_CD, xCnt - 1)) _
                And (pSetAry(P_CON_MEISAI_KIGYO_CD, xCnt) = pSetAry(P_CON_MEISAI_KIGYO_CD, xCnt - 1)) _
                And (pSetAry(P_CON_MEISAI_TENPO_CD, xCnt) = pSetAry(P_CON_MEISAI_TENPO_CD, xCnt - 1)))
            xCnt = xCnt - 1
            '課金区分に応じて変更
            If (apKakinInfo_intKakinKbn <> G_CON_KAKIN_KBN_SAFETY_GOODS) _
                    And (apKakinInfo_intKakinKbn <> G_CON_KAKIN_KBN_SAFETY_FIX) _
                    And (apKakinInfo_intKakinKbn <> G_CON_KAKIN_KBN_SAFETY_FIX_MAKER) Then
                If (CInt(pSetAry(P_CON_MEISAI_KAKIN_KBN, xCnt)) <> G_CON_KAKIN_KBN_SAFETY_GOODS) _
                        And (CInt(pSetAry(P_CON_MEISAI_KAKIN_KBN, xCnt)) <> G_CON_KAKIN_KBN_SAFETY_FIX) _
                        And (CInt(pSetAry(P_CON_MEISAI_KAKIN_KBN, xCnt)) <> G_CON_KAKIN_KBN_SAFETY_FIX_MAKER) Then
                    pSetAry(P_CON_MEISAI_FLG_CHOSEI, xCnt) = 1
                    pSetAry(P_CON_MEISAI_MONEY_SEIKYU, xCnt) = "Null"
                End If
            Else
                If (CInt(pSetAry(P_CON_MEISAI_KAKIN_KBN, xCnt)) = G_CON_KAKIN_KBN_SAFETY_GOODS) _
                        Or (CInt(pSetAry(P_CON_MEISAI_KAKIN_KBN, xCnt)) = G_CON_KAKIN_KBN_SAFETY_FIX) _
                        Or (CInt(pSetAry(P_CON_MEISAI_KAKIN_KBN, xCnt)) = G_CON_KAKIN_KBN_SAFETY_FIX_MAKER) Then
                    pSetAry(P_CON_MEISAI_FLG_CHOSEI, xCnt) = 1
                    pSetAry(P_CON_MEISAI_MONEY_SEIKYU, xCnt) = "Null"
                End If
            End If
            '配列の最初まで来た場合、処理を抜ける
            If xCnt = 0 Then Exit Do
        Loop
    End If
    
End Sub


Private Sub asSetSpaceLine(ByRef pArray() As String _
                        , pstrMeisaiNm As String _
                        , pZenFlg As Integer)
'************************************************************************
'*  関数名　　: Private Sub asSetSpaceLine()
'*  版数　　　: 001
'*  機能概要　: 配列に空行挿入
'*  引数　　　: pArray       : 配列
'*      　　　: pstrMeisaiNm : 明細名称
'*      　　　: pZenFlg      : 前回ﾌﾗｸﾞ
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/01/24 Ver 001 初版  by 山村
'*  更新履歴　: 2010/10/26 Ver 002 初版  by 東嶋　個別明細項目追加
'************************************************************************
Dim xCnt As Integer     'ｶｳﾝﾀ

    xCnt = cGetArrayCount(pArray)
    ReDim Preserve pArray(P_CON_MEISAI_KIGYO_KBN, xCnt)
    pArray(P_CON_MEISAI_SEIKYU_NO, xCnt) = apRireki_varSeikyuNo
    pArray(P_CON_MEISAI_LINE_NO, xCnt) = ""
    pArray(P_CON_MEISAI_KIKAN_FROM, xCnt) = ""
    pArray(P_CON_MEISAI_KIKAN_TO, xCnt) = ""
    pArray(P_CON_MEISAI_JIKIGYO_CD, xCnt) = 0
    pArray(P_CON_MEISAI_KIGYO_CD, xCnt) = 0
    pArray(P_CON_MEISAI_TENPO_CD, xCnt) = 0
    pArray(P_CON_MEISAI_P_CON_MEISAI_NM, xCnt) = pstrMeisaiNm
    pArray(P_CON_MEISAI_MONEY_MEISAI, xCnt) = "Null"
    pArray(P_CON_MEISAI_MONEY_SEIKYU, xCnt) = "Null"
    pArray(P_CON_MEISAI_RATE, xCnt) = "Null"
    pArray(P_CON_MEISAI_FLG_MEISAI, xCnt) = 0
    pArray(P_CON_MEISAI_FLG_KOBETU, xCnt) = 0
    pArray(P_CON_MEISAI_FLG_CHOSEI, xCnt) = 0
    pArray(P_CON_MEISAI_FLG_ZENGETSU, xCnt) = pZenFlg
    pArray(P_CON_MEISAI_KAKIN_KBN, xCnt) = 0
    'pArray(P_CON_MEISAI_FLG_ZENGETSU_CALC, xCnt) = apintZenkaiKbn
    pArray(P_CON_MEISAI_FLG_ZENGETSU_CALC, xCnt) = 1
    pArray(P_CON_MEISAI_MONEY_SEIKYU_MOTO, xCnt) = "Null"
    pArray(P_CON_MEISAI_KIGYO_KBN, xCnt) = "0"
    'pArray(P_CON_MEISAI_KOBETU_MEISAI, xCnt) = "0"
End Sub







'■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■
'                  共通処理・外部処理のラッピング
'■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■

Public Sub asPutErrLog(funName As String, Optional strMes As String = "")
'************************************************************************
'*  関数名    : asPutErrLog
'*  機能概要  : エラーログ出力
'*  引数　　　: funName : エラー発生関数名
'*      　　　: strMes  : ログ文章
'*  戻り値　　:
'*  備考      :
'*  更新履歴　: 2009/11/27 新規作成  by Suzuki
'************************************************************************
    Select Case True
        Case strMes <> ""
            dbErrDescription = strMes
        Case dbErrDescription = ""
            dbErrDescription = Err.Description
    End Select
    Call csPutLog(funName, dbErrDescription, G_CON_NAME_ERR)
End Sub

Public Sub asPutDBErrLog(funName As String, errSql As String)
'************************************************************************
'*  関数名    : asPutDBErrLog
'*  機能概要  : DBエラーログ出力
'*  引数　　　: funName : エラー発生関数名
'*      　　　: errSql   :エラー発生SQL
'*  戻り値　　:
'*  備考      :
'*  更新履歴　: 2009/11/27 新規作成  by Suzuki
'************************************************************************
    If dbErrDescription = "" Then
        dbErrDescription = Err.Description
    End If
    Call csPutLog(funName, dbErrDescription & " 【SQL】" & errSql, G_CON_NAME_ERR)
End Sub

Public Sub asPutLog(strFuncNM As String, strLog As String)
'************************************************************************
'*  関数名    : asPutLog
'*  機能概要  : ログ出力
'*  引数　　　: strFuncNM : 関数名
'*      　　　: strLog    : ログ文章
'*  戻り値　　:
'*  備考      :
'*  更新履歴　: 2009/11/27 新規作成  by Suzuki
'************************************************************************
    If apstrLogFlg = "1" Then
        Call csPutLog(strFuncNM, strLog, G_CON_NAME_PRGM)
    End If
End Sub


'■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■
'                            SQL取得
'■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■

Private Sub asCreateSQL()
'************************************************************************
'*  関数名　　: asCreateSQL
'*  版数　　　: 001
'*  機能概要　: 請求マスタデータ所得SQL作成
'*  引数　　　: 無し
'*  戻り値　　: True : 成功  False : 失敗
'*  備考　　　:
'*  更新履歴　: 2006/01/28 Ver 001 初版  by 山村
'*          　: 2009/05/08 Ver 002 商品数課金区分を追加 by 鈴木
'*          　: Rev 25.1.20  V2A9-983 (食の安心リニューアル関連)ASPITからの請求における利用料計算機能追加 (s-1296) by 伊藤
'************************************************************************

    '◆◇ D_請求よりﾃﾞｰﾀ抽出 ◇◆
    dbSQL = ""
    If apMainTenpoCd = 0 Then   '店舗CD=0
        '企業(仕入先)請求発行
        '◆企業分◆
        dbSQL = dbSQL & "SELECT D_請求.企業CD"
        dbSQL = dbSQL & "     , 新課金開始日"
        dbSQL = dbSQL & "     , 現課金区分"
        dbSQL = dbSQL & "     , 現課金金額"
        dbSQL = dbSQL & "     , 現料率"
        dbSQL = dbSQL & "     , 現発注行課金単価"
        dbSQL = dbSQL & "     , 現FAX枚数課金単価"
        dbSQL = dbSQL & "     , 現下限金額"
        dbSQL = dbSQL & "     , 現上限金額"
        dbSQL = dbSQL & "     , 現固定金額"
        dbSQL = dbSQL & "     , 現請求下限額"
        dbSQL = dbSQL & "     , 新課金区分"
        dbSQL = dbSQL & "     , 新課金金額"
        dbSQL = dbSQL & "     , 新料率"
        dbSQL = dbSQL & "     , 新発注行課金単価"
        dbSQL = dbSQL & "     , 新FAX枚数課金単価"
        dbSQL = dbSQL & "     , 新下限金額"
        dbSQL = dbSQL & "     , 新上限金額"
        dbSQL = dbSQL & "     , 新固定金額"
        dbSQL = dbSQL & "     , 新請求下限額"
        dbSQL = dbSQL & "     , 0 AS 店舗CD"
        dbSQL = dbSQL & "     , 0"
        dbSQL = dbSQL & "     , 0 ソート"
        dbSQL = dbSQL & "     , CASE WHEN IsNull(D_請求.社名,'')='' THEN 名称 ELSE D_請求.社名 END"
        dbSQL = dbSQL & "     , D_請求.現商品数課金単価"
        dbSQL = dbSQL & "     , D_請求.新商品数課金単価"
        dbSQL = dbSQL & "     , D_請求.現商品下限金額"
        dbSQL = dbSQL & "     , D_請求.現商品上限金額"
        dbSQL = dbSQL & "     , D_請求.新商品下限金額"
        dbSQL = dbSQL & "     , D_請求.新商品上限金額"
        dbSQL = dbSQL & "     , IsNull(D_請求.現商品固定金額, 0)"
        dbSQL = dbSQL & "     , IsNull(D_請求.新商品固定金額, 0)"
        dbSQL = dbSQL & "     , 0 AS 下位ﾒｰｶｰﾌﾗｸﾞ"
        dbSQL = dbSQL & "     , ISNULL(D_請求.現新料金体系ﾌﾗｸﾞ, 0)"
        dbSQL = dbSQL & "     , ISNULL(D_請求.現自社管理食材数利用料, 0)"
        dbSQL = dbSQL & "     , ISNULL(D_請求.現自社管理食材数課金単価, 0)"
        dbSQL = dbSQL & "     , ISNULL(D_請求.現自社管理食材数上限金額, 0)"
        dbSQL = dbSQL & "     , ISNULL(D_請求.現関連付け商品数利用料, 0)"
        dbSQL = dbSQL & "     , ISNULL(D_請求.現関連付け商品数課金単価, 0)"
        dbSQL = dbSQL & "     , ISNULL(D_請求.現関連付け商品数上限金額, 0)"
        dbSQL = dbSQL & "     , ISNULL(D_請求.新新料金体系ﾌﾗｸﾞ, 0)"
        dbSQL = dbSQL & "     , ISNULL(D_請求.新自社管理食材数利用料, 0)"
        dbSQL = dbSQL & "     , ISNULL(D_請求.新自社管理食材数課金単価, 0)"
        dbSQL = dbSQL & "     , ISNULL(D_請求.新自社管理食材数上限金額, 0)"
        dbSQL = dbSQL & "     , ISNULL(D_請求.新関連付け商品数利用料, 0)"
        dbSQL = dbSQL & "     , ISNULL(D_請求.新関連付け商品数課金単価, 0)"
        dbSQL = dbSQL & "     , ISNULL(D_請求.新関連付け商品数上限金額, 0)"
        dbSQL = dbSQL & "  FROM D_請求 "
        If apMainKigyoKbn = 2 Then
            dbSQL = dbSQL & "  LEFT JOIN"
            dbSQL = dbSQL & "       (SELECT 仕入先CD 企業CD"
            dbSQL = dbSQL & "             , 仕入先名称 名称"
            dbSQL = dbSQL & "          FROM M_仕入先"
            dbSQL = dbSQL & "         WHERE 仕入先CD = " & apMainKigyoCd
            dbSQL = dbSQL & "       ) WK_個別名"
            dbSQL = dbSQL & "    ON D_請求.企業CD = WK_個別名.企業CD "
        Else
            dbSQL = dbSQL & " LEFT  JOIN"
            dbSQL = dbSQL & "       (SELECT 企業CD"
            dbSQL = dbSQL & "             , 企業名称 名称"
            dbSQL = dbSQL & "          FROM M_企業"
            dbSQL = dbSQL & "         WHERE 企業CD = " & apMainKigyoCd
            dbSQL = dbSQL & "       ) WK_個別名"
            dbSQL = dbSQL & "    ON D_請求.企業CD = WK_個別名.企業CD "
        End If
        dbSQL = dbSQL & " WHERE D_請求.企業CD   = " & apMainKigyoCd
        dbSQL = dbSQL & "   AND D_請求.企業区分 = " & apMainKigyoKbn
        dbSQL = dbSQL & "   AND 契約開始日     <= '" & aptypeSeikyuInfo.strSimeTo & "'"
        dbSQL = dbSQL & "   AND 契約終了日     >= '" & aptypeSeikyuInfo.strSimeTo & "'"
        dbSQL = dbSQL & "   AND 上位企業CD      = 0"
        dbSQL = dbSQL & "   AND (   (停止区分 = 0)"
        dbSQL = dbSQL & "        OR (    停止区分 = 1 "
        dbSQL = dbSQL & "            AND 停止日付 > '" & aptypeSeikyuInfo.strSimeFrom & "'"
        dbSQL = dbSQL & "           )"
        dbSQL = dbSQL & "       )"
        '◆下位企業分◆
        dbSQL = dbSQL & " UNION "
        dbSQL = dbSQL & "SELECT D_請求.企業CD"
        dbSQL = dbSQL & "     , 新課金開始日"
        dbSQL = dbSQL & "     , 現課金区分"
        dbSQL = dbSQL & "     , 現課金金額"
        dbSQL = dbSQL & "     , 現料率"
        dbSQL = dbSQL & "     , 現発注行課金単価"
        dbSQL = dbSQL & "     , 現FAX枚数課金単価"
        dbSQL = dbSQL & "     , 現下限金額"
        dbSQL = dbSQL & "     , 現上限金額"
        dbSQL = dbSQL & "     , 現固定金額"
        dbSQL = dbSQL & "     , 現請求下限額"
        dbSQL = dbSQL & "     , 新課金区分"
        dbSQL = dbSQL & "     , 新課金金額"
        dbSQL = dbSQL & "     , 新料率"
        dbSQL = dbSQL & "     , 新発注行課金単価"
        dbSQL = dbSQL & "     , 新FAX枚数課金単価"
        dbSQL = dbSQL & "     , 新下限金額"
        dbSQL = dbSQL & "     , 新上限金額"
        dbSQL = dbSQL & "     , 新固定金額"
        dbSQL = dbSQL & "     , 新請求下限額"
        dbSQL = dbSQL & "     , 0 AS 店舗CD"
        dbSQL = dbSQL & "     , 0"
        dbSQL = dbSQL & "     , 10 ソート"
        dbSQL = dbSQL & "     , CASE WHEN IsNull(D_請求.社名,'')='' THEN 名称 ELSE D_請求.社名 END"
        dbSQL = dbSQL & "     , D_請求.現商品数課金単価"
        dbSQL = dbSQL & "     , D_請求.新商品数課金単価"
        dbSQL = dbSQL & "     , D_請求.現商品下限金額"
        dbSQL = dbSQL & "     , D_請求.現商品上限金額"
        dbSQL = dbSQL & "     , D_請求.新商品下限金額"
        dbSQL = dbSQL & "     , D_請求.新商品上限金額"
        dbSQL = dbSQL & "     , IsNull(D_請求.現商品固定金額, 0)"
        dbSQL = dbSQL & "     , IsNull(D_請求.新商品固定金額, 0)"
        dbSQL = dbSQL & "     , 0 AS 下位ﾒｰｶｰﾌﾗｸﾞ"
        dbSQL = dbSQL & "     , ISNULL(D_請求.現新料金体系ﾌﾗｸﾞ, 0)"
        dbSQL = dbSQL & "     , ISNULL(D_請求.現自社管理食材数利用料, 0)"
        dbSQL = dbSQL & "     , ISNULL(D_請求.現自社管理食材数課金単価, 0)"
        dbSQL = dbSQL & "     , ISNULL(D_請求.現自社管理食材数上限金額, 0)"
        dbSQL = dbSQL & "     , ISNULL(D_請求.現関連付け商品数利用料, 0)"
        dbSQL = dbSQL & "     , ISNULL(D_請求.現関連付け商品数課金単価, 0)"
        dbSQL = dbSQL & "     , ISNULL(D_請求.現関連付け商品数上限金額, 0)"
        dbSQL = dbSQL & "     , ISNULL(D_請求.新新料金体系ﾌﾗｸﾞ, 0)"
        dbSQL = dbSQL & "     , ISNULL(D_請求.新自社管理食材数利用料, 0)"
        dbSQL = dbSQL & "     , ISNULL(D_請求.新自社管理食材数課金単価, 0)"
        dbSQL = dbSQL & "     , ISNULL(D_請求.新自社管理食材数上限金額, 0)"
        dbSQL = dbSQL & "     , ISNULL(D_請求.新関連付け商品数利用料, 0)"
        dbSQL = dbSQL & "     , ISNULL(D_請求.新関連付け商品数課金単価, 0)"
        dbSQL = dbSQL & "     , ISNULL(D_請求.新関連付け商品数上限金額, 0)"
        dbSQL = dbSQL & "  FROM D_請求"
        If apMainKigyoKbn = 2 Then
            dbSQL = dbSQL & "  LEFT JOIN"
            dbSQL = dbSQL & "       (SELECT 仕入先CD 企業CD"
            dbSQL = dbSQL & "             , 仕入先名称 名称"
            dbSQL = dbSQL & "          FROM M_仕入先"
            dbSQL = dbSQL & "         WHERE 仕入先CD = " & apMainKigyoCd
            dbSQL = dbSQL & "       ) WK_個別名"
            dbSQL = dbSQL & "    ON D_請求.企業CD = WK_個別名.企業CD "
        Else
            dbSQL = dbSQL & " LEFT  JOIN"
            dbSQL = dbSQL & "       (SELECT 企業CD"
            dbSQL = dbSQL & "             , 企業名称 名称"
            dbSQL = dbSQL & "          FROM M_企業"
            dbSQL = dbSQL & "         WHERE 企業CD = " & apMainKigyoCd
            dbSQL = dbSQL & "       ) WK_個別名"
            dbSQL = dbSQL & "    ON D_請求.企業CD = WK_個別名.企業CD "
        End If
        dbSQL = dbSQL & " WHERE 上位企業CD  =  " & apMainKigyoCd
        dbSQL = dbSQL & "   AND 上位店舗CD  = 0"
        dbSQL = dbSQL & "   AND 企業区分    =  " & apMainKigyoKbn
        dbSQL = dbSQL & "   AND 契約開始日 <= '" & aptypeSeikyuInfo.strSimeTo & "' AND 契約終了日>='" & aptypeSeikyuInfo.strSimeTo & "'"
        dbSQL = dbSQL & "   AND (   (停止区分 = 0)"
        dbSQL = dbSQL & "        OR (    停止区分 = 1 "
        dbSQL = dbSQL & "            AND 停止日付 > '" & aptypeSeikyuInfo.strSimeFrom & "'"
        dbSQL = dbSQL & "           )"
        dbSQL = dbSQL & "       )"
    Else
        '個別発行
        '◆下位企業分◆
        dbSQL = dbSQL & "SELECT D_請求.企業CD"
        dbSQL = dbSQL & "     , 新課金開始日"
        dbSQL = dbSQL & "     , 現課金区分"
        dbSQL = dbSQL & "     , 現課金金額"
        dbSQL = dbSQL & "     , 現料率"
        dbSQL = dbSQL & "     , 現発注行課金単価"
        dbSQL = dbSQL & "     , 現FAX枚数課金単価"
        dbSQL = dbSQL & "     , 現下限金額"
        dbSQL = dbSQL & "     , 現上限金額"
        dbSQL = dbSQL & "     , 現固定金額"
        dbSQL = dbSQL & "     , 現請求下限額"
        dbSQL = dbSQL & "     , 新課金区分"
        dbSQL = dbSQL & "     , 新課金金額"
        dbSQL = dbSQL & "     , 新料率"
        dbSQL = dbSQL & "     , 新発注行課金単価"
        dbSQL = dbSQL & "     , 新FAX枚数課金単価"
        dbSQL = dbSQL & "     , 新下限金額"
        dbSQL = dbSQL & "     , 新上限金額"
        dbSQL = dbSQL & "     , 新固定金額"
        dbSQL = dbSQL & "     , 新請求下限額"
        dbSQL = dbSQL & "     , 0 AS 店舗CD"
        dbSQL = dbSQL & "     , 0"
        dbSQL = dbSQL & "     , 10 ソート"
        dbSQL = dbSQL & "     , CASE WHEN D_請求.社名='' THEN 名称 ELSE D_請求.社名 END"
        dbSQL = dbSQL & "     , D_請求.現商品数課金単価"
        dbSQL = dbSQL & "     , D_請求.新商品数課金単価"
        dbSQL = dbSQL & "     , D_請求.現商品下限金額"
        dbSQL = dbSQL & "     , D_請求.現商品上限金額"
        dbSQL = dbSQL & "     , D_請求.新商品下限金額"
        dbSQL = dbSQL & "     , D_請求.新商品上限金額"
        dbSQL = dbSQL & "     , IsNull(D_請求.現商品固定金額, 0)"
        dbSQL = dbSQL & "     , IsNull(D_請求.新商品固定金額, 0)"
        dbSQL = dbSQL & "     , 0 AS 下位ﾒｰｶｰﾌﾗｸﾞ"
        dbSQL = dbSQL & "     , ISNULL(D_請求.現新料金体系ﾌﾗｸﾞ, 0)"
        dbSQL = dbSQL & "     , ISNULL(D_請求.現自社管理食材数利用料, 0)"
        dbSQL = dbSQL & "     , ISNULL(D_請求.現自社管理食材数課金単価, 0)"
        dbSQL = dbSQL & "     , ISNULL(D_請求.現自社管理食材数上限金額, 0)"
        dbSQL = dbSQL & "     , ISNULL(D_請求.現関連付け商品数利用料, 0)"
        dbSQL = dbSQL & "     , ISNULL(D_請求.現関連付け商品数課金単価, 0)"
        dbSQL = dbSQL & "     , ISNULL(D_請求.現関連付け商品数上限金額, 0)"
        dbSQL = dbSQL & "     , ISNULL(D_請求.新新料金体系ﾌﾗｸﾞ, 0)"
        dbSQL = dbSQL & "     , ISNULL(D_請求.新自社管理食材数利用料, 0)"
        dbSQL = dbSQL & "     , ISNULL(D_請求.新自社管理食材数課金単価, 0)"
        dbSQL = dbSQL & "     , ISNULL(D_請求.新自社管理食材数上限金額, 0)"
        dbSQL = dbSQL & "     , ISNULL(D_請求.新関連付け商品数利用料, 0)"
        dbSQL = dbSQL & "     , ISNULL(D_請求.新関連付け商品数課金単価, 0)"
        dbSQL = dbSQL & "     , ISNULL(D_請求.新関連付け商品数上限金額, 0)"
        dbSQL = dbSQL & "  FROM D_請求 "
        If apMainKigyoKbn = 2 Then
            dbSQL = dbSQL & "  LEFT JOIN"
            dbSQL = dbSQL & "       (SELECT 仕入先CD 企業CD"
            dbSQL = dbSQL & "             , 仕入先名称 名称"
            dbSQL = dbSQL & "          FROM M_仕入先"
            dbSQL = dbSQL & "         WHERE 仕入先CD = " & apMainKigyoCd
            dbSQL = dbSQL & "       ) WK_個別名"
            dbSQL = dbSQL & "    ON D_請求.企業CD = WK_個別名.企業CD "
        Else
            dbSQL = dbSQL & " LEFT  JOIN"
            dbSQL = dbSQL & "       (SELECT 企業CD"
            dbSQL = dbSQL & "             , 企業名称 名称"
            dbSQL = dbSQL & "          FROM M_企業"
            dbSQL = dbSQL & "         WHERE 企業CD = " & apMainKigyoCd
            dbSQL = dbSQL & "       ) WK_個別名"
            dbSQL = dbSQL & "    ON D_請求.企業CD = WK_個別名.企業CD "
        End If
        dbSQL = dbSQL & " WHERE 上位企業CD      = " & apMainKigyoCd
        dbSQL = dbSQL & "   AND 上位店舗CD      = " & apMainTenpoCd
        dbSQL = dbSQL & "   AND D_請求.企業区分 = " & apMainKigyoKbn
        dbSQL = dbSQL & "   AND 契約開始日     <= '" & aptypeSeikyuInfo.strSimeTo & "' AND 契約終了日>='" & aptypeSeikyuInfo.strSimeTo & "'"
        dbSQL = dbSQL & "   AND (   (停止区分 = 0)"
        dbSQL = dbSQL & "        OR (    停止区分 = 1 "
        dbSQL = dbSQL & "            AND 停止日付 > '" & aptypeSeikyuInfo.strSimeFrom & "'"
        dbSQL = dbSQL & "           )"
        dbSQL = dbSQL & "       )"
    End If
    '◆個別分(店舗)◆
    dbSQL = dbSQL & " UNION "
    dbSQL = dbSQL & "SELECT D_請求個別.企業CD"
    dbSQL = dbSQL & "     , D_請求個別.新課金開始日"
    dbSQL = dbSQL & "     , D_請求個別.現課金区分"
    dbSQL = dbSQL & "     , D_請求個別.現課金金額"
    dbSQL = dbSQL & "     , D_請求個別.現料率"
    dbSQL = dbSQL & "     , D_請求個別.現発注行課金単価"
    dbSQL = dbSQL & "     , D_請求個別.現FAX枚数課金単価"
    dbSQL = dbSQL & "     , D_請求個別.現下限金額"
    dbSQL = dbSQL & "     , D_請求個別.現上限金額"
    dbSQL = dbSQL & "     , D_請求個別.現固定金額"
    dbSQL = dbSQL & "     , D_請求個別.現請求下限額"
    dbSQL = dbSQL & "     , D_請求個別.新課金区分"
    dbSQL = dbSQL & "     , D_請求個別.新課金金額"
    dbSQL = dbSQL & "     , D_請求個別.新料率"
    dbSQL = dbSQL & "     , D_請求個別.新発注行課金単価"
    dbSQL = dbSQL & "     , D_請求個別.新FAX枚数課金単価"
    dbSQL = dbSQL & "     , D_請求個別.新下限金額"
    dbSQL = dbSQL & "     , D_請求個別.新上限金額"
    dbSQL = dbSQL & "     , D_請求個別.新固定金額"
    dbSQL = dbSQL & "     , D_請求個別.新請求下限額"
    dbSQL = dbSQL & "     , D_請求個別.店舗CD"
    dbSQL = dbSQL & "     , D_請求個別.業者企業CD"
    dbSQL = dbSQL & "     , 1 ソート"
    dbSQL = dbSQL & "     , CASE WHEN D_請求個別.社名='' THEN 個別名称 ELSE D_請求個別.社名 END"
    dbSQL = dbSQL & "     , D_請求個別.現商品数課金単価"
    dbSQL = dbSQL & "     , D_請求個別.新商品数課金単価"
    dbSQL = dbSQL & "     , D_請求個別.現商品下限金額"
    dbSQL = dbSQL & "     , D_請求個別.現商品上限金額"
    dbSQL = dbSQL & "     , D_請求個別.新商品下限金額"
    dbSQL = dbSQL & "     , D_請求個別.新商品上限金額"
    dbSQL = dbSQL & "     , IsNull(D_請求個別.現商品固定金額, 0)"
    dbSQL = dbSQL & "     , IsNull(D_請求個別.新商品固定金額, 0)"
    dbSQL = dbSQL & "     , 0 AS 下位ﾒｰｶｰﾌﾗｸﾞ"
    dbSQL = dbSQL & "     , ISNULL(D_請求個別.現新料金体系ﾌﾗｸﾞ, 0)"
    dbSQL = dbSQL & "     , IsNull(D_請求個別.現自社管理食材数利用料, 0)"
    dbSQL = dbSQL & "     , IsNull(D_請求個別.現自社管理食材数課金単価, 0)"
    dbSQL = dbSQL & "     , IsNull(D_請求個別.現自社管理食材数上限金額, 0)"
    dbSQL = dbSQL & "     , IsNull(D_請求個別.現関連付け商品数利用料, 0)"
    dbSQL = dbSQL & "     , IsNull(D_請求個別.現関連付け商品数課金単価, 0)"
    dbSQL = dbSQL & "     , IsNull(D_請求個別.現関連付け商品数上限金額, 0)"
    dbSQL = dbSQL & "     , ISNULL(D_請求個別.新新料金体系ﾌﾗｸﾞ, 0)"
    dbSQL = dbSQL & "     , IsNull(D_請求個別.新自社管理食材数利用料, 0)"
    dbSQL = dbSQL & "     , IsNull(D_請求個別.新自社管理食材数課金単価, 0)"
    dbSQL = dbSQL & "     , IsNull(D_請求個別.新自社管理食材数上限金額, 0)"
    dbSQL = dbSQL & "     , IsNull(D_請求個別.新関連付け商品数利用料, 0)"
    dbSQL = dbSQL & "     , IsNull(D_請求個別.新関連付け商品数課金単価, 0)"
    dbSQL = dbSQL & "     , IsNull(D_請求個別.新関連付け商品数上限金額, 0)"
    dbSQL = dbSQL & "  FROM D_請求個別"
    dbSQL = dbSQL & " INNER JOIN"
    dbSQL = dbSQL & "       (SELECT *"
    dbSQL = dbSQL & "          FROM D_請求"
    dbSQL = dbSQL & "         WHERE 企業CD      =  " & apMainKigyoCd
    dbSQL = dbSQL & "           AND 企業区分    =  " & apMainKigyoKbn
    dbSQL = dbSQL & "           AND 契約開始日 <= '" & aptypeSeikyuInfo.strSimeTo & "' AND 契約終了日>='" & aptypeSeikyuInfo.strSimeTo & "'"
    dbSQL = dbSQL & "           AND ((停止区分=0) OR (停止区分=1 AND 停止日付>'" & aptypeSeikyuInfo.strSimeFrom & "'))"
    dbSQL = dbSQL & "           AND 上位企業CD  = 0"
    dbSQL = dbSQL & "       ) D_請求"
    dbSQL = dbSQL & "    ON D_請求個別.企業区分=D_請求.企業区分"
    dbSQL = dbSQL & "   AND D_請求個別.企業CD=D_請求.企業CD"
    If apMainKigyoKbn = 2 Then
        dbSQL = dbSQL & "  LEFT JOIN"
        dbSQL = dbSQL & "       (SELECT 仕入先CD 企業CD "
        dbSQL = dbSQL & "             , 営業所CD 店舗CD"
        dbSQL = dbSQL & "             , 営業所名称 個別名称"
        dbSQL = dbSQL & "          FROM M_仕入先営業所"
        dbSQL = dbSQL & "         WHERE 仕入先CD=" & apMainKigyoCd
        dbSQL = dbSQL & "       ) WK_個別名"
        dbSQL = dbSQL & "    ON D_請求個別.企業CD = WK_個別名.企業CD"
        dbSQL = dbSQL & "   AND D_請求個別.店舗CD = WK_個別名.店舗CD"
    Else
        dbSQL = dbSQL & "  LEFT JOIN"
        dbSQL = dbSQL & "       (SELECT 企業CD"
        dbSQL = dbSQL & "             , 店舗CD"
        dbSQL = dbSQL & "             , 店舗名称 個別名称"
        dbSQL = dbSQL & "          FROM M_店舗"
        dbSQL = dbSQL & "         WHERE 企業CD = " & apMainKigyoCd
        dbSQL = dbSQL & "       ) WK_個別名"
        dbSQL = dbSQL & "    ON D_請求個別.企業CD = WK_個別名.企業CD"
        dbSQL = dbSQL & "   AND D_請求個別.店舗CD = WK_個別名.店舗CD"
    End If
    dbSQL = dbSQL & " WHERE D_請求個別.企業CD   = " & apMainKigyoCd
    dbSQL = dbSQL & "   AND D_請求個別.企業区分 = " & apMainKigyoKbn
    If apMainTenpoCd <> 0 Then
        dbSQL = dbSQL & "   AND D_請求個別.店舗CD = " & apMainTenpoCd
    End If
    If apMainTenpoCd = 0 Then
        dbSQL = dbSQL & "   AND D_請求個別.請求書発行区分 = 0"
    Else
        dbSQL = dbSQL & "   AND D_請求個別.請求書発行区分 = 1"
    End If
    dbSQL = dbSQL & "   AND D_請求個別.設定区分   = 2"  '個別分(店舗営業所)
    dbSQL = dbSQL & "   AND D_請求個別.上位企業CD = 0" '←個別設定は上位がない場合のみ採用
    dbSQL = dbSQL & "   AND D_請求個別.上位店舗CD = 0"
    '◆個別分(店舗)下位◆
    dbSQL = dbSQL & " UNION "
    dbSQL = dbSQL & "SELECT D_請求個別.企業CD"
    dbSQL = dbSQL & "     , D_請求個別.新課金開始日"
    dbSQL = dbSQL & "     , D_請求個別.現課金区分"
    dbSQL = dbSQL & "     , D_請求個別.現課金金額"
    dbSQL = dbSQL & "     , D_請求個別.現料率"
    dbSQL = dbSQL & "     , D_請求個別.現発注行課金単価"
    dbSQL = dbSQL & "     , D_請求個別.現FAX枚数課金単価"
    dbSQL = dbSQL & "     , D_請求個別.現下限金額"
    dbSQL = dbSQL & "     , D_請求個別.現上限金額"
    dbSQL = dbSQL & "     , D_請求個別.現固定金額"
    dbSQL = dbSQL & "     , D_請求個別.現請求下限額"
    dbSQL = dbSQL & "     , D_請求個別.新課金区分"
    dbSQL = dbSQL & "     , D_請求個別.新課金金額"
    dbSQL = dbSQL & "     , D_請求個別.新料率"
    dbSQL = dbSQL & "     , D_請求個別.新発注行課金単価"
    dbSQL = dbSQL & "     , D_請求個別.新FAX枚数課金単価"
    dbSQL = dbSQL & "     , D_請求個別.新下限金額"
    dbSQL = dbSQL & "     , D_請求個別.新上限金額"
    dbSQL = dbSQL & "     , D_請求個別.新固定金額"
    dbSQL = dbSQL & "     , D_請求個別.新請求下限額"
    dbSQL = dbSQL & "     , D_請求個別.店舗CD"
    dbSQL = dbSQL & "     , D_請求個別.業者企業CD"
    dbSQL = dbSQL & "     , 11 ソート"
    dbSQL = dbSQL & "     , CASE WHEN D_請求個別.社名='' THEN 個別名称 ELSE D_請求個別.社名 END"
    dbSQL = dbSQL & "     , D_請求個別.現商品数課金単価"
    dbSQL = dbSQL & "     , D_請求個別.新商品数課金単価"
    dbSQL = dbSQL & "     , D_請求個別.現商品下限金額"
    dbSQL = dbSQL & "     , D_請求個別.現商品上限金額"
    dbSQL = dbSQL & "     , D_請求個別.新商品下限金額"
    dbSQL = dbSQL & "     , D_請求個別.新商品上限金額"
    dbSQL = dbSQL & "     , IsNull(D_請求個別.現商品固定金額, 0)"
    dbSQL = dbSQL & "     , IsNull(D_請求個別.新商品固定金額, 0)"
    dbSQL = dbSQL & "     , 0 AS 下位ﾒｰｶｰﾌﾗｸﾞ"
    dbSQL = dbSQL & "     , ISNULL(D_請求個別.現新料金体系ﾌﾗｸﾞ, 0)"
    dbSQL = dbSQL & "     , ISNULL(D_請求個別.現自社管理食材数利用料, 0)"
    dbSQL = dbSQL & "     , ISNULL(D_請求個別.現自社管理食材数課金単価, 0)"
    dbSQL = dbSQL & "     , ISNULL(D_請求個別.現自社管理食材数上限金額, 0)"
    dbSQL = dbSQL & "     , ISNULL(D_請求個別.現関連付け商品数利用料, 0)"
    dbSQL = dbSQL & "     , ISNULL(D_請求個別.現関連付け商品数課金単価, 0)"
    dbSQL = dbSQL & "     , ISNULL(D_請求個別.現関連付け商品数上限金額, 0)"
    dbSQL = dbSQL & "     , ISNULL(D_請求個別.新新料金体系ﾌﾗｸﾞ, 0)"
    dbSQL = dbSQL & "     , ISNULL(D_請求個別.新自社管理食材数利用料, 0)"
    dbSQL = dbSQL & "     , ISNULL(D_請求個別.新自社管理食材数課金単価, 0)"
    dbSQL = dbSQL & "     , ISNULL(D_請求個別.新自社管理食材数上限金額, 0)"
    dbSQL = dbSQL & "     , ISNULL(D_請求個別.新関連付け商品数利用料, 0)"
    dbSQL = dbSQL & "     , ISNULL(D_請求個別.新関連付け商品数課金単価, 0)"
    dbSQL = dbSQL & "     , ISNULL(D_請求個別.新関連付け商品数上限金額, 0)"
    dbSQL = dbSQL & "  FROM D_請求個別"
    dbSQL = dbSQL & " INNER JOIN"
    dbSQL = dbSQL & "       (SELECT *"
    dbSQL = dbSQL & "          FROM D_請求"
    dbSQL = dbSQL & "         WHERE 企業CD      =  " & apMainKigyoCd
    dbSQL = dbSQL & "           AND 企業区分    =  " & apMainKigyoKbn
    dbSQL = dbSQL & "           AND 契約開始日 <= '" & aptypeSeikyuInfo.strSimeTo & "'"
    dbSQL = dbSQL & "           AND 契約終了日 >= '" & aptypeSeikyuInfo.strSimeTo & "'"
    dbSQL = dbSQL & "           AND ((停止区分=0) OR (停止区分=1 AND 停止日付>'" & aptypeSeikyuInfo.strSimeFrom & "'))"
    dbSQL = dbSQL & "       ) D_請求"
    dbSQL = dbSQL & "    ON D_請求個別.企業区分   = D_請求.企業区分"
    dbSQL = dbSQL & "   AND D_請求個別.上位企業CD = D_請求.企業CD"
    If apMainKigyoKbn = 2 Then
        dbSQL = dbSQL & "  LEFT JOIN"
        dbSQL = dbSQL & "       (SELECT 仕入先CD 企業CD"
        dbSQL = dbSQL & "             , 営業所CD 店舗CD"
        dbSQL = dbSQL & "             , 営業所名称 個別名称"
        dbSQL = dbSQL & "          FROM M_仕入先営業所"
        dbSQL = dbSQL & "       ) WK_個別名"
        dbSQL = dbSQL & "    ON D_請求個別.企業CD=WK_個別名.企業CD"
        dbSQL = dbSQL & "   AND D_請求個別.店舗CD=WK_個別名.店舗CD"
    Else
        dbSQL = dbSQL & "  LEFT JOIN"
        dbSQL = dbSQL & "       (SELECT 企業CD"
        dbSQL = dbSQL & "             , 店舗CD"
        dbSQL = dbSQL & "             , 店舗名称 個別名称"
        dbSQL = dbSQL & "          FROM M_店舗"
        dbSQL = dbSQL & "       ) WK_個別名"
        dbSQL = dbSQL & "    ON D_請求個別.企業CD = WK_個別名.企業CD"
        dbSQL = dbSQL & "   AND D_請求個別.店舗CD = WK_個別名.店舗CD"
    End If
    dbSQL = dbSQL & " WHERE D_請求個別.上位企業CD     = " & apMainKigyoCd
    dbSQL = dbSQL & "   AND D_請求個別.上位店舗CD     = " & apMainTenpoCd
    dbSQL = dbSQL & "   AND D_請求個別.請求書発行区分 = 0"
    dbSQL = dbSQL & "   AND D_請求個別.企業区分       = " & apMainKigyoKbn
    dbSQL = dbSQL & "   AND D_請求個別.設定区分       = 2"  '個別分(店舗営業所)
    dbSQL = dbSQL & "ORDER BY 23,1,21 "  'ソート(メイン企業,店舗,下位企業(企業CD),店舗)

End Sub


Private Function afGetShiireLowMaker(ByRef rarrDataSetTbl() As String)
'************************************************************************
'*  関数名　　: afGetShiireLowMaker
'*  版数　　　: 001
'*  機能概要　: 仕入先の下位メーカーの請求マスタデータを取得する
'*  引数　　　: rarrDataSetTbl : データ挿入先配列
'*  戻り値　　: True : 成功  False : 失敗
'*  備考　　　:
'*  更新履歴　: 2009/12/03 Ver 001 版数を001とする by 鈴木
'*           : Rev 25.1.20  V2A9-983 (食の安心リニューアル関連)ASPITからの請求における利用料計算機能追加 (s-1296) by 伊藤
'************************************************************************
    Dim xSql As String
    Dim xIdx As Integer
    Dim xCol As Integer
    Dim xRow As String
    Dim xarrTempTbl() As String
    
On Error GoTo Err_Proc

    afGetShiireLowMaker = False
    
    'SQL作成
    xSql = ""
    xSql = xSql & "SELECT DISTINCT"
    xSql = xSql & "       D_請求.企業CD "
    xSql = xSql & "     , D_請求.新課金開始日"
    xSql = xSql & "     , D_請求.現課金区分"
    xSql = xSql & "     , D_請求.現課金金額"
    xSql = xSql & "     , D_請求.現料率"
    xSql = xSql & "     , D_請求.現発注行課金単価"
    xSql = xSql & "     , D_請求.現FAX枚数課金単価"
    xSql = xSql & "     , D_請求.現商品下限金額 AS 現下限金額"
    xSql = xSql & "     , D_請求.現商品上限金額 AS 現上限金額"
    xSql = xSql & "     , D_請求.現固定金額"
    xSql = xSql & "     , D_請求.現請求下限額"
    xSql = xSql & "     , D_請求.新課金区分"
    xSql = xSql & "     , D_請求.新課金金額"
    xSql = xSql & "     , D_請求.新料率"
    xSql = xSql & "     , D_請求.新発注行課金単価"
    xSql = xSql & "     , D_請求.新FAX枚数課金単価"
    xSql = xSql & "     , D_請求.新商品下限金額 AS 新下限金額"
    xSql = xSql & "     , D_請求.新商品上限金額 AS 新上限金額"
    xSql = xSql & "     , D_請求.新固定金額"
    xSql = xSql & "     , D_請求.新請求下限額"
    xSql = xSql & "     , 0"
    xSql = xSql & "     , 0"
    xSql = xSql & "     , 0 ソート"
    xSql = xSql & "     , M_ﾒｰｶｰ.ﾒｰｶｰ名称"
    xSql = xSql & "     , D_請求.現商品数課金単価"
    xSql = xSql & "     , D_請求.新商品数課金単価"
    xSql = xSql & "     , D_請求.現商品下限金額 AS 現商品下限金額"
    xSql = xSql & "     , D_請求.現商品上限金額 AS 現商品上限金額"
    xSql = xSql & "     , D_請求.新商品下限金額 AS 新商品下限金額"
    xSql = xSql & "     , D_請求.新商品上限金額 AS 新商品上限金額"
    xSql = xSql & "     , IsNull(D_請求.現商品固定金額, 0)"
    xSql = xSql & "     , IsNull(D_請求.新商品固定金額, 0)"
    xSql = xSql & "     , 1 AS 下位ﾒｰｶｰﾌﾗｸﾞ"
    xSql = xSql & "     , 0 AS 現新料金体系ﾌﾗｸﾞ"
    xSql = xSql & "     , 0 AS 現自社管理食材数利用料"
    xSql = xSql & "     , 0 AS 現自社管理食材数課金単価"
    xSql = xSql & "     , 0 AS 現自社管理食材数上限金額"
    xSql = xSql & "     , 0 AS 現関連付け商品数利用料"
    xSql = xSql & "     , 0 AS 現関連付け商品数課金単価"
    xSql = xSql & "     , 0 AS 現関連付け商品数上限金額"
    xSql = xSql & "     , 0 AS 新新料金体系ﾌﾗｸﾞ"
    xSql = xSql & "     , 0 AS 新自社管理食材数利用料"
    xSql = xSql & "     , 0 AS 新自社管理食材数課金単価"
    xSql = xSql & "     , 0 AS 新自社管理食材数上限金額"
    xSql = xSql & "     , 0 AS 新関連付け商品数利用料"
    xSql = xSql & "     , 0 AS 新関連付け商品数課金単価"
    xSql = xSql & "     , 0 AS 新関連付け商品数上限金額"
    xSql = xSql & "  FROM D_請求"
    xSql = xSql & " INNER JOIN"
    xSql = xSql & "       M_ﾒｰｶｰ"
    xSql = xSql & "    ON D_請求.企業CD = M_ﾒｰｶｰ.ASPITﾒｰｶｰCD"
    xSql = xSql & " INNER JOIN"
    xSql = xSql & "       ("
    For xIdx = 0 To UBound(rarrDataSetTbl, 2)
        If xIdx <> 0 Then
        xSql = xSql & " UNION "
        End If
        xSql = xSql & "SELECT " & rarrDataSetTbl(P_CON_SUB_KIGYO_CD, xIdx) & " AS 企業CD"
        xSql = xSql & "     , " & rarrDataSetTbl(P_CON_SUB_TENPO_CD, xIdx) & " AS 店舗CD"
    Next
    xSql = xSql & "       ) AS TBL_請求マスタ"
    xSql = xSql & "    ON D_請求.上位企業CD = TBL_請求マスタ.企業CD"
    xSql = xSql & "   AND D_請求.上位店舗CD = TBL_請求マスタ.店舗CD"
    xSql = xSql & " WHERE 企業区分 = 6"
    xSql = xSql & "   AND 契約開始日 <= '" & aptypeSeikyuInfo.strSimeTo & "'"
    xSql = xSql & "   AND 契約終了日 >= '" & aptypeSeikyuInfo.strSimeTo & "'"
    xSql = xSql & "   AND ((停止区分=0) OR (停止区分=1 AND 停止日付>'" & aptypeSeikyuInfo.strSimeFrom & "'))"
    'SQL実行
    Select Case cDaoSel2Mem(xSql, xarrTempTbl)
        Case SQL_NG     'SQLエラー
            Call asPutDBErrLog("afGetShiireLowMaker", xSql)
            Exit Function
        Case SQL_DATA_NONE  'データ無し
            afGetShiireLowMaker = True
            Exit Function
    End Select
    
    xRow = UBound(rarrDataSetTbl, 2)
    '取得データを挿入先配列の後ろに追加
    For xIdx = 0 To UBound(xarrTempTbl, 2)
        xRow = xRow + 1
        '配列を確保
        xCol = UBound(rarrDataSetTbl, 1)
        ReDim Preserve rarrDataSetTbl(xCol, xRow)
        '取得配列を格納
        For xCol = 0 To UBound(xarrTempTbl, 1)
            rarrDataSetTbl(xCol, xRow) = xarrTempTbl(xCol, xIdx)
        Next
    Next
    
    afGetShiireLowMaker = True
    Exit Function
Err_Proc:
    Call asPutErrLog("afGetShiireLowMaker")
End Function


Private Function afSetTenpoSystemKoumokLine(ByRef pSetAry() As String, lngKigyocdwk As Long, lngtnpocdwk As Long)
'************************************************************************
'*  関数名　　: afSetTenpoSystemKoumokLine
'*  機能概要　: 店舗個別設定のシステム明細を配列に挿入する
'*  引数　　　: pSetAry         : 配列
'*      　　　: lngKigyocdwk    : 企業CD
'*      　　　: lngtnpocdwk     : 店舗CD
'*  戻り値　　: True : 成功  False : 失敗
'*  備考　　　:
'*  更新履歴　: 2010/12/18 Ver 001 版数を001とする by 東嶋
'************************************************************************
    Dim xSqlWk As String
    Dim xIdx As Integer
    Dim xarrTempTblwk() As String
    Dim xWkFiled(10)
    Dim xMoneyMeisai(10)
    Dim xRyoukin(10)
    Dim xWkcount As Integer

On Error GoTo Err_Proc

    afSetTenpoSystemKoumokLine = False
    
    'SQL作成
    xSqlWk = ""
    xSqlWk = xSqlWk & " SELECT                  "
    xSqlWk = xSqlWk & " ｼｽﾃﾑ明細項目名1, ｼｽﾃﾑ明細項目単価1 , ｼｽﾃﾑ明細項目店舗数1, ｼｽﾃﾑ明細項目金額1, "
    xSqlWk = xSqlWk & " ｼｽﾃﾑ明細項目名2, ｼｽﾃﾑ明細項目単価2 , ｼｽﾃﾑ明細項目店舗数2, ｼｽﾃﾑ明細項目金額2, "
    xSqlWk = xSqlWk & " ｼｽﾃﾑ明細項目名3, ｼｽﾃﾑ明細項目単価3 , ｼｽﾃﾑ明細項目店舗数3, ｼｽﾃﾑ明細項目金額3, "
    xSqlWk = xSqlWk & " ｼｽﾃﾑ明細項目名4, ｼｽﾃﾑ明細項目単価4 , ｼｽﾃﾑ明細項目店舗数4, ｼｽﾃﾑ明細項目金額4, "
    xSqlWk = xSqlWk & " ｼｽﾃﾑ明細項目名5, ｼｽﾃﾑ明細項目単価5 , ｼｽﾃﾑ明細項目店舗数5, ｼｽﾃﾑ明細項目金額5, "
    xSqlWk = xSqlWk & " ｼｽﾃﾑ明細項目名6, ｼｽﾃﾑ明細項目単価6 , ｼｽﾃﾑ明細項目店舗数6, ｼｽﾃﾑ明細項目金額6, "
    xSqlWk = xSqlWk & " ｼｽﾃﾑ明細項目名7, ｼｽﾃﾑ明細項目単価7 , ｼｽﾃﾑ明細項目店舗数7, ｼｽﾃﾑ明細項目金額7, "
    xSqlWk = xSqlWk & " ｼｽﾃﾑ明細項目名8, ｼｽﾃﾑ明細項目単価8 , ｼｽﾃﾑ明細項目店舗数8, ｼｽﾃﾑ明細項目金額8, "
    xSqlWk = xSqlWk & " ｼｽﾃﾑ明細項目名9, ｼｽﾃﾑ明細項目単価9 , ｼｽﾃﾑ明細項目店舗数9, ｼｽﾃﾑ明細項目金額9, "
    xSqlWk = xSqlWk & " ｼｽﾃﾑ明細項目名10, ｼｽﾃﾑ明細項目単価10 , ｼｽﾃﾑ明細項目店舗数10, ｼｽﾃﾑ明細項目金額10 "
    xSqlWk = xSqlWk & " From D_請求個別"
    xSqlWk = xSqlWk & " Where (企業区分 = 3) And (企業CD = " & lngKigyocdwk & ") And (店舗CD = " & lngtnpocdwk & ") and 請求書発行区分 = 0"
    'SQL実行
    Select Case cDaoSel2Mem(xSqlWk, xarrTempTblwk)
        Case SQL_NG     'SQLエラー
            Call asPutDBErrLog("afSetTenpoSystemKoumokLine", xSqlWk)
            Exit Function
        Case SQL_DATA_NONE  'データ無し
            afSetTenpoSystemKoumokLine = True
            Exit Function
    End Select
    xWkcount = 0
    '取得データからｼｽﾃﾑ情報のみを取得（項目名が空白の場合は読み飛ばし）
    For xIdx = 0 To 39 Step 4
        If xarrTempTblwk(xIdx, 0) = "" Then
            '項目無しとみなす
        Else
            '取得配列を格納
            xWkFiled(xWkcount) = xarrTempTblwk(xIdx, 0) 'ｼｽﾃﾑ名
            xMoneyMeisai(xWkcount) = xarrTempTblwk(xIdx + 1, 0) '明細金額
            xRyoukin(xWkcount) = xarrTempTblwk(xIdx + 3, 0) '金額
            xWkcount = xWkcount + 1
        End If
    Next
    
    For xIdx = 0 To xWkcount - 1
        apMeisai_strSeikyuKikan_From = ""
        apMeisai_strSeikyuKikan_To = ""
        apMeisai_strMeisaiNm = xWkFiled(xIdx)   'asSetMeisaiLineにて配列格納前にｼｽﾃﾑ項目名を格納
        Call asSetMeisaiLine(apstrSeikyuEigyo, CStr(xMoneyMeisai(xIdx)), "Null", , , 1)
    Next
    
    afSetTenpoSystemKoumokLine = True
    Exit Function
Err_Proc:
    Call asPutErrLog("afSetTenpoSystemKoumokLine")
End Function


Private Function afGetTsuukaSagaku(xseikyusyobangouZen As String, xsqikyubangouNow As String, xsiiresakicd As Long, xstrdatawkFrom As String, xstrdatawkto As String, xkigyoucdwk As Long)
'************************************************************************
'*  関数名　　: afGetTsuukaSagaku
'*  機能概要　: 請求にて前月、前回通過額、今回通過額の差額を求める
'*  引数　　　: rarrDataSetTbl : データ挿入先配列
'*  戻り値　　: True : 成功  False : 失敗
'*  備考　　　:
'*  更新履歴　: 2010/12/18 Ver 001 版数を001とする by 東嶋
'************************************************************************
    Dim xSqlWk As String
    Dim xarrTempTblwk() As String

On Error GoTo Err_Proc

    afGetTsuukaSagaku = False
    
    'SQL作成
    xSqlWk = ""
    xSqlWk = xSqlWk & "SELECT SUM(通過額ﾃｰﾌﾞﾙ.税抜金額)"
    xSqlWk = xSqlWk & "  FROM ("
    xSqlWk = xSqlWk & "     SELECT case when sum(伝票合計税抜金額) is null then 0 else sum(伝票合計税抜金額) end  as 税抜金額"
    xSqlWk = xSqlWk & "       From D_仕入伝票HF"
    xSqlWk = xSqlWk & "      Where 請求書番号 = '" & xsqikyubangouNow & "'"
    xSqlWk = xSqlWk & "        And 仕入先CD = " & xsiiresakicd
    xSqlWk = xSqlWk & "        And 前回区分 = 1"
    xSqlWk = xSqlWk & "      Union "
    xSqlWk = xSqlWk & "     SELECT case when sum(伝票合計税抜金額) is null then 0 else sum(伝票合計税抜金額)* -1 end  as 税抜金額"
    xSqlWk = xSqlWk & "       From D_仕入伝票HF"
    xSqlWk = xSqlWk & "      Where 請求書番号 = '" & xseikyusyobangouZen & "'"
    xSqlWk = xSqlWk & "        And 仕入先CD = " & xsiiresakicd
    xSqlWk = xSqlWk & "        And 前回区分 = 0"
    xSqlWk = xSqlWk & " ) as 通過額ﾃｰﾌﾞﾙ"
    'SQL実行
    Select Case cDaoSel2Mem(xSqlWk, xarrTempTblwk)
        Case SQL_NG     'SQLエラー
            Call asPutDBErrLog("afGetTsuukaSagaku", xSqlWk)
            Exit Function
        Case SQL_DATA_NONE  'データ無し
            apKakinInfo_lngTuukasagaku = 0
            afGetTsuukaSagaku = True
            Exit Function
    End Select
    
    '****** 通過額差額
    apKakinInfo_lngTuukasagaku = CLng(xarrTempTblwk(0, 0))
   
    afGetTsuukaSagaku = True
    Exit Function
Err_Proc:
    Call asPutErrLog("afGetTsuukaSagaku")
End Function



Sub asSetLogData(vtypeArgment As G_TYPE_ARGUMENT)
'************************************************************************
'* 関数名　　: asSetLogData()
'* 機能概要　: ﾒｯｾｰｼﾞ作成
'* 引数　　　: vtypeArgment : 請求処理引数
'* 　　　　　:
'* 戻り値　　:
'* 備考　　　:
'* 更新履歴　: 2016/11/11 メール送信対応 by 鈴木
'************************************************************************
    Dim xIdx As Long
    Dim xstrMail As String
    Dim xarrTempTbl() As String
    Dim xlngTempCnt As Long
    '送信先アドレス取得
    Call cDaoGetData("M_ｺﾝﾄﾛｰﾙ", "ASP担当ﾒｰﾙｱﾄﾞﾚｽ", "ID=1", xstrMail)
    
    If apErrFlag = True Then
        'エラー発生企業リストを取得
        dbSQL = ""
        dbSQL = dbSQL & "SELECT DISTINCT 企業区分"
        dbSQL = dbSQL & "     , 請求先企業CD"
        dbSQL = dbSQL & "     , 請求先企業名称"
        dbSQL = dbSQL & "  FROM WD_請求処理"
        dbSQL = dbSQL & " WHERE WD_請求処理.SESSIONID    = '" & vtypeArgment.strSessionId & "'"
        dbSQL = dbSQL & "   AND WD_請求処理.作成日時     = '" & vtypeArgment.strSakuseiDate & "'"
        dbSQL = dbSQL & "   AND WD_請求処理.処理対象ﾌﾗｸﾞ = 1 "
        dbSQL = dbSQL & "   AND WD_請求処理.処理ｽﾃｰﾀｽ    = 3 "
        dbSQL = dbSQL & " ORDER BY WD_請求処理.請求先企業CD"
        'SQL実行
        Select Case cDaoSel2Mem(dbSQL, xarrTempTbl())
            Case SQL_NG
                Call asPutDBErrLog("asSetLogData", dbSQL)
                Exit Sub
            Case SQL_SUCCESS
                xlngTempCnt = UBound(xarrTempTbl, 2)
                ReDim Preserve agstrLogData(6, xlngTempCnt + 5)
                For xIdx = 0 To xlngTempCnt + 5
                    agstrLogData(0, xIdx) = "gdp031"   'ﾌﾟﾛｸﾞﾗﾑID
                    agstrLogData(1, xIdx) = xstrMail  'ﾒｰﾙｱﾄﾞﾚｽ
                    agstrLogData(2, xIdx) = ""         'ﾌｧｲﾙ名
                    agstrLogData(3, xIdx) = xIdx      '行番号
                    agstrLogData(4, xIdx) = ""         '企業名
                    agstrLogData(5, xIdx) = ""         '営業所名
                    'ﾒｯｾｰｼﾞ
                    Select Case xIdx
                    Case 0
                        agstrLogData(6, xIdx) = "～請求処理_異常終了～"   'subject
                    Case 1
                        agstrLogData(6, xIdx) = "データ更新処理で以下のエラーが発生しました"
                    Case xlngTempCnt + 3
                        agstrLogData(6, xIdx) = "処理開始時間：" & agstrStartTime
                    Case xlngTempCnt + 4
                        agstrLogData(6, xIdx) = "処理終了時間：" & Format(Now, "yyyy/mm/dd hh:nn:ss")
                    Case xlngTempCnt + 5
                        agstrLogData(6, xIdx) = "データ更新処理は､上記エラーの為失敗しました"
                        agstrLogData(3, xIdx) = 99999      '行番号
                    Case Else
                        agstrLogData(6, xIdx) = "(" & xarrTempTbl(1, xIdx - 2) & ")" & xarrTempTbl(2, xIdx - 2)
                    End Select
                Next
        End Select
        
    Else
        '正常終了時
        ReDim Preserve agstrLogData(6, 3)
        For xIdx = 0 To UBound(agstrLogData, 2)
            agstrLogData(0, xIdx) = "gdp031"   'ﾌﾟﾛｸﾞﾗﾑID
            agstrLogData(1, xIdx) = xstrMail  'ﾒｰﾙｱﾄﾞﾚｽ
            agstrLogData(2, xIdx) = ""         'ﾌｧｲﾙ名
            agstrLogData(3, xIdx) = xIdx      '行番号
            agstrLogData(4, xIdx) = ""         '企業名
            agstrLogData(5, xIdx) = ""         '営業所名
            'ﾒｯｾｰｼﾞ
            Select Case xIdx
            Case 0
                agstrLogData(6, xIdx) = "～請求処理_結果報告～"   'subject
            Case 1
                agstrLogData(6, xIdx) = "正常終了"
            Case 2
                agstrLogData(6, xIdx) = "処理開始時間：" & agstrStartTime
            Case 3
                agstrLogData(6, xIdx) = "処理終了時間：" & Format(Now, "yyyy/mm/dd hh:nn:ss")
                agstrLogData(3, xIdx) = 99999      '行番号
            End Select
        Next
    End If
    
End Sub

Private Function afUpdSeikyuRireki()
'************************************************************************
'* 関数名　　: afUpdSeikyuRireki
'* 機能概要　: 調整項目10の更新判断及び更新処理
'* 引数　　　:
'* 戻り値　　: True : 成功  False : 失敗
'* 備考　　　:
'* 更新履歴　: No.17_024  請求業務改善（WEB割の自動処理）(s-664) By 西野
'*           : Rev 19.9.24  No.18_015 軽減税率対応(s-57) by 吉村
'************************************************************************
    Dim xarrTempTbl() As String
    Dim xTogetuSeikyuMoney As Long
    Dim xCyoseiMoney10 As Long
    Dim xLoopIdx As Integer
    Dim xLineNo As Long

On Error GoTo Err_Proc

    afUpdSeikyuRireki = False
    
    '更新モードの場合処理を抜ける
    If apintUpdFlg = "1" Then
        afUpdSeikyuRireki = True
        Exit Function
    End If
    
    'Web発行対象外の場合は処理を抜ける
    If apMainTenpoCd = 0 Then
        dbSQL = ""
        dbSQL = dbSQL & "SELECT IsNull(Web発行,0)"
        dbSQL = dbSQL & "  FROM D_請求"
        dbSQL = dbSQL & " WHERE 企業CD = " & apMainKigyoCd
        dbSQL = dbSQL & "   AND 企業区分 = " & apMainKigyoKbn
    Else
        dbSQL = ""
        dbSQL = dbSQL & "SELECT IsNull(Web発行,0)"
        dbSQL = dbSQL & "  FROM D_請求個別"
        dbSQL = dbSQL & " WHERE D_請求個別.企業CD   = " & apMainKigyoCd
        dbSQL = dbSQL & "   AND D_請求個別.企業区分 = " & apMainKigyoKbn
        dbSQL = dbSQL & "   AND D_請求個別.店舗CD   = " & apMainTenpoCd
    End If
    'SQL実行
    Select Case cDaoSel2Mem(dbSQL, xarrTempTbl())
    Case SQL_SUCCESS
        If xarrTempTbl(0, 0) = "0" Then
            afUpdSeikyuRireki = True
            Exit Function
        End If
    Case SQL_DATA_NONE
        Call asPutErrLog("afUpdSeikyuRireki", "請求マスタが削除されているか変更されています")
        afUpdSeikyuRireki = True
        Exit Function
    Case SQL_NG
        Call asPutDBErrLog("afUpdSeikyuRireki", dbSQL)
        Exit Function
    End Select
    
    '請求書仮金額を求め、更新判断を行う
    dbSQL = ""
    dbSQL = dbSQL & "SELECT"
    dbSQL = dbSQL & " CASE"
    dbSQL = dbSQL & " WHEN IsNull(請求仮金額,0) >= " & G_CON_CHOSEI_MONEY10 & ""
    dbSQL = dbSQL & " THEN 1"
    dbSQL = dbSQL & " WHEN 0 < IsNull(請求仮金額,0) AND IsNull(請求仮金額,0) < " & G_CON_CHOSEI_MONEY10 & ""
    dbSQL = dbSQL & " THEN 2"
    dbSQL = dbSQL & " ELSE 0"
    dbSQL = dbSQL & " END AS 更新ﾌﾗｸﾞ"
    dbSQL = dbSQL & ",IsNull(当月請求金額,0) AS 当月請求金額"
    dbSQL = dbSQL & ",IsNull(請求仮金額,0) AS 請求仮金額"
    dbSQL = dbSQL & " FROM "
    dbSQL = dbSQL & "(SELECT"
    dbSQL = dbSQL & " (当月請求金額 + (CASE WHEN 前月課金差額 > 0 THEN 前月課金差額 ELSE 0 END)) AS 請求仮金額"
    dbSQL = dbSQL & ",当月請求金額"
    dbSQL = dbSQL & "  FROM D_請求書履歴 "
    dbSQL = dbSQL & " WHERE 企業区分= " & apMainKigyoKbn
    dbSQL = dbSQL & "   AND 企業CD= " & apMainKigyoCd
    dbSQL = dbSQL & "   AND 請求書番号='" & apRireki_varSeikyuNo & "'"
    dbSQL = dbSQL & ") AS TMP"
    'SQL実行
    Select Case cDaoSel2Mem(dbSQL, xarrTempTbl())
        Case SQL_NG
            Call asPutDBErrLog("afUpdSeikyuRireki", dbSQL)
            Exit Function
        Case SQL_DATA_NONE
            afUpdSeikyuRireki = True
            Exit Function
        Case SQL_SUCCESS
            Select Case xarrTempTbl(0, 0)
            Case "1"
                '請求書仮金額>=調整金額10の場合、当月請求金額を以下の通りとする
                xTogetuSeikyuMoney = CLng(xarrTempTbl(1, 0)) + G_CON_CHOSEI_MONEY10 * -1
                xCyoseiMoney10 = G_CON_CHOSEI_MONEY10 * -1
            Case "2"
                '0<請求書仮金額<調整金額10の場合、WEB発行値引き金額を以下の通りとする
                xTogetuSeikyuMoney = CLng(xarrTempTbl(1, 0)) + CLng(xarrTempTbl(2, 0)) * -1
                xCyoseiMoney10 = CLng(xarrTempTbl(2, 0)) * -1
            Case Else
                '請求書仮金額<=0の場合、更新対象外
                afUpdSeikyuRireki = True
                Exit Function
            End Select
    End Select
    Call asPutLog("afUpdSeikyuRireki", "WEB発行対象の為、更新処理開始")
    
    '◆◇ D_請求書履歴にﾃﾞｰﾀ更新 ◇◆
    dbSQL = ""
    dbSQL = dbSQL & "UPDATE D_請求書履歴 SET"
    dbSQL = dbSQL & " 当月請求金額 = " & xTogetuSeikyuMoney & ""
    dbSQL = dbSQL & ",当月消費税 = ROUND(" & xTogetuSeikyuMoney & " * " & GDP030_cgcurZei & ", 0)"
    dbSQL = dbSQL & ",調整金額10 = " & xCyoseiMoney10 & ""
    dbSQL = dbSQL & ",調整項目名10 = '" & G_CON_CHOSEI_NAME10 & "'"
    dbSQL = dbSQL & " WHERE 企業区分 = " & apMainKigyoKbn
    dbSQL = dbSQL & " AND 企業CD = " & apMainKigyoCd
    dbSQL = dbSQL & " AND 請求書番号 ='" & apRireki_varSeikyuNo & "'"
    If Not (cAdoExecSql(dbSQL, False)) Then
        Call asPutDBErrLog("afUpdSeikyuRireki", dbSQL)
        Exit Function
    End If
    Call asPutLog("afUpdSeikyuRireki", "【D_請求書履歴】 請求書番号:" & apRireki_varSeikyuNo & ",当月請求金額：" & xTogetuSeikyuMoney & ",当月消費税:" & xTogetuSeikyuMoney * GDP030_cgcurZei & ",調整金額10：" & xCyoseiMoney10)
    
    '◆◇ D_請求書履歴明細にﾃﾞｰﾀ更新 ◇◆
    '調整項目名10
    dbSQL = ""
    dbSQL = dbSQL & "UPDATE D_請求書履歴明細 SET"
    dbSQL = dbSQL & " 明細名称 = '" & G_CON_CHOSEI_NAME10 & "'"
    dbSQL = dbSQL & ",請求金額 = " & xCyoseiMoney10
    dbSQL = dbSQL & " WHERE 請求書番号 = '" & apRireki_varSeikyuNo & "'"
    dbSQL = dbSQL & " AND 行番号 = " & conCyosei10
    dbSQL = dbSQL & " AND 前月ﾌﾗｸﾞ = 0"
    If Not (cAdoExecSql(dbSQL, False)) Then
        Call asPutDBErrLog("afUpdSeikyuRireki", dbSQL)
        Exit Function
    End If
    Call asPutLog("afUpdSeikyuRireki", "【D_請求書履歴明細】 明細名称:" & G_CON_CHOSEI_NAME10 & ",請求金額：" & xCyoseiMoney10)
    
    If apstrReducedTaxRateStartDate <= aptypeSeikyuInfo.strSimeTo Then
        '軽減税率開始後の場合、税率別対象合計と税率別消費税と消費税を更新
        '税率別対象合計
        dbSQL = ""
        dbSQL = dbSQL & "UPDATE D_請求書履歴明細 SET"
        dbSQL = dbSQL & " 請求金額 = " & xTogetuSeikyuMoney
        dbSQL = dbSQL & " WHERE 請求書番号 = '" & apRireki_varSeikyuNo & "'"
        dbSQL = dbSQL & " AND 行番号 = 9999"
        dbSQL = dbSQL & " AND 前月ﾌﾗｸﾞ = 0"
        If Not (cAdoExecSql(dbSQL, False)) Then
            Call asPutDBErrLog("afUpdSeikyuRireki", dbSQL)
            Exit Function
        End If
        Call asPutLog("afUpdSeikyuRireki", "【D_請求書履歴明細】 税率別対象合計 ,請求金額：" & xTogetuSeikyuMoney * GDP030_cgcurZei)
        
        '税率別消費税と消費税
        dbSQL = ""
        dbSQL = dbSQL & "UPDATE D_請求書履歴明細 SET"
        dbSQL = dbSQL & " 請求金額 = ROUND(" & xTogetuSeikyuMoney & "*" & GDP030_cgcurZei & ",0)"
        dbSQL = dbSQL & " WHERE 請求書番号 = '" & apRireki_varSeikyuNo & "'"
        dbSQL = dbSQL & " AND 行番号 IN (10000, 10001)"
        dbSQL = dbSQL & " AND 前月ﾌﾗｸﾞ = 0"
        If Not (cAdoExecSql(dbSQL, False)) Then
            Call asPutDBErrLog("afUpdSeikyuRireki", dbSQL)
            Exit Function
        End If
        Call asPutLog("afUpdSeikyuRireki", "【D_請求書履歴明細】 税率別消費税と消費税 ,請求金額：" & xTogetuSeikyuMoney * GDP030_cgcurZei)
    Else
        '消費税
        dbSQL = ""
        dbSQL = dbSQL & "UPDATE D_請求書履歴明細 SET"
        dbSQL = dbSQL & " 請求金額 = ROUND(" & xTogetuSeikyuMoney & "*" & GDP030_cgcurZei & ",0)"
        dbSQL = dbSQL & " WHERE 請求書番号 = '" & apRireki_varSeikyuNo & "'"
        dbSQL = dbSQL & " AND 行番号 = " & conSyohizei
        dbSQL = dbSQL & " AND 前月ﾌﾗｸﾞ = 0"
        If Not (cAdoExecSql(dbSQL, False)) Then
            Call asPutDBErrLog("afUpdSeikyuRireki", dbSQL)
            Exit Function
        End If
        Call asPutLog("afUpdSeikyuRireki", "【D_請求書履歴明細】 明細名称:消費税 ,請求金額：" & xTogetuSeikyuMoney * GDP030_cgcurZei)
    End If
       
    afUpdSeikyuRireki = True
    
    Exit Function
Err_Proc:
    Call asPutErrLog("afUpdSeikyuRireki")
End Function

Private Sub afGetJishaKanrenNebikiData(ByVal vintShohinKbn As Integer, ByVal vlngLimitHight As Long)
'************************************************************************
'*  関数名　　: afGetJishaKanrenNebikiData
'*  機能概要　: 自社管理食材数・関連付け商品数値引き明細データ作成処理
'*  引数　　　: vintShohinKbn : 新料金体系商品数区分（1：自社管理食材数 2：関連付け商品数）
'*  　　　　　: vlngLimitHight : 上限金額
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: Rev 25.1.20  V2A9-983 (食の安心リニューアル関連)ASPITからの請求における利用料計算機能追加 (s-1296) by 伊藤
'************************************************************************
    Dim xIdx As Integer
    Dim xSeikyuKingaku As Long       '請求金額
    Dim xNebiki As Long              '値引き
    Dim xMeisaiName As String        '明細名称
    Dim xMeisaiNebikiName As String  '明細名称(値引き)

    xSeikyuKingaku = 0
    xNebiki = 0

    Select Case vintShohinKbn
        Case G_CON_SHOHIN_KBN_JISHA
            xMeisaiName = G_CON_MEISAI_NAME_JISHA_SAFETY
            xMeisaiNebikiName = G_CON_MEISAI_NAME_JISHA_NEBIKI_SAFETY
        Case G_CON_SHOHIN_KBN_KANREN
            xMeisaiName = G_CON_MEISAI_NAME_KANREN_SAFETY
            xMeisaiNebikiName = G_CON_MEISAI_NAME_KANREN_NEBIKI_SAFETY
    End Select

    '請求金額取得
    For xIdx = 0 To UBound(apstrSeikyuEigyo, 2)
        If apstrSeikyuEigyo(P_CON_MEISAI_P_CON_MEISAI_NM, xIdx) = xMeisaiName Then
            xSeikyuKingaku = apstrSeikyuEigyo(P_CON_MEISAI_MONEY_SEIKYU, xIdx)
            Exit For
        End If
    Next

    '値引き明細作成
    If (xSeikyuKingaku > vlngLimitHight) And (vlngLimitHight <> 0) Then
       '請求金額が上限金額を上回る場合、値引額を設定
        xNebiki = (xSeikyuKingaku - vlngLimitHight) * -1
        'データ登録用変数にデータをセット
        apMeisai_strMeisaiNm = xMeisaiNebikiName
        apKakinInfo_intKakinKbn = G_CON_KAKIN_KBN_SAFETY_GOODS
        apintChoseiKbn = 1
        '明細行作成
        Call asSetMeisaiLine(apstrSeikyuEigyo, "Null", CStr(xNebiki), 1, 0, 0, vintShohinKbn, true)
    End If

End Sub
