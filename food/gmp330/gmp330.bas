Attribute VB_Name = "gmp330"
'************************************************************************
'   Revision ：001 2001/08/28 by yamamura 日付の9999/99/99を認可
'                                           仕入先Mにない場合のエラーセット
'   Revision ：002 2001/09/17 by yamamura ヘッダー.フッダーの追加
'   Revision ：003 2001/09/28 by yamamura L_ﾒｰﾙFにﾌﾟﾛｸﾞﾗﾑIDが出力されていないのを修正
'   Revision ：004 2001/10/10 by yamamura 大分類､中分類の追加
'   Revision ：1.1.0   2001/12/13 by yamamura 諸口、相場品区分追加
'   Revision ：1.1.1   2001/12/19 by yamamura 発注入り数のチェック修正(0は不可)
'   Revision ：1.1.2   2002/02/28 by yamamura 未承認分は相場品も企業反映しないように修正
'   Revision ：1.2.2   2002/03/14 by J.Yamaguchi 業者＊＊対応
'   Revision ：1.3.2   2002/03/25 by Yamamura 業者委任ﾌﾗｸﾞによ分類、名称を更新する
'   Revision ：1.5.2   2002/04/15 by Yamamura 分類、名称が変わった場合は自動承認不可
'   Revision ：1.6.3   2002/05/24 by Yamamura 半角チェックを追加
'            ：1.7.3   2002/07/25 by nakamoto 二次店項目を更新対象としない
'   Revision ：1.9.4   2003/01/29 by Furou    営業所対応(食材ﾃﾞｰﾀｻｰﾊﾞｰﾊﾟｽ・ASP担当窓口ﾒｰﾙｱﾄﾞﾚｽ)
'   Revision ：1.9.4   2003/01/30 by Furou    食材ﾃﾞｰﾀｻｰﾊﾞｰﾊﾟｽ未設定対応
'   Revision ：3.9.29  2003/09/29 by Yamamura   特定企業－業者は規格を更新しないよう修正（サザビー対応）
'   Revision ：4.1.6   2004/01/06 by Yamamura　フォルダﾁｪｯｸを削除
'   Revision ：4.2.23  2004/04/23 by Yamamura　諸口を複数登録できるように変更
'   Revision ：4.8.17  2004/08/17 by Yamamura　FTPデータにてエラーを送信するように変更
'   Revision ：5.8.25  2005/08/25 by toho大森　配送パターン・店舗単価区分対応
'   Revision ：5.9.26  2005/09/26 by toho大森　エラーチェック不具合対応
'   Revision ：5.10.27 2005/10/27 by 山村 ログの吐き出し対応
'   Revision ：5.11.1  2005/11/01 by 山村 レスポンス改善
'   Revision ：6.6.8   2006/06/08 by 山村 バグ修正(100件超えた場合)
'   Revision ：8.11.19 2008/11/19 by 安倍 FDB機能連携対応に伴う改修
'                                         不要なコメント文の削除
'   Revision ：9.5.22  2009/05/22 by 北原 FDBメーカー対応;FDB連携データにITFコード追加
'   Revision ：9.10.5  2009/10/05 by 大庭 FDBﾌﾗｸﾞの判定方法変更、商品情報管理区分追加
'   Revision ：10.1.21 2010/01/21 by 鈴木 エラーテーブルへのメッセージ追加処理を修正
'   Revision ：10.10.4 2010/10/04 by 神田 在庫管理情報を追加
'   Revision ：11.1.19 2011/01/19 by 西野 企業食材CD必須解除/業者取扱開始日・業者取扱終了日追加対応
'   Revision ：11.3.24 2011/03/24 by 山村 単価適用区分チェック時に諸口の場合、単価＝０を許可するように修正
'   Revision ：11.6.27 2011/06/27 by 山村 在庫管理時、食材単位のデータ生成時企業CD=0を作成しないように修正
'   Revision ：14.1.29 2014/01/29 by 吉村 No.13_001 新受発注システム プロシージャ[PM_業者企業食材_承認履歴_登録更新]の呼び出しを追加
'   Revision ：14.3.7  2014/03/07 by 土井 企業フォルダからの取込機能追加（イートアンド様対応）、単価0円対応
'   Revision ：14.6.10 2014/06/10 by 内田 自動承認処理(自動切換処理含む)の追加対応
'   Revision ：14.9.12 2014/09/12 by 福岡 自動承認、必須チェック時の大分類CD、中分類CD=0不許可対応
'   Revision ：14.9.26 2014/09/26 by 末永 「商品情報管理更新権限区分」項目取得条件変更
'   Revision ：14.10.15 2014/10/15 by 福岡 承認済時の大分類CD=0許可対応
'   Revision ：14.11.26 by tamura 食材ﾙｰﾙ取得時業者CDをヘッダー⇒明細の業者CDを使用する様修正
'                                 業者食材マスタにのみ(企業食材マスタにはなく)存在する場合、大分類CD:0でも
'                                 企業食材マスタが登録出来てしまうバグ修正
'*  Revision ：14.12.3 by 福岡 通知を行わない前提条件に承認済であることを追加
'*  Revision ：15.4.7  by tamura エラーメール更新時、企業情報取得処理追加/対象仕入先営業所ループ時の初期化処理追加
'*  Revision ：15.4.16 by 江崎 xLineBuffer_M04、xLineBuffer_M05がクリアされない不具合修正
'*  Revision ：15.05.15 by 樋野  PermissionDenied発生時の保守対応(リコンパイル)
'*  Revision ：15.10.5 by 西野  M01～M03のﾁｪｯｸでｴﾗｰ発生時は次のM01の食材を読見込むように修正
'*           ：Rev 16.12.9  業者委任が『可』の設定時、業者が変更不可の項目が企業から変更されても、申請の際未承認になる不具合修正 by 力久
'*           ：Rev 17.3.22  備考がNULL→空文字、または温度帯がNULL→0となる場合は変更扱いとならないよう修正 by 末永
'*           ：Rev 19.1.7　No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 川村
'*           ：Rev 19.4.23 マスタ値の新消費税区分開始日がNULL or 空文字だった場合'9999/99/99'と扱うように修正 by 川村
'*           ：Rev 20.4.27  No.126 FTP連携時の仕入先食材コード上書き対応（s-1046） by 川村
'************************************************************************

'************************************************************************
'   プログラム名 ：業者食材マスタ更新(Gmp330)
'************************************************************************
Option Explicit
Option Base 0

'■定数
Private Const FTP01LEN = 128
Private Const FTP02LEN = 128
Private Const FTP03LEN = 128
Private Const FTP04LEN = 128
Private Const FTPHFLEN = 128
Private Const FTPEFLEN = 128
Private Const ERR_TABLE_NUM = 100

Private Const LAST_UPDATE_USER_ID = "gmp330" '最終更新ﾕｰｻﾞID
Private Const LAST_UPDATE_COM_TYPE = 2       '最終更新利用者区分
Private Const LAST_UPDATE_STATUS = 12       '最終更新ｽﾃｰﾀｽ

Public ERR_MSG As String * 89       'エラーメッセージ

Private agSiireData()   As String   '処理データ
Private agSiireData2()  As String   '処理データ
Private agIdx           As Long     'カウンタ
Private agsSvDir        As String   '処理対象サーバーパス
Private agFileNm        As String   '処理対象ファイル名
Private agErrTbl(ERR_TABLE_NUM + 1)   As String * 100    'エラーテーブル
Private agInCnt         As Long     '入力件数
Private agErrCnt        As Long     'エラー件数
Private agInsCnt        As Long     '追加件数
Private agUpdCnt        As Long     '更新件数
Private agErrSeq        As Long     'エラーテーブルSEQ
Private agSoubaKyokaKbn As Variant  '相場品使用区分
Private agKikakuUpdFlg  As Long     '規格更新フラグ
Private agAryFTPErr()   As String   'FTPエラー返信用
Private agShiireCd      As Currency
Private agstrPath       As String
Private agKigyoCd       As Long         '企業コード  Rev 14.3.7 add
Private agSyoriKbn      As Integer      '処理区分(0:通常　1:企業フォルダ処理)　Rev 14.3.7 add
Private agResultTenpKbn As Integer      '結果ファイル添付区分（0:添付無し 1:添付有り）　Rev 14.3.7 add
Private agstrKigyoName      As String   '企業略称   Rev 14.3.7 add
Private agstrShiiresakiName As String   '仕入先略称 Rev 14.3.7 add
Private agstrMailTmpPath    As String   'メール送信時の添付ファイルの保存パス  Rev 14.3.7
Private agstrProgramID      As String   'プログラムID  Rev 14.3.7
Private agMHacchuCtrlFlg    As Integer  'M_発注ｺﾝﾄﾛｰﾙ存在ﾌﾗｸﾞ(0:存在しない  1:存在する)　Rev　14.3.7

'M_企業仕入先項目
Private agJidoShoninKbn                 As Integer '食材自動承認区分(0:自動承認しない  1:自動承認する)　Rev　14.6.10
Private agJidoKirikaeKbn                As Integer '食材自動切換区分(0:自動切換しない  1:自動切換する)　Rev　14.6.10
Private agGyosyaIninFlg                 As Integer '業者委任ﾌﾗｸﾞ
Private agShokuzaiShoninRouteUseKubun   As Integer '食材承認ルート使用有無区分

Private Type Txt_FTP                'ＦＴＰファイル
    fsData      As String * 128     '
End Type

Private Type Txt_FTP01              'ＦＴＰファイル（明細１）
    Kubun        As String * 1       'レコード区分□
    Syubetu      As String * 2       'データ種別
    GyousyaCd    As String * 8       '業者CD
    GyousyaSCd   As String * 13      '業者食材CD
    KigyouCd     As String * 8       '企業CD
    KigyouSCd    As String * 13      '企業食材CD
    ToribiFrom   As String * 8       '取扱開始日
    ToribiTo     As String * 8       '取扱終了日
    Tankabi      As String * 8       '新単価開始日
    HOldUrika    As String * 9       '本部旧売価
    HNewUrika    As String * 9       '本部新売価
    TOldUrika    As String * 9       '店舗旧売価
    TNewUrika    As String * 9       '店舗新売価
    TankaTani    As String * 4       '単価単位
    HacyuIri     As String * 9       '発注入数
    HacyuTan     As String * 4       '発注単価
    Szeikubun    As String * 1       '消費税区分
    Hacyukubun   As String * 1       '発注区分
    Buturyukbn   As String * 1       '物流区分
    SyokutiKbn   As String * 1       '諸口区分
    SoubahinKbn  As String * 1       '相場品区分
    TaxRateKubun As String * 1       '消費税率区分
End Type
Private Type Txt_FTP02           'ＦＴＰファイル（明細２）
    Kubun                        As String  'レコード区分
    Syubetu                      As String  'データ種別
    GSyokuNm                     As String  '業者食材名称
    GSyokuNmk                    As String  '業者食材カナ名称
    Kikaku                       As String  '規格名称
    KikakuNmk                    As String  '規格カナ名称
    FuteikanTargetKubun          As String  '不定貫対象区分
    DenpyoMeisaiInputTargetKubun As String  '伝票明細入力対象区分
    GSyokuzaiCodeUpdateKubun     As String  '仕入先食材コード更新区分
    yobi                         As String  '予備
End Type
Private Type Txt_FTP03      'ＦＴＰファイル（明細３）
    Kubun                   As String   'レコード区分
    Syubetu                 As String   'データ種別
    KSyokuNm                As String   '企業食材名称
    KSyokuNmk               As String   '企業食材カナ名称
    New2Kaisi               As String   '新二次店開始日
    NijiSiireCd             As String   '二次店仕入先CD
    New2SiireCd             As String   '新二次店仕入先CD
    Daibunrui               As String   '大分類
    Chubunrui               As String   '中分類
    TenKTanKbn              As String   '店舗旧単価適用区分 → 追加
    TenSTanKbn              As String   '店舗新単価適用区分 → 追加
    HaisoPtnCd              As String   '配送パターンCD → 追加
    FDBUseKbn               As String   '商品情報管理区分  add Rev 9.10.5
    ShosuHacchu             As String   '小数発注   add Rev 14.6.10
    OndoTai                 As String   '温度帯     add Rev 14.6.10
    ShokuzaiShoninRouteCode As String   '食材承認ルートコード
End Type
'' add-sta 2008/11/20
Private Type Txt_FTP04              'ＦＴＰファイル（明細４） FDB連携データ
    Kubun       As String           'レコード区分
    Syubetu     As String           'データ種別
    GyousyaCd   As String           '業者CD
    MakerCd     As String           'メーカーCD
    MakerPrvCd  As String           'メーカープライベートCD
    SyohinCd    As String           '共通商品CD
    ItfCd       As String           'ITFコード
    KigyoFlg    As String           '企業フラグ
    yobi        As String           '予備
End Type
'' add-end 2008/11/20

' add-sta 2010/10/04
Private Type Txt_FTP05              'ＦＴＰファイル（明細５） 在庫管理情報ﾃﾞｰﾀ
    Kubun       As String           'レコード区分
    Syubetu     As String           'データ種別
    ZaikoKbn1   As String           '在庫管理区分１
    ZaikoKbn2   As String           '在庫管理区分２
    TokubaiKbn  As String           '特売区分
    Tanni       As String           '在庫管理単位
    DateFrom    As String           '在庫管理期間開始日
    DateTo      As String           '在庫管理期間終了日
    ShomiKikan  As String           '賞味期間
    ShukkaKigen As String           '出荷期限
    HikiateChk  As String           '引当残数ﾁｪｯｸ
    yobi        As String           '予備
End Type
' add-end 2010/10/04

' add-sta 2014/06/10
Private Type Txt_FTP06              'ＦＴＰファイル（明細６） 追加情報１ﾃﾞｰﾀ
    Kubun           As String       'レコード区分
    Syubetu         As String       'データ種別
    AddHaisoPtn1    As String       '追加配送ﾊﾟﾀｰﾝCD1
    AddHaisoPtn2    As String       '追加配送ﾊﾟﾀｰﾝCD2
    AddHaisoPtn3    As String       '追加配送ﾊﾟﾀｰﾝCD3
    AddHaisoPtn4    As String       '追加配送ﾊﾟﾀｰﾝCD4
    yobi            As String       '予備
End Type

Private Type Txt_FTP07              'ＦＴＰファイル（明細７） 追加情報２ﾃﾞｰﾀ
    Kubun               As String   'レコード区分
    Syubetu             As String   'データ種別
    GyoshaBiko          As String   '業者備考
    NewTaxKubunBeginDate As String   '新消費税区分開始日
    NewTaxKubun         As String   '新消費税区分
    yobi                As String   '予備
End Type

Private Type Txt_FTP08              'ＦＴＰファイル（明細８） Ｎ価情報ﾃﾞｰﾀ
    Kubun           As String       'レコード区分
    Syubetu         As String       'データ種別
    ShiyoKbn2ka     As String       '2価使用区分
    ShiyoKbn3ka     As String       '3価使用区分
    HOldUrika2      As String       '本部旧売価2
    TOldUrika2      As String       '店舗旧売価2
    TOldTankaKbn2   As String       '店舗旧単価適用区分2
    HNewUrika2      As String       '本部新売価2
    TNewUrika2      As String       '店舗新売価2
    TNewTankaKbn2   As String       '店舗新単価適用区分2
    HacyuIri2       As String       '発注入数2
    HacyuTan2       As String       '発注単位2
    HOldUrika3      As String       '本部旧売価3
    TOldUrika3      As String       '店舗旧売価3
    TOldTankaKbn3   As String       '店舗旧単価適用区分3
    HNewUrika3      As String       '本部新売価3
    TNewUrika3      As String       '店舗新売価3
    TNewTankaKbn3   As String       '店舗新単価適用区分3
    HacyuIri3       As String       '発注入数3
    HacyuTan3       As String       '発注単位3
    yobi            As String       '予備
End Type

Private Type Txt_FTP09              'ＦＴＰファイル（明細９） ２価追加情報ﾃﾞｰﾀ
    Kubun           As String       'レコード区分
    Syubetu         As String       'データ種別
    GyoshaBiko      As String       '業者備考
    yobi            As String       '予備
End Type

Private Type Txt_FTP10              'ＦＴＰファイル（明細１０） ３価追加情報ﾃﾞｰﾀ
    Kubun           As String       'レコード区分
    Syubetu         As String       'データ種別
    GyoshaBiko      As String       '業者備考
    yobi            As String       '予備
End Type
' add-end 2014/06/10

Private Type Txt_FTPHF              'ファイルヘッダー
    Kubun       As String * 1       'レコード区分
    Syubetu     As String * 2       'データ種別
    SyoriHiduke As String * 8       '処理日付
    SyoriTime   As String * 6       '処理時間
    GyousyaCd   As String * 8       '業者CD
    RecoredCnt  As String * 6       'レコード件数
    yobi        As String * 97      '予備
End Type
Private Type Txt_FTPEF              'ファイルフッタ
    Kubun       As String * 1       'レコード区分
    Syubetu     As String * 2       'データ種別
    SyoriHiduke As String * 8       '処理日付
    SyoriTime   As String * 6       '処理時間
    GyousyaCd   As String * 8       '業者CD
    RecoredCnt  As String * 6       'レコード件数
    yobi        As String * 97      '予備
End Type

Private FtpDataHF        As Txt_FTPHF
Private FtpDataEF        As Txt_FTPEF
Private FtpData          As Txt_FTP
Private FtpData01        As Txt_FTP01
Private FtpData02        As Txt_FTP02
Private FtpData03        As Txt_FTP03
'' add-sta 2008/11/20
Private FtpData04       As Txt_FTP04
'' add-end 2008/11/20

' add-sta 2010/10/04
Private FtpData05       As Txt_FTP05
' add-end 2010/10/04

' add-sta 2014/06/10
Private FtpData06       As Txt_FTP06
Private FtpData07       As Txt_FTP07
Private FtpData08       As Txt_FTP08
Private FtpData09       As Txt_FTP09
Private FtpData10       As Txt_FTP10

Private Type SyokuzaiRule
    KetasuKbn           As Integer  '企業食材CD桁数区分
    Ketasu              As Integer  '企業食材CD桁数
    InitialKbn          As Integer  '企業食材CD頭文字区分
    Initial             As String   '企業食材CD頭文字
    CodeHaniKbn         As Integer  '使用コード範囲区分
    CodeFrom            As String   '使用コード範囲開始
    CodeTo              As String   '使用コード範囲終了
    JidoHubanKbn        As Integer  '自動付番区分
    TourokuKengenKbn    As Integer  '新規登録権限区分
    KoshinKengenKbn     As Integer  '更新権限区分
    ShohinInfoKengenKbn As Integer  '商品情報管理更新権限区分
    KSyokuzaiCdSeigyo   As Integer  '企業食材CD入力制御
    KSyokuzaiNmSeigyo   As Integer  '企業食材名称入力制御
    KSyokuzaiKanaSeigyo As Integer  '企業食材ｶﾅ名称入力制御
    KikakuSeigyo        As Integer  '規格入力制御入力制御
    DaibunruiSeigyo     As Integer  '食材大分類入力制御
    ChubunruiSeigyo     As Integer  '食材中分類入力制御
    KikakuIninKbn       As Integer  '食材規格委任区分
    GSyokuzaiCdSyonin   As Integer  '業者食材CD承認通知
    GSyokuzaiNmSyonin   As Integer  '業者食材名称承認通知
    GsyokuzaikanaSyonin As Integer  '業者食材ｶﾅ名称承認通知
    KikakuSyonin        As Integer  '規格承認通知
    kikakuKanaSyonin    As Integer  '規格ｶﾅ承認通知
    HaisoPtnSyonin      As Integer  '配送ﾊﾟﾀｰﾝ承認通知
    SobahinSyonin       As Integer  '相場品の売価変更承認通知
End Type

Dim agRuleData          As SyokuzaiRule
Dim agMaxKetasu         As Long
Dim agCodeKetasu        As Long
Dim agTuikaHaisoPtnCnt  As Integer
Dim agTuikaHaisoPtnCd   As String
' add-end 2014/06/10

Private Type GyoshaKigyoShokuzai        '-- M_業者企業食材 --
    ShokuzaiId              As Long     '食材ID
    DeleteDate              As String   '削除予定日付
    ShokuzaiShoninRouteCode As Long     '食材承認ルートコード
    KigyoShokuzaiCode       As String   '企業食材CD
End Type
Dim agGyoshaKigyoShokuzaiData As GyoshaKigyoShokuzai

Dim agDefaultTaxRateKubun As Integer    '消費税率区分の初期値

'仕入先食材コードの更新用
Dim agUpdateTargetGSyokuzaiCode As String
Dim agIsUpdateGSyokuzaiCode As Boolean

Private agstrStartTime As String    '起動時間
Private agstrEndTime As String      '終了時間

Private agLogFlg As String

Private Sub Main()
'************************************************************************
'* 関数名　　: Main()
'* 版数　　　: 1.2.2
'* 機能概要　: 業者食材マスタ更新
'* 引数　　　:
'* 戻り値　　:
'* 備考　　　:M_仕入先を読み込み食材ﾃﾞｰﾀｻｰﾊﾞｰﾊﾟｽに存在するファイルを元に
'*           :業者食材マスタを更新・メールＦにログを出力
'* 更新履歴　: 2001/03/09 Ver 001 版数を001とする  by 白石
'*           :1.8.4 2002/07/25 by nakamoto 二次店項目を更新対象としない
'*           : Rev 14.3.7  企業フォルダからの取込機能追加（イートアンド様対応） by 土井
'*           : Rev 15.4.7  初期化処理追加 by tamura
'************************************************************************
    Dim idx    As Integer
    Dim xLoop As Integer
    Dim chkSvDir As String
    Dim apErrorMsg As String
    Dim xFolda As String    '2003/01/29 ADD
    Dim xTempFileNm() As String

    On Error GoTo Err_Proc

    agLogFlg = Trim(INIGetSettingString("LOG", "GMP330", CurDir & "\CONST.INI"))
    If agLogFlg = "" Then agLogFlg = "0"

    Call csPutLog("Main", "処理開始", "gmp330", CInt(agLogFlg))

    Erase agstrError
    dbErrDescription = ""
    agstrStartTime = Format(Now, "yyyy/mm/dd hh:nn:ss") '起動時間取得

    If Not (cfConnectDatabase) Then Exit Sub

    'M_仕入先営業所より食材ﾃﾞｰﾀｻｰﾊﾞｰﾊﾟｽ・ASP担当窓口ﾒｰﾙｱﾄﾞﾚｽを取得する
    '食材ﾃﾞｰﾀｻｰﾊﾞｰﾊﾟｽがM_仕入先と同じ場合は、M_仕入先.ASP担当窓口ﾒｰﾙｱﾄﾞﾚｽを使用する
    'Rev 14.3.7 start edit
    'dbSQL = "SELECT 仕入先CD, 食材ﾃﾞｰﾀｻｰﾊﾞｰﾊﾟｽ, ASP担当窓口ﾒｰﾙｱﾄﾞﾚｽ, 0 AS 営業所CD, '' as 営業所名称"
    'dbSQL = dbSQL & " FROM M_仕入先"
    'dbSQL = dbSQL & " UNION"
    'dbSQL = dbSQL & " SELECT M_仕入先営業所.仕入先CD, M_仕入先営業所.食材ﾃﾞｰﾀｻｰﾊﾞｰﾊﾟｽ, M_仕入先営業所.ASP担当窓口ﾒｰﾙｱﾄﾞﾚｽ, 営業所CD, 営業所名称"
    'dbSQL = dbSQL & " FROM M_仕入先営業所"
    'dbSQL = dbSQL & " INNER JOIN M_仕入先 ON M_仕入先.仕入先CD = M_仕入先営業所.仕入先CD"
    'dbSQL = dbSQL & " ORDER BY 仕入先CD, 営業所CD"
    dbSQL = ""
    dbSQL = dbSQL & " SELECT 仕入先CD, 食材ﾃﾞｰﾀｻｰﾊﾞｰﾊﾟｽ, ASP担当窓口ﾒｰﾙｱﾄﾞﾚｽ, 0 AS 営業所CD, '' AS 営業所名称, 0 AS 処理区分, 0 AS 添付区分"
    dbSQL = dbSQL & "   FROM M_仕入先"
    dbSQL = dbSQL & "  UNION"
    dbSQL = dbSQL & " SELECT M_仕入先営業所.仕入先CD, M_仕入先営業所.食材ﾃﾞｰﾀｻｰﾊﾞｰﾊﾟｽ, M_仕入先営業所.ASP担当窓口ﾒｰﾙｱﾄﾞﾚｽ, 営業所CD, 営業所名称, 0 AS 処理区分, 0 AS 添付区分"
    dbSQL = dbSQL & "   FROM M_仕入先営業所"
    dbSQL = dbSQL & "  INNER JOIN M_仕入先 ON M_仕入先.仕入先CD = M_仕入先営業所.仕入先CD"
    dbSQL = dbSQL & "  UNION"
    dbSQL = dbSQL & " SELECT 企業CD, ﾃﾞｰﾀﾊﾟｽ, ﾒｰﾙｱﾄﾞﾚｽ, 0 AS 営業所CD, '' AS 営業所名称, 処理区分, 結果ﾌｧｲﾙ添付区分"
    dbSQL = dbSQL & "   FROM MNT_FTP連携ﾃﾞｰﾀ取込特殊設定"
    dbSQL = dbSQL & "  WHERE 処理区分 = 1"
    dbSQL = dbSQL & "  ORDER BY 処理区分, 1, 営業所CD"
    'Rev 14.3.7 end
    
    xFolda = ""
    agstrMailTmpPath = ""   'Rev 14.3.7 add
    
    If cDaoSel2Mem(dbSQL, agSiireData()) <> SQL_SUCCESS Then
        Call csPutLog("Main", dbErrDescription & "【" & dbSQL & "】", "Err_gmp330")
        Call cfCloseDatabase
        Exit Sub
    End If

    Call csPutLog("Main", "対象仕入先食材ﾊﾟｽ取得", "gmp330", CInt(agLogFlg))

    For agIdx = 0 To UBound(agSiireData, 2)
        '初期化
        Erase xTempFileNm
        agstrKigyoName = ""
        agstrShiiresakiName = ""
        
        'Rev 14.3.7 start edit
        'agShiireCd = CCur(agSiireData(0, agIdx))
        agstrPath = agSiireData(1, agIdx)
        agSyoriKbn = agSiireData(5, agIdx)      '処理区分
        agResultTenpKbn = agSiireData(6, agIdx) '結果ﾌｧｲﾙ添付区分
        If agSyoriKbn = 0 Then
            '処理区分=0の場合、既存処理
            agShiireCd = CCur(agSiireData(0, agIdx))
            agstrProgramID = "gmp330"
        Else
            '処理区分=1の場合、企業コードをセット
            agShiireCd = 0
            agKigyoCd = CLng(agSiireData(0, agIdx))
            agstrProgramID = "gmp331"   'gkp130用の対応（const.iniにはこのIDを記載）
        End If
        'Rev 14.3.7 end
        
        'M_仕入先情報時(営業所CD = 0)、食材ﾃﾞｰﾀｻｰﾊﾞｰﾊﾟｽ保存
        If CLng(agSiireData(3, agIdx)) = 0 Then
            xFolda = agSiireData(1, agIdx)
        End If

        'M_仕入先情報時 OR 仕入先と営業所の食材ﾃﾞｰﾀｻｰﾊﾞｰﾊﾟｽが違う時、以下の処理を行う
        If agSiireData(3, agIdx) = 0 Or agSiireData(1, agIdx) <> xFolda Then
            agsSvDir = agSiireData(1, agIdx) & "*.*"
            
            If Dir(agSiireData(1, agIdx), vbDirectory) = "" Then
            Else
                'M_仕入先営業所.食材ﾃﾞｰﾀｻｰﾊﾞｰﾊﾟｽが未設定の場合、処理なし
                If agSiireData(1, agIdx) <> "" Then
                    idx = -1
                    'ファイル検索
                    agFileNm = Dir(agsSvDir)
                    Do While agFileNm <> ""
                        If LCase(Left(agFileNm, 8)) = "syokuzai" Then
                            idx = cGetArrayCount2(xTempFileNm)
                            ReDim Preserve xTempFileNm(idx)
                            xTempFileNm(idx) = agFileNm
                        End If
                        agFileNm = Dir                     ' 次のファイル名を返します。
                    Loop

                    If idx >= 0 Then
                        For xLoop = 0 To UBound(xTempFileNm)
                            agFileNm = xTempFileNm(xLoop)

                            Call csPutLog("Main", "処理ﾌｧｲﾙ【" & agFileNm & "】", "gmp330", CInt(agLogFlg))

                            For idx = 0 To ERR_TABLE_NUM
                                agErrTbl(idx) = ""
                            Next
                            agInCnt = 0
                            agErrCnt = 0
                            agInsCnt = 0
                            agUpdCnt = 0
                            agErrSeq = 0
                            'ＦＴＰ送信済みチェック
                            If Not (reName(agSiireData(1, agIdx) & agFileNm)) Then
                                Call csPutLog("gmp330", "処理ﾌｧｲﾙ【" & agFileNm & "】", "ftpchk")
                           Else
                                '  ファイル単位の処理
                               Call FileSelProc
                                '  L_メールＦの作成
                               'Rev 14.3.7 edit
                               'Call MailUpdProc(CCur(agSiireData(0, agIdx)))
                               Call MailUpdProc(agShiireCd)
                                '  対象ファイルの削除
                               FileCopy agSiireData(1, agIdx) & agFileNm, agSiireData(1, agIdx) & Format(Now, "yyyymmddhhnnss") & agFileNm
                               Kill (agSiireData(1, agIdx) & agFileNm)
                            End If
                        Next
                    End If
                End If
            End If
        End If
    Next

    agstrEndTime = Format(Now, "yyyy/mm/dd hh:nn:ss") '終了時間取得
    If dbErrDescription = "" Then
        apErrorMsg = "正常終了"
    Else
        apErrorMsg = CStr(dbErrDescription)
    End If
    Call csInsBatchLog("gmp330", agstrStartTime, agstrEndTime, apErrorMsg)
    Call asSetLogData(agstrStartTime, agstrEndTime)
    Call csLMailSet(agstrLogData())

    Call cfCloseDatabase
    Call csPutLog("Main", "処理終了", "gmp330", CInt(agLogFlg))

Exit Sub

Err_Proc:
    agstrEndTime = Format(Now, "yyyy/mm/dd hh:nn:ss") '終了時間取得
    If dbErrDescription = "" Then
        apErrorMsg = "異常終了"
    Else
        apErrorMsg = CStr(dbErrDescription)
    End If
    If dbErrDescription = "" Then
        dbErrDescription = Err.Description
    End If

    Call csPutLog("Main", dbErrDescription, "Err_gmp330")
    Call asErrorSet("ファイルの操作に失敗しました")
    Call csInsBatchLog("gmp330", agstrStartTime, agstrEndTime, apErrorMsg)
    Call asSetLogData(agstrStartTime, agstrEndTime)
    Call csLMailSet(agstrLogData())

End Sub

Private Function FtpChkEF() As Boolean
'************************************************************************
'*  関数名　　: FtpCFtpChkEFhkHF
'*  版数　　　: 001
'*  機能概要　: フッダーファイルチェック
'*  引数　　　: なし
'*  戻り値　　: True:エラーなし        false:エラー有り
'*  備考　　　:
'*  更新履歴　: 2001/09/17 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim wDate As String

    Call csPutLog("FtpChkEF", "ﾌｯﾀﾁｪｯｸ", "gmp330", CInt(agLogFlg))

    FtpChkEF = False

    'レコード区分 データ種別
    If FtpDataEF.Kubun <> "E" Or FtpDataEF.Syubetu <> "00" Then
        Call afSetFTPErrForArray(0, 91, "フッターで")
        Call afApendErrTable(ERR_MSG)
        Exit Function
    End If

'   データ件数
    If IsNumeric(FtpDataEF.RecoredCnt) = False Then
        Call afSetFTPErrForArray(0, 1, "レコード件数")
        If Not afApendErrTable(ERR_MSG) Then
            Exit Function
        End If
    Else
        If CCur(FtpDataEF.RecoredCnt) <> agInCnt - 2 Then
            Call afSetFTPErrForArray(0, 92, "レコード件数：" & CCur(FtpDataEF.RecoredCnt) & "件,実送信データ件数：" & agInCnt - 2 & "件")
            If Not afApendErrTable(ERR_MSG) Then
                Exit Function
            End If
        End If
    End If
    
    FtpChkEF = True

End Function

Private Function FtpChkHF() As Boolean
'************************************************************************
'*  関数名　　: FtpChkHF
'*  版数　　　: 001
'*  機能概要　: ヘッダーファイルチェック
'*  引数　　　: なし
'*  戻り値　　: True:エラーなし        false:エラー有り
'*  備考　　　:
'*  更新履歴　: 2001/09/17 Ver 001 版数を001とする  by 山村
'*            : Rev 14.3.7  企業フォルダからの取込機能追加（イートアンド様対応） by 土井
'*            : 2014/06/10 Rev 14.6.10 自動承認処理追加対応　by 内田
'*            : Rev 15.4.7  企業時(処理区分=1) で明細情報取得できていない場合、ヘッダーより仕入先情報取得 by tamura
'************************************************************************
    Dim wDate As String
    Dim xTemp() As String
    
    FtpChkHF = False

    Call csPutLog("FtpChkHF", "ﾍｯﾀｰﾁｪｯｸ", "gmp330", CInt(agLogFlg))

    'レコード区分 データ種別
    If FtpDataHF.Kubun <> "F" Or FtpDataHF.Syubetu <> "00" Then
        Call afSetFTPErrForArray(0, 91, "ヘッダーで")
        Call afApendErrTable(ERR_MSG)
        Exit Function
    End If
    
    'Rev 14.3.7 start add
    '処理区分=1の場合、ﾌｧｲﾙﾍｯﾀﾞ情報から処理対象仕入先ｺｰﾄﾞを取得する
    If agSyoriKbn = 1 Then
        dbSQL = ""
' edit-sta 2014/06/10 自動承認区分等の取得追加
'        dbSQL = dbSQL & "SELECT 仕入先CD, 仕入先略称, 企業略称"
        dbSQL = dbSQL & "SELECT 仕入先CD, 仕入先略称, 企業略称, 食材自動承認区分, 食材自動切換区分, 業者委任ﾌﾗｸﾞ"
' edit-end 2014/06/10
        dbSQL = dbSQL & "  FROM M_企業仕入先"
        dbSQL = dbSQL & " INNER JOIN M_企業"
        dbSQL = dbSQL & "    ON M_企業仕入先.企業CD = M_企業.企業CD"
        dbSQL = dbSQL & " WHERE M_企業仕入先.企業CD = " & agKigyoCd
        If Trim(FtpData01.GyousyaCd) = "" Then
            '明細情報を取得できていない場合は、ヘッダー情報より取得
            dbSQL = dbSQL & "   AND M_企業仕入先.仕入先CD = " & CLng(FtpDataHF.GyousyaCd)
        Else
            dbSQL = dbSQL & "   AND M_企業仕入先.仕入先CD = " & CLng(FtpData01.GyousyaCd)
        End If
        Select Case cDaoSel2Mem(dbSQL, xTemp())
        Case SQL_NG
            Call csPutLog("FtpChkHF", dbErrDescription & "【" & dbSQL & "】", "Err_gmp330")
            Exit Function
        Case SQL_DATA_NONE
            Call afSetFTPErrForArray(0, 12, CStr(FtpData01.GyousyaCd))
            Call afApendErrTable(ERR_MSG)
            Exit Function
        Case SQL_SUCCESS
            agShiireCd = CCur(xTemp(0, 0))
            agstrShiiresakiName = CStr(xTemp(1, 0))
            agstrKigyoName = CStr(xTemp(2, 0))
' add-sta 2014/06/10 自動承認区分等の取得追加
            agJidoShoninKbn = CCur(xTemp(3, 0))
            agJidoKirikaeKbn = CCur(xTemp(4, 0))
            agGyosyaIninFlg = CCur(xTemp(5, 0))
' add-end 2014/06/10 自動承認区分等の取得追加
        End Select
    End If
    'Rev 14.3.7 end

    FtpChkHF = True
End Function

Private Sub FileSelProc()
'************************************************************************
'*  関数名　　: FileSelProc
'*  版数　　　: 001
'*  機能概要　: ファイル単位に処理を行う
'*  引数　　　: なし
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/09/17 Ver 001 版数を001とする  by 山村
'*            : 2008/11/20 Rev8.11.20 FDB連携機能対応 by 安倍
'*            : 2010/10/04 Rev10.10.4 在庫管理情報を追加　by 神田
'*            : 2014/06/10 Rev 14.6.10 自動承認処理追加対応　by 内田
'*            : Rev 15.4.7  初期化処理追加 by tamura
'*            : Rev 15.4.16 xLineBuffer_M04、xLineBuffer_M05がクリアされない不具合修正 by 江崎
'*            : Rev 15.10.5 M01～M03のﾁｪｯｸでｴﾗｰ発生時は次のM01の食材を読見込むように修正 by 西野
'*            : Rev 20.4.27  No.126 FTP連携時の仕入先食材コード上書き対応（s-1046） by 川村
'************************************************************************
    Dim intNO       As Integer                  'ファイルNo
    Dim TextLine    As String
    Dim errFlg      As Byte
    Dim xTempError  As Integer
    Dim xLineBuffer As String
' add-sta 2014/06/10
    Dim xLineBuffer_M04 As String
    Dim xLineBuffer_M05 As String

    xLineBuffer_M04 = ""
    xLineBuffer_M05 = ""

    agTuikaHaisoPtnCnt = 0
    agTuikaHaisoPtnCd = ""
' add-end 2014/06/10
    Dim xKihonErrFlg As Byte 'M01～M03がｴﾗｰだった場合のﾌﾗｸﾞ

    On Error GoTo Err_Proc

    errFlg = 0
    intNO = FreeFile                            'ファイルNoの取得
    Call ClrTbl

    Open agSiireData(1, agIdx) & agFileNm For Input As #intNO            'オープン処理
    agInCnt = 0
    'Rev 14.3.7 edit
    'Do While (Not EOF(intNO)) And (errFlg = 0)
    Do While (Not EOF(intNO))
        Line Input #intNO, TextLine
        agInCnt = agInCnt + 1                   '入力件数カウントアップ
        If agInCnt = 1 Then
            If afLenb(TextLine) = FTPHFLEN Then
                FtpData.fsData = TextLine
                LSet FtpDataHF = FtpData
                If FtpChkHF = False Then
                    errFlg = 1
                End If
            Else
                Call afSetFTPErrForArray(0, 91, "ヘッダーで")
                Call afApendErrTable(ERR_MSG)
                errFlg = 1
            End If
        End If
    Loop

    If afLenb(TextLine) = FTPEFLEN Then
        FtpData.fsData = TextLine
        LSet FtpDataEF = FtpData
        If FtpChkEF = False Then
            errFlg = 1
        End If
    Else
        Call afSetFTPErrForArray(0, 91, "フッターで")
        Call afApendErrTable(ERR_MSG)
        errFlg = 1
    End If
    
    If errFlg <> 1 Then
        agInCnt = -1
    Else
        agInCnt = agInCnt - 2
    End If
    Close #intNO
    If agErrSeq > 0 Then Exit Sub

    xTempError = agErrSeq
    Open agSiireData(1, agIdx) & agFileNm For Input As #intNO            'オープン処理

'' add-sta 2008/11/20
    ' 念のため読込行文字列保存バッファをクリアしておく
    xLineBuffer = ""
'' add-end 2008/11/20
    Do While (Not EOF(intNO)) And (errFlg = 0)
        Call ClrTbl
        xKihonErrFlg = 0

        If Not (agInCnt = -1 Or FtpDataEF.RecoredCnt <= agInCnt) Then
'' chg-sta 2008/11/20
            If xLineBuffer = "" Then
                Line Input #intNO, TextLine
                'ＦＴＰファイル０１読み込み
                agInCnt = agInCnt + 1                   '入力件数カウントアップ
            Else
                '既に読み込んでいる文字列を利用
                TextLine = xLineBuffer
                xLineBuffer = ""
            End If
'' chg-end 2008/11/20
            If afLenb(TextLine) = FTP01LEN Then
                FtpData.fsData = TextLine
                LSet FtpData01 = FtpData
                
                'ＦＴＰファイル０２読み込み
                ' - 仕入先食材コードを更新するかどうかを判断するために先に読み込む。
                Line Input #intNO, TextLine
                Call asTxt_FTP02(TextLine)
                
                If FtpChk01 = False Then
                    errFlg = 1
                    xKihonErrFlg = 1
                End If
            Else
                Call afSetFTPErrForArray(0, 91, agInCnt & "行目で")
                Call afApendErrTable(ERR_MSG)
                errFlg = 1
                
                'ＦＴＰファイル０２読み込み
                ' - 正常処理と辻褄を合わせるため先に読み込む。
                Line Input #intNO, TextLine
                Call asTxt_FTP02(TextLine)
                
            End If
            If errFlg = 0 Then
                '（ＦＴＰファイル０２読み込み）
                'Line Input #intNO, TextLine        '※読み込み済み
                agInCnt = agInCnt + 1               '入力件数カウントアップ
                FtpData.fsData = TextLine
                'Call asTxt_FTP02(TextLine)         '※実行済み

                If FtpChk02 = False Then
                    errFlg = 1
                    xKihonErrFlg = 1
                End If
            End If

            If errFlg = 0 Then
                '   ＦＴＰファイル０３読み込み
                Line Input #intNO, TextLine
                agInCnt = agInCnt + 1               '入力件数カウントアップ

                FtpData.fsData = TextLine
                Call asTxt_FTP03(TextLine)

                If FtpChk03 = False Then
                    errFlg = 1
                    xKihonErrFlg = 1
                End If
            End If

' add-sta 2014/06/10
            '次レコードを読み込み
            Line Input #intNO, TextLine
            agInCnt = agInCnt + 1               '入力件数カウントアップ
            
            If Left(TextLine, 3) = "M04" Then
                'FDB連携ﾃﾞｰﾀのときバッファに退避
                xLineBuffer_M04 = TextLine
                
                '次レコードを読み込み
                Line Input #intNO, TextLine
                agInCnt = agInCnt + 1               '入力件数カウントアップ
            End If
            
            If Left(TextLine, 3) = "M05" Then
                '在庫管理情報ﾃﾞｰﾀのときバッファに退避
                xLineBuffer_M05 = TextLine
            
                '次レコードを読み込み
                Line Input #intNO, TextLine
                agInCnt = agInCnt + 1               '入力件数カウントアップ
            End If

            If errFlg = 0 And Left(TextLine, 3) = "M06" Then
                '   ＦＴＰファイル０６
                FtpData.fsData = TextLine
                Call asTxt_FTP06(TextLine)

                If FtpChk06 = False Then
                    errFlg = 1
                End If
            
                '次レコードを読み込み
                Line Input #intNO, TextLine
                agInCnt = agInCnt + 1               '入力件数カウントアップ
            End If

            If errFlg = 0 And Left(TextLine, 3) = "M07" Then
                '   ＦＴＰファイル０７
                FtpData.fsData = TextLine
                Call asTxt_FTP07(TextLine)

                If FtpChk07 = False Then
                    errFlg = 1
                End If
            
                '次レコードを読み込み
                Line Input #intNO, TextLine
                agInCnt = agInCnt + 1               '入力件数カウントアップ
            End If

            If errFlg = 0 And Left(TextLine, 3) = "M08" Then
                '   ＦＴＰファイル０８読み込み
                FtpData.fsData = TextLine
                Call asTxt_FTP08(TextLine)

                If FtpChk08 = False Then
                    errFlg = 1
                End If
            
                '次レコードを読み込み
                Line Input #intNO, TextLine
                agInCnt = agInCnt + 1               '入力件数カウントアップ
            End If

            If errFlg = 0 And Left(TextLine, 3) = "M09" Then
                '   ＦＴＰファイル０９読み込み
                FtpData.fsData = TextLine
                Call asTxt_FTP09(TextLine)

                If FtpChk09 = False Then
                    errFlg = 1
                End If
            
                '次レコードを読み込み
                Line Input #intNO, TextLine
                agInCnt = agInCnt + 1               '入力件数カウントアップ
            End If

            If errFlg = 0 And Left(TextLine, 3) = "M10" Then
                '   ＦＴＰファイル１０読み込み
                FtpData.fsData = TextLine
                Call asTxt_FTP10(TextLine)

                If FtpChk10 = False Then
                    errFlg = 1
                End If
            
                '次レコードを読み込み
                Line Input #intNO, TextLine
                agInCnt = agInCnt + 1               '入力件数カウントアップ
            End If

            xLineBuffer = TextLine  'M01ﾃﾞｰﾀの可能性があるので保持
' add-end 2014/06/10

            If xTempError = agErrSeq Then
                'エラーが発生していなければ食材データ更新処理実施
'' chg-sta 2008/11/20
                If dataUpdProc Then
' del-sta 2014/06/10
'                    ' 業者食材マスタの更新に成功したので、FTPファイル04読込
'                    Line Input #intNO, TextLine
'                    ' 入力件数インクリメント
'                    agInCnt = agInCnt + 1
' del-end 2014/06/10
''' chg-sta 2010/10/04
'''                    ' データ区分をチェック
'''                    If Left(TextLine, 3) = "M04" Then
'''                        ' FDB連携データであるので処理を実施
'''                        FtpData.fsData = TextLine
'''                        Call asTxt_FTP04(TextLine)
'''
'''                        If FtpChk04 Then
'''                            ' エラーが発生していなければFDB商品関連情報登録処理実施
'''                            Call afUpdFDBData
'''                        End If
'''                    Else
'''                        'FDB連携データで無いので読込行文字列保持バッファに格納
'''                        xLineBuffer = TextLine
'''                    End If

' edit-sta 2014/06/10 M04とM05の存在チェックをバッファから判定する
'                    ' データ区分をチェック
'                    If Left(TextLine, 3) = "M04" Or Left(TextLine, 3) = "M05" Then
'
'                        '****FDB連携ﾃﾞｰﾀのとき****
'                        If Left(TextLine, 3) = "M04" Then
'                            FtpData.fsData = TextLine
'                            Call asTxt_FTP04(TextLine)
'                            If FtpChk04 Then
'                                ' エラーが発生していなければFDB商品関連情報登録処理実施
'                                If xTempError = agErrSeq Then
'                                    Call afUpdFDBData
'                                End If
'                            End If
'
'                            '処理が終わったので次のﾚｺｰﾄﾞを読込
'                            Line Input #intNO, TextLine
'                            agInCnt = agInCnt + 1   '入力件数インクリメント
'                            xLineBuffer = TextLine  'M01ﾃﾞｰﾀの可能性があるので保持
'                            xTempError = agErrSeq   'FDB連携ﾃﾞｰﾀのｴﾗｰ件数ﾘｾｯﾄ
'                        End If
'
'                        '****在庫管理情報ﾃﾞｰﾀのとき****
'                        If Left(TextLine, 3) = "M05" Then
'                            FtpData.fsData = TextLine
'                            Call asTxt_FTP05(TextLine)
'                            If FtpChk05 Then
'                                'エラーが発生していなければ在庫管理情報登録処理実施
'                                If xTempError = agErrSeq Then
'                                    Call afUpdZaikoData
'                                End If
'                            End If
'
'                            '処理が終わったので次のﾚｺｰﾄﾞを読込
'                            Line Input #intNO, TextLine
'                            agInCnt = agInCnt + 1   '入力件数インクリメント
'                            xLineBuffer = TextLine  'M01ﾃﾞｰﾀなので保持
'                        End If
'
'                    Else
'                        'FDB連携ﾃﾞｰﾀでも在庫管理情報ﾃﾞｰﾀでもないので読込行文字列保持バッファに格納
'                        xLineBuffer = TextLine
'                    End If

                    'M04 or M05のデータが存在するかチェック
                    If Trim(xLineBuffer_M04) <> "" Or Trim(xLineBuffer_M05) <> "" Then
                        '****FDB連携ﾃﾞｰﾀのとき****
                        If Trim(xLineBuffer_M04) <> "" Then
                            FtpData.fsData = xLineBuffer_M04
                            Call asTxt_FTP04(xLineBuffer_M04)
                            If FtpChk04 Then
                                ' エラーが発生していなければFDB商品関連情報登録処理実施
                                If xTempError = agErrSeq Then
                                    Call afUpdFDBData
                                End If
                            End If
                        End If
    
                        '****在庫管理情報ﾃﾞｰﾀのとき****
                        If Trim(xLineBuffer_M05) <> "" Then
                            FtpData.fsData = xLineBuffer_M05
                            Call asTxt_FTP05(xLineBuffer_M05)
                            If FtpChk05 Then
                                'エラーが発生していなければ在庫管理情報登録処理実施
                                If xTempError = agErrSeq Then
                                    Call afUpdZaikoData
                                End If
                            End If
                        End If
                    End If
' edit-end 2014/06/10

''' chg-end 2010/10/04
                End If
''              Call dataUpdProc
'' chg-end 2008/11/20
            Else
' del-sta 2014/06/10
'                'M04 or M05かチェック
'                Line Input #intNO, TextLine
'                ' 入力件数インクリメント
'                agInCnt = agInCnt + 1
' del-end 2014/06/10

''' chg-sta 2010/10/04
'''                ' データ区分をチェック
'''                If Left(TextLine, 3) = "M04" Then
'''                    ' FDB連携データであるので処理を実施
'''                    FtpData.fsData = TextLine
'''                    Call asTxt_FTP04(TextLine)
'''                    Call FtpChk04 '食材でエラーが発生しているのでｴﾗｰﾁｪｯｸのみ

' edit-sta 2014/06/10
'                ' データ区分をチェック
'                If Left(TextLine, 3) = "M04" Or Left(TextLine, 3) = "M05" Then
'
'                    '****FDB連携ﾃﾞｰﾀのとき****
'                    If Left(TextLine, 3) = "M04" Then
'                        FtpData.fsData = TextLine
'                        Call asTxt_FTP04(TextLine)
'                        Call FtpChk04 '食材でエラーが発生しているのでｴﾗｰﾁｪｯｸのみ
'
'                        '処理が終わったので次のﾚｺｰﾄﾞを読込
'                        Line Input #intNO, TextLine
'                        agInCnt = agInCnt + 1 '入力件数インクリメント
'                        xLineBuffer = TextLine 'M01ﾃﾞｰﾀの可能性があるので保持
'                    End If
'
'                    '****在庫管理情報ﾃﾞｰﾀのとき****
'                    If Left(TextLine, 3) = "M05" Then
'                        FtpData.fsData = TextLine
'                        Call asTxt_FTP05(TextLine)
'                        Call FtpChk05 '食材でエラーが発生しているのでｴﾗｰﾁｪｯｸのみ
'
'                        '処理が終わったので次のﾚｺｰﾄﾞを読込
'                        Line Input #intNO, TextLine
'                        agInCnt = agInCnt + 1 '入力件数インクリメント
'                        xLineBuffer = TextLine 'M01ﾃﾞｰﾀなので保持
'                    End If
'''' chg-end 2010/10/04
'
'                Else
'                    'FDB連携ﾃﾞｰﾀでも在庫管理情報ﾃﾞｰﾀでも無いので読込行文字列保持バッファに格納
'                    xLineBuffer = TextLine
'                End If
                'M04 or M05のデータが存在するかチェック
                If Trim(xLineBuffer_M04) <> "" Or Trim(xLineBuffer_M05) <> "" Then
                    '****FDB連携ﾃﾞｰﾀのとき****
                    If Trim(xLineBuffer_M04) <> "" Then
                        FtpData.fsData = xLineBuffer_M04
                        Call asTxt_FTP04(xLineBuffer_M04)
                        Call FtpChk04 '食材でエラーが発生しているのでｴﾗｰﾁｪｯｸのみ
                    End If

                    '****在庫管理情報ﾃﾞｰﾀのとき****
                    If Trim(xLineBuffer_M05) <> "" Then
                        FtpData.fsData = xLineBuffer_M05
                        Call asTxt_FTP05(xLineBuffer_M05)
                        Call FtpChk05 '食材でエラーが発生しているのでｴﾗｰﾁｪｯｸのみ
                    End If
                End If
' edit-end 2014/06/10
            End If
            xTempError = agErrSeq

            '領域クリア
            xLineBuffer_M04 = ""
            xLineBuffer_M05 = ""
            
            'M01～M03でｴﾗｰが発生した場合、ﾌｧｲﾙをCLOSEせずに次のM01を取り込む
            If xKihonErrFlg = 1 Then
                errFlg = 0
                Do While Left(TextLine, 3) <> "M01" Or Left(TextLine, 3) = "E00"
                    'ﾌｯﾀｰであれば処理を抜ける
                    If Left(TextLine, 3) = "E00" Then
                        Exit Do
                    End If
                    Line Input #intNO, TextLine
                    agInCnt = agInCnt + 1
                Loop
                xLineBuffer = TextLine
            End If
        Else
            Line Input #intNO, TextLine
            If agInCnt = -1 Then
                agInCnt = 0
            End If
        End If
    Loop

    Close #intNO
    Exit Sub

Err_Proc:
    Call afSetFTPErrForArray(1, 91, agInCnt & "行目で")
    Call afApendErrTable(ERR_MSG)
    Close #intNO
    Call csPutLog("FileSelProc", Err.Description, "Err_gmp330")
    On Error GoTo 0

End Sub

Private Function FtpChk01()
'*****************************************************
'*  関数名　　:FtpChk01
'*  引数　　　:なし
'*  戻り値　　:なし
'*  機能概要　:ＦＴＰデータ０１のチェック
'*  備考　　　:
'*  更新履歴  : 2010/10/04 Rev 10.10.4 数値ﾁｪｯｸを変更 by 神田
'*  更新履歴  : 2011/01/19 Rev 11.1.19 企業食材CD・取扱開始日/取扱終了日・他ﾁｪｯｸ内容変更 by 西野
'*  更新履歴  : Rev 14.3.7 業者コードチェック方法変更、単価0円OK対応 by 土井
'*  更新履歴  : 2014/06/10 Rev 14.6.10 自動承認処理追加対応　by 内田
'*  更新履歴  : Rev 14.9.26 「商品情報管理更新権限区分」項目取得条件変更　by 末永
'*  更新履歴  : Rev 14.11.26 by tamura 食材ﾙｰﾙ取得時業者CDをヘッダー⇒明細の業者CDを使用する様修正
'*          　: Rev 19.1.7　No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 川村
'*            : Rev 20.4.27  No.126 FTP連携時の仕入先食材コード上書き対応（s-1046） by 川村
'*****************************************************
    Dim wDate   As String
    Dim pTBLName As String
    Dim pItemName As String
    Dim pWhereCnd As String
    Dim xValue As Variant
' add-sta 2014/06/10
    Dim wkSyokuzaiCD As String
    Dim wkSyokuzaiCDFrom As String
    Dim wkSyokuzaiCDTo As String
    Dim xKeta
    Dim xTemp() As String
    Dim xTemp2() As String
    Dim xTemp3() As String
    Dim xCodeChkFlg As Boolean
    
    xCodeChkFlg = True
' add-end 2014/06/10

    Call csPutLog("FtpChk01", "M01ﾁｪｯｸ 【" & FtpData01.GyousyaSCd & "】", "gmp330", CInt(agLogFlg))

    FtpChk01 = False
    
    '   レコード区分
    If FtpData01.Kubun <> "M" Then
        Call afSetFTPErrForArray(0, 91, agInCnt & "行目で")
        Call afApendErrTable(ERR_MSG)
        Exit Function
    End If

    '   データ種別
    If FtpData01.Syubetu <> "01" Then
        Call afSetFTPErrForArray(0, 91, agInCnt & "行目で")
        Call afApendErrTable(ERR_MSG)
        Exit Function
    End If

    '   業者CD
    If IsNumeric(FtpData01.GyousyaCd) = False Then
        Call afSetFTPErrForArray(1, 1, "仕入先コード")
        If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
            Exit Function
        End If
        xCodeChkFlg = False
    Else
        'Rev 14.3.7 edit
        'If CCur(FtpData01.GyousyaCd) <> CCur(agSiireData(0, agIdx)) Then
        If CCur(FtpData01.GyousyaCd) <> CCur(agShiireCd) Then
            Call afSetFTPErrForArray(1, 13, "")
            If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                Exit Function
            End If
            xCodeChkFlg = False
        End If
    End If

' add-sta 2014/06/10 データ取得に企業CDが必要なためチェック順序変更
'   企業CD
    If Trim(FtpData01.KigyouCd) = "" Then
        '入力されていない場合はｴﾗｰ
        Call afSetFTPErrForArray(1, 3, "企業コード")
        If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
            Exit Function
        End If
        xCodeChkFlg = False
    ElseIf afIsNumeric(FtpData01.KigyouCd) = False Then
        Call afSetFTPErrForArray(1, 1, "企業コード")
        If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
            Exit Function
        End If
        xCodeChkFlg = False
    Else
        'M_企業存在チェック
        pTBLName = "M_企業選択"
        pItemName = "企業CD"
        pWhereCnd = "企業CD = " & FtpData01.KigyouCd & " AND 仕入先CD=" & FtpData01.GyousyaCd
        If cDaoGetData(pTBLName, pItemName, pWhereCnd) = False Then
            Call afSetFTPErrForArray(1, 12, "")
            If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                Exit Function
            End If
            xCodeChkFlg = False
        End If
    
        pTBLName = "M_企業仕入先"
        pItemName = "相場品使用区分"
        pWhereCnd = "企業CD = " & FtpData01.KigyouCd & " AND 仕入先CD = " & FtpData01.GyousyaCd
        If cDaoGetData(pTBLName, pItemName, pWhereCnd, agSoubaKyokaKbn) = False Then
            agSoubaKyokaKbn = 1
        End If
    End If
    
    '企業CDもしくは仕入先CDが数値以外もしくは未入力なら次のデータへ
    If Not (afIsNumeric(FtpData01.KigyouCd) And afIsNumeric(FtpData01.GyousyaCd)) Then
        Exit Function
    End If
    
    '処理区分=0の場合、ﾌｧｲﾙ01情報から処理対象仕入先ｺｰﾄﾞを取得する
    If agSyoriKbn = 0 Then
        dbSQL = ""
        dbSQL = dbSQL & "SELECT 仕入先CD, 仕入先略称, 企業略称, 食材自動承認区分, 食材自動切換区分, 業者委任ﾌﾗｸﾞ,食材承認ルート使用有無区分"
        dbSQL = dbSQL & "  FROM M_企業仕入先"
        dbSQL = dbSQL & " INNER JOIN M_企業"
        dbSQL = dbSQL & "    ON M_企業仕入先.企業CD = M_企業.企業CD"
        dbSQL = dbSQL & " WHERE M_企業仕入先.企業CD = " & CLng(FtpData01.KigyouCd)
        dbSQL = dbSQL & "   AND M_企業仕入先.仕入先CD = " & CLng(FtpData01.GyousyaCd)
        Select Case cDaoSel2Mem(dbSQL, xTemp())
        Case SQL_NG
            Call csPutLog("FtpChk01", dbErrDescription & "【" & dbSQL & "】", "Err_gmp330")
            Exit Function
        Case SQL_DATA_NONE
            Call afSetFTPErrForArray(0, 12, CStr(FtpData01.GyousyaCd))
            Call afApendErrTable(ERR_MSG)
            Exit Function
        Case SQL_SUCCESS
            agShiireCd = CCur(xTemp(0, 0))
            agstrShiiresakiName = CStr(xTemp(1, 0))
            agstrKigyoName = CStr(xTemp(2, 0))
            agJidoShoninKbn = CCur(xTemp(3, 0))
            agJidoKirikaeKbn = CCur(xTemp(4, 0))
            agGyosyaIninFlg = CCur(xTemp(5, 0))
            agShokuzaiShoninRouteUseKubun = CCur(xTemp(6, 0))
        End Select
    End If
    
    '登録ルールマスタ情報を取得する(個別設定がなければ基本設定を参照)
    dbSQL = ""
    dbSQL = dbSQL & "SELECT TOP 1 *"
    dbSQL = dbSQL & "  FROM M_食材登録ﾙｰﾙ"
    If agSyoriKbn = 1 Then
        dbSQL = dbSQL & " WHERE 企業CD = " & agKigyoCd
    Else
        dbSQL = dbSQL & " WHERE 企業CD = " & CLng(FtpData01.KigyouCd)
    End If
    dbSQL = dbSQL & "   AND 仕入先CD IN (0, " & CLng(FtpData01.GyousyaCd) & ")"
    dbSQL = dbSQL & " ORDER BY 仕入先CD DESC"
    
    Select Case cDaoSel2Mem(dbSQL, xTemp2())
    Case SQL_NG
        Call csPutLog("FtpChk01", dbErrDescription & "【" & dbSQL & "】", "Err_gmp330")
        Exit Function
    Case SQL_DATA_NONE
        'データが存在しない場合は初期値を設定
        agRuleData.KetasuKbn = 1
        agRuleData.Ketasu = 0
        agRuleData.InitialKbn = 1
        agRuleData.Initial = ""
        agRuleData.CodeHaniKbn = 1
        agRuleData.CodeFrom = ""
        agRuleData.CodeTo = ""
        agRuleData.JidoHubanKbn = 1
        agRuleData.TourokuKengenKbn = 3
        agRuleData.KoshinKengenKbn = 3
        agRuleData.KSyokuzaiCdSeigyo = 3
        agRuleData.KSyokuzaiNmSeigyo = 3
        agRuleData.KSyokuzaiKanaSeigyo = 3
        agRuleData.KikakuSeigyo = 3
        agRuleData.DaibunruiSeigyo = 3
        agRuleData.ChubunruiSeigyo = 3
        agRuleData.KikakuIninKbn = 1
        agRuleData.GSyokuzaiCdSyonin = 1
        agRuleData.GSyokuzaiNmSyonin = 1
        agRuleData.GsyokuzaikanaSyonin = 1
        agRuleData.KikakuSyonin = 2
        agRuleData.kikakuKanaSyonin = 1
        agRuleData.HaisoPtnSyonin = 1
        agRuleData.SobahinSyonin = 1
        
    Case SQL_SUCCESS
        '食材登録ﾙｰﾙデータ設定
        agRuleData.KetasuKbn = CCur(xTemp2(2, 0))
        agRuleData.Ketasu = CCur(xTemp2(3, 0))
        agRuleData.InitialKbn = CCur(xTemp2(4, 0))
        agRuleData.Initial = CStr(xTemp2(5, 0))
        agRuleData.CodeHaniKbn = CCur(xTemp2(6, 0))
        agRuleData.CodeFrom = CStr(xTemp2(7, 0))
        agRuleData.CodeTo = CStr(xTemp2(8, 0))
        agRuleData.JidoHubanKbn = CCur(xTemp2(9, 0))
        agRuleData.TourokuKengenKbn = CCur(xTemp2(11, 0))
        agRuleData.KoshinKengenKbn = CCur(xTemp2(12, 0))
        agRuleData.KSyokuzaiCdSeigyo = CCur(xTemp2(13, 0))
        agRuleData.KSyokuzaiNmSeigyo = CCur(xTemp2(14, 0))
        agRuleData.KSyokuzaiKanaSeigyo = CCur(xTemp2(15, 0))
        agRuleData.KikakuSeigyo = CCur(xTemp2(16, 0))
        agRuleData.DaibunruiSeigyo = CCur(xTemp2(17, 0))
        agRuleData.ChubunruiSeigyo = CCur(xTemp2(20, 0))
        agRuleData.KikakuIninKbn = CCur(xTemp2(23, 0))
        agRuleData.GSyokuzaiCdSyonin = CCur(xTemp2(24, 0))
        agRuleData.GSyokuzaiNmSyonin = CCur(xTemp2(25, 0))
        agRuleData.GsyokuzaikanaSyonin = CCur(xTemp2(26, 0))
        agRuleData.KikakuSyonin = CCur(xTemp2(27, 0))
        agRuleData.kikakuKanaSyonin = CCur(xTemp2(28, 0))
        agRuleData.HaisoPtnSyonin = CCur(xTemp2(29, 0))
        agRuleData.SobahinSyonin = CCur(xTemp2(30, 0))
    End Select

    '「商品情報管理更新権限区分」項目取得
    dbSQL = ""
    dbSQL = dbSQL & "SELECT TOP 1 M_食材登録ﾙｰﾙ.商品情報管理更新権限区分"
    dbSQL = dbSQL & "  FROM M_食材登録ﾙｰﾙ"
    If agSyoriKbn = 1 Then
        dbSQL = dbSQL & " WHERE 企業CD = " & agKigyoCd
    Else
        dbSQL = dbSQL & " WHERE 企業CD = " & CLng(FtpData01.KigyouCd)
    End If
    dbSQL = dbSQL & "   AND 仕入先CD = 0"
    
    Select Case cDaoSel2Mem(dbSQL, xTemp3())
    Case SQL_NG
        Call csPutLog("FtpChk01", dbErrDescription & "【" & dbSQL & "】", "Err_gmp330")
        Exit Function
    Case SQL_DATA_NONE
        agRuleData.ShohinInfoKengenKbn = 3
    Case SQL_SUCCESS
        agRuleData.ShohinInfoKengenKbn = CCur(xTemp3(0, 0))
    End Select
' add-end 2014/06/10

' add-sta 2014/06/10
    If agRuleData.KetasuKbn = 2 Then
        '桁数設定がある場合
        agMaxKetasu = agRuleData.Ketasu
    Else
        '桁数設定がない場合
        agMaxKetasu = 13
    End If
' add-end 2014/06/10
        
'   業者食材CD
    If Trim(FtpData01.GyousyaSCd) = "" Then
        '入力されていない場合はｴﾗｰ
        Call afSetFTPErrForArray(1, 3, "仕入先食材コード")
        If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
            Exit Function
        End If
        xCodeChkFlg = False
    End If
    If StringChk(FtpData01.GyousyaSCd) = False Then
        Call afSetFTPErrForArray(1, 1, "仕入先食材コード")
        If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
            Exit Function
        End If
' edit-sta 2014/06/10
        xCodeChkFlg = False
'    End If
    Else
' edit-sta 2014/06/10
        '空白チェック
        If InStr(Trim(FtpData01.GyousyaSCd), " ") > 0 Then
            '半角空白が含まれる場合はｴﾗｰ
            Call afSetFTPErrForArray(1, 4, "仕入先食材コード")
            If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                Exit Function
            End If
        End If
' add-sta 2014/06/10
        '自動付番区分が「頭文字＋業者食材コードで自動付番する」の場合チェックを行う
        If agRuleData.JidoHubanKbn = 3 Then
            '桁数チェック
            If Len(agRuleData.Initial & Trim(FtpData01.GyousyaSCd)) > agMaxKetasu Then
                agCodeKetasu = agMaxKetasu - Len(agRuleData.Initial)
                Call afSetFTPErrForArray(1, 42, "仕入先食材コード")
                If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                    Exit Function
                End If
                xCodeChkFlg = False
            End If
            
            '使用コード範囲が設定されている場合、範囲チェックを行う
            If agRuleData.CodeHaniKbn = 2 Then
                '桁数をあわせるために０埋め
                wkSyokuzaiCD = "0000000000000" & Trim(FtpData01.GyousyaSCd)
                wkSyokuzaiCDFrom = "0000000000000" & agRuleData.CodeFrom
                wkSyokuzaiCDTo = "0000000000000" & agRuleData.CodeTo
                
                If Len(Trim(FtpData01.GyousyaSCd)) > Len(agRuleData.CodeFrom) Then
                    xKeta = Len(Trim(FtpData01.GyousyaSCd))
                Else
                    xKeta = Len(agRuleData.CodeFrom)
                End If
                
                wkSyokuzaiCD = Right(wkSyokuzaiCD, xKeta)
                wkSyokuzaiCDFrom = Right(wkSyokuzaiCDFrom, xKeta)
                wkSyokuzaiCDTo = Right(wkSyokuzaiCDTo, xKeta)
                
                If wkSyokuzaiCD < wkSyokuzaiCDFrom Or wkSyokuzaiCD > wkSyokuzaiCDTo Then
                    Call afSetFTPErrForArray(1, 37, "仕入先食材コード")
                    If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                        Exit Function
                    End If
                    xCodeChkFlg = False
                End If
            End If
        End If
    End If
' add-end 2014/06/10

' del-sta 2014/06/10 データ取得に企業CDが必要なためチェック順序変更
''   企業CD
'    If Trim(FtpData01.KigyouCd) = "" Then
'        '入力されていない場合はｴﾗｰ
'        Call afSetFTPErrForArray(1, 3, "企業コード")
'        If Not afApendErrTable("業者食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
'            Exit Function
'        End If
'    End If
'    If IsNumeric(FtpData01.KigyouCd) = False Then
'        Call afSetFTPErrForArray(1, 1, "企業コード")
'        If Not afApendErrTable("業者食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
'            Exit Function
'        End If
'    Else
'        'M_企業存在チェック
'        pTBLName = "M_企業選択"
'        pItemName = "企業CD"
'        pWhereCnd = "企業CD = " & FtpData01.KigyouCd & " AND 仕入先CD=" & FtpData01.GyousyaCd
'        If cDaoGetData(pTBLName, pItemName, pWhereCnd) = False Then
'            Call afSetFTPErrForArray(1, 12, "")
'            If Not afApendErrTable("業者食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
'                Exit Function
'            End If
'        End If
'
'        pTBLName = "M_企業仕入先"
'        pItemName = "相場品使用区分"
'        pWhereCnd = "企業CD = " & FtpData01.KigyouCd & " AND 仕入先CD = " & FtpData01.GyousyaCd
'        If cDaoGetData(pTBLName, pItemName, pWhereCnd, agSoubaKyokaKbn) = False Then
'            agSoubaKyokaKbn = 1
'        End If
'    End If
' del-end 2014/06/10

    '業者食材CDの更新可否をチェック
    ' ・仕入先食材コードの更新可否を取得
    ' ・変更前の仕入先食材コードを取得
    ' - M02の「仕入先食材コード更新区分」が 1 の場合実行（エラーの考慮はしない）
    agIsUpdateGSyokuzaiCode = False
    agUpdateTargetGSyokuzaiCode = Trim(FtpData01.GyousyaSCd)
    If Trim(FtpData02.GSyokuzaiCodeUpdateKubun) = "1" Then
            
        '①業者CD、企業CD、企業食材CDで変更対象の業者食材CDを取得
        dbSQL = ""
        dbSQL = dbSQL & "SELECT 業者食材CD"
        dbSQL = dbSQL & "  FROM M_業者企業食材"
        dbSQL = dbSQL & " WHERE 業者CD = " & FtpData01.GyousyaCd
        dbSQL = dbSQL & "   AND 企業CD = " & FtpData01.KigyouCd
        dbSQL = dbSQL & "   AND 企業食材CD = '" & FtpData01.KigyouSCd & "'"
        Select Case cDaoSel2Mem(dbSQL, xTemp())
        Case SQL_NG
            Call csPutLog("FtpChk01", dbErrDescription & "【" & dbSQL & "】", "Err_gmp330")
            Exit Function
        Case SQL_DATA_NONE
            'データ無しの場合チェックエラー
            Call afSetFTPErrForArray(0, 71, "0")
            If Not afApendErrTable("企業食材コード(" & FtpData01.KigyouSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                Exit Function
            End If
            xCodeChkFlg = False
        Case SQL_SUCCESS
            If cGetArrayCount(xTemp) > 1 Then
                '一意ではない場合チェックエラー
                Call afSetFTPErrForArray(0, 71, CStr(cGetArrayCount(xTemp)))
                If Not afApendErrTable("企業食材コード(" & FtpData01.KigyouSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                    Exit Function
                End If
                xCodeChkFlg = False
            Else
                '更新対象の仕入先食材コードを退避
                agUpdateTargetGSyokuzaiCode = xTemp(0, 0)
                    
                '②業者CD、企業CD、業者食材CDで業者食材CDを取得
                dbSQL = ""
                dbSQL = dbSQL & "SELECT 業者食材CD"
                dbSQL = dbSQL & "  FROM M_業者企業食材"
                dbSQL = dbSQL & " WHERE 業者CD = " & FtpData01.GyousyaCd
                dbSQL = dbSQL & "   AND 企業CD = " & FtpData01.KigyouCd
                dbSQL = dbSQL & "   AND 業者食材CD = '" & FtpData01.GyousyaSCd & "'"
                Select Case cDaoSel2Mem(dbSQL, xTemp())
                Case SQL_NG
                    Call csPutLog("FtpChk01", dbErrDescription & "【" & dbSQL & "】", "Err_gmp330")
                    Exit Function
                Case SQL_DATA_NONE
                
                    '仕入先食材コードの更新可（トランザクション内で使用）
                    agIsUpdateGSyokuzaiCode = True
                    
                Case SQL_SUCCESS
                    If agUpdateTargetGSyokuzaiCode <> xTemp(0, 0) Then
                        '①②が一致しない場合、既に使用されている仕入先食材コードであるためチェックエラー
                        Call afSetFTPErrForArray(0, 72, "")
                        If Not afApendErrTable("企業食材コード(" & FtpData01.KigyouSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                            Exit Function
                        End If
                    Else
                        '①②が一致する場合、チェックOK （更新処理はしない）
                        ' - 仕入先食材コードが変更されておらず、仕入先食材コード更新区分が 1 の場合ここに来る）
                        
                    End If
                End Select
            End If
        End Select
    End If

' add-sta 2014/06/10
    If xCodeChkFlg = True Then
        '業者CD、業者食材CD、企業CDのチェックがOKの場合
        
        '企業CD,業者CD,業者食材CDを元に登録済み食材情報を取得
        dbSQL = ""
        dbSQL = dbSQL & "SELECT 食材ID"
        dbSQL = dbSQL & "      ,削除予定日付"
        dbSQL = dbSQL & "      ,食材承認ﾙｰﾄCD"
        dbSQL = dbSQL & "      ,企業食材CD"
        dbSQL = dbSQL & "  FROM M_業者企業食材"
        dbSQL = dbSQL & " WHERE 業者CD = " & FtpData01.GyousyaCd
        dbSQL = dbSQL & "   AND 業者食材CD = '" & FtpData01.GyousyaSCd & "'"
        dbSQL = dbSQL & "   AND 企業CD = " & FtpData01.KigyouCd
        Select Case cDaoSel2Mem(dbSQL, xTemp())
        Case SQL_NG
            Call csPutLog("FtpChk01", dbErrDescription & "【" & dbSQL & "】", "Err_gmp330")
            Exit Function
        Case SQL_DATA_NONE
            'データが存在しない場合
            If agRuleData.TourokuKengenKbn = 1 Then
                '登録権限区分が "企業のみ" の場合エラー
                Call afSetFTPErrForArray(1, 43, "")
                If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                    Exit Function
                End If
            End If
            
            '既定値をセット
            agGyoshaKigyoShokuzaiData.ShokuzaiId = 0                '食材ID
            agGyoshaKigyoShokuzaiData.DeleteDate = "9999/99/99"     '削除予定日付
            agGyoshaKigyoShokuzaiData.ShokuzaiShoninRouteCode = 0   '食材承認ルートCD
            agGyoshaKigyoShokuzaiData.KigyoShokuzaiCode = ""        '企業食材CD
        
        Case SQL_SUCCESS
            'データが存在する場合
            If agRuleData.KoshinKengenKbn = 1 Then
                '更新権限区分が "企業のみ" の場合エラー
                Call afSetFTPErrForArray(1, 44, "")
                If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                    Exit Function
                End If
            End If
            
            '取得値をセット
            agGyoshaKigyoShokuzaiData.ShokuzaiId = CCur(xTemp(0, 0))                '食材ID
            agGyoshaKigyoShokuzaiData.DeleteDate = CStr(xTemp(1, 0))                '削除予定日付
            agGyoshaKigyoShokuzaiData.ShokuzaiShoninRouteCode = CCur(xTemp(2, 0))   '食材承認ルートCD
            agGyoshaKigyoShokuzaiData.KigyoShokuzaiCode = xTemp(3, 0)               '企業食材CD
            
        End Select
        
        '削除予定日付チェック
        If agGyoshaKigyoShokuzaiData.DeleteDate <> "9999/99/99" Then
            Call afSetFTPErrForArray(1, 55, agGyoshaKigyoShokuzaiData.DeleteDate)
            If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                Exit Function
            End If
        End If
    End If
' add-end 2014/06/10xCodeChkFlg = False
    
    'Rev 14.3.7 add
    '** M_発注ｺﾝﾄﾛｰﾙ存在ﾁｪｯｸ
    agMHacchuCtrlFlg = 0
    Call cDaoGetData("M_発注ｺﾝﾄﾛｰﾙ", "COUNT(*)", "企業CD = " & FtpData01.KigyouCd, agMHacchuCtrlFlg)
    

'   企業食材CD
' add-sta 2014/06/10
    If ((agJidoShoninKbn = 0 Or agJidoShoninKbn = 2) And agRuleData.KSyokuzaiCdSeigyo = 1) Or _
       ((agJidoShoninKbn = 1 Or agJidoShoninKbn = 3) And (agRuleData.JidoHubanKbn = 2 Or agRuleData.JidoHubanKbn = 3)) Then
        '[自動承認区分が0:承認なしor2:承認あり(更新食材のみ)]and[入力制御:不可]または
        '[自動承認区分が1:承認あり(新規食材のみ)or3:承認あり(新規・更新食材)]and[自動付番:使用コード範囲or頭文字+業者食材コード]
        '入力不可チェック
        If Trim(FtpData01.KigyouSCd) <> "" Then
            Call afSetFTPErrForArray(1, 34, "企業食材コード")
            If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                Exit Function
            End If
        Else
            If agJidoShoninKbn = 1 Or agJidoShoninKbn = 3 Then
                '自動承認あり
                Dim xTempKeta As Integer
                Dim xKSyokuzaiCdSufLen  As Integer  '企業食材CDから頭文字を除いた桁数
                Dim xKSyokuzaiCdPtn As String       '企業食材CD検索用ﾊﾟﾀｰﾝ
                Dim i As Integer
                Dim xWhere As String
                
                '企業食材CDから頭文字を除いた桁数を取得
                If agRuleData.KetasuKbn = 2 Then
                    '設定した桁数
                    xTempKeta = agRuleData.Ketasu
                Else
                    '最大桁数
                    xTempKeta = 13
                End If
                
                If agRuleData.InitialKbn = 2 Then
                    '上記桁数から頭文字の桁数を引く
                    xKSyokuzaiCdSufLen = xTempKeta - Len(agRuleData.Initial)
                Else
                    xKSyokuzaiCdSufLen = xTempKeta
                End If
                
                '企業食材CDのﾊﾟﾀｰﾝを設定
                xKSyokuzaiCdPtn = agRuleData.Initial
                For i = 0 To xKSyokuzaiCdSufLen - 1
                    xKSyokuzaiCdPtn = xKSyokuzaiCdPtn & "[0-9]"
                Next
                
                xValue = ""
                If agRuleData.JidoHubanKbn = 2 Then
                    '使用コード範囲で自動付番(コード範囲以上の企業食材CDが存在するかチェック)
                    
                    xWhere = "企業CD=" & FtpData01.KigyouCd
                    xWhere = xWhere & " AND 企業食材CD BETWEEN '" & Trim(agRuleData.Initial) & Trim(agRuleData.CodeFrom) & "' AND '" & Trim(agRuleData.Initial) & Trim(agRuleData.CodeTo) & "'"
                    xWhere = xWhere & " AND 企業食材CD LIKE '" & xKSyokuzaiCdPtn & "'"
                    
                    Call cDaoGetData("M_企業食材", "MAX(SUBSTRING(企業食材CD, " & Len(agRuleData.Initial) + 1 & ", " & xKSyokuzaiCdSufLen & "))", xWhere, xValue)
                        
                    If xValue >= agRuleData.CodeTo Then
                        Call afSetFTPErrForArray(1, 38, "企業食材コード")
                        If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                            Exit Function
                        End If
                    Else
                        '自動付番処理
                        If xValue < agRuleData.CodeFrom Then
                            '範囲内にない場合、範囲最小値を企業食材CDとする
                            FtpData01.KigyouSCd = agRuleData.Initial & agRuleData.CodeFrom
                        Else
                            FtpData01.KigyouSCd = agRuleData.Initial & Right("0000000000000" & (CLng(xValue) + 1), xKSyokuzaiCdSufLen)
                        End If
                
                    End If
                    
                Else
                    '頭文字+業者食材コードで自動付番
                    If (cDaoGetData("M_企業食材", "企業CD", "企業食材CD='" & agRuleData.Initial & Trim(FtpData01.GyousyaSCd) & "' AND 企業CD=" & FtpData01.KigyouCd & " AND 半製品区分 = 1 ", xValue)) Then
                        Call afSetFTPErrForArray(1, 39, "")
                        If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                            Exit Function
                        End If
                    Else
                        '自動付番処理
                        FtpData01.KigyouSCd = agRuleData.Initial & Trim(FtpData01.GyousyaSCd)
                    End If
                    
                End If
                
            End If
        End If
    Else
        If ((agJidoShoninKbn = 0 Or agJidoShoninKbn = 2) And agRuleData.KSyokuzaiCdSeigyo = 3) And Trim(FtpData01.KigyouSCd) = "" Then
            '入力制御が任意で企業食材が空白の場合はチェック不要
        Else
            '必須チェック
            If Trim(FtpData01.KigyouSCd) = "" Then
                '入力されていない場合はｴﾗｰ
                Call afSetFTPErrForArray(1, 3, "企業食材コード")
                If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                    Exit Function
                End If
            End If
' add-end 2014/06/10
            If StringChk(FtpData01.KigyouSCd) = False Then
                Call afSetFTPErrForArray(1, 1, "企業食材コード")
                If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                    Exit Function
                End If
            Else
' add-sta 2014/06/10
                '空白チェック
                If InStr(Trim(FtpData01.KigyouSCd), " ") > 0 Then
                    ''半角空白が含まれる場合はｴﾗｰ
                    Call afSetFTPErrForArray(1, 4, "企業食材コード")
                    If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                        Exit Function
                    End If
                End If
                '桁数チェック
                If Len(Trim(FtpData01.KigyouSCd)) > agMaxKetasu Then
                    Call afSetFTPErrForArray(1, 35, "企業食材コード")
                    If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                        Exit Function
                    End If
                Else
                    '頭文字チェック(頭文字設定がある場合のみ)
                    If agRuleData.InitialKbn = 2 Then
                        If Left(Trim(FtpData01.KigyouSCd), Len(agRuleData.Initial)) <> agRuleData.Initial Then
                            Call afSetFTPErrForArray(1, 36, "企業食材コード")
                            If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                                Exit Function
                            End If
                        End If
                    End If
                    '範囲チェック(範囲設定がある場合のみ)
                    If agRuleData.CodeHaniKbn = 2 Then
                        '桁数をあわせるために０埋め
                        wkSyokuzaiCD = "0000000000000" & Trim(FtpData01.KigyouSCd)
                        wkSyokuzaiCD = Right(wkSyokuzaiCD, Len(agRuleData.Initial & agRuleData.CodeFrom))
                        
                        If wkSyokuzaiCD < agRuleData.Initial & agRuleData.CodeFrom Or wkSyokuzaiCD > agRuleData.Initial & agRuleData.CodeTo Then
                            Call afSetFTPErrForArray(1, 37, "企業食材コード")
                            If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                                Exit Function
                            End If
                        End If
                    End If
' add-end 2014/06/10
                    If IsNumeric(FtpData01.GyousyaCd) And IsNumeric(FtpData01.KigyouCd) Then
                        'M_企業食材存在チェック
                        xValue = "" 'Nishino add
                        If (cDaoGetData("M_企業食材", "企業CD", "企業食材CD='" & Trim(FtpData01.KigyouSCd) & "' AND 企業CD=" & FtpData01.KigyouCd & " AND 半製品区分 = 1 ", xValue)) Then
                            Call afSetFTPErrForArray(1, 33, "")
                            If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                                Exit Function
                            End If
                        End If
                        '承認済チェック
                        xValue = "" 'Nishino add
                        If (cDaoGetData("M_業者企業食材", "企業反映日付", "業者食材CD='" & Trim(FtpData01.GyousyaSCd) & "' AND 企業CD=" & FtpData01.KigyouCd & " AND 業者CD=" & FtpData01.GyousyaCd, xValue)) Then
                            If Not (xValue = "" Or IsNull(xValue)) Then
                                '企業食材コード未入力チェック
                                If Trim(FtpData01.KigyouSCd) = "" Then
                                    Call afSetFTPErrForArray(1, 31, "")
                                    If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                                        Exit Function
                                    End If
                                Else
                                    '企業食材コード変更チェック
                                    xValue = "" 'Nishino add
                                    Call cDaoGetData("M_業者企業食材", "企業食材CD", "業者食材CD='" & Trim(FtpData01.GyousyaSCd) & "' AND 企業CD=" & FtpData01.KigyouCd & " AND 業者CD=" & FtpData01.GyousyaCd, xValue)
                                    If CStr(xValue) <> Trim(FtpData01.KigyouSCd) Then
                                        Call afSetFTPErrForArray(1, 14, "")
                                        If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                                            Exit Function
                                        End If
                                    End If
                                End If
                            End If
                        End If
                    End If
                End If
            End If
        End If
    End If
    If Trim(FtpData01.KigyouSCd) = "" Then
        '空白のままなら[M_業者企業食材].[企業食材CD]をセット
        FtpData01.KigyouSCd = agGyoshaKigyoShokuzaiData.KigyoShokuzaiCode
    End If
    
'   規格更新用フラグ取得
    agKikakuUpdFlg = 0 '初期化
' edit-sta 2014/06/10
    If agRuleData.KikakuIninKbn = 1 Then
        'M_食材登録ルールの企業規格委任区分が「1:委任しない」
        If (cDaoGetData("M_企業規格委任", "企業CD", "企業CD=" & FtpData01.KigyouCd & " AND 仕入先CD=" & FtpData01.GyousyaCd, agKikakuUpdFlg)) Then
            If agKikakuUpdFlg <> 0 Then agKikakuUpdFlg = 1
        Else
            agKikakuUpdFlg = 0
        End If
    Else
        'M_食材登録ルールの企業規格委任区分が「1:委任する」
        agKikakuUpdFlg = 1
    End If
' edit-end 2014/06/10
    
'   取扱開始日
    If IsNumeric(FtpData01.ToribiFrom) = False Then
        Call afSetFTPErrForArray(1, 1, "取扱開始日")
        If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
            Exit Function
        End If
    Else
        If CCur(FtpData01.ToribiFrom) <> 0 Then
            wDate = Left(FtpData01.ToribiFrom, 4) & "/" & Mid(FtpData01.ToribiFrom, 5, 2) & "/" & Right(FtpData01.ToribiFrom, 2)
            Dim wFromDate As String
            wFromDate = wDate
            If IsDate(wDate) = False Then
                Call afSetFTPErrForArray(1, 1, "取扱開始日")
                If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                    Exit Function
                End If
            End If
        End If
    End If

'   取扱終了日
    If IsNumeric(FtpData01.ToribiTo) = False Then
        Call afSetFTPErrForArray(1, 1, "取扱終了日")
        If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
            Exit Function
        End If
    Else
        If CCur(FtpData01.ToribiTo) <> 0 And CCur(FtpData01.ToribiTo) <> 99999999 Then
            wDate = Left(FtpData01.ToribiTo, 4) & "/" & Mid(FtpData01.ToribiTo, 5, 2) & "/" & Right(FtpData01.ToribiTo, 2)
            Dim wToDate As String
            wToDate = wDate
            If IsDate(wDate) = False Then
                Call afSetFTPErrForArray(1, 1, "取扱終了日")
                If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                    Exit Function
                End If
           End If
        Else
            If CCur(FtpData01.ToribiTo) = 0 Then
                FtpData01.ToribiTo = 99999999
            End If
        End If
    End If

'   取扱開始日/取扱終了日
    If FtpData01.ToribiTo <> "99999999" And IsDate(wFromDate) = True And IsDate(wToDate) = True Then
        If CDate(wFromDate) > CDate(wToDate) Then
            Call afSetFTPErrForArray(1, 32, "")
            If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                Exit Function
            End If
        End If
    End If

'   新単価開始日
    If IsNumeric(FtpData01.Tankabi) = False Then
        Call afSetFTPErrForArray(1, 1, "新単価開始日")
        If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
            Exit Function
        End If
    Else
        If CCur(FtpData01.Tankabi) <> 0 And CCur(FtpData01.Tankabi) <> 99999999 Then
            wDate = Left(FtpData01.Tankabi, 4) & "/" & Mid(FtpData01.Tankabi, 5, 2) & "/" & Right(FtpData01.Tankabi, 2)
            If IsDate(wDate) = False Then
                Call afSetFTPErrForArray(1, 1, "新単価開始日")
                If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                    Exit Function
                End If
            End If
        Else
            If CCur(FtpData01.Tankabi) = 0 Then
                FtpData01.Tankabi = 99999999
            End If
            If IsNumeric(FtpData01.HNewUrika) And IsNumeric(FtpData01.TNewUrika) Then
                If FtpData01.HNewUrika <> 0 Or FtpData01.TNewUrika <> 0 Then
                    Call afSetFTPErrForArray(1, 15, "")
                    If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                        Exit Function
                    End If
                End If
            End If
        End If
    End If

'   本部旧売価
    If IsNumeric(FtpData01.HOldUrika) = False Then
        Call afSetFTPErrForArray(1, 1, "本部単価")
        If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
            Exit Function
        End If
    Else
        If IsNumeric(FtpData01.SoubahinKbn) Then
            If IsNumeric(FtpData01.SyokutiKbn) Then
                If CInt(FtpData01.SyokutiKbn) = 1 Then
                    '諸口の場合(単価=0のみ）
                    If CCur(FtpData01.HOldUrika) <> 0 Then
                        Call afSetFTPErrForArray(1, 20, "（本部単価）")
                        If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                            Exit Function
                        End If
                    End If
                Else
                    'Rev 14.3.7 edit 発注ｺﾝﾄﾛｰﾙ無しの場合、0円単価は不可のまま
                    'If CInt(FtpData01.SoubahinKbn) <> 2 And CCur(FtpData01.HOldUrika) <= 0 Then
                    If CInt(FtpData01.SoubahinKbn) <> 2 And CCur(FtpData01.HOldUrika) <= 0 And agMHacchuCtrlFlg = 0 Then
                        '通常品、相場品(通常)の場合
' edit-sta 2014/06/10
                        'Call afSetFTPErrForArray(1, 18, "")
                        Call afSetFTPErrForArray(1, 18, "本部単価")
' edit-end 2014/06/10
                        If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                            Exit Function
                        End If
                    
                    'ElseIf CInt(FtpData01.SoubahinKbn) = 2 And CCur(FtpData01.HOldUrika) < 0 Then
                     ElseIf (CInt(FtpData01.SoubahinKbn) = 2 And CCur(FtpData01.HOldUrika) < 0) Or _
                            (CInt(FtpData01.SoubahinKbn) <> 2 And CCur(FtpData01.HOldUrika) < 0 And agMHacchuCtrlFlg > 0) Then
                        '相場品 もしくは、相場品以外で発注ｺﾝﾄﾛｰﾙﾃﾞｰﾀ有の場合、ﾏｲﾅｽ単価は不可（0円はOKとする）
                        Call afSetFTPErrForArray(1, 2, "本部単価")
                        If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                            Exit Function
                        End If

                    End If
                End If
            End If
        End If
    End If

    '   本部新売価
    If IsNumeric(FtpData01.HNewUrika) = False Then
        Call afSetFTPErrForArray(1, 1, "本部新単価")
        If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
            Exit Function
        End If
        
    Else
        If IsNumeric(FtpData01.SoubahinKbn) Then
            If IsNumeric(FtpData01.SyokutiKbn) Then
                If CInt(FtpData01.SyokutiKbn) = 1 Then
                    '諸口の場合(単価=0のみ）
                    If CCur(FtpData01.HNewUrika) <> 0 Then
                        Call afSetFTPErrForArray(1, 20, "（本部新単価）")
                        If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                            Exit Function
                        End If
                    End If
                Else
                    'Rev 14.3.7 edit 発注ｺﾝﾄﾛｰﾙ無しの場合、0円単価は不可
                    'If CInt(FtpData01.SoubahinKbn) <> 2 And CCur(FtpData01.HNewUrika) = 0 _
                    '    And CCur(FtpData01.Tankabi) <> 0 And CCur(FtpData01.Tankabi) <> 99999999 Then
                    If CInt(FtpData01.SoubahinKbn) <> 2 And CCur(FtpData01.HNewUrika) <= 0 _
                        And CCur(FtpData01.Tankabi) <> 0 And CCur(FtpData01.Tankabi) <> 99999999 And agMHacchuCtrlFlg = 0 Then
                        '通常品、相場品(通常)の場合
                        Call afSetFTPErrForArray(1, 16, "")
                        If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                            Exit Function
                        End If

                    'ElseIf CInt(FtpData01.SoubahinKbn) = 2 And CCur(FtpData01.HNewUrika) < 0 _
                    '    And CCur(FtpData01.Tankabi) <> 0 And CCur(FtpData01.Tankabi) <> 99999999 Then
                    ElseIf (CInt(FtpData01.SoubahinKbn) = 2 And CCur(FtpData01.HNewUrika) < 0 _
                        And CCur(FtpData01.Tankabi) <> 0 And CCur(FtpData01.Tankabi) <> 99999999) Or _
                        (CInt(FtpData01.SoubahinKbn) <> 2 And CCur(FtpData01.HNewUrika) < 0 _
                        And CCur(FtpData01.Tankabi) <> 0 And CCur(FtpData01.Tankabi) <> 99999999 And agMHacchuCtrlFlg > 0) Then
                        '相場品 もしくは、相場品以外で発注ｺﾝﾄﾛｰﾙﾃﾞｰﾀ有の場合、ﾏｲﾅｽ単価は不可（0円はOKとする）
                        Call afSetFTPErrForArray(1, 2, "本部新単価")
                        If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                            Exit Function
                        End If
                    End If
                End If
            End If
        End If
    End If

    '   店舗旧売価
    If IsNumeric(FtpData01.TOldUrika) = False Then
        Call afSetFTPErrForArray(1, 1, "店舗単価")
        If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
            Exit Function
        End If
    Else
        If IsNumeric(FtpData01.SyokutiKbn) Then
            If CInt(FtpData01.SyokutiKbn) = 1 Then
             '諸口の場合(単価=0のみ）
                 If CCur(FtpData01.TOldUrika) <> 0 Then
                    Call afSetFTPErrForArray(1, 20, "（店舗単価）")
                    If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                        Exit Function
                    End If

                 End If
            End If
        End If
    End If

    '   店舗新売価
    If IsNumeric(FtpData01.TNewUrika) = False Then
        Call afSetFTPErrForArray(1, 1, "店舗新単価")
        If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
            Exit Function
        End If

    Else
        If IsNumeric(FtpData01.SyokutiKbn) Then
            If CInt(FtpData01.SyokutiKbn) = 1 Then
                 '諸口の場合(単価=0のみ）
                 If CCur(FtpData01.TNewUrika) <> 0 Then
                    Call afSetFTPErrForArray(1, 20, "（店舗新単価）")
                    If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                        Exit Function
                    End If
                    
                 End If
            End If
        End If
    End If

    '   単価単位
''' chg-sta 2010/10/04
'''    If IsNumeric(FtpData01.TankaTani) = False Then
    If afIsNumeric(FtpData01.TankaTani) = False Then
''' chg-end 2010/10/04
        Call afSetFTPErrForArray(1, 1, "単価単位")
        If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
            Exit Function
        End If

    Else
       'M_単位存在チェック
        pTBLName = "M_単位"
        pItemName = "単位CD"
        pWhereCnd = "単位CD = " & FtpData01.TankaTani
        If cDaoGetData(pTBLName, pItemName, pWhereCnd) = False Then
            Call afSetFTPErrForArray(1, 22, "単価単位コード")
            If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                Exit Function
            End If

       End If
    End If

'   発注入数
    If IsNumeric(FtpData01.HacyuIri) = False Then
        Call afSetFTPErrForArray(1, 1, "発注入数")
        If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
            Exit Function
        End If
    Else
        If CCur(FtpData01.HacyuIri) <= 0 Then
            Call afSetFTPErrForArray(1, 2, "発注入数")
            If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                Exit Function
            End If
        End If
    End If

    '   発注単位
''' chg-sta 2010/10/04
'''    If IsNumeric(FtpData01.HacyuTan) = False Then
    If afIsNumeric(FtpData01.HacyuTan) = False Then
''' chg-end 2010/10/04
        Call afSetFTPErrForArray(1, 1, "発注単位")
        If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
            Exit Function
        End If
    Else
        'M_単位存在チェック
        pTBLName = "M_単位"
        pItemName = "単位CD"
        pWhereCnd = "単位CD = " & FtpData01.HacyuTan

        If cDaoGetData(pTBLName, pItemName, pWhereCnd) = False Then
            Call afSetFTPErrForArray(1, 22, "発注単位コード")
            If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                Exit Function
            End If
        End If
    End If

    '   消費税区分
    If IsNumeric(FtpData01.Szeikubun) = False Then
        Call afSetFTPErrForArray(1, 1, "消費税区分")
        If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
            Exit Function
        End If

    Else
        If (CInt(FtpData01.Szeikubun) <> 0) And _
            (CInt(FtpData01.Szeikubun) <> 1) And _
            (CInt(FtpData01.Szeikubun) <> 2) Then
            Call afSetFTPErrForArray(1, 2, "消費税区分")
            If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                Exit Function
            End If
            
        End If
    End If

    '   発注区分
    If IsNumeric(FtpData01.Hacyukubun) = False Then
        Call afSetFTPErrForArray(1, 1, "発注区分")
        If Not afApendErrTable("業者食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
            Exit Function
        End If
        
    Else
        If (CInt(FtpData01.Hacyukubun) <> 0) And _
            (CInt(FtpData01.Hacyukubun) <> 1) Then
            Call afSetFTPErrForArray(1, 2, "発注区分")
            If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                Exit Function
            End If
            
        End If
    End If

    '   物流区分
    If IsNumeric(FtpData01.Buturyukbn) = False Then
        Call afSetFTPErrForArray(1, 1, "物流区分")
        If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
            Exit Function
        End If
    Else
        If (CInt(FtpData01.Buturyukbn) <> 0) And _
            (CInt(FtpData01.Buturyukbn) <> 1) And _
            (CInt(FtpData01.Buturyukbn) <> 2) Then
            Call afSetFTPErrForArray(1, 2, "物流区分")
            If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                Exit Function
            End If
        End If
    End If

    '   諸口区分
    If IsNumeric(FtpData01.SyokutiKbn) = False Then
        Call afSetFTPErrForArray(1, 1, "諸口区分")
        If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
            Exit Function
        End If
    Else
        If IsNumeric(FtpData01.GyousyaCd) And IsNumeric(FtpData01.KigyouCd) Then
            pWhereCnd = "業者食材CD='" & Trim(FtpData01.GyousyaSCd) & "' AND 企業CD = " & FtpData01.KigyouCd & " AND 業者CD = " & FtpData01.GyousyaCd
            xValue = "" 'Nishino add
            Call cDaoGetData("M_業者企業食材", "諸口区分", pWhereCnd, xValue)
            '新規ﾃﾞｰﾀの場合も0,1ﾁｪｯｸが行われるようにﾁｪｯｸ内容変更 Nishino
            If xValue = "" Or IsNull(xValue) Then
            ElseIf CInt(xValue) <> CInt(FtpData01.SyokutiKbn) Then
                Call afSetFTPErrForArray(1, 21, "")
                If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                    Exit Function
                End If
            End If
            If (CInt(FtpData01.SyokutiKbn) <> 0) And _
                (CInt(FtpData01.SyokutiKbn) <> 1) Then
                Call afSetFTPErrForArray(1, 2, "諸口区分")
                If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                    Exit Function
                End If
            End If
        End If
    End If

    '   相場品区分
    If IsNumeric(FtpData01.SyokutiKbn) Then
        If CInt(FtpData01.SyokutiKbn) = 0 Then
            If IsNumeric(FtpData01.SoubahinKbn) = False Then
                Call afSetFTPErrForArray(1, 1, "相場品区分")
                If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                    Exit Function
                End If

            Else
''                If (CInt(FtpData01.SoubahinKbn) <> 0) And (CInt(FtpData01.SoubahinKbn) <> 1) And _
''                    (CInt(FtpData01.SoubahinKbn) <> 2) Then
                If (CInt(FtpData01.SoubahinKbn) <> 0) And (CInt(FtpData01.SoubahinKbn) <> 2) Then
                    Call afSetFTPErrForArray(1, 2, "相場品区分")
                    If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                        Exit Function
                    End If
                    
                Else
                    If CInt(agSoubaKyokaKbn) = 0 And CInt(FtpData01.SoubahinKbn) = 2 And CInt(FtpData01.SyokutiKbn) <> 1 Then
                        Call afSetFTPErrForArray(1, 23, "")
                        If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                            Exit Function
                        End If
                    End If
                End If
            End If
        Else
            '諸口の場合は相場品区分=2を設定
            FtpData01.SoubahinKbn = 2
        End If
    End If
    
    '　消費税率区分
    If Trim(FtpData01.TaxRateKubun) = "" Then
        '省略時、消費税率区分設定をマスタから取得
        dbSQL = ""
        dbSQL = dbSQL & "SELECT "
        dbSQL = dbSQL & "  ISNULL(M_取引設定.消費税率区分, ISNULL(M_仕入先.消費税率区分, 0)) AS 消費税率区分"
        dbSQL = dbSQL & "  FROM M_仕入先 WITH(NOLOCK)"
        dbSQL = dbSQL & "  LEFT JOIN M_取引設定 WITH(NOLOCK)"
        dbSQL = dbSQL & "    ON M_取引設定.仕入先CD = M_仕入先.仕入先CD"
        dbSQL = dbSQL & "   AND M_取引設定.企業CD = " & CLng(FtpData01.KigyouCd)
        dbSQL = dbSQL & " WHERE M_仕入先.仕入先CD = " & CLng(FtpData01.GyousyaCd)
        Select Case cDaoSel2Mem(dbSQL, xTemp())
        Case SQL_NG
            Call csPutLog("FtpChk01", dbErrDescription & "【" & dbSQL & "】", "Err_gmp330")
            Exit Function
        Case SQL_DATA_NONE
            Call afSetFTPErrForArray(0, 0, "仕入先マスタにデータが存在しません")
            Call afApendErrTable(ERR_MSG)
            Exit Function
        Case SQL_SUCCESS
            '初期値をセット
            agDefaultTaxRateKubun = CCur(xTemp(0, 0))
        End Select
    Else
        If afIsNumeric(FtpData01.TaxRateKubun) = False Then
            '数値チェック
            Call afSetFTPErrForArray(1, 1, "消費税率区分")
            If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                Exit Function
            End If
        Else
            If (CInt(FtpData01.TaxRateKubun) <> 0) And (CInt(FtpData01.TaxRateKubun) <> 1) Then
                '対象範囲チェック
                Call afSetFTPErrForArray(1, 2, "消費税率区分")
                If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                    Exit Function
                End If
            Else
            End If
        End If
    End If
    
    FtpChk01 = True
End Function

Private Function FtpChk02()
'*****************************************************
'*  関数名　　:FtpChk02
'*  引数　　　:なし
'*  戻り値　　:なし
'*  機能概要　:ＦＴＰデータ０２のチェック
'*  備考　　　:
'*  更新履歴  : 2014/06/10 Rev 14.6.10 自動承認処理追加対応　by 内田
'*          　: Rev 19.1.7　No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 川村
'*            : Rev 20.4.27  No.126 FTP連携時の仕入先食材コード上書き対応（s-1046） by 川村
'*****************************************************
    Dim xIdx As Integer
    Dim wDate   As String

    FtpChk02 = False

    Call csPutLog("FtpChk02", "M02ﾁｪｯｸ", "gmp330", CInt(agLogFlg))

    '   レコード区分
    If FtpData02.Kubun <> "M" Then
        Call afSetFTPErrForArray(0, 91, agInCnt & "行目で")
        Call afApendErrTable(ERR_MSG)
        Exit Function
    End If

'   データ種別
    If FtpData02.Syubetu <> "02" Then
        Call afSetFTPErrForArray(0, 91, agInCnt & "行目で")
        Call afApendErrTable(ERR_MSG)
        Exit Function
    End If

    '   業者食材名称
    If Trim(FtpData02.GSyokuNm) = "" Then
        Call afSetFTPErrForArray(1, 3, "仕入先食材名称")
        If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
            Exit Function
        End If
    End If

    If Len(Replace(Replace(FtpData02.GSyokuNm, "'", ""), """", "")) <> Len(FtpData02.GSyokuNm) Then
        Call afSetFTPErrForArray(1, 29, "仕入先食材名称")
        If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
            Exit Function
        End If
    End If

    '   業者食材カナ名称
    If Trim(FtpData02.GSyokuNmk) = "" Then
        Call afSetFTPErrForArray(1, 3, "仕入先食材カナ名称")
        If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
            Exit Function
        End If
    Else
        FtpData02.GSyokuNmk = StrConv(Trim(FtpData02.GSyokuNmk), vbNarrow)
        For xIdx = 1 To Len(Trim(FtpData02.GSyokuNmk))
            If Not (Asc(Mid(Trim(FtpData02.GSyokuNmk), xIdx, 1)) >= 0 And _
                    Asc(Mid(Trim(FtpData02.GSyokuNmk), xIdx, 1)) <= &HFF) Then
                Call afSetFTPErrForArray(1, 24, "")
                Call afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG)
                Exit For
            End If
        Next xIdx
        If Len(Replace(Replace(FtpData02.GSyokuNmk, "'", ""), """", "")) <> Len(FtpData02.GSyokuNmk) Then
            Call afSetFTPErrForArray(1, 29, "仕入先食材カナ名称")
            If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                Exit Function
            End If
        End If
    End If

    '   規格名称
' add-sta 2014/06/10
    If agRuleData.KikakuSeigyo = 2 And Trim(FtpData02.Kikaku) = "" Then
        Call afSetFTPErrForArray(1, 3, "規格名称")
        If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
            Exit Function
        End If
    Else
' add-end 2014/06/10
        If Len(Replace(Replace(FtpData02.Kikaku, "'", ""), """", "")) <> Len(FtpData02.Kikaku) Then
            Call afSetFTPErrForArray(1, 29, "規格名称")
            If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                Exit Function
            End If
        End If
    End If
    
    '   規格カナ名称
    If Trim(FtpData02.KikakuNmk) = "" Then
    Else
        FtpData02.KikakuNmk = StrConv(Trim(FtpData02.KikakuNmk), vbNarrow)
        For xIdx = 1 To Len(Trim(FtpData02.KikakuNmk))
            If Not (Asc(Mid(Trim(FtpData02.KikakuNmk), xIdx, 1)) >= 0 And _
                    Asc(Mid(Trim(FtpData02.KikakuNmk), xIdx, 1)) <= &HFF) Then
                Call afSetFTPErrForArray(1, 26, "")
                Call afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG)
                Exit For
            End If
        Next xIdx

        If Len(Replace(Replace(FtpData02.KikakuNmk, "'", ""), """", "")) <> Len(FtpData02.KikakuNmk) Then
            Call afSetFTPErrForArray(1, 29, "規格カナ名称")
            If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                Exit Function
            End If
        End If
    End If

    ' 不定貫対象区分
    If Trim(FtpData02.FuteikanTargetKubun) = "" Then
        '登録or更新時、省略判定するためにここでは何もしない
    Else
        If afIsNumeric(FtpData02.FuteikanTargetKubun) = False Then
            '数値チェック
            Call afSetFTPErrForArray(1, 1, "不定貫対象区分")
            If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                Exit Function
            End If
        Else
            If (CInt(FtpData02.FuteikanTargetKubun) <> 0) And (CInt(FtpData02.FuteikanTargetKubun) <> 1) Then
                '対象範囲チェック
                Call afSetFTPErrForArray(1, 2, "不定貫対象区分")
                If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                    Exit Function
                End If
            End If
        End If
    End If
    
    ' 伝票明細入力対象区分
    If Trim(FtpData02.DenpyoMeisaiInputTargetKubun) = "" Then
        '登録or更新時、省略判定するためにここでは何もしない
    Else
        If afIsNumeric(FtpData02.DenpyoMeisaiInputTargetKubun) = False Then
            '数値チェック
            Call afSetFTPErrForArray(1, 1, "伝票明細入力対象区分")
            If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                Exit Function
            End If
        Else
            If (CInt(FtpData02.DenpyoMeisaiInputTargetKubun) <> 0) And _
                (CInt(FtpData02.DenpyoMeisaiInputTargetKubun) <> 1) And _
                (CInt(FtpData02.DenpyoMeisaiInputTargetKubun) <> 2) Then
                '対象範囲チェック
                Call afSetFTPErrForArray(1, 2, "伝票明細入力対象区分")
                If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                    Exit Function
                End If
            End If
        End If
    End If
    
    ' 仕入先食材コード更新区分
    If Trim(FtpData02.GSyokuzaiCodeUpdateKubun) <> "" Then
        If afIsNumeric(FtpData02.GSyokuzaiCodeUpdateKubun) = False Then
            '数値チェック
            Call afSetFTPErrForArray(1, 1, "仕入先食材コード更新区分")
            If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                Exit Function
            End If
        Else
            If (CInt(FtpData02.GSyokuzaiCodeUpdateKubun) <> 0) And _
                (CInt(FtpData02.GSyokuzaiCodeUpdateKubun) <> 1) Then
                '対象範囲チェック
                Call afSetFTPErrForArray(1, 2, "仕入先食材コード更新区分")
                If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                    Exit Function
                End If
            End If
        End If
    End If
    
    FtpChk02 = True
End Function

Private Function FtpChk03()
'*****************************************************
'*  関数名　　:FtpChk03
'*  引数　　　:なし
'*  戻り値　　:なし
'*  機能概要　:ＦＴＰデータ０３のチェック
'*  備考　　　:
'*  更新履歴　:           Ver 001 版数を001とする
'*  更新履歴　:2005/08/25 Ver 002 by toho大森　配送パターン・店舗単価区分対応
'*  更新履歴　:2005/09/26 Ver 003 by toho大森　エラーチェック不具合対応
'*  更新履歴  :2010/10/04 Rev 10.10.4 by 神田 数値ﾁｪｯｸを変更
'*  更新履歴  :2011/01/19 Rev 11.1.19 by 西野 ｴﾗｰﾁｪｯｸ不具合対応
'*  更新履歴  :2014/06/10 Rev 14.6.10 自動承認処理追加対応　by 内田
'*  更新履歴  :2014/09/12 Rev 14.9.12 自動承認、必須チェック時の大分類CD、中分類CD=0不許可対応　by 福岡
'*  更新履歴　:2014/10/15 Rev 14.10.15 承認済時の大分類CD=0許可対応 by 福岡
'*          　:Rev 19.1.7　No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 川村
'*****************************************************
    Dim xIdx As Integer
    Dim wDate   As String
    Dim new2DateFlg As Integer
    Dim pTBLName As String
    Dim pItemName As String
    Dim pWhereCnd As String
' add-sta 2014/06/10
    Dim xValue As String
    Dim xShoninFlg As Boolean
' add-end 2014/06/10

' Add -S- Rev 14.10.15
    Dim xIninFlg As String
' Add -E- Rev 14.10.15

    Dim xTemp() As String
    Dim xShiiresakiUseFlg As Boolean    'True：M_食材承認ルート_仕入先を参照／False：M_食材承認ルートを参照
    
    FtpChk03 = False

    Call csPutLog("FtpChk03", "M03ﾁｪｯｸ", "gmp330", CInt(agLogFlg))

    new2DateFlg = 0

'   レコード区分
    If FtpData03.Kubun <> "M" Then
        Call afSetFTPErrForArray(0, 91, agInCnt & "行目で")
        Call afApendErrTable(ERR_MSG)
        Exit Function
    End If

'   データ種別
    If FtpData03.Syubetu <> "03" Then
        Call afSetFTPErrForArray(0, 91, agInCnt & "行目で")
        Call afApendErrTable(ERR_MSG)
        Exit Function
    End If

' add-sta 2014/06/10
    If (cDaoGetData("M_業者企業食材", "企業反映日付", "業者食材CD='" & Trim(FtpData01.GyousyaSCd) & "' AND 企業CD=" & FtpData01.KigyouCd & " AND 業者CD=" & FtpData01.GyousyaCd, xValue)) Then
        If xValue = "" Or IsNull(xValue) Then
            '未承認
            xShoninFlg = False
        Else
            '承認済
            xShoninFlg = True
        End If
    Else
        xShoninFlg = False
    End If
' add-end 2014/06/10

'   企業食材名称
' add-sta 2014/06/10
    If agRuleData.KSyokuzaiNmSeigyo = 1 And xShoninFlg = False And (agJidoShoninKbn = 0 Or agJidoShoninKbn = 2) Then
        '入力制御：入力不可 and 未承認 and 自動承認しない
        If Trim(FtpData03.KSyokuNm) <> "" Then
            Call afSetFTPErrForArray(1, 34, "企業食材名称")
            If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                Exit Function
            End If
        End If
    ElseIf agRuleData.KSyokuzaiNmSeigyo = 2 Or (agRuleData.KSyokuzaiNmSeigyo = 3 And Trim(FtpData03.KSyokuNm) <> "") Or xShoninFlg = True Or (agJidoShoninKbn = 1 Or agJidoShoninKbn = 3) Then
        '入力制御：入力必須 or 入力任意かつ設定あり or 承認済 or 自動承認する
' add-end 2014/06/10
        If Trim(FtpData03.KSyokuNm) = "" Then
            Call afSetFTPErrForArray(1, 3, "企業食材名称")
            If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                Exit Function
            End If
        End If
        If Len(Replace(Replace(FtpData03.KSyokuNm, "'", ""), """", "")) <> Len(FtpData03.KSyokuNm) Then
            Call afSetFTPErrForArray(1, 29, "企業食材名称")
            If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                Exit Function
            End If
        End If
    End If

'   企業食材カナ名称
' add-sta 2014/06/10
    If agRuleData.KSyokuzaiKanaSeigyo = 1 And xShoninFlg = False And (agJidoShoninKbn = 0 Or agJidoShoninKbn = 2) Then
        '入力制御：入力不可 and 未承認 and 自動承認しない
        If Trim(FtpData03.KSyokuNmk) <> "" Then
            Call afSetFTPErrForArray(1, 34, "企業食材カナ名称")
            If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                Exit Function
            End If
        End If
    ElseIf agRuleData.KSyokuzaiKanaSeigyo = 2 Or (agRuleData.KSyokuzaiKanaSeigyo = 3 And Trim(FtpData03.KSyokuNmk) <> "") Or xShoninFlg = True Or (agJidoShoninKbn = 1 Or agJidoShoninKbn = 3) Then
        '入力制御：入力必須 or 入力任意かつ設定あり or 承認済 or 自動承認する
' add-end 2014/06/10
        If Trim(FtpData03.KSyokuNmk) = "" Then
            Call afSetFTPErrForArray(1, 3, "企業食材カナ名称")
            If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                Exit Function
            End If
        Else
            FtpData03.KSyokuNmk = StrConv(Trim(FtpData03.KSyokuNmk), vbNarrow)
            For xIdx = 1 To Len(Trim(FtpData03.KSyokuNmk))
                If Not (Asc(Mid(Trim(FtpData03.KSyokuNmk), xIdx, 1)) >= 0 And _
                        Asc(Mid(Trim(FtpData03.KSyokuNmk), xIdx, 1)) <= &HFF) Then
                    Call afSetFTPErrForArray(1, 25, "")
                    Call afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG)
                    Exit For
                End If
            Next xIdx
    
            If Len(Replace(Replace(FtpData03.KSyokuNmk, "'", ""), """", "")) <> Len(FtpData03.KSyokuNmk) Then
                Call afSetFTPErrForArray(1, 29, "企業食材カナ名称")
                If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                    Exit Function
                End If
            End If
        End If
    End If

'   大分類CD
' add-sta 2014/06/10
    If agRuleData.DaibunruiSeigyo = 1 And xShoninFlg = False And (agJidoShoninKbn = 0 Or agJidoShoninKbn = 2) Then
        '入力制御：入力不可 and 未承認 and 自動承認しない
        If Trim(FtpData03.Daibunrui) <> "" Then
            If afIsNumeric(FtpData03.Daibunrui) = False Then
                Call afSetFTPErrForArray(1, 34, "大分類コード")
                If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                    Exit Function
                End If
            ElseIf CLng(FtpData03.Daibunrui) <> 0 Then
                Call afSetFTPErrForArray(1, 34, "大分類コード")
                If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                    Exit Function
                End If
            End If
        Else
            FtpData03.Daibunrui = "0000"
        End If
    ElseIf agRuleData.DaibunruiSeigyo = 2 Or (agRuleData.DaibunruiSeigyo = 3 And Trim(FtpData03.Daibunrui) <> "") Or xShoninFlg = True Or (agJidoShoninKbn = 1 Or agJidoShoninKbn = 3) Then
        '入力制御：入力必須 or 入力任意かつ設定あり or 承認済 or 自動承認する
' add-end 2014/06/10
    ''' chg-sta 2010/10/04
    '''    If IsNumeric(FtpData03.Daibunrui) = False Then
        If afIsNumeric(FtpData03.Daibunrui) = False Then
    ''' chg-end 2010/10/04
            Call afSetFTPErrForArray(1, 1, "大分類コード")
            If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                Exit Function
            End If
        Else

' Add -S- Rev 14.10.15
            Call cDaoGetData("M_企業仕入先", "業者委任ﾌﾗｸﾞ", "企業CD=" & FtpData01.KigyouCd & " AND 仕入先CD=" & FtpData01.GyousyaCd, xIninFlg)
' Add -E- Rev 14.10.15

' Upd -S- Rev 14.10.15
'            If (agRuleData.DaibunruiSeigyo = 2 Or xShoninFlg = True Or (agJidoShoninKbn = 1 Or agJidoShoninKbn = 3)) And CLng(FtpData03.Daibunrui) = 0 Then
            ' 承認済と自動承認、更新で業者委任なしはOK・・・自動承認処理は行わない
            If (agRuleData.DaibunruiSeigyo = 2) And CLng(FtpData03.Daibunrui) = 0 And (xShoninFlg = False Or CInt(xIninFlg) = 1) Then
' Upd -E- Rev 14.10.15
                Call afSetFTPErrForArray(1, 3, "大分類コード")
                If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                    Exit Function
                End If
            End If
            If CLng(FtpData03.Daibunrui) > 0 And IsNumeric(FtpData01.KigyouCd) = True Then
                'M_大分類存在チェック
                pTBLName = "M_大分類"
                pItemName = "大分類CD"
                pWhereCnd = "大分類CD = " & CLng(FtpData03.Daibunrui) & " AND 企業CD = " & CCur(FtpData01.KigyouCd)
                If cDaoGetData(pTBLName, pItemName, pWhereCnd) = False Then
                    Call afSetFTPErrForArray(1, 27, "")
                    If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                        Exit Function
                    End If
                End If
            End If
        End If
' add-sta 2014/06/10
    Else
        '入力制御：入力任意かつ設定なし
        FtpData03.Daibunrui = "0000"
' add-end 2014/06/10
    End If

'   中分類CD
' add-sta 2014/06/10
    If agRuleData.ChubunruiSeigyo = 1 Then
        '入力制御：入力不可
        If Trim(FtpData03.Chubunrui) <> "" Then
            If afIsNumeric(FtpData03.Chubunrui) = False Then
                Call afSetFTPErrForArray(1, 34, "中分類コード")
                If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                    Exit Function
                End If
            ElseIf CLng(FtpData03.Chubunrui) <> 0 Then
                Call afSetFTPErrForArray(1, 34, "中分類コード")
                If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                    Exit Function
                End If
            End If
        Else
            FtpData03.Chubunrui = "0000"
        End If
    ElseIf agRuleData.ChubunruiSeigyo = 2 Or (agRuleData.ChubunruiSeigyo = 3 And Trim(FtpData03.Chubunrui) <> "") Then
        '入力制御：入力必須 or 入力任意かつ設定あり
' add-end 2014/06/10
    ''' chg-sta 2010/10/04
    '''    If IsNumeric(FtpData03.Chubunrui) = False Then
        If afIsNumeric(FtpData03.Chubunrui) = False Then
    ''' chg-end 2010/10/04
            Call afSetFTPErrForArray(1, 1, "中分類コード")
            If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                Exit Function
            End If
        Else
            If agRuleData.ChubunruiSeigyo = 2 And CLng(FtpData03.Chubunrui) = 0 Then
                'M_大分類配下のM_中分類の存在チェック
                pTBLName = "M_中分類"
                pItemName = "*"
                pWhereCnd = "大分類CD = " & CLng(FtpData03.Daibunrui) & " AND 企業CD = " & CCur(FtpData01.KigyouCd)
                If cDaoGetData(pTBLName, pItemName, pWhereCnd) = True Then
                    '存在する場合かつ、未入力の場合
                    Call afSetFTPErrForArray(1, 3, "中分類コード")
                    If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                        Exit Function
                    End If
                End If
            End If
            If CLng(FtpData03.Chubunrui) > 0 And IsNumeric(FtpData01.KigyouCd) = True And IsNumeric(FtpData03.Daibunrui) = True Then
                'M_中分類存在チェック
                pTBLName = "M_中分類"
                pItemName = "中分類CD"
                pWhereCnd = "中分類CD = " & CLng(FtpData03.Chubunrui) & " AND 大分類CD = " & CLng(FtpData03.Daibunrui) & " AND 企業CD = " & CCur(FtpData01.KigyouCd)
                If cDaoGetData(pTBLName, pItemName, pWhereCnd) = False Then
                    Call afSetFTPErrForArray(1, 28, "")
                    If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                        Exit Function
                    End If
                End If
            End If
        End If
' add-sta 2014/06/10
    Else
        '入力制御：入力任意かつ設定なし
        FtpData03.Chubunrui = "0000"
' add-end 2014/06/10
    End If

'   店舗旧単価適用区分
    If Trim(FtpData03.TenKTanKbn) = "" Then
        FtpData03.TenKTanKbn = 2        '空白はOKとし、既定値2をセット
    Else
        If IsNumeric(FtpData03.TenKTanKbn) = False Then
            Call afSetFTPErrForArray(1, 1, "店舗単価適用区分")
            If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                Exit Function
            End If
        Else
            If FtpData03.TenKTanKbn <> 0 And FtpData03.TenKTanKbn <> 1 And FtpData03.TenKTanKbn <> 2 Then
                Call afSetFTPErrForArray(1, 2, "店舗単価適用区分")
                If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                    Exit Function
                End If
            End If
        End If
    End If
    
    If IsNumeric(FtpData01.TOldUrika) = True And IsNumeric(FtpData03.TenKTanKbn) Then 'Nishino add
        If CCur(FtpData01.TOldUrika) <= 0 Then
            'Rev 14.3.7 edit 発注ｺﾝﾄﾛｰﾙにﾃﾞｰﾀ有の場合、0円OKとする
            'If CInt(FtpData03.TenKTanKbn) = 2 And FtpData01.SyokutiKbn = "0" Then '固定単価時のみ0チェック
            If CInt(FtpData03.TenKTanKbn) = 2 And FtpData01.SyokutiKbn = "0" And agMHacchuCtrlFlg = 0 Then '固定単価時のみ0チェック
                '通常品,相場品(通常),相場品の場合
' edit-sta 2014/06/10
'                Call afSetFTPErrForArray(1, 19, "")
                Call afSetFTPErrForArray(1, 19, "店舗単価")
' edit-end 2014/06/10
                If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                    Exit Function
                End If
            Else
                If CCur(FtpData01.TOldUrika) < 0 Then
                    '固定単価時もﾏｲﾅｽは不可
' edit-sta 2014/06/10
'                    Call afSetFTPErrForArray(1, 19, "")
                    Call afSetFTPErrForArray(1, 19, "店舗単価")
' edit-end 2014/06/10
                    If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                        Exit Function
                    End If
                End If
            End If
        End If
    End If

    '   店舗新単価適用区分
    If Trim(FtpData03.TenSTanKbn) = "" Then
        FtpData03.TenSTanKbn = 2        '空白はOKとし、既定値2をセット
    Else
        If IsNumeric(FtpData03.TenSTanKbn) = False Then
            Call afSetFTPErrForArray(1, 1, "店舗新単価適用区分")
            If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                Exit Function
            End If
        Else
            If FtpData03.TenSTanKbn <> 0 And FtpData03.TenSTanKbn <> 1 And FtpData03.TenSTanKbn <> 2 Then
                Call afSetFTPErrForArray(1, 2, "店舗新単価適用区分")
                If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                    Exit Function
                End If
            End If
        End If
    End If
    
    If IsNumeric(FtpData01.TNewUrika) = True And IsNumeric(FtpData01.Tankabi) = True And IsNumeric(FtpData03.TenKTanKbn) Then  'Nishino add
        If CCur(FtpData01.TNewUrika) <= 0 And CCur(FtpData01.Tankabi) <> 0 And CCur(FtpData01.Tankabi) <> 99999999 Then
            'Rev 14.3.7 edit 発注ｺﾝﾄﾛｰﾙにﾃﾞｰﾀ有の場合、0円OKとする
            'If CInt(FtpData03.TenSTanKbn) = 2 Then
            If CInt(FtpData03.TenSTanKbn) = 2 And agMHacchuCtrlFlg = 0 Then
                '通常品,相場品(通常),相場品の場合
                Call afSetFTPErrForArray(1, 17, "")
                If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                    Exit Function
                End If
            Else
                If CCur(FtpData01.TNewUrika) < 0 Then
                    Call afSetFTPErrForArray(1, 17, "")
                    If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                        Exit Function
                    End If
                End If
            End If
        End If
    End If
    
'   配送パターンCD → 追加
    If Trim(FtpData03.HaisoPtnCd) = "" Then
        FtpData03.HaisoPtnCd = 0        '空白はOKとし、既定値0をセット
    Else
''' chg-sta 2010/10/04
'''        If IsNumeric(FtpData03.HaisoPtnCd) = False Then
        If afIsNumeric(FtpData03.HaisoPtnCd) = False Then
''' chg-end 2010/10/04
            Call afSetFTPErrForArray(1, 1, "配送パターンコード")
            If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                Exit Function
            End If
        Else
            If CLng(FtpData03.HaisoPtnCd) > 0 And IsNumeric(FtpData01.KigyouCd) = True And IsNumeric(FtpData01.GyousyaCd) = True Then
                'M_仕入先配送ﾊﾟﾀｰﾝ存在チェック
                pTBLName = "M_仕入先配送ﾊﾟﾀｰﾝ"
                pItemName = "配送ﾊﾟﾀｰﾝCD"
                pWhereCnd = "配送ﾊﾟﾀｰﾝCD = " & CLng(FtpData03.HaisoPtnCd) & " AND 仕入先CD = " & CLng(FtpData01.GyousyaCd) & " AND 企業CD = " & CCur(FtpData01.KigyouCd)

                If cDaoGetData(pTBLName, pItemName, pWhereCnd) = False Then
                    Call afSetFTPErrForArray(1, 30, "")
                    If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                        Exit Function
                    End If
                End If
            End If
        End If
    End If

    '   商品情報管理区分　add Rev 9.10.5
    If agRuleData.ShohinInfoKengenKbn <> 1 Then
        If Trim(FtpData03.FDBUseKbn) = "" Then
            FtpData03.FDBUseKbn = 0        '空白はOKとし、既定値0(対象)をセット
        Else
            If IsNumeric(FtpData03.FDBUseKbn) = False Then
                Call afSetFTPErrForArray(1, 1, "商品情報管理区分")
                If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                    Exit Function
                End If
            Else
                If FtpData03.FDBUseKbn <> 0 And FtpData03.FDBUseKbn <> 1 Then
                    Call afSetFTPErrForArray(1, 2, "商品情報管理区分")
                    If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                        Exit Function
                    End If
                End If
            End If
        End If
    End If
' add-sta 2014/06/10
    '小数発注可否区分
    If Trim(FtpData03.ShosuHacchu) = "" Then
        FtpData03.ShosuHacchu = 0        '空白はOKとし、既定値0(不可)をセット
    Else
        If FtpData03.ShosuHacchu <> 0 And FtpData03.ShosuHacchu <> 1 Then
            Call afSetFTPErrForArray(1, 2, "小数発注")
            If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                Exit Function
            End If
        End If
    End If

    '温度帯
    If Trim(FtpData03.OndoTai) = "" Then
        FtpData03.OndoTai = 0           '空白はOKとし、既定値0(未設定)をセット
    Else
        If FtpData03.OndoTai <> 0 And FtpData03.OndoTai <> 1 And FtpData03.OndoTai <> 2 And FtpData03.OndoTai <> 3 Then
            Call afSetFTPErrForArray(1, 2, "温度帯")
            If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                Exit Function
            End If
        End If
    End If
' add-end 2014/06/10

    ' 食材承認ルートコード
    If agShokuzaiShoninRouteUseKubun <> 0 Then
        ' 食材承認ルート使用有無区分 "使用しない" 以外の場合、チェックを行う
        
        'M_食材承認ルート_仕入先のデータ存在チェック
        dbSQL = ""
        dbSQL = dbSQL & "SELECT "
        dbSQL = dbSQL & "  CASE WHEN M_食材承認ルート_仕入先.企業CD IS NOT NULL THEN 1 ELSE 0 END AS 企業CD"
        dbSQL = dbSQL & "  FROM M_食材承認ルート WITH(NOLOCK)"
        dbSQL = dbSQL & "  LEFT JOIN M_食材承認ルート_仕入先 WITH(NOLOCK)"
        dbSQL = dbSQL & "    ON M_食材承認ルート_仕入先.企業CD = M_食材承認ルート.企業CD"
        dbSQL = dbSQL & "   AND M_食材承認ルート_仕入先.仕入先CD = " & CLng(FtpData01.GyousyaCd)
        dbSQL = dbSQL & " WHERE M_食材承認ルート.企業CD = " & CLng(FtpData01.KigyouCd)
        dbSQL = dbSQL & " GROUP BY M_食材承認ルート_仕入先.企業CD"
        Select Case cDaoSel2Mem(dbSQL, xTemp())
        Case SQL_NG
            Call csPutLog("FtpChk03", dbErrDescription & "【" & dbSQL & "】", "Err_gmp330")
            Exit Function
        Case SQL_DATA_NONE
            Call afSetFTPErrForArray(1, 53, "")
            If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                Exit Function
            End If
        Case SQL_SUCCESS
            'M_食材承認ルート_仕入先のデータが存在するならTrue
            xShiiresakiUseFlg = (xTemp(0, 0) = 1)
            
            If Trim(FtpData03.ShokuzaiShoninRouteCode) = "" Then
                '省略時
                If agGyoshaKigyoShokuzaiData.ShokuzaiShoninRouteCode <> 0 Then
                    '既に食材承認ルートコードを設定している場合、更新対象外
                    FtpData03.ShokuzaiShoninRouteCode = agGyoshaKigyoShokuzaiData.ShokuzaiShoninRouteCode
                Else
                    '食材承認ルートコードの初期値を取得する
                    dbSQL = ""
                    dbSQL = dbSQL & "SELECT 食材承認ルートCD"
                    If xShiiresakiUseFlg Then
                        dbSQL = dbSQL & "  FROM M_食材承認ルート_仕入先 WITH(NOLOCK)"
                        dbSQL = dbSQL & " WHERE 企業CD = " & CLng(FtpData01.KigyouCd)
                        dbSQL = dbSQL & "   AND 仕入先CD = " & CLng(FtpData01.GyousyaCd)
                    Else
                        dbSQL = dbSQL & "  FROM M_食材承認ルート WITH(NOLOCK)"
                        dbSQL = dbSQL & " WHERE 企業CD = " & CLng(FtpData01.KigyouCd)
                    End If
                    dbSQL = dbSQL & "  AND 初期値区分 = 1"
                        
                    Select Case cDaoSel2Mem(dbSQL, xTemp())
                    Case SQL_NG
                        Call csPutLog("FtpChk03", dbErrDescription & "【" & dbSQL & "】", "Err_gmp330")
                        Exit Function
                    Case SQL_DATA_NONE
                        Call afSetFTPErrForArray(1, 54, "")
                        If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                            Exit Function
                        End If
                    Case SQL_SUCCESS
                        '初期値をセット
                        FtpData03.ShokuzaiShoninRouteCode = xTemp(0, 0)
                    End Select
                End If
            Else
                If afIsNumeric(FtpData03.ShokuzaiShoninRouteCode) = False Then
                    '数値チェック、整数チェック
                    Call afSetFTPErrForArray(1, 1, "食材承認ルートコード")
                    If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                        Exit Function
                    End If
                Else
                    '食材承認ルートコード存在チェック
                    dbSQL = ""
                    dbSQL = dbSQL & "SELECT *"
                    If xShiiresakiUseFlg Then
                        dbSQL = dbSQL & "  FROM M_食材承認ルート_仕入先 WITH(NOLOCK)"
                        dbSQL = dbSQL & " WHERE 企業CD = " & CLng(FtpData01.KigyouCd)
                        dbSQL = dbSQL & "   AND 仕入先CD = " & CLng(FtpData01.GyousyaCd)
                    Else
                        dbSQL = dbSQL & "  FROM M_食材承認ルート WITH(NOLOCK)"
                        dbSQL = dbSQL & " WHERE 企業CD = " & CLng(FtpData01.KigyouCd)
                    End If
                    dbSQL = dbSQL & " AND 食材承認ルートCD = " & CLng(FtpData03.ShokuzaiShoninRouteCode)
                    Select Case cDaoSel2Mem(dbSQL, xTemp())
                    Case SQL_NG
                        Call csPutLog("FtpChk03", dbErrDescription & "【" & dbSQL & "】", "Err_gmp330")
                        Exit Function
                    Case SQL_DATA_NONE
                        Call afSetFTPErrForArray(1, 52, "")
                        If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                            Exit Function
                        End If
                    Case SQL_SUCCESS
                        'チェックOK
                    End Select
                End If
            End If
        End Select
    Else
        ' 食材承認ルート使用有無区分 "使用しない" 場合、"0" で更新or登録
        FtpData03.ShokuzaiShoninRouteCode = 0
    End If
    
    FtpChk03 = True

End Function

'' add-sta 2008/11/20
Private Function FtpChk04() As Boolean
'************************************************************************
'*  関数名　　: Function FtpChk04
'*  版数　　　: 001
'*  機能概要　: ＦＴＰデータ０４(FDB連携データ)のチェック
'*  引数　　　: 無し
'*  戻り値　　: True:正常 False:異常
'*  備考　　　:
'*  更新履歴  : 2008/11/20 Rev8.11.20 新規作成 by 安倍
'*  更新履歴  : 2009/05/22 Rev9.5.22  ITFコード追加 by 北原
'*            : 2010/10/04 Rev10.10.4 整数判断ﾁｪｯｸはafIsNumericに変更　by 神田
'*          　: Rev 19.1.7　No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 川村
'************************************************************************
    Dim xIdx As Integer

    FtpChk04 = False
    
    Call csPutLog("FtpChk04", "M04ﾁｪｯｸ", "gmp330", CInt(agLogFlg))

    With FtpData04
        'レコード区分チェック
        If .Kubun <> "M" Then
            Call afSetFTPErrForArray(0, 91, agInCnt & "行目で")
            Call afApendErrTable(ERR_MSG)
            Exit Function
        End If

        'データ種別チェック
        If .Syubetu <> "04" Then
            Call afSetFTPErrForArray(0, 91, agInCnt & "行目で")
            Call afApendErrTable(ERR_MSG)
            Exit Function
        End If

        '業者コードチェック
        If afIsNumeric(.GyousyaCd) = False Then
            Call afSetFTPErrForArray(1, 1, "仕入先コード")
            If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                Exit Function
            End If
        Else
            If CCur(.GyousyaCd) <> 0 Then
                'Rev 14.3.7 edit
                'If CCur(.GyousyaCd) <> CCur(agSiireData(0, agIdx)) Then
                If CCur(.GyousyaCd) <> CCur(agShiireCd) Then
                    Call afSetFTPErrForArray(1, 13, "")
                    If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                        Exit Function
                    End If
                End If
            End If
        End If

        '' ここからチェックしない
        'メーカーコードチェック
        If Trim(.MakerCd) = "" Then
            Call afSetFTPErrForArray(1, 3, "メーカーコード")
            If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                Exit Function
            End If
        End If
        .MakerCd = StrConv(Trim(.MakerCd), vbNarrow)
        For xIdx = 1 To Len(Trim(.MakerCd))
            If Not (Asc(Mid(Trim(.MakerCd), xIdx, 1)) >= 0 And _
                    Asc(Mid(Trim(.MakerCd), xIdx, 1)) <= &HFF) Then
                Call afSetFTPErrForArray(1, 1, "メーカーコード")
                If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                    Exit Function
                End If
            End If
        Next xIdx

        If Len(Replace(Replace(.MakerCd, "'", ""), """", "")) <> Len(.MakerCd) Then
            Call afSetFTPErrForArray(1, 29, "メーカーコード")
            If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                Exit Function
            End If
        End If
        'メーカープライベートコードチェック
        If Trim(.MakerPrvCd) = "" Then
            Call afSetFTPErrForArray(1, 3, "メーカープライベートコード")
            If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                Exit Function
            End If
        End If
        .MakerPrvCd = StrConv(Trim(.MakerPrvCd), vbNarrow)
        For xIdx = 1 To Len(Trim(.MakerPrvCd))
            If Not (Asc(Mid(Trim(.MakerPrvCd), xIdx, 1)) >= 0 And _
                    Asc(Mid(Trim(.MakerPrvCd), xIdx, 1)) <= &HFF) Then
                Call afSetFTPErrForArray(1, 1, "メーカープライベートコード")
                If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                    Exit Function
                End If
            End If
        Next xIdx

        If Len(Replace(Replace(.MakerPrvCd, "'", ""), """", "")) <> Len(.MakerPrvCd) Then
            Call afSetFTPErrForArray(1, 29, "メーカープライベートコード")
            If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                Exit Function
            End If
        End If
        '共通商品コードチェック
        If Trim(.SyohinCd) = "" Then
            Call afSetFTPErrForArray(1, 3, "共通商品コード")
            If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                Exit Function
            End If
        End If
        .SyohinCd = StrConv(Trim(.SyohinCd), vbNarrow)
        For xIdx = 1 To Len(Trim(.SyohinCd))
            If Not (Asc(Mid(Trim(.SyohinCd), xIdx, 1)) >= 0 And _
                    Asc(Mid(Trim(.SyohinCd), xIdx, 1)) <= &HFF) Then
                Call afSetFTPErrForArray(1, 1, "共通商品コード")
                If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                    Exit Function
                End If
            End If
        Next xIdx

        If Len(Replace(Replace(.SyohinCd, "'", ""), """", "")) <> Len(.SyohinCd) Then
            Call afSetFTPErrForArray(1, 29, "共通商品コード")
            If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                Exit Function
            End If
        End If
        'ITFコードチェック
        .ItfCd = StrConv(Trim(.ItfCd), vbNarrow)
        For xIdx = 1 To Len(Trim(.ItfCd))
            If Not (Asc(Mid(Trim(.ItfCd), xIdx, 1)) >= 0 And _
                    Asc(Mid(Trim(.ItfCd), xIdx, 1)) <= &HFF) Then
                Call afSetFTPErrForArray(1, 1, "ITFコード")
                If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                    Exit Function
                End If
            End If
        Next xIdx

        If Len(Replace(Replace(.ItfCd, "'", ""), """", "")) <> Len(.ItfCd) Then
            Call afSetFTPErrForArray(1, 29, "ITFコード")
            If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                Exit Function
            End If
        ElseIf Len(Replace(Replace(.ItfCd, "'", ""), """", "")) = 0 Then
            If IsNumeric(.GyousyaCd) = True Then
                If afGetItfCD = False Then Exit Function
            End If
        End If
        '' ここまでチェックしない

        '企業フラグチェック
        If IsNumeric(.KigyoFlg) = False Then
            Call afSetFTPErrForArray(1, 1, "企業フラグ")
            If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                Exit Function
            End If
        Else
            If CLng(.KigyoFlg) <> 0 And CLng(.KigyoFlg) <> 1 Then
                Call afSetFTPErrForArray(1, 2, "企業フラグ")
                If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                    Exit Function
                End If
            End If
        End If
    End With

    FtpChk04 = True
End Function
'' add-end 2008/11/20

' add-sta 2010/10/04
Private Function FtpChk05() As Boolean
'************************************************************************
'*  関数名　　: Function FtpChk05
'*  版数　　　: 001
'*  機能概要　: ＦＴＰデータ０５(在庫管理情報ﾃﾞｰﾀ)のチェック
'*  引数　　　: 無し
'*  戻り値　　: True:正常 False:異常
'*  備考　　　:
'*  更新履歴  : 2014/06/10 Rev14.6.10 新規作成 by 内田
'*          　: Rev 19.1.7　No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 川村
'************************************************************************
    Dim xIdx As Integer
    Dim xDateFrom As String
    Dim xDateTo As String

    FtpChk05 = False
    xDateFrom = ""
    xDateTo = ""
        
    Call csPutLog("FtpChk05", "M05ﾁｪｯｸ", "gmp330", CInt(agLogFlg))

    With FtpData05
        'レコード区分チェック
        If .Kubun <> "M" Then
            Call afSetFTPErrForArray(0, 91, agInCnt & "行目で")
            Call afApendErrTable(ERR_MSG)
            Exit Function
        End If

        'データ種別チェック
        If .Syubetu <> "05" Then
            Call afSetFTPErrForArray(0, 91, agInCnt & "行目で")
            Call afApendErrTable(ERR_MSG)
            Exit Function
        End If


        '在庫管理区分1チェック
        If IsNumeric(.ZaikoKbn1) = False Then
            Call afSetFTPErrForArray(1, 1, "在庫管理区分1")         '型ﾁｪｯｸｴﾗｰ
            If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                Exit Function
            End If
        Else
            If CLng(.ZaikoKbn1) <> 0 And CLng(.ZaikoKbn1) <> 1 And CLng(.ZaikoKbn1) <> 2 Then
                Call afSetFTPErrForArray(1, 2, "在庫管理区分1")     '対象範囲ﾁｪｯｸｴﾗｰ
                If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                    Exit Function
                End If
            End If
        End If
        
        '在庫管理区分2チェック
        If IsNumeric(.ZaikoKbn2) = False Then
            Call afSetFTPErrForArray(1, 1, "在庫管理区分2")         '型ﾁｪｯｸｴﾗｰ
            If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                Exit Function
            End If
        Else
            If CLng(.ZaikoKbn2) <> 0 And CLng(.ZaikoKbn2) <> 1 Then
                Call afSetFTPErrForArray(1, 2, "在庫管理区分2")     '対象範囲ﾁｪｯｸｴﾗｰ
                If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                    Exit Function
                End If
            End If
        End If
        
        '特売区分
        If IsNumeric(.TokubaiKbn) = False Then
            Call afSetFTPErrForArray(1, 1, "特売区分")              '型ﾁｪｯｸｴﾗｰ
            If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                Exit Function
            End If
        Else
            If CLng(.TokubaiKbn) <> 0 And CLng(.TokubaiKbn) <> 1 Then
                Call afSetFTPErrForArray(1, 2, "特売区分")          '対象範囲ﾁｪｯｸｴﾗｰ
                If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                    Exit Function
                End If
            End If
        End If
        
        '在庫管理単位
        If IsNumeric(.Tanni) = False Then
            Call afSetFTPErrForArray(1, 1, "在庫管理単位")          '型ﾁｪｯｸｴﾗｰ
            If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                Exit Function
            End If
        Else
            If CLng(.Tanni) <> 0 And CLng(.Tanni) <> 1 Then
                Call afSetFTPErrForArray(1, 2, "在庫管理単位")      '対象範囲ﾁｪｯｸｴﾗｰ
                If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                    Exit Function
                End If
            End If
        End If
        
        '在庫管理期間開始日
        If Trim(.DateFrom) = "" Or .DateFrom = "99999999" Then    '省略時の日付ｾｯﾄ
            .DateFrom = "00000000"
        End If
        If afIsNumeric(.DateFrom) = False Then
            Call afSetFTPErrForArray(1, 1, "在庫管理期間開始日")            '型ﾁｪｯｸｴﾗｰ
            If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                Exit Function
            End If
        Else
            If CCur(.DateFrom) <> 0 Then
                xDateFrom = Left(.DateFrom, 4) & "/" & Mid(.DateFrom, 5, 2) & "/" & Right(.DateFrom, 2)
    
                If IsDate(xDateFrom) = False Then
                    Call afSetFTPErrForArray(1, 1, "在庫管理期間開始日")    '型ﾁｪｯｸｴﾗｰ
                    If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                        Exit Function
                    End If
                End If
            End If
        End If
        
        '在庫管理期間終了日
        If Trim(.DateTo) = "" Or .DateTo = "00000000" Then    '省略時の日付ｾｯﾄ
            .DateTo = "99999999"
        End If
        If afIsNumeric(.DateTo) = False Then
            Call afSetFTPErrForArray(1, 1, "在庫管理期間終了日")                '型ﾁｪｯｸｴﾗｰ
            If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                Exit Function
            End If
        Else
            If CCur(.DateTo) <> 99999999 Then
                xDateTo = Left(.DateTo, 4) & "/" & Mid(.DateTo, 5, 2) & "/" & Right(.DateTo, 2)
    
                If IsDate(xDateTo) = False Then
                    Call afSetFTPErrForArray(1, 1, "在庫管理期間終了日")        '型ﾁｪｯｸｴﾗｰ
                    If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                        Exit Function
                    End If
                Else
                    If Not xDateFrom < xDateTo Then
                        Call afSetFTPErrForArray(1, 61, "在庫管理期間開始日")    '大小ﾁｪｯｸｴﾗｰ
                        If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                            Exit Function
                        End If
                    End If
                End If
            End If
        End If
        
        '賞味期間
        If afIsNumeric(.ShomiKikan) = False Then
            Call afSetFTPErrForArray(1, 1, "賞味期間")              '型ﾁｪｯｸｴﾗｰ
            If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                Exit Function
            End If
        End If
        
        '出荷可能制限
        If afIsNumeric(.ShukkaKigen) = False Then
            Call afSetFTPErrForArray(1, 1, "出荷可能制限")          '型ﾁｪｯｸｴﾗｰ
            If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                Exit Function
            End If
        End If
        
        '引当残数ﾁｪｯｸ
        If IsNumeric(.HikiateChk) = False Then
            Call afSetFTPErrForArray(1, 1, "引当残数ﾁｪｯｸ")          '型ﾁｪｯｸｴﾗｰ
            If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                Exit Function
            End If
        Else
            If CLng(.HikiateChk) <> 0 And CLng(.HikiateChk) <> 1 Then
                Call afSetFTPErrForArray(1, 2, "引当残数ﾁｪｯｸ")      '対象範囲ﾁｪｯｸｴﾗｰ
                If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                    Exit Function
                End If
            End If
        End If
        
    End With

    FtpChk05 = True
End Function
' add-end 2010/10/04

' add-sta 2014/06/10
Private Function FtpChk06()
'*****************************************************
'*  関数名　　:FtpChk06
'*  引数　　　:なし
'*  戻り値　　:なし
'*  機能概要　:ＦＴＰデータ０６のチェック
'*  備考　　　:
'*  更新履歴  : 2014/06/10 Rev14.6.10 新規作成 by 内田
'*          　: Rev 19.1.7　No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 川村
'*****************************************************
    Dim xIdx As Integer
    Dim xChkIdx As Integer
    Dim pTBLName As String
    Dim pItemName As String
    Dim pWhereCnd As String
    Dim xArrHaisoPtnCd(4) As String
    Dim xValue As Variant
    
    FtpChk06 = False

    Call csPutLog("FtpChk06", "M06ﾁｪｯｸ", "gmp330", CInt(agLogFlg))

'   レコード区分
    If FtpData06.Kubun <> "M" Then
        Call afSetFTPErrForArray(0, 91, agInCnt & "行目で")
        Call afApendErrTable(ERR_MSG)
        Exit Function
    End If

'   データ種別
    If FtpData06.Syubetu <> "06" Then
        Call afSetFTPErrForArray(0, 91, agInCnt & "行目で")
        Call afApendErrTable(ERR_MSG)
        Exit Function
    End If
    
'   追加配送パターンCD
    xArrHaisoPtnCd(0) = ""
    xArrHaisoPtnCd(1) = FtpData06.AddHaisoPtn1
    xArrHaisoPtnCd(2) = FtpData06.AddHaisoPtn2
    xArrHaisoPtnCd(3) = FtpData06.AddHaisoPtn3
    xArrHaisoPtnCd(4) = FtpData06.AddHaisoPtn4
    
    '設定されている件数を取得
    For xIdx = 1 To 4
        If Trim(xArrHaisoPtnCd(xIdx)) <> "" Then
            agTuikaHaisoPtnCnt = agTuikaHaisoPtnCnt + 1
            agTuikaHaisoPtnCd = agTuikaHaisoPtnCd & "," & Trim(xArrHaisoPtnCd(xIdx))
        End If
    Next
    
    '先頭カンマ除去
    agTuikaHaisoPtnCd = Mid(agTuikaHaisoPtnCd, 2)
    
    '対象企業の食材で、追加配送ﾊﾟﾀｰﾝの設定数の最大値を取得
    pTBLName = "(SELECT 食材ID, COUNT(*) AS 配送ﾊﾟﾀｰﾝ数 FROM M_仕入先追加配送ﾊﾟﾀｰﾝ WHERE 仕入先CD = " & CLng(FtpData01.GyousyaCd) & " GROUP BY 食材ID) AS TMP"
    pItemName = "ISNULL(MAX(配送ﾊﾟﾀｰﾝ数), 0) AS 最大ﾊﾟﾀｰﾝ数"
    pWhereCnd = ""

    Call cDaoGetData(pTBLName, pItemName, pWhereCnd, xValue)
    If agTuikaHaisoPtnCnt < xValue Then
        '上記取得の追加配送ﾊﾟﾀｰﾝ数より少ない場合エラー
        Call afSetFTPErrForArray(1, 41, "")
        If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
            Exit Function
        End If
        Exit Function
    End If
    
    For xIdx = 1 To 4
        If Trim(xArrHaisoPtnCd(xIdx)) = "" Then
            '空白はOKとする
        Else
            If afIsNumeric(xArrHaisoPtnCd(xIdx)) = False Then
                Call afSetFTPErrForArray(1, 1, "配送パターンコード" & xIdx)
                If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                    Exit Function
                End If
                '重複チェックを行わず次の配送ﾊﾟﾀｰﾝへ
                GoTo CheckErr
            Else
                If CLng(xArrHaisoPtnCd(xIdx)) > 0 And IsNumeric(FtpData01.KigyouCd) = True And IsNumeric(FtpData01.GyousyaCd) = True Then
                    'M_仕入先配送ﾊﾟﾀｰﾝ存在チェック
                    pTBLName = "M_仕入先配送ﾊﾟﾀｰﾝ"
                    pItemName = "配送ﾊﾟﾀｰﾝCD"
                    pWhereCnd = "配送ﾊﾟﾀｰﾝCD = " & CLng(xArrHaisoPtnCd(xIdx)) & " AND 仕入先CD = " & CLng(FtpData01.GyousyaCd) & " AND 企業CD = " & CCur(FtpData01.KigyouCd)
    
                    If cDaoGetData(pTBLName, pItemName, pWhereCnd) = False Then
                        Call afSetFTPErrForArray(1, 30, "")
                        If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                            Exit Function
                        End If
                        '重複チェックを行わず次の配送ﾊﾟﾀｰﾝへ
                        GoTo CheckErr
                    End If
                End If
            End If
            
            '配送ﾊﾟﾀｰﾝ重複チェック
            If xArrHaisoPtnCd(xIdx) = FtpData03.HaisoPtnCd Then
                'ＦＴＰファイル（明細３）の配送ﾊﾟﾀｰﾝCDと重複
                Call afSetFTPErrForArray(1, 40, "")
                If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                    Exit Function
                End If
            Else
                '追加配送ﾊﾟﾀｰﾝ同士での重複チェック
                For xChkIdx = xIdx + 1 To 4
                    '比較先が空白ならチェックしない
                    If Trim(xArrHaisoPtnCd(xChkIdx)) <> "" Then
                        If xArrHaisoPtnCd(xIdx) = xArrHaisoPtnCd(xChkIdx) Then
                            Call afSetFTPErrForArray(1, 40, "")
                            If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                                Exit Function
                            End If
                            Exit For
                        End If
                    End If
                Next
            End If
        End If
CheckErr:
'チェックエラーとなった場合、重複チェックを行わず次の配送ﾊﾟﾀｰﾝCDへ
    Next

    FtpChk06 = True

End Function
' add-end 2014/06/10

' add-sta 2014/06/10
Private Function FtpChk07()
'*****************************************************
'*  関数名　　:FtpChk07
'*  引数　　　:なし
'*  戻り値　　:なし
'*  機能概要　:ＦＴＰデータ０７のチェック
'*  備考　　　:
'*  更新履歴  : 2014/06/10 Rev14.6.10 新規作成 by 内田
'*          　: Rev 19.1.7　No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 川村
'*****************************************************
    
    FtpChk07 = False

    Call csPutLog("FtpChk07", "M07ﾁｪｯｸ", "gmp330", CInt(agLogFlg))

'   レコード区分
    If FtpData07.Kubun <> "M" Then
        Call afSetFTPErrForArray(0, 91, agInCnt & "行目で")
        Call afApendErrTable(ERR_MSG)
        Exit Function
    End If

'   データ種別
    If FtpData07.Syubetu <> "07" Then
        Call afSetFTPErrForArray(0, 91, agInCnt & "行目で")
        Call afApendErrTable(ERR_MSG)
        Exit Function
    End If
    
'   業者備考
    If Len(Replace(Replace(FtpData07.GyoshaBiko, "'", ""), """", "")) <> Len(FtpData07.GyoshaBiko) Then
        Call afSetFTPErrForArray(1, 29, "仕入先備考")
        If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
            Exit Function
        End If
    End If

    ' 新消費税区分開始日
    If (FtpData07.NewTaxKubunBeginDate <> "00000000") And (FtpData07.NewTaxKubunBeginDate <> "99999999") Then
        If afIsNumeric(FtpData07.NewTaxKubunBeginDate) = False Then
            '数値チェック
            Call afSetFTPErrForArray(1, 1, "新消費税区分開始日")
            If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                Exit Function
            End If
        Else
            Dim xTargetDate As String
            xTargetDate = Left(FtpData07.NewTaxKubunBeginDate, 4) & "/" & Mid(FtpData07.NewTaxKubunBeginDate, 5, 2) & "/" & Right(FtpData07.NewTaxKubunBeginDate, 2)
            If IsDate(xTargetDate) = False Then
                '日付妥当性チェック
                Call afSetFTPErrForArray(1, 1, "新消費税区分開始日")
                If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                    Exit Function
                End If
            End If
        End If
    Else
        '省略時
        FtpData07.NewTaxKubunBeginDate = "99999999"  '既定値をセット("99999999"に統一)
    End If
    
    ' 新消費税区分
    If Trim(FtpData07.NewTaxKubun) = "" Then
        If FtpData07.NewTaxKubunBeginDate <> "99999999" Then
            '必須チェック
            Call afSetFTPErrForArray(1, 3, "新消費税区分")
            If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                Exit Function
            End If
        Else
            FtpData07.NewTaxKubun = 0 '既定値をセット
        End If
    Else
        If afIsNumeric(FtpData07.NewTaxKubun) = False Then
            '数値チェック
            Call afSetFTPErrForArray(1, 1, "新消費税区分")
            If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                Exit Function
            End If
        Else
            If (CInt(FtpData07.NewTaxKubun) <> 0) And (CInt(FtpData07.NewTaxKubun) <> 1) And (CInt(FtpData07.NewTaxKubun) <> 2) Then
                '対象範囲チェック
                Call afSetFTPErrForArray(1, 2, "新消費税区分")
                If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                    Exit Function
                End If
            End If
        End If
    End If
    
    FtpChk07 = True
    
End Function
' add-end 2014/06/10

' add-sta 2014/06/10
Private Function FtpChk08()
'*****************************************************
'*  関数名　　:FtpChk08
'*  引数　　　:なし
'*  戻り値　　:なし
'*  機能概要　:ＦＴＰデータ０８のチェック
'*  備考　　　:
'*  更新履歴  : 2014/06/10 Rev14.6.10 新規作成 by 内田
'*          　: Rev 19.1.7　No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 川村
'*****************************************************
    Dim xIdx As Integer
    Dim xChkIdx As Integer
    Dim pTBLName As String
    Dim pItemName As String
    Dim pWhereCnd As String
    Dim xValue As Variant
    
    FtpChk08 = False

    Call csPutLog("FtpChk08", "M08ﾁｪｯｸ", "gmp330", CInt(agLogFlg))

'   レコード区分
    If FtpData08.Kubun <> "M" Then
        Call afSetFTPErrForArray(0, 91, agInCnt & "行目で")
        Call afApendErrTable(ERR_MSG)
        Exit Function
    End If

'   データ種別
    If FtpData08.Syubetu <> "08" Then
        Call afSetFTPErrForArray(0, 91, agInCnt & "行目で")
        Call afApendErrTable(ERR_MSG)
        Exit Function
    End If
    
'   2価使用区分
    If Trim(FtpData08.ShiyoKbn2ka) = "" Then
        FtpData08.ShiyoKbn2ka = 0       '空白はOKとし、既定値0(使用しない)をセット
    Else
        If FtpData08.ShiyoKbn2ka <> 0 And FtpData08.ShiyoKbn2ka <> 1 Then
            Call afSetFTPErrForArray(1, 2, "2価使用区分")
            If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                Exit Function
            End If
        End If
    End If

'   3価使用区分
    If Trim(FtpData08.ShiyoKbn3ka) = "" Then
        FtpData08.ShiyoKbn3ka = 0       '空白はOKとし、既定値0(使用しない)をセット
    Else
        If FtpData08.ShiyoKbn3ka <> 0 And FtpData08.ShiyoKbn3ka <> 1 Then
            Call afSetFTPErrForArray(1, 2, "3価使用区分")
            If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                Exit Function
            End If
        End If
    End If

    If FtpData08.ShiyoKbn2ka = 1 Then
        '2価使用区分が「1:使用する」の場合
'       本部旧売価2
        If Trim(FtpData08.HOldUrika2) = "" Then
            Call afSetFTPErrForArray(1, 3, "本部単価2")
            If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                Exit Function
            End If
        Else
            If IsNumeric(FtpData08.HOldUrika2) = False Then
                Call afSetFTPErrForArray(1, 1, "本部単価2")
                If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                    Exit Function
                End If
            Else
                If IsNumeric(FtpData01.SoubahinKbn) Then
                    If IsNumeric(FtpData01.SyokutiKbn) Then
                        If CInt(FtpData01.SyokutiKbn) = 1 Then
                            '諸口の場合(単価=0のみ）
                            If CCur(FtpData08.HOldUrika2) <> 0 Then
                                Call afSetFTPErrForArray(1, 20, "（本部単価2）")
                                If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                                    Exit Function
                                End If
                            End If
                        Else
                            '発注ｺﾝﾄﾛｰﾙ無しの場合、0円単価は不可のまま
                            If CInt(FtpData01.SoubahinKbn) <> 2 And CCur(FtpData08.HOldUrika2) <= 0 And agMHacchuCtrlFlg = 0 Then
                                '通常品、相場品(通常)の場合
                                Call afSetFTPErrForArray(1, 18, "本部単価2")
                                If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                                    Exit Function
                                End If
                            
                             ElseIf (CInt(FtpData01.SoubahinKbn) = 2 And CCur(FtpData08.HOldUrika2) < 0) Or _
                                    (CInt(FtpData01.SoubahinKbn) <> 2 And CCur(FtpData08.HOldUrika2) < 0 And agMHacchuCtrlFlg > 0) Then
                                '相場品 もしくは、相場品以外で発注ｺﾝﾄﾛｰﾙﾃﾞｰﾀ有の場合、ﾏｲﾅｽ単価は不可（0円はOKとする）
                                Call afSetFTPErrForArray(1, 2, "本部単価2")
                                If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                                    Exit Function
                                End If
        
                            End If
                        End If
                    End If
                End If
            End If
        End If
    
'       店舗旧売価2
        If Trim(FtpData08.TOldUrika2) = "" Then
            Call afSetFTPErrForArray(1, 3, "店舗単価2")
            If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                Exit Function
            End If
        Else
            If IsNumeric(FtpData08.TOldUrika2) = False Then
                Call afSetFTPErrForArray(1, 1, "店舗単価2")
                If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                    Exit Function
                End If
            Else
                If IsNumeric(FtpData01.SyokutiKbn) Then
                    If CInt(FtpData01.SyokutiKbn) = 1 Then
                        '諸口の場合(単価=0のみ）
                        If CCur(FtpData08.TOldUrika2) <> 0 Then
                            Call afSetFTPErrForArray(1, 20, "（店舗単価2）")
                            If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                                Exit Function
                            End If
        
                        End If
                    End If
                End If
            End If
        End If
    
'       店舗旧単価適用区分2
        If Trim(FtpData08.TOldTankaKbn2) = "" Then
            FtpData08.TOldTankaKbn2 = 2     '空白はOKとし、既定値2をセット
        Else
            If IsNumeric(FtpData08.TOldTankaKbn2) = False Then
                Call afSetFTPErrForArray(1, 1, "店舗単価適用区分2")
                If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                    Exit Function
                End If
            Else
                If FtpData08.TOldTankaKbn2 <> 0 And FtpData08.TOldTankaKbn2 <> 1 And FtpData08.TOldTankaKbn2 <> 2 Then
                    Call afSetFTPErrForArray(1, 2, "店舗単価適用区分2")
                    If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                        Exit Function
                    End If
                End If
            End If
        End If
    
        '店舗旧売価2の範囲チェック
        If IsNumeric(FtpData08.TOldUrika2) = True And IsNumeric(FtpData08.TOldTankaKbn2) = True Then
            If CCur(FtpData08.TOldUrika2) <= 0 Then
                '発注ｺﾝﾄﾛｰﾙにﾃﾞｰﾀ有の場合、0円OKとする
                If CInt(FtpData08.TOldTankaKbn2) = 2 And FtpData01.SyokutiKbn = "0" And agMHacchuCtrlFlg = 0 Then '固定単価時のみ0チェック
                    '店舗旧単価適用区分2が「2:金額」且つ、諸口区分が「0:一般」且つ、M_発注ｺﾝﾄﾛｰﾙが存在しないの場合
                    Call afSetFTPErrForArray(1, 19, "店舗単価2")
                    If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                        Exit Function
                    End If
                Else
                    If CCur(FtpData08.TOldUrika2) < 0 Then
                        '固定単価時もﾏｲﾅｽは不可
                        Call afSetFTPErrForArray(1, 2, "店舗単価2")
                        If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                            Exit Function
                        End If
                    End If
                End If
            End If
        End If
        
'       本部新売価2
        If CCur(FtpData01.Tankabi) <> 0 And CCur(FtpData01.Tankabi) <> 99999999 Then
            '新単価開始日に設定がある場合
            If Trim(FtpData08.HNewUrika2) = "" Then
                Call afSetFTPErrForArray(1, 3, "本部新単価2")
                If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                    Exit Function
                End If
            Else
                If IsNumeric(FtpData08.HNewUrika2) = False Then
                    Call afSetFTPErrForArray(1, 1, "本部新単価2")
                    If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                        Exit Function
                    End If
                Else
                    If IsNumeric(FtpData01.SyokutiKbn) Then
                        If CInt(FtpData01.SyokutiKbn) = 1 Then
                            '諸口の場合(単価=0のみ）
                            If CCur(FtpData08.HNewUrika2) <> 0 Then
                                Call afSetFTPErrForArray(1, 20, "（本部新単価2）")
                                If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                                    Exit Function
                                End If
                            End If
                        Else
                            '発注ｺﾝﾄﾛｰﾙ無しの場合、0円単価は不可
                            If CInt(FtpData01.SoubahinKbn) <> 2 And CCur(FtpData08.HNewUrika2) <= 0 _
                                And CCur(FtpData01.Tankabi) <> 0 And CCur(FtpData01.Tankabi) <> 99999999 And agMHacchuCtrlFlg = 0 Then
                                '通常品、相場品(通常)の場合
                                Call afSetFTPErrForArray(1, 18, "本部新単価2")
                                If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                                    Exit Function
                                End If
                            ElseIf (CInt(FtpData01.SoubahinKbn) = 2 And CCur(FtpData08.HNewUrika2) < 0 _
                                And CCur(FtpData01.Tankabi) <> 0 And CCur(FtpData01.Tankabi) <> 99999999) Or _
                                (CInt(FtpData01.SoubahinKbn) <> 2 And CCur(FtpData08.HNewUrika2) < 0 _
                                And CCur(FtpData01.Tankabi) <> 0 And CCur(FtpData01.Tankabi) <> 99999999 And agMHacchuCtrlFlg > 0) Then
                                '相場品 もしくは、相場品以外で発注ｺﾝﾄﾛｰﾙﾃﾞｰﾀ有の場合、ﾏｲﾅｽ単価は不可（0円はOKとする）
                                Call afSetFTPErrForArray(1, 2, "本部新単価2")
                                If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                                    Exit Function
                                End If
                            End If
                        End If
                    End If
                End If
            End If
        Else
            If Trim(FtpData08.HNewUrika2) = "" Then
                FtpData08.HNewUrika2 = 0        '空白はOKとし、既定値0をセット
            End If
        End If
        
'       店舗新売価2
        If CCur(FtpData01.Tankabi) <> 0 And CCur(FtpData01.Tankabi) <> 99999999 Then
            '新単価開始日に設定がある場合
            If Trim(FtpData08.TNewUrika2) = "" Then
                Call afSetFTPErrForArray(1, 3, "店舗新単価2")
                If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                    Exit Function
                End If
            Else
                If IsNumeric(FtpData08.TNewUrika2) = False Then
                    Call afSetFTPErrForArray(1, 1, "店舗新単価2")
                    If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                        Exit Function
                    End If
                Else
                    If IsNumeric(FtpData01.SyokutiKbn) Then
                        If CInt(FtpData01.SyokutiKbn) = 1 Then
                             '諸口の場合(単価=0のみ）
                             If CCur(FtpData08.TNewUrika2) <> 0 Then
                                Call afSetFTPErrForArray(1, 20, "（店舗新単価2）")
                                If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                                    Exit Function
                                End If
                             End If
                        End If
                    End If
                End If
            End If
        Else
            If Trim(FtpData08.TNewUrika2) = "" Then
                FtpData08.TNewUrika2 = 0        '空白はOKとし、既定値0をセット
            End If
        End If
        
'       店舗新単価適用区分2
        If Trim(FtpData08.TNewTankaKbn2) = "" Then
            FtpData08.TNewTankaKbn2 = 2        '空白はOKとし、既定値2をセット
        Else
            If IsNumeric(FtpData08.TNewTankaKbn2) = False Then
                Call afSetFTPErrForArray(1, 1, "店舗新単価適用区分2")
                If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                    Exit Function
                End If
            Else
                If FtpData08.TNewTankaKbn2 <> 0 And FtpData08.TNewTankaKbn2 <> 1 And FtpData08.TNewTankaKbn2 <> 2 Then
                    Call afSetFTPErrForArray(1, 2, "店舗新単価適用区分2")
                    If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                        Exit Function
                    End If
                End If
            End If
        End If
        
        '店舗新売価2の範囲チェック
        If IsNumeric(FtpData08.TNewUrika2) = True And IsNumeric(FtpData01.Tankabi) = True Then
            If CCur(FtpData08.TNewUrika2) <= 0 And CCur(FtpData01.Tankabi) <> 0 And CCur(FtpData01.Tankabi) <> 99999999 Then
                '発注ｺﾝﾄﾛｰﾙにﾃﾞｰﾀ有の場合、0円OKとする
                If CInt(FtpData08.TNewTankaKbn2) = 2 And FtpData01.SyokutiKbn = "0" And agMHacchuCtrlFlg = 0 Then '固定単価時のみ0チェック
                    '店舗新単価適用区分2が「2:金額」且つ、諸口区分が「0:一般」且つ、M_発注ｺﾝﾄﾛｰﾙが存在しない場合
                    Call afSetFTPErrForArray(1, 19, "店舗新単価2")
                    If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                        Exit Function
                    End If
                Else
                    If CCur(FtpData08.TNewUrika2) < 0 Then
                        '固定単価時もﾏｲﾅｽは不可
                        Call afSetFTPErrForArray(1, 2, "店舗新単価2")
                        If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                            Exit Function
                        End If
                    End If
                End If
            End If
        End If
        
'       発注入数2
        If IsNumeric(FtpData08.HacyuIri2) = False Then
            Call afSetFTPErrForArray(1, 1, "発注入数2")
            If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                Exit Function
            End If
        Else
            If CCur(FtpData08.HacyuIri2) <= 0 Then
                Call afSetFTPErrForArray(1, 2, "発注入数2")
                If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                    Exit Function
                End If
            End If
        End If
        
'       発注単位2
        If afIsNumeric(FtpData08.HacyuTan2) = False Then
            Call afSetFTPErrForArray(1, 1, "発注単位2")
            If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                Exit Function
            End If
        Else
            'M_単位存在チェック
            pTBLName = "M_単位"
            pItemName = "単位CD"
            pWhereCnd = "単位CD = " & FtpData08.HacyuTan2
    
            If cDaoGetData(pTBLName, pItemName, pWhereCnd) = False Then
                Call afSetFTPErrForArray(1, 22, "発注単位2コード")
                If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                    Exit Function
                End If
            End If
        End If
    End If
    
    If FtpData08.ShiyoKbn3ka = 1 Then
        '3価使用区分が「1:使用する」の場合
'       本部旧売価3
        If Trim(FtpData08.HOldUrika3) = "" Then
            Call afSetFTPErrForArray(1, 3, "本部単価3")
            If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                Exit Function
            End If
        Else
            If IsNumeric(FtpData08.HOldUrika3) = False Then
                Call afSetFTPErrForArray(1, 1, "本部単価3")
                If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                    Exit Function
                End If
            Else
                If IsNumeric(FtpData01.SoubahinKbn) Then
                    If IsNumeric(FtpData01.SyokutiKbn) Then
                        If CInt(FtpData01.SyokutiKbn) = 1 Then
                            '諸口の場合(単価=0のみ）
                            If CCur(FtpData08.HOldUrika3) <> 0 Then
                                Call afSetFTPErrForArray(1, 20, "（本部単価3）")
                                If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                                    Exit Function
                                End If
                            End If
                        Else
                            '発注ｺﾝﾄﾛｰﾙ無しの場合、0円単価は不可のまま
                            If CInt(FtpData01.SoubahinKbn) <> 2 And CCur(FtpData08.HOldUrika3) <= 0 And agMHacchuCtrlFlg = 0 Then
                                '通常品、相場品(通常)の場合
                                Call afSetFTPErrForArray(1, 18, "本部単価3")
                                If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                                    Exit Function
                                End If
                            
                             ElseIf (CInt(FtpData01.SoubahinKbn) = 2 And CCur(FtpData08.HOldUrika3) < 0) Or _
                                    (CInt(FtpData01.SoubahinKbn) <> 2 And CCur(FtpData08.HOldUrika3) < 0 And agMHacchuCtrlFlg > 0) Then
                                '相場品 もしくは、相場品以外で発注ｺﾝﾄﾛｰﾙﾃﾞｰﾀ有の場合、ﾏｲﾅｽ単価は不可（0円はOKとする）
                                Call afSetFTPErrForArray(1, 2, "本部単価3")
                                If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                                    Exit Function
                                End If
        
                            End If
                        End If
                    End If
                End If
            End If
        End If
        
'       店舗旧売価3
        If Trim(FtpData08.TOldUrika3) = "" Then
            Call afSetFTPErrForArray(1, 3, "店舗単価3")
            If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                Exit Function
            End If
        Else
            If IsNumeric(FtpData08.TOldUrika3) = False Then
                Call afSetFTPErrForArray(1, 1, "店舗単価3")
                If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                    Exit Function
                End If
            Else
                If IsNumeric(FtpData01.SyokutiKbn) Then
                    If CInt(FtpData01.SyokutiKbn) = 1 Then
                        '諸口の場合(単価=0のみ）
                        If CCur(FtpData08.TOldUrika3) <> 0 Then
                            Call afSetFTPErrForArray(1, 20, "（店舗単価3）")
                            If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                                Exit Function
                            End If
        
                        End If
                    End If
                End If
            End If
        End If
        
'       店舗旧単価適用区分3
        If Trim(FtpData08.TOldTankaKbn3) = "" Then
            FtpData08.TOldTankaKbn3 = 2     '空白はOKとし、既定値2をセット
        Else
            If IsNumeric(FtpData08.TOldTankaKbn3) = False Then
                Call afSetFTPErrForArray(1, 1, "店舗単価適用区分3")
                If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                    Exit Function
                End If
            Else
                If FtpData08.TOldTankaKbn3 <> 0 And FtpData08.TOldTankaKbn3 <> 1 And FtpData08.TOldTankaKbn3 <> 2 Then
                    Call afSetFTPErrForArray(1, 2, "店舗単価適用区分3")
                    If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                        Exit Function
                    End If
                End If
            End If
        End If
        
        '店舗旧売価3の範囲チェック
        If IsNumeric(FtpData08.TOldUrika3) = True And IsNumeric(FtpData08.TOldTankaKbn3) Then
            If CCur(FtpData08.TOldUrika3) <= 0 Then
                '発注ｺﾝﾄﾛｰﾙにﾃﾞｰﾀ有の場合、0円OKとする
                If CInt(FtpData08.TOldTankaKbn3) = 2 And FtpData01.SyokutiKbn = "0" And agMHacchuCtrlFlg = 0 Then '固定単価時のみ0チェック
                    '店舗旧単価適用区分3が「2:金額」且つ、諸口区分が「0:一般」且つ、M_発注ｺﾝﾄﾛｰﾙが存在しないの場合
                    Call afSetFTPErrForArray(1, 19, "店舗単価3")
                    If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                        Exit Function
                    End If
                Else
                    If CCur(FtpData08.TOldUrika3) < 0 Then
                        '固定単価時もﾏｲﾅｽは不可
                        Call afSetFTPErrForArray(1, 2, "店舗単価3")
                        If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                            Exit Function
                        End If
                    End If
                End If
            End If
        End If
        
'       本部新売価3
        If CCur(FtpData01.Tankabi) <> 0 And CCur(FtpData01.Tankabi) <> 99999999 Then
            '新単価開始日に設定がある場合
            If Trim(FtpData08.HNewUrika3) = "" Then
                Call afSetFTPErrForArray(1, 3, "本部新単価3")
                If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                    Exit Function
                End If
            Else
                If IsNumeric(FtpData08.HNewUrika3) = False Then
                    Call afSetFTPErrForArray(1, 1, "本部新単価3")
                    If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                        Exit Function
                    End If
                Else
                    If IsNumeric(FtpData01.SyokutiKbn) Then
                        If CInt(FtpData01.SyokutiKbn) = 1 Then
                            '諸口の場合(単価=0のみ）
                            If CCur(FtpData08.HNewUrika3) <> 0 Then
                                Call afSetFTPErrForArray(1, 20, "（本部新単価3）")
                                If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                                    Exit Function
                                End If
                            End If
                        Else
                            '発注ｺﾝﾄﾛｰﾙ無しの場合、0円単価は不可
                            If CInt(FtpData01.SoubahinKbn) <> 2 And CCur(FtpData08.HNewUrika3) <= 0 _
                                And CCur(FtpData01.Tankabi) <> 0 And CCur(FtpData01.Tankabi) <> 99999999 And agMHacchuCtrlFlg = 0 Then
                                '通常品、相場品(通常)の場合
                                Call afSetFTPErrForArray(1, 18, "本部新単価3")
                                If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                                    Exit Function
                                End If
                            ElseIf (CInt(FtpData01.SoubahinKbn) = 2 And CCur(FtpData08.HNewUrika3) < 0 _
                                And CCur(FtpData01.Tankabi) <> 0 And CCur(FtpData01.Tankabi) <> 99999999) Or _
                                (CInt(FtpData01.SoubahinKbn) <> 2 And CCur(FtpData08.HNewUrika3) < 0 _
                                And CCur(FtpData01.Tankabi) <> 0 And CCur(FtpData01.Tankabi) <> 99999999 And agMHacchuCtrlFlg > 0) Then
                                '相場品 もしくは、相場品以外で発注ｺﾝﾄﾛｰﾙﾃﾞｰﾀ有の場合、ﾏｲﾅｽ単価は不可（0円はOKとする）
                                Call afSetFTPErrForArray(1, 2, "本部新単価3")
                                If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                                    Exit Function
                                End If
                            End If
                        End If
                    End If
                End If
            End If
        Else
            If Trim(FtpData08.HNewUrika3) = "" Then
                FtpData08.HNewUrika3 = 0        '空白はOKとし、既定値0をセット
            End If
        End If
        
'       店舗新売価3
        If CCur(FtpData01.Tankabi) <> 0 And CCur(FtpData01.Tankabi) <> 99999999 Then
            '新単価開始日に設定がある場合
            If Trim(FtpData08.TNewUrika3) = "" Then
                Call afSetFTPErrForArray(1, 3, "店舗新単価3")
                If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                    Exit Function
                End If
            Else
                If IsNumeric(FtpData08.TNewUrika3) = False Then
                    Call afSetFTPErrForArray(1, 1, "店舗新単価3")
                    If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                        Exit Function
                    End If
            
                Else
                    If IsNumeric(FtpData01.SyokutiKbn) Then
                        If CInt(FtpData01.SyokutiKbn) = 1 Then
                             '諸口の場合(単価=0のみ）
                             If CCur(FtpData08.TNewUrika3) <> 0 Then
                                Call afSetFTPErrForArray(1, 20, "（店舗新単価3）")
                                If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                                    Exit Function
                                End If
                             End If
                        End If
                    End If
                End If
            End If
        Else
            If Trim(FtpData08.TNewUrika3) = "" Then
                FtpData08.TNewUrika3 = 0        '空白はOKとし、既定値0をセット
            End If
        End If
        
'       店舗新単価適用区分3
        If Trim(FtpData08.TNewTankaKbn3) = "" Then
            FtpData08.TNewTankaKbn3 = 3        '空白はOKとし、既定値2をセット
        Else
            If IsNumeric(FtpData08.TNewTankaKbn3) = False Then
                Call afSetFTPErrForArray(1, 1, "店舗新単価適用区分3")
                If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                    Exit Function
                End If
            Else
                If FtpData08.TNewTankaKbn3 <> 0 And FtpData08.TNewTankaKbn3 <> 1 And FtpData08.TNewTankaKbn3 <> 2 Then
                    Call afSetFTPErrForArray(1, 2, "店舗新単価適用区分3")
                    If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                        Exit Function
                    End If
                End If
            End If
        End If
        
        '店舗新売価3の範囲チェック
        If IsNumeric(FtpData08.TNewUrika3) = True And IsNumeric(FtpData01.Tankabi) = True Then
            If CCur(FtpData08.TNewUrika3) <= 0 And CCur(FtpData01.Tankabi) <> 0 And CCur(FtpData01.Tankabi) <> 99999999 Then
                '発注ｺﾝﾄﾛｰﾙにﾃﾞｰﾀ有の場合、0円OKとする
                If CInt(FtpData08.TNewTankaKbn3) = 2 And FtpData01.SyokutiKbn = "0" And agMHacchuCtrlFlg = 0 Then '固定単価時のみ0チェック
                    '店舗新単価適用区分3が「2:金額」且つ、諸口区分が「0:一般」且つ、M_発注ｺﾝﾄﾛｰﾙが存在しないの場合
                    Call afSetFTPErrForArray(1, 19, "店舗新単価3")
                    If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                        Exit Function
                    End If
                Else
                    If CCur(FtpData08.TNewUrika3) < 0 Then
                        '固定単価時もﾏｲﾅｽは不可
                        Call afSetFTPErrForArray(1, 2, "店舗新単価3")
                        If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                            Exit Function
                        End If
                    End If
                End If
            End If
        End If
        
'       発注入数3
        If IsNumeric(FtpData08.HacyuIri3) = False Then
            Call afSetFTPErrForArray(1, 1, "発注入数3")
            If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                Exit Function
            End If
        Else
            If CCur(FtpData08.HacyuIri3) <= 0 Then
                Call afSetFTPErrForArray(1, 2, "発注入数3")
                If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                    Exit Function
                End If
            End If
        End If
        
'       発注単位3
        If afIsNumeric(FtpData08.HacyuTan3) = False Then
            Call afSetFTPErrForArray(1, 1, "発注単位3")
            If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                Exit Function
            End If
        Else
            'M_単位存在チェック
            pTBLName = "M_単位"
            pItemName = "単位CD"
            pWhereCnd = "単位CD = " & FtpData08.HacyuTan3
    
            If cDaoGetData(pTBLName, pItemName, pWhereCnd) = False Then
                Call afSetFTPErrForArray(1, 22, "発注単位3コード")
                If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
                    Exit Function
                End If
            End If
        End If
    End If
    
    FtpChk08 = True

End Function
' add-end 2014/06/10

' add-sta 2014/06/10
Private Function FtpChk09()
'*****************************************************
'*  関数名　　:FtpChk09
'*  引数　　　:なし
'*  戻り値　　:なし
'*  機能概要　:ＦＴＰデータ０９のチェック
'*  備考　　　:
'*  更新履歴  : 2014/06/10 Rev14.6.10 新規作成 by 内田
'*          　: Rev 19.1.7　No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 川村
'*****************************************************
    
    FtpChk09 = False

    Call csPutLog("FtpChk09", "M09ﾁｪｯｸ", "gmp330", CInt(agLogFlg))

'   レコード区分
    If FtpData09.Kubun <> "M" Then
        Call afSetFTPErrForArray(0, 91, agInCnt & "行目で")
        Call afApendErrTable(ERR_MSG)
        Exit Function
    End If

'   データ種別
    If FtpData09.Syubetu <> "09" Then
        Call afSetFTPErrForArray(0, 91, agInCnt & "行目で")
        Call afApendErrTable(ERR_MSG)
        Exit Function
    End If
    
'   業者備考
    If Len(Replace(Replace(FtpData09.GyoshaBiko, "'", ""), """", "")) <> Len(FtpData09.GyoshaBiko) Then
        Call afSetFTPErrForArray(1, 29, "仕入先備考2")
        If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
            Exit Function
        End If
    End If

    FtpChk09 = True

End Function
' add-end 2014/06/10

' add-sta 2014/06/10
Private Function FtpChk10()
'*****************************************************
'*  関数名　　:FtpChk10
'*  引数　　　:なし
'*  戻り値　　:なし
'*  機能概要　:ＦＴＰデータ１０のチェック
'*  備考　　　:
'*  更新履歴  : 2014/06/10 Rev14.6.10 新規作成 by 内田
'*          　: Rev 19.1.7　No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 川村
'*****************************************************
    
    FtpChk10 = False

    Call csPutLog("FtpChk10", "M10ﾁｪｯｸ", "gmp330", CInt(agLogFlg))

'   レコード区分
    If FtpData10.Kubun <> "M" Then
        Call afSetFTPErrForArray(0, 91, agInCnt & "行目で")
        Call afApendErrTable(ERR_MSG)
        Exit Function
    End If

'   データ種別
    If FtpData10.Syubetu <> "10" Then
        Call afSetFTPErrForArray(0, 91, agInCnt & "行目で")
        Call afApendErrTable(ERR_MSG)
        Exit Function
    End If
    
'   業者備考
    If Len(Replace(Replace(FtpData10.GyoshaBiko, "'", ""), """", "")) <> Len(FtpData10.GyoshaBiko) Then
        Call afSetFTPErrForArray(1, 29, "仕入先備考3")
        If Not afApendErrTable("仕入先食材コード(" & FtpData01.GyousyaSCd & ") 企業コード(" & FtpData01.KigyouCd & ") " & ERR_MSG) Then
            Exit Function
        End If
    End If

    FtpChk10 = True

End Function
' add-end 2014/06/10

Private Function dataUpdProc()
'*****************************************************
'*  関数名　　:dataUpdProc
'*  引数　　　:なし
'*  戻り値　　:なし
'*  機能概要　:業者企業食材マスタの更新・追加を行う
'*  備考　　　:
'*  更新履歴　:           Ver 001 版数を001とする
'*  更新履歴　:2005/08/25 Ver 002 by toho大森　配送パターン・店舗単価区分対応
'*  更新履歴　:2009/10/05 Rev 9.10.5  by 大庭 商品情報管理区分追加
'*  更新履歴　:2011/01/19 Rev 11.1.19 by 西野 業者取扱開始日・業者取扱終了日追加対応
'*  更新履歴　:2014/01/29 Rev 14.1.29 by 吉村 No.13_001 新受発注システム プロシージャ[PM_業者企業食材_承認履歴_登録更新]の呼び出しを追加
'*  更新履歴  :2014/06/10 Rev 14.6.10 自動承認処理追加対応　by 内田
'*  更新履歴  : Rev 14.9.26 「商品情報管理更新権限区分」項目取得条件変更　by 末永
'*  更新履歴　:2014/10/15 Rev 14.10.15 承認済時の大分類CD=0許可対応 by 福岡
'*  更新履歴　:Rev 14.11.26 by tamura  業者食材マスタにのみ(企業食材マスタにはなく)存在する場合、大分類CD:0でも
'                                      企業食材マスタが登録出来てしまうバグ修正
'*  更新履歴　:2014/12/3 Rev 14.12.3 通知を行わない前提条件に承認済であることを追加 by 福岡
'*            :Rev 16.12.9  業者委任が『可』の設定時、業者が変更不可の項目が企業から変更されても、申請の際未承認になる不具合修正 by 力久
'*           ：Rev 17.3.22  備考がNULL→空文字、または温度帯がNULL→0となる場合は変更扱いとならないよう修正 by 末永
'*            :Rev 19.1.7　No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 川村
'*            :Rev 20.4.27  No.126 FTP連携時の仕入先食材コード上書き対応（s-1046） by 川村
'*****************************************************
    Dim xRs As New Recordset
    Dim xSyounin As Integer
    Dim xKoushinFlg As Integer
    Dim xResult As Integer
    Dim xTempTbl() As String
    Dim xNow As String
    Dim xActionType As Integer
    Dim xShokuzaiId As Long
    Dim xError As Integer
    Dim xTemp As Variant
    
    Const COL_HANEI As Integer = 0              '企業反映日付
    Const COL_SOUBA As Integer = 1              '相場品区分
    Const COL_HAN_SEIHIN_KBN As Integer = 2     '半製品区分
    Const COL_K_SYOKU As Integer = 3            'K_企業食材名称
    Const COL_K_DAI As Integer = 4              'K_大分類CD
    Const COL_K_SYOKUKANA As Integer = 5        'K_企業食材ｶﾅ名称
    Const COL_K_CHU As Integer = 6              'K_中分類CD
    Const COL_KIGYOM As Integer = 7             '企業食材.企業CD as 企業企業CD
    Const COL_CHIKUM As Integer = 8             'M_食材地区単価.企業CD as 地区企業CD
    Const COL_TENPOM As Integer = 9             'M_食材店舗単価.企業CD as 店舗企業CD
    Const COL_G_SYOKU As Integer = 10           'G_企業食材名称
    Const COL_G_SYOKUKANA As Integer = 11       'G_企業食材ｶﾅ名称
    Const COL_G_DAI As Integer = 12             'G_大分類CD
    Const COL_G_CHU As Integer = 13             'G_中分類CD
    Const COL_FLG As Integer = 14               '更新ﾌﾗｸﾞ
    Const COL_HATTYU As Integer = 15            '発注単位
    Const COL_TANKA As Integer = 16             '単価単位
    Const COL_TORIKAISI As Integer = 17         '取扱開始日
    Const COL_TORIEND As Integer = 18           '取扱終了日
    Const COL_SHOKUZAIID As Integer = 19        '食材ID
' add-sta 2014/06/10
    Const COL_GYOSYA_SYOKU As Integer = 20      '業者食材名称
    Const COL_GYOSYA_SYOKU_KANA As Integer = 21 '業者食材ｶﾅ名称
    Const COL_KIKAKU As Integer = 22            '規格
    Const COL_KIKAKU_KANA As Integer = 23       '規格ｶﾅ名称
    Const COL_HAISO_PTN As Integer = 24         '配送ﾊﾟﾀｰﾝCD
    Const COL_URI_UPD_FLG As Integer = 25       '売価更新ﾌﾗｸﾞ
' add-sta 2014/08/11
    Const COL_NORMAL_UPD_FLG As Integer = 26    '通常品更新ﾌﾗｸﾞ
' add-end 2014/08/11
    
    Const COL_SYONIN_STATUS As Integer = 27 '承認ステータス
    Const COL_KIGYO_UPD_FLG As Integer = 28 '企業更新ﾌﾗｸﾞ
    
    Dim xIdx As Integer
    Dim xTempHaisoPtn As Variant
    Dim xTempTbl_MKS() As String
    Dim xOldGyosyaCD As Variant
    Dim xNewGyosyaCD As Variant
    Dim xMGyosyaUpdFlg As Integer   'M_業者企業食材更新フラグ
    Dim xMKigyoUpdFlg As Integer    'M_企業食材更新フラグ
    Dim xJidoShoninFlg As Boolean   '自動承認ﾌﾗｸﾞ
    Dim xUpdateFlg  As Boolean
    Dim xNkaUriUpdFlg As Boolean
    Dim xNkaUseFlg As Boolean
    Dim xCnt As Integer
    Dim xTuikaHaisoUpdFlg As Boolean
    Dim xWkToribiFrom As String
    
    Dim xTempTbl_ID() As String
    Dim xLinked As Boolean
    
    Dim xTemp_Tbl_Tanka() As String
    
    xActionType = 0
    xJidoShoninFlg = False
    xNkaUriUpdFlg = False
    xUpdateFlg = False
    xMGyosyaUpdFlg = 0
    xMKigyoUpdFlg = 0
' add-end 2014/06/10

    Dim xLastUpdateDate As String   '最終更新日付
    xLastUpdateDate = Format(Now, "YYYY/MM/DD HH:NN:SS")
    
    dataUpdProc = False

    Call csPutLog("dataUpdProc", "ﾃﾞｰﾀ登録【" & FtpData01.GyousyaSCd & "】", "gmp330", CInt(agLogFlg))

    xSyounin = 0

    On Error GoTo ErrordataUpdProc

    dbSQL = " SELECT"
    dbSQL = dbSQL & " M_業者企業食材.企業反映日付"
    dbSQL = dbSQL & ",M_業者企業食材.相場品区分"
    dbSQL = dbSQL & ",現食材.半製品区分"
    dbSQL = dbSQL & ",現食材.企業食材名称 AS K_企業食材名称"
    dbSQL = dbSQL & ",現食材.大分類CD AS K_大分類CD"
    dbSQL = dbSQL & ",現食材.企業食材ｶﾅ名称 AS K_企業食材ｶﾅ名称"
    dbSQL = dbSQL & ",現食材.中分類CD AS K_中分類CD"
    dbSQL = dbSQL & ",企業食材.企業CD as 企業企業CD"
    dbSQL = dbSQL & ",M_食材地区単価.企業CD as 地区企業CD"
    dbSQL = dbSQL & ",M_食材店舗単価.企業CD as 店舗企業CD"
' upd-sta 2014/08/11
'    dbSQL = dbSQL & ",CASE WHEN 業者委任ﾌﾗｸﾞ=0 THEN 現食材.企業食材名称 ELSE '" & Trim(FtpData03.KSyokuNm) & "' END AS G_企業食材名称"
'    dbSQL = dbSQL & ",CASE WHEN 業者委任ﾌﾗｸﾞ=0 THEN 現食材.企業食材ｶﾅ名称 ELSE '" & Trim(FtpData03.KSyokuNmk) & "' END AS G_企業食材ｶﾅ名称"
'    dbSQL = dbSQL & ",CASE WHEN 業者委任ﾌﾗｸﾞ=0 THEN 現食材.大分類CD ELSE " & FtpData03.Daibunrui & " END AS G_大分類CD"
'    dbSQL = dbSQL & ",CASE WHEN 業者委任ﾌﾗｸﾞ=0 THEN 現食材.中分類CD ELSE " & FtpData03.Chubunrui & " END AS G_中分類CD "
    dbSQL = dbSQL & ",CASE WHEN 業者委任ﾌﾗｸﾞ=0 AND 現食材.企業食材名称 IS NOT NULL THEN 現食材.企業食材名称 ELSE '" & Trim(FtpData03.KSyokuNm) & "' END AS G_企業食材名称"
    dbSQL = dbSQL & ",CASE WHEN 業者委任ﾌﾗｸﾞ=0 AND 現食材.企業食材ｶﾅ名称 IS NOT NULL THEN 現食材.企業食材ｶﾅ名称 ELSE '" & Trim(FtpData03.KSyokuNmk) & "' END AS G_企業食材ｶﾅ名称"
    dbSQL = dbSQL & ",CASE WHEN 業者委任ﾌﾗｸﾞ=0 AND 現食材.大分類CD IS NOT NULL THEN 現食材.大分類CD ELSE " & FtpData03.Daibunrui & " END AS G_大分類CD"
    dbSQL = dbSQL & ",CASE WHEN 業者委任ﾌﾗｸﾞ=0 AND 現食材.中分類CD IS NOT NULL THEN 現食材.中分類CD ELSE " & FtpData03.Chubunrui & " END AS G_中分類CD "
' upd-end 2014/08/11
    '--------------------------更新チェック開始--------------------
    dbSQL = dbSQL & ",CASE WHEN  "
    dbSQL = dbSQL & " M_業者企業食材.企業食材CD = '" & Trim(FtpData01.KigyouSCd) & "' "
    dbSQL = dbSQL & " AND M_業者企業食材.業者食材名称 = '" & Trim(FtpData02.GSyokuNm) & "' "
    dbSQL = dbSQL & " AND M_業者企業食材.業者食材ｶﾅ名称 = '" & Trim(FtpData02.GSyokuNmk) & "' "
    If agGyosyaIninFlg = 1 Then
        dbSQL = dbSQL & " AND M_業者企業食材.企業食材名称 = '" & Trim(FtpData03.KSyokuNm) & "' "
        dbSQL = dbSQL & " AND M_業者企業食材.企業食材ｶﾅ名称 = '" & Trim(FtpData03.KSyokuNmk) & "' "
    End If
' edit-sta 2014/06/10
    If agKikakuUpdFlg <> 1 Then     '企業に規格を委任している場合は更新しない
        dbSQL = dbSQL & " AND 規格 = '" & Trim(FtpData02.Kikaku) & "' "
        dbSQL = dbSQL & " AND M_業者企業食材.規格ｶﾅ名称 = '" & Trim(FtpData02.KikakuNmk) & "' "
    End If
' edit-end 2014/06/10
    If agGyosyaIninFlg = 1 Then
' Add -S- Rev 14.10.15
        If CInt(FtpData03.Daibunrui) <> 0 Then
' Add -E- Rev 14.10.15
            dbSQL = dbSQL & " AND M_業者企業食材.大分類CD = " & FtpData03.Daibunrui & " "
' Add -S- Rev 14.10.15
        End If
' Add -E- Rev 14.10.15
        dbSQL = dbSQL & " AND M_業者企業食材.中分類CD = " & FtpData03.Chubunrui & " "
    End If
    dbSQL = dbSQL & " AND M_業者企業食材.業者取扱開始日 = '" & Left(FtpData01.ToribiFrom, 4) & "/" & Mid(FtpData01.ToribiFrom, 5, 2) & "/" & Right(FtpData01.ToribiFrom, 2) & "' "
    dbSQL = dbSQL & " AND M_業者企業食材.業者取扱終了日 = '" & Left(FtpData01.ToribiTo, 4) & "/" & Mid(FtpData01.ToribiTo, 5, 2) & "/" & Right(FtpData01.ToribiTo, 2) & "' "
    dbSQL = dbSQL & " AND M_業者企業食材.業者新単価開始日 = '" & Left(FtpData01.Tankabi, 4) & "/" & Mid(FtpData01.Tankabi, 5, 2) & "/" & Right(FtpData01.Tankabi, 2) & "' "
    dbSQL = dbSQL & " AND M_業者企業食材.業者本部旧売価 = " & CCur(FtpData01.HOldUrika) / 100 & " "
    dbSQL = dbSQL & " AND M_業者企業食材.業者本部新売価 = " & CCur(FtpData01.HNewUrika) / 100 & " "
    dbSQL = dbSQL & " AND M_業者企業食材.業者店舗旧売価 = " & CCur(FtpData01.TOldUrika) / 100 & " "
    dbSQL = dbSQL & " AND M_業者企業食材.業者店舗新売価 = " & CCur(FtpData01.TNewUrika) / 100 & " "
    dbSQL = dbSQL & " AND M_業者企業食材.業者店舗旧単価適用区分 = " & FtpData03.TenKTanKbn & " "
    dbSQL = dbSQL & " AND M_業者企業食材.業者店舗新単価適用区分 = " & FtpData03.TenSTanKbn & " "
    dbSQL = dbSQL & " AND M_業者企業食材.業者単価単位 = " & FtpData01.TankaTani & " "
    dbSQL = dbSQL & " AND M_業者企業食材.業者発注入数 = " & CCur(FtpData01.HacyuIri) / 1000 & " "
    dbSQL = dbSQL & " AND M_業者企業食材.業者発注単位 = " & FtpData01.HacyuTan & " "
    dbSQL = dbSQL & " AND M_業者企業食材.業者消費税区分 = " & FtpData01.Szeikubun & " "
    dbSQL = dbSQL & " AND M_業者企業食材.業者発注区分 = " & FtpData01.Hacyukubun & " "
    dbSQL = dbSQL & " AND M_業者企業食材.業者物流区分 = " & FtpData01.Buturyukbn & " "
    dbSQL = dbSQL & " AND M_業者企業食材.諸口区分 = " & FtpData01.SyokutiKbn & " "
    dbSQL = dbSQL & " AND M_業者企業食材.業者相場品区分 = " & FtpData01.SoubahinKbn & " "
    dbSQL = dbSQL & " AND M_業者企業食材.配送ﾊﾟﾀｰﾝCD = " & FtpData03.HaisoPtnCd & ""
    If agRuleData.ShohinInfoKengenKbn <> 1 Then
        dbSQL = dbSQL & " AND M_業者企業食材.商品情報管理区分 = " & FtpData03.FDBUseKbn & ""
    End If
' add-sta 2014/06/10
    dbSQL = dbSQL & " AND M_業者企業食材.業者小数発注 = " & FtpData03.ShosuHacchu & " "
    dbSQL = dbSQL & " AND ISNULL(M_業者企業食材.業者備考, '') = '" & Trim(FtpData07.GyoshaBiko) & "' "
    dbSQL = dbSQL & " AND ISNULL(M_業者企業食材.温度帯, 0) = " & FtpData03.OndoTai & " "
    If Trim(FtpData02.FuteikanTargetKubun) <> "" Then
        '省略時、更新対象外
        dbSQL = dbSQL & " AND M_業者企業食材.不定貫対象区分 = " & CCur(FtpData02.FuteikanTargetKubun) & " "
    End If
    If Trim(FtpData02.DenpyoMeisaiInputTargetKubun) <> "" Then
        '省略時、更新対象外
        dbSQL = dbSQL & " AND M_業者企業食材.伝票明細入力対象区分 = " & CCur(FtpData02.DenpyoMeisaiInputTargetKubun) & " "
    End If
    If Trim(FtpData01.TaxRateKubun) <> "" Then
        '省略時、更新対象外
        dbSQL = dbSQL & " AND M_業者企業食材.消費税率区分 =" & CCur(FtpData01.TaxRateKubun) & " "
    End If
    dbSQL = dbSQL & " AND CASE WHEN M_業者企業食材.業者新消費税区分開始日 IS NULL "
    dbSQL = dbSQL & "            OR M_業者企業食材.業者新消費税区分開始日 = '' "
    dbSQL = dbSQL & "          THEN '9999/99/99'"
    dbSQL = dbSQL & "          ELSE M_業者企業食材.業者新消費税区分開始日 "
    dbSQL = dbSQL & "     END = '" & Left(FtpData07.NewTaxKubunBeginDate, 4) & "/" & Mid(FtpData07.NewTaxKubunBeginDate, 5, 2) & "/" & Right(FtpData07.NewTaxKubunBeginDate, 2) & "' "
    If Trim(FtpData07.NewTaxKubun) <> "" Then
        '省略時、更新対象外
        dbSQL = dbSQL & " AND M_業者企業食材.業者新消費税区分 = " & FtpData07.NewTaxKubun & " "
    End If
    dbSQL = dbSQL & " AND M_業者企業食材.食材承認ルートCD = " & CCur(FtpData03.ShokuzaiShoninRouteCode) & " "
' add-end 2014/06/10
    dbSQL = dbSQL & " AND M_業者企業食材.企業更新ﾌﾗｸﾞ = 0 "
    dbSQL = dbSQL & " THEN 0 ELSE 1 END AS 更新ﾌﾗｸﾞ"
    '--------------------------更新チェック終了--------------------
    
    dbSQL = dbSQL & ",M_業者企業食材.発注単位"
    dbSQL = dbSQL & ",M_業者企業食材.単価単位"
    dbSQL = dbSQL & ",M_業者企業食材.取扱開始日"
    dbSQL = dbSQL & ",M_業者企業食材.取扱終了日"
    dbSQL = dbSQL & ",M_業者企業食材.食材ID"
' add-sta 2014/06/10
    dbSQL = dbSQL & ",M_業者企業食材.業者食材名称"
    dbSQL = dbSQL & ",M_業者企業食材.業者食材ｶﾅ名称"
    dbSQL = dbSQL & ",M_業者企業食材.規格"
    dbSQL = dbSQL & ",M_業者企業食材.規格ｶﾅ名称"
    dbSQL = dbSQL & ",M_業者企業食材.配送ﾊﾟﾀｰﾝCD"
    
    '--------------------------売価更新チェック開始--------------------
    dbSQL = dbSQL & ",CASE WHEN  "
    dbSQL = dbSQL & "     M_業者企業食材.新単価開始日 = '" & Left(FtpData01.Tankabi, 4) & "/" & Mid(FtpData01.Tankabi, 5, 2) & "/" & Right(FtpData01.Tankabi, 2) & "' "
    dbSQL = dbSQL & " AND M_業者企業食材.本部旧売価 = " & CCur(FtpData01.HOldUrika) / 100 & " "
    dbSQL = dbSQL & " AND M_業者企業食材.本部新売価 = " & CCur(FtpData01.HNewUrika) / 100 & " "
    dbSQL = dbSQL & " AND M_業者企業食材.店舗旧売価 = " & CCur(FtpData01.TOldUrika) / 100 & " "
    dbSQL = dbSQL & " AND M_業者企業食材.店舗新売価 = " & CCur(FtpData01.TNewUrika) / 100 & " "
    dbSQL = dbSQL & " AND M_業者企業食材.発注入数 = " & CCur(FtpData01.HacyuIri) / 1000 & " "
    dbSQL = dbSQL & " AND M_業者企業食材.消費税区分 = " & CCur(FtpData01.Szeikubun) & " "
    dbSQL = dbSQL & " AND M_業者企業食材.発注区分 = " & CCur(FtpData01.Hacyukubun) & " "
    dbSQL = dbSQL & " AND M_業者企業食材.物流区分 = " & CCur(FtpData01.Buturyukbn) & " "
    dbSQL = dbSQL & " AND M_業者企業食材.店舗旧単価適用区分 = " & CCur(FtpData03.TenKTanKbn) & " "
    dbSQL = dbSQL & " AND M_業者企業食材.店舗新単価適用区分 = " & CCur(FtpData03.TenSTanKbn) & " "
    If Not (agKikakuUpdFlg = 1 And CLng(FtpData01.HacyuTan) = 9999) Then
        dbSQL = dbSQL & " AND M_業者企業食材.発注単位 = " & FtpData01.HacyuTan & " "
    End If
    If Not (agKikakuUpdFlg = 1 And CLng(FtpData01.TankaTani) = 9999) Then
        dbSQL = dbSQL & " AND M_業者企業食材.単価単位 = " & FtpData01.TankaTani & " "
    End If
    dbSQL = dbSQL & " AND CASE WHEN M_業者企業食材.新消費税区分開始日 IS NULL "
    dbSQL = dbSQL & "            OR M_業者企業食材.新消費税区分開始日 = '' "
    dbSQL = dbSQL & "          THEN '9999/99/99'"
    dbSQL = dbSQL & "          ELSE M_業者企業食材.新消費税区分開始日 "
    dbSQL = dbSQL & "     END = '" & Left(FtpData07.NewTaxKubunBeginDate, 4) & "/" & Mid(FtpData07.NewTaxKubunBeginDate, 5, 2) & "/" & Right(FtpData07.NewTaxKubunBeginDate, 2) & "' "
    If Trim(FtpData07.NewTaxKubun) <> "" Then
        '省略時、更新対象外
        dbSQL = dbSQL & " AND M_業者企業食材.新消費税区分 = " & FtpData07.NewTaxKubun & " "
    End If
    dbSQL = dbSQL & " THEN 0 ELSE 1 END AS 売価更新ﾌﾗｸﾞ"
    '--------------------------売価更新チェック終了--------------------
    
' add-end 2014/06/10
' add-sta 2014/08/11
    '--------------------------通常品更新チェック開始--------------------
    dbSQL = dbSQL & ",CASE WHEN  "
    dbSQL = dbSQL & " M_業者企業食材.相場品区分 = " & FtpData01.SoubahinKbn & " "
    dbSQL = dbSQL & " AND M_業者企業食材.単価単位 = " & FtpData01.TankaTani & " "
    dbSQL = dbSQL & " AND M_業者企業食材.発注入数 = " & CCur(FtpData01.HacyuIri) / 1000 & " "
    dbSQL = dbSQL & " AND M_業者企業食材.発注単位 = " & FtpData01.HacyuTan & " "
    dbSQL = dbSQL & " AND M_業者企業食材.消費税区分 = " & FtpData01.Szeikubun & " "
    dbSQL = dbSQL & " AND M_業者企業食材.発注区分 = " & FtpData01.Hacyukubun & " "
    If agGyosyaIninFlg = 1 Then
        dbSQL = dbSQL & " AND M_業者企業食材.企業食材名称 = '" & Trim(FtpData03.KSyokuNm) & "' "
        dbSQL = dbSQL & " AND M_業者企業食材.企業食材ｶﾅ名称 = '" & Trim(FtpData03.KSyokuNmk) & "' "
' Add -S- Rev 14.10.15
        If CInt(FtpData03.Daibunrui) <> 0 Then
' Add -E- Rev 14.10.15
            dbSQL = dbSQL & " AND M_業者企業食材.大分類CD = " & FtpData03.Daibunrui & " "
' Add -S- Rev 14.10.15
        End If
' Add -E- Rev 14.10.15
        dbSQL = dbSQL & " AND M_業者企業食材.中分類CD = " & FtpData03.Chubunrui & " "
    End If
    dbSQL = dbSQL & " AND M_業者企業食材.業者取扱開始日 = '" & Left(FtpData01.ToribiFrom, 4) & "/" & Mid(FtpData01.ToribiFrom, 5, 2) & "/" & Right(FtpData01.ToribiFrom, 2) & "' "
    dbSQL = dbSQL & " AND M_業者企業食材.業者取扱終了日 = '" & Left(FtpData01.ToribiTo, 4) & "/" & Mid(FtpData01.ToribiTo, 5, 2) & "/" & Right(FtpData01.ToribiTo, 2) & "' "
    dbSQL = dbSQL & " AND M_業者企業食材.業者新単価開始日 = '" & Left(FtpData01.Tankabi, 4) & "/" & Mid(FtpData01.Tankabi, 5, 2) & "/" & Right(FtpData01.Tankabi, 2) & "' "
    dbSQL = dbSQL & " AND M_業者企業食材.業者本部旧売価 = " & CCur(FtpData01.HOldUrika) / 100 & " "
    dbSQL = dbSQL & " AND M_業者企業食材.業者本部新売価 = " & CCur(FtpData01.HNewUrika) / 100 & " "
    dbSQL = dbSQL & " AND M_業者企業食材.業者店舗旧売価 = " & CCur(FtpData01.TOldUrika) / 100 & " "
    dbSQL = dbSQL & " AND M_業者企業食材.業者店舗新売価 = " & CCur(FtpData01.TNewUrika) / 100 & " "
    dbSQL = dbSQL & " AND M_業者企業食材.業者店舗旧単価適用区分 = '" & Trim(FtpData03.TenKTanKbn) & "' "
    dbSQL = dbSQL & " AND M_業者企業食材.業者店舗新単価適用区分 = " & FtpData03.TenSTanKbn & " "
    dbSQL = dbSQL & " AND M_業者企業食材.業者単価単位 = " & FtpData01.TankaTani & " "
    dbSQL = dbSQL & " AND M_業者企業食材.業者発注入数 = " & CCur(FtpData01.HacyuIri) / 1000 & " "
    dbSQL = dbSQL & " AND M_業者企業食材.業者発注単位 = " & FtpData01.HacyuTan & " "
    dbSQL = dbSQL & " AND M_業者企業食材.業者消費税区分 = " & FtpData01.Szeikubun & " "
    dbSQL = dbSQL & " AND M_業者企業食材.業者発注区分 = " & FtpData01.Hacyukubun & " "
    dbSQL = dbSQL & " AND M_業者企業食材.業者物流区分 = " & FtpData01.Buturyukbn & " "
    dbSQL = dbSQL & " AND M_業者企業食材.諸口区分 = " & FtpData01.SyokutiKbn & " "
    dbSQL = dbSQL & " AND M_業者企業食材.業者相場品区分 = " & FtpData01.SoubahinKbn & " "
    If agRuleData.ShohinInfoKengenKbn <> 1 Then
        dbSQL = dbSQL & " AND M_業者企業食材.商品情報管理区分 = " & FtpData03.FDBUseKbn & ""
    End If
    dbSQL = dbSQL & " AND M_業者企業食材.業者小数発注 = " & FtpData03.ShosuHacchu & " "
    dbSQL = dbSQL & " AND ISNULL(M_業者企業食材.業者備考, '') = '" & Trim(FtpData07.GyoshaBiko) & "' "
    
    dbSQL = dbSQL & " AND CASE WHEN M_業者企業食材.業者新消費税区分開始日 IS NULL "
    dbSQL = dbSQL & "            OR M_業者企業食材.業者新消費税区分開始日 = '' "
    dbSQL = dbSQL & "          THEN '9999/99/99'"
    dbSQL = dbSQL & "          ELSE M_業者企業食材.業者新消費税区分開始日 "
    dbSQL = dbSQL & "     END = '" & Left(FtpData07.NewTaxKubunBeginDate, 4) & "/" & Mid(FtpData07.NewTaxKubunBeginDate, 5, 2) & "/" & Right(FtpData07.NewTaxKubunBeginDate, 2) & "' "
    If Trim(FtpData07.NewTaxKubun) <> "" Then
        '省略時、更新対象外
        dbSQL = dbSQL & " AND M_業者企業食材.業者新消費税区分 = " & FtpData07.NewTaxKubun & " "
    End If
    dbSQL = dbSQL & " AND M_業者企業食材.食材承認ルートCD = " & CCur(FtpData03.ShokuzaiShoninRouteCode) & " "
    dbSQL = dbSQL & " THEN 0 ELSE 1 END AS 通常品更新ﾌﾗｸﾞ"
    '--------------------------通常品更新チェック終了--------------------
' add-end 2014/08/11
' 承認ステータスの取得
    dbSQL = dbSQL & ", CASE WHEN 承認履歴.ステータス IS NULL"
    dbSQL = dbSQL & " THEN ( CASE WHEN M_業者企業食材.企業反映日付 IS NULL"
    dbSQL = dbSQL & "        THEN 0 "
    dbSQL = dbSQL & "        ELSE (CASE WHEN ISNULL(M_業者企業食材.修正日付,M_業者企業食材.登録日付) > M_業者企業食材.企業反映日付 "
    dbSQL = dbSQL & "              THEN 1 "
    dbSQL = dbSQL & "              ELSE (CASE WHEN M_業者企業食材.確認日付 IS NOT NULL AND  M_業者企業食材.確認日付 > M_業者企業食材.企業反映日付 "
    dbSQL = dbSQL & "                    THEN 3 "
    dbSQL = dbSQL & "                    ELSE 2 END ) "
    dbSQL = dbSQL & "              END ) "
    dbSQL = dbSQL & "        END ) "
    dbSQL = dbSQL & " ELSE 承認履歴.ステータス END AS ステータス "
' 企業更新ﾌﾗｸﾞの取得
    dbSQL = dbSQL & ", M_業者企業食材.企業更新ﾌﾗｸﾞ "
    dbSQL = dbSQL & " FROM (SELECT * FROM M_業者企業食材"
    dbSQL = dbSQL & "       WHERE 業者CD = " & FtpData01.GyousyaCd
    dbSQL = dbSQL & "         AND 業者食材CD = '" & FtpData01.GyousyaSCd & "'"
    dbSQL = dbSQL & "         AND M_業者企業食材.企業CD = " & FtpData01.KigyouCd & ") M_業者企業食材"
    dbSQL = dbSQL & " LEFT JOIN (SELECT * FROM M_企業食材"
    dbSQL = dbSQL & "            WHERE 企業CD = " & FtpData01.KigyouCd
    dbSQL = dbSQL & "              AND 企業食材CD = '" & Trim(FtpData01.KigyouSCd) & "') 現食材"
    dbSQL = dbSQL & "      ON M_業者企業食材.企業CD = 現食材.企業CD and M_業者企業食材.企業食材CD = 現食材.企業食材CD "
    dbSQL = dbSQL & " LEFT JOIN (SELECT 企業CD,旧食材ID 企業食材ID FROM M_企業食材 WHERE 企業CD = " & FtpData01.KigyouCd
    dbSQL = dbSQL & "      UNION SELECT 企業CD,新食材ID 企業食材ID FROM M_企業食材 WHERE 企業CD = " & FtpData01.KigyouCd & ") 企業食材"
    dbSQL = dbSQL & "      ON 食材ID = 企業食材.企業食材ID"
    dbSQL = dbSQL & " LEFT JOIN (SELECT 企業CD,旧食材ID 地区食材ID FROM M_食材地区単価 WHERE 企業CD = " & FtpData01.KigyouCd
    dbSQL = dbSQL & "      UNION SELECT 企業CD,新食材ID 地区食材ID FROM M_食材地区単価 WHERE 企業CD = " & FtpData01.KigyouCd & ") M_食材地区単価"
    dbSQL = dbSQL & "      ON 食材ID = M_食材地区単価.地区食材ID"
    dbSQL = dbSQL & " LEFT JOIN (SELECT 企業CD,旧食材ID 店舗食材ID FROM M_食材店舗単価 WHERE 企業CD = " & FtpData01.KigyouCd
    dbSQL = dbSQL & "      UNION SELECT 企業CD,新食材ID 店舗食材ID FROM M_食材店舗単価 WHERE 企業CD = " & FtpData01.KigyouCd & ") M_食材店舗単価"
    dbSQL = dbSQL & "      ON 食材ID = M_食材店舗単価.店舗食材ID"
    dbSQL = dbSQL & " LEFT JOIN VM_企業仕入先 "
    dbSQL = dbSQL & "      ON VM_企業仕入先.企業CD = M_業者企業食材.企業CD AND VM_企業仕入先.仕入先CD = M_業者企業食材.業者CD "
    ' 承認履歴とJOIN
    dbSQL = dbSQL & " LEFT JOIN ("
    dbSQL = dbSQL & " SELECT 食材ID, ステータス FROM M_業者企業食材_承認履歴 "
    dbSQL = dbSQL & " WHERE NOT EXISTS ( "
    dbSQL = dbSQL & "   SELECT * FROM M_業者企業食材_承認履歴 TMP "
    dbSQL = dbSQL & "   WHERE TMP.食材ID = M_業者企業食材_承認履歴.食材ID "
    dbSQL = dbSQL & "   AND TMP.更新日時 > M_業者企業食材_承認履歴.更新日時  "
    dbSQL = dbSQL & " ) "
    dbSQL = dbSQL & " ) AS 承認履歴"
    dbSQL = dbSQL & " ON 承認履歴.食材ID = M_業者企業食材.食材ID "
        
' del-sta 2014/06/10
'ストアド呼び出しのタイミングを他テーブル更新後へ変更
'        Set adoCmd = New ADODB.Command
' del-end 2014/06/10
        
    adoConn.BeginTrans
    Select Case cDaoSel2Mem(dbSQL, xTempTbl())
        Case SQL_NG
            GoTo ErrordataUpdProc
        Case SQL_DATA_NONE
            'M_業者企業食材新規登録処理
            xKoushinFlg = 1
' edit-sta 2014/06/10
'            xActionType = 1 '業者の登録・更新(自動承認なし)
' Udd -S- Rev 14.10.15
'            If agJidoShoninKbn = 0 Or agJidoShoninKbn = 2 Then
            If (agJidoShoninKbn = 0 Or agJidoShoninKbn = 2) Or CLng(FtpData03.Daibunrui) = 0 Then
' Udd -E- Rev 14.10.15
                xActionType = 1 '業者の登録・更新(自動承認なし)
            Else
                xActionType = 2 '業者の登録・更新(自動承認)
            End If
' edit-end 2014/06/10
' add-sta 2014/06/10
' Udd -S- Rev 14.10.15
'            If agJidoShoninKbn = 1 Or agJidoShoninKbn = 3 Then
            If (agJidoShoninKbn = 1 Or agJidoShoninKbn = 3) And CLng(FtpData03.Daibunrui) <> 0 Then
' Udd -E- Rev 14.10.15
                xJidoShoninFlg = True   '自動承認処理を行う
            End If

            If xJidoShoninFlg = False Then
                '自動承認なし
                xMGyosyaUpdFlg = 2      '登録(企業反映ﾕｰｻﾞID・企業反映日付登録なし)
                xActionType = 1         '業者の登録・更新(自動承認なし)
            Else
                '自動承認あり
                dbSQL = " SELECT"
                dbSQL = dbSQL & " 企業CD"
                dbSQL = dbSQL & ",企業食材CD"
                dbSQL = dbSQL & ",旧食材ID"
                dbSQL = dbSQL & ",新食材ID"
                dbSQL = dbSQL & ",新仕入先開始日"
                dbSQL = dbSQL & ",CASE WHEN 企業食材名称 = '" & Trim(FtpData03.KSyokuNm) & "'"
                dbSQL = dbSQL & "   AND 企業食材ｶﾅ名称 = '" & Trim(FtpData03.KSyokuNmk) & "'"
' Add -S- Rev 14.10.15
                If CInt(FtpData03.Daibunrui) <> 0 Then
' Add -E- Rev 14.10.15
                    dbSQL = dbSQL & "   AND 大分類CD = " & FtpData03.Daibunrui
' Add -S- Rev 14.10.15
                End If
' Add -E- Rev 14.10.15
                dbSQL = dbSQL & "   AND 中分類CD = " & FtpData03.Chubunrui
                dbSQL = dbSQL & " THEN 0 ELSE 1 END AS 更新ﾌﾗｸﾞ"
                dbSQL = dbSQL & " FROM M_企業食材"
                dbSQL = dbSQL & " WHERE 企業CD = " & FtpData01.KigyouCd
                dbSQL = dbSQL & "   AND 企業食材CD = '" & Trim(FtpData01.KigyouSCd) & "'"
                
                Select Case cDaoSel2Mem(dbSQL, xTempTbl_MKS())
                Case SQL_NG
                    GoTo ErrordataUpdProc
            
                Case SQL_DATA_NONE
                    xMGyosyaUpdFlg = 1      '登録(企業反映ﾕｰｻﾞID・企業反映日付登録あり)
                    xMKigyoUpdFlg = 1       '登録(新仕入先開始日・新食材ID更新あり、旧食材ID登録なし)

                Case SQL_SUCCESS
                    If agJidoKirikaeKbn = 0 Then
                        '自動切換なしの場合、承認は行わない
                        xMGyosyaUpdFlg = 2      '登録(企業反映ﾕｰｻﾞID・企業反映日付登録なし)
                        xActionType = 1         '業者の登録・更新(自動承認なし)
                    Else
                        If xTempTbl_MKS(3, 0) = 0 Or IsNull(xTempTbl_MKS(3, 0)) = True Then
                            '新食材IDが未設定
                            '旧食材IDの業者CDを取得
                            Call cDaoGetData("M_業者企業食材", "業者CD", "食材ID = " & xTempTbl_MKS(2, 0), xOldGyosyaCD)
                            
                            '同一業者の食材かチェック
                            If CLng(FtpData01.GyousyaCd) = xOldGyosyaCD Then
                                '承認
                                xMGyosyaUpdFlg = 1      '登録(企業反映ﾕｰｻﾞID・企業反映日付登録あり)
                                xMKigyoUpdFlg = 3       '更新(新仕入先開始日・新食材ID更新あり、旧食材ID更新なし)
                                
                            Else
                                '承認しない
                                xMGyosyaUpdFlg = 2      '登録(企業反映ﾕｰｻﾞID・企業反映日付登録なし)
                                xActionType = 1         '業者の登録・更新(自動承認なし)
                            End If
                        Else
                            '新食材IDが設定済
                            Call cDaoGetData("M_業者企業食材", "業者CD", "食材ID = " & xTempTbl_MKS(2, 0), xOldGyosyaCD)
                            Call cDaoGetData("M_業者企業食材", "業者CD", "食材ID = " & xTempTbl_MKS(3, 0), xNewGyosyaCD)
                            
                            '同一業者の食材かチェック
                            If CLng(FtpData01.GyousyaCd) = xOldGyosyaCD And CLng(FtpData01.GyousyaCd) = xNewGyosyaCD Then
                                xWkToribiFrom = Left(FtpData01.ToribiFrom, 4) & "/" & Mid(FtpData01.ToribiFrom, 5, 2) & "/" & Right(FtpData01.ToribiFrom, 2)
                                If xWkToribiFrom > xTempTbl_MKS(4, 0) Then
                                    '承認
                                    xMGyosyaUpdFlg = 1  '登録(企業反映ﾕｰｻﾞID・企業反映日付登録あり)
                                    xMKigyoUpdFlg = 4   '更新(新仕入先開始日・新食材ID・旧食材ID更新あり)
                                Else
                                    '承認しない
                                    xMGyosyaUpdFlg = 2  '登録(企業反映ﾕｰｻﾞID・企業反映日付登録なし)
                                    xActionType = 1     '業者の登録・更新(自動承認なし)
                                End If
                            Else
                                '承認しない
                                xMGyosyaUpdFlg = 2      '登録(企業反映ﾕｰｻﾞID・企業反映日付登録なし)
                                xActionType = 1         '業者の登録・更新(自動承認なし)
                            End If
                        End If
                    End If
                End Select
            End If
            
' add-end 2014/06/10
            xNow = Format(Now, "YYYY/MM/DD HH:NN:SS")

            dbSQL = "INSERT INTO M_業者企業食材 ("
            dbSQL = dbSQL & " 業者CD"
            dbSQL = dbSQL & ",業者食材CD"
            dbSQL = dbSQL & ",企業CD"
            dbSQL = dbSQL & ",業者食材名称"
            dbSQL = dbSQL & ",業者食材ｶﾅ名称"
            dbSQL = dbSQL & ",企業食材名称"
            dbSQL = dbSQL & ",企業食材ｶﾅ名称"
            dbSQL = dbSQL & ",規格"
            dbSQL = dbSQL & ",規格ｶﾅ名称"
            dbSQL = dbSQL & ",大分類CD"
            dbSQL = dbSQL & ",中分類CD"
            dbSQL = dbSQL & ",取扱開始日"
            dbSQL = dbSQL & ",取扱終了日"
            dbSQL = dbSQL & ",業者新単価開始日"
            dbSQL = dbSQL & ",業者本部旧売価"
            dbSQL = dbSQL & ",業者本部新売価"
            dbSQL = dbSQL & ",業者店舗旧売価"
            dbSQL = dbSQL & ",業者店舗新売価"
            dbSQL = dbSQL & ",業者店舗旧単価適用区分"
            dbSQL = dbSQL & ",業者店舗新単価適用区分"
            dbSQL = dbSQL & ",配送ﾊﾟﾀｰﾝCD"
            dbSQL = dbSQL & ",商品情報管理区分"
            dbSQL = dbSQL & ",業者発注単位"
            dbSQL = dbSQL & ",業者単価単位"
            dbSQL = dbSQL & ",業者発注入数"
            dbSQL = dbSQL & ",業者消費税区分"
            dbSQL = dbSQL & ",業者発注区分"
            dbSQL = dbSQL & ",業者物流区分"
            dbSQL = dbSQL & ",諸口区分"
            dbSQL = dbSQL & ",業者相場品区分"
            dbSQL = dbSQL & ",業者前回新単価開始日"
            dbSQL = dbSQL & ",業者前回本部旧売価"
            dbSQL = dbSQL & ",業者前回本部新売価"
            dbSQL = dbSQL & ",業者前回店舗旧売価"
            dbSQL = dbSQL & ",業者前回店舗新売価"
            '企業項目 ----s
            dbSQL = dbSQL & ",企業食材CD"
            dbSQL = dbSQL & ",前回新単価開始日"
            dbSQL = dbSQL & ",前回本部旧売価"
            dbSQL = dbSQL & ",前回本部新売価"
            dbSQL = dbSQL & ",前回店舗旧売価"
            dbSQL = dbSQL & ",前回店舗新売価"
            dbSQL = dbSQL & ",新単価開始日"
            dbSQL = dbSQL & ",本部旧売価"
            dbSQL = dbSQL & ",本部新売価"
            dbSQL = dbSQL & ",店舗旧売価"
            dbSQL = dbSQL & ",店舗新売価"
            dbSQL = dbSQL & ",相場品区分"
            dbSQL = dbSQL & ",単価単位"
            dbSQL = dbSQL & ",発注入数"
            dbSQL = dbSQL & ",発注単位"
            dbSQL = dbSQL & ",消費税区分"
            dbSQL = dbSQL & ",発注区分"
            dbSQL = dbSQL & ",物流区分"
            dbSQL = dbSQL & ",店舗旧単価適用区分"
            dbSQL = dbSQL & ",店舗新単価適用区分"
            '企業項目 ----e
            '現在不要項目の為 固定値 ---- s
            dbSQL = dbSQL & ",新二次店開始日"
            dbSQL = dbSQL & ",二次店仕入先CD"
            dbSQL = dbSQL & ",新二次店仕入先CD"
            dbSQL = dbSQL & ",業者新二次店開始日"
            dbSQL = dbSQL & ",業者二次店仕入先CD"
            dbSQL = dbSQL & ",業者新二次店仕入先CD"
            '現在不要項目の為 固定値 ---- e
            dbSQL = dbSQL & ",登録ﾕｰｻﾞID"
            dbSQL = dbSQL & ",登録日付"
' add-sta 2014/06/10
            If xMGyosyaUpdFlg = 1 Then
                '自動承認の場合
                dbSQL = dbSQL & ",企業反映ﾕｰｻﾞID"
                dbSQL = dbSQL & ",企業反映日付"
            End If
            dbSQL = dbSQL & ",小数発注"
            dbSQL = dbSQL & ",業者小数発注"
            dbSQL = dbSQL & ",備考"
            dbSQL = dbSQL & ",業者備考"
            dbSQL = dbSQL & ",温度帯"
' add-end 2014/06/10
            dbSQL = dbSQL & ",業者取扱開始日"
            dbSQL = dbSQL & ",業者取扱終了日"
            
            dbSQL = dbSQL & ",不定貫対象区分 "
            dbSQL = dbSQL & ",伝票明細入力対象区分 "
            dbSQL = dbSQL & ",消費税率区分 "
            dbSQL = dbSQL & ",新消費税区分開始日 "
            dbSQL = dbSQL & ",業者新消費税区分開始日 "
            dbSQL = dbSQL & ",新消費税区分 "
            dbSQL = dbSQL & ",業者新消費税区分 "
            dbSQL = dbSQL & ",食材承認ルートCD "
            dbSQL = dbSQL & ",最終更新ﾕｰｻﾞID "
            dbSQL = dbSQL & ",最終更新日付 "
            dbSQL = dbSQL & ",最終更新利用者区分 "
            dbSQL = dbSQL & ",最終更新ｽﾃｰﾀｽ "
            dbSQL = dbSQL & ")"

            dbSQL = dbSQL & " VALUES ("
            dbSQL = dbSQL & " " & FtpData01.GyousyaCd
            dbSQL = dbSQL & ",'" & Trim(FtpData01.GyousyaSCd) & "'"

            dbSQL = dbSQL & "," & FtpData01.KigyouCd
            dbSQL = dbSQL & ",'" & Trim(FtpData02.GSyokuNm) & "'"
            dbSQL = dbSQL & ",'" & Trim(FtpData02.GSyokuNmk) & "'"
            dbSQL = dbSQL & ",'" & Trim(FtpData03.KSyokuNm) & "'"
            dbSQL = dbSQL & ",'" & Trim(FtpData03.KSyokuNmk) & "'"
            dbSQL = dbSQL & ",'" & Trim(FtpData02.Kikaku) & "'"
            dbSQL = dbSQL & ",'" & Trim(FtpData02.KikakuNmk) & "'"
            dbSQL = dbSQL & "," & FtpData03.Daibunrui
            dbSQL = dbSQL & "," & FtpData03.Chubunrui
            If CCur(FtpData01.ToribiFrom) = 0 Then
                dbSQL = dbSQL & ",'" & Format(Now, "yyyy/mm/dd") & "'"
            Else
                dbSQL = dbSQL & ",'" & Left(FtpData01.ToribiFrom, 4) & "/" & Mid(FtpData01.ToribiFrom, 5, 2) & "/" & Right(FtpData01.ToribiFrom, 2) & "'"
            End If
            dbSQL = dbSQL & ",'" & Left(FtpData01.ToribiTo, 4) & "/" & Mid(FtpData01.ToribiTo, 5, 2) & "/" & Right(FtpData01.ToribiTo, 2) & "'"
            dbSQL = dbSQL & ",'" & Left(FtpData01.Tankabi, 4) & "/" & Mid(FtpData01.Tankabi, 5, 2) & "/" & Right(FtpData01.Tankabi, 2) & "'"
            dbSQL = dbSQL & "," & CCur(FtpData01.HOldUrika) / 100
            dbSQL = dbSQL & "," & CCur(FtpData01.HNewUrika) / 100
            dbSQL = dbSQL & "," & CCur(FtpData01.TOldUrika) / 100
            dbSQL = dbSQL & "," & CCur(FtpData01.TNewUrika) / 100
            dbSQL = dbSQL & "," & CCur(FtpData03.TenKTanKbn)
            dbSQL = dbSQL & "," & CCur(FtpData03.TenSTanKbn)
            dbSQL = dbSQL & "," & CCur(FtpData03.HaisoPtnCd)
            dbSQL = dbSQL & "," & CCur(FtpData03.FDBUseKbn)
            dbSQL = dbSQL & "," & FtpData01.HacyuTan
            dbSQL = dbSQL & "," & FtpData01.TankaTani
            dbSQL = dbSQL & "," & CCur(FtpData01.HacyuIri) / 1000
            dbSQL = dbSQL & "," & FtpData01.Szeikubun
            dbSQL = dbSQL & "," & FtpData01.Hacyukubun
            dbSQL = dbSQL & "," & FtpData01.Buturyukbn
            dbSQL = dbSQL & "," & FtpData01.SyokutiKbn
            dbSQL = dbSQL & "," & FtpData01.SoubahinKbn
            
            dbSQL = dbSQL & ",''"
            dbSQL = dbSQL & ",0"
            dbSQL = dbSQL & ",0"
            dbSQL = dbSQL & ",0"
            dbSQL = dbSQL & ",0"
            '企業項目 ----s
            dbSQL = dbSQL & ",'" & Trim(FtpData01.KigyouSCd) & "'"
            dbSQL = dbSQL & ",''"
            dbSQL = dbSQL & ",0"
            dbSQL = dbSQL & ",0"
            dbSQL = dbSQL & ",0"
            dbSQL = dbSQL & ",0"
            dbSQL = dbSQL & ",'" & Left(FtpData01.Tankabi, 4) & "/" & Mid(FtpData01.Tankabi, 5, 2) & "/" & Right(FtpData01.Tankabi, 2) & "'"
            dbSQL = dbSQL & "," & CCur(FtpData01.HOldUrika) / 100
            dbSQL = dbSQL & "," & CCur(FtpData01.HNewUrika) / 100
            dbSQL = dbSQL & "," & CCur(FtpData01.TOldUrika) / 100
            dbSQL = dbSQL & "," & CCur(FtpData01.TNewUrika) / 100
            
            dbSQL = dbSQL & "," & FtpData01.SoubahinKbn
            dbSQL = dbSQL & "," & FtpData01.TankaTani
            dbSQL = dbSQL & "," & CCur(FtpData01.HacyuIri) / 1000
            dbSQL = dbSQL & "," & FtpData01.HacyuTan
            dbSQL = dbSQL & "," & FtpData01.Szeikubun
            dbSQL = dbSQL & "," & FtpData01.Hacyukubun
            dbSQL = dbSQL & "," & FtpData01.Buturyukbn
            dbSQL = dbSQL & "," & FtpData03.TenKTanKbn
            dbSQL = dbSQL & "," & FtpData03.TenSTanKbn
            '企業項目 ----e
            '現在不要項目の為 固定値 ---- s
            dbSQL = dbSQL & ",'9999/99/99'"
            dbSQL = dbSQL & ",0"
            dbSQL = dbSQL & ",0"
            dbSQL = dbSQL & ",'9999/99/99'"
            dbSQL = dbSQL & ",0"
            dbSQL = dbSQL & ",0"
            '現在不要項目の為 固定値 ---- e
            dbSQL = dbSQL & ",'gmp330'"
            dbSQL = dbSQL & ",'" & xNow & "'"
' add-sta 2014/06/10
            If xMGyosyaUpdFlg = 1 Then
                dbSQL = dbSQL & ",'gmp330'"
                dbSQL = dbSQL & ",'" & xNow & "'"
                xUpdateFlg = True
            End If
            dbSQL = dbSQL & "," & FtpData03.ShosuHacchu
            dbSQL = dbSQL & "," & FtpData03.ShosuHacchu
            dbSQL = dbSQL & ",'" & Trim(FtpData07.GyoshaBiko) & "'"
            dbSQL = dbSQL & ",'" & Trim(FtpData07.GyoshaBiko) & "'"
            dbSQL = dbSQL & "," & FtpData03.OndoTai
' add-end 2014/06/10
            If CCur(FtpData01.ToribiFrom) = 0 Then
                dbSQL = dbSQL & ",'" & Format(Now, "yyyy/mm/dd") & "'"
            Else
                dbSQL = dbSQL & ",'" & Left(FtpData01.ToribiFrom, 4) & "/" & Mid(FtpData01.ToribiFrom, 5, 2) & "/" & Right(FtpData01.ToribiFrom, 2) & "'"
            End If
            dbSQL = dbSQL & ",'" & Left(FtpData01.ToribiTo, 4) & "/" & Mid(FtpData01.ToribiTo, 5, 2) & "/" & Right(FtpData01.ToribiTo, 2) & "'"
            
            If Trim(FtpData02.FuteikanTargetKubun) <> "" Then
                dbSQL = dbSQL & "," & FtpData02.FuteikanTargetKubun
            Else
                '省略時、既定値で登録
                dbSQL = dbSQL & ",0"
            End If
            If Trim(FtpData02.DenpyoMeisaiInputTargetKubun) <> "" Then
                dbSQL = dbSQL & "," & FtpData02.DenpyoMeisaiInputTargetKubun
            Else
                '省略時、既定値で登録
                dbSQL = dbSQL & ",0"
            End If
            If Trim(FtpData01.TaxRateKubun) <> "" Then
                dbSQL = dbSQL & "," & FtpData01.TaxRateKubun
            Else
                '省略時、初期値で登録
                dbSQL = dbSQL & "," & agDefaultTaxRateKubun
            End If
            dbSQL = dbSQL & ",'" & Left(FtpData07.NewTaxKubunBeginDate, 4) & "/" & Mid(FtpData07.NewTaxKubunBeginDate, 5, 2) & "/" & Right(FtpData07.NewTaxKubunBeginDate, 2) & "'"
            dbSQL = dbSQL & ",'" & Left(FtpData07.NewTaxKubunBeginDate, 4) & "/" & Mid(FtpData07.NewTaxKubunBeginDate, 5, 2) & "/" & Right(FtpData07.NewTaxKubunBeginDate, 2) & "'"
            If Trim(FtpData07.NewTaxKubun) <> "" Then
                dbSQL = dbSQL & "," & FtpData07.NewTaxKubun
                dbSQL = dbSQL & "," & FtpData07.NewTaxKubun
            Else
                '省略時、初期値で登録
                dbSQL = dbSQL & ",0"
                dbSQL = dbSQL & ",0"
            End If
            dbSQL = dbSQL & "," & CCur(FtpData03.ShokuzaiShoninRouteCode)
            dbSQL = dbSQL & ",'" & LAST_UPDATE_USER_ID & "' "
            dbSQL = dbSQL & ",'" & xLastUpdateDate & "' "
            dbSQL = dbSQL & "," & LAST_UPDATE_COM_TYPE
            dbSQL = dbSQL & "," & LAST_UPDATE_STATUS
            dbSQL = dbSQL & ")"
            adoConn.Execute dbSQL
            
            '食材ID取得
            If cDaoGetData("M_業者企業食材", "食材ID", "業者CD=" & FtpData01.GyousyaCd & " AND 業者食材CD='" & Trim(FtpData01.GyousyaSCd) & "' AND 企業CD=" & FtpData01.KigyouCd, xTemp) = False Then
                GoTo ErrordataUpdProc
            End If
            xShokuzaiId = CLng(xTemp)
            
' del-sta 2014/06/10
'ストアド呼び出しのタイミングを他テーブル更新後へ変更
'                'プロシージャ[PM_業者企業食材_承認履歴_登録更新]の呼び出し
'                With adoCmd
'                    Set .ActiveConnection = adoConn
'                    .CommandTimeout = 120
'                    .CommandType = 4
'                    .CommandText = "PM_業者企業食材_承認履歴_登録更新"
'                    'ﾊﾟﾗﾒｰﾀ設定
'                    .Parameters.Append .CreateParameter("R_value", 3, 4)                          '実行結果
'                    .Parameters.Append .CreateParameter("intActionType", 3, 1, , xActionType)     '処理タイプ
'                    .Parameters.Append .CreateParameter("numShokuzaiId", 3, 1, , xShokuzaiId)     '食材ID
'                    .Parameters.Append .CreateParameter("varProgramId", 200, 1, 8, "gmp330")      'プログラムID
'                    .Parameters.Append .CreateParameter("varUserId", 200, 1, 8, "gmp330")         'ﾕｰｻﾞID
'                    .Parameters.Append .CreateParameter("varUpdateDate", 200, 1, 19, xNow)        '更新日時
'                    '実行
'                    .Execute
'                    'ｴﾗｰｺｰﾄﾞｾｯﾄ
'                    If .Parameters("R_Value").Value = "" Then
'                        xError = 99
'                    Else
'                        xError = .Parameters("R_Value").Value
'                    End If
'                    If xError <> 0 Then
'                        Set adoCmd = Nothing
'                        GoTo ErrordataUpdProc
'                    End If
'                End With
' del-end 2014/06/10

' add-sta 2014/06/10
            'M_企業食材の更新
            Select Case xMKigyoUpdFlg
            Case 1
                'M_企業食材登録
                dbSQL = "INSERT INTO M_企業食材 ("
                dbSQL = dbSQL & " 企業CD "
                dbSQL = dbSQL & ",企業食材CD "
                dbSQL = dbSQL & ",企業食材名称 "
                dbSQL = dbSQL & ",企業食材ｶﾅ名称 "
                dbSQL = dbSQL & ",半製品区分 "
                dbSQL = dbSQL & ",新仕入先開始日 "
                dbSQL = dbSQL & ",旧食材ID "
                dbSQL = dbSQL & ",新食材ID "
                dbSQL = dbSQL & ",大分類CD "
                dbSQL = dbSQL & ",中分類CD "
                dbSQL = dbSQL & ",配送区分 "
                dbSQL = dbSQL & ",配送部門CD "
                dbSQL = dbSQL & ",調理単位CD "
                dbSQL = dbSQL & ",調理倍率 "
                dbSQL = dbSQL & ",廃棄率 "
                dbSQL = dbSQL & ",仕入区分 "
                dbSQL = dbSQL & ",経費区分 "
                dbSQL = dbSQL & ",棚番CD "
                dbSQL = dbSQL & ",本部在庫単位 "
                dbSQL = dbSQL & ",本部発注単位 "
                dbSQL = dbSQL & ",本部入数 "
                dbSQL = dbSQL & ",新振替単価開始日 "
                dbSQL = dbSQL & ",振替単価適用区分 "
                dbSQL = dbSQL & ",振替単価 "
                dbSQL = dbSQL & ",新振替単価適用区分 "
                dbSQL = dbSQL & ",新振替単価 "
                dbSQL = dbSQL & ",半製品原価 "
                dbSQL = dbSQL & ",本部配送ﾊﾟﾀｰﾝCD "
                dbSQL = dbSQL & ",商品区分 "
                dbSQL = dbSQL & ",自社管理項目 "
                dbSQL = dbSQL & ",ロス管理対象区分 "
                dbSQL = dbSQL & ",新半製品開始日 "
                dbSQL = dbSQL & ",新半製品原価 "
                dbSQL = dbSQL & ",食材親CD "
                dbSQL = dbSQL & ",ﾕｰｻﾞID "
                dbSQL = dbSQL & ",更新日付 "
                dbSQL = dbSQL & ",最終更新ﾕｰｻﾞID "
                dbSQL = dbSQL & ",最終更新日付 "
                dbSQL = dbSQL & ",最終更新利用者区分 "
                dbSQL = dbSQL & ",最終更新ｽﾃｰﾀｽ "
                dbSQL = dbSQL & ") VALUES ( "
                dbSQL = dbSQL & " " & FtpData01.KigyouCd & " "
                dbSQL = dbSQL & ",'" & Trim(FtpData01.KigyouSCd) & "' "
                dbSQL = dbSQL & ",'" & Trim(FtpData03.KSyokuNm) & "' "
                dbSQL = dbSQL & ",'" & Trim(FtpData03.KSyokuNmk) & "' "
                dbSQL = dbSQL & ",0 "
                dbSQL = dbSQL & ",'9999/99/99' "
                dbSQL = dbSQL & "," & xShokuzaiId & " "
                dbSQL = dbSQL & ",0 "
                dbSQL = dbSQL & "," & FtpData03.Daibunrui & " "
                dbSQL = dbSQL & "," & FtpData03.Chubunrui & " "
                dbSQL = dbSQL & ",0 "
                dbSQL = dbSQL & ",0 "
                dbSQL = dbSQL & ",12 "
                dbSQL = dbSQL & ",1 "
                dbSQL = dbSQL & ",0 "
                dbSQL = dbSQL & ",0 "
                dbSQL = dbSQL & ",0 "
                dbSQL = dbSQL & ",0 "
                dbSQL = dbSQL & ",0 "
                dbSQL = dbSQL & ",0 "
                dbSQL = dbSQL & ",1 "
                dbSQL = dbSQL & ",'9999/99/99' "
                dbSQL = dbSQL & ",2 "
                dbSQL = dbSQL & ",0 "
                dbSQL = dbSQL & ",2 "
                dbSQL = dbSQL & ",0 "
                dbSQL = dbSQL & ",0 "
                dbSQL = dbSQL & ",0 "
                dbSQL = dbSQL & ",1"
                dbSQL = dbSQL & ",'' "
                dbSQL = dbSQL & ",1 "
                dbSQL = dbSQL & ",'9999/99/99'"
                dbSQL = dbSQL & ",0 "
                dbSQL = dbSQL & ",'' "
                dbSQL = dbSQL & ",'gmp330'"
                dbSQL = dbSQL & ",'" & Format(Now, "YYYY/MM/DD HH:NN:SS") & "'"
                dbSQL = dbSQL & ",'" & LAST_UPDATE_USER_ID & "' "
                dbSQL = dbSQL & ",'" & xLastUpdateDate & "' "
                dbSQL = dbSQL & "," & LAST_UPDATE_COM_TYPE
                dbSQL = dbSQL & "," & LAST_UPDATE_STATUS
                dbSQL = dbSQL & ")"
                
                adoConn.Execute dbSQL
                
            Case 3, 4
                'M_企業食材更新
                dbSQL = "UPDATE M_企業食材 SET"
                dbSQL = dbSQL & " 新仕入先開始日='" & Left(FtpData01.ToribiFrom, 4) & "/" & Mid(FtpData01.ToribiFrom, 5, 2) & "/" & Right(FtpData01.ToribiFrom, 2) & "'"
                dbSQL = dbSQL & ",新食材ID=" & xShokuzaiId
                If xMKigyoUpdFlg = 4 Then
                    dbSQL = dbSQL & ",旧食材ID='" & Trim(xTempTbl_MKS(3, 0)) & "'"
                End If
                
                If xTempTbl_MKS(5, 0) = 1 And agGyosyaIninFlg = 1 Then
                    'M_企業食材更新(ファイルとテーブルに差異があり、M_企業仕入先の業者委任ﾌﾗｸﾞ=1の場合更新を行う)
                    dbSQL = dbSQL & ",企業食材名称='" & Trim(FtpData03.KSyokuNm) & "'"
                    dbSQL = dbSQL & ",企業食材ｶﾅ名称='" & Trim(FtpData03.KSyokuNmk) & "'"
' Add -S- Rev 14.10.15
                    If CInt(FtpData03.Daibunrui) <> 0 Then
' Add -E- Rev 14.10.15
                        dbSQL = dbSQL & ",大分類CD=" & FtpData03.Daibunrui
' Add -S- Rev 14.10.15
                    End If
' Add -E- Rev 14.10.15
                    dbSQL = dbSQL & ",中分類CD=" & FtpData03.Chubunrui
                End If
                
                dbSQL = dbSQL & ",ﾕｰｻﾞID='gmp330'"
                dbSQL = dbSQL & ",更新日付='" & Format(Now, "YYYY/MM/DD HH:NN:SS") & "'"
                dbSQL = dbSQL & ",最終更新ﾕｰｻﾞID='" & LAST_UPDATE_USER_ID & "' "
                dbSQL = dbSQL & ",最終更新日付='" & xLastUpdateDate & "' "
                dbSQL = dbSQL & ",最終更新利用者区分=" & LAST_UPDATE_COM_TYPE
                dbSQL = dbSQL & ",最終更新ｽﾃｰﾀｽ=" & LAST_UPDATE_STATUS
                dbSQL = dbSQL & "WHERE 企業CD = " & FtpData01.KigyouCd
                dbSQL = dbSQL & "  AND 企業食材CD = '" & Trim(FtpData01.KigyouSCd) & "'"
                
                adoConn.Execute dbSQL
                    
        
            End Select
' add-end 2014/06/10
            
            agInsCnt = agInsCnt + 1
        Case SQL_SUCCESS
            'M_業者企業食材更新処理
            xKoushinFlg = CInt(xTempTbl(COL_FLG, 0))
' del-sta 2014/06/10
'                xActionType = 1 '業者の登録・更新(自動承認なし)
' del-end 2014/06/10
            xShokuzaiId = CLng(xTempTbl(COL_SHOKUZAIID, 0))
            xNow = Format(Now, "YYYY/MM/DD HH:NN:SS")
            
' add-sta 2014/06/10
            '追加配送ﾊﾟﾀｰﾝの変更チェック
            If agTuikaHaisoPtnCnt = 0 Then
                xTuikaHaisoUpdFlg = False
            Else
                Call cDaoGetData("M_仕入先追加配送ﾊﾟﾀｰﾝ", "COUNT(*)", "食材ID = " & xShokuzaiId & " AND 配送ﾊﾟﾀｰﾝCD IN (" & agTuikaHaisoPtnCd & ")", xCnt)
                If xCnt = agTuikaHaisoPtnCnt Then
                    'M_仕入先追加配送ﾊﾟﾀｰﾝに変更なし
                    xTuikaHaisoUpdFlg = False
                Else
                    'M_仕入先追加配送ﾊﾟﾀｰﾝに変更あり
                    xTuikaHaisoUpdFlg = True
                    xKoushinFlg = 1
                End If
            End If
                
            'N価の売価変更チェック
            If FtpData08.ShiyoKbn2ka = "1" Then
                '2価を使用する場合
                xNkaUseFlg = True
            Else
                xNkaUseFlg = False
            End If
                
            '2価
            dbSQL = "SELECT "
            dbSQL = dbSQL & " 食材ID "
            dbSQL = dbSQL & ",食材ID枝番 "
            If xNkaUseFlg = True Then
                '2価を使用する場合
                dbSQL = dbSQL & ",CASE WHEN 本部旧売価 = " & CCur(FtpData08.HOldUrika2) / 100 & " "
                dbSQL = dbSQL & "   AND 店舗旧売価 = " & CCur(FtpData08.TOldUrika2) / 100 & " "
                dbSQL = dbSQL & "   AND 店舗旧単価適用区分 = " & FtpData08.TOldTankaKbn2 & " "
                dbSQL = dbSQL & "   AND 新単価開始日 = '" & Left(FtpData01.Tankabi, 4) & "/" & Mid(FtpData01.Tankabi, 5, 2) & "/" & Right(FtpData01.Tankabi, 2) & "' "
                dbSQL = dbSQL & "   AND 本部新売価 = " & CCur(FtpData08.HNewUrika2) / 100 & " "
                dbSQL = dbSQL & "   AND 店舗新売価 = " & CCur(FtpData08.TNewUrika2) / 100 & " "
                dbSQL = dbSQL & "   AND 店舗新単価適用区分 = " & FtpData08.TNewTankaKbn2 & " "
                dbSQL = dbSQL & "   AND 発注入数 = " & CCur(FtpData08.HacyuIri2) / 1000 & " "
                dbSQL = dbSQL & "   AND 発注単位 = " & FtpData08.HacyuTan2 & " "
                dbSQL = dbSQL & "   AND 業者本部旧売価 = " & CCur(FtpData08.HOldUrika2) / 100 & " "
                dbSQL = dbSQL & "   AND 業者店舗旧売価 = " & CCur(FtpData08.TOldUrika2) / 100 & " "
                dbSQL = dbSQL & "   AND 業者店舗旧単価適用区分 = " & FtpData08.TOldTankaKbn2 & " "
                dbSQL = dbSQL & "   AND 業者本部新売価 = " & CCur(FtpData08.HNewUrika2) / 100 & " "
                dbSQL = dbSQL & "   AND 業者店舗新売価 = " & CCur(FtpData08.TNewUrika2) / 100 & " "
                dbSQL = dbSQL & "   AND 業者店舗新単価適用区分 = " & FtpData08.TNewTankaKbn2 & " "
                dbSQL = dbSQL & "   AND 備考 = '" & Trim(FtpData09.GyoshaBiko) & "' "
                dbSQL = dbSQL & "   AND 業者備考 = '" & Trim(FtpData09.GyoshaBiko) & "' "
                dbSQL = dbSQL & " THEN 0 ELSE 1 END AS 更新ﾌﾗｸﾞ "
            End If
            dbSQL = dbSQL & "FROM M_業者企業食材_単価 "
            dbSQL = dbSQL & "WHERE 食材ID = " & xShokuzaiId
            dbSQL = dbSQL & "  AND 食材ID枝番 = 2"
        
            Select Case cDaoSel2Mem(dbSQL, xTemp_Tbl_Tanka())
            Case SQL_NG
                GoTo ErrordataUpdProc
            
            Case SQL_DATA_NONE
                'データが存在しない場合
                If xNkaUseFlg = True Then
                    '2価を使用する場合
                    xNkaUriUpdFlg = True
                End If
            
            Case SQL_SUCCESS
                'データが存在する場合
                If xNkaUseFlg = True Then
                    '2価を使用する場合
                    If xTemp_Tbl_Tanka(2, 0) = 1 Then
                        '売価に変更有り
                        xNkaUriUpdFlg = True
                    Else
                        '売価に変更無し
                        xNkaUriUpdFlg = False
                    End If
                Else
                    '2価を使用しない場合
                    xNkaUriUpdFlg = True
                End If
            End Select
                
            If xNkaUriUpdFlg = False Then
                If FtpData08.ShiyoKbn3ka = "1" Then
                    '3価を使用する場合
                    xNkaUseFlg = True
                Else
                    xNkaUseFlg = False
                End If
            
                '3価
                dbSQL = "SELECT "
                dbSQL = dbSQL & " 食材ID "
                dbSQL = dbSQL & ",食材ID枝番 "
                If xNkaUseFlg = True Then
                    '3価を使用する場合
                    dbSQL = dbSQL & ",CASE WHEN 本部旧売価 = " & CCur(FtpData08.HOldUrika3) / 100 & " "
                    dbSQL = dbSQL & "   AND 店舗旧売価 = " & CCur(FtpData08.TOldUrika3) / 100 & " "
                    dbSQL = dbSQL & "   AND 店舗旧単価適用区分 = " & FtpData08.TOldTankaKbn3 & " "
                    dbSQL = dbSQL & "   AND 新単価開始日 = '" & Left(FtpData01.Tankabi, 4) & "/" & Mid(FtpData01.Tankabi, 5, 2) & "/" & Right(FtpData01.Tankabi, 2) & "' "
                    dbSQL = dbSQL & "   AND 本部新売価 = " & CCur(FtpData08.HNewUrika3) / 100 & " "
                    dbSQL = dbSQL & "   AND 店舗新売価 = " & CCur(FtpData08.TNewUrika3) / 100 & " "
                    dbSQL = dbSQL & "   AND 店舗新単価適用区分 = " & FtpData08.TNewTankaKbn3 & " "
                    dbSQL = dbSQL & "   AND 発注入数 = " & CCur(FtpData08.HacyuIri3) / 1000 & " "
                    dbSQL = dbSQL & "   AND 発注単位 = " & FtpData08.HacyuTan3 & " "
                    dbSQL = dbSQL & "   AND 業者本部旧売価 = " & CCur(FtpData08.HOldUrika3) / 100 & " "
                    dbSQL = dbSQL & "   AND 業者店舗旧売価 = " & CCur(FtpData08.TOldUrika3) / 100 & " "
                    dbSQL = dbSQL & "   AND 業者店舗旧単価適用区分 = " & FtpData08.TOldTankaKbn3 & " "
                    dbSQL = dbSQL & "   AND 業者本部新売価 = " & CCur(FtpData08.HNewUrika3) / 100 & " "
                    dbSQL = dbSQL & "   AND 業者店舗新売価 = " & CCur(FtpData08.TNewUrika3) / 100 & " "
                    dbSQL = dbSQL & "   AND 業者店舗新単価適用区分 = " & FtpData08.TNewTankaKbn3 & " "
                    dbSQL = dbSQL & "   AND 備考 = '" & Trim(FtpData09.GyoshaBiko) & "' "
                    dbSQL = dbSQL & "   AND 業者備考 = '" & Trim(FtpData09.GyoshaBiko) & "' "
                    dbSQL = dbSQL & " THEN 0 ELSE 1 END AS 更新ﾌﾗｸﾞ "
                End If
                dbSQL = dbSQL & "FROM M_業者企業食材_単価 "
                dbSQL = dbSQL & "WHERE 食材ID = " & xShokuzaiId
                dbSQL = dbSQL & "  AND 食材ID枝番 = 3"
            
                Select Case cDaoSel2Mem(dbSQL, xTemp_Tbl_Tanka())
                Case SQL_NG
                    GoTo ErrordataUpdProc
                
                Case SQL_DATA_NONE
                    'データが存在しない場合
                    If xNkaUseFlg = True Then
                        '3価を使用する場合
                        xNkaUriUpdFlg = True
                    End If
                
                Case SQL_SUCCESS
                    'データが存在する場合
                    If xNkaUseFlg = True Then
                        '3価を使用する場合
                        If xTemp_Tbl_Tanka(2, 0) = 1 Then
                            '売価に変更有り
                            xNkaUriUpdFlg = True
                        Else
                            '売価に変更無し
                            xNkaUriUpdFlg = False
                        End If
                    Else
                        '3価を使用しない場合
                        xNkaUriUpdFlg = True
                    End If
                End Select
            End If
            
' add-end 2014/06/10

            '企業食材マスタが存在有無による自動承認処理判断
            If IsNull(xTempTbl(COL_KIGYOM, 0)) Or xTempTbl(COL_KIGYOM, 0) = "" Then
                '企業食材マスタ存在しない
                If (agJidoShoninKbn = 1 Or agJidoShoninKbn = 3) And CLng(FtpData03.Daibunrui) <> 0 And xKoushinFlg = 1 Then
                    xJidoShoninFlg = True   '自動承認処理を行う
                End If
            Else
                '企業食材マスタ存在する
                If (agJidoShoninKbn = 2 Or agJidoShoninKbn = 3) And xKoushinFlg = 1 Then
                    xJidoShoninFlg = True   '自動承認処理を行う
                End If
            End If
            
            
            
            If xKoushinFlg = 1 Then
                
                dbSQL = "UPDATE M_業者企業食材 SET"
                dbSQL = dbSQL & " 修正ﾕｰｻﾞID='gmp330'"
                dbSQL = dbSQL & ",修正日付='" & xNow & "'"
                dbSQL = dbSQL & ",業者食材名称='" & Trim(FtpData02.GSyokuNm) & "'"
                dbSQL = dbSQL & ",業者食材ｶﾅ名称='" & Trim(FtpData02.GSyokuNmk) & "'"
' edit-sta 2014/06/10
'                    dbSQL = dbSQL & ",企業食材名称='" & Trim(FtpData03.KSyokuNm) & "'"
'                    dbSQL = dbSQL & ",企業食材ｶﾅ名称='" & Trim(FtpData03.KSyokuNmk) & "'"
                If IsNull(xTempTbl(COL_HANEI, 0)) Or xTempTbl(COL_HANEI, 0) = "" Then
                    '1度も承認されてない場合
                    dbSQL = dbSQL & ",企業食材名称='" & Trim(FtpData03.KSyokuNm) & "'"
                    dbSQL = dbSQL & ",企業食材ｶﾅ名称='" & Trim(FtpData03.KSyokuNmk) & "'"
                Else
                    '1度でも承認済みの場合(業者委任ﾌﾗｸﾞによって設定内容を変更)
                    dbSQL = dbSQL & ",企業食材名称='" & Trim(xTempTbl(COL_G_SYOKU, 0)) & "'"
                    dbSQL = dbSQL & ",企業食材ｶﾅ名称='" & Trim(xTempTbl(COL_G_SYOKUKANA, 0)) & "'"
                End If
' edit-end 2014/06/10

                If agKikakuUpdFlg <> 1 Then     '企業に規格を委任している場合は更新しない 2003/09/26
                    dbSQL = dbSQL & ",規格='" & Trim(FtpData02.Kikaku) & "'"
                    dbSQL = dbSQL & ",規格ｶﾅ名称='" & Trim(FtpData02.KikakuNmk) & "'"
                End If

' edit-sta 2014/06/10
'                    dbSQL = dbSQL & ",大分類CD=" & FtpData03.Daibunrui
'                    dbSQL = dbSQL & ",中分類CD=" & FtpData03.Chubunrui
                If IsNull(xTempTbl(COL_HANEI, 0)) Or xTempTbl(COL_HANEI, 0) = "" Then
                    '1度も承認されてない場合
                    dbSQL = dbSQL & ",大分類CD=" & FtpData03.Daibunrui
                    dbSQL = dbSQL & ",中分類CD=" & FtpData03.Chubunrui
                Else
                    '1度でも承認済みの場合(業者委任ﾌﾗｸﾞによって設定内容を変更)
' Add -S- Rev 14.10.15
                    If CInt(xTempTbl(COL_G_DAI, 0)) <> 0 Then
' Add -E- Rev 14.10.15
                        dbSQL = dbSQL & ",大分類CD=" & xTempTbl(COL_G_DAI, 0)
' Add -S- Rev 14.10.15
                    End If
' Add -E- Rev 14.10.15
                    dbSQL = dbSQL & ",中分類CD=" & xTempTbl(COL_G_CHU, 0)
                End If
' edit-end 2014/06/10

                If CCur(FtpData01.ToribiFrom) = 0 Then
                    dbSQL = dbSQL & ",業者取扱開始日='" & Format(Now, "yyyy/mm/dd") & "'"
                Else
                    dbSQL = dbSQL & ",業者取扱開始日='" & Left(FtpData01.ToribiFrom, 4) & "/" & Mid(FtpData01.ToribiFrom, 5, 2) & "/" & Right(FtpData01.ToribiFrom, 2) & "'"
                End If

                dbSQL = dbSQL & ",業者取扱終了日='" & Left(FtpData01.ToribiTo, 4) & "/" & Mid(FtpData01.ToribiTo, 5, 2) & "/" & Right(FtpData01.ToribiTo, 2) & "'"
                dbSQL = dbSQL & ",業者新単価開始日='" & Left(FtpData01.Tankabi, 4) & "/" & Mid(FtpData01.Tankabi, 5, 2) & "/" & Right(FtpData01.Tankabi, 2) & "'"
                dbSQL = dbSQL & ",業者本部旧売価=" & CCur(FtpData01.HOldUrika) / 100
                dbSQL = dbSQL & ",業者本部新売価=" & CCur(FtpData01.HNewUrika) / 100
                dbSQL = dbSQL & ",業者店舗旧売価=" & CCur(FtpData01.TOldUrika) / 100
                dbSQL = dbSQL & ",業者店舗新売価=" & CCur(FtpData01.TNewUrika) / 100
                dbSQL = dbSQL & ",業者店舗旧単価適用区分=" & CCur(FtpData03.TenKTanKbn)
                dbSQL = dbSQL & ",業者店舗新単価適用区分=" & CCur(FtpData03.TenSTanKbn)
                dbSQL = dbSQL & ",配送ﾊﾟﾀｰﾝCD=" & CCur(FtpData03.HaisoPtnCd)
                
                If agRuleData.ShohinInfoKengenKbn <> 1 Then
                    dbSQL = dbSQL & ",商品情報管理区分=" & CCur(FtpData03.FDBUseKbn)
                End If
                
                dbSQL = dbSQL & ",業者発注入数=" & CCur(FtpData01.HacyuIri) / 1000
                dbSQL = dbSQL & ",業者消費税区分=" & FtpData01.Szeikubun
                dbSQL = dbSQL & ",業者発注区分=" & FtpData01.Hacyukubun
                dbSQL = dbSQL & ",業者物流区分=" & FtpData01.Buturyukbn
                dbSQL = dbSQL & ",諸口区分=" & FtpData01.SyokutiKbn
                dbSQL = dbSQL & ",業者相場品区分=" & FtpData01.SoubahinKbn

                If Not (agKikakuUpdFlg = 1 And CLng(FtpData01.HacyuTan) = 9999) Then
                    dbSQL = dbSQL & ",業者発注単位=" & FtpData01.HacyuTan
                Else
                    dbSQL = dbSQL & ",業者発注単位=" & xTempTbl(COL_HATTYU, 0)
                End If

                If Not (agKikakuUpdFlg = 1 And CLng(FtpData01.TankaTani) = 9999) Then
                    dbSQL = dbSQL & ",業者単価単位=" & FtpData01.TankaTani
                Else
                    dbSQL = dbSQL & ",業者単価単位=" & xTempTbl(COL_TANKA, 0)
                End If
                
                If IsNull(xTempTbl(COL_HANEI, 0)) Or xTempTbl(COL_HANEI, 0) = "" Then
                    dbSQL = dbSQL & ",企業食材CD='" & Trim(FtpData01.KigyouSCd) & "'"
                End If
' add-sta 2014/06/10
                dbSQL = dbSQL & ",業者小数発注=" & FtpData03.ShosuHacchu
                dbSQL = dbSQL & ",業者備考='" & Trim(FtpData07.GyoshaBiko) & "'"
                dbSQL = dbSQL & ",温度帯=" & FtpData03.OndoTai
' add-end 2014/06/10
                dbSQL = dbSQL & ",企業更新ﾌﾗｸﾞ = 0 "
                If Trim(FtpData02.FuteikanTargetKubun) <> "" Then
                    '省略時、更新対象外
                    dbSQL = dbSQL & ",不定貫対象区分=" & FtpData02.FuteikanTargetKubun
                End If
                If Trim(FtpData02.DenpyoMeisaiInputTargetKubun) <> "" Then
                    '省略時、更新対象外
                    dbSQL = dbSQL & ",伝票明細入力対象区分=" & FtpData02.DenpyoMeisaiInputTargetKubun
                End If
                If Trim(FtpData01.TaxRateKubun) <> "" Then
                    '省略時、更新対象外
                    dbSQL = dbSQL & ",消費税率区分=" & FtpData01.TaxRateKubun
                End If
                dbSQL = dbSQL & ",業者新消費税区分開始日='" & Left(FtpData07.NewTaxKubunBeginDate, 4) & "/" & Mid(FtpData07.NewTaxKubunBeginDate, 5, 2) & "/" & Right(FtpData07.NewTaxKubunBeginDate, 2) & "'"
                If Trim(FtpData07.NewTaxKubun) <> "" Then
                    '省略時、更新対象外
                    dbSQL = dbSQL & ",業者新消費税区分=" & FtpData07.NewTaxKubun
                End If
                
                dbSQL = dbSQL & ",食材承認ルートCD=" & CCur(FtpData03.ShokuzaiShoninRouteCode)
                dbSQL = dbSQL & ",最終更新ﾕｰｻﾞID='" & LAST_UPDATE_USER_ID & "' "
                dbSQL = dbSQL & ",最終更新日付='" & xLastUpdateDate & "' "
                dbSQL = dbSQL & ",最終更新利用者区分=" & LAST_UPDATE_COM_TYPE
                dbSQL = dbSQL & ",最終更新ｽﾃｰﾀｽ=" & LAST_UPDATE_STATUS

' add-sta 2014/06/10
                xActionType = 1 '業者の登録・更新(自動承認なし)
                
                If xJidoShoninFlg = False Then
                    '自動承認を行わない場合
' add-sta 2014/06/10
                    If (xTempTbl(COL_KIGYOM, 0) = "" And xTempTbl(COL_CHIKUM, 0) = "" And xTempTbl(COL_TENPOM, 0) = "") _
                        Or (CInt(FtpData01.SoubahinKbn) = 2 And xTempTbl(COL_SOUBA, 0) = 2) Then
                        
                        If (xTempTbl(COL_KIGYOM, 0) = "" And xTempTbl(COL_CHIKUM, 0) = "" And xTempTbl(COL_TENPOM, 0) = "") _
                            Or (CInt(FtpData01.SoubahinKbn) = 2 And CInt(xTempTbl(COL_SOUBA, 0)) = 2) _
                            And xTempTbl(COL_KIGYOM, 0) <> "" _
                            And xTempTbl(COL_K_DAI, 0) = xTempTbl(COL_G_DAI, 0) _
                            And xTempTbl(COL_K_SYOKU, 0) = xTempTbl(COL_G_SYOKU, 0) _
                            And xTempTbl(COL_K_CHU, 0) = xTempTbl(COL_G_CHU, 0) _
                            And xTempTbl(COL_K_SYOKUKANA, 0) = xTempTbl(COL_G_SYOKUKANA, 0) _
                            And xTempTbl(COL_TORIKAISI, 0) = Left(FtpData01.ToribiFrom, 4) & "/" & Mid(FtpData01.ToribiFrom, 5, 2) & "/" & Right(FtpData01.ToribiFrom, 2) _
                            And xTempTbl(COL_TORIEND, 0) = Left(FtpData01.ToribiTo, 4) & "/" & Mid(FtpData01.ToribiTo, 5, 2) & "/" & Right(FtpData01.ToribiTo, 2) _
                            And ((agRuleData.SobahinSyonin = 2 And xTempTbl(COL_URI_UPD_FLG, 0) = 0 And xNkaUriUpdFlg = False) Or agRuleData.SobahinSyonin = 1) _
                            And ((agRuleData.GSyokuzaiNmSyonin = 2 And xTempTbl(COL_GYOSYA_SYOKU, 0) = Trim(FtpData02.GSyokuNm)) Or agRuleData.GSyokuzaiNmSyonin = 1) _
                            And ((agRuleData.GsyokuzaikanaSyonin = 2 And xTempTbl(COL_GYOSYA_SYOKU_KANA, 0) = Trim(FtpData02.GSyokuNmk)) Or agRuleData.GsyokuzaikanaSyonin = 1) _
                            And ((agRuleData.KikakuSyonin = 2 And xTempTbl(COL_KIKAKU, 0) = Trim(FtpData02.Kikaku)) Or agRuleData.KikakuSyonin = 1 Or agKikakuUpdFlg = 1) _
                            And ((agRuleData.kikakuKanaSyonin = 2 And xTempTbl(COL_KIKAKU_KANA, 0) = Trim(FtpData02.KikakuNmk)) Or agRuleData.kikakuKanaSyonin = 1 Or agKikakuUpdFlg = 1) _
                            And ((agRuleData.HaisoPtnSyonin = 2 And xTempTbl(COL_HAISO_PTN, 0) = FtpData03.HaisoPtnCd) Or agRuleData.HaisoPtnSyonin = 1) _
                            And ((agRuleData.HaisoPtnSyonin = 2 And xTuikaHaisoUpdFlg = False) Or agRuleData.HaisoPtnSyonin = 1) _
                            And ((xTempTbl(COL_SYONIN_STATUS, 0) = 2 Or xTempTbl(COL_SYONIN_STATUS, 0) = 3) And xTempTbl(COL_KIGYO_UPD_FLG, 0) = 0) _
                            Then
                            
                            '相場品は企業承認不要(相場品区分が未変更かつ通知不要の場合のみ)
                            dbSQL = dbSQL & ",新単価開始日='" & Left(FtpData01.Tankabi, 4) & "/" & Mid(FtpData01.Tankabi, 5, 2) & "/" & Right(FtpData01.Tankabi, 2) & "'"
                            dbSQL = dbSQL & ",本部旧売価=" & CCur(FtpData01.HOldUrika) / 100
                            dbSQL = dbSQL & ",本部新売価=" & CCur(FtpData01.HNewUrika) / 100
                            dbSQL = dbSQL & ",店舗旧売価=" & CCur(FtpData01.TOldUrika) / 100
                            dbSQL = dbSQL & ",店舗新売価=" & CCur(FtpData01.TNewUrika) / 100
                            dbSQL = dbSQL & ",発注入数=" & CCur(FtpData01.HacyuIri) / 1000
                            dbSQL = dbSQL & ",消費税区分=" & CCur(FtpData01.Szeikubun)
                            dbSQL = dbSQL & ",発注区分=" & CCur(FtpData01.Hacyukubun)
                            dbSQL = dbSQL & ",物流区分=" & CCur(FtpData01.Buturyukbn)
                            dbSQL = dbSQL & ",店舗旧単価適用区分=" & CCur(FtpData03.TenKTanKbn)
                            dbSQL = dbSQL & ",店舗新単価適用区分=" & CCur(FtpData03.TenSTanKbn)
                            
                            If (xTempTbl(COL_KIGYOM, 0) = "" And xTempTbl(COL_CHIKUM, 0) = "" And xTempTbl(COL_TENPOM, 0) = "") Then
                                dbSQL = dbSQL & ",相場品区分=" & CInt(FtpData01.SoubahinKbn)
                            End If
                            If Not (agKikakuUpdFlg = 1 And CLng(FtpData01.HacyuTan) = 9999) Then
                                dbSQL = dbSQL & ",発注単位=" & FtpData01.HacyuTan
                            End If
                            If Not (agKikakuUpdFlg = 1 And CLng(FtpData01.TankaTani) = 9999) Then
                                dbSQL = dbSQL & ",単価単位=" & FtpData01.TankaTani
                            End If
                            dbSQL = dbSQL & ",新消費税区分開始日='" & Left(FtpData07.NewTaxKubunBeginDate, 4) & "/" & Mid(FtpData07.NewTaxKubunBeginDate, 5, 2) & "/" & Right(FtpData07.NewTaxKubunBeginDate, 2) & "'"
                            If Trim(FtpData07.NewTaxKubun) <> "" Then
                                '省略時、更新対象外
                                dbSQL = dbSQL & ",新消費税区分=" & FtpData07.NewTaxKubun
                            End If
                        '相場品で承認済の時反映日付を最新とする
' edit-sta 2014/06/10
'                        If xTempTbl(COL_HANEI, 0) <> "" _
'                            And (CInt(FtpData01.SoubahinKbn) = 2 And CInt(xTempTbl(COL_SOUBA, 0)) = 2 _
'                            And xTempTbl(COL_KIGYOM, 0) <> "") _
'                            And xTempTbl(COL_K_DAI, 0) = xTempTbl(COL_G_DAI, 0) _
'                            And xTempTbl(COL_K_SYOKU, 0) = xTempTbl(COL_G_SYOKU, 0) _
'                            And xTempTbl(COL_K_CHU, 0) = xTempTbl(COL_G_CHU, 0) _
'                            And xTempTbl(COL_K_SYOKUKANA, 0) = xTempTbl(COL_G_SYOKUKANA, 0) _
'                            And xTempTbl(COL_TORIKAISI, 0) = Left(FtpData01.ToribiFrom, 4) & "/" & Mid(FtpData01.ToribiFrom, 5, 2) & "/" & Right(FtpData01.ToribiFrom, 2) _
'                            And xTempTbl(COL_TORIEND, 0) = Left(FtpData01.ToribiTo, 4) & "/" & Mid(FtpData01.ToribiTo, 5, 2) & "/" & Right(FtpData01.ToribiTo, 2) _
'                            Then
                            If xTempTbl(COL_HANEI, 0) <> "" And (CInt(FtpData01.SoubahinKbn) = 2 And CInt(xTempTbl(COL_SOUBA, 0)) = 2) Then
                                xUpdateFlg = True
' edit-end 2014/06/10
                                xActionType = 2 '業者の登録・更新(自動承認)
                                dbSQL = dbSQL & ",企業反映ﾕｰｻﾞID='gmp330'"
                                dbSQL = dbSQL & ",企業反映日付='" & xNow & "'"
                                xSyounin = 1
                            End If
                        End If
' add-sta 2014/06/10
                    Else
                        '相場品以外の場合は食材ﾙｰﾙマスタの各承認通知に従う
                        If xTempTbl(COL_HANEI, 0) <> "" _
                            And (xTempTbl(COL_NORMAL_UPD_FLG, 0) = 0 And xNkaUriUpdFlg = False) _
                            And ((agRuleData.GSyokuzaiNmSyonin = 2 And xTempTbl(COL_GYOSYA_SYOKU, 0) = Trim(FtpData02.GSyokuNm)) Or agRuleData.GSyokuzaiNmSyonin = 1) _
                            And ((agRuleData.GsyokuzaikanaSyonin = 2 And xTempTbl(COL_GYOSYA_SYOKU_KANA, 0) = Trim(FtpData02.GSyokuNmk)) Or agRuleData.GsyokuzaikanaSyonin = 1) _
                            And ((agRuleData.KikakuSyonin = 2 And xTempTbl(COL_KIKAKU, 0) = Trim(FtpData02.Kikaku)) Or agRuleData.KikakuSyonin = 1 Or agKikakuUpdFlg = 1) _
                            And ((agRuleData.kikakuKanaSyonin = 2 And xTempTbl(COL_KIKAKU_KANA, 0) = Trim(FtpData02.KikakuNmk)) Or agRuleData.kikakuKanaSyonin = 1 Or agKikakuUpdFlg = 1) _
                            And ((agRuleData.HaisoPtnSyonin = 2 And xTempTbl(COL_HAISO_PTN, 0) = FtpData03.HaisoPtnCd) Or agRuleData.HaisoPtnSyonin = 1) _
                            And ((agRuleData.HaisoPtnSyonin = 2 And xTuikaHaisoUpdFlg = False) Or agRuleData.HaisoPtnSyonin = 1) _
                            And ((xTempTbl(COL_SYONIN_STATUS, 0) = 2 Or xTempTbl(COL_SYONIN_STATUS, 0) = 3) And xTempTbl(COL_KIGYO_UPD_FLG, 0) = 0) _
                            Then
                            
                            xUpdateFlg = True
                            xActionType = 2 '業者の登録・更新(自動承認)
                            dbSQL = dbSQL & ",企業反映ﾕｰｻﾞID='gmp330'"
                            dbSQL = dbSQL & ",企業反映日付='" & xNow & "'"
                      
                        End If
' add-end 2014/06/10
                    End If
' add-sta 2014/06/10
                Else
                    '自動承認を行う場合
                    dbSQL = dbSQL & ",新単価開始日='" & Left(FtpData01.Tankabi, 4) & "/" & Mid(FtpData01.Tankabi, 5, 2) & "/" & Right(FtpData01.Tankabi, 2) & "'"
                    dbSQL = dbSQL & ",本部旧売価=" & CCur(FtpData01.HOldUrika) / 100
                    dbSQL = dbSQL & ",本部新売価=" & CCur(FtpData01.HNewUrika) / 100
                    dbSQL = dbSQL & ",店舗旧売価=" & CCur(FtpData01.TOldUrika) / 100
                    dbSQL = dbSQL & ",店舗新売価=" & CCur(FtpData01.TNewUrika) / 100
                    dbSQL = dbSQL & ",発注入数=" & CCur(FtpData01.HacyuIri) / 1000
                    dbSQL = dbSQL & ",消費税区分=" & CCur(FtpData01.Szeikubun)
                    dbSQL = dbSQL & ",発注区分=" & CCur(FtpData01.Hacyukubun)
                    dbSQL = dbSQL & ",物流区分=" & CCur(FtpData01.Buturyukbn)
                    dbSQL = dbSQL & ",店舗旧単価適用区分=" & CCur(FtpData03.TenKTanKbn)
                    dbSQL = dbSQL & ",店舗新単価適用区分=" & CCur(FtpData03.TenSTanKbn)
                    dbSQL = dbSQL & ",相場品区分=" & CInt(FtpData01.SoubahinKbn)
                    dbSQL = dbSQL & ",小数発注=" & FtpData03.ShosuHacchu
                    dbSQL = dbSQL & ",備考='" & Trim(FtpData07.GyoshaBiko) & "'"
                    dbSQL = dbSQL & ",取扱開始日='" & Left(FtpData01.ToribiFrom, 4) & "/" & Mid(FtpData01.ToribiFrom, 5, 2) & "/" & Right(FtpData01.ToribiFrom, 2) & "'"
                    dbSQL = dbSQL & ",取扱終了日='" & Left(FtpData01.ToribiTo, 4) & "/" & Mid(FtpData01.ToribiTo, 5, 2) & "/" & Right(FtpData01.ToribiTo, 2) & "'"
                    If Not (agKikakuUpdFlg = 1 And CLng(FtpData01.HacyuTan) = 9999) Then
                        dbSQL = dbSQL & ",発注単位=" & FtpData01.HacyuTan
                    End If
                    If Not (agKikakuUpdFlg = 1 And CLng(FtpData01.TankaTani) = 9999) Then
                        dbSQL = dbSQL & ",単価単位=" & FtpData01.TankaTani
                    End If
                    dbSQL = dbSQL & ",新消費税区分開始日='" & Left(FtpData07.NewTaxKubunBeginDate, 4) & "/" & Mid(FtpData07.NewTaxKubunBeginDate, 5, 2) & "/" & Right(FtpData07.NewTaxKubunBeginDate, 2) & "'"
                    If Trim(FtpData07.NewTaxKubun) <> "" Then
                        '省略時、更新対象外
                        dbSQL = dbSQL & ",新消費税区分=" & FtpData07.NewTaxKubun
                    End If

                    dbSQL = dbSQL & ",企業反映ﾕｰｻﾞID='gmp330'"
                    dbSQL = dbSQL & ",企業反映日付='" & xNow & "'"
                    
                    xUpdateFlg = True
                    xActionType = 2 '業者の登録・更新(自動承認)
                
                End If
' add-end 2014/06/10

                dbSQL = dbSQL & " WHERE 業者CD=" & FtpData01.GyousyaCd
                dbSQL = dbSQL & "   AND 企業CD=" & FtpData01.KigyouCd
                dbSQL = dbSQL & "   AND 業者食材CD='" & FtpData01.GyousyaSCd & "'"

                adoConn.Execute dbSQL
                
' del-sta 2014/06/10
'ストアド呼び出しのタイミングを他テーブル更新後へ変更
'                    'プロシージャ[PM_業者企業食材_承認履歴_登録更新]の呼び出し
'                    With adoCmd
'                        Set .ActiveConnection = adoConn
'                        .CommandTimeout = 120
'                        .CommandType = 4
'                        .CommandText = "PM_業者企業食材_承認履歴_登録更新"
'                        'ﾊﾟﾗﾒｰﾀ設定
'                        .Parameters.Append .CreateParameter("R_value", 3, 4)                          '実行結果
'                        .Parameters.Append .CreateParameter("intActionType", 3, 1, , xActionType)     '処理タイプ
'                        .Parameters.Append .CreateParameter("numShokuzaiId", 3, 1, , xShokuzaiId)     '食材ID
'                        .Parameters.Append .CreateParameter("varProgramId", 200, 1, 8, "gmp330")      'プログラムID
'                        .Parameters.Append .CreateParameter("varUserId", 200, 1, 8, "gmp330")         'ﾕｰｻﾞID
'                        .Parameters.Append .CreateParameter("varUpdateDate", 200, 1, 19, xNow)        '更新日時
'                        '実行
'                        .Execute
'                        'ｴﾗｰｺｰﾄﾞｾｯﾄ
'                        If .Parameters("R_Value").Value = "" Then
'                            xError = 99
'                        Else
'                            xError = .Parameters("R_Value").Value
'                        End If
'                        If xError <> 0 Then
'                            Set adoCmd = Nothing
'                            GoTo ErrordataUpdProc
'                        End If
'                    End With
' del-end 2014/06/10
                agUpdCnt = agUpdCnt + 1
            End If

' add-sta 2014/06/10
            If xJidoShoninFlg = True Then
                dbSQL = " SELECT"
                dbSQL = dbSQL & " 企業CD"
                dbSQL = dbSQL & ",企業食材CD"
                dbSQL = dbSQL & ",旧食材ID"
                dbSQL = dbSQL & ",新食材ID"
                dbSQL = dbSQL & ",新仕入先開始日"
                dbSQL = dbSQL & ",CASE WHEN 企業食材名称 = '" & Trim(FtpData03.KSyokuNm) & "'"
                dbSQL = dbSQL & "   AND 企業食材ｶﾅ名称 = '" & Trim(FtpData03.KSyokuNmk) & "'"
' Add -S- Rev 14.10.15
                If CInt(FtpData03.Daibunrui) <> 0 Then
' Add -E- Rev 14.10.15
                    dbSQL = dbSQL & "   AND 大分類CD = " & FtpData03.Daibunrui
' Add -S- Rev 14.10.15
                End If
' Add -E- Rev 14.10.15
                dbSQL = dbSQL & "   AND 中分類CD = " & FtpData03.Chubunrui
                dbSQL = dbSQL & " THEN 0 ELSE 1 END AS 更新ﾌﾗｸﾞ"
                dbSQL = dbSQL & " FROM M_企業食材"
                dbSQL = dbSQL & " WHERE 企業CD = " & FtpData01.KigyouCd
                dbSQL = dbSQL & "   AND 企業食材CD = '" & Trim(FtpData01.KigyouSCd) & "'"
                
                Select Case cDaoSel2Mem(dbSQL, xTempTbl_MKS())
                Case SQL_NG
                    GoTo ErrordataUpdProc
            
                Case SQL_DATA_NONE
                    'M_企業食材登録
                    dbSQL = "INSERT INTO M_企業食材 ("
                    dbSQL = dbSQL & " 企業CD "
                    dbSQL = dbSQL & ",企業食材CD "
                    dbSQL = dbSQL & ",企業食材名称 "
                    dbSQL = dbSQL & ",企業食材ｶﾅ名称 "
                    dbSQL = dbSQL & ",半製品区分 "
                    dbSQL = dbSQL & ",新仕入先開始日 "
                    dbSQL = dbSQL & ",旧食材ID "
                    dbSQL = dbSQL & ",新食材ID "
                    dbSQL = dbSQL & ",大分類CD "
                    dbSQL = dbSQL & ",中分類CD "
                    dbSQL = dbSQL & ",配送区分 "
                    dbSQL = dbSQL & ",配送部門CD "
                    dbSQL = dbSQL & ",調理単位CD "
                    dbSQL = dbSQL & ",調理倍率 "
                    dbSQL = dbSQL & ",廃棄率 "
                    dbSQL = dbSQL & ",仕入区分 "
                    dbSQL = dbSQL & ",経費区分 "
                    dbSQL = dbSQL & ",棚番CD "
                    dbSQL = dbSQL & ",本部在庫単位 "
                    dbSQL = dbSQL & ",本部発注単位 "
                    dbSQL = dbSQL & ",本部入数 "
                    dbSQL = dbSQL & ",新振替単価開始日 "
                    dbSQL = dbSQL & ",振替単価適用区分 "
                    dbSQL = dbSQL & ",振替単価 "
                    dbSQL = dbSQL & ",新振替単価適用区分 "
                    dbSQL = dbSQL & ",新振替単価 "
                    dbSQL = dbSQL & ",半製品原価 "
                    dbSQL = dbSQL & ",本部配送ﾊﾟﾀｰﾝCD "
                    dbSQL = dbSQL & ",商品区分 "
                    dbSQL = dbSQL & ",自社管理項目 "
                    dbSQL = dbSQL & ",ロス管理対象区分 "
                    dbSQL = dbSQL & ",新半製品開始日 "
                    dbSQL = dbSQL & ",新半製品原価 "
                    dbSQL = dbSQL & ",食材親CD "
                    dbSQL = dbSQL & ",ﾕｰｻﾞID "
                    dbSQL = dbSQL & ",更新日付 "
                    dbSQL = dbSQL & ",最終更新ﾕｰｻﾞID "
                    dbSQL = dbSQL & ",最終更新日付 "
                    dbSQL = dbSQL & ",最終更新利用者区分 "
                    dbSQL = dbSQL & ",最終更新ｽﾃｰﾀｽ "
                    dbSQL = dbSQL & ") VALUES ( "
                    dbSQL = dbSQL & " " & FtpData01.KigyouCd & " "
                    dbSQL = dbSQL & ",'" & Trim(FtpData01.KigyouSCd) & "' "
                    dbSQL = dbSQL & ",'" & Trim(FtpData03.KSyokuNm) & "' "
                    dbSQL = dbSQL & ",'" & Trim(FtpData03.KSyokuNmk) & "' "
                    dbSQL = dbSQL & ",0 "
                    dbSQL = dbSQL & ",'9999/99/99' "
                    dbSQL = dbSQL & "," & xShokuzaiId & " "
                    dbSQL = dbSQL & ",0 "
                    dbSQL = dbSQL & "," & FtpData03.Daibunrui & " "
                    dbSQL = dbSQL & "," & FtpData03.Chubunrui & " "
                    dbSQL = dbSQL & ",0 "
                    dbSQL = dbSQL & ",0 "
                    dbSQL = dbSQL & ",12 "
                    dbSQL = dbSQL & ",1 "
                    dbSQL = dbSQL & ",0 "
                    dbSQL = dbSQL & ",0 "
                    dbSQL = dbSQL & ",0 "
                    dbSQL = dbSQL & ",0 "
                    dbSQL = dbSQL & ",0 "
                    dbSQL = dbSQL & ",0 "
                    dbSQL = dbSQL & ",1 "
                    dbSQL = dbSQL & ",'9999/99/99' "
                    dbSQL = dbSQL & ",2 "
                    dbSQL = dbSQL & ",0 "
                    dbSQL = dbSQL & ",2 "
                    dbSQL = dbSQL & ",0 "
                    dbSQL = dbSQL & ",0 "
                    dbSQL = dbSQL & ",0 "
                    dbSQL = dbSQL & ",1"
                    dbSQL = dbSQL & ",'' "
                    dbSQL = dbSQL & ",1 "
                    dbSQL = dbSQL & ",'9999/99/99'"
                    dbSQL = dbSQL & ",0 "
                    dbSQL = dbSQL & ",'' "
                    dbSQL = dbSQL & ",'gmp330'"
                    dbSQL = dbSQL & ",'" & Format(Now, "YYYY/MM/DD HH:NN:SS") & "'"
                    dbSQL = dbSQL & ",'" & LAST_UPDATE_USER_ID & "' "
                    dbSQL = dbSQL & ",'" & xLastUpdateDate & "' "
                    dbSQL = dbSQL & "," & LAST_UPDATE_COM_TYPE
                    dbSQL = dbSQL & "," & LAST_UPDATE_STATUS
                    dbSQL = dbSQL & ")"
                    
                    adoConn.Execute dbSQL

                Case SQL_SUCCESS
                    'M_企業食材更新(ファイルとテーブルに差異があり、M_企業仕入先の業者委任ﾌﾗｸﾞ=1の場合更新を行う)
                    
                    If xTempTbl_MKS(5, 0) = 1 And agGyosyaIninFlg = 1 Then
                        dbSQL = "UPDATE M_企業食材 SET"
                        dbSQL = dbSQL & " 企業食材名称='" & Trim(FtpData03.KSyokuNm) & "'"
                        dbSQL = dbSQL & ",企業食材ｶﾅ名称='" & Trim(FtpData03.KSyokuNmk) & "'"
' Add -S- Rev 14.10.15
                        If CInt(FtpData03.Daibunrui) <> 0 Then
' Add -E- Rev 14.10.15
                            dbSQL = dbSQL & ",大分類CD=" & FtpData03.Daibunrui
' Add -S- Rev 14.10.15
                        End If
' Add -E- Rev 14.10.15
                        dbSQL = dbSQL & ",中分類CD=" & FtpData03.Chubunrui
                        dbSQL = dbSQL & ",ﾕｰｻﾞID='gmp330'"
                        dbSQL = dbSQL & ",更新日付='" & Format(Now, "YYYY/MM/DD HH:NN:SS") & "'"
                        dbSQL = dbSQL & ",最終更新ﾕｰｻﾞID='" & LAST_UPDATE_USER_ID & "' "
                        dbSQL = dbSQL & ",最終更新日付='" & xLastUpdateDate & "' "
                        dbSQL = dbSQL & ",最終更新利用者区分=" & LAST_UPDATE_COM_TYPE
                        dbSQL = dbSQL & ",最終更新ｽﾃｰﾀｽ=" & LAST_UPDATE_STATUS
                        dbSQL = dbSQL & "WHERE 企業CD = " & FtpData01.KigyouCd
                        dbSQL = dbSQL & "  AND 企業食材CD = '" & Trim(FtpData01.KigyouSCd) & "'"
                
                        adoConn.Execute dbSQL
                    End If
                End Select
            End If
' add-end 2014/06/10
    
    End Select

    '食材IDから企業食材マスタと紐づけられている企業食材CDを取得
    dbSQL = "SELECT TOP 1 "
    dbSQL = dbSQL & " ISNULL(食材店舗単価_新.企業食材CD, "
    dbSQL = dbSQL & "   ISNULL(食材店舗単価_旧.企業食材CD, "
    dbSQL = dbSQL & "       ISNULL(食材地区単価_新.企業食材CD, "
    dbSQL = dbSQL & "           ISNULL(食材地区単価_旧.企業食材CD, "
    dbSQL = dbSQL & "               ISNULL(企業食材_新.企業食材CD, "
    dbSQL = dbSQL & "                   ISNULL(企業食材_旧.企業食材CD, '')))))) AS 企業食材CD "
    dbSQL = dbSQL & " FROM M_業者企業食材 "
    dbSQL = dbSQL & " LEFT JOIN M_企業食材 AS 企業食材_旧 "
    dbSQL = dbSQL & "   ON 企業食材_旧.旧食材ID = M_業者企業食材.食材ID "
    
    dbSQL = dbSQL & " LEFT JOIN M_企業食材 AS 企業食材_新 "
    dbSQL = dbSQL & "   ON 企業食材_新.新食材ID = M_業者企業食材.食材ID "
    
    dbSQL = dbSQL & " LEFT JOIN M_食材地区単価 AS 食材地区単価_旧 "
    dbSQL = dbSQL & "   ON 食材地区単価_旧.旧食材ID = M_業者企業食材.食材ID "
    
    dbSQL = dbSQL & " LEFT JOIN M_食材地区単価 AS 食材地区単価_新 "
    dbSQL = dbSQL & "   ON 食材地区単価_新.新食材ID = M_業者企業食材.食材ID "
    
    dbSQL = dbSQL & " LEFT JOIN M_食材店舗単価 AS 食材店舗単価_旧 "
    dbSQL = dbSQL & "   ON 食材店舗単価_旧.旧食材ID = M_業者企業食材.食材ID "
    
    dbSQL = dbSQL & " LEFT JOIN M_食材店舗単価 AS 食材店舗単価_新 "
    dbSQL = dbSQL & "   ON 食材店舗単価_新.新食材ID = M_業者企業食材.食材ID "
    
    dbSQL = dbSQL & " WHERE M_業者企業食材.食材ID = " & xShokuzaiId
    
    Select Case cDaoSel2Mem(dbSQL, xTempTbl_ID())
    Case SQL_NG, SQL_DATA_NONE
        GoTo ErrordataUpdProc
    Case Else
        If Trim(xTempTbl_ID(0, 0)) <> "" Then
            '紐づきあり
            xLinked = True
        Else
            '紐づきなし
            xLinked = False
        End If
    
    End Select
    
    
    If FtpData08.ShiyoKbn2ka = "1" Then
        '2価を使用する場合、データ更新・登録
        
        dbSQL = "SELECT "
        dbSQL = dbSQL & " 食材ID "
        dbSQL = dbSQL & ",食材ID枝番 "
        dbSQL = dbSQL & ",CASE WHEN 本部旧売価 = " & CCur(FtpData08.HOldUrika2) / 100 & " "
        dbSQL = dbSQL & "   AND 店舗旧売価 = " & CCur(FtpData08.TOldUrika2) / 100 & " "
        dbSQL = dbSQL & "   AND 店舗旧単価適用区分 = " & FtpData08.TOldTankaKbn2 & " "
        dbSQL = dbSQL & "   AND 新単価開始日 = '" & Left(FtpData01.Tankabi, 4) & "/" & Mid(FtpData01.Tankabi, 5, 2) & "/" & Right(FtpData01.Tankabi, 2) & "' "
        dbSQL = dbSQL & "   AND 本部新売価 = " & CCur(FtpData08.HNewUrika2) / 100 & " "
        dbSQL = dbSQL & "   AND 店舗新売価 = " & CCur(FtpData08.TNewUrika2) / 100 & " "
        dbSQL = dbSQL & "   AND 店舗新単価適用区分 = " & FtpData08.TNewTankaKbn2 & " "
        dbSQL = dbSQL & "   AND 発注入数 = " & CCur(FtpData08.HacyuIri2) / 1000 & " "
        dbSQL = dbSQL & "   AND 発注単位 = " & FtpData08.HacyuTan2 & " "
        dbSQL = dbSQL & "   AND 業者本部旧売価 = " & CCur(FtpData08.HOldUrika2) / 100 & " "
        dbSQL = dbSQL & "   AND 業者店舗旧売価 = " & CCur(FtpData08.TOldUrika2) / 100 & " "
        dbSQL = dbSQL & "   AND 業者店舗旧単価適用区分 = " & FtpData08.TOldTankaKbn2 & " "
        dbSQL = dbSQL & "   AND 業者本部新売価 = " & CCur(FtpData08.HNewUrika2) / 100 & " "
        dbSQL = dbSQL & "   AND 業者店舗新売価 = " & CCur(FtpData08.TNewUrika2) / 100 & " "
        dbSQL = dbSQL & "   AND 業者店舗新単価適用区分 = " & FtpData08.TNewTankaKbn2 & " "
        dbSQL = dbSQL & "   AND 備考 = '" & Trim(FtpData09.GyoshaBiko) & "' "
        dbSQL = dbSQL & "   AND 業者備考 = '" & Trim(FtpData09.GyoshaBiko) & "' "
        If agKikakuUpdFlg <> 1 Then     '企業に規格を委任している場合は対象外
            dbSQL = dbSQL & "   AND 規格 = '" & Trim(FtpData02.Kikaku) & "' "
            dbSQL = dbSQL & "   AND 規格ｶﾅ名称 = '" & Trim(FtpData02.KikakuNmk) & "' "
        End If
        dbSQL = dbSQL & " THEN 0 ELSE 1 END AS 更新ﾌﾗｸﾞ "
        dbSQL = dbSQL & "FROM M_業者企業食材_単価 "
        dbSQL = dbSQL & "WHERE 食材ID = " & xShokuzaiId
        dbSQL = dbSQL & "  AND 食材ID枝番 = 2"

        Select Case cDaoSel2Mem(dbSQL, xTemp_Tbl_Tanka())
        Case SQL_NG
            GoTo ErrordataUpdProc
        Case SQL_DATA_NONE
            'M_業者企業食材_単価新規登録
            dbSQL = "INSERT INTO M_業者企業食材_単価 ("
            dbSQL = dbSQL & " 食材ID "
            dbSQL = dbSQL & ",食材ID枝番 "
            dbSQL = dbSQL & ",規格 "
            dbSQL = dbSQL & ",規格ｶﾅ名称 "
            dbSQL = dbSQL & ",取扱開始日 "
            dbSQL = dbSQL & ",取扱終了日 "
            dbSQL = dbSQL & ",本部旧売価 "
            dbSQL = dbSQL & ",店舗旧売価 "
            dbSQL = dbSQL & ",店舗旧単価適用区分 "
            dbSQL = dbSQL & ",新単価開始日 "
            dbSQL = dbSQL & ",本部新売価 "
            dbSQL = dbSQL & ",店舗新売価 "
            dbSQL = dbSQL & ",店舗新単価適用区分 "
            dbSQL = dbSQL & ",前回本部旧売価 "
            dbSQL = dbSQL & ",前回店舗旧売価 "
            dbSQL = dbSQL & ",前回新単価開始日 "
            dbSQL = dbSQL & ",前回本部新売価 "
            dbSQL = dbSQL & ",前回店舗新売価 "
            dbSQL = dbSQL & ",発注入数 "
            dbSQL = dbSQL & ",発注単位 "
            '業者-S
            dbSQL = dbSQL & ",業者取扱開始日 "
            dbSQL = dbSQL & ",業者取扱終了日 "
            dbSQL = dbSQL & ",業者本部旧売価 "
            dbSQL = dbSQL & ",業者店舗旧売価 "
            dbSQL = dbSQL & ",業者店舗旧単価適用区分 "
            dbSQL = dbSQL & ",業者新単価開始日 "
            dbSQL = dbSQL & ",業者本部新売価 "
            dbSQL = dbSQL & ",業者店舗新売価 "
            dbSQL = dbSQL & ",業者店舗新単価適用区分 "
            dbSQL = dbSQL & ",業者前回本部旧売価 "
            dbSQL = dbSQL & ",業者前回店舗旧売価 "
            dbSQL = dbSQL & ",業者前回新単価開始日 "
            dbSQL = dbSQL & ",業者前回本部新売価 "
            dbSQL = dbSQL & ",業者前回店舗新売価 "
            dbSQL = dbSQL & ",業者発注入数 "
            dbSQL = dbSQL & ",業者発注単位 "
            '業者-E
            dbSQL = dbSQL & ",備考 "
            dbSQL = dbSQL & ",業者備考 "
            dbSQL = dbSQL & ",最終更新ﾕｰｻﾞID "
            dbSQL = dbSQL & ",最終更新日付 "
            dbSQL = dbSQL & ",最終更新利用者区分 "
            dbSQL = dbSQL & ",最終更新ｽﾃｰﾀｽ "
            dbSQL = dbSQL & ") VALUES ( "
            dbSQL = dbSQL & " " & xShokuzaiId
            dbSQL = dbSQL & ",2"
            dbSQL = dbSQL & ",'" & Trim(FtpData02.Kikaku) & "'"
            dbSQL = dbSQL & ",'" & Trim(FtpData02.KikakuNmk) & "'"
            dbSQL = dbSQL & ",'" & Left(FtpData01.ToribiFrom, 4) & "/" & Mid(FtpData01.ToribiFrom, 5, 2) & "/" & Right(FtpData01.ToribiFrom, 2) & "'"
            dbSQL = dbSQL & ",'" & Left(FtpData01.ToribiTo, 4) & "/" & Mid(FtpData01.ToribiTo, 5, 2) & "/" & Right(FtpData01.ToribiTo, 2) & "'"
            dbSQL = dbSQL & "," & CCur(FtpData08.HOldUrika2) / 100
            dbSQL = dbSQL & "," & CCur(FtpData08.TOldUrika2) / 100
            dbSQL = dbSQL & "," & FtpData08.TOldTankaKbn2
            dbSQL = dbSQL & ",'" & Left(FtpData01.Tankabi, 4) & "/" & Mid(FtpData01.Tankabi, 5, 2) & "/" & Right(FtpData01.Tankabi, 2) & "'"
            dbSQL = dbSQL & "," & CCur(FtpData08.HNewUrika2) / 100
            dbSQL = dbSQL & "," & CCur(FtpData08.TNewUrika2) / 100
            dbSQL = dbSQL & "," & FtpData08.TNewTankaKbn2
            dbSQL = dbSQL & ",0"
            dbSQL = dbSQL & ",0"
            dbSQL = dbSQL & ",'9999/99/99'"
            dbSQL = dbSQL & ",0"
            dbSQL = dbSQL & ",0"
            dbSQL = dbSQL & "," & CCur(FtpData08.HacyuIri2) / 1000
            dbSQL = dbSQL & "," & FtpData08.HacyuTan2
            '業者-S
            dbSQL = dbSQL & ",'" & Left(FtpData01.ToribiFrom, 4) & "/" & Mid(FtpData01.ToribiFrom, 5, 2) & "/" & Right(FtpData01.ToribiFrom, 2) & "'"
            dbSQL = dbSQL & ",'" & Left(FtpData01.ToribiTo, 4) & "/" & Mid(FtpData01.ToribiTo, 5, 2) & "/" & Right(FtpData01.ToribiTo, 2) & "'"
            dbSQL = dbSQL & "," & CCur(FtpData08.HOldUrika2) / 100
            dbSQL = dbSQL & "," & CCur(FtpData08.TOldUrika2) / 100
            dbSQL = dbSQL & "," & FtpData08.TOldTankaKbn2
            dbSQL = dbSQL & ",'" & Left(FtpData01.Tankabi, 4) & "/" & Mid(FtpData01.Tankabi, 5, 2) & "/" & Right(FtpData01.Tankabi, 2) & "'"
            dbSQL = dbSQL & "," & CCur(FtpData08.HNewUrika2) / 100
            dbSQL = dbSQL & "," & CCur(FtpData08.TNewUrika2) / 100
            dbSQL = dbSQL & "," & FtpData08.TNewTankaKbn2
            dbSQL = dbSQL & ",0"
            dbSQL = dbSQL & ",0"
            dbSQL = dbSQL & ",'9999/99/99'"
            dbSQL = dbSQL & ",0"
            dbSQL = dbSQL & ",0"
            dbSQL = dbSQL & "," & CCur(FtpData08.HacyuIri2) / 1000
            dbSQL = dbSQL & "," & FtpData08.HacyuTan2
            '業者-E
            dbSQL = dbSQL & ",'" & Trim(FtpData09.GyoshaBiko) & "'"
            dbSQL = dbSQL & ",'" & Trim(FtpData09.GyoshaBiko) & "'"
            dbSQL = dbSQL & ",'" & LAST_UPDATE_USER_ID & "' "
            dbSQL = dbSQL & ",'" & xLastUpdateDate & "' "
            dbSQL = dbSQL & "," & LAST_UPDATE_COM_TYPE
            dbSQL = dbSQL & "," & LAST_UPDATE_STATUS
            dbSQL = dbSQL & ")"
            
            adoConn.Execute dbSQL
        
        Case SQL_SUCCESS
        
            If xLinked Then
                'M_企業食材と紐付きありの場合
                If (agJidoShoninKbn = 2 Or agJidoShoninKbn = 3) And CInt(xTemp_Tbl_Tanka(2, 0)) = 1 Then
                    xJidoShoninFlg = True       '自動承認処理を行う
                End If
            End If
            
            'M_業者企業食材_単価更新
            If CInt(xTemp_Tbl_Tanka(2, 0)) = 1 Then
                'ファイルとテーブルに差異がある場合のみ更新を行う
                dbSQL = "UPDATE M_業者企業食材_単価 SET"
                dbSQL = dbSQL & " 取扱開始日='" & Left(FtpData01.ToribiFrom, 4) & "/" & Mid(FtpData01.ToribiFrom, 5, 2) & "/" & Right(FtpData01.ToribiFrom, 2) & "'"
                dbSQL = dbSQL & ",取扱終了日='" & Left(FtpData01.ToribiTo, 4) & "/" & Mid(FtpData01.ToribiTo, 5, 2) & "/" & Right(FtpData01.ToribiTo, 2) & "'"
                dbSQL = dbSQL & ",新単価開始日='" & Left(FtpData01.Tankabi, 4) & "/" & Mid(FtpData01.Tankabi, 5, 2) & "/" & Right(FtpData01.Tankabi, 2) & "'"
                dbSQL = dbSQL & ",業者取扱開始日='" & Left(FtpData01.ToribiFrom, 4) & "/" & Mid(FtpData01.ToribiFrom, 5, 2) & "/" & Right(FtpData01.ToribiFrom, 2) & "'"
                dbSQL = dbSQL & ",業者取扱終了日='" & Left(FtpData01.ToribiTo, 4) & "/" & Mid(FtpData01.ToribiTo, 5, 2) & "/" & Right(FtpData01.ToribiTo, 2) & "'"
                dbSQL = dbSQL & ",業者本部旧売価=" & CCur(FtpData08.HOldUrika2) / 100
                dbSQL = dbSQL & ",業者店舗旧売価=" & CCur(FtpData08.TOldUrika2) / 100
                dbSQL = dbSQL & ",業者店舗旧単価適用区分=" & FtpData08.TOldTankaKbn2
                dbSQL = dbSQL & ",業者新単価開始日='" & Left(FtpData01.Tankabi, 4) & "/" & Mid(FtpData01.Tankabi, 5, 2) & "/" & Right(FtpData01.Tankabi, 2) & "'"
                dbSQL = dbSQL & ",業者本部新売価=" & CCur(FtpData08.HNewUrika2) / 100
                dbSQL = dbSQL & ",業者店舗新売価=" & CCur(FtpData08.TNewUrika2) / 100
                dbSQL = dbSQL & ",業者店舗新単価適用区分=" & FtpData08.TNewTankaKbn2
                dbSQL = dbSQL & ",業者発注入数=" & CCur(FtpData08.HacyuIri2) / 1000
                dbSQL = dbSQL & ",業者発注単位=" & FtpData08.HacyuTan2
                dbSQL = dbSQL & ",業者備考='" & Trim(FtpData09.GyoshaBiko) & "' "
                dbSQL = dbSQL & ",最終更新ﾕｰｻﾞID='" & LAST_UPDATE_USER_ID & "' "
                dbSQL = dbSQL & ",最終更新日付='" & xLastUpdateDate & "' "
                dbSQL = dbSQL & ",最終更新利用者区分=" & LAST_UPDATE_COM_TYPE
                dbSQL = dbSQL & ",最終更新ｽﾃｰﾀｽ=" & LAST_UPDATE_STATUS
                If agKikakuUpdFlg <> 1 Then     '企業に規格を委任している場合は更新しない
                    dbSQL = dbSQL & ",規格='" & Trim(FtpData02.Kikaku) & "'"
                    dbSQL = dbSQL & ",規格ｶﾅ名称='" & Trim(FtpData02.KikakuNmk) & "'"
                End If
                
                '
                '企業項目更新判定(自動承認 or 食材への紐付けが行われていない or 食材が承認済みで通知が不要の場合に更新)
                If xJidoShoninFlg = True Or xLinked = False Or xSyounin = 1 Then
                    dbSQL = dbSQL & ",本部旧売価=" & CCur(FtpData08.HOldUrika2) / 100
                    dbSQL = dbSQL & ",店舗旧売価=" & CCur(FtpData08.TOldUrika2) / 100
                    dbSQL = dbSQL & ",店舗旧単価適用区分=" & FtpData08.TOldTankaKbn2
                    dbSQL = dbSQL & ",本部新売価=" & CCur(FtpData08.HNewUrika2) / 100
                    dbSQL = dbSQL & ",店舗新売価=" & CCur(FtpData08.TNewUrika2) / 100
                    dbSQL = dbSQL & ",店舗新単価適用区分=" & FtpData08.TNewTankaKbn2
                    dbSQL = dbSQL & ",発注入数=" & CCur(FtpData08.HacyuIri2) / 1000
                    dbSQL = dbSQL & ",発注単位=" & FtpData08.HacyuTan2
                    dbSQL = dbSQL & ",備考='" & Trim(FtpData09.GyoshaBiko) & "' "
                End If
                
                dbSQL = dbSQL & "WHERE 食材ID = " & xShokuzaiId
                dbSQL = dbSQL & "  AND 食材ID枝番 = 2"

                adoConn.Execute dbSQL

            End If
        End Select

    Else
        '2価を使用しない場合、データ削除
        
        dbSQL = "SELECT "
        dbSQL = dbSQL & " 食材ID "
        dbSQL = dbSQL & ",食材ID枝番 "
        dbSQL = dbSQL & "FROM M_業者企業食材_単価 "
        dbSQL = dbSQL & "WHERE 食材ID = " & xShokuzaiId
        dbSQL = dbSQL & "  AND 食材ID枝番 = 2"

        Select Case cDaoSel2Mem(dbSQL, xTemp_Tbl_Tanka())
        Case SQL_NG
            GoTo ErrordataUpdProc
        Case SQL_DATA_NONE
            'データがない場合、削除処理無し
        Case SQL_SUCCESS
            'M_業者企業食材_単価削除
            dbSQL = "DELETE FROM M_業者企業食材_単価 "
            dbSQL = dbSQL & " WHERE 食材ID = " & xShokuzaiId
            dbSQL = dbSQL & "   AND 食材ID枝番 = 2"
        
            adoConn.Execute dbSQL
        End Select
    
    End If

    If FtpData08.ShiyoKbn3ka = "1" Then
        '3価を使用する場合、データ更新・登録
        
        dbSQL = "SELECT "
        dbSQL = dbSQL & " 食材ID "
        dbSQL = dbSQL & ",食材ID枝番 "
        dbSQL = dbSQL & ",CASE WHEN 本部旧売価 = " & CCur(FtpData08.HOldUrika3) / 100 & " "
        dbSQL = dbSQL & "   AND 店舗旧売価 = " & CCur(FtpData08.TOldUrika3) / 100 & " "
        dbSQL = dbSQL & "   AND 店舗旧単価適用区分 = " & FtpData08.TOldTankaKbn3 & " "
        dbSQL = dbSQL & "   AND 新単価開始日 = '" & Left(FtpData01.Tankabi, 4) & "/" & Mid(FtpData01.Tankabi, 5, 2) & "/" & Right(FtpData01.Tankabi, 2) & "' "
        dbSQL = dbSQL & "   AND 本部新売価 = " & CCur(FtpData08.HNewUrika3) / 100 & " "
        dbSQL = dbSQL & "   AND 店舗新売価 = " & CCur(FtpData08.TNewUrika3) / 100 & " "
        dbSQL = dbSQL & "   AND 店舗新単価適用区分 = " & FtpData08.TNewTankaKbn3 & " "
        dbSQL = dbSQL & "   AND 発注入数 = " & CCur(FtpData08.HacyuIri3) / 1000 & " "
        dbSQL = dbSQL & "   AND 発注単位 = " & FtpData08.HacyuTan3 & " "
        dbSQL = dbSQL & "   AND 業者本部旧売価 = " & CCur(FtpData08.HOldUrika3) / 100 & " "
        dbSQL = dbSQL & "   AND 業者店舗旧売価 = " & CCur(FtpData08.TOldUrika3) / 100 & " "
        dbSQL = dbSQL & "   AND 業者店舗旧単価適用区分 = " & FtpData08.TOldTankaKbn3 & " "
        dbSQL = dbSQL & "   AND 業者本部新売価 = " & CCur(FtpData08.HNewUrika3) / 100 & " "
        dbSQL = dbSQL & "   AND 業者店舗新売価 = " & CCur(FtpData08.TNewUrika3) / 100 & " "
        dbSQL = dbSQL & "   AND 業者店舗新単価適用区分 = " & FtpData08.TNewTankaKbn3 & " "
        dbSQL = dbSQL & "   AND 備考 = '" & FtpData10.GyoshaBiko & "' "
        dbSQL = dbSQL & "   AND 業者備考 = '" & FtpData10.GyoshaBiko & "' "
        If agKikakuUpdFlg <> 1 Then     '企業に規格を委任している場合は対象外
            dbSQL = dbSQL & "   AND 規格 = '" & Trim(FtpData02.Kikaku) & "' "
            dbSQL = dbSQL & "   AND 規格ｶﾅ名称 = '" & Trim(FtpData02.KikakuNmk) & "' "
        End If
        dbSQL = dbSQL & " THEN 0 ELSE 1 END AS 更新ﾌﾗｸﾞ "
        dbSQL = dbSQL & "FROM M_業者企業食材_単価 "
        dbSQL = dbSQL & "WHERE 食材ID = " & xShokuzaiId
        dbSQL = dbSQL & "  AND 食材ID枝番 = 3"

        Select Case cDaoSel2Mem(dbSQL, xTemp_Tbl_Tanka())
        Case SQL_NG
            GoTo ErrordataUpdProc
        Case SQL_DATA_NONE
            'M_業者企業食材_単価新規登録
            dbSQL = "INSERT INTO M_業者企業食材_単価 ("
            dbSQL = dbSQL & " 食材ID "
            dbSQL = dbSQL & ",食材ID枝番 "
            dbSQL = dbSQL & ",規格 "
            dbSQL = dbSQL & ",規格ｶﾅ名称 "
            dbSQL = dbSQL & ",取扱開始日 "
            dbSQL = dbSQL & ",取扱終了日 "
            dbSQL = dbSQL & ",本部旧売価 "
            dbSQL = dbSQL & ",店舗旧売価 "
            dbSQL = dbSQL & ",店舗旧単価適用区分 "
            dbSQL = dbSQL & ",新単価開始日 "
            dbSQL = dbSQL & ",本部新売価 "
            dbSQL = dbSQL & ",店舗新売価 "
            dbSQL = dbSQL & ",店舗新単価適用区分 "
            dbSQL = dbSQL & ",前回本部旧売価 "
            dbSQL = dbSQL & ",前回店舗旧売価 "
            dbSQL = dbSQL & ",前回新単価開始日 "
            dbSQL = dbSQL & ",前回本部新売価 "
            dbSQL = dbSQL & ",前回店舗新売価 "
            dbSQL = dbSQL & ",発注入数 "
            dbSQL = dbSQL & ",発注単位 "
            '業者-S
            dbSQL = dbSQL & ",業者取扱開始日 "
            dbSQL = dbSQL & ",業者取扱終了日 "
            dbSQL = dbSQL & ",業者本部旧売価 "
            dbSQL = dbSQL & ",業者店舗旧売価 "
            dbSQL = dbSQL & ",業者店舗旧単価適用区分 "
            dbSQL = dbSQL & ",業者新単価開始日 "
            dbSQL = dbSQL & ",業者本部新売価 "
            dbSQL = dbSQL & ",業者店舗新売価 "
            dbSQL = dbSQL & ",業者店舗新単価適用区分 "
            dbSQL = dbSQL & ",業者前回本部旧売価 "
            dbSQL = dbSQL & ",業者前回店舗旧売価 "
            dbSQL = dbSQL & ",業者前回新単価開始日 "
            dbSQL = dbSQL & ",業者前回本部新売価 "
            dbSQL = dbSQL & ",業者前回店舗新売価 "
            dbSQL = dbSQL & ",業者発注入数 "
            dbSQL = dbSQL & ",業者発注単位 "
            '業者-E
            dbSQL = dbSQL & ",備考 "
            dbSQL = dbSQL & ",業者備考 "
            dbSQL = dbSQL & ",最終更新ﾕｰｻﾞID "
            dbSQL = dbSQL & ",最終更新日付 "
            dbSQL = dbSQL & ",最終更新利用者区分 "
            dbSQL = dbSQL & ",最終更新ｽﾃｰﾀｽ "
            dbSQL = dbSQL & ") VALUES ( "
            dbSQL = dbSQL & " " & xShokuzaiId
            dbSQL = dbSQL & ",3"
            dbSQL = dbSQL & ",'" & Trim(FtpData02.Kikaku) & "'"
            dbSQL = dbSQL & ",'" & Trim(FtpData02.KikakuNmk) & "'"
            dbSQL = dbSQL & ",'" & Left(FtpData01.ToribiFrom, 4) & "/" & Mid(FtpData01.ToribiFrom, 5, 2) & "/" & Right(FtpData01.ToribiFrom, 2) & "'"
            dbSQL = dbSQL & ",'" & Left(FtpData01.ToribiTo, 4) & "/" & Mid(FtpData01.ToribiTo, 5, 2) & "/" & Right(FtpData01.ToribiTo, 2) & "'"
            dbSQL = dbSQL & "," & CCur(FtpData08.HOldUrika3) / 100
            dbSQL = dbSQL & "," & CCur(FtpData08.TOldUrika3) / 100
            dbSQL = dbSQL & "," & FtpData08.TOldTankaKbn3
            dbSQL = dbSQL & ",'" & Left(FtpData01.Tankabi, 4) & "/" & Mid(FtpData01.Tankabi, 5, 2) & "/" & Right(FtpData01.Tankabi, 2) & "'"
            dbSQL = dbSQL & "," & CCur(FtpData08.HNewUrika3) / 100
            dbSQL = dbSQL & "," & CCur(FtpData08.TNewUrika3) / 100
            dbSQL = dbSQL & "," & FtpData08.TNewTankaKbn3
            dbSQL = dbSQL & ",0"
            dbSQL = dbSQL & ",0"
            dbSQL = dbSQL & ",'9999/99/99'"
            dbSQL = dbSQL & ",0"
            dbSQL = dbSQL & ",0"
            dbSQL = dbSQL & "," & CCur(FtpData08.HacyuIri3) / 1000
            dbSQL = dbSQL & "," & FtpData08.HacyuTan3
            '業者-S
            dbSQL = dbSQL & ",'" & Left(FtpData01.ToribiFrom, 4) & "/" & Mid(FtpData01.ToribiFrom, 5, 2) & "/" & Right(FtpData01.ToribiFrom, 2) & "'"
            dbSQL = dbSQL & ",'" & Left(FtpData01.ToribiTo, 4) & "/" & Mid(FtpData01.ToribiTo, 5, 2) & "/" & Right(FtpData01.ToribiTo, 2) & "'"
            dbSQL = dbSQL & "," & CCur(FtpData08.HOldUrika3) / 100
            dbSQL = dbSQL & "," & CCur(FtpData08.TOldUrika3) / 100
            dbSQL = dbSQL & "," & FtpData08.TOldTankaKbn3
            dbSQL = dbSQL & ",'" & Left(FtpData01.Tankabi, 4) & "/" & Mid(FtpData01.Tankabi, 5, 2) & "/" & Right(FtpData01.Tankabi, 2) & "'"
            dbSQL = dbSQL & "," & CCur(FtpData08.HNewUrika3) / 100
            dbSQL = dbSQL & "," & CCur(FtpData08.TNewUrika3) / 100
            dbSQL = dbSQL & "," & FtpData08.TNewTankaKbn3
            dbSQL = dbSQL & ",0"
            dbSQL = dbSQL & ",0"
            dbSQL = dbSQL & ",'9999/99/99'"
            dbSQL = dbSQL & ",0"
            dbSQL = dbSQL & ",0"
            dbSQL = dbSQL & "," & CCur(FtpData08.HacyuIri3) / 1000
            dbSQL = dbSQL & "," & FtpData08.HacyuTan3
            '業者-E
            dbSQL = dbSQL & ",'" & Trim(FtpData10.GyoshaBiko) & "'"
            dbSQL = dbSQL & ",'" & Trim(FtpData10.GyoshaBiko) & "'"
            dbSQL = dbSQL & ",'" & LAST_UPDATE_USER_ID & "' "
            dbSQL = dbSQL & ",'" & xLastUpdateDate & "' "
            dbSQL = dbSQL & "," & LAST_UPDATE_COM_TYPE
            dbSQL = dbSQL & "," & LAST_UPDATE_STATUS
            dbSQL = dbSQL & ")"
            
            adoConn.Execute dbSQL
        Case SQL_SUCCESS
        
            If xLinked Then
                'M_企業食材と紐付きありの場合
                If (agJidoShoninKbn = 2 Or agJidoShoninKbn = 3) And CInt(xTemp_Tbl_Tanka(2, 0)) = 1 Then
                    xJidoShoninFlg = True       '自動承認処理を行う
                End If
            End If
        
            'M_業者企業食材_単価更新
            If CInt(xTemp_Tbl_Tanka(2, 0)) = 1 Then
                'ファイルとテーブルに差異がある場合のみ更新を行う
                dbSQL = "UPDATE M_業者企業食材_単価 SET"
                dbSQL = dbSQL & " 取扱開始日='" & Left(FtpData01.ToribiFrom, 4) & "/" & Mid(FtpData01.ToribiFrom, 5, 2) & "/" & Right(FtpData01.ToribiFrom, 2) & "'"
                dbSQL = dbSQL & ",取扱終了日='" & Left(FtpData01.ToribiTo, 4) & "/" & Mid(FtpData01.ToribiTo, 5, 2) & "/" & Right(FtpData01.ToribiTo, 2) & "'"
                dbSQL = dbSQL & ",新単価開始日='" & Left(FtpData01.Tankabi, 4) & "/" & Mid(FtpData01.Tankabi, 5, 2) & "/" & Right(FtpData01.Tankabi, 2) & "'"
                dbSQL = dbSQL & ",業者取扱開始日='" & Left(FtpData01.ToribiFrom, 4) & "/" & Mid(FtpData01.ToribiFrom, 5, 2) & "/" & Right(FtpData01.ToribiFrom, 2) & "'"
                dbSQL = dbSQL & ",業者取扱終了日='" & Left(FtpData01.ToribiTo, 4) & "/" & Mid(FtpData01.ToribiTo, 5, 2) & "/" & Right(FtpData01.ToribiTo, 2) & "'"
                dbSQL = dbSQL & ",業者本部旧売価=" & CCur(FtpData08.HOldUrika3) / 100
                dbSQL = dbSQL & ",業者店舗旧売価=" & CCur(FtpData08.TOldUrika3) / 100
                dbSQL = dbSQL & ",業者店舗旧単価適用区分=" & FtpData08.TOldTankaKbn3
                dbSQL = dbSQL & ",業者新単価開始日='" & Left(FtpData01.Tankabi, 4) & "/" & Mid(FtpData01.Tankabi, 5, 2) & "/" & Right(FtpData01.Tankabi, 2) & "'"
                dbSQL = dbSQL & ",業者本部新売価=" & CCur(FtpData08.HNewUrika3) / 100
                dbSQL = dbSQL & ",業者店舗新売価=" & CCur(FtpData08.TNewUrika3) / 100
                dbSQL = dbSQL & ",業者店舗新単価適用区分=" & FtpData08.TNewTankaKbn3
                dbSQL = dbSQL & ",業者発注入数=" & CCur(FtpData08.HacyuIri3) / 1000
                dbSQL = dbSQL & ",業者発注単位=" & FtpData08.HacyuTan3
                dbSQL = dbSQL & ",業者備考='" & Trim(FtpData10.GyoshaBiko) & "' "
                dbSQL = dbSQL & ",最終更新ﾕｰｻﾞID='" & LAST_UPDATE_USER_ID & "' "
                dbSQL = dbSQL & ",最終更新日付='" & xLastUpdateDate & "' "
                dbSQL = dbSQL & ",最終更新利用者区分=" & LAST_UPDATE_COM_TYPE
                dbSQL = dbSQL & ",最終更新ｽﾃｰﾀｽ=" & LAST_UPDATE_STATUS
                If agKikakuUpdFlg <> 1 Then     '企業に規格を委任している場合は対象外
                    dbSQL = dbSQL & ",規格='" & Trim(FtpData02.Kikaku) & "'"
                    dbSQL = dbSQL & ",規格ｶﾅ名称='" & Trim(FtpData02.KikakuNmk) & "'"
                End If
                '企業項目更新判定(自動承認 or 食材への紐付けが行われていない or 食材が承認済みで通知が不要の場合に更新)
                If xJidoShoninFlg = True Or xLinked = False Or xSyounin = 1 Then
                    dbSQL = dbSQL & ",本部旧売価=" & CCur(FtpData08.HOldUrika3) / 100
                    dbSQL = dbSQL & ",店舗旧売価=" & CCur(FtpData08.TOldUrika3) / 100
                    dbSQL = dbSQL & ",店舗旧単価適用区分=" & FtpData08.TOldTankaKbn3
                    dbSQL = dbSQL & ",本部新売価=" & CCur(FtpData08.HNewUrika3) / 100
                    dbSQL = dbSQL & ",店舗新売価=" & CCur(FtpData08.TNewUrika3) / 100
                    dbSQL = dbSQL & ",店舗新単価適用区分=" & FtpData08.TNewTankaKbn3
                    dbSQL = dbSQL & ",発注入数=" & CCur(FtpData08.HacyuIri3) / 1000
                    dbSQL = dbSQL & ",発注単位=" & FtpData08.HacyuTan3
                    dbSQL = dbSQL & ",備考='" & Trim(FtpData10.GyoshaBiko) & "' "
                End If
                
                dbSQL = dbSQL & "WHERE 食材ID = " & xShokuzaiId
                dbSQL = dbSQL & "  AND 食材ID枝番 = 3"

                adoConn.Execute dbSQL

            End If
        End Select
    Else
        '3価を使用しない場合、データ削除
        
        dbSQL = "SELECT "
        dbSQL = dbSQL & " 食材ID "
        dbSQL = dbSQL & ",食材ID枝番 "
        dbSQL = dbSQL & "FROM M_業者企業食材_単価 "
        dbSQL = dbSQL & "WHERE 食材ID = " & xShokuzaiId
        dbSQL = dbSQL & "  AND 食材ID枝番 = 3"

        Select Case cDaoSel2Mem(dbSQL, xTemp_Tbl_Tanka())
        Case SQL_NG
            GoTo ErrordataUpdProc
        Case SQL_DATA_NONE
            'データがない場合、削除処理無し
        Case SQL_SUCCESS
            'M_業者企業食材_単価削除
            dbSQL = "DELETE FROM M_業者企業食材_単価 "
            dbSQL = dbSQL & " WHERE 食材ID = " & xShokuzaiId
            dbSQL = dbSQL & "   AND 食材ID枝番 = 3"
            
            adoConn.Execute dbSQL
        End Select
    End If

    If xNkaUriUpdFlg = True Then
        'N価売価の更新ありの場合
        dbSQL = "UPDATE M_業者企業食材 SET"
        dbSQL = dbSQL & " 修正ﾕｰｻﾞID = 'gmp330'"
        dbSQL = dbSQL & ",修正日付 = '" & xNow & "'"
        dbSQL = dbSQL & ",最終更新ﾕｰｻﾞID='" & LAST_UPDATE_USER_ID & "' "
        dbSQL = dbSQL & ",最終更新日付='" & xLastUpdateDate & "' "
        dbSQL = dbSQL & ",最終更新利用者区分=" & LAST_UPDATE_COM_TYPE
        dbSQL = dbSQL & ",最終更新ｽﾃｰﾀｽ=" & LAST_UPDATE_STATUS
        If xJidoShoninFlg = True Or (CInt(FtpData01.SoubahinKbn) = 2 And CInt(xTempTbl(COL_SOUBA, 0)) And agRuleData.SobahinSyonin = 1) Then
            '自動承認を行うかつ、相場品で通知しない場合
            dbSQL = dbSQL & ",企業反映ﾕｰｻﾞID = 'gmp330'"
            dbSQL = dbSQL & ",企業反映日付 = '" & xNow & "'"
            
            xActionType = 2 '業者の登録・更新(自動承認)
        Else
            '自動承認を行わない場合
            xActionType = 1 '業者の登録・更新(自動承認なし)
        End If
        dbSQL = dbSQL & " WHERE 業者CD = " & FtpData01.GyousyaCd
        dbSQL = dbSQL & "   AND 企業CD = " & FtpData01.KigyouCd
        dbSQL = dbSQL & "   AND 業者食材CD = '" & FtpData01.GyousyaSCd & "'"
            
        adoConn.Execute dbSQL
        
        xKoushinFlg = 1

    End If

    If agIsUpdateGSyokuzaiCode Then
        '業者食材CDを更新
        dbSQL = "UPDATE M_業者企業食材 SET"
        dbSQL = dbSQL & " 業者食材CD = '" & FtpData01.GyousyaSCd & "' "
        dbSQL = dbSQL & ",修正ﾕｰｻﾞID = 'gmp330' "
        dbSQL = dbSQL & ",修正日付 = '" & xNow & "' "
        dbSQL = dbSQL & ",最終更新ﾕｰｻﾞID='" & LAST_UPDATE_USER_ID & "' "
        dbSQL = dbSQL & ",最終更新日付='" & xLastUpdateDate & "' "
        dbSQL = dbSQL & ",最終更新利用者区分=" & LAST_UPDATE_COM_TYPE
        dbSQL = dbSQL & ",最終更新ｽﾃｰﾀｽ=" & LAST_UPDATE_STATUS
        dbSQL = dbSQL & " WHERE 業者CD = " & FtpData01.GyousyaCd
        dbSQL = dbSQL & "   AND 企業CD = " & FtpData01.KigyouCd
        dbSQL = dbSQL & "   AND 業者食材CD = '" & agUpdateTargetGSyokuzaiCode & "' "
            
        adoConn.Execute dbSQL
        
        xKoushinFlg = 1
        
    End If

    'M_仕入先追加配送ﾊﾟﾀｰﾝ更新処理
    dbSQL = "DELETE FROM M_仕入先追加配送ﾊﾟﾀｰﾝ "
    dbSQL = dbSQL & " WHERE 食材ID = " & xShokuzaiId
        
    adoConn.Execute dbSQL

    If Trim(FtpData06.Kubun) <> "" Then
        '追加情報が設定されている場合のみ
        For xIdx = 1 To 4
            Select Case xIdx
            Case 1
                xTempHaisoPtn = Trim(FtpData06.AddHaisoPtn1)
            Case 2
                xTempHaisoPtn = Trim(FtpData06.AddHaisoPtn2)
            Case 3
                xTempHaisoPtn = Trim(FtpData06.AddHaisoPtn3)
            Case 4
                xTempHaisoPtn = Trim(FtpData06.AddHaisoPtn4)
            End Select
            
            If xTempHaisoPtn <> "" Then
                '各追加配送ﾊﾟﾀｰﾝが設定されている場合のみ
                dbSQL = "INSERT INTO M_仕入先追加配送ﾊﾟﾀｰﾝ ("
                dbSQL = dbSQL & " 食材ID "
                dbSQL = dbSQL & ",配送ﾊﾟﾀｰﾝCD "
                dbSQL = dbSQL & ",仕入先CD "
                dbSQL = dbSQL & ",業者食材CD "
                dbSQL = dbSQL & ",企業CD "
                dbSQL = dbSQL & ",企業食材CD "
                dbSQL = dbSQL & ",ﾕｰｻﾞID "
                dbSQL = dbSQL & ",更新日付 "
                dbSQL = dbSQL & ") VALUES ( "
                dbSQL = dbSQL & " " & xShokuzaiId
                dbSQL = dbSQL & "," & xTempHaisoPtn
                dbSQL = dbSQL & "," & FtpData01.GyousyaCd
                dbSQL = dbSQL & ",'" & Trim(FtpData01.GyousyaSCd) & "'"
                dbSQL = dbSQL & "," & FtpData01.KigyouCd
                dbSQL = dbSQL & ",'" & Trim(FtpData01.KigyouSCd) & "'"
                dbSQL = dbSQL & ",'gmp330'"
                dbSQL = dbSQL & ",'" & Format(Now, "YYYY/MM/DD HH:NN:SS") & "')"
            
                adoConn.Execute dbSQL
            
            End If
        Next
    End If

    If xActionType <> 0 And xKoushinFlg = 1 Then
        'M_業者企業食材の登録or更新を行った場合のみ
        Set adoCmd = New ADODB.Command
    
        'プロシージャ[PM_業者企業食材_承認履歴_登録更新]の呼び出し
        With adoCmd
            Set .ActiveConnection = adoConn
            .CommandTimeout = 120
            .CommandType = 4
            .CommandText = "PM_業者企業食材_承認履歴_登録更新"
            'ﾊﾟﾗﾒｰﾀ設定
            .Parameters.Append .CreateParameter("R_value", 3, 4)                          '実行結果
            .Parameters.Append .CreateParameter("intActionType", 3, 1, , xActionType)     '処理タイプ
            .Parameters.Append .CreateParameter("numShokuzaiId", 3, 1, , xShokuzaiId)     '食材ID
            .Parameters.Append .CreateParameter("varProgramId", 200, 1, 8, "gmp330")      'プログラムID
            .Parameters.Append .CreateParameter("varUserId", 200, 1, 8, "gmp330")         'ﾕｰｻﾞID
            .Parameters.Append .CreateParameter("varUpdateDate", 200, 1, 19, xNow)        '更新日時
            '実行
            .Execute
            'ｴﾗｰｺｰﾄﾞｾｯﾄ
            If .Parameters("R_Value").Value = "" Then
                xError = 99
            Else
                xError = .Parameters("R_Value").Value
            End If
            If xError <> 0 Then
                Set adoCmd = Nothing
                GoTo ErrordataUpdProc
            End If
        End With
    End If
' add-end 2014/06/10

    adoConn.CommitTrans
    dataUpdProc = True
    Exit Function

ErrordataUpdProc:
    adoConn.RollbackTrans
    If dbErrDescription = "" Then
        dbErrNumber = Err.Number
        dbErrDescription = Err.Description
    End If

    Call csPutLog("dataUpdProc", dbErrDescription & "【" & dbSQL & "】", "Err_gmp330")
    Call asErrorSet(dbErrDescription)
    On Error GoTo 0
End Function

'' add-sta 2008/11/20
Private Function afUpdFDBData() As Boolean
'************************************************************************
'*  関数名　　: Function afUpdFDBData
'*  版数　　　: 001
'*  機能概要　: FDB情報を登録
'*  引数　　　: 無し
'*  戻り値　　: True:正常 False:異常
'*  備考　　　: キー情報に該当するデータが既にある場合はDELETE-INSERT
'*  更新履歴  : 2008/11/20 Rev8.11.20 新規作成 by 安倍
'*  更新履歴  : 2009/05/22 Rev9.5.22  ITFコード追加 by 北原
'*  更新履歴  : 2009/10/05 Rev9.10.5  FDBﾌﾗｸﾞの判定方法変更 by 大庭
'*            : Rev 19.1.7　No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 川村
'************************************************************************
    Dim xSql As String
    Dim xTempTbl() As String
    Dim xFDBFlg As Integer

    afUpdFDBData = False
    On Error GoTo ErrorHandler
    Call csPutLog("afUpdFDBData", "FDB商品関連登録 " _
            & "FDB仕入先コード【" & FtpData04.GyousyaCd & "】" _
            & "メーカーコード【" & FtpData04.MakerCd & "】" _
            & "メーカープライベートコード【" & FtpData04.MakerPrvCd & "】" _
            & "共通商品コード【" & FtpData04.SyohinCd & "】" _
            & "ITFコード【" & FtpData04.ItfCd & "】" _
            & "企業フラグ【" & FtpData04.KigyoFlg & "】" _
            , "gmp330", CInt(agLogFlg))

    '既に登録されているデータが無いか調べる
    xSql = "select * from M_FDB商品関連 where "
    xSql = xSql & " 業者CD = " & Trim(FtpData01.GyousyaCd)
    If Trim(FtpData04.KigyoFlg) = "0" Then
        'この食材は業者食材単位での設定である
        xSql = xSql & " and 企業CD in (0, " & Trim(FtpData01.KigyouCd) & ")"
    Else
        'この食材は企業単位の設定である
        xSql = xSql & " and 企業CD = " & Trim(FtpData01.KigyouCd)
    End If
    xSql = xSql & " and 業者食材CD = '" & Trim(FtpData01.GyousyaSCd) & "'"
''    xSql = xSql & " and メーカーコード = '" & FtpData04.MakerCd & "'"
''    xSql = xSql & " and メーカープライベートコード = '" & FtpData04.MakerPrvCd & "'"
''    xSql = xSql & " and 共通商品コード = '" & FtpData04.SyohinCd & "'"

    adoConn.BeginTrans
    Select Case cDaoSel2Mem(xSql, xTempTbl())
        Case SQL_SUCCESS
            Call csPutLog("afUpdFDBData", "FDB商品関連削除実施", "gmp330", CInt(agLogFlg))
            '既に登録されているので一旦削除
            xSql = "delete from M_FDB商品関連 where "
            xSql = xSql & " 業者CD = " & Trim(FtpData01.GyousyaCd)
            If Trim(FtpData04.KigyoFlg) = "0" Then
                '業者食材単位での登録に変更するので、既に企業単位の登録がある場合は
                '企業単位の登録も合わせて削除してしまう
                xSql = xSql & " and 企業CD in (0, " & Trim(FtpData01.KigyouCd) & ")"
            Else
                '企業単位の登録なので、該当の企業CDのデータのみ削除する
                xSql = xSql & " and 企業CD = " & Trim(FtpData01.KigyouCd)
            End If
            xSql = xSql & " and 業者食材CD = '" & Trim(FtpData01.GyousyaSCd) & "'"
''            xSql = xSql & " and メーカーコード = '" & Trim(FtpData04.MakerCd) & "'"
''            xSql = xSql & " and メーカープライベートコード = '" & Trim(FtpData04.MakerPrvCd) & "'"
''            xSql = xSql & " and 共通商品コード = '" & Trim(FtpData04.SyohinCd) & "'"
            If Not cAdoExecSql(xSql, False) Then
                GoTo ErrorHandler
            End If
        Case SQL_DATA_NONE
            ' 何もしません
        Case Else
            GoTo ErrorHandler
    End Select
    
    
    'FDBﾌﾗｸﾞの判定処理追加　9.10.5 by ohba
    
    If CCur(Trim(FtpData04.GyousyaCd)) = 0 Then
        xFDBFlg = 1 'FDB登録食材
    Else
        xFDBFlg = 0 '業者登録食材
    End If
    
    'M04の業者CDでのデータが存在するかチェック
    xSql = "select * from M_FDB商品情報_商品基本他 "
    xSql = xSql & "where 業者CD = " & Trim(FtpData04.GyousyaCd)
    xSql = xSql & "  and メーカーコード = '" & Trim(FtpData04.MakerCd) & "'"
    xSql = xSql & "  and メーカープライベートコード = '" & Trim(FtpData04.MakerPrvCd) & "'"
    xSql = xSql & "  and 共通商品コード = '" & Trim(FtpData04.SyohinCd) & "'"

    Select Case cDaoSel2Mem(xSql, xTempTbl())
        Case SQL_NG
            GoTo ErrorHandler
        Case SQL_DATA_NONE
            'M04の業者CDでのデータがない
            xSql = "select * from M_FDB商品情報_商品基本他 where "
            If CCur(Trim(FtpData04.GyousyaCd)) = 0 Then
                xSql = xSql & " 業者CD = " & Trim(FtpData01.GyousyaCd)
            Else
                xSql = xSql & " 業者CD = 0"
            End If
            xSql = xSql & " and メーカーコード = '" & Trim(FtpData04.MakerCd) & "'"
            xSql = xSql & " and メーカープライベートコード = '" & Trim(FtpData04.MakerPrvCd) & "'"
            xSql = xSql & " and 共通商品コード = '" & Trim(FtpData04.SyohinCd) & "'"
        
            Select Case cDaoSel2Mem(xSql, xTempTbl())
                Case SQL_NG
                    GoTo ErrorHandler
                Case SQL_SUCCESS
                    'データがあった場合、FDBﾌﾗｸﾞを逆転
                    If CCur(Trim(FtpData04.GyousyaCd)) = 0 Then
                        xFDBFlg = 0 '業者登録食材
                    Else
                        xFDBFlg = 1 'FDB登録食材
                    End If
            End Select
    End Select

    Call csPutLog("afUpdFDBData", "FDB商品関連登録実施", "gmp330", CInt(agLogFlg))
    'データを登録実施
    xSql = "insert into M_FDB商品関連("
    xSql = xSql & " 業者CD, 企業CD, 業者食材CD "
    xSql = xSql & ", メーカーコード, メーカープライベートコード, 共通商品コード "
    xSql = xSql & ", ITFコード, FDBFLG, ユーザID, 更新日付 "
    xSql = xSql & ") values ("
    xSql = xSql & Trim(FtpData01.GyousyaCd)
    If CCur(Trim(FtpData04.KigyoFlg)) = 0 Then
        '業者食材単位での設定時は企業CDに「0」をセット
        xSql = xSql & ", 0 "
    Else
        xSql = xSql & ", " & Trim(FtpData01.KigyouCd)
    End If
    xSql = xSql & ", '" & Trim(FtpData01.GyousyaSCd) & "'"
    xSql = xSql & ", '" & Trim(FtpData04.MakerCd) & "'"
    xSql = xSql & ", '" & Trim(FtpData04.MakerPrvCd) & "'"
    xSql = xSql & ", '" & Trim(FtpData04.SyohinCd) & "'"
    xSql = xSql & ", '" & Trim(FtpData04.ItfCd) & "'"
    
'    If CCur(Trim(FtpData04.GyousyaCd)) = 0 Then
'        'FDB独自食材
'        xSql = xSql & ", 1"
'    Else
'        xSql = xSql & ", 0"
'    End If
    xSql = xSql & ", " & xFDBFlg
    
    xSql = xSql & ", 'gmp330', '" & Format(Now, "YYYY/MM/DD HH:NN:SS") & "'"
    xSql = xSql & ")"
    If Not cAdoExecSql(xSql, False) Then
        GoTo ErrorHandler
    End If

    adoConn.CommitTrans
    afUpdFDBData = True
    Exit Function

ErrorHandler:
    If dbErrDescription = "" Then
        dbErrNumber = Err.Number
        dbErrDescription = Err.Description
    End If

    adoConn.RollbackTrans

    Call csPutLog("afUpdFDBData", dbErrDescription & "【" & xSql & "】", "Err_gmp330")
    Call asErrorSet(dbErrDescription)
    On Error GoTo 0
End Function
'' add-end 2008/11/20

'  add-sta 2010/10/04
Private Function afUpdZaikoData() As Boolean
'************************************************************************
'*  関数名　　: Function afUpdZaikoData
'*  版数　　　: 001
'*  機能概要　: 在庫管理情報(M_食材在庫情報_卸)を登録
'*  引数　　　: 無し
'*  戻り値　　: True:正常 False:異常
'*  備考　　　: キー情報に該当するデータが既にある場合はDELETE-INSERT
'*  更新履歴  : 2010/10/04 Rev10.10.4 新規作成　by 神田
'************************************************************************
Dim xSql As String
Dim xTempTbl() As String
Dim xIdx As Integer

'在庫管理情報登録用の変数
Dim xZaikoKigyoCd As Long       '企業CD
Dim xDateFrom As String         '在庫管理期間開始日
Dim xDateTo As String           '在庫管理期間終了日


    afUpdZaikoData = False
    On Error GoTo ErrorHandler
    Call csPutLog("afUpdZaikoData", "在庫管理情報登録 " _
            & "在庫管理区分1【" & FtpData05.ZaikoKbn1 & "】" _
            & "在庫管理区分2【" & FtpData05.ZaikoKbn2 & "】" _
            & "特売区分【" & FtpData05.TokubaiKbn & "】" _
            & "在庫管理単位【" & FtpData05.Tanni & "】" _
            & "在庫管理期間開始日【" & FtpData05.DateFrom & "】" _
            & "在庫管理期間終了日【" & FtpData05.DateTo & "】" _
            & "賞味期間【" & FtpData05.ShomiKikan & "】" _
            & "出荷可能期限【" & FtpData05.ShukkaKigen & "】" _
            & "引当残数チェック【" & FtpData05.HikiateChk & "】" _
            , "gmp330", CInt(agLogFlg))

    adoConn.BeginTrans
    
    '****重複ﾃﾞｰﾀの削除****
    Call csPutLog("afUpdZaikoData", "在庫管理情報削除実施", "gmp330", CInt(agLogFlg))
    xSql = ""
    xSql = xSql & " DELETE FROM M_食材在庫情報_卸"
    xSql = xSql & " WHERE 業者CD = " & Trim(FtpData01.GyousyaCd)
    xSql = xSql & " AND 業者食材CD = '" & Trim(FtpData01.GyousyaSCd) & "'"
    If Trim(FtpData05.ZaikoKbn1) = "2" Then
        '業者食材単位での登録に変更するので、既に企業単位の登録がある場合は
        '企業単位の登録も合わせて削除してしまう
        xSql = xSql & " AND 企業CD IN (0, " & Trim(FtpData01.KigyouCd) & ")"
    Else
        '企業単位の登録なので、該当の企業CDのデータのみ削除する
        xSql = xSql & " AND 企業CD = " & Trim(FtpData01.KigyouCd)
    End If
    If Not cAdoExecSql(xSql, False) Then
        GoTo ErrorHandler
    End If
    
    '****データの登録実施****
    Call csPutLog("afUpdZaikoData", "在庫管理情報登録実施", "gmp330", CInt(agLogFlg))
    '登録用変数のｾｯﾄ
    xZaikoKigyoCd = CCur(Trim(FtpData01.KigyouCd))
    xDateFrom = Left(FtpData05.DateFrom, 4) & "/" & Mid(FtpData05.DateFrom, 5, 2) & "/" & Right(FtpData05.DateFrom, 2)
    xDateTo = Left(FtpData05.DateTo, 4) & "/" & Mid(FtpData05.DateTo, 5, 2) & "/" & Right(FtpData05.DateTo, 2)
    
'企業CD=0のデータ生成を削除 2011/6/27 by yamamura
   ' xIdx = 0
    'Do
        xSql = ""
        xSql = xSql & " INSERT INTO M_食材在庫情報_卸"
        xSql = xSql & "( 業者CD "
        xSql = xSql & ", 業者食材CD "
        xSql = xSql & ", 企業CD "
        xSql = xSql & ", 在庫管理区分1 "
        xSql = xSql & ", 在庫管理区分2 "
        xSql = xSql & ", 特売区分 "
        xSql = xSql & ", 在庫管理単位 "
        xSql = xSql & ", 在庫管理期間開始日 "
        xSql = xSql & ", 在庫管理期間終了日 "
        xSql = xSql & ", 賞味期間 "
        xSql = xSql & ", 出荷可能期限 "
        xSql = xSql & ", 引当残数ﾁｪｯｸ "
        xSql = xSql & ", ﾕｰｻﾞID "
        xSql = xSql & ", 更新日付 "
        xSql = xSql & ") values "
        xSql = xSql & "(  " & Trim(FtpData01.GyousyaCd)         '業者CD
        xSql = xSql & ", '" & Trim(FtpData01.GyousyaSCd) & "'"  '業者食材CD
        xSql = xSql & ",  " & xZaikoKigyoCd                     '企業CD
        xSql = xSql & ",  " & Trim(FtpData05.ZaikoKbn1)         '在庫管理区分1
        xSql = xSql & ",  " & Trim(FtpData05.ZaikoKbn2)         '在庫管理区分2
        xSql = xSql & ",  " & Trim(FtpData05.TokubaiKbn)        '特売区分
        xSql = xSql & ",  " & Trim(FtpData05.Tanni)             '在庫管理単位
        xSql = xSql & ", '" & xDateFrom & "'"                   '在庫管理期間開始日
        xSql = xSql & ", '" & xDateTo & "'"                     '在庫管理期間終了日
        xSql = xSql & ",  " & Trim(FtpData05.ShomiKikan)        '賞味期間
        xSql = xSql & ",  " & Trim(FtpData05.ShukkaKigen)       '出荷可能期限
        xSql = xSql & ",  " & Trim(FtpData05.HikiateChk)        '引当残数ﾁｪｯｸ
        xSql = xSql & ", 'gmp330'"                              'ﾕｰｻﾞID
        xSql = xSql & ", '" & Format(Now, "YYYY/MM/DD HH:NN:SS") & "'"  '更新日付
        xSql = xSql & ")"
        If Not cAdoExecSql(xSql, False) Then
            GoTo ErrorHandler
        End If
        '2回目ﾙｰﾌﾟのために企業CDを「0」にセット
     '   xZaikoKigyoCd = 0
      '  xIdx = xIdx + 1
        
    '企業単位の登録時 or 2件登録したらﾙｰﾌﾟを抜ける
    'Loop Until Trim(FtpData05.ZaikoKbn1) <> "2" Or xIdx = 2

    adoConn.CommitTrans
    afUpdZaikoData = True
    Exit Function

ErrorHandler:
    If dbErrDescription = "" Then
        dbErrNumber = Err.Number
        dbErrDescription = Err.Description
    End If

    adoConn.RollbackTrans

    Call csPutLog("afUpdZaikoData", dbErrDescription & "【" & xSql & "】", "Err_gmp330")
    Call asErrorSet(dbErrDescription)
    On Error GoTo 0
End Function
'  add-end 2010/10/04

Private Sub MailUpdProc(aplngGyosya As Currency)
'*****************************************************
'*  関数名　　: MailUpdProc
'*  引数　　　: なし
'*  戻り値　　: なし
'*  機能概要　: L_メールＦの更新
'*  備考　　　:
'*  更新履歴  : Rev 14.3.7  企業フォルダからの取込機能追加（イートアンド様対応）、SQLに変更(レコードセット廃止) by 土井
'*            : Rev 15.4.7  企業情報取得処理追加 by tamura
'*****************************************************
Dim xIdx As Integer
Dim xTempTbl() As String
Dim xstrTeikeiSql As String
Dim xstrTmpFileName As String   'L_ﾒｰﾙFのﾌｧｲﾙ名（ﾒｰﾙ送信時の添付ﾌｧｲﾙを考慮）
    
On Error GoTo ErrorMailUpdProc

    If agSyoriKbn = 0 Then
        'エラー用メールアドレスを取得
        dbSQL = "SELECT 仕入先略称,FTPｴﾗｰ送信区分 FROM M_仕入先 WHERE 仕入先CD = " & aplngGyosya
        Select Case cDaoSel2Mem(dbSQL, xTempTbl())
            Case SQL_SUCCESS
            Case SQL_DATA_NONE
                Call asErrorSet("仕入先マスタにデータが存在しません")
                Exit Sub
            Case SQL_NG
                GoTo ErrorMailUpdProc
        End Select
    Else
        If agstrKigyoName = "" Then
        '企業名称が取得できていない場合は、取得
            dbSQL = ""
            dbSQL = dbSQL & "SELECT 企業略称"
            dbSQL = dbSQL & "  FROM M_企業"
            dbSQL = dbSQL & " WHERE M_企業.企業CD = " & agKigyoCd
            Select Case cDaoSel2Mem(dbSQL, xTempTbl())
                Case SQL_SUCCESS
                    agstrKigyoName = CStr(xTempTbl(0, 0))
                Case SQL_DATA_NONE
                    Call asErrorSet("取引対象ではありません")
                    Exit Sub
                Case SQL_NG
                    GoTo ErrorMailUpdProc
            End Select
        End If
    End If
    
    xIdx = 1
    While (xIdx < 101) And (Trim(agErrTbl(xIdx)) <> "")
        xIdx = xIdx + 1
    Wend
    
    If xIdx > 100 Then
        Call afSetFTPErrForArray(0, 99, "エラーが１００件越えましたので処理を中断しました")
    End If
    xIdx = 1
    
    '「errsyokuzai.dat」の作成
    If agSyoriKbn = 0 Then
        If CInt(xTempTbl(1, 0)) = 1 Then
            xstrTmpFileName = agFileNm
            Call asPutErrData
        End If
    ElseIf agResultTenpKbn = 1 And agErrSeq > 0 Then
        'ｴﾗｰ添付有 かつ ｴﾗｰ有の場合のみ作成
        If agstrMailTmpPath = "" Then
            'M_ｺﾝﾄﾛｰﾙ からﾒｰﾙ送信用のｴﾗｰﾌｧｲﾙ保存ﾊﾟｽ取得
            Call cDaoGetData("M_ｺﾝﾄﾛｰﾙ", "ﾏｽﾀ更新済ﾌｧｲﾙﾊﾟｽ", "ID=1", agstrMailTmpPath, False)
        End If
        xstrTmpFileName = "errsyokuzai_" & agFileNm
        Call asPutErrData(xstrTmpFileName)
    Else
        'ｴﾗｰ添付無し or ｴﾗｰ無し時（gkp130でﾒｰﾙ送信が正常に動作するための対応）
        xstrTmpFileName = ""
    End If
       
    'トランザクション開始
    adoConn.BeginTrans
    
    '定型SQL
    xstrTeikeiSql = "INSERT INTO L_ﾒｰﾙF (ﾒｰﾙｱﾄﾞﾚｽ, ﾌｧｲﾙ名, 企業名, 営業所名, 行番号, ﾒｯｾｰｼﾞ, ProgramID) "
    xstrTeikeiSql = xstrTeikeiSql & "VALUES ('" & agSiireData(2, agIdx) & "'"   'ﾒｰﾙｱﾄﾞﾚｽ
    xstrTeikeiSql = xstrTeikeiSql & ", '" & xstrTmpFileName & "'"               'ﾌｧｲﾙ名
    
    If agErrSeq = 0 Then
        '****************************************
        ' エラー無しの時
        '****************************************
                
        '-- 件名レコード作成
        dbSQL = xstrTeikeiSql
        If agSyoriKbn = 0 Then
            dbSQL = dbSQL & ", '" & xTempTbl(0, 0) & "'"            '企業名
        Else
            dbSQL = dbSQL & ", '" & agstrKigyoName & "'"            '企業名
        End If
        dbSQL = dbSQL & ", '" & agSiireData(4, agIdx) & "'"         '営業所名
        dbSQL = dbSQL & ", 0"                                       '行番号
        dbSQL = dbSQL & ", '～業者食材マスタ更新_結果報告～'"       'ﾒｯｾｰｼﾞ
        dbSQL = dbSQL & ", '" & agstrProgramID & "')"               'ﾌﾟﾛｸﾞﾗﾑID
        adoConn.Execute (dbSQL)
        
        '-- 仕入先情報レコード作成
        If agSyoriKbn = 1 Then
            'ファイル名
            dbSQL = xstrTeikeiSql
            dbSQL = dbSQL & ", '" & agstrKigyoName & "'"
            dbSQL = dbSQL & ", '" & agSiireData(4, agIdx) & "'"
            dbSQL = dbSQL & ", 1"
            dbSQL = dbSQL & ", 'ファイル名：" & agFileNm & "'"
            dbSQL = dbSQL & ", '" & agstrProgramID & "')"
            adoConn.Execute (dbSQL)
            '仕入先名
            dbSQL = xstrTeikeiSql
            dbSQL = dbSQL & ", '" & agstrKigyoName & "'"
            dbSQL = dbSQL & ", '" & agSiireData(4, agIdx) & "'"
            dbSQL = dbSQL & ", 2"
            dbSQL = dbSQL & ", '仕入先　　：(" & agShiireCd & ") " & agstrShiiresakiName & "'"
            dbSQL = dbSQL & ", '" & agstrProgramID & "')"
            adoConn.Execute (dbSQL)
            '空白行
            dbSQL = xstrTeikeiSql
            dbSQL = dbSQL & ", '" & agstrKigyoName & "'"
            dbSQL = dbSQL & ", '" & agSiireData(4, agIdx) & "'"
            dbSQL = dbSQL & ", 3"
            dbSQL = dbSQL & ", ''"
            dbSQL = dbSQL & ", '" & agstrProgramID & "')"
            adoConn.Execute (dbSQL)
        End If
        
        '-- ヘッダレコード作成
        dbSQL = xstrTeikeiSql
        If agSyoriKbn = 0 Then
            dbSQL = dbSQL & ", '" & xTempTbl(0, 0) & "'"
        Else
            dbSQL = dbSQL & ", '" & agstrKigyoName & "'"
        End If
        dbSQL = dbSQL & ", '" & agSiireData(4, agIdx) & "'"
        If agSyoriKbn = 0 Then
            dbSQL = dbSQL & ", 1"
        Else
            dbSQL = dbSQL & ", 4"
        End If
        dbSQL = dbSQL & ", '業者食材マスタの更新は、正常終了しました。'"
        dbSQL = dbSQL & ", '" & agstrProgramID & "')"
        adoConn.Execute (dbSQL)

        '-- フッダレコード作成
        dbSQL = xstrTeikeiSql
        If agSyoriKbn = 0 Then
            dbSQL = dbSQL & ", '" & xTempTbl(0, 0) & "'"
        Else
            dbSQL = dbSQL & ", '" & agstrKigyoName & "'"
        End If
        dbSQL = dbSQL & ", '" & agSiireData(4, agIdx) & "'"
        dbSQL = dbSQL & ", 99999"
        dbSQL = dbSQL & ", 'データ入力件数＝" & agInCnt & "件　食材追加件数＝" & agInsCnt & "件　食材更新件数＝" & agUpdCnt & "件'"
        dbSQL = dbSQL & ", '" & agstrProgramID & "')"
        adoConn.Execute (dbSQL)

    Else
        '****************************************
        ' エラー有りの時
        '****************************************
        
        '-- 件名レコード作成
        dbSQL = xstrTeikeiSql
        If agSyoriKbn = 0 Then
            dbSQL = dbSQL & ", '" & xTempTbl(0, 0) & "'"            '企業名
        Else
            dbSQL = dbSQL & ", '" & agstrKigyoName & "'"            '企業名
        End If
        dbSQL = dbSQL & ", '" & agSiireData(4, agIdx) & "'"         '営業所名
        dbSQL = dbSQL & ", 0"                                       '行番号
        dbSQL = dbSQL & ", '～業者食材マスタ更新_異常終了～'"       'ﾒｯｾｰｼﾞ
        dbSQL = dbSQL & ", '" & agstrProgramID & "')"               'ﾌﾟﾛｸﾞﾗﾑID
        adoConn.Execute (dbSQL)

        '-- 仕入先情報レコード作成
        If agSyoriKbn = 1 Then
            'ファイル名
            dbSQL = xstrTeikeiSql
            dbSQL = dbSQL & ", '" & agstrKigyoName & "'"
            dbSQL = dbSQL & ", '" & agSiireData(4, agIdx) & "'"
            dbSQL = dbSQL & ", 1"
            dbSQL = dbSQL & ", 'ファイル名：" & agFileNm & "'"
            dbSQL = dbSQL & ", '" & agstrProgramID & "')"
            adoConn.Execute (dbSQL)
            '仕入先名
            dbSQL = xstrTeikeiSql
            dbSQL = dbSQL & ", '" & agstrKigyoName & "'"
            dbSQL = dbSQL & ", '" & agSiireData(4, agIdx) & "'"
            dbSQL = dbSQL & ", 2"
            dbSQL = dbSQL & ", '仕入先：" & agShiireCd & " " & agstrShiiresakiName & "'"
            dbSQL = dbSQL & ", '" & agstrProgramID & "')"
            adoConn.Execute (dbSQL)
            '空白行
            dbSQL = xstrTeikeiSql
            dbSQL = dbSQL & ", '" & agstrKigyoName & "'"
            dbSQL = dbSQL & ", '" & agSiireData(4, agIdx) & "'"
            dbSQL = dbSQL & ", 3"
            dbSQL = dbSQL & ", ''"
            dbSQL = dbSQL & ", '" & agstrProgramID & "')"
            adoConn.Execute (dbSQL)
        End If
        
        '-- ヘッダレコード作成
        dbSQL = xstrTeikeiSql
        If agSyoriKbn = 0 Then
            dbSQL = dbSQL & ", '" & xTempTbl(0, 0) & "'"
        Else
            dbSQL = dbSQL & ", '" & agstrKigyoName & "'"
        End If
        dbSQL = dbSQL & ", '" & agSiireData(4, agIdx) & "'"
        If agSyoriKbn = 0 Then
            dbSQL = dbSQL & ", 1"
        Else
            dbSQL = dbSQL & ", 4"
        End If
        dbSQL = dbSQL & ", '業者食材マスタの更新で以下のエラーが発生しました。'"
        dbSQL = dbSQL & ", '" & agstrProgramID & "')"
        adoConn.Execute (dbSQL)

        '-- エラー明細レコード作成
        While (xIdx < 101) And (Trim(agErrTbl(xIdx)) <> "")
            dbSQL = xstrTeikeiSql
            If agSyoriKbn = 0 Then
                dbSQL = dbSQL & ", '" & xTempTbl(0, 0) & "'"
            Else
                dbSQL = dbSQL & ", '" & agstrKigyoName & "'"
            End If
            dbSQL = dbSQL & ", '" & agSiireData(4, agIdx) & "'"
            If agSyoriKbn = 0 Then
                dbSQL = dbSQL & ", 1+" & xIdx
            Else
                dbSQL = dbSQL & ", 4+" & xIdx
            End If
            dbSQL = dbSQL & ", '" & agErrTbl(xIdx) & "'"
            dbSQL = dbSQL & ", '" & agstrProgramID & "')"
            adoConn.Execute (dbSQL)
            xIdx = xIdx + 1
        Wend

        '-- エラーフッダレコード作成
        dbSQL = xstrTeikeiSql
        If agSyoriKbn = 0 Then
            dbSQL = dbSQL & ", '" & xTempTbl(0, 0) & "'"
        Else
            dbSQL = dbSQL & ", '" & agstrKigyoName & "'"
        End If
        dbSQL = dbSQL & ", '" & agSiireData(4, agIdx) & "'"
        If agSyoriKbn = 0 Then
            dbSQL = dbSQL & ", 1+" & xIdx
        Else
            dbSQL = dbSQL & ", 4+" & xIdx
        End If
        dbSQL = dbSQL & ", '業者食材マスタの更新は、上記のエラーの為失敗しました。'"
        dbSQL = dbSQL & ", '" & agstrProgramID & "')"
        adoConn.Execute (dbSQL)
    
        '-- エラー件数100件超えのレコード作成
        xIdx = xIdx + 1
        If xIdx >= 102 Then
            dbSQL = xstrTeikeiSql
            If agSyoriKbn = 0 Then
                dbSQL = dbSQL & ", '" & xTempTbl(0, 0) & "'"
            Else
                dbSQL = dbSQL & ", '" & agstrKigyoName & "'"
            End If
            dbSQL = dbSQL & ", '" & agSiireData(4, agIdx) & "'"
            If agSyoriKbn = 0 Then
                dbSQL = dbSQL & ", 1+" & xIdx
            Else
                dbSQL = dbSQL & ", 4+" & xIdx
            End If
            dbSQL = dbSQL & ", 'エラー件数が100件を超えましたので処理を中断しました。'"
            dbSQL = dbSQL & ", '" & agstrProgramID & "')"
            adoConn.Execute (dbSQL)
        End If

        '-- フッダレコード作成
        dbSQL = xstrTeikeiSql
        If agSyoriKbn = 0 Then
            dbSQL = dbSQL & ", '" & xTempTbl(0, 0) & "'"
        Else
            dbSQL = dbSQL & ", '" & agstrKigyoName & "'"
        End If
        dbSQL = dbSQL & ", '" & agSiireData(4, agIdx) & "'"
        dbSQL = dbSQL & ", 99999"
        dbSQL = dbSQL & ", 'データ入力件数＝" & agInCnt & "件　発生エラー件数＝" & agErrCnt & "件 食材追加件数＝" & agInsCnt & "件　食材更新件数＝" & agUpdCnt & "件'"
        dbSQL = dbSQL & ", '" & agstrProgramID & "')"
        adoConn.Execute (dbSQL)
       
    End If
 
    'コミット
    adoConn.CommitTrans
    
    Exit Sub

ErrorMailUpdProc:
    adoConn.RollbackTrans
    dbErrNumber = Err.Number
    dbErrDescription = Err.Description
    Call csPutLog("MailUpdProc", dbErrDescription & "【" & dbSQL & "】", "Err_gmp330")
    Call asErrorSet(dbErrDescription)
    On Error GoTo 0
End Sub


'Rev 14.3.7 start
'** レコードセットは使用しない
''Private Sub MailUpdProc(aplngGyosya As Currency)
''Dim xRs As New Recordset
''Dim idx As Integer
''Dim xTempTbl() As String
''
''On Error GoTo ErrorMailUpdProc
''
''    'エラー用メールアドレスを取得
''    dbSQL = "SELECT 仕入先略称,FTPｴﾗｰ送信区分 FROM M_仕入先 WHERE 仕入先CD = " & aplngGyosya
''    Select Case cDaoSel2Mem(dbSQL, xTempTbl())
''        Case SQL_SUCCESS
''        Case SQL_DATA_NONE
''            Call asErrorSet("仕入先マスタにデータが存在しません")
''            Set xRs = Nothing
''            Exit Sub
''        Case SQL_NG
''            GoTo ErrorMailUpdProc
''    End Select
''
''    idx = 1
''    While (idx < 101) And (Trim(agErrTbl(idx)) <> "")
''        idx = idx + 1
''    Wend
''
''    If idx > 100 Then
''        Call afSetFTPErrForArray(0, 99, "エラーが１００件越えましたので処理を中断しました")
''    End If
''
''    If CInt(xTempTbl(1, 0)) = 1 Then
''        Call asPutErrData
''    End If
''
''    If agErrSeq = 0 Then
''        'エラー無しの時
''        adoConn.BeginTrans
''        dbSQL = "SELECT * FROM L_ﾒｰﾙF "
''
''        xRs.ActiveConnection = adoConn
''        xRs.Source = dbSQL
''        xRs.CursorType = adOpenKeyset
''        xRs.LockType = adLockPessimistic
''        xRs.Open
''
''     '   件名レコード作成
''        xRs.AddNew
''        xRs("ProgramID") = "gmp330"
''        xRs("ﾒｰﾙｱﾄﾞﾚｽ") = agSiireData(2, agIdx)
''        xRs("ﾌｧｲﾙ名") = agFileNm
''        xRs("ﾒｯｾｰｼﾞ") = "～業者食材マスタ更新_結果報告～"
''        xRs("行番号") = 0
''        If xTempTbl(0, 0) <> "" Then
''            xRs("企業名") = xTempTbl(0, 0)
''        End If
''        xRs("営業所名") = agSiireData(4, agIdx)
''        xRs.Update
''   '   ヘッダレコード作成
''        xRs.AddNew
''        xRs("ProgramID") = "gmp330"
''        xRs("ﾒｰﾙｱﾄﾞﾚｽ") = agSiireData(2, agIdx)
''        xRs("ﾌｧｲﾙ名") = agFileNm
''        xRs("ﾒｯｾｰｼﾞ") = "業者食材マスタの更新は、正常終了しました。"
''        xRs("行番号") = 1
''        If xTempTbl(0, 0) <> "" Then
''            xRs("企業名") = xTempTbl(0, 0)
''        End If
''        xRs("営業所名") = agSiireData(4, agIdx)
''        xRs.Update
''    '   フッダレコード作成
''        xRs.AddNew
''        xRs("ProgramID") = "gmp330"
''        xRs("ﾒｰﾙｱﾄﾞﾚｽ") = agSiireData(2, agIdx)
''        xRs("ﾌｧｲﾙ名") = agFileNm
''        xRs("ﾒｯｾｰｼﾞ") = "データ入力件数＝" & agInCnt & "件　食材追加件数＝" & agInsCnt & "件　食材更新件数＝" & agUpdCnt & "件　"
''        xRs("行番号") = 99999
''        If xTempTbl(0, 0) <> "" Then
''            xRs("企業名") = xTempTbl(0, 0)
''        End If
''        xRs("営業所名") = agSiireData(4, agIdx)
''        xRs.Update
''        xRs.Close
''        Set xRs = Nothing
''    Else
''        'エラー有りの時
''    '   トランザクション開始
''        adoConn.BeginTrans
''        dbSQL = "SELECT * FROM L_ﾒｰﾙF "
''        xRs.ActiveConnection = adoConn
''        xRs.Source = dbSQL
''        xRs.CursorType = adOpenDynamic
''        xRs.LockType = adLockPessimistic
''        xRs.Open
''
''     '   件名レコード作成
''        xRs.AddNew
''        xRs("ProgramID") = "gmp330"
''        xRs("ﾒｰﾙｱﾄﾞﾚｽ") = agSiireData(2, agIdx)
''        xRs("ﾌｧｲﾙ名") = agFileNm
''        xRs("ﾒｯｾｰｼﾞ") = "～業者食材マスタ更新_異常終了～"
''        xRs("行番号") = 0
''        If xTempTbl(0, 0) <> "" Then
''            xRs("企業名") = xTempTbl(0, 0)
''        End If
''        xRs("営業所名") = agSiireData(4, agIdx)
''        xRs.Update
''
''    '   ヘッダレコード作成
''        xRs.AddNew
''        xRs("ProgramID") = "gmp330"
''        xRs("ﾒｰﾙｱﾄﾞﾚｽ") = agSiireData(2, agIdx)
''        xRs("ﾌｧｲﾙ名") = agFileNm
''        xRs("ﾒｯｾｰｼﾞ") = "業者食材マスタの更新で以下のエラーが発生しました。"
''        xRs("行番号") = 1
''        If xTempTbl(0, 0) <> "" Then
''            xRs("企業名") = xTempTbl(0, 0)
''        End If
''        xRs("営業所名") = agSiireData(4, agIdx)
''        xRs.Update
''        idx = 1
''
''        While (idx < 101) And (Trim(agErrTbl(idx)) <> "")
''            xRs.AddNew
''            xRs("ProgramID") = "gmp330"
''            xRs("ﾒｰﾙｱﾄﾞﾚｽ") = agSiireData(2, agIdx)
''            xRs("ﾌｧｲﾙ名") = agFileNm
''            xRs("ﾒｯｾｰｼﾞ") = agErrTbl(idx)
''            xRs("行番号") = 1 + idx
''            If xTempTbl(0, 0) <> "" Then
''                xRs("企業名") = xTempTbl(0, 0)
''            End If
''            xRs("営業所名") = agSiireData(4, agIdx)
''            xRs.Update
''            idx = idx + 1
''        Wend
''
''    '   エラーフッダレコード作成
''        xRs.AddNew
''        xRs("ProgramID") = "gmp330"
''        xRs("ﾒｰﾙｱﾄﾞﾚｽ") = agSiireData(2, agIdx)
''        xRs("ﾌｧｲﾙ名") = agFileNm
''        xRs("ﾒｯｾｰｼﾞ") = "業者食材マスタの更新は、上記のエラーの為失敗しました。"
''        xRs("行番号") = 1 + idx
''        If xTempTbl(0, 0) <> "" Then
''            xRs("企業名") = xTempTbl(0, 0)
''        End If
''        xRs("営業所名") = agSiireData(4, agIdx)
''        xRs.Update
''        idx = idx + 1
''        If idx >= 102 Then
''            xRs.AddNew
''            xRs("ProgramID") = "gmp330"
''            xRs("ﾒｰﾙｱﾄﾞﾚｽ") = agSiireData(2, agIdx)
''            xRs("ﾌｧｲﾙ名") = agFileNm
''            xRs("ﾒｯｾｰｼﾞ") = "エラー件数が100件を超えましたので処理を中断しました"
''            xRs("行番号") = 1 + idx
''            If xTempTbl(0, 0) <> "" Then
''                xRs("企業名") = xTempTbl(0, 0)
''            End If
''            xRs("営業所名") = agSiireData(4, agIdx)
''            xRs.Update
''        End If
''
''    '   フッダレコード作成
''        xRs.AddNew
''        xRs("ProgramID") = "gmp330"
''        xRs("ﾒｰﾙｱﾄﾞﾚｽ") = agSiireData(2, agIdx)
''        xRs("ﾌｧｲﾙ名") = agFileNm
''        xRs("ﾒｯｾｰｼﾞ") = "データ入力件数＝" & agInCnt & "件　発生エラー件数＝" & agErrCnt & "件 食材追加件数＝" & agInsCnt & "件　食材更新件数＝" & agUpdCnt & "件　"
''        xRs("行番号") = 99999
''        If xTempTbl(0, 0) <> "" Then
''            xRs("企業名") = xTempTbl(0, 0)
''        End If
''        xRs("営業所名") = agSiireData(4, agIdx)
''        xRs.Update
''        xRs.Close
''        Set xRs = Nothing
''
''    End If
''
''    adoConn.CommitTrans
''    Set xRs = Nothing
''    Exit Sub
''
''ErrorMailUpdProc:
''    Set xRs = Nothing
''    adoConn.RollbackTrans
''    dbErrNumber = Err.Number
''    dbErrDescription = Err.Description
''    Call csPutLog("MailUpdProc", dbErrDescription & "【" & dbSQL & "】", "Err_gmp330")
''    Call asErrorSet(dbErrDescription)
''    On Error GoTo 0
''End Sub
'Rev 14.3.7 end

Private Sub ClrTbl()
'*****************************************************
'*  関数名　　:ClrTbl
'*  引数　　　:なし
'*  戻り値　　:なし
'*  機能概要　:構造体のクリア
'*  備考　　　:
'*  更新履歴　:           Ver 001 版数を001とする
'*  更新履歴　:2005/08/25 Ver 002 by toho大森　配送パターン・店舗単価区分対応
'*            :2008/11/20 Rev 8.11.19 FDB連携機能対応 by 安倍
'*  更新履歴　:2009/10/05 Rev 9.10.5 by 大庭 商品情報管理区分追加
'*            :2010/10/04 Rev 10.10.4 在庫管理情報追加　by 神田
'*            :2014/06/10 Rev 14.6.10 自動承認処理追加対応　by 内田
'*****************************************************

    FtpData01.Kubun = ""            'レコード区分
    FtpData01.Syubetu = ""          'データ種別
    FtpData01.GyousyaCd = ""        '業者CD
    FtpData01.GyousyaSCd = ""       '業者食材CD
    FtpData01.KigyouCd = ""         '企業CD
    FtpData01.KigyouSCd = ""        '企業食材CD
    FtpData01.ToribiFrom = ""       '取扱開始日
    FtpData01.ToribiTo = ""         '取扱終了日
    FtpData01.Tankabi = ""          '新単価開始日
    FtpData01.HOldUrika = ""        '本部旧売価
    FtpData01.HNewUrika = ""        '本部新売価
    FtpData01.TOldUrika = ""        '店舗旧売価
    FtpData01.TNewUrika = ""        '店舗新売価
    FtpData01.TankaTani = ""        '単価単位
    FtpData01.HacyuIri = ""         '発注入数
    FtpData01.HacyuTan = ""         '発注単価
    FtpData01.Szeikubun = ""        '消費税区分
    FtpData01.Hacyukubun = ""       '発注区分
    FtpData01.Buturyukbn = ""       '物流区分
    FtpData01.SyokutiKbn = ""       '諸口区分
    FtpData01.SoubahinKbn = ""      '相場品区分
    FtpData01.TaxRateKubun = ""     '消費税率区分
    
    FtpData02.Kubun = ""                        'レコード区分
    FtpData02.Syubetu = ""                      'データ種別
    FtpData02.GSyokuNm = ""                     '業者食材名称
    FtpData02.GSyokuNmk = ""                    '業者食材カナ名称
    FtpData02.Kikaku = ""                       '規格名称
    FtpData02.KikakuNmk = ""                    '規格カナ名称
    FtpData02.FuteikanTargetKubun = ""          '不定貫対象区分
    FtpData02.DenpyoMeisaiInputTargetKubun = "" '伝票明細入力対象区分
    FtpData02.yobi = ""                         '備考
    
    FtpData03.Kubun = ""                    'レコード区分
    FtpData03.Syubetu = ""                  'データ種別
    FtpData03.KSyokuNm = ""                 '企業食材名称
    FtpData03.KSyokuNmk = ""                '企業食材カナ名称
    FtpData03.New2Kaisi = ""                '新二次店開始日
    FtpData03.NijiSiireCd = ""              '二次店仕入先CD
    FtpData03.New2SiireCd = ""              '新二次店仕入先CD
    FtpData03.Daibunrui = ""                '大分類CD
    FtpData03.Chubunrui = ""                '中分類CD
    FtpData03.TenKTanKbn = ""               '店舗旧単価適用区分 → 追加
    FtpData03.TenSTanKbn = ""               '店舗新単価適用区分 → 追加
    FtpData03.HaisoPtnCd = ""               '配送パターンCD → 追加
    FtpData03.FDBUseKbn = ""                '商品情報管理区分 add Rev 9.10.5
    FtpData03.ShokuzaiShoninRouteCode = ""  '食材承認ルートコード
    
'' add-sta 2008/11/20
    FtpData04.Kubun = ""            'レコード区分
    FtpData04.Syubetu = ""          'データ種別
    FtpData04.GyousyaCd = ""        '業者CD
    FtpData04.MakerCd = ""          'メーカーCD
    FtpData04.MakerPrvCd = ""       'メーカープライベートCD
    FtpData04.SyohinCd = ""         '共通商品CD
    FtpData04.ItfCd = ""            'ITFコード
    FtpData04.KigyoFlg = ""         '企業フラグ
    FtpData04.yobi = ""             '予備
'' add-end 2008/11/20

' add-sta 2010/10/04
    FtpData05.Kubun = ""            'レコード区分
    FtpData05.Syubetu = ""          'データ種別
    FtpData05.ZaikoKbn1 = ""        '在庫管理区分１
    FtpData05.ZaikoKbn2 = ""        '在庫管理区分２
    FtpData05.TokubaiKbn = ""       '特売区分
    FtpData05.Tanni = ""            '在庫管理単位
    FtpData05.DateFrom = ""         '在庫管理期間開始日
    FtpData05.DateTo = ""           '在庫管理期間終了日
    FtpData05.ShomiKikan = ""       '賞味期間
    FtpData05.ShukkaKigen = ""      '出荷期限
    FtpData05.HikiateChk = ""       '引当残数ﾁｪｯｸ
    FtpData05.yobi = ""             '予備
' add-end 2010/10/04

' add-sta 2014/06/10
    FtpData06.Kubun = ""            'レコード区分
    FtpData06.Syubetu = ""          'データ種別
    FtpData06.AddHaisoPtn1 = ""     '追加配送ﾊﾟﾀｰﾝCD1
    FtpData06.AddHaisoPtn2 = ""     '追加配送ﾊﾟﾀｰﾝCD2
    FtpData06.AddHaisoPtn3 = ""     '追加配送ﾊﾟﾀｰﾝCD3
    FtpData06.AddHaisoPtn4 = ""     '追加配送ﾊﾟﾀｰﾝCD4
    FtpData06.yobi = ""             '予備

    FtpData07.Kubun = ""                        'レコード区分
    FtpData07.Syubetu = ""                      'データ種別
    FtpData07.GyoshaBiko = ""                   '業者備考
    FtpData07.NewTaxKubunBeginDate = "99999999" '新消費税区分開始日
    FtpData07.NewTaxKubun = ""                  '新消費税区分
    FtpData07.yobi = ""                         '予備

    FtpData08.Kubun = ""            'レコード区分
    FtpData08.Syubetu = ""          'データ種別
    FtpData08.ShiyoKbn2ka = ""      '2価使用区分
    FtpData08.ShiyoKbn3ka = ""      '3価使用区分
    FtpData08.HOldUrika2 = ""       '本部旧売価2
    FtpData08.TOldUrika2 = ""       '店舗旧売価2
    FtpData08.TOldTankaKbn2 = ""    '店舗旧単価適用区分2
    FtpData08.HNewUrika2 = ""       '本部新売価2
    FtpData08.TNewUrika2 = ""       '店舗新売価2
    FtpData08.TNewTankaKbn2 = ""    '店舗新単価適用区分2
    FtpData08.HacyuIri2 = ""        '発注入数2
    FtpData08.HacyuTan2 = ""        '発注単位2
    FtpData08.HOldUrika3 = ""       '本部旧売価3
    FtpData08.TOldUrika3 = ""       '店舗旧売価3
    FtpData08.TOldTankaKbn3 = ""    '店舗旧単価適用区分3
    FtpData08.HNewUrika3 = ""       '本部新売価3
    FtpData08.TNewUrika3 = ""       '店舗新売価3
    FtpData08.TNewTankaKbn3 = ""    '店舗新単価適用区分3
    FtpData08.HacyuIri3 = ""        '発注入数3
    FtpData08.HacyuTan3 = ""        '発注単位3
    FtpData08.yobi = ""             '予備

    FtpData09.Kubun = ""            'レコード区分
    FtpData09.Syubetu = ""          'データ種別
    FtpData09.GyoshaBiko = ""       '業者備考
    FtpData09.yobi = ""             '予備

    FtpData10.Kubun = ""            'レコード区分
    FtpData10.Syubetu = ""          'データ種別
    FtpData10.GyoshaBiko = ""       '業者備考
    FtpData10.yobi = ""             '予備
' add-end 2014/06/10


End Sub

Sub asSetLogData(apstrST As String, apstrET As String)
'************************************************************************
'* 関数名　　: asSetLogData()
'* 版数　　　: 001
'* 機能概要　: ﾒｯｾｰｼﾞ作成
'* 引数　　　:
'* 戻り値　　:
'* 備考　　　:
'* 更新履歴　: 2001/06/19 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apIdx As Long
Dim apstrMail As String
Dim aplngCnt As Long
    aplngCnt = cGetArrayCount2(agstrError)
    
    Call cDaoGetData("M_ｺﾝﾄﾛｰﾙ", "ASP担当ﾒｰﾙｱﾄﾞﾚｽ", "ID=1", apstrMail)
    
    If aplngCnt <> 0 Then
        ReDim Preserve agstrLogData(6, aplngCnt + 4)
        For apIdx = 0 To UBound(agstrLogData, 2)
            agstrLogData(0, apIdx) = "gmp330"   'ﾌﾟﾛｸﾞﾗﾑID
            agstrLogData(1, apIdx) = apstrMail  'ﾒｰﾙｱﾄﾞﾚｽ
            agstrLogData(2, apIdx) = ""         'ﾌｧｲﾙ名
            agstrLogData(3, apIdx) = apIdx      '行番号
            agstrLogData(4, apIdx) = ""         '企業名
            agstrLogData(5, apIdx) = ""         '営業所名
            
            'ﾒｯｾｰｼﾞ
            Select Case apIdx
            Case 0
                agstrLogData(6, apIdx) = "～業者食材マスタ更新_異常終了～"   'subject
            Case 1
                agstrLogData(6, apIdx) = "データ更新処理で以下のエラーが発生しました"
            Case aplngCnt + 2
                agstrLogData(6, apIdx) = "処理開始時間：" & apstrST
            Case aplngCnt + 3
                agstrLogData(6, apIdx) = "処理終了時間：" & apstrET
            Case aplngCnt + 4
                agstrLogData(6, apIdx) = "データ更新処理は､上記エラーの為失敗しました"
                agstrLogData(3, apIdx) = 99999      '行番号
            Case Else
                agstrLogData(6, apIdx) = agstrError(apIdx - 2)
            End Select
        Next
    Else
        ReDim Preserve agstrLogData(6, 3)
        For apIdx = 0 To UBound(agstrLogData, 2)
            agstrLogData(0, apIdx) = "gmp330"   'ﾌﾟﾛｸﾞﾗﾑID
            agstrLogData(1, apIdx) = apstrMail  'ﾒｰﾙｱﾄﾞﾚｽ
            agstrLogData(2, apIdx) = ""         'ﾌｧｲﾙ名
            agstrLogData(3, apIdx) = apIdx      '行番号
            agstrLogData(4, apIdx) = ""         '企業名
            agstrLogData(5, apIdx) = ""         '営業所名
            'ﾒｯｾｰｼﾞ
            Select Case apIdx
            Case 0
                agstrLogData(6, apIdx) = "～業者食材マスタ更新_結果報告～"   'subject
            Case 1
                agstrLogData(6, apIdx) = "正常終了"
            Case 2
                agstrLogData(6, apIdx) = "処理開始時間：" & apstrST
            Case 3
                agstrLogData(6, apIdx) = "処理終了時間：" & apstrET
                agstrLogData(3, apIdx) = 99999      '行番号
            End Select
        Next
    End If
    
End Sub

Sub asErrorSet(apstrMsg As Variant)
'********************************************************************************
'*  関数名　　: asErrorSet
'*  版数　　　: 001
'*  機能概要　: ｴﾗｰﾒｯｾｰｼﾞｾｯﾄ
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2001/06/19 Ver 001 版数を001とする  by 山村
'*            : Rev 20.4.27  No.126 FTP連携時の仕入先食材コード上書き対応（s-1046） by 川村
'********************************************************************************
Dim aplngIdx As Long
    aplngIdx = cGetArrayCount2(agstrError)
    ReDim Preserve agstrError(aplngIdx)
    agstrError(aplngIdx) = Replace(apstrMsg, "'", "")
    
End Sub

Function afLenb(xString As String) As Integer
    afLenb = LenB(StrConv(xString, vbFromUnicode))
End Function

'構造体ｾｯﾄ
Sub asTxt_FTP02(xString As String)
    With FtpData02
        .Kubun = MidBB(xString, 1, 1)                           'レコード区分
        .Syubetu = MidBB(xString, 2, 2)                         'データ種別
        .GSyokuNm = MidBB(xString, 4, 50)                       '業者食材名称
        .GSyokuNmk = MidBB(xString, 54, 30)                     '業者食材カナ名称
        .Kikaku = MidBB(xString, 84, 20)                        '規格名称
        .KikakuNmk = MidBB(xString, 104, 20)                    '規格カナ名称
        .FuteikanTargetKubun = MidBB(xString, 124, 1)           '不定貫対象区分
        .DenpyoMeisaiInputTargetKubun = MidBB(xString, 125, 1)  '伝票明細入力対象区分
        .GSyokuzaiCodeUpdateKubun = MidBB(xString, 126, 1)      '仕入先食材コード更新区分
        .yobi = MidBB(xString, 127, 2)                          '予備
    End With
End Sub

'構造体ｾｯﾄ
Sub asTxt_FTP03(xString As String)
    With FtpData03
        .Kubun = MidBB(xString, 1, 1)           'レコード区分
        .Syubetu = MidBB(xString, 2, 2)         'データ種別
        .KSyokuNm = MidBB(xString, 4, 50)       '企業食材名称
        .KSyokuNmk = MidBB(xString, 54, 30)     '企業食材カナ名称
        .New2Kaisi = MidBB(xString, 84, 8)      '新二次店開始日
        .NijiSiireCd = MidBB(xString, 92, 8)    '二次店仕入先CD
        .New2SiireCd = MidBB(xString, 100, 8)   '新二次店仕入先CD
        .Daibunrui = MidBB(xString, 108, 4)     '大分類CD
        .Chubunrui = MidBB(xString, 112, 4)     '中分類CD
        .TenKTanKbn = MidBB(xString, 116, 1)    '店舗旧単価適用区分 → 追加
        .TenSTanKbn = MidBB(xString, 117, 1)    '店舗新単価適用区分 → 追加
        .HaisoPtnCd = MidBB(xString, 118, 4)    '配送パターンCD → 追加
        .FDBUseKbn = MidBB(xString, 122, 1)     '商品情報管理区分  add Rev 9.10.5
' edit-sta 2014/06/10
'        .yobi = MidBB(xString, 123, 6)          '備考
        .ShosuHacchu = MidBB(xString, 123, 1)   '小数発注
        .OndoTai = MidBB(xString, 124, 1)       '温度帯
        .ShokuzaiShoninRouteCode = MidBB(xString, 125, 4) '食材承認ルートコード
' edit-end 2014/06/10
    End With
End Sub

'' add-sta 2008/11/20
'FTB連携データ構造体情報セット
Sub asTxt_FTP04(ByVal xString As String)
    With FtpData04
        .Kubun = MidBB(xString, 1, 1)           'レコード区分
        .Syubetu = MidBB(xString, 2, 2)         'データ種別
        .GyousyaCd = MidBB(xString, 4, 8)       '業者CD
        .MakerCd = MidBB(xString, 12, 9)        'メーカーCD
        .MakerPrvCd = MidBB(xString, 21, 13)    'メーカープライベートCD
        .SyohinCd = MidBB(xString, 34, 13)      '共通商品CD
        .ItfCd = MidBB(xString, 47, 16)         'ITFコード
        .KigyoFlg = MidBB(xString, 63, 1)       '企業フラグ
        .yobi = MidBB(xString, 64, 65)          '予備
'        .KigyoFlg = MidBB(xString, 47, 1)       '企業フラグ
'        .yobi = MidBB(xString, 48, 81)          '備考
    End With
End Sub
'' add-end 2008/11/20

' add-sta 2010/10/04
'在庫管理情報ﾃﾞｰﾀ構造体情報セット
Sub asTxt_FTP05(ByVal xString As String)
    With FtpData05
        .Kubun = MidBB(xString, 1, 1)           'レコード区分
        .Syubetu = MidBB(xString, 2, 2)         'データ種別
        .ZaikoKbn1 = MidBB(xString, 4, 1)       '在庫管理区分１
        .ZaikoKbn2 = MidBB(xString, 5, 1)       '在庫管理区分２
        .TokubaiKbn = MidBB(xString, 6, 1)      '特売区分
        .Tanni = MidBB(xString, 7, 1)           '在庫管理単位
        .DateFrom = MidBB(xString, 8, 8)        '在庫管理期間開始日
        .DateTo = MidBB(xString, 16, 8)         '在庫管理期間終了日
        .ShomiKikan = MidBB(xString, 24, 4)     '賞味期間
        .ShukkaKigen = MidBB(xString, 28, 4)    '出荷期限
        .HikiateChk = MidBB(xString, 32, 1)     '引当残数ﾁｪｯｸ
        .yobi = MidBB(xString, 33, 96)          '予備
    End With
End Sub
' add-end 2010/10/04

' add-sta 2014/06/10
'追加情報1ﾃﾞｰﾀ構造体情報セット
Sub asTxt_FTP06(ByVal xString As String)
    With FtpData06
        .Kubun = MidBB(xString, 1, 1)           'レコード区分
        .Syubetu = MidBB(xString, 2, 2)         'データ種別
        .AddHaisoPtn1 = MidBB(xString, 4, 4)    '追加配送ﾊﾟﾀｰﾝCD1
        .AddHaisoPtn2 = MidBB(xString, 8, 4)    '追加配送ﾊﾟﾀｰﾝCD2
        .AddHaisoPtn3 = MidBB(xString, 12, 4)   '追加配送ﾊﾟﾀｰﾝCD3
        .AddHaisoPtn4 = MidBB(xString, 16, 4)   '追加配送ﾊﾟﾀｰﾝCD4
        .yobi = MidBB(xString, 20, 109)         '予備
    End With
End Sub
' add-end 2014/06/10

' add-sta 2014/06/10
'追加情報2ﾃﾞｰﾀ構造体情報セット
Sub asTxt_FTP07(ByVal xString As String)
    With FtpData07
        .Kubun = MidBB(xString, 1, 1)                   'レコード区分
        .Syubetu = MidBB(xString, 2, 2)                 'データ種別
        .GyoshaBiko = MidBB(xString, 4, 100)            '業者備考
        .NewTaxKubunBeginDate = MidBB(xString, 104, 8)   '新消費税区分開始日
        .NewTaxKubun = MidBB(xString, 112, 1)           '新消費税区分
        .yobi = MidBB(xString, 113, 16)                 '予備
    End With
End Sub
' add-end 2014/06/10

' add-sta 2014/06/10
'N値情報ﾃﾞｰﾀ構造体情報セット
Sub asTxt_FTP08(ByVal xString As String)
    With FtpData08
        .Kubun = MidBB(xString, 1, 1)           'レコード区分
        .Syubetu = MidBB(xString, 2, 2)         'データ種別
        .ShiyoKbn2ka = MidBB(xString, 4, 1)     '2価使用区分
        .ShiyoKbn3ka = MidBB(xString, 5, 1)     '3価使用区分
        .HOldUrika2 = MidBB(xString, 6, 9)      '本部旧売価2
        .TOldUrika2 = MidBB(xString, 15, 9)     '店舗旧売価2
        .TOldTankaKbn2 = MidBB(xString, 24, 1)  '店舗旧単価適用区分2
        .HNewUrika2 = MidBB(xString, 25, 9)     '本部新売価2
        .TNewUrika2 = MidBB(xString, 34, 9)     '店舗新売価2
        .TNewTankaKbn2 = MidBB(xString, 43, 1)  '店舗新単価適用区分2
        .HacyuIri2 = MidBB(xString, 44, 9)      '発注入数2
        .HacyuTan2 = MidBB(xString, 53, 4)      '発注単位2
        .HOldUrika3 = MidBB(xString, 57, 9)     '本部旧売価3
        .TOldUrika3 = MidBB(xString, 66, 9)     '店舗旧売価3
        .TOldTankaKbn3 = MidBB(xString, 75, 1)  '店舗旧単価適用区分3
        .HNewUrika3 = MidBB(xString, 76, 9)     '本部新売価3
        .TNewUrika3 = MidBB(xString, 85, 9)     '店舗新売価3
        .TNewTankaKbn3 = MidBB(xString, 94, 1)  '店舗新単価適用区分3
        .HacyuIri3 = MidBB(xString, 95, 9)      '発注入数3
        .HacyuTan3 = MidBB(xString, 104, 4)     '発注単位3
        .yobi = MidBB(xString, 108, 21)         '予備
    End With
End Sub
' add-end 2014/06/10

' add-sta 2014/06/10
'2値追加情報ﾃﾞｰﾀ構造体情報セット
Sub asTxt_FTP09(ByVal xString As String)
    With FtpData09
        .Kubun = MidBB(xString, 1, 1)           'レコード区分
        .Syubetu = MidBB(xString, 2, 2)         'データ種別
        .GyoshaBiko = MidBB(xString, 4, 100)    '業者備考
        .yobi = MidBB(xString, 104, 25)         '予備
    End With
End Sub
' add-end 2014/06/10

' add-sta 2014/06/10
'3値追加情報ﾃﾞｰﾀ構造体情報セット
Sub asTxt_FTP10(ByVal xString As String)
    With FtpData10
        .Kubun = MidBB(xString, 1, 1)           'レコード区分
        .Syubetu = MidBB(xString, 2, 2)         'データ種別
        .GyoshaBiko = MidBB(xString, 4, 100)    '業者備考
        .yobi = MidBB(xString, 104, 25)         '予備
    End With
End Sub
' add-end 2014/06/10

'バイト数で文字分割
Public Function MidBB(sTargetStr As String, lStrPos As Long, lLength As Long) As String

    '対象文字の戻り値をイニシャルクリア！
    MidBB = ""

    '対象文字が"Null"の場合には"Null"を返す。
    If IsNull(sTargetStr) Then
        MidBB = Null
        Exit Function
    End If

    '対象文字列を"Unicode"からシステムの既定のコードページに変換し、
    '"MidB"を使用して、バイト数分の文字列を取得する。
    '再度、システムの既定のコードページを使って、文字列を"Unicode"に変換します。
    MidBB = StrConv(MidB(StrConv(sTargetStr, vbFromUnicode), _
                                             lStrPos, lLength), vbUnicode)

End Function

Private Function afSetFTPErrForArray(pKbn As Integer, pErr As Integer, pStr As String)
'********************************************************************************
'*  関数名　　: apSetFTPErrForArray
'*  版数　　　: 001
'*  機能概要　: FTPエラーメッセージ配列にエラーメッセージを格納
'*  引数　　　: pKbn:pErrcd : エラーCD
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2004/08/16 Ver 001 版数を001とする  by 山村
'********************************************************************************
Dim xCnt As Integer
Dim xTempLine As String
Dim xFTPLine As String
Dim xSpace34 As String * 34

    xTempLine = "M" & Format(pKbn, "00")
    
    Call csErrMsgSet(pErr, pStr)
    
    Select Case pKbn
    Case 0
        xTempLine = xTempLine & xSpace34
    Case Else
        xTempLine = xTempLine & FtpData01.GyousyaSCd
        xTempLine = xTempLine & Right("00000000" & FtpData01.KigyouCd, 8)
        xTempLine = xTempLine & FtpData01.KigyouSCd
    End Select
    
    xCnt = 89 - ZenCnt(ERR_MSG)
    
    xFTPLine = xTempLine & Format(pErr, "00") & Left(ERR_MSG, xCnt)
    
    xCnt = cGetArrayCount2(agAryFTPErr)
    ReDim Preserve agAryFTPErr(xCnt)
        
    agAryFTPErr(xCnt) = xFTPLine & Chr(13) & Chr(10)
    
End Function

Public Sub csErrMsgSet(pErr As Integer, pStr As String)
'********************************************************************************
'*  関数名　　: asErrorSet
'*  版数　　　: 001
'*  機能概要　: ｴﾗｰﾒｯｾｰｼﾞｾｯﾄ
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2004/08/16 Ver 001 版数を001とする  by 山村
'*  更新履歴　: 2005/09/26 Ver 002 エラーチェック不具合対応  by toho大森
'*  更新履歴　: 2008/11/20 Rev8.11.19 FDB連携機能対応 by 安倍
'*            : 2010/10/04 Rev10.10.4 在庫管理情報対応　by 神田
'*            : 2011/01/19 Rev11.1.19 企業食材CD・取扱開始日/取扱終了日ﾁｪｯｸ内容変更による追加 by 西野
'*            : Rev 14.3.7  企業フォルダからの取込機能追加（イートアンド様対応） by 土井
'*            : 2014/06/10 Rev 14.6.10 自動承認処理追加対応　by 内田
'*            : Rev 19.1.7　No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 川村
'*            : Rev 20.4.27  No.126 FTP連携時の仕入先食材コード上書き対応（s-1046） by 川村
'********************************************************************************

    Select Case pErr
    Case 1
        ERR_MSG = pStr & "が指定されている型と異なります"
    Case 2
        ERR_MSG = pStr & "が対象範囲エラー"
    Case 3
        ERR_MSG = pStr & "が未入力です"
    Case 4
        ERR_MSG = pStr & "に使用できない文字が含まれています"
    Case 11
        ERR_MSG = "企業マスタに該当コードが存在しません"
    Case 12
        ERR_MSG = "取引対象企業ではありません"
    Case 13
        ERR_MSG = "仕入先コードが間違っています"
    Case 14
        ERR_MSG = "承認済みの企業食材コードは変更できません"
    Case 15
        ERR_MSG = "新単価開始日が未入力です"
    Case 16
        ERR_MSG = "本部新単価が未入力です（相場品以外は０は不可です）"
    Case 17
        ERR_MSG = "店舗新単価が未入力です（０以下は不可です）"
    Case 18
' edit-sta 2014/06/10
'        ERR_MSG = "本部旧売価は０以下は不可です（相場品以外は０は不可です）"
        ERR_MSG = pStr & "は０以下は不可です（相場品以外は０は不可です）"
' edit-end 2014/06/10
    Case 19
' edit-sta 2014/06/10
'        ERR_MSG = "店舗旧売価は０以下は不可です"
        ERR_MSG = pStr & "は０以下は不可です"
' edit-end 2014/06/10
    Case 20
        ERR_MSG = "諸口の食材は売価を設定することはできません" & pStr
    Case 21
        ERR_MSG = "既存食材の諸口区分を変更することはできません"
    Case 22
        ERR_MSG = "単位マスタに該当コード（" & pStr & "）が存在しません"
    Case 23
        ERR_MSG = "相場品は使用できません"
    Case 24
        ERR_MSG = "仕入先食材カナ名称は半角で入力してください"
    Case 25
        ERR_MSG = "企業食材カナ名称は半角で入力してください"
    Case 26
        ERR_MSG = "規格カナ名称は半角で入力してください"
    Case 27
        ERR_MSG = "該当コードが大分類マスタに存在しません"
    Case 28
        ERR_MSG = "該当コードが中分類マスタに存在しません"
    Case 29
        ERR_MSG = pStr & "にシングルクォート、ダブルクォートは使用できません"
    Case 30
        ERR_MSG = "該当コードが配送パターンマスタに存在しません"    '追加
    Case 31
        ERR_MSG = "承認済み食材に対して企業食材コードが未入力です"
    Case 32
        ERR_MSG = "取扱開始日に取扱終了日以降の日付が入力されています"
    Case 33
        ERR_MSG = "企業食材マスタに同企業食材コードの半製品が存在します"
' add-sta 2014/06/10
    Case 34
        ERR_MSG = pStr & "は入力出来ません"
    Case 35
        ERR_MSG = pStr & "は" & agMaxKetasu & "文字以内です"
    Case 36
        ERR_MSG = "企業食材コードは" & agRuleData.Initial & "で開始してください"
    Case 37
        ERR_MSG = pStr & "は" & agRuleData.Initial & agRuleData.CodeFrom & "～" & agRuleData.Initial & agRuleData.CodeTo & "の範囲内を入力してください"
    Case 38
        ERR_MSG = "企業食材コードの自動付番に失敗しました。企業食材コードが使用コード最大値まで使用されています"
    Case 39
        ERR_MSG = "企業食材コードの自動付番に失敗しました。企業食材マスタに同企業食材コードの半製品が存在します"
    Case 40
        ERR_MSG = "配送ﾊﾟﾀｰﾝに重複があります"
    Case 41
        ERR_MSG = "追加配送ﾊﾟﾀｰﾝコードが不足しています"
    Case 42
        ERR_MSG = pStr & "は" & agCodeKetasu & "文字以内です"
    Case 43
        ERR_MSG = "食材登録ルール設定により、食材の新規登録ができません"
    Case 44
        ERR_MSG = "食材登録ルール設定により、食材の更新ができません"
' add-end 2014/06/10
'' add-sta 2008/11/20
    Case 51
        ERR_MSG = "該当コードがFDB商品情報マスタに存在しません"
'' add-end 2008/11/20
    Case 52
        ERR_MSG = "該当コードが食材承認ルートマスタに存在しません"
    Case 53
        ERR_MSG = "食材承認ルートマスタが存在しません"
    Case 54
        ERR_MSG = "初期値設定の食材承認ルートマスタが存在しません"
    Case 55
        ERR_MSG = pStr & "に削除予定の食材のため更新できません"
'  add-sta 2010/10/04
    Case 61
        ERR_MSG = pStr & "より過去の日付が入力されています"
'  add-end 2010/10/04
    Case 71
        ERR_MSG = "企業コード、仕入先コード、企業食材コードが一意に決まらないため、仕入先食材コードを上書き更新できません（対象件数：" & pStr & "件）"
    Case 72
        ERR_MSG = "変更後の仕入先食材コードは既に使用されているため、仕入先食材コードを上書き更新できません"
    Case 91
        ERR_MSG = pStr & "フォーマットエラー"
    Case 92
        ERR_MSG = "レコード件数が異なります（" & pStr & "）"
    Case Else
        ERR_MSG = pStr
    End Select
        
End Sub

'Private Sub asPutErrData()
Private Sub asPutErrData(Optional pstrErrFileName As String = "")
'********************************************************************************
'*  関数名　　: asPutErrData
'*  版数　　　: 001
'*  機能概要　: ｴﾗｰﾃﾞｰﾀ作成
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2004/08/16 Ver 001 版数を001とする  by 山村
'*            : Rev 14.3.7  企業フォルダからの取込機能追加（イートアンド様対応） by 土井
'********************************************************************************
Dim xRow As Integer
Dim xIdx As Integer
Dim xFreefile As Integer
Dim xFilelength As Long
Dim xFileName As String
Dim xHed As String * 128
Dim xEnd As String * 128
Dim xNow As String
Dim xLine As String

    xRow = cGetArrayCount2(agAryFTPErr)
    
    xFileName = CurDir & "\errsyokuzai.dat"
    
    If Dir(agstrPath & "errsyokuzai.dat") <> "" Then
        Name agstrPath & "errsyokuzai.dat" As agstrPath & "errsyorisyokuzai.tmp"
        FileCopy agstrPath & "errsyorisyokuzai.tmp", xFileName
    End If
    
    xNow = Format(Now, "yyyymmddhhnnss")
    
    xHed = "F00" & xNow & Format(agShiireCd, "00000000") & agFileNm                 'ヘッダ
    xEnd = "E00" & xNow & Format(agShiireCd, "00000000") & Format(xRow, "000000")   'フッタ
    
    xLine = xHed & Chr(13) & Chr(10)
    xFreefile = FreeFile
    Open xFileName For Binary Access Write As xFreefile
    
    xFilelength = LOF(xFreefile)
    Put xFreefile, xFilelength + 1, xLine
    
    For xIdx = 0 To xRow - 1
        xFilelength = LOF(xFreefile)
        Put xFreefile, xFilelength + 1, agAryFTPErr(xIdx)
    Next
    
    xLine = xEnd & Chr(13) & Chr(10)
    xFilelength = LOF(xFreefile)
    Put xFreefile, xFilelength + 1, xLine
    
    Close xFreefile
    
    Name xFileName As agstrPath & "errsyokuzai.dat"
    
    If Dir(agstrPath & "errsyorisyokuzai.tmp") <> "" Then
        Kill agstrPath & "errsyorisyokuzai.tmp"
    End If
    
    'Rev 14.3.7 add
    If pstrErrFileName <> "" Then
        'ﾒｰﾙ添付用のﾌｧｲﾙ名に変更
        Name agstrPath & "errsyokuzai.dat" As agstrPath & pstrErrFileName
        'ﾒｰﾙ添付用ﾌｧｲﾙを専用ﾌｫﾙﾀﾞにｺﾋﾟｰ
        FileCopy agstrPath & pstrErrFileName, agstrMailTmpPath & pstrErrFileName
        'ｺﾋﾟｰ元ﾌｧｲﾙを削除
        Kill agstrPath & pstrErrFileName
    End If
    
    For xIdx = 0 To xRow - 1
        agAryFTPErr(xIdx) = ""
    Next
    'Rev 14.3.7 end
    
    
End Sub

'時間ﾌｫｰﾏｯﾄチェック
Function IsTime(xTime As String)
    
    IsTime = False
    
    If 0 > CInt(Left(xTime, 2)) Or 23 < CInt(Left(xTime, 2)) Then Exit Function
    If 0 > CInt(Mid(xTime, 3, 2)) Or 59 < CInt(Mid(xTime, 3, 2)) Then Exit Function
    If 0 > CInt(Right(xTime, 2)) Or 59 < CInt(Right(xTime, 2)) Then Exit Function
    
    IsTime = True
    
End Function

Private Function afGetItfCD() As Boolean
'************************************************************************
'*  関数名　　: Function afGetItfCD
'*  版数　　　: 001
'*  機能概要　: ITFコード取得関数
'*  引数　　　: 無し
'*  戻り値　　: True:正常 False:異常
'*  備考　　　:
'*  更新履歴  : 2009/05/22 Rev9.5.22 新規作成 by 北原
'************************************************************************
    Dim xSql As String
    Dim xTempTbl() As String

    afGetItfCD = False
    On Error GoTo ErrorHandler

    'M_FDBITF情報.ITFコードの最小値を取得 存在しなければ0を返却
    xSql = "SELECT ISNULL(MIN(ITFコード),0) FROM M_FDBITF情報 "
    xSql = xSql & " WHERE"
    xSql = xSql & " 業者CD = " & Trim(FtpData04.GyousyaCd) & " AND "
    xSql = xSql & " メーカーコード = '" & Trim(FtpData04.MakerCd) & "' AND "
    xSql = xSql & " メーカープライベートコード = '" & Trim(FtpData04.MakerPrvCd) & "' AND "
    xSql = xSql & " 共通商品コード = '" & Trim(FtpData04.SyohinCd) & "'"
    
    Select Case cDaoSel2Mem(xSql, xTempTbl())
    Case SQL_SUCCESS
        FtpData04.ItfCd = xTempTbl(0, 0)
    Case Else
        GoTo ErrorHandler
    End Select

    afGetItfCD = True
    Exit Function

ErrorHandler:
    If dbErrDescription = "" Then
        dbErrNumber = Err.Number
        dbErrDescription = Err.Description
    End If

    Call csPutLog("afGetItfCD", dbErrDescription & "【" & xSql & "】", "Err_gmp330")
    Call asErrorSet(dbErrDescription)
    On Error GoTo 0
End Function


Private Function afApendErrTable(vstrMsg) As Boolean
'************************************************************************
'*  関数名　　: Function afApendErrTable
'*  版数　　　: 001
'*  機能概要　: エラーテーブルにエラーメッセージを追加
'*  引数　　　: vstrMsg : 追加するメッセージ
'*  戻り値　　: まだメッセージが追加可能な場合True、これ以上メッセージが追加できない場合はFalseを返す
'*  備考　　　:
'*  更新履歴  : 2010/01/21 Rev10.1.21 新規作成 by 鈴木
'************************************************************************
    Dim xSql As String
    Dim xTempTbl() As String

On Error Resume Next

    afApendErrTable = False
    
    '連番・件数のカウントアップ
    agErrSeq = agErrSeq + 1
    agErrCnt = agErrCnt + 1
    
    If agErrSeq <= UBound(agErrTbl) Then
        agErrTbl(agErrSeq) = vstrMsg
    End If
    
    If agErrCnt >= ERR_TABLE_NUM Then
        'エラーテーブルの格納可能最大数に達した場合
        Exit Function
    End If
    
    afApendErrTable = True
    
End Function

Private Function afIsNumeric(xText) As Boolean
'************************************************************************
'*  関数名　　: Function afIsNumeric
'*  版数　　　: 001
'*  機能概要　: 数字ﾁｪｯｸ
'*  引数　　　: xText : ﾁｪｯｸ対象文字列
'*  戻り値　　: 対象文字列が(数字)[0～9]である:True  数値でない:False
'*  備考　　　: 小数は戻り値Falseとなる。整数のみ判断可能。
'*  更新履歴  : 2010/10/4 Rev10.10.4 新規作成 by 神田
'************************************************************************
Dim xIdx As Long
    
On Error Resume Next

    afIsNumeric = False
    
    '文字列がNull or 空文字の場合は関数を抜ける
    If Len(xText) = 0 Then
        Exit Function
    End If
    
    '1つでも数値以外があれば関数を抜ける
    For xIdx = 1 To Len(xText)
        If Not Mid(xText, xIdx, 1) Like "[0-9]" Then
            Exit Function
        End If
    Next xIdx

    afIsNumeric = True

End Function







