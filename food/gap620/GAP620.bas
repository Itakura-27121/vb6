Attribute VB_Name = "mGAP620"
'************************************************************************
'*  ファイル名  : GAP620
'*  Revision    : 19.10.30
'*  機能概要    : TECPOS(ST-70/ST-700)データ更新
'*  備考        : ★改修完了時は再取込用のexe（GAP620_解凍後Msg有.exe）も作成してください！★
'*              :【作成方法】
'*              : cLHA.basのcThawingAllの下記ソースのコメント化を解除する
'*              : cZIP.basのcThawZipの下記ソースのコメント化を解除する
'*              :　"MsgBox ("解凍完了。ファイルを入れ替えてください！")"
'*              :
'*  更新履歴    : 2006/05/12 Rev 6.5.12 新規作成 by 安倍
'*              : 2006/07/18 Rev 6.7.18 1ﾌｧｲﾙに複数日データがある場合の対応(解凍方法修正) by 山村
'*              : 2006/09/08 Rev 6.9.8 Key情報不足の為、update追加(売上ﾁｹｯﾄ) by 山村
'*              : 2008/10/09 Rev 8.10.9 券売機ICカード対応によるテーブル定義変更対応 by 土井
'*              : 2011/09/04 Rev 11.9.4 日別売上Fの値割引税項目追加対応 by 土井
'*              : 2011/09/12 Rev 11.9.12 M_売上ﾃﾞｰﾀ取込管理の処理追加 by 高木
'*              : Rev 11.11.17 設定不可の売上区分CDを加味しないよう修正 by 鈴木
'*              : Rev 12.02.17 ジーネット用の取込み口を追加 by 田中
'*            　: 2013/03/18 Rev 13.3.18 解凍エラー時の処理を追加 by 福岡
'*            　: 2013/03/21 Rev 13.3.21 店内飲食/持ち帰りデータの取込み処理追加（虎Corp.対応） by 福岡
'*            　: Rev 13.6.28 個別取込みﾌﾗｸﾞの取得条件にPOS種別を追加（アイビー対応） by 土井
'*          　  : Rev 13.7.22 足しこみ処理に「5：掛売」が含まれていなかったバグ対応  by 土井
'*            　: Rev 13.7.25 取引種別が考慮されていなかったバグ対応　by 土井
'*            　: Rev 13.9.2  虎コーポレーション要望対応　by 土井
'*              : Rev 16.2.2  No.15_060 取消項目追加及びレシート取消情報内訳機能(#182) by 藤本
'*              : Rev 16.3.25 No.16_002 日本ｼｽﾃﾑﾌﾟﾛｼﾞｪｸﾄPOS対応 by 江崎
'*              : Rev 16.7.8  No.16_027 TEC標準フォーマット取込（項目順修正）by 江崎
'*              : Rev 16.9.29 No.16_012 POS取込エラー時対応改善 by 江崎
'*              : Rev 16.12.21 [No.16_063] TECPOSでメニュー設定区分正常化対応 by 江崎
'*              : Rev 17.3.15  [No.16_083] TECPOS 客層別売上集信対応 by 江崎
'*              : Rev 17.9.12  【保守対応】0埋めされたレシートNoの明細が登録されない不具合修正 by 末永
'*              : Rev 17.11.20  No.17_067  TEC_POS　サーバ優先時の仕様変更(s-721) by 西野
'*              : Rev 18.8.21  No.18_034 売上データダウンロード項目追加の件②(s-853) by 松尾
'*              : Rev 19.8.2   No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 吉村み
'*              : Rev 19.10.30 No.19_038 売上の出金データ｛テックPOS（ST-98F）｝の税区分種別に自動的に「０」をセットしたい。(s-1010) by 吉村み
'************************************************************************

Option Explicit

'◆◆◆　変数・定数定義  ◆◆◆
Private Const apPosMaker = "TECPOS2"        'POSﾒｰｶｰ(INI項目名称)
Private Const CON_URIAGE  As Integer = 9    '日別売上(ZTOTAL.CSV)
Private Const CON_MENU  As Integer = 3      'ﾒﾆｭｰ別売上(ZITEM.CSV)
Private Const CON_JIKAN  As Integer = 5     '時間帯別売上(ZTIME.CSV)
Private Const CON_TICKET As Integer = 13    'ﾁｹｯﾄ売上(ZTICKET.CSV)
' Add -S- Rev 13.3.21
Private Const CON_TTOTAL As Integer = 20    '合計ﾄﾗﾝｻﾞｸｼｮﾝ(TTOTAL.CSV)
' Add -E- Rev 13.3.21
'Rev 13.9.2 add
Private Const CON_TITEM As Integer = 21     'ﾒﾆｭｰ別ﾄﾗﾝｻﾞｸｼｮﾝ(TITEM.CSV)
Private Const CON_TTEND As Integer = 22     '支払明細ﾄﾗﾝｻﾞｸｼｮﾝ(TTEND.CSV)
Private Const CON_ZAUDIT As Integer = 23    '監査ファイル(ZAUDIT.CSV)
Private Const CON_ZDEALER As Integer = 24   '扱者集計ファイル(ZDEALER.CSV)
Private Const CON_FREE As Integer = 25      'フリー集計ファイル(ZFREE.CSV)
Private Const P_CON_KEYARR_IDX_KIGYO_CODE As Integer = 0  'キー配列の企業CD
Private Const P_CON_KEYARR_IDX_TENPO_CODE As Integer = 1  'キー配列の店舗CD
Private Const P_CON_KEYARR_IDX_EIGYO_HIDUKE As Integer = 2  'キー配列の営業日付
Private Const P_CON_KEYARR_IDX_WA_WAK_JUDGE As Integer = 4  'キー配列のWAかWAKかNOかの判断

Const P_CON_PROGRAME_ID = "GAP620"            'プログラムID

Const P_CON_COL_TORIHIKISYUBETSU_URIAGE = "'00'"            'Z_TEC合計ﾄﾗﾝｻﾞｸｼｮﾝ.取引種別 (通常売上)
Const P_CON_COL_TORIHIKISYUBETSU_MIKAIKEI_ORDER = "'22'"    'Z_TEC合計ﾄﾗﾝｻﾞｸｼｮﾝ.取引種別 (未会計ｵｰﾀﾞｰ)
Const P_CON_COL_TORIHIKISYUBETSU_VOID = "'30'"              'Z_TEC合計ﾄﾗﾝｻﾞｸｼｮﾝ.取引種別 (VOID)
Const P_CON_COL_TORIHIKISYUBETSU_TORIHIKI_CHUSHI = "'31'"   'Z_TEC合計ﾄﾗﾝｻﾞｸｼｮﾝ.取引種別 (取引中止)
Const P_CON_TORIKESHI_MF_SHORI_SYUBETSU2_TORIKESHI_NORMAL = 1       '取消ﾚｼｰﾄMF.処理種別 (通常（取引中止したアイテムも含む）)
Const P_CON_TORIKESHI_MF_SHORI_SYUBETSU2_TORIKESHI_POS = 2          '取消ﾚｼｰﾄMF.処理種別 (取消（ＰＯＳにて取消したアイテム）)
Const P_CON_TORIKESHI_MF_SHORI_SYUBETSU2_TORIKESHI_HANDY = 3        '取消ﾚｼｰﾄMF.処理種別 (取消（ＯＥＳにて取消，ＰＯＳに呼び出しした際、既にハンディーターミナルにて取消されていたアイテム）)
Const P_CON_COL_NEWARIBIKI_SYUBETSU_SHOKEI1 = "1"           'Z_TEC支払明細ﾄﾗﾝｻﾞｸｼｮﾝ.値引・割引種別(小計１（合計よりマイナス）)

Const P_CON_TORIKESHI_HF_TORIKESHI_NASHI = 1                        '取消ﾚｼｰﾄHF.取消区分 (取消無し)
Const P_CON_TORIKESHI_HF_TORIKESHI_KAIKEIMAE = 2                    '取消ﾚｼｰﾄHF.取消区分 (会計前一括取消)
Const P_CON_TORIKESHI_HF_TORIKESHI_KAIKEIGO = 3                     '取消ﾚｼｰﾄHF.取消区分 (会計後一括取消)
      
Const P_CON_TORIKESHI_MF_MENU_TORIKESHI_KUBUN_NASHI = 1        '取消ﾚｼｰﾄMF.ﾒﾆｭｰ取消区分 (取消無し)
Const P_CON_TORIKESHI_MF_MENU_TORIKESHI_KUBUN_HANDY = 2        '取消ﾚｼｰﾄMF.ﾒﾆｭｰ取消区分 (ハンディメニュー取消)
Const P_CON_TORIKESHI_MF_MENU_TORIKESHI_KUBUN_POS = 3          '取消ﾚｼｰﾄMF.ﾒﾆｭｰ取消区分 (POSメニュー取消)

Const P_CON_URIAGE_TORIKOMI_URIAGE_TAX_CALC_INCLUDE_TAX = 0    'M_売上ﾃﾞｰﾀ取込管理.TEC売上税抜計算 (税込計算)
Const P_CON_URIAGE_TORIKOMI_URIAGE_TAX_CALC_EXCLUDE_TAX = 1    'M_売上ﾃﾞｰﾀ取込管理.TEC売上税抜計算 (税抜計算)

Const P_CON_URIAGE_TORIKOMI_URIAGE_TAX_CALC_HASU_KUBUN_FLOOR = 0    'M_売上ﾃﾞｰﾀ取込管理.TEC売上税抜計算端数処理区分 (切捨て)
Const P_CON_URIAGE_TORIKOMI_URIAGE_TAX_CALC_HASU_KUBUN_ROUND = 1    'M_売上ﾃﾞｰﾀ取込管理.TEC売上税抜計算端数処理区分 (四捨五入)
Const P_CON_URIAGE_TORIKOMI_URIAGE_TAX_CALC_HASU_KUBUN_CEILING = 2  'M_売上ﾃﾞｰﾀ取込管理.TEC売上税抜計算端数処理区分 (切上げ)

Const P_CON_MENU_MASTER_TAX_KUBUN_SOTOZEI = 0    'M_ﾒﾆｭｰ(M_店舗ﾒﾆｭｰ).消費税区分 (外税)
Const P_CON_MENU_MASTER_TAX_KUBUN_UCHIZEI = 1    'M_ﾒﾆｭｰ(M_店舗ﾒﾆｭｰ).消費税区分 (内税)
Const P_CON_MENU_MASTER_TAX_KUBUN_HIKAZEI = 2    'M_ﾒﾆｭｰ(M_店舗ﾒﾆｭｰ).消費税区分 (非課税)

Const P_CON_MENU_MASTER_TAX_RATE_KUBUN_REDUCED = 0      'M_ﾒﾆｭｰ(M_店舗ﾒﾆｭｰ).消費税率区分 (軽減税率)
Const P_CON_MENU_MASTER_TAX_RATE_KUBUN_STANDARD = 1     'M_ﾒﾆｭｰ(M_店舗ﾒﾆｭｰ).消費税率区分 (標準税率)

Private xTimeMinute As Integer              '時間区切り（0分、30分）

Private agstrCsvData() As String            'DATA一時保存配列
Private apstrSysDate As String              '更新日付
Private xFreefile As Integer                'ﾌｧｲﾙﾅﾝﾊﾞｰ
Private xIdx As Integer                     'ｶｳﾝﾀ
Private xFileNm As String                   'ﾌｧｲﾙ名称
Private pFile As String
Private xFilelength As Long
Private pTenko As Integer
Private aplngGyo As Long

'ヘッダー情報格納変数
Private xKigyoCD    As Long                 '企業CD
Private xTenpoCd    As Integer              '店舗CD
Private xPOSType    As Integer              'POSﾀｲﾌﾟ
Private xPOSNo      As Integer              'POS№
Private xDataKubun  As String               'データ種別
Private xEigyoYMD   As String               '営業日
Private xKoushinYMD As String               '更新日付
Private xZct        As Long                 '精算回数

Private apintJikanbetuZeiFlg      As Integer    '--- 時間別税ﾌﾗｸﾞ(0:税込み、1:税抜き)
''Private apintZikanTanpinNebikiFlg As Integer    '--- 時間別単品値引ﾌﾗｸﾞ(0:値割引後、1:値割引前)
Private agintZikanNebikiFlg       As Integer    '--- 時間別値引ﾌﾗｸﾞ(0:値割引後、1:値割引前)
' Add -S- Rev 13.3.21
Public agintInOutLoadFlg          As Integer    '--- INOUT取込ﾌﾗｸﾞ(0:取り込まない、1:取込む)
Public agstrTakeOutMenuCd         As String     '--- ﾃｲｸｱｳﾄ用ﾒﾆｭｰCD・・・複数設定有り⇒例) '1', '3', '5'
Public agstrTakeOutMenuReplaceCd  As String     '--- ﾃｲｸｱｳﾄ用ﾒﾆｭｰ置換CD
Public agstrTakeOutMenuReplaceNm  As String     '--- ﾃｲｸｱｳﾄ用ﾒﾆｭｰ置換名称
Public agblnTtotalFileFlg         As Boolean    '--- TTOTAL.CSVﾌｧｲﾙ有無ﾌﾗｸﾞ(False:無し、True:有り)
' Add -E- Rev 13.3.21

Private xErrKigyoCd() As String     'ﾏｽﾀに存在しない企業CD
Private xErrTenpoCd() As String     'ﾏｽﾀに存在しない店舗CD
Private xErrUriDate() As String     'ｴﾗｰ判定された営業日 → 追加

Private agErrFlg As String          'エラー発生フラグ

Public agintDatSyoriFlg As Integer  '個別取込ﾌﾗｸﾞ
Public Const P_CON_FLG_MAIN As Integer = 0      'POSメイン
Public Const P_CON_FLG_KOBETU As Integer = 1    '個別企業取込
Public Const P_CON_FLG_REIMPORT As Integer = 2  '再取込

'エラーファイル格納配列(複数ファイル対応)
Public agstrErrFileName() As String
Public aglngErrFileCount As Long

Private Const CON_ORIGIN_TIMEOUT = 600

'売上取込設定の値を保持
'①　売上の取込に使用
Private apintFleeShukeiKbn1 As Integer          'TECﾌﾘｰ1集計区分
Private apintFleeShukeiKbn2 As Integer          'TECﾌﾘｰ2集計区分
Private apintFleeShukeiKbn3 As Integer          'TECﾌﾘｰ3集計区分
Private apintKyakusoZeiFlg As Integer           '客層別税ﾌﾗｸﾞ
Private apintKyakusoNebikiFlg As Integer        '客層別値引ﾌﾗｸﾞ
Private apintUriageTaxCalc As Integer           'TEC売上税抜計算
Private apintUriageTaxCalcHasuKubun As Integer  'TEC売上税抜計算端数処理区分

'②　売上取込設定画面の選択値により取込可否を判定
Private apintJikanInputFlg As Integer           '時間別取込ﾌﾗｸﾞ
Private apintMenuInputFlg As Integer            'ﾒﾆｭｰ別取込ﾌﾗｸﾞ
Private apintJikanMenuInputFlg As Integer       '時間別ﾒﾆｭｰ取込ﾌﾗｸﾞ
Private apintKyakusoInputFlg As Integer         '客層別取込ﾌﾗｸﾞ
Private apintJikanKyakusoInputFlg As Integer    '時間別客層取込ﾌﾗｸﾞ
Private apintShiharaiInputFlg As Integer        '支払明細取込ﾌﾗｸﾞ
Private apintNebikiInputFlg As Integer          '値引明細取込ﾌﾗｸﾞ
Private apintTicketInputFlg As Integer          'ﾁｹｯﾄ売上取込ﾌﾗｸﾞ
Private apintTorikeshiInputFlg As Integer       '取消明細取込ﾌﾗｸﾞ
Private apintMenubetsuFreeShukeiKbn As Integer  'TECﾒﾆｭｰ別ﾌﾘｰ集計区分

'③　売上取込設定画面の選択値によりﾒﾆｭｰ項目のﾛｰｶﾙ優先/ｻｰﾊﾞ優先を判定
Private apintServerPriorityFlg As Integer            'ｻｰﾊﾞ優先ﾌﾗｸﾞ(詳細設定参照判断)
Private apintServerPriorityFlg_MenuSystem As Integer 'ﾒﾆｭｰ体系
Private apintServerPriorityFlg_MenuName As Integer   'ﾒﾆｭｰ名称
Private apintServerPriorityFlg_Cost As Integer       '原価
Private Type apMenuItemSql                           'ﾒﾆｭｰ項目のSQL
 MenuSystem1 As String                               'ﾒﾆｭｰ体系1
 MenuSystem2 As String                               'ﾒﾆｭｰ体系2
 MenuName As String                                  'ﾒﾆｭｰ名称
 Cost As String                                      '原価
 Grouping As String                                  'GROUP化
End Type
Dim apMenuSql As apMenuItemSql
Private Const P_CON_FLG_OFF = 0
Private Const P_CON_FLG_ON = 1
'◆◆◆　TECPOSﾒｲﾝ処理　◆◆◆

Private Sub Main()
    Dim xTemp As Variant

    '二重起動チェック
    If Not cAppDupChk() Then
        End
    End If
    
    ' ログ出力フラグの値をINIファイルから取得
    agLogFlg = Trim(INIGetSettingString("LOG", "GAP620", CurDir & "\CONST.INI"))
    aglngErrFileCount = 0
    ' 処理済店舗格納配列をクリア
    Erase agstrTenpo
    
    'POSﾒｲﾝ処理
    agintDatSyoriFlg = P_CON_FLG_MAIN    'ファイルの企業を使用
    Call cPosMain(apPosMaker)
    ' 処理済店舗格納配列をクリア
    Erase agstrTenpo
    agintDatSyoriFlg = P_CON_FLG_KOBETU    'マスタの企業を使用
    Call cPosMainKobetu(apPosMaker)
    '再取込処理
    ' 処理済店舗格納配列をクリア
    Erase agstrTenpo
    agintDatSyoriFlg = P_CON_FLG_REIMPORT    'L_POS再取込指示Fの企業を使用
    Call cReImportPosInstruct(apPosMaker)

End Sub

Public Function cfDatSyori(ByVal xLha As String, pFile As String) As Boolean
'************************************************************************
'*  関数名　　: cfDatSyori()
'*  機能概要　: CSVﾌｧｲﾙのﾃﾞｰﾀ処理
'*  引数　　　: xLha : 処理対象Lhaファイル名
'*            : pFile: 処理対象CSVファイル名
'*  戻り値　　: 正常：True 異常：False
'*  備考　　　:
'*  更新履歴　: 2006/05/12 Rev 6.5.12 新規作成 by 安倍
'*            : 2011/09/12 Rev 11.9.12 M_売上ﾃﾞｰﾀ取込管理の処理追加 by 高木
'*          　: 2013/03/21 Rev 13.3.21 店内飲食/持ち帰りデータの取込み処理追加（虎Corp.対応） by 福岡
'*            : 2016/09/29 Rev 16.9.29  No.16_012 POS取込エラー時対応改善 by 江崎
'*  　　　　  : 2017/03/15 Rev 17.3.15  No.16_083 TECPOS 客層別売上集信対応 by 江崎
'************************************************************************
    Dim xData As String
    Dim xTranFlg As String      'トラン判定フラグ(0:トランザクション無し 1:トランザクション中 2:ロールバック発生)
    Dim xErrFlg  As String      'エラー判定フラグ
    Dim xIdxCnt As Integer      ' データ項目数(読み込み行分)

    On Error GoTo Error_Proc

    'ﾛｸﾞ出力 (基本的にはﾃﾞﾊﾞｯｸﾞ用)
''    Call csPutLog("cfDatSyori", "CSV→配列　ﾌｧｲﾙ名【" & pFile & "】", agPosExeID, CInt(agLogFlg))

    xTranFlg = 0
    xErrFlg = 0
    agErrFlg = 0

    ' 処理対象ファイルをオープン
    xFreefile = FreeFile
    xFileNm = agPosDataPath & pFile
    Open xFileNm For Input As xFreefile

    'ファイルサイズ取得
    xFilelength = LOF(xFreefile)
    'データ存在チェック
    If xFilelength = 0 Then
        Close #xFreefile
        Exit Function
    End If

    '1行目(ヘッダ行)を読み込み
    Line Input #xFreefile, xData
    ' 読み込み行番号カウンタに初期値を設定
    aplngGyo = 1

    'CSVファイルを配列へ(Header行)
    If Not (afHeadCsvToArray(xData)) Then
        agstrDBError = pFile & "：データフォーマットエラー" & " " & aplngGyo & "行目"
        'ﾒｰﾙ設定
        Call asSetErrorArray(agstrDBError, "cfDatSyori")
        GoTo Error_Warn
    End If

    ' 取得したヘッダ行配列からデータの内容チェックを行う
    If afCheckHeadCsvArray(agstrCsvData) = False Then
        agstrDBError = pFile & "：データフォーマットエラー" & " " & aplngGyo & "行目"
        'ﾒｰﾙ設定
        Call asSetErrorArray(agstrDBError, "cfDatSyori")
        ' エラー処理
        GoTo Error_Warn
    End If
    

    ' 2行目は項目名行なので読み飛ばし
    Line Input #xFreefile, xData
    aplngGyo = aplngGyo + 1
    
    Select Case agintDatSyoriFlg
    Case P_CON_FLG_MAIN
        '再取込指示F登録用(全て/個別取込を区別するため)
        agstrPosImportInfo_KigyoCd = 0
        agstrPosImportInfo_TenpoCd = 0
        
        xKigyoCD = afGetDataImportControl(CLng(agstrCsvData(0)), CInt(agstrCsvData(1)), xLha)
        ' 店舗CD
        xTenpoCd = CInt(agstrCsvData(1))
    Case P_CON_FLG_KOBETU
        '再取込指示F登録用(全て/個別取込を区別するため)
        agstrPosImportInfo_KigyoCd = CLng(agstrKobetuKigyo)
        agstrPosImportInfo_TenpoCd = CInt(agstrCsvData(1))
        
        '個別企業取込
        xKigyoCD = afGetDataImportControlKobetu(CLng(agstrKobetuKigyo), CInt(agstrCsvData(1)), xLha)
        ' 店舗CD
        xTenpoCd = CInt(agstrCsvData(1))
    Case P_CON_FLG_REIMPORT
        '再取込
        If agReImportKigyoCd = 0 And agReImportTenpoCd = 0 Then
            If agstrPosImportInfo_KigyoCd = 0 And agstrPosImportInfo_TenpoCd = 0 Then
                '全て
                xKigyoCD = afGetDataImportControl(CLng(agstrCsvData(0)), CInt(agstrCsvData(1)), xLha)
                ' 店舗CD
                xTenpoCd = CInt(agstrCsvData(1))
            Else
                '個別企業
                xKigyoCD = afGetDataImportControlKobetu(CLng(agstrPosImportInfo_KigyoCd), CInt(agstrPosImportInfo_TenpoCd), xLha)
                ' 店舗CD
                xTenpoCd = agstrPosImportInfo_TenpoCd
            End If
        Else
            ' 企業CD
            xKigyoCD = afGetDataImportControlKobetu(CLng(agReImportKigyoCd), CInt(agReImportTenpoCd), xLha)
            ' 店舗CD
            xTenpoCd = agReImportTenpoCd
        End If
    End Select
    If xKigyoCD = 0 Then
        ' エラー発生
        GoTo Error_Warn
    End If
    ' POS種別
    xPOSType = 1  '' とりあえず暫定で設定してみる　"ST-70系"
    ' POS番号
    xPOSNo = CInt(agstrCsvData(2))
    ' 売上日(営業日付)
    xEigyoYMD = CStr(agstrCsvData(3))
    xEigyoYMD = Left(xEigyoYMD, 4) & "/" & Mid(xEigyoYMD, 5, 2) & "/" & Right(xEigyoYMD, 2)
    ' 日計精算日付時刻
    xKoushinYMD = CStr(agstrCsvData(4))
    If Len(xKoushinYMD) = 12 Then
        xKoushinYMD = Left(xKoushinYMD, 4) & "/" & Mid(xKoushinYMD, 5, 2) & "/" & Mid(xKoushinYMD, 7, 2) & " " & _
                      Mid(xKoushinYMD, 9, 2) & ":" & Right(xKoushinYMD, 2)
    Else
        'バッチ開始時間をセット(YYYY/MM/DD HH:MM)
        xKoushinYMD = Format(agstrPosImportInfo_ImportDate, "yyyy/mm/dd hh:mm")
    End If
    If Not (IsDate(xKoushinYMD)) Then
        '日付として妥当でない場合、バッチ開始日付をセット
        xKoushinYMD = Format(agstrPosImportInfo_ImportDate, "yyyy/mm/dd hh:mm")
    End If
    ' 日計精算回数
    xZct = CInt(agstrCsvData(5))

' Add -S- Rev 13.3.21
    If afGetTenpoM(xKigyoCD, xTenpoCd, xLha) = False Then GoTo Error_Warn
' Add -E- Rev 13.3.21

    xTimeMinute = 0     'Rev 13.9.2 add
    ' 処理ファイル名称から処理データ区分を設定
    Select Case UCase(pFile)
        Case "ZTOTAL.CSV"
            ' データ種別を設定
            xDataKubun = CON_URIAGE
            ' 項目数を設定
            xIdxCnt = 13
        Case "ZITEM.CSV"
            ' データ種別を設定
            xDataKubun = CON_MENU
            ' 項目数を設定
            xIdxCnt = 195
        Case "ZTIME.CSV"
            ' データ種別を設定
            xDataKubun = CON_JIKAN
            ' 項目数を設定
            xIdxCnt = 63
        Case "ZTICKET.CSV"
            ' データ種別を設定
            xDataKubun = CON_TICKET
            ' 項目数を設定
            xIdxCnt = 11
        Case "TTOTAL.CSV"
            ' データ種別を設定
            xDataKubun = CON_TTOTAL
            ' 項目数を設定
            xIdxCnt = 183
        
        Case "TITEM.CSV"
            ' データ種別を設定
            xDataKubun = CON_TITEM
            ' 項目数を設定
            xIdxCnt = 38
        Case "TTEND.CSV"
            xDataKubun = CON_TTEND
            xIdxCnt = 25
        Case "ZAUDIT.CSV"
            xDataKubun = CON_ZAUDIT
            xIdxCnt = 26
        Case "ZDEALER.CSV"
            xDataKubun = CON_ZDEALER
            xIdxCnt = 65
        Case "ZFREE.CSV"
            xDataKubun = CON_FREE
            xIdxCnt = 66
        Case Else
            If UCase(pFile) Like "TTOTAL*" Then
                xDataKubun = CON_TTOTAL
                xIdxCnt = 183
            ElseIf UCase(pFile) Like "TITEM*" Then
                xDataKubun = CON_TITEM
                xIdxCnt = 38
            ElseIf UCase(pFile) Like "TTEND*" Then
                xDataKubun = CON_TTEND
                xIdxCnt = 25
            Else
                GoTo Next_Rec
            End If
    End Select

    If EOF(xFreefile) = True Then GoTo Next_Rec
    
    ' 次行(3行目)を読み込み
    Line Input #xFreefile, xData
    aplngGyo = aplngGyo + 1

    '読み込み行(3行目以降)の内容を配列へ格納
    If Not (afCsvToArray(xData, xIdxCnt)) Then
        GoTo Next_Rec
    End If

    ' トランザクション開始
    adoConn.BeginTrans
    xTranFlg = 1
    xErrFlg = 0

    '配列からWkへ
    Select Case CInt(xDataKubun)   'ﾃﾞｰﾀ種別
        Case CON_URIAGE     '日別売上
            If Not (afInsWKUriage(pFile)) Then
                xErrFlg = 1
                GoTo Next_Rec
            End If
        Case CON_MENU       'ﾒﾆｭｰ別売上
            If Not (afInsWKMenu()) Then
                xErrFlg = 1
                GoTo Next_Rec
            End If
        Case CON_JIKAN      '時間帯別売上
            If Not (afInsWKJikan()) Then
                xErrFlg = 1
                GoTo Next_Rec
            End If
        Case CON_TICKET     'ﾁｹｯﾄ別
            If Not afInsWKTicket() Then
                xErrFlg = 1
                GoTo Next_Rec
            End If
        Case CON_TTOTAL
            If agintInOutLoadFlg = 1 Then
                'IN/OUT客数・組数更新
                If Not afUpdWKCount() Then
                    xErrFlg = 1
                    GoTo Next_Rec
                End If
            End If
            '合計ﾄﾗﾝ登録
            If Not afInsZTTOTAL() Then
                xErrFlg = 1
                GoTo Next_Rec
            End If
        Case CON_TITEM
            If agintInOutLoadFlg = 1 Then
                '時間帯別ﾒﾆｭｰ
                If Not afInsTranMenu() Then
                    xErrFlg = 1
                    GoTo Next_Rec
                End If
            End If
            '商品明細ﾄﾗﾝ登録
            If Not afInsZTITEM() Then
                xErrFlg = 1
                GoTo Next_Rec
            End If
        Case CON_TTEND
            If Not afInsZTTEND() Then
                xErrFlg = 1
                GoTo Next_Rec
            End If
        Case CON_ZAUDIT
            If Not afInsZAUDIT() Then
                xErrFlg = 1
                GoTo Next_Rec
            End If
        Case CON_ZDEALER
            If Not afInsZDEALER() Then
                xErrFlg = 1
                GoTo Next_Rec
            End If
        Case CON_FREE
            If Not afInsZFREE() Then
                xErrFlg = 1
                GoTo Next_Rec
            End If
    End Select

Next_Rec:
    Close xFreefile

    If xTranFlg = 1 Then
        ' トランザクション発生中ならば
        If xErrFlg = 1 Then
            ' エラー発生ならば
            adoConn.RollbackTrans
            xTranFlg = 2
            xErrFlg = 0
        Else
            adoConn.CommitTrans
        End If
    End If

    ' 正常処理されているならば
    If agErrFlg = 0 Then
''        agstrDBError = xLha & "：正常終了 "
''        Call csErrorSet(agstrDBError, agDatError())     'POS集信ｾﾝﾀｰﾒｰﾙ設定
        cfDatSyori = True
    End If
    Exit Function

'☆☆☆　異常処理  ☆☆☆
Error_Proc:
    agstrDBError = pFile & "：データフォーマットエラー" & " " & aplngGyo & "行目"
    'ﾒｰﾙ設定
    Call asSetErrorArray(agstrDBError, "cfDatSyori")
    If Not ((agstrPosImportInfo_PosKind = CON_POS_KIND_14) Or (agintDatSyoriFlg = P_CON_FLG_REIMPORT)) Then
        'TECコンタクトセンターに警告を出す
        agFmtError = False
    End If
    
    '例外系の場合も次行へ
    xErrFlg = 1
    agErrFlg = 1
    Resume Next_Rec

'☆☆☆　異常処理(致命的エラー)  ☆☆☆
Error_Warn:
    'トラン中の場合、ロールバック
    If xTranFlg = 1 Then
        adoConn.RollbackTrans   'ﾛｰﾙﾊﾞｯｸ
    End If

    Close xFreefile
    If Not ((agstrPosImportInfo_PosKind = CON_POS_KIND_14) Or (agintDatSyoriFlg = P_CON_FLG_REIMPORT)) Then
        'TECコンタクトセンターに警告を出す
        agFmtError = False
    End If
End Function

Private Function afHeadCsvToArray(xData As String) As Boolean
'************************************************************************
'*  関数名　　: afHeadCsvToArray()
'*  機能概要　: CSV → 配列(ヘッダー情報取得)
'*  引数　　　: xData: 読み込みデータ文字列
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2006/05/12 Rev 6.5.12 新規作成 by 安倍
'************************************************************************
Dim apintindex As Long
Dim xField As Long

On Error GoTo Error_Proc

    afHeadCsvToArray = False

    xField = 0
    Erase agstrCsvData
    ReDim agstrCsvData(xField)

    For apintindex = 0 To Len(xData)
        ' ','を見つけた場合は配列の要素数を拡張
        If Mid(xData, apintindex + 1, 1) = Chr(44) Then
            xField = xField + 1
            ReDim Preserve agstrCsvData(xField)
        Else
            agstrCsvData(xField) = agstrCsvData(xField) & Mid(xData, apintindex + 1, 1)
        End If
    Next

    afHeadCsvToArray = True
Exit Function

'☆☆☆　異常処理  ☆☆☆
Error_Proc:
    agstrDBError = Replace(Err.Description, "'", "")
    agstrDBError = agstrDBError & " " & aplngGyo & "行目"
    Call csErrorSet(agstrDBError, agSysError())     'ASPITﾒｰﾙ設定
End Function

Private Function afCheckHeadCsvArray(ByRef xData() As String)
'************************************************************************
'*  関数名　　: afCheckHeadCsvArray()
'*  機能概要　: 配列(ヘッダー情報)情報内容正常性チェック
'*  引数　　　: xData: ヘッダ情報格納配列
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2006/05/12 Rev 6.5.12 新規作成 by 安倍
'************************************************************************
    afCheckHeadCsvArray = False

    '項目数チェック(企業CD,店舗CD,POS番号,営業日付,日計精算日付時刻,日計精算回数)
    'If UBound(agstrCsvData) <> 5 Then
    '    Exit Function
    'End If

    '企業CDの桁数チェック
''    If Len(agstrCsvData(0)) = 4 Then
        ' 企業CDが数値であるかチェック
        If Not IsNumeric(agstrCsvData(1)) Then
            Exit Function
        End If
''    Else
''        Exit Function
''    End If

    '店舗CDの範囲チェック
    If Val(agstrCsvData(1)) > 9999 Then
        Exit Function
    Else
        ' 店舗CDが数値であるかチェック
        If Not IsNumeric(agstrCsvData(2)) Then
            Exit Function
        End If
    End If

    '売上日(CSV上の営業日付)の桁数チェック
    If Len(agstrCsvData(3)) <> 8 Then
        Exit Function
    Else
        ' 売上日をフォーマット (99999999 → 9999/99/99)
        xEigyoYMD = Left(agstrCsvData(3), 4) & "/" & Mid(agstrCsvData(3), 5, 2) & "/" & Right(agstrCsvData(3), 2)
        ' 売上日が日付として不正でないかチェック
        If Not (IsDate(xEigyoYMD)) Then
            Exit Function
        End If
    End If

    afCheckHeadCsvArray = True
End Function


Private Function afCsvToArray(xData As String, xFldNum As Integer) As Boolean
'************************************************************************
'*  関数名　　: afCsvToArray()
'*  機能概要　: CSV → 配列
'*  引数　　　: xData:読み込みデータ文字列 xFldNum:データ格納配列
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2006/05/12 Rev 6.5.12 新規作成 by 安倍
'*          　: 2013/03/21 Rev 13.3.21 xFldCnt = xFldNumで抜ける処理を追加 by 福岡
'************************************************************************
    Dim i As Integer
    Dim j As Integer
    Dim xTempStr As String
    Dim xRecCnt As Long
    Dim xFldCnt As Integer

    On Error GoTo Error_Proc
    afCsvToArray = False

    Erase agstrCsvData

''  ' すでに最終行まで読み込んでいるなら終了
''  If EOF(xFreefile) = True Then Exit Function

    xTempStr = ""
    xRecCnt = 2
    xFldCnt = 0

    Do
        ReDim Preserve agstrCsvData(xFldNum, xRecCnt)
        For i = 1 To Len(xData)
            Select Case Mid(xData, i, 1)
                Case Chr(34)    'ダブルクォーテーション
                    For j = i + 1 To Len(xData)
                        If Mid(xData, j, 1) = Chr(34) Then
                            j = j + 1
                            If j <= Len(xData) Then
                                If Mid(xData, j, 1) = Chr(34) Then
                                    'ダブルクォーテーションを加える
                                    xTempStr = xTempStr & Chr(34)
                                Else
                                    '現フィールド終了
                                    agstrCsvData(xFldCnt, xRecCnt) = xTempStr
                                    xFldCnt = xFldCnt + 1
                                    xTempStr = ""
                                    i = j
                                    Exit For
                                End If
                            Else
                                '現フィールド終了
                                agstrCsvData(xFldCnt, xRecCnt) = xTempStr
                                xFldCnt = xFldCnt + 1
                                xTempStr = ""
                                i = j
                                Exit For
                            End If
                        Else
                            xTempStr = xTempStr & Mid(xData, j, 1)
                        End If
                    Next
                Case Chr(44)    'カンマ
                    agstrCsvData(xFldCnt, xRecCnt) = xTempStr
' Add -S- Rev 13.3.21
                    If xFldCnt = xFldNum Then Exit For
' Add -E- Rev 13.3.21
                    xFldCnt = xFldCnt + 1
                    xTempStr = ""
                Case Else
                    'その他
                    xTempStr = xTempStr & Mid(xData, i, 1)
            End Select
        Next

        agstrCsvData(xFldCnt, xRecCnt) = xTempStr

        If EOF(xFreefile) = True Then Exit Do

        '次行読込
        Line Input #xFreefile, xData
        aplngGyo = aplngGyo + 1
        xTempStr = ""
        xRecCnt = xRecCnt + 1
        xFldCnt = 0
    Loop

    afCsvToArray = True
Exit Function

'☆☆☆　異常処理  ☆☆☆
Error_Proc:
    agstrDBError = Replace(Err.Description, "'", "")
    agstrDBError = agstrDBError & " " & aplngGyo & "行目"
    Call csErrorSet(agstrDBError, agSysError())
End Function

Private Function afInsWKUriage(ByVal pFile As String) As Boolean
'************************************************************************
'*  関数名　　: afInsWKUriage()
'*  機能概要　: 配列 → DB(日別売上)
'*  引数　　　: pFile:
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2006/05/12 Rev 6.5.12 新規作成 by 安倍
'*          　: 2013/03/21 Rev 13.3.21 店内飲食/持ち帰りデータの取込み処理追加（虎Corp.対応） by 福岡
'*          　: Rev 19.8.2   No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 吉村み
'************************************************************************
Dim xUriageNendo As Integer     '売上年度
Dim xWeekCd As Currency         '週CD
Dim xHolidayKbn As Integer      '休日区分
Dim xPosNm As String            'POSﾀｲﾌﾟ名称
Dim xCnt As Integer
Dim xTemp As Variant
Dim xRow As Long
Dim xErrStr As String       'エラー文言
Dim xIdx_ReducedTaxRateKingaku As Integer

On Error GoTo Error_Proc

    afInsWKUriage = False

    '更新可能企業かﾁｪｯｸ
    If Not (afchkErrCd(1, xKigyoCD, xTenpoCd, xEigyoYMD)) Then
        Exit Function
    End If

    'POSタイプ
    ' 天候
    pTenko = agstrCsvData(3, 169)
    ' POS名称
    xPosNm = "ST70系"

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afInsWKUriage", "配列→Z_TEC取引別精算　企業【" & xKigyoCD & "】店舗【" & xTenpoCd & "】売上日【" & xEigyoYMD & "】POSタイプ【" & xPosNm & "】", agPosExeID, CInt(agLogFlg))

    'Z_TEC取引別精算を開く
    dbSQL = "SELECT * FROM Z_TEC取引別精算 "
    dbSQL = dbSQL & "WHERE 企業CD = " & xKigyoCD
    dbSQL = dbSQL & " AND 店NO = " & xTenpoCd
    dbSQL = dbSQL & " AND REGNO = " & xPOSNo
    dbSQL = dbSQL & " AND 営業日付 = '" & xEigyoYMD & "'"
    dbSQL = dbSQL & " AND 日計ZCT = " & xZct
    adoConn.CommandTimeout = CON_ORIGIN_TIMEOUT
    adoConn.Execute dbSQL, xCnt

    If xCnt = 0 Then
        xRow = cGetArrayCount(agstrCsvData) - 1
        If xRow >= 0 Then
            If GetDateData(xEigyoYMD, xUriageNendo, xWeekCd, xHolidayKbn, xKigyoCD, pFile) Then
                dbSQL = "INSERT INTO Z_TEC取引別精算 ("
                dbSQL = dbSQL & "企業CD,"
                dbSQL = dbSQL & "営業日付,"
                dbSQL = dbSQL & "売上年度,"
                dbSQL = dbSQL & "休日区分,"
                dbSQL = dbSQL & "曜日区分,"
                dbSQL = dbSQL & "週CD,"
                dbSQL = dbSQL & "天候,"
                dbSQL = dbSQL & "店NO,"
                dbSQL = dbSQL & "REGNO,"
                dbSQL = dbSQL & "日付,"
                dbSQL = dbSQL & "時刻,"
                dbSQL = dbSQL & "日計ZCT,"
                dbSQL = dbSQL & "奉仕料1客数,奉仕料1金額,"
                dbSQL = dbSQL & "奉仕料2客数,奉仕料2金額,"
                dbSQL = dbSQL & "売上2金額,"
                dbSQL = dbSQL & "割引1回数,割引1金額,"
                dbSQL = dbSQL & "割引2回数,割引2金額,"
                dbSQL = dbSQL & "割引3回数,割引3金額,"
                dbSQL = dbSQL & "割引4回数,割引4金額,"
                dbSQL = dbSQL & "割引5回数,割引5金額,"
                dbSQL = dbSQL & "割引6回数,割引6金額,"
                dbSQL = dbSQL & "割引7回数,割引7金額,"
                dbSQL = dbSQL & "割引8回数,割引8金額,"
                dbSQL = dbSQL & "割引9回数,割引9金額,"
                dbSQL = dbSQL & "割引10回数,割引10金額,"
                dbSQL = dbSQL & "割引11回数,割引11金額,"
                dbSQL = dbSQL & "割引12回数,割引12金額,"
                dbSQL = dbSQL & "割引13回数,割引13金額,"
                dbSQL = dbSQL & "割引14回数,割引14金額,"
                dbSQL = dbSQL & "割引15回数,割引15金額,"
                dbSQL = dbSQL & "端数値引回数,端数値引金額,"
                dbSQL = dbSQL & "純売上総客数,純売上金額,"
                dbSQL = dbSQL & "総売上総組数,"
                dbSQL = dbSQL & "計1回数,計1金額,"
                dbSQL = dbSQL & "計2回数,計2金額,"
                dbSQL = dbSQL & "計3回数,計3金額,"
                dbSQL = dbSQL & "計4回数,計4金額,"
                dbSQL = dbSQL & "計5回数,計5金額,"
                dbSQL = dbSQL & "計6回数,計6金額,"
                dbSQL = dbSQL & "計7回数,計7金額,"
                dbSQL = dbSQL & "計8回数,計8金額,"
                dbSQL = dbSQL & "計9回数,計9金額,"
                dbSQL = dbSQL & "計10回数,計10金額,"
                dbSQL = dbSQL & "計11回数,計11金額,"
                dbSQL = dbSQL & "計12回数,計12金額,"
                dbSQL = dbSQL & "計13回数,計13金額,"
                dbSQL = dbSQL & "計14回数,計14金額,"
                dbSQL = dbSQL & "計15回数,計15金額,"
                dbSQL = dbSQL & "計16回数,計16金額,"
                dbSQL = dbSQL & "計17回数,計17金額,"
                dbSQL = dbSQL & "計18回数,計18金額,"
                dbSQL = dbSQL & "計19回数,計19金額,"
                dbSQL = dbSQL & "計20回数,計20金額,"
                dbSQL = dbSQL & "MEDIA釣回数,MEDIA釣金額,"
                dbSQL = dbSQL & "入金1回数,入金1金額,"
                dbSQL = dbSQL & "支払1回数,支払1金額,"
                dbSQL = dbSQL & "釣銭準備金回数,釣銭準備金金額,"
                dbSQL = dbSQL & "回収回数,回収金額,"
                dbSQL = dbSQL & "現金在高金額,手持在高金額,"
                dbSQL = dbSQL & "過不足金額,"
                dbSQL = dbSQL & "課税1対象額金額,課税2対象額金額,"
                dbSQL = dbSQL & "課税2税額金額,税合計金額,"
                dbSQL = dbSQL & "非課税対象額金額,"
                dbSQL = dbSQL & "取消回数,取消金額,"
                dbSQL = dbSQL & "一括取消回数,一括取消金額,"
                dbSQL = dbSQL & "VOID回数,VOID金額,"
                dbSQL = dbSQL & "万券枚数枚数,銀行入金額金額,"
                dbSQL = dbSQL & "税抜割引券支払合計回数,税抜割引券支払合計金額"
                dbSQL = dbSQL & ",金券合計回数"
                dbSQL = dbSQL & ",金券合計金額"
                dbSQL = dbSQL & ",軽減税率用_課税1対象額金額"
                dbSQL = dbSQL & ",軽減税率用_課税1税額金額"
                dbSQL = dbSQL & ",軽減税率用_課税2対象額金額"
                dbSQL = dbSQL & ",軽減税率用_課税2税額金額"
                dbSQL = dbSQL & ",軽減税率用_課税3対象額金額"
                dbSQL = dbSQL & ",軽減税率用_課税3税額金額"
                dbSQL = dbSQL & ",軽減税率用_課税4対象額金額"
                dbSQL = dbSQL & ",軽減税率用_課税4税額金額"
                dbSQL = dbSQL & ",軽減税率用_課税5対象額金額"
                dbSQL = dbSQL & ",軽減税率用_課税5税額金額"
                dbSQL = dbSQL & " ) "
                dbSQL = dbSQL & "VALUES "
                dbSQL = dbSQL & "(" & xKigyoCD & ","                '' 企業CD
                dbSQL = dbSQL & "'" & xEigyoYMD & "',"              '' 営業日付
                dbSQL = dbSQL & "" & xUriageNendo & ","             '' 売上年度
                dbSQL = dbSQL & "" & xHolidayKbn & ","              '' 休日区分
                dbSQL = dbSQL & "" & Weekday(xEigyoYMD) & ","       '' 曜日区分
                dbSQL = dbSQL & "" & xWeekCd & ","                  '' 週CD
                dbSQL = dbSQL & "" & pTenko & ","                   '' 天候
                dbSQL = dbSQL & "" & xTenpoCd & ","                 '' 店NO
                dbSQL = dbSQL & "" & xPOSNo & ","                   '' REGNO
                dbSQL = dbSQL & "'" & Format(xKoushinYMD, "yyyymmdd") & "',"    '' 日付
                dbSQL = dbSQL & "'" & Format(xKoushinYMD, "hh:mm") & "',"       '' 時刻
                dbSQL = dbSQL & "" & xZct & ","                     '' 日計ZCT
                dbSQL = dbSQL & "" & agstrCsvData(13, 42) & ","     '' 奉仕料1(客数)
                dbSQL = dbSQL & "" & agstrCsvData(3, 42) & ","      '' 奉仕料1(金額)
                dbSQL = dbSQL & "" & agstrCsvData(13, 43) & ","     '' 奉仕料2(客数)
                dbSQL = dbSQL & "" & agstrCsvData(3, 43) & ","      '' 奉仕料2(金額)
                dbSQL = dbSQL & "" & agstrCsvData(3, 45) & ","      '' 売上2金額
                dbSQL = dbSQL & "" & agstrCsvData(7, 50) & ","      '' 割引1回数
                dbSQL = dbSQL & "" & agstrCsvData(3, 50) & ","      '' 割引1金額
                dbSQL = dbSQL & "" & agstrCsvData(7, 51) & ","      '' 割引2回数
                dbSQL = dbSQL & "" & agstrCsvData(3, 51) & ","      '' 割引2金額
                dbSQL = dbSQL & "" & agstrCsvData(7, 52) & ","      '' 割引3回数
                dbSQL = dbSQL & "" & agstrCsvData(3, 52) & ","      '' 割引3金額
                dbSQL = dbSQL & "" & agstrCsvData(7, 53) & ","      '' 割引4回数
                dbSQL = dbSQL & "" & agstrCsvData(3, 53) & ","      '' 割引4金額
                dbSQL = dbSQL & "" & agstrCsvData(7, 54) & ","      '' 割引5回数
                dbSQL = dbSQL & "" & agstrCsvData(3, 54) & ","      '' 割引5金額
                dbSQL = dbSQL & "" & agstrCsvData(7, 55) & ","      '' 割引6回数
                dbSQL = dbSQL & "" & agstrCsvData(3, 55) & ","      '' 割引6金額
                dbSQL = dbSQL & "" & agstrCsvData(7, 56) & ","      '' 割引7回数
                dbSQL = dbSQL & "" & agstrCsvData(3, 56) & ","      '' 割引7金額
                dbSQL = dbSQL & "" & agstrCsvData(7, 57) & ","      '' 割引8回数
                dbSQL = dbSQL & "" & agstrCsvData(3, 57) & ","      '' 割引8金額
                dbSQL = dbSQL & "" & agstrCsvData(7, 58) & ","      '' 割引9回数
                dbSQL = dbSQL & "" & agstrCsvData(3, 58) & ","      '' 割引9金額
                dbSQL = dbSQL & "" & agstrCsvData(7, 59) & ","      '' 割引10回数
                dbSQL = dbSQL & "" & agstrCsvData(3, 59) & ","      '' 割引10金額
                dbSQL = dbSQL & "" & agstrCsvData(7, 60) & ","      '' 割引11回数
                dbSQL = dbSQL & "" & agstrCsvData(3, 60) & ","      '' 割引11金額
                dbSQL = dbSQL & "" & agstrCsvData(7, 61) & ","      '' 割引12回数
                dbSQL = dbSQL & "" & agstrCsvData(3, 61) & ","      '' 割引12金額
                dbSQL = dbSQL & "" & agstrCsvData(7, 62) & ","      '' 割引13回数
                dbSQL = dbSQL & "" & agstrCsvData(3, 62) & ","      '' 割引13金額
                dbSQL = dbSQL & "" & agstrCsvData(7, 63) & ","      '' 割引14回数
                dbSQL = dbSQL & "" & agstrCsvData(3, 63) & ","      '' 割引14金額
                dbSQL = dbSQL & "" & agstrCsvData(7, 64) & ","      '' 割引15回数
                dbSQL = dbSQL & "" & agstrCsvData(3, 64) & ","      '' 割引15金額
                dbSQL = dbSQL & "" & agstrCsvData(7, 67) & ","      '' 端数値引回数
                dbSQL = dbSQL & "" & agstrCsvData(3, 67) & ","      '' 端数値引金額
                dbSQL = dbSQL & "" & agstrCsvData(13, 8) & ","      '' 純売上総客数
                dbSQL = dbSQL & "" & agstrCsvData(3, 47) & ","      '' 純売上金額
                dbSQL = dbSQL & "" & agstrCsvData(11, 8) & ","      '' 純売上総客数
                dbSQL = dbSQL & "" & agstrCsvData(7, 113) & ","     '' 計1回数
                dbSQL = dbSQL & "" & agstrCsvData(3, 113) & ","     '' 計1金額
                dbSQL = dbSQL & "" & agstrCsvData(7, 114) & ","     '' 計2回数
                dbSQL = dbSQL & "" & agstrCsvData(3, 114) & ","     '' 計2金額
                dbSQL = dbSQL & "" & agstrCsvData(7, 115) & ","     '' 計3回数
                dbSQL = dbSQL & "" & agstrCsvData(3, 115) & ","     '' 計3金額
                dbSQL = dbSQL & "" & agstrCsvData(7, 116) & ","     '' 計4回数
                dbSQL = dbSQL & "" & agstrCsvData(3, 116) & ","     '' 計4金額
                dbSQL = dbSQL & "" & agstrCsvData(7, 117) & ","     '' 計5回数
                dbSQL = dbSQL & "" & agstrCsvData(3, 117) & ","     '' 計5金額
                dbSQL = dbSQL & "" & agstrCsvData(7, 118) & ","     '' 計6回数
                dbSQL = dbSQL & "" & agstrCsvData(3, 118) & ","     '' 計6金額
                dbSQL = dbSQL & "" & agstrCsvData(7, 119) & ","     '' 計7回数
                dbSQL = dbSQL & "" & agstrCsvData(3, 119) & ","     '' 計7金額
                dbSQL = dbSQL & "" & agstrCsvData(7, 120) & ","     '' 計8回数
                dbSQL = dbSQL & "" & agstrCsvData(3, 120) & ","     '' 計8金額
                dbSQL = dbSQL & "" & agstrCsvData(7, 121) & ","     '' 計9回数
                dbSQL = dbSQL & "" & agstrCsvData(3, 121) & ","     '' 計9金額
                dbSQL = dbSQL & "" & agstrCsvData(7, 122) & ","     '' 計10回数
                dbSQL = dbSQL & "" & agstrCsvData(3, 122) & ","     '' 計10金額
                dbSQL = dbSQL & "" & agstrCsvData(7, 123) & ","     '' 計11回数
                dbSQL = dbSQL & "" & agstrCsvData(3, 123) & ","     '' 計11金額
                dbSQL = dbSQL & "" & agstrCsvData(7, 124) & ","     '' 計12回数
                dbSQL = dbSQL & "" & agstrCsvData(3, 124) & ","     '' 計12金額
                dbSQL = dbSQL & "" & agstrCsvData(7, 125) & ","     '' 計13回数
                dbSQL = dbSQL & "" & agstrCsvData(3, 125) & ","     '' 計13金額
                dbSQL = dbSQL & "" & agstrCsvData(7, 126) & ","     '' 計14回数
                dbSQL = dbSQL & "" & agstrCsvData(3, 126) & ","     '' 計14金額
                dbSQL = dbSQL & "" & agstrCsvData(7, 127) & ","     '' 計15回数
                dbSQL = dbSQL & "" & agstrCsvData(3, 127) & ","     '' 計15金額
                dbSQL = dbSQL & "" & agstrCsvData(7, 128) & ","     '' 計16回数
                dbSQL = dbSQL & "" & agstrCsvData(3, 128) & ","     '' 計16金額
                dbSQL = dbSQL & "" & agstrCsvData(7, 129) & ","     '' 計17回数
                dbSQL = dbSQL & "" & agstrCsvData(3, 129) & ","     '' 計17金額
                dbSQL = dbSQL & "" & agstrCsvData(7, 130) & ","     '' 計18回数
                dbSQL = dbSQL & "" & agstrCsvData(3, 130) & ","     '' 計18金額
                dbSQL = dbSQL & "" & agstrCsvData(7, 131) & ","     '' 計19回数
                dbSQL = dbSQL & "" & agstrCsvData(3, 131) & ","     '' 計19金額
                dbSQL = dbSQL & "" & agstrCsvData(7, 132) & ","     '' 計20回数
                dbSQL = dbSQL & "" & agstrCsvData(3, 132) & ","     '' 計20金額
                dbSQL = dbSQL & "" & agstrCsvData(7, 100) & ","     '' MEDIA釣回数
                dbSQL = dbSQL & "" & agstrCsvData(3, 100) & ","     '' MEDIA釣金額
                dbSQL = dbSQL & "" & agstrCsvData(7, 85) & ","      '' 入金1回数
                dbSQL = dbSQL & "" & agstrCsvData(3, 85) & ","      '' 入金1金額
                dbSQL = dbSQL & "" & agstrCsvData(7, 135) & ","     '' 支払1回数
                dbSQL = dbSQL & "" & agstrCsvData(3, 135) & ","     '' 支払1金額
                dbSQL = dbSQL & "" & agstrCsvData(7, 148) & ","     '' 釣銭準備金回数
                dbSQL = dbSQL & "" & agstrCsvData(3, 148) & ","     '' 釣銭準備金金額
                dbSQL = dbSQL & "" & agstrCsvData(7, 149) & ","     '' 回収回数
                dbSQL = dbSQL & "" & agstrCsvData(3, 149) & ","     '' 回収金額
                dbSQL = dbSQL & "" & agstrCsvData(3, 150) & ","     '' 現金在高金額
                dbSQL = dbSQL & "" & agstrCsvData(3, 151) & ","     '' 手持在高金額
                dbSQL = dbSQL & "" & agstrCsvData(3, 152) & ","     '' 過不足金額
                dbSQL = dbSQL & "" & agstrCsvData(3, 82) & ","      '' 課税1対象額金額
                dbSQL = dbSQL & "" & agstrCsvData(3, 83) & ","      '' 課税2対象額金額
                dbSQL = dbSQL & "" & agstrCsvData(3, 81) & ","      '' 課税2税額金額
                dbSQL = dbSQL & "" & agstrCsvData(3, 79) & ","      '' 税合計金額
                dbSQL = dbSQL & "" & agstrCsvData(3, 84) & ","      '' 非課税対象金額
                dbSQL = dbSQL & "" & agstrCsvData(7, 157) & ","     '' 取消回数
                dbSQL = dbSQL & "" & agstrCsvData(3, 157) & ","     '' 取消金額
                dbSQL = dbSQL & "" & agstrCsvData(7, 159) & ","     '' 一括取消回数
                dbSQL = dbSQL & "" & agstrCsvData(3, 159) & ","     '' 一括取消金額
                dbSQL = dbSQL & "" & agstrCsvData(7, 159) & ","     '' VOID回数
                dbSQL = dbSQL & "" & agstrCsvData(3, 159) & ","     '' VOID金額
                dbSQL = dbSQL & "" & agstrCsvData(9, 154) & ","     '' 万券枚数枚数
                dbSQL = dbSQL & "" & agstrCsvData(3, 153) & ","     '' 銀行入金額金額
                dbSQL = dbSQL & "" & agstrCsvData(7, 190) & ","     '' 税抜割引券支払合計回数
                dbSQL = dbSQL & "" & agstrCsvData(3, 190) & ""      '' 税抜割引券支払合計金額
                dbSQL = dbSQL & ",0"                                '' 金券合計回数
                dbSQL = dbSQL & ",0"                                '' 金券合計金額
                '' 軽減税率用_課税x対象額金額
                '' 軽減税率用_課税x税額金額
                For xIdx_ReducedTaxRateKingaku = 301 To 310
                    If UBound(agstrCsvData, 2) < xIdx_ReducedTaxRateKingaku Then
                        dbSQL = dbSQL & ",0"
                    Else
                        dbSQL = dbSQL & "," & IIf(Replace(agstrCsvData(3, xIdx_ReducedTaxRateKingaku), " ", "") = "", "0", agstrCsvData(3, xIdx_ReducedTaxRateKingaku)) & ""
                    End If
                Next
                dbSQL = dbSQL & ")"
                adoConn.CommandTimeout = CON_ORIGIN_TIMEOUT
                adoConn.Execute dbSQL

                ' 保留データ判定配列にデータを格納
                If afCreateHoryuArray() = False Then Exit Function
            End If
        End If
    Else
        'ﾛｸﾞ出力 (重複ﾃﾞｰﾀ有り)
        Call csPutLog("afInsWKUriage", "重複ﾃﾞｰﾀ有り　企業【" & xKigyoCD & "】店舗【" & xTenpoCd & "】売上日【" & xEigyoYMD & "】精算回数【" & xZct & "】", agPosExeID)
    End If

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afInsWKUriage", "配列→Z_TEC取引別精算INOUT　企業【" & xKigyoCD & "】店舗【" & xTenpoCd & "】売上日【" & xEigyoYMD & "】POSタイプ【" & xPosNm & "】", agPosExeID, CInt(agLogFlg))

    'Z_TEC取引別精算INOUTを開く
    dbSQL = "SELECT * FROM Z_TEC取引別精算INOUT "
    dbSQL = dbSQL & "WHERE 企業CD = " & xKigyoCD
    dbSQL = dbSQL & " AND 営業日付 = '" & xEigyoYMD & "'"
    dbSQL = dbSQL & " AND 店NO = " & xTenpoCd
    dbSQL = dbSQL & " AND REGNO = " & xPOSNo
    dbSQL = dbSQL & " AND 日付 = '" & Format(xKoushinYMD, "yyyymmdd") & "'"
    dbSQL = dbSQL & " AND 時刻 = '" & Format(xKoushinYMD, "hh:mm") & "'"
    dbSQL = dbSQL & " AND 日計ZCT = " & xZct
    adoConn.CommandTimeout = CON_ORIGIN_TIMEOUT
    adoConn.Execute dbSQL, xCnt

    If xCnt = 0 Then
        xRow = cGetArrayCount(agstrCsvData) - 1
        If xRow >= 0 Then
            dbSQL = "INSERT INTO Z_TEC取引別精算INOUT ("
            dbSQL = dbSQL & "企業CD,"
            dbSQL = dbSQL & "営業日付,"
            dbSQL = dbSQL & "天候,"
            dbSQL = dbSQL & "店NO,"
            dbSQL = dbSQL & "REGNO,"
            dbSQL = dbSQL & "日付,"
            dbSQL = dbSQL & "時刻,"
            dbSQL = dbSQL & "日計ZCT,"
            dbSQL = dbSQL & "店内飲食合計内税抜,"
            dbSQL = dbSQL & "店内飲食合計内税込,"
            dbSQL = dbSQL & "店内飲食外税対象,"
            dbSQL = dbSQL & "店内飲食内税対象内税抜,"
            dbSQL = dbSQL & "店内飲食内税対象内税込,"
            dbSQL = dbSQL & "店内飲食非課税対象,"
            dbSQL = dbSQL & "ﾃｲｸｱｳﾄ合計内税抜,"
            dbSQL = dbSQL & "ﾃｲｸｱｳﾄ合計内税込,"
            dbSQL = dbSQL & "ﾃｲｸｱｳﾄ外税対象,"
            dbSQL = dbSQL & "ﾃｲｸｱｳﾄ内税対象内税抜,"
            dbSQL = dbSQL & "ﾃｲｸｱｳﾄ内税対象内税込,"
            dbSQL = dbSQL & "ﾃｲｸｱｳﾄ非課税対象,"
            dbSQL = dbSQL & "店頭売上合計内税抜,"
            dbSQL = dbSQL & "店頭売上合計内税込,"
            dbSQL = dbSQL & "店頭売上外税対象,"
            dbSQL = dbSQL & "店頭売上内税対象内税抜,"
            dbSQL = dbSQL & "店頭売上内税対象内税込,"
            dbSQL = dbSQL & "店頭売上非課税対象,"
            dbSQL = dbSQL & "店内飲食客数,"
            dbSQL = dbSQL & "ﾃｲｸｱｳﾄ客数,"
            dbSQL = dbSQL & "店内飲食のみ取引客数,"
            dbSQL = dbSQL & "ﾃｲｸｱｳﾄのみ取引客数 , "
            dbSQL = dbSQL & "会計前一括取消件数,"
            dbSQL = dbSQL & "会計前一括取消金額, "
            dbSQL = dbSQL & "ﾊﾝﾃﾞｨﾒﾆｭｰ取消件数,"
            dbSQL = dbSQL & "ﾊﾝﾃﾞｨﾒﾆｭｰ取消金額) "
            dbSQL = dbSQL & "VALUES "
            dbSQL = dbSQL & "(" & xKigyoCD & ","                '' 企業CD
            dbSQL = dbSQL & "'" & xEigyoYMD & "',"              '' 営業日付
            dbSQL = dbSQL & "" & pTenko & ","                   '' 天候
            dbSQL = dbSQL & "" & xTenpoCd & ","                 '' 店NO
            dbSQL = dbSQL & "" & xPOSNo & ","                   '' REGNO
            dbSQL = dbSQL & "'" & Format(xKoushinYMD, "yyyymmdd") & "',"    '' 日付
            dbSQL = dbSQL & "'" & Format(xKoushinYMD, "hh:mm") & "',"       '' 時刻
            dbSQL = dbSQL & "" & xZct & ","                     '' 日計ZCT
            If agintInOutLoadFlg = 1 Then
                dbSQL = dbSQL & "" & agstrCsvData(3, 18) & ","     '' 店内飲食合計内税抜
                dbSQL = dbSQL & "" & agstrCsvData(3, 19) & ","     '' 店内飲食合計内税込
                dbSQL = dbSQL & "" & agstrCsvData(3, 20) & ","     '' 店内飲食外税対象
                dbSQL = dbSQL & "" & agstrCsvData(3, 21) & ","     '' 店内飲食内税対象内税抜
                dbSQL = dbSQL & "" & agstrCsvData(3, 22) & ","     '' 店内飲食内税対象内税込
                dbSQL = dbSQL & "" & agstrCsvData(3, 23) & ","     '' 店内飲食非課税対象
                dbSQL = dbSQL & "" & agstrCsvData(3, 24) & ","     '' ﾃｲｸｱｳﾄ合計内税抜
                dbSQL = dbSQL & "" & agstrCsvData(3, 25) & ","     '' ﾃｲｸｱｳﾄ合計内税込
                dbSQL = dbSQL & "" & agstrCsvData(3, 26) & ","     '' ﾃｲｸｱｳﾄ外税対象
                dbSQL = dbSQL & "" & agstrCsvData(3, 27) & ","     '' ﾃｲｸｱｳﾄ内税対象内税抜
                dbSQL = dbSQL & "" & agstrCsvData(3, 28) & ","     '' ﾃｲｸｱｳﾄ内税対象内税込
                dbSQL = dbSQL & "" & agstrCsvData(3, 29) & ","     '' ﾃｲｸｱｳﾄ非課税対象
                dbSQL = dbSQL & "" & agstrCsvData(3, 36) & ","     '' 店頭売上合計内税抜
                dbSQL = dbSQL & "" & agstrCsvData(3, 37) & ","     '' 店頭売上合計内税込
                dbSQL = dbSQL & "" & agstrCsvData(3, 38) & ","     '' 店頭売上外税対象
                dbSQL = dbSQL & "" & agstrCsvData(3, 39) & ","     '' 店頭売上内税対象内税抜
                dbSQL = dbSQL & "" & agstrCsvData(3, 40) & ","     '' 店頭売上内税対象内税込
                dbSQL = dbSQL & "" & agstrCsvData(3, 41) & ","     '' 店頭売上非課税対象
                dbSQL = dbSQL & "" & agstrCsvData(13, 182) & ","   '' 店内飲食客数
                dbSQL = dbSQL & "" & agstrCsvData(13, 183) & ","   '' ﾃｲｸｱｳﾄ客数
                dbSQL = dbSQL & "" & agstrCsvData(13, 184) & ","   '' 店内飲食のみ取引客数
                dbSQL = dbSQL & "" & agstrCsvData(13, 185) & ","   '' ﾃｲｸｱｳﾄのみ取引客数
            Else
                dbSQL = dbSQL & "" & 0 & ","                       '' 店内飲食合計内税抜
                dbSQL = dbSQL & "" & 0 & ","                       '' 店内飲食合計内税込
                dbSQL = dbSQL & "" & 0 & ","                       '' 店内飲食外税対象
                dbSQL = dbSQL & "" & 0 & ","                       '' 店内飲食内税対象内税抜
                dbSQL = dbSQL & "" & 0 & ","                       '' 店内飲食内税対象内税込
                dbSQL = dbSQL & "" & 0 & ","                       '' 店内飲食非課税対象
                dbSQL = dbSQL & "" & 0 & ","                       '' ﾃｲｸｱｳﾄ合計内税抜
                dbSQL = dbSQL & "" & 0 & ","                       '' ﾃｲｸｱｳﾄ合計内税込
                dbSQL = dbSQL & "" & 0 & ","                       '' ﾃｲｸｱｳﾄ外税対象
                dbSQL = dbSQL & "" & 0 & ","                       '' ﾃｲｸｱｳﾄ内税対象内税抜
                dbSQL = dbSQL & "" & 0 & ","                       '' ﾃｲｸｱｳﾄ内税対象内税込
                dbSQL = dbSQL & "" & 0 & ","                       '' ﾃｲｸｱｳﾄ非課税対象
                dbSQL = dbSQL & "" & 0 & ","                       '' 店頭売上合計内税抜
                dbSQL = dbSQL & "" & 0 & ","                       '' 店頭売上合計内税込
                dbSQL = dbSQL & "" & 0 & ","                       '' 店頭売上外税対象
                dbSQL = dbSQL & "" & 0 & ","                       '' 店頭売上内税対象内税抜
                dbSQL = dbSQL & "" & 0 & ","                       '' 店頭売上内税対象内税込
                dbSQL = dbSQL & "" & 0 & ","                       '' 店頭売上非課税対象
                dbSQL = dbSQL & "" & 0 & ","                       '' 店内飲食客数
                dbSQL = dbSQL & "" & 0 & ","                       '' ﾃｲｸｱｳﾄ客数
                dbSQL = dbSQL & "" & 0 & ","                       '' 店内飲食のみ取引客数
                dbSQL = dbSQL & "" & 0 & ","                       '' ﾃｲｸｱｳﾄのみ取引客数
            End If
            dbSQL = dbSQL & "" & agstrCsvData(7, 160) & "," '' 会計前一括取消件数(取引中止(180)に関しては後のZ系-->WA系へのINSERT処理時に合算)
            dbSQL = dbSQL & "" & agstrCsvData(3, 160) & "," '' 会計前一括取消金額(取引中止(180)に関しては後のZ系-->WA系へのINSERT処理時に合算)
            dbSQL = dbSQL & "" & agstrCsvData(7, 156) & ","   '' ﾊﾝﾃﾞｨﾒﾆｭｰ取消件数
            dbSQL = dbSQL & "" & agstrCsvData(3, 156) & ")"   '' ﾊﾝﾃﾞｨﾒﾆｭｰ取消金額
            adoConn.CommandTimeout = CON_ORIGIN_TIMEOUT
            adoConn.Execute dbSQL
        End If
    Else
        'ﾛｸﾞ出力 (重複ﾃﾞｰﾀ有り)
        Call csPutLog("afInsWKUriage", "重複ﾃﾞｰﾀ有り　企業【" & xKigyoCD & "】店舗【" & xTenpoCd & "】売上日【" & xEigyoYMD & "】精算回数【" & xZct & "】", agPosExeID)
    End If
    
    afInsWKUriage = True
    Exit Function

'☆☆☆　異常処理  ☆☆☆
Error_Proc:
    agErrFlg = 1
    xErrStr = Err.Description
    Call csErrorSet(xErrStr, agSysError(), "afInsWKUriage")
    'エラーログ出力と取込非対象配列へ格納
    Call csPutLog("afInsWKUriage", xErrStr & "【" & xKigyoCD & "】", agPosExeID)
    
    Call afinsErrCd(4, xKigyoCD, xTenpoCd, xEigyoYMD, aplngGyo)
End Function

Private Function afInsWKMenu() As Boolean
'************************************************************************
'*  関数名　　: afInsWKMenu()
'*  機能概要　: 配列 → DB(ﾒﾆｭｰ売上)
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2006/05/12 Rev 6.5.12 新規作成 by 安倍
'*          　: 2013/03/21 Rev 13.3.21 店内飲食/持ち帰りデータの取込み処理追加（虎Corp.対応） by 福岡
'*          　: Rev 13.9.2 虎コーポレーション要望対応　by 土井
'*            : 2016/09/29 Rev 16.9.29  No.16_012 POS取込エラー時対応改善 商品ｺｰﾄﾞのClngを外す by 江崎
'*            : Rev 18.8.21  No.18_034 売上データダウンロード項目追加の件②(s-853) by 松尾
'*            : Rev 19.8.2   No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 吉村み
'*            : Rev 19.10.30 No.19_038 売上の出金データ｛テックPOS（ST-98F）｝の税区分種別に自動的に「０」をセットしたい。(s-1010) by 吉村み
'************************************************************************
Dim xRs As New Recordset
Dim xCnt As Integer
Dim i As Integer
Dim j As Integer
Dim xTempStr As String
Dim xTempInt As Integer
Dim xTempTbl() As String
Dim xMenuFlg As Integer
Dim xErrStr As String       'エラー文言
Dim xTime As String
Dim xMenuCnt() As String
Dim xMenuArray() As String
Dim xMenuIndex As Integer
Dim xCurBaika As Currency
Dim xintMenuExistFlg As Integer
Dim xlngMenuCd As Long
Dim xMControl() As String

    afInsWKMenu = False

    '更新可能企業かﾁｪｯｸ
    If Not (afchkErrCd(1, xKigyoCD, xTenpoCd, xEigyoYMD)) Then
        Exit Function
    End If

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afInsWKMenu", "配列→Z_TECﾒﾆｭｰ別精算　企業【" & xKigyoCD & "】店舗【" & xTenpoCd & "】売上日【" & xEigyoYMD & "】", agPosExeID, CInt(agLogFlg))

    On Error GoTo Error_Proc
    xCnt = 0 '初期化

    If apintUriageTaxCalc = P_CON_URIAGE_TORIKOMI_URIAGE_TAX_CALC_EXCLUDE_TAX Then
        '[M_売上ﾃﾞｰﾀ取込管理].[TEC売上税抜計算]が税抜計算の場合
        
        'M_ｺﾝﾄﾛｰﾙの取得
        dbSQL = ""
        dbSQL = dbSQL & " SELECT"
        dbSQL = dbSQL & "   CASE WHEN 新消費税開始日 > '" & xEigyoYMD & "' THEN 旧消費税率 ELSE 新消費税率 END AS 標準税率"
        dbSQL = dbSQL & "   , CASE WHEN 新消費税開始日 > '" & xEigyoYMD & "' THEN 旧軽減税率 ELSE 新軽減税率 END AS 軽減税率"
        dbSQL = dbSQL & " FROM M_ｺﾝﾄﾛｰﾙ WITH(NOLOCK)"
        Select Case cDaoSel2Mem(dbSQL, xMControl())
         Case SQL_SUCCESS
         Case Else
             GoTo Error_Proc
        End Select
        
        'M_店舗ﾒﾆｭｰの取得
        dbSQL = ""
        dbSQL = dbSQL & "SELECT COUNT(企業CD) "
        dbSQL = dbSQL & "  FROM M_店舗ﾒﾆｭｰ WITH(NOLOCK)"
        dbSQL = dbSQL & " WHERE M_店舗ﾒﾆｭｰ.企業CD = " & xKigyoCD
        dbSQL = dbSQL & "   AND M_店舗ﾒﾆｭｰ.店舗CD = " & xTenpoCd
        dbSQL = dbSQL & "   AND M_店舗ﾒﾆｭｰ.予約日 <= '" & xEigyoYMD & "'"
        dbSQL = dbSQL & "   AND M_店舗ﾒﾆｭｰ.終了日 >= '" & xEigyoYMD & "'"
        Select Case cDaoSel2Mem(dbSQL, xMenuCnt())
         Case SQL_SUCCESS
         Case SQL_DATA_NONE
         Case SQL_NG
             GoTo Error_Proc
        End Select
         
        dbSQL = ""
        dbSQL = dbSQL & "SELECT "
        dbSQL = dbSQL & "   MENU.ﾒﾆｭｰCD, "
        dbSQL = dbSQL & "   CASE WHEN MENU.消費税区分 IS NULL THEN 0 ELSE MENU.消費税区分 END AS 消費税区分, "
        dbSQL = dbSQL & "   CASE WHEN MENU.消費税率区分 IS NULL THEN 1 ELSE MENU.消費税率区分 END AS 消費税率区分 "
        dbSQL = dbSQL & "FROM "
        dbSQL = dbSQL & "   (SELECT DISTINCT"
        dbSQL = dbSQL & "       M_店舗.企業CD, "
        dbSQL = dbSQL & "       M_店舗.業態CD, "
        dbSQL = dbSQL & "       M_店舗.店舗CD, "
        dbSQL = dbSQL & "       M_MENU.ﾒﾆｭｰCD, "
        dbSQL = dbSQL & "       CASE WHEN 予約日 > '" & xEigyoYMD & "' OR 終了日 < '" & xEigyoYMD & "' THEN 0 WHEN 新予約日 > '" & xEigyoYMD & "' THEN M_MENU.ﾒﾆｭｰ部門CD ELSE M_MENU.新ﾒﾆｭｰ部門CD END AS BUMON_CD, "
        dbSQL = dbSQL & "       CASE WHEN 予約日 > '" & xEigyoYMD & "' OR 終了日 < '" & xEigyoYMD & "' THEN 0 WHEN 新予約日 > '" & xEigyoYMD & "' THEN M_MENU.消費税区分 ELSE M_MENU.新消費税区分 END AS 消費税区分, "
        dbSQL = dbSQL & "       CASE WHEN 予約日 > '" & xEigyoYMD & "' OR 終了日 < '" & xEigyoYMD & "' THEN 1 WHEN 新予約日 > '" & xEigyoYMD & "' THEN M_MENU.消費税率区分 ELSE M_MENU.新消費税率区分 END AS 消費税率区分 "
        dbSQL = dbSQL & "   FROM M_店舗 WITH(NOLOCK) "
        If xMenuCnt(0, 0) = 0 Then
            '==M_ﾒﾆｭｰからの取得==
            dbSQL = dbSQL & "   LEFT JOIN M_ﾒﾆｭｰ AS M_MENU WITH(NOLOCK)"
            dbSQL = dbSQL & "     ON M_店舗.業態CD = M_MENU.業態CD "
        Else
            '==M_店舗ﾒﾆｭｰからの取得==
            dbSQL = dbSQL & "   LEFT JOIN M_店舗ﾒﾆｭｰ AS M_MENU WITH(NOLOCK)"
            dbSQL = dbSQL & "     ON M_店舗.店舗CD = M_MENU.店舗CD "
        End If
        dbSQL = dbSQL & "    AND M_店舗.企業CD = M_MENU.企業CD "
        dbSQL = dbSQL & "   WHERE M_店舗.企業CD = " & xKigyoCD
        dbSQL = dbSQL & "     AND M_店舗.店舗CD = " & xTenpoCd
        dbSQL = dbSQL & "     AND M_MENU.ﾒﾆｭｰCD <> '0'"
        dbSQL = dbSQL & "     ) AS MENU "
        If xMenuCnt(0, 0) = 0 Then
            '==M_ﾒﾆｭｰからの取得==
            dbSQL = dbSQL & "LEFT JOIN M_ﾒﾆｭｰ部門 AS M_MENU_BUMON WITH(NOLOCK)"
            dbSQL = dbSQL & "  ON MENU.業態CD   = M_MENU_BUMON.業態CD "
        Else
            '==M_店舗ﾒﾆｭｰからの取得==
            dbSQL = dbSQL & "LEFT JOIN M_店舗ﾒﾆｭｰ部門 AS M_MENU_BUMON WITH(NOLOCK)"
            dbSQL = dbSQL & "  ON MENU.店舗CD = M_MENU_BUMON.店舗CD "
        End If
        dbSQL = dbSQL & " AND MENU.企業CD   = M_MENU_BUMON.企業CD "
        dbSQL = dbSQL & " AND MENU.BUMON_CD = M_MENU_BUMON.ﾒﾆｭｰ部門CD "
        dbSQL = dbSQL & "LEFT JOIN M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ WITH(NOLOCK)"
        dbSQL = dbSQL & "  ON M_MENU_BUMON.企業CD = M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.企業CD "
        If xMenuCnt(0, 0) = 0 Then
            '==M_ﾒﾆｭｰからの取得==
            dbSQL = dbSQL & " AND M_MENU_BUMON.業態CD = M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.業態CD "
        Else
            '==M_店舗ﾒﾆｭｰからの取得==
            dbSQL = dbSQL & " AND MENU.業態CD = M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.業態CD "
        End If
        dbSQL = dbSQL & " AND M_MENU_BUMON.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD = M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD "
        Select Case cDaoSel2Mem(dbSQL, xMenuArray())
        Case SQL_SUCCESS
        Case SQL_DATA_NONE
            If xMenuCnt(0, 0) = 0 Then
                '==M_ﾒﾆｭｰからの取得==
                Call csPutLog("afInsWKMenu", "M_ﾒﾆｭｰﾃﾞｰﾀ無し　企業【" & xKigyoCD & "】店舗【" & xTenpoCd & "】", agPosExeID)
            Else
                '==M_店舗ﾒﾆｭｰからの取得==
                Call csPutLog("afInsWKMenu", "M_店舗ﾒﾆｭｰﾃﾞｰﾀ無し　企業【" & xKigyoCD & "】店舗【" & xTenpoCd & "】", agPosExeID)
            End If
            Exit Function
        Case SQL_NG
            GoTo Error_Proc
        End Select
    End If

    'Z_TECﾒﾆｭｰ別精算を開く
    dbSQL = "SELECT * FROM Z_TECﾒﾆｭｰ別精算"
    dbSQL = dbSQL & " WHERE 企業CD = " & xKigyoCD
    dbSQL = dbSQL & "   AND 店NO = " & xTenpoCd
    dbSQL = dbSQL & "   AND REGNO = " & xPOSNo
    dbSQL = dbSQL & "   AND 営業日付 = '" & xEigyoYMD & "'"
    dbSQL = dbSQL & "   AND 日計ZCT = " & xZct
    adoConn.CommandTimeout = CON_ORIGIN_TIMEOUT
    adoConn.Execute dbSQL, xCnt

    If xCnt = 0 Then
        For i = 2 To UBound(agstrCsvData, 2)
            For j = 23 To 92 Step 3
                ' 時刻を取得
                xTime = CStr(Format(agstrCsvData(j - 2, i), "0000"))
                Select Case Right(xTime, 2)
                    Case "01"
                        xTime = Left(xTime, 2) & "00"
                    Case "31"
                        xTime = Left(xTime, 2) & "30"
                        xTimeMinute = 30
                End Select
                xTime = Format(Left(xTime, 2) & ":" & Right(xTime, 2), "hh:mm")
''                xTime = CStr(agstrCsvData(j - 1, i))
''                xTime = Format(Left(xTime, 2) & ":" & Right(xTime, 2), "hh:mm")

                ' 数量が0でないか判定
                If CLng(agstrCsvData(j, i)) <> 0 Then
                    '売価を取得
                    xCurBaika = agstrCsvData(7, i)
                    
                    If apintUriageTaxCalc = P_CON_URIAGE_TORIKOMI_URIAGE_TAX_CALC_EXCLUDE_TAX Then
                        '[M_売上ﾃﾞｰﾀ取込管理].[TEC売上税抜計算]が税抜計算の場合、内税であれば売価から消費税額を除外して設定
                        
                        xintMenuExistFlg = 0 '初期化
                        
                        'ﾒﾆｭｰﾏｽﾀと一致するﾒﾆｭｰCDがあればその他の情報をｾｯﾄ
                        If IsNumeric(Trim(agstrCsvData(0, i))) Then
                            xlngMenuCd = Val(Trim(agstrCsvData(0, i)))
                        Else
                            xlngMenuCd = Trim(agstrCsvData(0, i))
                        End If
                        For xMenuIndex = 0 To UBound(xMenuArray, 2)
                            If CStr(xlngMenuCd) = CStr(xMenuArray(0, xMenuIndex)) Then
                                If CInt(xMenuArray(1, xMenuIndex)) = P_CON_MENU_MASTER_TAX_KUBUN_UCHIZEI Then
                                    '内税の場合、売価から消費税額を除外して設定
                                    If CInt(xMenuArray(2, xMenuIndex)) = P_CON_MENU_MASTER_TAX_RATE_KUBUN_STANDARD Then
                                        '標準税率
                                        xCurBaika = CLng(xCurBaika) * 100 / (100 + CLng(xMControl(0, 0)))
                                    Else
                                        '軽減税率
                                        xCurBaika = CLng(xCurBaika) * 100 / (100 + CLng(xMControl(1, 0)))
                                    End If
                                    Select Case apintUriageTaxCalcHasuKubun
                                        Case P_CON_URIAGE_TORIKOMI_URIAGE_TAX_CALC_HASU_KUBUN_FLOOR
                                            '切捨て
                                            xCurBaika = RoundDown(xCurBaika, 0)
                                        Case P_CON_URIAGE_TORIKOMI_URIAGE_TAX_CALC_HASU_KUBUN_ROUND
                                            '四捨五入
                                            xCurBaika = Round2(xCurBaika, 0)
                                        Case P_CON_URIAGE_TORIKOMI_URIAGE_TAX_CALC_HASU_KUBUN_CEILING
                                            '切上げ
                                            xCurBaika = RoundUp(xCurBaika, 0)
                                    End Select
                                End If
                                xintMenuExistFlg = 1
                                Exit For
                            End If
                        Next
                        'ﾒﾆｭｰﾏｽﾀが存在しない場合はﾛｸﾞを出力
                        If xintMenuExistFlg = 0 Then
                            Call csPutLog("afInsWKMenu", "ﾒﾆｭｰﾏｽﾀの登録がありません　企業【" & xKigyoCD & "】店舗【" & xTenpoCd & "】ﾒﾆｭｰCD【" & xlngMenuCd & "】", agPosExeID)
                        End If
                    End If
                    
                    ' 日別時間別のﾒﾆｭｰ単位での精算を登録
                    dbSQL = "insert into Z_TEC日別時間別ﾒﾆｭｰ精算( "
                    dbSQL = dbSQL & " 企業CD, 営業日付, 天候, 店NO, REGNO, 日付, 時刻, 日計ZCT "
                    dbSQL = dbSQL & ", ﾒﾆｭｰｸﾞﾙｰﾌﾟCD, ﾒﾆｭｰ部門CD, MENU_CD "
                    dbSQL = dbSQL & ", 商品区分, ｻﾌﾞﾒﾆｭｰCD "
                    dbSQL = dbSQL & ", ﾌﾘｰ1集計CD, ﾌﾘｰ2集計CD, ﾌﾘｰ3集計CD "
                    dbSQL = dbSQL & ", ﾌﾘｰ1集計名称, ﾌﾘｰ2集計名称, ﾌﾘｰ3集計名称 "
                    dbSQL = dbSQL & ", ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称, ﾒﾆｭｰ部門名称, ﾒﾆｭｰ名称 "
                    dbSQL = dbSQL & ", 売価, 原価 "
                    dbSQL = dbSQL & ", O数量, O売価金額, O原価金額 "
                    dbSQL = dbSQL & ", S数量, S売価金額, S原価金額 "
                    dbSQL = dbSQL & " ) values ( "
                    dbSQL = dbSQL & xKigyoCD                                        ' 企業CD
                    dbSQL = dbSQL & ", '" & xEigyoYMD & "' "                        ' 営業日付
                    dbSQL = dbSQL & ", " & pTenko                                   ' 天候
                    dbSQL = dbSQL & ", " & xTenpoCd                                 ' 店NO
                    dbSQL = dbSQL & ", " & xPOSNo                                   ' REGNO
                    dbSQL = dbSQL & ", '" & Format(xKoushinYMD, "yyyymmdd") & "' "  ' 日付(yyyymmdd)
                    dbSQL = dbSQL & ", '" & xTime & "' "                            ' 時刻(hh:mm)
                    dbSQL = dbSQL & ", " & xZct                                     ' 日計ZCT
                    dbSQL = dbSQL & ", " & CLng(agstrCsvData(17, i))                ' ﾒﾆｭｰｸﾞﾙｰﾌﾟCD
                    dbSQL = dbSQL & ", " & CLng(agstrCsvData(19, i))                ' ﾒﾆｭｰ部門CD
''                    dbSQL = dbSQL & ", 0 "                                          ' ﾒﾆｭｰｸﾞﾙｰﾌﾟCD
''                    dbSQL = dbSQL & ", 0 "                                          ' ﾒﾆｭｰ部門CD
                    dbSQL = dbSQL & ", " & agstrCsvData(0, i)                       ' ﾒﾆｭｰCD
                    dbSQL = dbSQL & ", " & CLng(agstrCsvData(3, i))                 ' 商品区分
                    dbSQL = dbSQL & ", " & CLng(agstrCsvData(5, i))                 ' ｻﾌﾞﾒﾆｭｰCD
                    dbSQL = dbSQL & ", " & CLng(agstrCsvData(8, i))                  ' ﾌﾘｰ1集計CD
                    dbSQL = dbSQL & ", " & CLng(agstrCsvData(10, i))                 ' ﾌﾘｰ2集計CD
                    dbSQL = dbSQL & ", " & CLng(agstrCsvData(12, i))                 ' ﾌﾘｰ3集計CD
                    dbSQL = dbSQL & ", '" & CStr(agstrCsvData(9, i)) & "' "          ' ﾌﾘｰ1集計名称
                    dbSQL = dbSQL & ", '" & CStr(agstrCsvData(11, i)) & "' "         ' ﾌﾘｰ2集計名称
                    dbSQL = dbSQL & ", '" & CStr(agstrCsvData(13, i)) & "' "         ' ﾌﾘｰ3集計名称
                    dbSQL = dbSQL & ", '" & Replace(Trim(CStr(agstrCsvData(18, i))), "'", "’") & "' " ' ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称
                    dbSQL = dbSQL & ", '" & Replace(Trim(CStr(agstrCsvData(20, i))), "'", "’") & "' "  ' ﾒﾆｭｰ部門名称
''                    dbSQL = dbSQL & ", '' "                                         ' ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称
''                    dbSQL = dbSQL & ", '' "                                         ' ﾒﾆｭｰ部門名称
                    dbSQL = dbSQL & ", '" & Replace(Trim(CStr(agstrCsvData(2, i))), "'", "’") & "' "   ' ﾒﾆｭｰ名称
                    dbSQL = dbSQL & ", " & CCur(xCurBaika)                          ' 売価
                    dbSQL = dbSQL & ", " & CCur(agstrCsvData(16, i))                ' 原価
                    dbSQL = dbSQL & ", " & CCur(agstrCsvData(j, i))                 ' O数量
                    dbSQL = dbSQL & ", " & CCur(agstrCsvData(j, i)) * CCur(agstrCsvData(7, i))  ' O売価金額
                    dbSQL = dbSQL & ", " & CCur(agstrCsvData(j, i)) * CCur(agstrCsvData(16, i)) ' O原価金額
                    dbSQL = dbSQL & ", " & CCur(agstrCsvData(j, i))                 ' S数量
                    dbSQL = dbSQL & ", " & CCur(agstrCsvData(j, i)) * CCur(agstrCsvData(7, i))  ' S売価金額
                    dbSQL = dbSQL & ", " & CCur(agstrCsvData(j, i)) * CCur(agstrCsvData(16, i)) ' S原価金額
                    dbSQL = dbSQL & " ) "

                    adoConn.CommandTimeout = CON_ORIGIN_TIMEOUT
                    adoConn.Execute dbSQL
                End If
            Next
        Next
    Else
        'ﾛｸﾞ出力 (重複ﾃﾞｰﾀ有り)
        Call csPutLog("afInsWKMenu", "重複ﾃﾞｰﾀ有り　企業【" & xKigyoCD & "】店舗【" & xTenpoCd & "】売上日【" & xEigyoYMD & "】精算回数【" & xZct & "】", agPosExeID)
    End If

    ' 日別ﾒﾆｭｰ単位での精算を登録
    dbSQL = "insert into Z_TECﾒﾆｭｰ別精算( "
    dbSQL = dbSQL & " 企業CD, 営業日付, 天候, 店NO, REGNO, 日付, 時刻, 日計ZCT "
    dbSQL = dbSQL & ", ﾒﾆｭｰｸﾞﾙｰﾌﾟCD, ﾒﾆｭｰ部門CD, MENU_CD "
    dbSQL = dbSQL & ", ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称, ﾒﾆｭｰ部門名称, ﾒﾆｭｰ名称 "
    dbSQL = dbSQL & ", 売価, 原価, 原価金額, 点数, 金額 "
    dbSQL = dbSQL & " ) select 企業CD "
    dbSQL = dbSQL & ", 営業日付 "
    dbSQL = dbSQL & ", 天候 "
    dbSQL = dbSQL & ", 店NO "
    dbSQL = dbSQL & ", REGNO "
    dbSQL = dbSQL & ", 日付 "
    dbSQL = dbSQL & ", '" & Format(xKoushinYMD, "hh:mm") & "' as 時刻 "
''    dbSQL = dbSQL & ", min(時刻) "
    dbSQL = dbSQL & ", 日計ZCT "
    dbSQL = dbSQL & ", ﾒﾆｭｰｸﾞﾙｰﾌﾟCD "
    dbSQL = dbSQL & ", ﾒﾆｭｰ部門CD "
    dbSQL = dbSQL & ", MENU_CD "
    dbSQL = dbSQL & ", ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称 "
    dbSQL = dbSQL & ", ﾒﾆｭｰ部門名称 "
    dbSQL = dbSQL & ", ﾒﾆｭｰ名称 "
    dbSQL = dbSQL & ", 売価 "
    dbSQL = dbSQL & ", 原価 "
    dbSQL = dbSQL & ", sum(O数量) * 原価 "
    dbSQL = dbSQL & ", sum(O数量) "
    dbSQL = dbSQL & ", sum(O数量) * 売価 "
    dbSQL = dbSQL & " from Z_TEC日別時間別ﾒﾆｭｰ精算 "
    dbSQL = dbSQL & " where 企業CD = " & xKigyoCD
    dbSQL = dbSQL & " and 店NO = " & xTenpoCd
    dbSQL = dbSQL & " and REGNO = " & xPOSNo
    dbSQL = dbSQL & " and 営業日付 = '" & xEigyoYMD & "' "
    dbSQL = dbSQL & " and 日計ZCT = " & xZct
    dbSQL = dbSQL & " group by 企業CD, 営業日付, 天候, 店NO, REGNO, 日付, 日計ZCT "
    dbSQL = dbSQL & ", ﾒﾆｭｰｸﾞﾙｰﾌﾟCD, ﾒﾆｭｰ部門CD, MENU_CD "
    dbSQL = dbSQL & ", ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称, ﾒﾆｭｰ部門名称, ﾒﾆｭｰ名称 "
    dbSQL = dbSQL & ", 売価, 原価 "

    adoConn.CommandTimeout = CON_ORIGIN_TIMEOUT
    adoConn.Execute dbSQL

    If apintMenubetsuFreeShukeiKbn = P_CON_FLG_ON Then
        ' TECﾒﾆｭｰ別ﾌﾘｰ集計区分 = 1 のとき、日別ﾒﾆｭｰﾌﾘｰ集計単位の精算を登録
        dbSQL = "insert into Z_TECﾒﾆｭｰ別精算ﾌﾘｰ集計( "
        dbSQL = dbSQL & " 企業CD, 営業日付, 天候, 店NO, REGNO, 日付, 時刻, 日計ZCT "
        dbSQL = dbSQL & ", ﾒﾆｭｰｸﾞﾙｰﾌﾟCD, ﾒﾆｭｰ部門CD, MENU_CD "
        dbSQL = dbSQL & ", ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称, ﾒﾆｭｰ部門名称, ﾒﾆｭｰ名称 "
        dbSQL = dbSQL & ", ﾌﾘｰ1集計CD, ﾌﾘｰ2集計CD, ﾌﾘｰ3集計CD "
        dbSQL = dbSQL & ", ﾌﾘｰ1集計名称, ﾌﾘｰ2集計名称, ﾌﾘｰ3集計名称 "
        dbSQL = dbSQL & ", 売価, 原価, 原価金額, 数量, 売価金額 "
        dbSQL = dbSQL & " ) select 企業CD "
        dbSQL = dbSQL & ", 営業日付 "
        dbSQL = dbSQL & ", 天候 "
        dbSQL = dbSQL & ", 店NO "
        dbSQL = dbSQL & ", REGNO "
        dbSQL = dbSQL & ", 日付 "
        dbSQL = dbSQL & ", '" & Format(xKoushinYMD, "hh:mm") & "' as 時刻 "
        dbSQL = dbSQL & ", 日計ZCT "
        dbSQL = dbSQL & ", ﾒﾆｭｰｸﾞﾙｰﾌﾟCD "
        dbSQL = dbSQL & ", ﾒﾆｭｰ部門CD "
        dbSQL = dbSQL & ", MENU_CD "
        dbSQL = dbSQL & ", ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称 "
        dbSQL = dbSQL & ", ﾒﾆｭｰ部門名称 "
        dbSQL = dbSQL & ", ﾒﾆｭｰ名称 "
        dbSQL = dbSQL & ", ﾌﾘｰ1集計CD "
        dbSQL = dbSQL & ", ﾌﾘｰ2集計CD "
        dbSQL = dbSQL & ", ﾌﾘｰ3集計CD "
        dbSQL = dbSQL & ", MAX(ﾌﾘｰ1集計名称) "
        dbSQL = dbSQL & ", MAX(ﾌﾘｰ2集計名称) "
        dbSQL = dbSQL & ", MAX(ﾌﾘｰ3集計名称) "
        dbSQL = dbSQL & ", 売価 "
        dbSQL = dbSQL & ", 原価 "
        dbSQL = dbSQL & ", sum(O数量) * 原価 "
        dbSQL = dbSQL & ", sum(O数量) "
        dbSQL = dbSQL & ", sum(O数量) * 売価 "
        dbSQL = dbSQL & " from Z_TEC日別時間別ﾒﾆｭｰ精算 "
        dbSQL = dbSQL & " where 企業CD = " & xKigyoCD
        dbSQL = dbSQL & " and 店NO = " & xTenpoCd
        dbSQL = dbSQL & " and REGNO = " & xPOSNo
        dbSQL = dbSQL & " and 営業日付 = '" & xEigyoYMD & "' "
        dbSQL = dbSQL & " and 日計ZCT = " & xZct
        dbSQL = dbSQL & " group by 企業CD, 営業日付, 天候, 店NO, REGNO, 日付, 日計ZCT "
        dbSQL = dbSQL & ", ﾒﾆｭｰｸﾞﾙｰﾌﾟCD, ﾒﾆｭｰ部門CD, MENU_CD "
        dbSQL = dbSQL & ", ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称, ﾒﾆｭｰ部門名称, ﾒﾆｭｰ名称 "
        dbSQL = dbSQL & ", ﾌﾘｰ1集計CD, ﾌﾘｰ2集計CD, ﾌﾘｰ3集計CD "
        dbSQL = dbSQL & ", 売価, 原価 "
    
        adoConn.CommandTimeout = CON_ORIGIN_TIMEOUT
        adoConn.Execute dbSQL
    End If

'Rev 13.9.2 edit 別処理で対応
''' Add -S- Rev 13.3.21
''    If agintInOutLoadFlg = 1 Then
''        'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
''        Call csPutLog("afInsWKMenu", "配列→Z_TECﾒﾆｭｰ別精算INOUT　企業【" & xKigyoCd & "】店舗【" & xTenpoCd & "】売上日【" & xEigyoYMD & "】", agPosExeID, CInt(agLogFlg))
''
''        xCnt = 0 '初期化
''
''        'Z_TECﾒﾆｭｰ別精算INOUTを開く
''        dbSQL = "SELECT * FROM Z_TECﾒﾆｭｰ別精算INOUT"
''        dbSQL = dbSQL & " WHERE 企業CD = " & xKigyoCd
''        dbSQL = dbSQL & "   AND 営業日付 = '" & xEigyoYMD & "'"
''        dbSQL = dbSQL & "   AND 店NO = " & xTenpoCd
''        dbSQL = dbSQL & "   AND REGNO = " & xPOSNo
''        dbSQL = dbSQL & "   AND 日計ZCT = " & xZct
''        adoConn.CommandTimeout = CON_ORIGIN_TIMEOUT
''        adoConn.Execute dbSQL, xCnt
''
''        If xCnt = 0 Then
''            For i = 2 To UBound(agstrCsvData, 2)
''                For j = 23 To 92 Step 3
''                    ' 時刻を取得
''                    xTime = CStr(Format(agstrCsvData(j - 2, i), "0000"))
''                    Select Case Right(xTime, 2)
''                        Case "01"
''                            xTime = Left(xTime, 2) & "00"
''                        Case "31"
''                            xTime = Left(xTime, 2) & "30"
''                    End Select
''                    xTime = Format(Left(xTime, 2) & ":" & Right(xTime, 2), "hh:mm")
''
''                    ' 数量が0でないか判定
''                    If CLng(agstrCsvData(j, i)) <> 0 Then
''                        ' 日別時間別のﾒﾆｭｰ単位での精算を登録
''                        dbSQL = "insert into Z_TEC時間別ﾒﾆｭｰINOUT( "
''                        dbSQL = dbSQL & " 企業CD, 営業日付, 店NO, REGNO, 日付, 時刻, 日計ZCT "
''                        dbSQL = dbSQL & ", ﾃｲｸｱｳﾄ区分, ﾒﾆｭｰｸﾞﾙｰﾌﾟCD, ﾒﾆｭｰ部門CD, MENU_CD "
''                        dbSQL = dbSQL & ", 商品区分, ｻﾌﾞﾒﾆｭｰCD "
''                        dbSQL = dbSQL & ", ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称, ﾒﾆｭｰ部門名称, ﾒﾆｭｰ名称 "
''                        dbSQL = dbSQL & ", 売価, 原価 "
''                        dbSQL = dbSQL & ", O数量, O売価金額, O原価金額 "
''                        dbSQL = dbSQL & ", S数量, S売価金額, S原価金額 "
''                        dbSQL = dbSQL & " ) values ( "
''                        dbSQL = dbSQL & xKigyoCd                                        ' 企業CD
''                        dbSQL = dbSQL & ", '" & xEigyoYMD & "' "                        ' 営業日付
''                        dbSQL = dbSQL & ", " & xTenpoCd                                 ' 店NO
''                        dbSQL = dbSQL & ", " & xPOSNo                                   ' REGNO
''                        dbSQL = dbSQL & ", '" & Format(xKoushinYMD, "yyyymmdd") & "' "  ' 日付(yyyymmdd)
''                        dbSQL = dbSQL & ", '" & xTime & "' "                            ' 時刻(hh:mm)
''                        dbSQL = dbSQL & ", " & xZct                                     ' 日計ZCT
''                        dbSQL = dbSQL & ", " & CLng(agstrCsvData(14, i))                ' ﾃｲｸｱｳﾄ区分
''                        dbSQL = dbSQL & ", " & CLng(agstrCsvData(17, i))                ' ﾒﾆｭｰｸﾞﾙｰﾌﾟCD
''                        dbSQL = dbSQL & ", " & CLng(agstrCsvData(19, i))                ' ﾒﾆｭｰ部門CD
''                        dbSQL = dbSQL & ", " & CLng(agstrCsvData(0, i))                 ' ﾒﾆｭｰCD
''                        dbSQL = dbSQL & ", " & CLng(agstrCsvData(3, i))                 ' 商品区分
''                        dbSQL = dbSQL & ", " & CLng(agstrCsvData(5, i))                 ' ｻﾌﾞﾒﾆｭｰCD
''                        dbSQL = dbSQL & ", '" & Replace(Trim(CStr(agstrCsvData(18, i))), "'", "’") & "' " ' ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称
''                        dbSQL = dbSQL & ", '" & Replace(Trim(CStr(agstrCsvData(20, i))), "'", "’") & "' "  ' ﾒﾆｭｰ部門名称
''                        dbSQL = dbSQL & ", '" & Replace(Trim(CStr(agstrCsvData(2, i))), "'", "’") & "' "   ' ﾒﾆｭｰ名称
''                        dbSQL = dbSQL & ", " & CCur(agstrCsvData(7, i))                 ' 売価
''                        dbSQL = dbSQL & ", " & CCur(agstrCsvData(16, i))                ' 原価
''                        dbSQL = dbSQL & ", " & CCur(agstrCsvData(j, i))                 ' O数量
''                        dbSQL = dbSQL & ", " & CCur(agstrCsvData(j, i)) * CCur(agstrCsvData(7, i))  ' O売価金額
''                        dbSQL = dbSQL & ", " & CCur(agstrCsvData(j, i)) * CCur(agstrCsvData(16, i)) ' O原価金額
''                        dbSQL = dbSQL & ", " & CCur(agstrCsvData(j, i))                 ' S数量
''                        dbSQL = dbSQL & ", " & CCur(agstrCsvData(j, i)) * CCur(agstrCsvData(7, i))  ' S売価金額
''                        dbSQL = dbSQL & ", " & CCur(agstrCsvData(j, i)) * CCur(agstrCsvData(16, i)) ' S原価金額
''                        dbSQL = dbSQL & " ) "
''                        adoConn.CommandTimeout = CON_ORIGIN_TIMEOUT
''                        adoConn.Execute dbSQL
''                    End If
''                Next
''            Next
''
''        Else
''            'ﾛｸﾞ出力 (重複ﾃﾞｰﾀ有り)
''            Call csPutLog("afInsWKMenu", "重複ﾃﾞｰﾀ有り　企業【" & xKigyoCd & "】店舗【" & xTenpoCd & "】売上日【" & xEigyoYMD & "】精算回数【" & xZct & "】", agPosExeID)
''        End If
''
''
''        ' 日別ﾒﾆｭｰ単位での精算を登録
''        dbSQL = "insert into Z_TECﾒﾆｭｰ別精算INOUT( "
''        dbSQL = dbSQL & " 企業CD, 営業日付, 店NO, REGNO, 日付, 時刻, 日計ZCT "
''        dbSQL = dbSQL & ", ﾃｲｸｱｳﾄ区分, ﾒﾆｭｰｸﾞﾙｰﾌﾟCD, ﾒﾆｭｰ部門CD, MENU_CD "
''        dbSQL = dbSQL & ", ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称, ﾒﾆｭｰ部門名称, ﾒﾆｭｰ名称 "
''        dbSQL = dbSQL & ", 売価, 原価, 原価金額, 点数, 金額 "
''        dbSQL = dbSQL & " ) select 企業CD "
''        dbSQL = dbSQL & ", 営業日付 "
''        dbSQL = dbSQL & ", 店NO "
''        dbSQL = dbSQL & ", REGNO "
''        dbSQL = dbSQL & ", 日付 "
''        dbSQL = dbSQL & ", '" & Format(xKoushinYMD, "hh:mm") & "' as 時刻 "
''        dbSQL = dbSQL & ", 日計ZCT "
''        dbSQL = dbSQL & ", ﾃｲｸｱｳﾄ区分 "
''        dbSQL = dbSQL & ", ﾒﾆｭｰｸﾞﾙｰﾌﾟCD "
''        dbSQL = dbSQL & ", ﾒﾆｭｰ部門CD "
''        dbSQL = dbSQL & ", MENU_CD "
''        dbSQL = dbSQL & ", ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称 "
''        dbSQL = dbSQL & ", ﾒﾆｭｰ部門名称 "
''        dbSQL = dbSQL & ", ﾒﾆｭｰ名称 "
''        dbSQL = dbSQL & ", 売価 "
''        dbSQL = dbSQL & ", 原価 "
''      'Rev 13.9.2 edit start 数量0の場合を加味
''        'dbSQL = dbSQL & ", sum(O数量) * 原価 "
''        dbSQL = dbSQL & ", CASE WHEN SUM(O数量)=0 THEN SUM(O原価金額) ELSE sum(O数量) * 原価 END "
''      'Rev 13.9.2 edit end
''        dbSQL = dbSQL & ", sum(O数量) "
''      'Rev 13.9.2 edit start 数量0の場合を加味
''        'dbSQL = dbSQL & ", sum(O数量) * 売価 "
''        dbSQL = dbSQL & ", CASE WHEN SUM(O数量)=0 THEN SUM(O売価金額) ELSE sum(O数量) * 売価 END "
''      'Rev 13.9.2 edit end
''        dbSQL = dbSQL & " from Z_TEC時間別ﾒﾆｭｰINOUT "
''        dbSQL = dbSQL & " where 企業CD = " & xKigyoCd
''        dbSQL = dbSQL & " and 営業日付 = '" & xEigyoYMD & "' "
''        dbSQL = dbSQL & " and 店NO = " & xTenpoCd
''        dbSQL = dbSQL & " and REGNO = " & xPOSNo
''        dbSQL = dbSQL & " and 日計ZCT = " & xZct
''        dbSQL = dbSQL & " group by 企業CD, 営業日付, 店NO, REGNO, 日付, 日計ZCT "
''        dbSQL = dbSQL & ", ﾃｲｸｱｳﾄ区分, ﾒﾆｭｰｸﾞﾙｰﾌﾟCD, ﾒﾆｭｰ部門CD, MENU_CD "
''        dbSQL = dbSQL & ", ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称, ﾒﾆｭｰ部門名称, ﾒﾆｭｰ名称 "
''        dbSQL = dbSQL & ", 売価, 原価 "
''
''        adoConn.CommandTimeout = CON_ORIGIN_TIMEOUT
''        adoConn.Execute dbSQL
''    End If
''' Add -E- Rev 13.3.21

    afInsWKMenu = True

Exit Function
'☆☆☆　異常処理  ☆☆☆
Error_Proc:
    agErrFlg = 1
    xErrStr = Err.Description
    Call csErrorSet(xErrStr, agSysError(), "afInsWKMenu")
    'エラーログ出力と取込非対象配列へ格納
    Call csPutLog("afInsWKMenu", xErrStr & "【" & xKigyoCD & "】", agPosExeID)
    
    Call afinsErrCd(4, xKigyoCD, xTenpoCd, xEigyoYMD, i + 1)
End Function

Private Function afInsWKJikan() As Boolean
'************************************************************************
'*  関数名　　: afInsWKJikan()
'*  機能概要　: 配列 → DB(時間別)
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2006/05/12 Rev 6.5.12 新規作成 by 安倍
'*            : 2011/09/12 Rev 11.9.12 時間別税抜ﾌﾗｸﾞ(ﾃﾞｰﾀ取込管理)の判断処理追加 by 高木
'*          　: 2013/03/21 Rev 13.3.21 店内飲食/持ち帰りデータの取込み処理追加（虎Corp.対応） by 福岡
'*            : Rev 13.9.2 虎コーポレーション要望対応　by 土井
'*            : Rev 19.10.30 No.19_038 売上の出金データ｛テックPOS（ST-98F）｝の税区分種別に自動的に「０」をセットしたい。(s-1010) by 吉村み
'************************************************************************
    Dim xRs As New Recordset
    Dim i As Integer
    Dim j As Integer
    Dim xTempStr As String
    Dim xTempInt As Integer
    Dim xTempTbl() As String
    Dim xCnt As Integer
    Dim xTemp As Variant
    Dim xRow As Long
    Dim xErrStr As String       'エラー文言
' Add -S- Rev 13.3.21
    Dim xTempStrEnd As String
' Add -E- Rev 13.3.21

    afInsWKJikan = False

    '更新可能企業かﾁｪｯｸ
    If Not (afchkErrCd(1, xKigyoCD, xTenpoCd, xEigyoYMD)) Then
        Exit Function
    End If

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afInsWKJikan", "配列→Z_TEC時間別精算,Z_TEC時間別会計精算　企業【" & xKigyoCD & "】店舗【" & xTenpoCd & "】売上日【" & xEigyoYMD & "】", agPosExeID, CInt(agLogFlg))

' Add -S- Rev 13.3.21
    If agintInOutLoadFlg = 1 Then
       'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
        Call csPutLog("afInsWKJikan", "配列→Z_TEC時間別INOUT会計,Z_TEC時間別INOUTｵｰﾀﾞｰ　企業【" & xKigyoCD & "】店舗【" & xTenpoCd & "】売上日【" & xEigyoYMD & "】", agPosExeID, CInt(agLogFlg))
    End If
' Add -E- Rev 13.3.21

    On Error GoTo Error_Proc

    '精算別とｵｰﾀﾞｰ別のデータに振分け
    xTempInt = 0
    xRow = cGetArrayCount(agstrCsvData) - 1
    If xRow >= 0 Then
' Upd -S- Rev 13.3.21
'        ReDim xTempTbl(7, xTempInt)
        ReDim xTempTbl(13, xTempInt)
' Upd -E- Rev 13.3.21
        For j = 0 To xRow
            For i = 0 To UBound(xTempTbl, 2)
                If xTempTbl(0, i) = agstrCsvData(1, j) Then
                    'ｵｰﾀﾞｰ別のデータ
                    xTempTbl(5, i) = agstrCsvData(47, j)         'ｵｰﾀﾞｰ別組数
                    xTempTbl(6, i) = agstrCsvData(46, j)         'ｵｰﾀﾞｰ別客数
                '--- ▼ edit_2011/09/12 by 高木 ---
                    If apintJikanbetuZeiFlg = 1 Then
                    '--- 税抜き
                        If agintZikanNebikiFlg = 0 Then
                        '--- 値割引後
                            xTempTbl(7, i) = agstrCsvData(35, j)     'ｵｰﾀﾞｰ別金額（税抜き・値割引後）
                        Else
                        '--- 値割引前
                            xTempTbl(7, i) = agstrCsvData(31, j)     'ｵｰﾀﾞｰ別金額（税抜き・値割引前）
                        End If
                    Else
                    '--- 税込み(内税込み金額+外税金額)
                        If agintZikanNebikiFlg = 0 Then
                        '--- 値割引後
                            xTempTbl(7, i) = agstrCsvData(37, j) + agstrCsvData(51, j)  'ｵｰﾀﾞｰ別金額（税込み・値割引後）
                        Else
                        '--- 値割引前
                            xTempTbl(7, i) = agstrCsvData(33, j) + agstrCsvData(51, j)  'ｵｰﾀﾞｰ別金額（税込み・値割引前）
                        End If
                    End If
                '--- ▲ ---
' Add -S- Rev 13.3.21
                    If apintJikanbetuZeiFlg = 1 Then
                        xTempTbl(11, i) = agstrCsvData(4 - 1, j)    '店内飲食 金額 ← 店内飲食 合計Ⅰ(内税抜)金額
                        xTempTbl(12, i) = agstrCsvData(8 - 1, j)    'ﾃｲｸｱｳﾄ   金額 ← ﾃｲｸｱｳﾄ   合計Ⅰ(内税抜)金額
                        xTempTbl(13, i) = agstrCsvData(16 - 1, j)   '店頭売上 金額 ← 店頭売上 合計Ⅰ(内税抜)金額
                    Else
                        xTempTbl(11, i) = agstrCsvData(6 - 1, j)    '店内飲食 金額 ← 店内飲食 合計Ⅱ(内税込)金額
                        xTempTbl(12, i) = agstrCsvData(10 - 1, j)   'ﾃｲｸｱｳﾄ   金額 ← ﾃｲｸｱｳﾄ   合計Ⅱ(内税込)金額
                        xTempTbl(13, i) = agstrCsvData(18 - 1, j)   '店頭売上 金額 ← 店頭売上 合計Ⅱ(内税込)金額
                    End If
' Add -E- Rev 13.3.21
                    Exit For
                End If
            Next
            If i = UBound(xTempTbl, 2) + 1 Then
                '精算別のデータ
' Upd -S- Rev 13.3.21
'                ReDim Preserve xTempTbl(7, xTempInt)
                ReDim Preserve xTempTbl(13, xTempInt)
' Upd -E- Rev 13.3.21
                xTempTbl(0, xTempInt) = agstrCsvData(1, j)      '開始時間
                xTempTbl(1, xTempInt) = agstrCsvData(2, j)      '終了時間
                xTempTbl(2, xTempInt) = agstrCsvData(47, j)     '精算別組数
                xTempTbl(3, xTempInt) = agstrCsvData(46, j)     '精算別客数
            '--- ▼ edit_2011/09/12 by 高木 ---
                If apintJikanbetuZeiFlg = 1 Then
                '--- 税抜き
                    If agintZikanNebikiFlg = 0 Then
                    '--- 値割引後
                        xTempTbl(4, xTempInt) = agstrCsvData(35, j)     '精算別金額（税抜き・値割引後）
                    Else
                    '--- 値割引前
                        xTempTbl(4, xTempInt) = agstrCsvData(31, j)     '精算別金額（税抜き・値割引前）
                    End If
                Else
                '--- 税込み(内税込み金額+外税金額)
                    If agintZikanNebikiFlg = 0 Then
                    '--- 値割引後
                        xTempTbl(4, xTempInt) = agstrCsvData(37, j) + agstrCsvData(51, j)  '精算別金額（税込み・値割引後）
                    Else
                    '--- 値割引前
                        xTempTbl(4, xTempInt) = agstrCsvData(33, j) + agstrCsvData(51, j)  '精算別金額（税込み・値割引前）
                    End If
                End If
            '--- ▲ ---
                xTempTbl(5, xTempInt) = agstrCsvData(47, j)     'ｵｰﾀﾞｰ別組数 ｵｰﾀﾞｰが無い場合の為
                xTempTbl(6, xTempInt) = agstrCsvData(46, j)     'ｵｰﾀﾞｰ別客数 ｵｰﾀﾞｰが無い場合の為
            '--- ▼ edit_2011/09/12 by 高木 ---
                If apintJikanbetuZeiFlg = 1 Then
                '--- 税抜き
                    If agintZikanNebikiFlg = 0 Then
                    '--- 値割引後
                        xTempTbl(7, xTempInt) = agstrCsvData(35, j)     'ｵｰﾀﾞｰ別金額（税抜き・値割引後） ｵｰﾀﾞｰが無い場合の為
                    Else
                    '--- 値割引前
                        xTempTbl(7, xTempInt) = agstrCsvData(31, j)     'ｵｰﾀﾞｰ別金額（税抜き・値割引前） ｵｰﾀﾞｰが無い場合の為
                    End If
                Else
                '--- 税込み（内税込み金額 + 外税金額）
                    If agintZikanNebikiFlg = 0 Then
                    '--- 値割引後
                        xTempTbl(7, xTempInt) = agstrCsvData(37, j) + agstrCsvData(51, j)  'ｵｰﾀﾞｰ別金額（税込み・値割引後） ｵｰﾀﾞｰが無い場合の為
                    Else
                    '--- 値割引前
                        xTempTbl(7, xTempInt) = agstrCsvData(33, j) + agstrCsvData(51, j)  'ｵｰﾀﾞｰ別金額（税込み・値割引前） ｵｰﾀﾞｰが無い場合の為
                    End If
                End If
            '--- ▲ ---
' Add -S- Rev 13.3.21
                If apintJikanbetuZeiFlg = 1 Then
                    xTempTbl(8, xTempInt) = agstrCsvData(4 - 1, j)      '店内飲食 金額 ← 店内飲食 合計Ⅰ(内税抜)金額
                    xTempTbl(9, xTempInt) = agstrCsvData(8 - 1, j)      'ﾃｲｸｱｳﾄ   金額 ← ﾃｲｸｱｳﾄ   合計Ⅰ(内税抜)金額
                    xTempTbl(10, xTempInt) = agstrCsvData(16 - 1, j)    '店頭売上 金額 ← 店頭売上 合計Ⅰ(内税抜)金額
                    'ｵｰﾀﾞｰが無い場合の為、精算の値をｵｰﾀﾞｰにｾｯﾄ
                    xTempTbl(11, xTempInt) = agstrCsvData(4 - 1, j)     '店内飲食 金額 ← 店内飲食 合計Ⅰ(内税抜)金額
                    xTempTbl(12, xTempInt) = agstrCsvData(8 - 1, j)     'ﾃｲｸｱｳﾄ   金額 ← ﾃｲｸｱｳﾄ   合計Ⅰ(内税抜)金額
                    xTempTbl(13, xTempInt) = agstrCsvData(16 - 1, j)    '店頭売上 金額 ← 店頭売上 合計Ⅰ(内税抜)金額
                Else
                    xTempTbl(8, xTempInt) = agstrCsvData(6 - 1, j)      '店内飲食 金額 ← 店内飲食 合計Ⅱ(内税込)金額
                    xTempTbl(9, xTempInt) = agstrCsvData(10 - 1, j)     'ﾃｲｸｱｳﾄ   金額 ← ﾃｲｸｱｳﾄ   合計Ⅱ(内税込)金額
                    xTempTbl(10, xTempInt) = agstrCsvData(18 - 1, j)    '店頭売上 金額 ← 店頭売上 合計Ⅱ(内税込)金額
                    'ｵｰﾀﾞｰが無い場合の為、精算の値をｵｰﾀﾞｰにｾｯﾄ
                    xTempTbl(11, xTempInt) = agstrCsvData(6 - 1, j)     '店内飲食 金額 ← 店内飲食 合計Ⅱ(内税込)金額
                    xTempTbl(12, xTempInt) = agstrCsvData(10 - 1, j)    'ﾃｲｸｱｳﾄ   金額 ← ﾃｲｸｱｳﾄ   合計Ⅱ(内税込)金額
                    xTempTbl(13, xTempInt) = agstrCsvData(18 - 1, j)    '店頭売上 金額 ← 店頭売上 合計Ⅱ(内税込)金額
                End If
' Add -E- Rev 13.3.21
                xTempInt = xTempInt + 1
            End If
        Next

        'Z_TEC時間別精算を開く
        dbSQL = " SELECT * FROM Z_TEC時間別精算 "
        dbSQL = dbSQL & " WHERE 企業CD = " & xKigyoCD
        dbSQL = dbSQL & "   AND 店NO = " & xTenpoCd
        dbSQL = dbSQL & "   AND REGNO = " & xPOSNo
        dbSQL = dbSQL & "   AND 営業日付 = '" & xEigyoYMD & "'"
        dbSQL = dbSQL & "   AND 日計ZCT = " & xZct
        xCnt = 0
        adoConn.CommandTimeout = CON_ORIGIN_TIMEOUT
        adoConn.Execute dbSQL, xCnt

        If xCnt = 0 Then
            For i = 0 To UBound(xTempTbl, 2)
                '時間帯設定DATA
                xTempStr = CStr(Format(xTempTbl(0, i), "0000"))
                Select Case Right(xTempStr, 2)
                    Case "01"
                        xTempStr = Left(xTempStr, 2) & "00"
                    Case "31"
                        xTempStr = Left(xTempStr, 2) & "30"
                End Select
                ' -1時間をする必要はないと思われるので削除
''                xTempStr = Format(DateAdd("H", -1, Left(xTempStr, 2) & ":" & Right(xTempStr, 2) & ":00"), "hh:mm:ss")
                xTempStr = Format(Left(xTempStr, 2) & ":" & Right(xTempStr, 2) & ":00", "hh:mm:ss")

                If CStr(xTempTbl(0, i)) <> CStr(xTempTbl(1, i)) Then
                    If cDaoGetData("Z_TEC時間別精算", "企業CD", "企業CD=" & xKigyoCD & " AND 店NO=" & xTenpoCd & " AND 営業日付 = '" & xEigyoYMD & "' AND 日計ZCT=" & xZct & " AND 時間帯設定DATA = '" & xTempStr & "'", xTemp) = False Then
                        dbSQL = "INSERT INTO Z_TEC時間別精算 ("
                        dbSQL = dbSQL & "企業CD,営業日付,天候,店NO,REGNO,日付,時刻,日計ZCT,時間帯設定DATA,点数組数,客数,金額) "
                        dbSQL = dbSQL & "VALUES "
                        dbSQL = dbSQL & "(" & xKigyoCD & ","
                        dbSQL = dbSQL & "'" & xEigyoYMD & "',"
                        dbSQL = dbSQL & "" & pTenko & ","
                        dbSQL = dbSQL & "" & xTenpoCd & ","
                        dbSQL = dbSQL & "" & xPOSNo & ","
                        dbSQL = dbSQL & "'" & Format(xKoushinYMD, "yyyymmdd") & "',"
                        dbSQL = dbSQL & "'" & Format(xKoushinYMD, "hh:mm") & "',"
                        dbSQL = dbSQL & "" & xZct & ","
                        dbSQL = dbSQL & "'" & xTempStr & "',"
                        dbSQL = dbSQL & "" & xTempTbl(2, i) & ","
                        dbSQL = dbSQL & "" & xTempTbl(3, i) & ","
                        dbSQL = dbSQL & "" & xTempTbl(4, i) & ")"
                        adoConn.CommandTimeout = CON_ORIGIN_TIMEOUT
                        adoConn.Execute dbSQL
                    Else
                        dbSQL = "UPDATE Z_TEC時間別精算 SET"
                        dbSQL = dbSQL & " 点数組数 = 点数組数 " + xTempTbl(2, i)
                        dbSQL = dbSQL & ",客数 = 客数 " + xTempTbl(3, i)
                        dbSQL = dbSQL & ",金額 = 金額 " + xTempTbl(4, i)
                        dbSQL = dbSQL & " WHERE 企業CD = " & xKigyoCD
                        dbSQL = dbSQL & "   AND 店NO = " & xTenpoCd
                        dbSQL = dbSQL & "   AND 営業日付 = '" & xEigyoYMD & "'"
                        dbSQL = dbSQL & "   AND REGNO = " & xPOSNo
                        dbSQL = dbSQL & "   AND 日計ZCT = " & xZct
                        dbSQL = dbSQL & "   AND 時間帯設定DATA = '" & xTempStr & "'"

                        adoConn.CommandTimeout = CON_ORIGIN_TIMEOUT
                        adoConn.Execute dbSQL
                    End If

                    If cDaoGetData("Z_TEC時間別会計精算", "企業CD", "企業CD=" & xKigyoCD & " AND 店NO=" & xTenpoCd & " AND 営業日付 = '" & xEigyoYMD & "' AND 日計ZCT=" & xZct & " AND 時間帯設定DATA = '" & xTempStr & "'", xTemp) = False Then
                        dbSQL = "INSERT INTO Z_TEC時間別会計精算 ("
                        dbSQL = dbSQL & "企業CD,営業日付,天候,店NO,REGNO,日付,時刻,日計ZCT,時間帯設定DATA,点数組数,客数,金額) "
                        dbSQL = dbSQL & "VALUES "
                        dbSQL = dbSQL & "(" & xKigyoCD & ","
                        dbSQL = dbSQL & "'" & xEigyoYMD & "',"
                        dbSQL = dbSQL & "" & pTenko & ","
                        dbSQL = dbSQL & "" & xTenpoCd & ","
                        dbSQL = dbSQL & "" & xPOSNo & ","
                        dbSQL = dbSQL & "'" & Format(xKoushinYMD, "yyyymmdd") & "',"
                        dbSQL = dbSQL & "'" & Format(xKoushinYMD, "hh:mm") & "',"
                        dbSQL = dbSQL & "" & xZct & ","
                        dbSQL = dbSQL & "'" & xTempStr & "',"
                        dbSQL = dbSQL & "" & xTempTbl(5, i) & ","
                        dbSQL = dbSQL & "" & xTempTbl(6, i) & ","
                        dbSQL = dbSQL & "" & xTempTbl(7, i) & ")"
                        adoConn.CommandTimeout = CON_ORIGIN_TIMEOUT
                        adoConn.Execute dbSQL
                    Else
                        dbSQL = "UPDATE Z_TEC時間別会計精算 SET"
                        dbSQL = dbSQL & " 点数組数 = 点数組数 " + xTempTbl(5, i)
                        dbSQL = dbSQL & ",客数 = 客数 " + xTempTbl(6, i)
                        dbSQL = dbSQL & ",金額 = 金額 " + xTempTbl(7, i)
                        dbSQL = dbSQL & " WHERE 企業CD = " & xKigyoCD
                        dbSQL = dbSQL & "   AND 店NO = " & xTenpoCd
                        dbSQL = dbSQL & "   AND 営業日付 = '" & xEigyoYMD & "'"
                        dbSQL = dbSQL & "   AND REGNO = " & xPOSNo
                        dbSQL = dbSQL & "   AND 日計ZCT = " & xZct
                        dbSQL = dbSQL & "   AND 時間帯設定DATA = '" & xTempStr & "'"
                        adoConn.CommandTimeout = CON_ORIGIN_TIMEOUT
                        adoConn.Execute dbSQL
                    End If
                End If
            Next
        Else
            'ﾛｸﾞ出力 (重複ﾃﾞｰﾀ有り)
            Call csPutLog("afInsWKJikan", "重複ﾃﾞｰﾀ有り　企業【" & xKigyoCD & "】店舗【" & xTenpoCd & "】売上日【" & xEigyoYMD & "】精算回数【" & xZct & "】", agPosExeID)
        End If
    
' Add -S- Rev 13.3.21
    If agintInOutLoadFlg = 1 Then
            'Z_TEC時間別INOUT会計を開く
            dbSQL = " SELECT * FROM Z_TEC時間別INOUT会計 "
            dbSQL = dbSQL & " WHERE 企業CD = " & xKigyoCD
            dbSQL = dbSQL & "   AND 営業日付 = '" & xEigyoYMD & "'"
            dbSQL = dbSQL & "   AND 店NO = " & xTenpoCd
            dbSQL = dbSQL & "   AND REGNO = " & xPOSNo
            dbSQL = dbSQL & "   AND 日計ZCT = " & xZct
            xCnt = 0
            adoConn.CommandTimeout = CON_ORIGIN_TIMEOUT
            adoConn.Execute dbSQL, xCnt

            If xCnt = 0 Then
                For i = 0 To UBound(xTempTbl, 2)
                    '時間帯設定DATA
                    xTempStr = CStr(Format(xTempTbl(0, i), "0000"))
                    Select Case Right(xTempStr, 2)
                        Case "01"
                            xTempStr = Left(xTempStr, 2) & "00"
                        Case "31"
                            xTempStr = Left(xTempStr, 2) & "30"
                    End Select
                    
                    xTempStr = Format(Left(xTempStr, 2) & ":" & Right(xTempStr, 2) & ":00", "hh:mm:ss")

                    If CStr(xTempTbl(0, i)) <> CStr(xTempTbl(1, i)) Then
                        If cDaoGetData("Z_TEC時間別INOUT会計", "企業CD", "企業CD=" & xKigyoCD & " AND 店NO=" & xTenpoCd & " AND 営業日付 = '" & xEigyoYMD & "' AND 日計ZCT=" & xZct & " AND 時間帯設定DATA = '" & xTempStr & "'", xTemp) = False Then
                            dbSQL = "INSERT INTO Z_TEC時間別INOUT会計 ("
                            dbSQL = dbSQL & "企業CD,営業日付,店NO,REGNO,日付,時刻,日計ZCT,時間帯設定DATA,時間帯開始,時間帯終了,店内飲食金額,ﾃｲｸｱｳﾄ金額,店頭売上金額, "
                            dbSQL = dbSQL & "店内飲食点数組数,店内飲食客数,ﾃｲｸｱｳﾄ点数組数,ﾃｲｸｱｳﾄ客数,店頭売上点数組数,店頭売上客数) "
                            dbSQL = dbSQL & "VALUES "
                            dbSQL = dbSQL & "(" & xKigyoCD & ","
                            dbSQL = dbSQL & "'" & xEigyoYMD & "',"
                            dbSQL = dbSQL & " " & xTenpoCd & ","
                            dbSQL = dbSQL & " " & xPOSNo & ","
                            dbSQL = dbSQL & "'" & Format(xKoushinYMD, "yyyymmdd") & "',"
                            dbSQL = dbSQL & "'" & Format(xKoushinYMD, "hh:mm") & "',"
                            dbSQL = dbSQL & " " & xZct & ","
                            dbSQL = dbSQL & "'" & xTempStr & "',"
                            dbSQL = dbSQL & "'" & CStr(Format(xTempTbl(0, i), "0000")) & "',"
                            dbSQL = dbSQL & "'" & CStr(Format(xTempTbl(1, i), "0000")) & "',"
                            'Rev 13.9.2  edit --「afUpdWKCount」で金額も処理するように修正
                            'dbSQL = dbSQL & " " & xTempTbl(8, i) & ","
                            'dbSQL = dbSQL & " " & xTempTbl(9, i) & ","
                            'dbSQL = dbSQL & " " & xTempTbl(10, i) & ","
                            dbSQL = dbSQL & "     0, 0, 0,"
                            'Rev 13.9.2  end
                            dbSQL = dbSQL & "     0, 0, 0, 0, 0, 0)"
                            adoConn.CommandTimeout = CON_ORIGIN_TIMEOUT
                            adoConn.Execute dbSQL
                        Else
                            'Rev 13.9.2  edit --「afUpdWKCount」で金額も処理するように修正
                            'dbSQL = "UPDATE Z_TEC時間別INOUT会計 SET"
                            'dbSQL = dbSQL & " 店内飲食金額 = 店内飲食金額 " + xTempTbl(8, i)
                            'dbSQL = dbSQL & ",ﾃｲｸｱｳﾄ金額   = ﾃｲｸｱｳﾄ金額   " + xTempTbl(9, i)
                            'dbSQL = dbSQL & ",店頭売上金額 = 店頭売上金額 " + xTempTbl(10, i)
                            'dbSQL = dbSQL & " WHERE 企業CD         =  " & xKigyoCd
                            'dbSQL = dbSQL & "   AND 店NO           =  " & xTenpoCd
                            'dbSQL = dbSQL & "   AND 営業日付       = '" & xEigyoYMD & "'"
                            'dbSQL = dbSQL & "   AND REGNO          =  " & xPOSNo
                            'dbSQL = dbSQL & "   AND 日計ZCT        =  " & xZct
                            'dbSQL = dbSQL & "   AND 時間帯設定DATA = '" & xTempStr & "'"
                            'adoConn.CommandTimeout = CON_ORIGIN_TIMEOUT
                            'adoConn.Execute dbSQL
                            'Rev 13.9.2  end
                        End If

                        If cDaoGetData("Z_TEC時間別INOUTｵｰﾀﾞｰ", "企業CD", "企業CD=" & xKigyoCD & " AND 店NO=" & xTenpoCd & " AND 営業日付 = '" & xEigyoYMD & "' AND 日計ZCT=" & xZct & " AND 時間帯設定DATA = '" & xTempStr & "'", xTemp) = False Then
                            dbSQL = "INSERT INTO Z_TEC時間別INOUTｵｰﾀﾞｰ ("
                            dbSQL = dbSQL & "企業CD,営業日付,店NO,REGNO,日付,時刻,日計ZCT,時間帯設定DATA,時間帯開始,時間帯終了,店内飲食金額,ﾃｲｸｱｳﾄ金額,店頭売上金額, "
                            dbSQL = dbSQL & "店内飲食点数組数,店内飲食客数,ﾃｲｸｱｳﾄ点数組数,ﾃｲｸｱｳﾄ客数,店頭売上点数組数,店頭売上客数) "
                            dbSQL = dbSQL & "VALUES "
                            dbSQL = dbSQL & "(" & xKigyoCD & ","
                            dbSQL = dbSQL & "'" & xEigyoYMD & "',"
                            dbSQL = dbSQL & " " & xTenpoCd & ","
                            dbSQL = dbSQL & " " & xPOSNo & ","
                            dbSQL = dbSQL & "'" & Format(xKoushinYMD, "yyyymmdd") & "',"
                            dbSQL = dbSQL & "'" & Format(xKoushinYMD, "hh:mm") & "',"
                            dbSQL = dbSQL & " " & xZct & ","
                            dbSQL = dbSQL & "'" & xTempStr & "',"
                            dbSQL = dbSQL & "'" & CStr(Format(xTempTbl(0, i), "0000")) & "',"
                            dbSQL = dbSQL & "'" & CStr(Format(xTempTbl(1, i), "0000")) & "',"
                            'Rev 13.9.2  edit --「afUpdWKCount」で金額も処理するように修正
                            'dbSQL = dbSQL & " " & xTempTbl(11, i) & ","
                            'dbSQL = dbSQL & " " & xTempTbl(12, i) & ","
                            'dbSQL = dbSQL & " " & xTempTbl(13, i) & ","
                            dbSQL = dbSQL & "     0, 0, 0,"
                            'Rev 13.9.2  end
                            dbSQL = dbSQL & "     0, 0, 0, 0, 0, 0)"
                            adoConn.CommandTimeout = CON_ORIGIN_TIMEOUT
                            adoConn.Execute dbSQL
                        Else
                            'Rev 13.9.2  edit --「afUpdWKCount」で金額も処理するように修正
                            'dbSQL = "UPDATE Z_TEC時間別INOUTｵｰﾀﾞｰ SET"
                            'dbSQL = dbSQL & " 店内飲食金額 = 店内飲食金額 " + xTempTbl(11, i)
                            'dbSQL = dbSQL & ",ﾃｲｸｱｳﾄ金額   = ﾃｲｸｱｳﾄ金額   " + xTempTbl(12, i)
                            'dbSQL = dbSQL & ",店頭売上金額 = 店頭売上金額 " + xTempTbl(13, i)
                            'dbSQL = dbSQL & " WHERE 企業CD         =  " & xKigyoCd
                            'dbSQL = dbSQL & "   AND 店NO           =  " & xTenpoCd
                            'dbSQL = dbSQL & "   AND 営業日付       = '" & xEigyoYMD & "'"
                            'dbSQL = dbSQL & "   AND REGNO          =  " & xPOSNo
                            'dbSQL = dbSQL & "   AND 日計ZCT        =  " & xZct
                            'dbSQL = dbSQL & "   AND 時間帯設定DATA = '" & xTempStr & "'"
                            'adoConn.CommandTimeout = CON_ORIGIN_TIMEOUT
                            'adoConn.Execute dbSQL
                            'Rev 13.9.2  end
                        End If
                    End If
                Next
            Else
                'ﾛｸﾞ出力 (重複ﾃﾞｰﾀ有り)
                Call csPutLog("afInsWKJikan", "重複ﾃﾞｰﾀ有り　企業【" & xKigyoCD & "】店舗【" & xTenpoCd & "】売上日【" & xEigyoYMD & "】精算回数【" & xZct & "】", agPosExeID)
            End If
        End If
' Add -E- Rev 13.3.21
    
    End If

    afInsWKJikan = True
    Exit Function
'☆☆☆　異常処理  ☆☆☆
Error_Proc:
    agErrFlg = 1
    xErrStr = Err.Description
    Call csErrorSet(xErrStr, agSysError(), "afInsWKJikan")
    'エラーログ出力と取込非対象配列へ格納
    Call csPutLog("afInsWKJikan", xErrStr & "【" & xKigyoCD & "】", agPosExeID)
    
    Call afinsErrCd(4, xKigyoCD, xTenpoCd, xEigyoYMD, j + 1)
End Function

Private Function afInsWKTicket()
'************************************************************************
'*  関数名　　: afInsWKTicket()
'*  機能概要　: ﾁｹｯﾄ情報を配列からWA(K)_POS日別ﾁｹｯﾄ売上Fに登録
'*  引数　　　: なし
'*  戻り値　　: True:正常 False:異常
'*  備考　　　:
'*  更新履歴　: 2006/05/12 Rev 6.5.12 新規作成 by 安倍
'*  更新履歴　: 2006/09/08 Rev 6.9.8 Key情報不足の為、update追加 by 山村
'*  　　　　　: 2017/03/15 Rev 17.3.15 TECPOS 客層別売上集信対応 売上ﾃﾞｰﾀ取込管理.ﾁｹｯﾄ売上取込ﾌﾗｸﾞの判定追加 by 江崎
'************************************************************************
    Dim xCnt As Long
    Dim xSql As String
    Dim xLoop As Long
    Dim xErrStr As String
    Dim xTemp As Variant

    afInsWKTicket = False

    '更新可能企業かﾁｪｯｸ
    If Not (afchkErrCd(1, xKigyoCD, xTenpoCd, xEigyoYMD)) Then
        Exit Function
    End If

    On Error GoTo Error_Proc
    xCnt = 0 '初期化
    Call csPutLog("afInsWKTicket", "配列→WA(K)_POS日別ﾁｹｯﾄ売上F", agPosExeID, CInt(agLogFlg))
            
    'M_売上ﾃﾞｰﾀ取込管理.ﾁｹｯﾄ売上取込ﾌﾗｸﾞ = 1のときのみINSERT
    If apintTicketInputFlg = P_CON_FLG_OFF Then
        afInsWKTicket = True
        Exit Function
    End If

    For xLoop = 2 To UBound(agstrCsvData, 2)
        If agstrKey(4, xIdx) <> "NO" Then
            'ﾛｸﾞ出力 (基本的にはﾃﾞﾊﾞｯｸﾞ用)
            Call csPutLog("afInsWKTicket", _
                "配列→" & agstrKey(4, xIdx) & "POS日別ﾁｹｯﾄ売上F 企業【" & xKigyoCD & "】店舗【" & xTenpoCd & "】売上日【" & xEigyoYMD & "】", _
                agPosExeID, CInt(agLogFlg))

                If cDaoGetData(agstrKey(4, xIdx) & "POS日別ﾁｹｯﾄ売上F", "企業CD", "企業CD=" & xKigyoCD & " AND 店舗CD=" & xTenpoCd & " AND 売上日 = '" & xEigyoYMD & "' AND ﾁｹｯﾄCD=" & CInt(agstrCsvData(2, xLoop)), xTemp) = False Then
                    xSql = "insert into " & agstrKey(4, xIdx) & "POS日別ﾁｹｯﾄ売上F("
                    xSql = xSql & " 企業CD, 店舗CD, 売上日, ﾁｹｯﾄCD, ﾁｹｯﾄ名称, 件数, 金額 "
                    xSql = xSql & ", ﾕｰｻﾞID, 更新日付 "
                    xSql = xSql & " ) values ( "
                    xSql = xSql & xKigyoCD                          ' 企業CD
                    xSql = xSql & ", " & xTenpoCd                   ' 店舗CD
                    xSql = xSql & ", '" & xEigyoYMD & "' "          ' 売上日
                    xSql = xSql & ", " & CInt(agstrCsvData(2, xLoop))   ' ﾁｹｯﾄCD
                    xSql = xSql & ", '" & Trim(CStr(agstrCsvData(6, xLoop))) & "' " ' ﾁｹｯﾄ名称
                    xSql = xSql & ", " & CCur(agstrCsvData(8, xLoop))   ' 件数
                    xSql = xSql & ", " & CCur(agstrCsvData(9, xLoop))   ' 金額
                    xSql = xSql & ", 'GAP620' "                     ' ﾕｰｻﾞID
                    xSql = xSql & ", '" & Format(Now, "yyyy/mm/dd hh:mm:ss") & "' " ' 更新日付
                    xSql = xSql & " ) "
                Else
                    xSql = "update " & agstrKey(4, xIdx) & "POS日別ﾁｹｯﾄ売上F set"
                    xSql = xSql & " 件数=件数+" & CCur(agstrCsvData(8, xLoop))   ' 件数
                    xSql = xSql & ",金額=金額+" & CCur(agstrCsvData(9, xLoop))   ' 金額
                    xSql = xSql & ",更新日付='" & Format(Now, "yyyy/mm/dd hh:mm:ss") & "'" ' 更新日付
                    xSql = xSql & " WHERE 企業CD=" & xKigyoCD
                    xSql = xSql & " AND 店舗CD=" & xTenpoCd
                    xSql = xSql & " AND 売上日='" & xEigyoYMD & "'"
                    xSql = xSql & " AND ﾁｹｯﾄCD=" & CInt(agstrCsvData(2, xLoop))
                    
                End If
                adoConn.CommandTimeout = CON_ORIGIN_TIMEOUT
                adoConn.Execute xSql
        End If
    Next xLoop

    afInsWKTicket = True
    Exit Function

'☆☆☆　異常処理  ☆☆☆
Error_Proc:
    agErrFlg = 1
    xErrStr = Err.Description
    Call csErrorSet(xErrStr, agSysError(), "afInsWKTicket")
    'エラーログ出力と取込非対象配列へ格納
    Call csPutLog("afInsWKTicket", xErrStr & "【" & xKigyoCD & "】", agPosExeID)
    
    'Call afinsErrCd(4, xKigyoCD, xTenpoCd, xEigyoYMD, aplngGyo)
End Function

Private Function afInsZTTOTAL() As Boolean
'************************************************************************
'*  関数名　　: afInsZTTOTAL()
'*  機能概要　: Z_合計ﾄﾗﾝｻﾞｸｼｮﾝへのﾃﾞｰﾀｾｯﾄ
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: Rev 16.2.2 新規作成 by 藤本
'*            : Rev 19.10.30 No.19_038 売上の出金データ｛テックPOS（ST-98F）｝の税区分種別に自動的に「０」をセットしたい。(s-1010) by 吉村み
'************************************************************************
Const P_CON_COL_RECEIPT_NO = 0
Const P_CON_COL_TORIHIKI_SYUBETSU = 1
Const P_CON_COL_VOID_RECEIPT_NO = 2
Const P_CON_COL_ATSUKAISHA_NO = 3
Const P_CON_COL_DENPYO_NO = 8
Const P_CON_COL_TABLE_NO = 9
Const P_CON_COL_KAIKEI_DATE = 15
Const P_CON_COL_KAIKEI_NINZU = 19

Const P_CON_COL_HOUSHIRYO1_KIN = 91
Const P_CON_COL_HOUSHIRYO2_KIN = 95
Const P_CON_COL_SEKIRYO_KIN = 99
Const P_CON_COL_HASU_NEBIKI_KIN = 103
Const P_CON_COL_SHOHIZEI_SOTO = 121
Const P_CON_COL_SHOHIZEI_UCHI = 122
Const P_CON_COL_SHOHIZEI_SOTO_TAISHOGAKU = 123
Const P_CON_COL_SHOHIZEI_UCHI_TAISHOGAKU = 124
Const P_CON_COL_SHOHIZEI_HIKAZEI_TAISHOGAKU = 125
Const P_CON_COL_SEIKYU_KIN = 126

Dim xErrStr As String

    afInsZTTOTAL = False
    On Error GoTo Error_Proc
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afInsZTTOTAL", "配列→Z_合計ﾄﾗﾝｻﾞｸｼｮﾝ　企業【" & xKigyoCD & "】店舗【" & xTenpoCd & "】売上日【" & xEigyoYMD & "】", agPosExeID, CInt(agLogFlg))
    
    Dim xIdx As Long
    Dim xSql As String
    
    For xIdx = 2 To UBound(agstrCsvData, 2)
        xSql = ""
        xSql = xSql & "INSERT "
        xSql = xSql & "INTO Z_TEC合計ﾄﾗﾝｻﾞｸｼｮﾝ ( "
        xSql = xSql & "  [企業CD] "
        xSql = xSql & "  , [営業日付] "
        xSql = xSql & "  , [店番] "
        xSql = xSql & "  , [ﾚｼｰﾄNo] "
        xSql = xSql & "  , [取引種別] "
        xSql = xSql & "  , [VOIDﾚｼｰﾄNo] "
        xSql = xSql & "  , [扱者No] "
        xSql = xSql & "  , [伝票No] "
        xSql = xSql & "  , [テーブルNo] "
        xSql = xSql & "  , [会計日時] "
        xSql = xSql & "  , [会計人数] "
        xSql = xSql & "  , [奉仕料1_金額] "
        xSql = xSql & "  , [奉仕料2_深夜料金_金額] "
        xSql = xSql & "  , [席料_金額] "
        xSql = xSql & "  , [端数値引金額] "
        xSql = xSql & "  , [消費税_外] "
        xSql = xSql & "  , [消費税_内] "
        xSql = xSql & "  , [消費税_外_対象額] "
        xSql = xSql & "  , [消費税_内_対象額] "
        xSql = xSql & "  , [消費税非課税対象額] "
        xSql = xSql & "  , [請求金額] "
        xSql = xSql & ") "
        xSql = xSql & "VALUES ( "
        xSql = xSql & "    " & xKigyoCD
        xSql = xSql & "  , '" & xEigyoYMD & "'"
        xSql = xSql & "  , " & xTenpoCd
        xSql = xSql & "  , '" & agstrCsvData(P_CON_COL_RECEIPT_NO, xIdx) & "'"
        xSql = xSql & "  , " & agstrCsvData(P_CON_COL_TORIHIKI_SYUBETSU, xIdx)
        xSql = xSql & "  , " & IIf(Trim(agstrCsvData(P_CON_COL_VOID_RECEIPT_NO, xIdx)) <> "", "'" & Trim(agstrCsvData(P_CON_COL_VOID_RECEIPT_NO, xIdx)) & "'", "NULL")
        xSql = xSql & "  , '" & agstrCsvData(P_CON_COL_ATSUKAISHA_NO, xIdx) & "'"
        xSql = xSql & "  , " & IIf(Trim(agstrCsvData(P_CON_COL_DENPYO_NO, xIdx)) <> "", "'" & Trim(agstrCsvData(P_CON_COL_DENPYO_NO, xIdx)) & "'", "NULL")
        xSql = xSql & "  , " & IIf(Trim(agstrCsvData(P_CON_COL_TABLE_NO, xIdx)) <> "", "'" & Trim(agstrCsvData(P_CON_COL_TABLE_NO, xIdx)) & "'", "NULL")
        xSql = xSql & "  , '" & afGetDateFromYYYYMMDDHHMMSS(agstrCsvData(P_CON_COL_KAIKEI_DATE, xIdx)) & "'"
        xSql = xSql & "  , " & agstrCsvData(P_CON_COL_KAIKEI_NINZU, xIdx)
        xSql = xSql & "  , " & agstrCsvData(P_CON_COL_HOUSHIRYO1_KIN, xIdx)
        xSql = xSql & "  , " & agstrCsvData(P_CON_COL_HOUSHIRYO2_KIN, xIdx)
        xSql = xSql & "  , " & agstrCsvData(P_CON_COL_SEKIRYO_KIN, xIdx)
        xSql = xSql & "  , " & agstrCsvData(P_CON_COL_HASU_NEBIKI_KIN, xIdx)
        xSql = xSql & "  , " & agstrCsvData(P_CON_COL_SHOHIZEI_SOTO, xIdx)
        xSql = xSql & "  , " & agstrCsvData(P_CON_COL_SHOHIZEI_UCHI, xIdx)
        xSql = xSql & "  , " & agstrCsvData(P_CON_COL_SHOHIZEI_SOTO_TAISHOGAKU, xIdx)
        xSql = xSql & "  , " & agstrCsvData(P_CON_COL_SHOHIZEI_UCHI_TAISHOGAKU, xIdx)
        xSql = xSql & "  , " & agstrCsvData(P_CON_COL_SHOHIZEI_HIKAZEI_TAISHOGAKU, xIdx)
        xSql = xSql & "  , " & agstrCsvData(P_CON_COL_SEIKYU_KIN, xIdx)
        xSql = xSql & ") "
        adoConn.CommandTimeout = CON_ORIGIN_TIMEOUT
        adoConn.Execute xSql
    Next
    
    afInsZTTOTAL = True
    Exit Function
    
    '☆☆☆　異常処理  ☆☆☆
Error_Proc:
    agErrFlg = 1
    xErrStr = Err.Description
    Call csErrorSet(xErrStr, agSysError(), "afInsZTTOTAL")
    'エラーログ出力と取込非対象配列へ格納
    Call csPutLog("afInsZTTOTAL", xErrStr & "【" & xKigyoCD & "】", agPosExeID)
    
    Call afinsErrCd(4, xKigyoCD, xTenpoCd, xEigyoYMD, xIdx + 1)
End Function


Function afGetDateFromYYYYMMDDHHMMSS(ByVal xstrDate)
'************************************************************************
'*  関数名　　: afGetDateFromYYYYMMDDHHMMSS()
'*  機能概要　: YYYYMMDDHHMMSS --> YYYY/MM/DD hh:mm:ss  へ変換
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: Rev 16.2.2 新規作成 by 藤本
'************************************************************************
    Dim xYear As String
    Dim xMonth As String
    Dim xDay As String
    Dim xHour As String
    Dim xMinutes As String
    Dim xSecond As String
    
    xYear = Mid(xstrDate, 1, 4)
    xMonth = Mid(xstrDate, 5, 2)
    xDay = Mid(xstrDate, 7, 2)
    xHour = Mid(xstrDate, 9, 2)
    xMinutes = Mid(xstrDate, 11, 2)
    xSecond = Mid(xstrDate, 13, 2)

    afGetDateFromYYYYMMDDHHMMSS = xYear & "/" & xMonth & "/" & xDay & " " & xHour & ":" & xMinutes & ":" & xSecond
End Function


Function afInsZTITEM()
'************************************************************************
'*  関数名　　: afInsZTITEM()
'*  機能概要　: Z_商品明細ﾄﾗﾝｻﾞｸｼｮﾝへのﾃﾞｰﾀｾｯﾄ
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: Rev 16.2.2 新規作成 by 藤本
'*            : Rev 17.9.12  【保守対応】0埋めされたレシートNoの明細が登録されない不具合修正 by 末永
'*            : Rev 19.10.30 No.19_038 売上の出金データ｛テックPOS（ST-98F）｝の税区分種別に自動的に「０」をセットしたい。(s-1010) by 吉村み
'************************************************************************
Const P_CON_COL_RECEIPT_NO = 0
Const P_CON_COL_SHORI_SYUBETSU1 = 2
Const P_CON_COL_SHORI_SYUBETSU2 = 3
Const P_CON_COL_SHOHIN_CODE = 4
Const P_CON_COL_MENU_NAME = 5
Const P_CON_COL_SURYO = 20
Const P_CON_COL_GOKEI_KIN = 22
Const P_CON_COL_SHOHIZEI_SYUBETSU = 26

Dim xErrStr As String

    afInsZTITEM = False
    On Error GoTo Error_Proc
    
    Dim xIdx As Long
    Dim xSql As String
    Dim xRowNum As Long
    Dim xArrData() As String
    Dim xstrKaikeiNichiji As String
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afInsZTITEM", "配列→Z_商品明細ﾄﾗﾝｻﾞｸｼｮﾝ　企業【" & xKigyoCD & "】店舗【" & xTenpoCd & "】売上日【" & xEigyoYMD & "】", agPosExeID, CInt(agLogFlg))
    
    For xIdx = 2 To UBound(agstrCsvData, 2)
    
        If xIdx = 0 Or agstrCsvData(P_CON_COL_RECEIPT_NO, xIdx) <> agstrCsvData(P_CON_COL_RECEIPT_NO, xIdx - 1) Then
            'ﾚｼｰﾄNoがブレイクするごとに会計日時をZ_TEC合計ﾄﾗﾝｻﾞｸｼｮﾝから持ってくる
            xstrKaikeiNichiji = afGetKaikeiNichiji(agstrCsvData(P_CON_COL_RECEIPT_NO, xIdx))
            '行番号をリセットする
            xRowNum = 1
        End If
        
        xSql = ""
        xSql = xSql & "INSERT "
        xSql = xSql & "INTO Z_TEC商品明細ﾄﾗﾝｻﾞｸｼｮﾝ ( "
        xSql = xSql & "  [企業CD] "
        xSql = xSql & "  , [営業日付] "
        xSql = xSql & "  , [店番] "
        xSql = xSql & "  , [ﾚｼｰﾄNo] "
        xSql = xSql & "  , [会計日時] "
        xSql = xSql & "  , [行番号] "
        xSql = xSql & "  , [処理種別1] "
        xSql = xSql & "  , [処理種別2] "
        xSql = xSql & "  , [商品コード] "
        xSql = xSql & "  , [ﾒﾆｭｰ名称] "
        xSql = xSql & "  , [数量] "
        xSql = xSql & "  , [合計金額] "
        xSql = xSql & "  , [消費税_種別] "
        xSql = xSql & ") "
        xSql = xSql & "VALUES ( "
        xSql = xSql & "    " & xKigyoCD
        xSql = xSql & "  , '" & xEigyoYMD & "'"
        xSql = xSql & "  , " & xTenpoCd
        xSql = xSql & "  , '" & agstrCsvData(P_CON_COL_RECEIPT_NO, xIdx) & "'"
        xSql = xSql & "  , '" & xstrKaikeiNichiji & "'"
        xSql = xSql & "  , " & xRowNum
        xSql = xSql & "  , " & agstrCsvData(P_CON_COL_SHORI_SYUBETSU1, xIdx)
        xSql = xSql & "  , " & agstrCsvData(P_CON_COL_SHORI_SYUBETSU2, xIdx)
        xSql = xSql & "  , " & agstrCsvData(P_CON_COL_SHOHIN_CODE, xIdx)
        xSql = xSql & "  , '" & agstrCsvData(P_CON_COL_MENU_NAME, xIdx) & "'"
        xSql = xSql & "  , " & agstrCsvData(P_CON_COL_SURYO, xIdx)
        xSql = xSql & "  , " & agstrCsvData(P_CON_COL_GOKEI_KIN, xIdx)
        xSql = xSql & "  , " & IIf(Replace(agstrCsvData(P_CON_COL_SHOHIZEI_SYUBETSU, xIdx), " ", "") = "", "0", agstrCsvData(P_CON_COL_SHOHIZEI_SYUBETSU, xIdx))
        xSql = xSql & ") "

        adoConn.CommandTimeout = CON_ORIGIN_TIMEOUT
        adoConn.Execute xSql
        xRowNum = xRowNum + 1
    Next
    
    afInsZTITEM = True
    Exit Function
    
    '☆☆☆　異常処理  ☆☆☆
Error_Proc:
    agErrFlg = 1
    xErrStr = Err.Description
    Call csErrorSet(xErrStr, agSysError(), "afInsZTITEM")
    'エラーログ出力と取込非対象配列へ格納
    Call csPutLog("afInsZTITEM", xErrStr & "【" & xKigyoCD & "】", agPosExeID)
    
    Call afinsErrCd(4, xKigyoCD, xTenpoCd, xEigyoYMD, xIdx + 1)
End Function

Function afGetKaikeiNichiji(ByVal vReceiptNo As String)
'************************************************************************
'*  関数名　　: afGetKaikeiNichiji()
'*  機能概要　: Z_TEC合計ﾄﾗﾝｻﾞｸｼｮﾝより、企業CD,店舗CD,営業日,ﾚｼｰﾄNoをキーにMINの会計日時を取得
'*  引数　　　: vReceiptNo : ﾚｼｰﾄNo
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: Rev 16.2.2 新規作成 by 藤本
'*            : Rev 17.9.12  【保守対応】0埋めされたレシートNoの明細が登録されない不具合修正 by 末永
'************************************************************************
Dim xSql As String
Dim xArrData() As String

    xSql = ""
    xSql = xSql & "SELECT MIN(会計日時) FROM Z_TEC合計ﾄﾗﾝｻﾞｸｼｮﾝ "
    xSql = xSql & "WHERE 企業CD = " & xKigyoCD
    xSql = xSql & "  AND 営業日付 = '" & xEigyoYMD & "'"
    xSql = xSql & "  AND 店番 = " & xTenpoCd
    xSql = xSql & "  AND ﾚｼｰﾄNo = '" & Trim(vReceiptNo) & "'"
    xSql = xSql & "  AND NOT EXISTS "
    xSql = xSql & "      ( SELECT * "
    xSql = xSql & "        FROM Z_TEC商品明細ﾄﾗﾝｻﾞｸｼｮﾝ "
    xSql = xSql & "        WHERE Z_TEC商品明細ﾄﾗﾝｻﾞｸｼｮﾝ.企業CD   = Z_TEC合計ﾄﾗﾝｻﾞｸｼｮﾝ.企業CD "
    xSql = xSql & "          AND Z_TEC商品明細ﾄﾗﾝｻﾞｸｼｮﾝ.営業日付 = Z_TEC合計ﾄﾗﾝｻﾞｸｼｮﾝ.営業日付 "
    xSql = xSql & "          AND Z_TEC商品明細ﾄﾗﾝｻﾞｸｼｮﾝ.店番     = Z_TEC合計ﾄﾗﾝｻﾞｸｼｮﾝ.店番 "
    xSql = xSql & "          AND Z_TEC商品明細ﾄﾗﾝｻﾞｸｼｮﾝ.ﾚｼｰﾄNo   = Z_TEC合計ﾄﾗﾝｻﾞｸｼｮﾝ.ﾚｼｰﾄNo "
    xSql = xSql & "          AND Z_TEC商品明細ﾄﾗﾝｻﾞｸｼｮﾝ.会計日時 = Z_TEC合計ﾄﾗﾝｻﾞｸｼｮﾝ.会計日時 "
    xSql = xSql & "      ) "
    xSql = xSql & "  AND Z_TEC合計ﾄﾗﾝｻﾞｸｼｮﾝ.取引種別 <> " & P_CON_COL_TORIHIKISYUBETSU_MIKAIKEI_ORDER

    Select Case cDaoSel2Mem(xSql, xArrData())
        Case SQL_SUCCESS
            afGetKaikeiNichiji = xArrData(0, 0)
        Case SQL_DATA_NONE
            afGetKaikeiNichiji = ""
        Case SQL_NG
            agstrDBError = Replace(dbErrDescription, "'", "")
            Call csErrorSet(agstrDBError, agSysError(), "afGetKaikeiNichiji")    'ASPITﾒｰﾙ設定
            Exit Function
    End Select
End Function


Function afInsZTTEND()
'************************************************************************
'*  関数名　　: afInsZTTEND()
'*  機能概要　: Z_TEC支払明細ﾄﾗﾝｻﾞｸｼｮﾝへのﾃﾞｰﾀｾｯﾄ
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: Rev 16.2.2 新規作成 by 藤本
'*            : Rev 17.9.12  【保守対応】0埋めされたレシートNoの明細が登録されない不具合修正 by 末永
'*            : Rev 19.10.30 No.19_038 売上の出金データ｛テックPOS（ST-98F）｝の税区分種別に自動的に「０」をセットしたい。(s-1010) by 吉村み
'************************************************************************
Const P_CON_COL_RECEIPT_NO = 0
Const P_CON_COL_MEDIA_SYUBETSU = 1
Const P_CON_COL_NEBIKI_WARIBIKI_SYUBETSU = 9
Const P_CON_COL_NEWARIBIKI_TAISHOGAKU = 14

Dim xErrStr As String

    afInsZTTEND = False
    On Error GoTo Error_Proc
    
    Dim xIdx As Long
    Dim xSql As String
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afInsZTTEND", "配列→Z_支払明細ﾄﾗﾝｻﾞｸｼｮﾝ　企業【" & xKigyoCD & "】店舗【" & xTenpoCd & "】売上日【" & xEigyoYMD & "】", agPosExeID, CInt(agLogFlg))
    
    For xIdx = 2 To UBound(agstrCsvData, 2)
        xSql = ""
        xSql = xSql & "INSERT "
        xSql = xSql & "INTO Z_TEC支払明細ﾄﾗﾝｻﾞｸｼｮﾝ ( "
        xSql = xSql & "  [企業CD] "
        xSql = xSql & "  , [営業日付] "
        xSql = xSql & "  , [店番] "
        xSql = xSql & "  , [ﾚｼｰﾄNo] "
        xSql = xSql & "  , [ﾒﾃﾞｨｱ種別] "
        xSql = xSql & "  , [値引・割引種別] "
        xSql = xSql & "  , [値割引対象額] "
        xSql = xSql & ") "
        xSql = xSql & "VALUES ( "
        xSql = xSql & "    " & xKigyoCD
        xSql = xSql & "  , '" & xEigyoYMD & "'"
        xSql = xSql & "  , " & xTenpoCd
        xSql = xSql & "  , '" & agstrCsvData(P_CON_COL_RECEIPT_NO, xIdx) & "'"
        xSql = xSql & "  , " & agstrCsvData(P_CON_COL_MEDIA_SYUBETSU, xIdx)
        If Trim(agstrCsvData(P_CON_COL_NEBIKI_WARIBIKI_SYUBETSU, xIdx)) <> "" Then
            xSql = xSql & "  , " & agstrCsvData(P_CON_COL_NEBIKI_WARIBIKI_SYUBETSU, xIdx)
        Else
            xSql = xSql & "  , 0 "
        End If
        xSql = xSql & "  , " & agstrCsvData(P_CON_COL_NEWARIBIKI_TAISHOGAKU, xIdx)
        xSql = xSql & ") "

        adoConn.CommandTimeout = CON_ORIGIN_TIMEOUT
        adoConn.Execute xSql
    Next
    
    afInsZTTEND = True
    Exit Function
    
    '☆☆☆　異常処理  ☆☆☆
Error_Proc:
    agErrFlg = 1
    xErrStr = Err.Description
    Call csErrorSet(xErrStr, agSysError(), "afInsZTTEND")
    'エラーログ出力と取込非対象配列へ格納
    Call csPutLog("afInsZTTEND", xErrStr & "【" & xKigyoCD & "】", agPosExeID)
    
    Call afinsErrCd(4, xKigyoCD, xTenpoCd, xEigyoYMD, xIdx + 1)
End Function

Function afInsZAUDIT()
'************************************************************************
'*  関数名　　: afInsZAUDIT()
'*  機能概要　: Z_TEC監査へのﾃﾞｰﾀｾｯﾄ
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: Rev 16.2.2 新規作成 by 藤本
'*            : Rev 17.9.12  【保守対応】0埋めされたレシートNoの明細が登録されない不具合修正 by 末永
'*            : Rev 19.10.30 No.19_038 売上の出金データ｛テックPOS（ST-98F）｝の税区分種別に自動的に「０」をセットしたい。(s-1010) by 吉村み
'************************************************************************
Const P_CON_COL_RECEIPT_NO = 2
Const P_CON_COL_KAIKEI_NICHIJI = 9
Const P_CON_COL_SHOHIN_CODE = 18
Const P_CON_COL_MENU_NAME = 19
Const P_CON_COL_SURYO = 23
Const P_CON_COL_TANKA = 22

Dim xErrStr As String

    afInsZAUDIT = False
    On Error GoTo Error_Proc
    
    Dim xIdx As Long
    Dim xSql As String
    Dim xRowNum As Long
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afInsZAUDIT", "配列→Z_TEC監査 企業【" & xKigyoCD & "】店舗【" & xTenpoCd & "】売上日【" & xEigyoYMD & "】", agPosExeID, CInt(agLogFlg))
    
    For xIdx = 2 To UBound(agstrCsvData, 2)
        If xIdx = 0 Or agstrCsvData(P_CON_COL_RECEIPT_NO, xIdx) <> agstrCsvData(P_CON_COL_RECEIPT_NO, xIdx - 1) Then
            '行番号をリセット
            xRowNum = 1
        End If
        
        xSql = ""
        xSql = xSql & "INSERT "
        xSql = xSql & "INTO Z_TEC監査 ( "
        xSql = xSql & "  [企業CD] "
        xSql = xSql & "  , [営業日付] "
        xSql = xSql & "  , [店番] "
        xSql = xSql & "  , [ﾚｼｰﾄNo] "
        xSql = xSql & "  , [会計日時] "
        xSql = xSql & "  , [行番号] "
        xSql = xSql & "  , [商品ｺｰﾄﾞ] "
        xSql = xSql & "  , [ﾒﾆｭｰ名称] "
        xSql = xSql & "  , [数量] "
        xSql = xSql & "  , [単価] "
        xSql = xSql & ") "
        xSql = xSql & "VALUES ( "
        xSql = xSql & "    " & xKigyoCD
        xSql = xSql & "  , '" & xEigyoYMD & "'"
        xSql = xSql & "  , " & xTenpoCd
        xSql = xSql & "  , '" & agstrCsvData(P_CON_COL_RECEIPT_NO, xIdx) & "'"
        '会計日時については、分単位までしか持っていないため、末尾に秒"00"を付与する
        xSql = xSql & "  , '" & afGetDateFromYYYYMMDDHHMMSS(agstrCsvData(P_CON_COL_KAIKEI_NICHIJI, xIdx) & "00") & "'"
        xSql = xSql & "  , " & xRowNum
        xSql = xSql & "  , " & agstrCsvData(P_CON_COL_SHOHIN_CODE, xIdx)
        xSql = xSql & "  , '" & agstrCsvData(P_CON_COL_MENU_NAME, xIdx) & "'"
        xSql = xSql & "  , " & agstrCsvData(P_CON_COL_SURYO, xIdx)
        xSql = xSql & "  , " & agstrCsvData(P_CON_COL_TANKA, xIdx)
        xSql = xSql & ") "

        adoConn.CommandTimeout = CON_ORIGIN_TIMEOUT
        adoConn.Execute xSql
        xRowNum = xRowNum + 1
    Next
    
    afInsZAUDIT = True
    Exit Function
    
    '☆☆☆　異常処理  ☆☆☆
Error_Proc:
    agErrFlg = 1
    xErrStr = Err.Description
    Call csErrorSet(xErrStr, agSysError(), "afInsZAUDIT")
    'エラーログ出力と取込非対象配列へ格納
    Call csPutLog("afInsZAUDIT", xErrStr & "【" & xKigyoCD & "】", agPosExeID)
    
    Call afinsErrCd(4, xKigyoCD, xTenpoCd, xEigyoYMD, xIdx + 1)
End Function


Function afInsZDEALER()
'************************************************************************
'*  関数名　　: afInsZDEALER()
'*  機能概要　: Z_TEC扱者集計へのﾃﾞｰﾀｾｯﾄ
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: Rev 16.2.2 新規作成 by 藤本
'*            : Rev 19.10.30 No.19_038 売上の出金データ｛テックPOS（ST-98F）｝の税区分種別に自動的に「０」をセットしたい。(s-1010) by 吉村み
'************************************************************************
Const P_CON_COL_ATSUKAISHA_NO = 0
Const P_CON_COL_JUGYOIN_CODE = 1
Const P_CON_COL_JUGYOIN_NAME = 2

Dim xErrStr As String

    afInsZDEALER = False
    On Error GoTo Error_Proc
    
    Dim xIdx As Long
    Dim xSql As String
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afInsZDEALER", "配列→Z_TEC扱者集計 企業【" & xKigyoCD & "】店舗【" & xTenpoCd & "】売上日【" & xEigyoYMD & "】", agPosExeID, CInt(agLogFlg))
    
    For xIdx = 2 To UBound(agstrCsvData, 2)
        xSql = ""
        xSql = xSql & "INSERT "
        xSql = xSql & "INTO Z_TEC扱者集計 ( "
        xSql = xSql & "  [企業CD] "
        xSql = xSql & "  , [営業日付] "
        xSql = xSql & "  , [店番] "
        xSql = xSql & "  , [扱者No] "
        xSql = xSql & "  , [従業員コード] "
        xSql = xSql & "  , [従業員氏名] "
        xSql = xSql & ") "
        xSql = xSql & "VALUES ( "
        xSql = xSql & "    " & xKigyoCD
        xSql = xSql & "  , '" & xEigyoYMD & "'"
        xSql = xSql & "  , " & xTenpoCd
        xSql = xSql & "  , " & agstrCsvData(P_CON_COL_ATSUKAISHA_NO, xIdx)
        xSql = xSql & "  , '" & agstrCsvData(P_CON_COL_JUGYOIN_CODE, xIdx) & "'"
        xSql = xSql & "  , '" & Trim(agstrCsvData(P_CON_COL_JUGYOIN_NAME, xIdx)) & "'"
        xSql = xSql & ") "

        adoConn.CommandTimeout = CON_ORIGIN_TIMEOUT
        adoConn.Execute xSql
    Next
    
    afInsZDEALER = True
    Exit Function
    
    '☆☆☆　異常処理  ☆☆☆
Error_Proc:
    agErrFlg = 1
    xErrStr = Err.Description
    Call csErrorSet(xErrStr, agSysError(), "afInsZDEALER")
    'エラーログ出力と取込非対象配列へ格納
    Call csPutLog("afInsZDEALER", xErrStr & "【" & xKigyoCD & "】", agPosExeID)
    
    Call afinsErrCd(4, xKigyoCD, xTenpoCd, xEigyoYMD, xIdx + 1)

End Function

Function afInsZFREE()
'************************************************************************
'*  関数名　　: afInsZFREE()
'*  機能概要　: Z_TEC日別時間別客層、Z_TEC日別客層へのﾃﾞｰﾀｾｯﾄ
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: Rev 17.3.15 TECPOS 客層別売上集信対応 新規作成 by 江崎
'*            : Rev 19.10.30 No.19_038 売上の出金データ｛テックPOS（ST-98F）｝の税区分種別に自動的に「０」をセットしたい。(s-1010) by 吉村み
'************************************************************************
Const P_CON_COL_FREE_KBN = 0                'フリー集計区分
Const P_CON_COL_FREE_CD = 1                 'フリーコード
Const P_CON_COL_JIKANTAI_START = 4          '時間帯開始時間
Const P_CON_COL_JIKANTAI_END = 5            '時間帯終了時間
Const P_CON_COL_URIAGE_KEI1 = 34            '売上計Ⅰ(内税抜き)金額
Const P_CON_COL_URIAGE_KEI2 = 36            '売上計Ⅱ(内税込み)金額
Const P_CON_COL_URIAGE_KEI3 = 38            '売上計Ⅲ(内税抜き)金額
Const P_CON_COL_URIAGE_KEI4 = 40            '売上計Ⅳ(内税込み)金額
Const P_CON_COL_URIAGE_KYAKUSU = 49         '売上客数
Const P_CON_COL_URIAGE_KUMISU = 50          '売上組数
Const P_CON_COL_SHOHIZEI_SOTO = 54          '消費税(外)

Dim xErrStr As String
Dim xEditTime As String                     '時間帯編集用
Dim xEditKingaku As Long                    '金額編集用
Dim xFleeShukeiKbn As Integer               'フリー集計区分
Dim xInsertFlg As Boolean                   '登録フラグ(True:登録/False:登録しない)

    afInsZFREE = False
    On Error GoTo Error_Proc
    
    Dim xIdx As Long
    Dim xSql As String
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afInsZDEALER", "配列→Z_TEC日別時間別客層 企業【" & xKigyoCD & "】店舗【" & xTenpoCd & "】売上日【" & xEigyoYMD & "】", agPosExeID, CInt(agLogFlg))
    
    For xIdx = 2 To UBound(agstrCsvData, 2)
        'ファイル取込判定
        xFleeShukeiKbn = CInt(Trim(agstrCsvData(P_CON_COL_FREE_KBN, xIdx)))
        xInsertFlg = False
        Select Case xFleeShukeiKbn
        Case 1
            If apintFleeShukeiKbn1 = P_CON_FLG_ON Then
                xInsertFlg = True
            End If
        Case 2
            If apintFleeShukeiKbn2 = P_CON_FLG_ON Then
                xInsertFlg = True
            End If
        Case 3
            If apintFleeShukeiKbn3 = P_CON_FLG_ON Then
                xInsertFlg = True
            End If
        End Select
        
        If xInsertFlg Then
            '時間帯の編集(01⇒00、31⇒30)
            xEditTime = CStr(Format(agstrCsvData(P_CON_COL_JIKANTAI_START, xIdx), "0000"))
            Select Case Right(xEditTime, 2)
                Case "01"
                    xEditTime = Left(xEditTime, 2) & "00"
                Case "31"
                    xEditTime = Left(xEditTime, 2) & "30"
            End Select
            xEditTime = Format(Left(xEditTime, 2) & ":" & Right(xEditTime, 2), "hh:mm")
            
            '金額の編集
            If apintKyakusoZeiFlg = P_CON_FLG_OFF Then
                '税込み
                If apintKyakusoNebikiFlg = P_CON_FLG_OFF Then
                    '値割引後
                    xEditKingaku = CLng(Trim(agstrCsvData(P_CON_COL_URIAGE_KEI4, xIdx))) + CLng(Trim(agstrCsvData(P_CON_COL_SHOHIZEI_SOTO, xIdx)))
                Else
                    '値割引前
                    xEditKingaku = CLng(Trim(agstrCsvData(P_CON_COL_URIAGE_KEI2, xIdx))) + CLng(Trim(agstrCsvData(P_CON_COL_SHOHIZEI_SOTO, xIdx)))
                End If
            Else
                '税抜き
                If apintKyakusoNebikiFlg = P_CON_FLG_OFF Then
                    '値割引後
                    xEditKingaku = CLng(Trim(agstrCsvData(P_CON_COL_URIAGE_KEI3, xIdx)))
                Else
                    '値割引前
                    xEditKingaku = CLng(Trim(agstrCsvData(P_CON_COL_URIAGE_KEI1, xIdx)))
                End If
            End If
        
            '開始時間<>終了時間の場合、登録処理を行う
            If CStr(Format(agstrCsvData(P_CON_COL_JIKANTAI_START, xIdx), "0000")) <> CStr(Format(agstrCsvData(P_CON_COL_JIKANTAI_END, xIdx), "0000")) Then
                xSql = ""
                xSql = xSql & "INSERT INTO "
                xSql = xSql & "  Z_TEC日別時間別客層 ( "
                xSql = xSql & "    [企業CD] "
                xSql = xSql & "  , [営業日付] "
                xSql = xSql & "  , [天候] "
                xSql = xSql & "  , [店NO] "
                xSql = xSql & "  , [REGNO] "
                xSql = xSql & "  , [日付] "
                xSql = xSql & "  , [時刻] "
                xSql = xSql & "  , [日計ZCT] "
                xSql = xSql & "  , [客層CD] "
                xSql = xSql & "  , [O組数] "
                xSql = xSql & "  , [O客数] "
                xSql = xSql & "  , [O金額] "
                xSql = xSql & "  , [S組数] "
                xSql = xSql & "  , [S客数] "
                xSql = xSql & "  , [S金額] "
                xSql = xSql & ") "
                xSql = xSql & "VALUES ( "
                xSql = xSql & "     " & xKigyoCD
                xSql = xSql & "  , '" & xEigyoYMD & "'"
                xSql = xSql & "  ,  " & pTenko
                xSql = xSql & "  ,  " & xTenpoCd
                xSql = xSql & "  ,  " & xPOSNo
                xSql = xSql & "  , '" & Format(xKoushinYMD, "yyyymmdd") & "'"
                xSql = xSql & "  , '" & xEditTime & "'"
                xSql = xSql & "  ,  " & xZct
                xSql = xSql & "  ,  " & agstrCsvData(P_CON_COL_FREE_CD, xIdx)
                xSql = xSql & "  ,  " & agstrCsvData(P_CON_COL_URIAGE_KUMISU, xIdx)             'O組数
                xSql = xSql & "  ,  " & agstrCsvData(P_CON_COL_URIAGE_KYAKUSU, xIdx)            'O客数
                xSql = xSql & "  ,  " & xEditKingaku                                            'O金額
                xSql = xSql & "  ,  " & agstrCsvData(P_CON_COL_URIAGE_KUMISU, xIdx)             'S組数
                xSql = xSql & "  ,  " & agstrCsvData(P_CON_COL_URIAGE_KYAKUSU, xIdx)            'S客数
                xSql = xSql & "  ,  " & xEditKingaku                                            'S金額
                xSql = xSql & ") "
        
                adoConn.CommandTimeout = CON_ORIGIN_TIMEOUT
                adoConn.Execute xSql
            End If
        End If
    Next
    
    'Z_日別客層FへのINSERT
    xSql = ""
    xSql = xSql & "INSERT INTO "
    xSql = xSql & "  [Z_TEC日別客層] ( "
    xSql = xSql & "    [企業CD] "
    xSql = xSql & "  , [営業日付] "
    xSql = xSql & "  , [天候] "
    xSql = xSql & "  , [店NO] "
    xSql = xSql & "  , [REGNO] "
    xSql = xSql & "  , [日付] "
    xSql = xSql & "  , [時刻] "
    xSql = xSql & "  , [日計ZCT] "
    xSql = xSql & "  , [客層CD] "
    xSql = xSql & "  , [組数] "
    xSql = xSql & "  , [客数] "
    xSql = xSql & "  , [金額] "
    xSql = xSql & ") "
    xSql = xSql & " SELECT "
    xSql = xSql & "    [企業CD] "
    xSql = xSql & "  , [営業日付] "
    xSql = xSql & "  , [天候] "
    xSql = xSql & "  , [店NO] "
    xSql = xSql & "  , [REGNO] "
    xSql = xSql & "  , [日付] "
    xSql = xSql & "  , '" & Format(xKoushinYMD, "hh:mm") & "'"
    xSql = xSql & "  , [日計ZCT] "
    xSql = xSql & "  , [客層CD] "
    '今はO、Sともに同じ値を入れているのでOのみを集計する
    xSql = xSql & "  , SUM([O組数]) AS 組数"
    xSql = xSql & "  , SUM([O客数]) AS 客数"
    xSql = xSql & "  , SUM([O金額]) AS 金額"
    xSql = xSql & " FROM"
    xSql = xSql & "  [Z_TEC日別時間別客層]"
    xSql = xSql & " GROUP BY"
    xSql = xSql & "    [企業CD]"
    xSql = xSql & "  , [営業日付] "
    xSql = xSql & "  , [天候] "
    xSql = xSql & "  , [店NO] "
    xSql = xSql & "  , [REGNO] "
    xSql = xSql & "  , [日付] "
    xSql = xSql & "  , [日計ZCT] "
    xSql = xSql & "  , [客層CD] "
    
    adoConn.CommandTimeout = CON_ORIGIN_TIMEOUT
    adoConn.Execute xSql
    
    afInsZFREE = True
    Exit Function
    
    '☆☆☆　異常処理  ☆☆☆
Error_Proc:
    agErrFlg = 1
    xErrStr = Err.Description
    Call csErrorSet(xErrStr, agSysError(), "afInsZFREE")
    'エラーログ出力と取込非対象配列へ格納
    Call csPutLog("afInsZFREE", xErrStr & "【" & xKigyoCD & "】", agPosExeID)
    
    Call afinsErrCd(4, xKigyoCD, xTenpoCd, xEigyoYMD, xIdx + 1)

End Function

' Add -S- Rev 13.3.21
Private Function afUpdWKCount() As Boolean
'************************************************************************
'*  関数名　　: afUpdWKCount()
'*  機能概要　: 客数・組数更新
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2013/03/21 Rev 13.3.21 新規作成（虎Corp.対応） by 福岡
'*  更新履歴　: Rev 13.7.25  取引種別が考慮されていなかったバグ対応　by 土井
'*  更新履歴　: Rev 13.9.2   虎コーポレーション要望対応　by 土井
'************************************************************************
    Dim i As Integer
    Dim xCnt As Integer
    Dim xErrStr As String       'エラー文言
    Dim xTemp As Variant

    Dim xS_HHMM         As String   '会計(精算)時間(HHMM)
    Dim xO_HHMM         As String   'ｵｰﾀﾞｰ時間(HHMM)
    
    Dim xCustomerSet    As Integer  '組数
    Dim xCustomerCnt    As Integer  '客数
    Dim xInSum          As Long     '店内飲食合計Ⅰ金額
    Dim xInTen          As Long     '店内飲食合計Ⅰ点数
    Dim xOutSum         As Long     'ﾃｲｸｱｳﾄ合計  Ⅰ金額
    Dim xOutTen         As Long     'ﾃｲｸｱｳﾄ合計  Ⅰ点数
    Dim xSaleSum        As Long     '店頭売上合計Ⅰ金額
    Dim xSaleTen        As Long     '店頭売上合計Ⅰ点数
    Dim xS_UpdColmnStr  As String   '項目更新SQL文字列 会計(精算)時間
    Dim xO_UpdColmnStr  As String   '項目更新SQL文字列 ｵｰﾀﾞｰ時間
    'Rev 13.9.2 add ↓↓
    Dim xTennaiKingaku As Long      '店内飲食金額
    Dim xTakeoutKingaku As Long     'テイクアウト金額
    Dim xSaleKingaku As Long        '店頭売上金額
    Dim xRecietNo As Currency       'レシートNO
    Dim xInOutKubun As Integer      'テイクアウト区分
    Dim xPlusMinusFlg As Integer    'マイナスフラグ
    Dim xTorikomiFlg As Integer     '取込フラグ
    
    afUpdWKCount = False

    '更新可能企業かﾁｪｯｸ
    If Not (afchkErrCd(1, xKigyoCD, xTenpoCd, xEigyoYMD)) Then
        Exit Function
    End If

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afUpdWKCount", "配列→Z_TEC時間別INOUT会計,Z_TEC時間別INOUTｵｰﾀﾞｰ(更新)　企業【" & xKigyoCD & "】店舗【" & xTenpoCd & "】売上日【" & xEigyoYMD & "】", agPosExeID, CInt(agLogFlg))

    On Error GoTo Error_Proc

    'Z_TEC時間別INOUT会計を開く
    dbSQL = " SELECT * FROM Z_TEC時間別INOUT会計 "
    dbSQL = dbSQL & " WHERE 企業CD = " & xKigyoCD
    dbSQL = dbSQL & "   AND 営業日付 = '" & xEigyoYMD & "'"
    dbSQL = dbSQL & "   AND 店NO = " & xTenpoCd
    dbSQL = dbSQL & "   AND REGNO = " & xPOSNo
    dbSQL = dbSQL & "   AND 日計ZCT = " & xZct
    xCnt = 0
    adoConn.CommandTimeout = CON_ORIGIN_TIMEOUT
    adoConn.Execute dbSQL, xCnt

    If xCnt <> 0 Then
    
        For i = 2 To UBound(agstrCsvData, 2)
        
            xS_HHMM = ""    '会計(精算)時間初期化
            xO_HHMM = ""    'ｵｰﾀﾞｰ時間初期化

            '会計(精算)時間のセット
            If Trim(agstrCsvData(16 - 1, i)) <> "" Then
                xS_HHMM = Mid(agstrCsvData(16 - 1, i), 9, 4)
            End If
            'ｵｰﾀﾞｰ時間のセット
            If Trim(agstrCsvData(13 - 1, i)) <> "" Then
                xO_HHMM = Mid(agstrCsvData(13 - 1, i), 9, 4)
            End If
            
            'Rev 13.7.25 edit
            xRecietNo = 0               'レシートNO
            'xCustomerSet = CInt(agstrCsvData(17 - 1, i))    '組数
            'xCustomerCnt = CInt(agstrCsvData(20 - 1, i))    '客数
            '取引種別に応じて組数客数をセットする
            Select Case CInt(agstrCsvData(1, i))    '取引種別
            Case 0, 33      '0：売上、33：返品取引VOID
                xCustomerSet = CInt(agstrCsvData(17 - 1, i))    '組数
                xCustomerCnt = CInt(agstrCsvData(20 - 1, i))    '客数
                'Rev 13.9.2  add
                If apintJikanbetuZeiFlg = 1 Then
                    '税抜
                    xTennaiKingaku = CLng(agstrCsvData(44 - 1, i))      '店内飲食合計Ⅰ金額
                    xTakeoutKingaku = CLng(agstrCsvData(56 - 1, i))     'テイクアウト合計Ⅰ金額
                    xSaleKingaku = CLng(agstrCsvData(80 - 1, i))        '店頭売上合計Ⅰ金額
                Else
                    '税込
                    xTennaiKingaku = CLng(agstrCsvData(46 - 1, i))      '店内飲食合計Ⅱ金額
                    xTakeoutKingaku = CLng(agstrCsvData(58 - 1, i))     'テイクアウト合計Ⅱ金額
                    xSaleKingaku = CLng(agstrCsvData(82 - 1, i))        '店頭売上合計Ⅱ金額
                End If
                xTennaiKingaku = xTennaiKingaku + xTakeoutKingaku + xSaleKingaku
                'Rev 13.9.2  end
                
                'Rev 13.9.2  add
                xRecietNo = CCur(agstrCsvData(1 - 1, i))    'レシートNO
                xPlusMinusFlg = 0                           'プラス
                xTorikomiFlg = 1                            '取込
                'Rev 13.9.2 end
                
            Case 30, 32     '30：VOID、32：返品登録
                xCustomerSet = -CInt(agstrCsvData(17 - 1, i))    '組数
                xCustomerCnt = -CInt(agstrCsvData(20 - 1, i))    '客数
                'Rev 13.9.2  add
                If apintJikanbetuZeiFlg = 1 Then
                    '税抜
                    xTennaiKingaku = -CLng(agstrCsvData(44 - 1, i))      '店内飲食合計Ⅰ金額
                    xTakeoutKingaku = -CLng(agstrCsvData(56 - 1, i))     'テイクアウト合計Ⅰ金額
                    xSaleKingaku = -CLng(agstrCsvData(80 - 1, i))        '店頭売上合計Ⅰ金額
                Else
                    '税込
                    xTennaiKingaku = -CLng(agstrCsvData(46 - 1, i))      '店内飲食合計Ⅱ金額
                    xTakeoutKingaku = -CLng(agstrCsvData(58 - 1, i))     'テイクアウト合計Ⅱ金額
                    xSaleKingaku = -CLng(agstrCsvData(82 - 1, i))        '店頭売上合計Ⅱ金額
                End If
                xTennaiKingaku = xTennaiKingaku + xTakeoutKingaku + xSaleKingaku
                'Rev 13.9.2  end
            
                'Rev 13.9.2  add
                xRecietNo = CCur(agstrCsvData(1 - 1, i))    'レシートNO
                xPlusMinusFlg = 1                           'マイナス
                xTorikomiFlg = 1                            '取込
                'Rev 13.9.2 end
            
            Case Else
                xCustomerSet = 0    '組数
                xCustomerCnt = 0    '客数
                'Rev 13.9.2  add
                xTennaiKingaku = 0      '店内飲食金額
                xTakeoutKingaku = 0     'テイクアウト金額
                xSaleKingaku = 0        '店頭売上金額
                'Rev 13.9.2  end
                        
            End Select
            'Rev 13.7.25 end
                            
                        
            xInSum = CLng(agstrCsvData(44 - 1, i))          '店内飲食合計Ⅰ金額
            xInTen = CLng(agstrCsvData(45 - 1, i))          '店内飲食合計Ⅰ点数
            xOutSum = CLng(agstrCsvData(56 - 1, i))         'ﾃｲｸｱｳﾄ合計  Ⅰ金額
            xOutTen = CLng(agstrCsvData(57 - 1, i))         'ﾃｲｸｱｳﾄ合計  Ⅰ点数
            xSaleSum = CLng(agstrCsvData(80 - 1, i))        '店頭売上合計Ⅰ金額
            xSaleTen = CLng(agstrCsvData(81 - 1, i))        '店頭売上合計Ⅰ点数
            
            xS_UpdColmnStr = ""
            If xS_HHMM <> "" Then
                If xInSum <> 0 Or xInTen <> 0 Then
                    xInOutKubun = 0 'IN
                    xS_UpdColmnStr = xS_UpdColmnStr & " SET 店内飲食点数組数 = "
                    xS_UpdColmnStr = xS_UpdColmnStr & "     CASE WHEN 時間帯開始 <= 時間帯終了 THEN "
                    xS_UpdColmnStr = xS_UpdColmnStr & "         CASE WHEN 時間帯開始 <= " & xS_HHMM & " AND 時間帯終了 >= " & xS_HHMM & " THEN "
                    xS_UpdColmnStr = xS_UpdColmnStr & "             店内飲食点数組数 + " & xCustomerSet
                    xS_UpdColmnStr = xS_UpdColmnStr & "         ELSE "
                    xS_UpdColmnStr = xS_UpdColmnStr & "             店内飲食点数組数 "
                    xS_UpdColmnStr = xS_UpdColmnStr & "         END "
                    xS_UpdColmnStr = xS_UpdColmnStr & "     ELSE "
                    xS_UpdColmnStr = xS_UpdColmnStr & "         CASE WHEN 時間帯開始 <= " & xS_HHMM & " OR 時間帯終了 >= " & xS_HHMM & " THEN "
                    xS_UpdColmnStr = xS_UpdColmnStr & "             店内飲食点数組数 + " & xCustomerSet
                    xS_UpdColmnStr = xS_UpdColmnStr & "         ELSE "
                    xS_UpdColmnStr = xS_UpdColmnStr & "             店内飲食点数組数 "
                    xS_UpdColmnStr = xS_UpdColmnStr & "         END "
                    xS_UpdColmnStr = xS_UpdColmnStr & "     END "
                    xS_UpdColmnStr = xS_UpdColmnStr & "   , 店内飲食客数     = "
                    xS_UpdColmnStr = xS_UpdColmnStr & "     CASE WHEN 時間帯開始 <= 時間帯終了 THEN "
                    xS_UpdColmnStr = xS_UpdColmnStr & "         CASE WHEN 時間帯開始 <= " & xS_HHMM & " AND 時間帯終了 >= " & xS_HHMM & " THEN "
                    xS_UpdColmnStr = xS_UpdColmnStr & "             店内飲食客数 + " & xCustomerCnt
                    xS_UpdColmnStr = xS_UpdColmnStr & "         ELSE "
                    xS_UpdColmnStr = xS_UpdColmnStr & "             店内飲食客数 "
                    xS_UpdColmnStr = xS_UpdColmnStr & "         END "
                    xS_UpdColmnStr = xS_UpdColmnStr & "     ELSE "
                    xS_UpdColmnStr = xS_UpdColmnStr & "         CASE WHEN 時間帯開始 <= " & xS_HHMM & " OR 時間帯終了 >= " & xS_HHMM & " THEN "
                    xS_UpdColmnStr = xS_UpdColmnStr & "             店内飲食客数 + " & xCustomerCnt
                    xS_UpdColmnStr = xS_UpdColmnStr & "         ELSE "
                    xS_UpdColmnStr = xS_UpdColmnStr & "             店内飲食客数 "
                    xS_UpdColmnStr = xS_UpdColmnStr & "         END "
                    xS_UpdColmnStr = xS_UpdColmnStr & "     END "
                    'Rev 13.9.2  add
                    xS_UpdColmnStr = xS_UpdColmnStr & "   , 店内飲食金額     = "
                    xS_UpdColmnStr = xS_UpdColmnStr & "     CASE WHEN 時間帯開始 <= 時間帯終了 THEN "
                    xS_UpdColmnStr = xS_UpdColmnStr & "         CASE WHEN 時間帯開始 <= " & xS_HHMM & " AND 時間帯終了 >= " & xS_HHMM & " THEN "
                    xS_UpdColmnStr = xS_UpdColmnStr & "             店内飲食金額 + " & xTennaiKingaku
                    xS_UpdColmnStr = xS_UpdColmnStr & "         ELSE "
                    xS_UpdColmnStr = xS_UpdColmnStr & "             店内飲食金額 "
                    xS_UpdColmnStr = xS_UpdColmnStr & "         END "
                    xS_UpdColmnStr = xS_UpdColmnStr & "     ELSE "
                    xS_UpdColmnStr = xS_UpdColmnStr & "         CASE WHEN 時間帯開始 <= " & xS_HHMM & " OR 時間帯終了 >= " & xS_HHMM & " THEN "
                    xS_UpdColmnStr = xS_UpdColmnStr & "             店内飲食金額 + " & xTennaiKingaku
                    xS_UpdColmnStr = xS_UpdColmnStr & "         ELSE "
                    xS_UpdColmnStr = xS_UpdColmnStr & "             店内飲食金額 "
                    xS_UpdColmnStr = xS_UpdColmnStr & "         END "
                    xS_UpdColmnStr = xS_UpdColmnStr & "     END "
                    'Rev 13.9.2  end
                
                ElseIf xOutSum <> 0 Or xOutTen <> 0 Then
                    xInOutKubun = 1 'OUT
                    xS_UpdColmnStr = xS_UpdColmnStr & " SET ﾃｲｸｱｳﾄ点数組数 = "
                    xS_UpdColmnStr = xS_UpdColmnStr & "     CASE WHEN 時間帯開始 <= 時間帯終了 THEN "
                    xS_UpdColmnStr = xS_UpdColmnStr & "         CASE WHEN 時間帯開始 <= " & xS_HHMM & " AND 時間帯終了 >= " & xS_HHMM & " THEN "
                    xS_UpdColmnStr = xS_UpdColmnStr & "             ﾃｲｸｱｳﾄ点数組数 + " & xCustomerSet
                    xS_UpdColmnStr = xS_UpdColmnStr & "         ELSE "
                    xS_UpdColmnStr = xS_UpdColmnStr & "             ﾃｲｸｱｳﾄ点数組数 "
                    xS_UpdColmnStr = xS_UpdColmnStr & "         END "
                    xS_UpdColmnStr = xS_UpdColmnStr & "     ELSE "
                    xS_UpdColmnStr = xS_UpdColmnStr & "         CASE WHEN 時間帯開始 <= " & xS_HHMM & " OR 時間帯終了 >= " & xS_HHMM & " THEN "
                    xS_UpdColmnStr = xS_UpdColmnStr & "             ﾃｲｸｱｳﾄ点数組数 + " & xCustomerSet
                    xS_UpdColmnStr = xS_UpdColmnStr & "         ELSE "
                    xS_UpdColmnStr = xS_UpdColmnStr & "             ﾃｲｸｱｳﾄ点数組数 "
                    xS_UpdColmnStr = xS_UpdColmnStr & "         END "
                    xS_UpdColmnStr = xS_UpdColmnStr & "     END "
                    xS_UpdColmnStr = xS_UpdColmnStr & "   , ﾃｲｸｱｳﾄ客数     = "
                    xS_UpdColmnStr = xS_UpdColmnStr & "     CASE WHEN 時間帯開始 <= 時間帯終了 THEN "
                    xS_UpdColmnStr = xS_UpdColmnStr & "         CASE WHEN 時間帯開始 <= " & xS_HHMM & " AND 時間帯終了 >= " & xS_HHMM & " THEN "
                    xS_UpdColmnStr = xS_UpdColmnStr & "             ﾃｲｸｱｳﾄ客数 + " & xCustomerCnt
                    xS_UpdColmnStr = xS_UpdColmnStr & "         ELSE "
                    xS_UpdColmnStr = xS_UpdColmnStr & "             ﾃｲｸｱｳﾄ客数 "
                    xS_UpdColmnStr = xS_UpdColmnStr & "         END "
                    xS_UpdColmnStr = xS_UpdColmnStr & "     ELSE "
                    xS_UpdColmnStr = xS_UpdColmnStr & "         CASE WHEN 時間帯開始 <= " & xS_HHMM & " OR 時間帯終了 >= " & xS_HHMM & " THEN "
                    xS_UpdColmnStr = xS_UpdColmnStr & "             ﾃｲｸｱｳﾄ客数 + " & xCustomerCnt
                    xS_UpdColmnStr = xS_UpdColmnStr & "         ELSE "
                    xS_UpdColmnStr = xS_UpdColmnStr & "             ﾃｲｸｱｳﾄ客数 "
                    xS_UpdColmnStr = xS_UpdColmnStr & "         END "
                    xS_UpdColmnStr = xS_UpdColmnStr & "     END "
                    'Rev 13.9.2  add
                    xS_UpdColmnStr = xS_UpdColmnStr & "   , ﾃｲｸｱｳﾄ金額     = "
                    xS_UpdColmnStr = xS_UpdColmnStr & "     CASE WHEN 時間帯開始 <= 時間帯終了 THEN "
                    xS_UpdColmnStr = xS_UpdColmnStr & "         CASE WHEN 時間帯開始 <= " & xS_HHMM & " AND 時間帯終了 >= " & xS_HHMM & " THEN "
                    xS_UpdColmnStr = xS_UpdColmnStr & "             ﾃｲｸｱｳﾄ金額 + " & xTakeoutKingaku
                    xS_UpdColmnStr = xS_UpdColmnStr & "         ELSE "
                    xS_UpdColmnStr = xS_UpdColmnStr & "             ﾃｲｸｱｳﾄ金額 "
                    xS_UpdColmnStr = xS_UpdColmnStr & "         END "
                    xS_UpdColmnStr = xS_UpdColmnStr & "     ELSE "
                    xS_UpdColmnStr = xS_UpdColmnStr & "         CASE WHEN 時間帯開始 <= " & xS_HHMM & " OR 時間帯終了 >= " & xS_HHMM & " THEN "
                    xS_UpdColmnStr = xS_UpdColmnStr & "             ﾃｲｸｱｳﾄ金額 + " & xTakeoutKingaku
                    xS_UpdColmnStr = xS_UpdColmnStr & "         ELSE "
                    xS_UpdColmnStr = xS_UpdColmnStr & "             ﾃｲｸｱｳﾄ金額 "
                    xS_UpdColmnStr = xS_UpdColmnStr & "         END "
                    xS_UpdColmnStr = xS_UpdColmnStr & "     END "
                    'Rev 13.9.2  end
                    
                ElseIf xSaleSum <> 0 Or xSaleTen <> 0 Then
                    xS_UpdColmnStr = xS_UpdColmnStr & " SET 店頭売上点数組数 = "
                    xS_UpdColmnStr = xS_UpdColmnStr & "     CASE WHEN 時間帯開始 <= 時間帯終了 THEN "
                    xS_UpdColmnStr = xS_UpdColmnStr & "         CASE WHEN 時間帯開始 <= " & xS_HHMM & " AND 時間帯終了 >= " & xS_HHMM & " THEN "
                    xS_UpdColmnStr = xS_UpdColmnStr & "             店頭売上点数組数 + " & xCustomerSet
                    xS_UpdColmnStr = xS_UpdColmnStr & "         ELSE "
                    xS_UpdColmnStr = xS_UpdColmnStr & "             店頭売上点数組数 "
                    xS_UpdColmnStr = xS_UpdColmnStr & "         END "
                    xS_UpdColmnStr = xS_UpdColmnStr & "     ELSE "
                    xS_UpdColmnStr = xS_UpdColmnStr & "         CASE WHEN 時間帯開始 <= " & xS_HHMM & " OR 時間帯終了 >= " & xS_HHMM & " THEN "
                    xS_UpdColmnStr = xS_UpdColmnStr & "             店頭売上点数組数 + " & xCustomerSet
                    xS_UpdColmnStr = xS_UpdColmnStr & "         ELSE "
                    xS_UpdColmnStr = xS_UpdColmnStr & "             店頭売上点数組数 "
                    xS_UpdColmnStr = xS_UpdColmnStr & "         END "
                    xS_UpdColmnStr = xS_UpdColmnStr & "     END "
                    xS_UpdColmnStr = xS_UpdColmnStr & "   , 店頭売上客数     = "
                    xS_UpdColmnStr = xS_UpdColmnStr & "     CASE WHEN 時間帯開始 <= 時間帯終了 THEN "
                    xS_UpdColmnStr = xS_UpdColmnStr & "         CASE WHEN 時間帯開始 <= " & xS_HHMM & " AND 時間帯終了 >= " & xS_HHMM & " THEN "
                    xS_UpdColmnStr = xS_UpdColmnStr & "             店頭売上客数 + " & xCustomerCnt
                    xS_UpdColmnStr = xS_UpdColmnStr & "         ELSE "
                    xS_UpdColmnStr = xS_UpdColmnStr & "             店頭売上客数 "
                    xS_UpdColmnStr = xS_UpdColmnStr & "         END "
                    xS_UpdColmnStr = xS_UpdColmnStr & "     ELSE "
                    xS_UpdColmnStr = xS_UpdColmnStr & "         CASE WHEN 時間帯開始 <= " & xS_HHMM & " OR 時間帯終了 >= " & xS_HHMM & " THEN "
                    xS_UpdColmnStr = xS_UpdColmnStr & "             店頭売上客数 + " & xCustomerCnt
                    xS_UpdColmnStr = xS_UpdColmnStr & "         ELSE "
                    xS_UpdColmnStr = xS_UpdColmnStr & "             店頭売上客数 "
                    xS_UpdColmnStr = xS_UpdColmnStr & "         END "
                    xS_UpdColmnStr = xS_UpdColmnStr & "     END "
                    'Rev 13.9.2  add
                    xS_UpdColmnStr = xS_UpdColmnStr & "   , 店頭売上金額     = "
                    xS_UpdColmnStr = xS_UpdColmnStr & "     CASE WHEN 時間帯開始 <= 時間帯終了 THEN "
                    xS_UpdColmnStr = xS_UpdColmnStr & "         CASE WHEN 時間帯開始 <= " & xS_HHMM & " AND 時間帯終了 >= " & xS_HHMM & " THEN "
                    xS_UpdColmnStr = xS_UpdColmnStr & "             店頭売上金額 + " & xSaleKingaku
                    xS_UpdColmnStr = xS_UpdColmnStr & "         ELSE "
                    xS_UpdColmnStr = xS_UpdColmnStr & "             店頭売上金額 "
                    xS_UpdColmnStr = xS_UpdColmnStr & "         END "
                    xS_UpdColmnStr = xS_UpdColmnStr & "     ELSE "
                    xS_UpdColmnStr = xS_UpdColmnStr & "         CASE WHEN 時間帯開始 <= " & xS_HHMM & " OR 時間帯終了 >= " & xS_HHMM & " THEN "
                    xS_UpdColmnStr = xS_UpdColmnStr & "             店頭売上金額 + " & xSaleKingaku
                    xS_UpdColmnStr = xS_UpdColmnStr & "         ELSE "
                    xS_UpdColmnStr = xS_UpdColmnStr & "             店頭売上金額 "
                    xS_UpdColmnStr = xS_UpdColmnStr & "         END "
                    xS_UpdColmnStr = xS_UpdColmnStr & "     END "
                    'Rev 13.9.2  end
                End If
            End If
                   
            xO_UpdColmnStr = ""
            If xO_HHMM <> "" Then
                If xInSum <> 0 Or xInTen <> 0 Then
                    xO_UpdColmnStr = xO_UpdColmnStr & " SET 店内飲食点数組数 = "
                    xO_UpdColmnStr = xO_UpdColmnStr & "     CASE WHEN 時間帯開始 <= 時間帯終了 THEN "
                    xO_UpdColmnStr = xO_UpdColmnStr & "         CASE WHEN 時間帯開始 <= " & xO_HHMM & " AND 時間帯終了 >= " & xO_HHMM & " THEN "
                    xO_UpdColmnStr = xO_UpdColmnStr & "             店内飲食点数組数 + " & xCustomerSet
                    xO_UpdColmnStr = xO_UpdColmnStr & "         ELSE "
                    xO_UpdColmnStr = xO_UpdColmnStr & "             店内飲食点数組数 "
                    xO_UpdColmnStr = xO_UpdColmnStr & "         END "
                    xO_UpdColmnStr = xO_UpdColmnStr & "     ELSE "
                    xO_UpdColmnStr = xO_UpdColmnStr & "         CASE WHEN 時間帯開始 <= " & xO_HHMM & " OR 時間帯終了 >= " & xO_HHMM & " THEN "
                    xO_UpdColmnStr = xO_UpdColmnStr & "             店内飲食点数組数 + " & xCustomerSet
                    xO_UpdColmnStr = xO_UpdColmnStr & "         ELSE "
                    xO_UpdColmnStr = xO_UpdColmnStr & "             店内飲食点数組数 "
                    xO_UpdColmnStr = xO_UpdColmnStr & "         END "
                    xO_UpdColmnStr = xO_UpdColmnStr & "     END "
                    xO_UpdColmnStr = xO_UpdColmnStr & "   , 店内飲食客数     = "
                    xO_UpdColmnStr = xO_UpdColmnStr & "     CASE WHEN 時間帯開始 <= 時間帯終了 THEN "
                    xO_UpdColmnStr = xO_UpdColmnStr & "         CASE WHEN 時間帯開始 <= " & xO_HHMM & " AND 時間帯終了 >= " & xO_HHMM & " THEN "
                    xO_UpdColmnStr = xO_UpdColmnStr & "             店内飲食客数 + " & xCustomerCnt
                    xO_UpdColmnStr = xO_UpdColmnStr & "         ELSE "
                    xO_UpdColmnStr = xO_UpdColmnStr & "             店内飲食客数 "
                    xO_UpdColmnStr = xO_UpdColmnStr & "         END "
                    xO_UpdColmnStr = xO_UpdColmnStr & "     ELSE "
                    xO_UpdColmnStr = xO_UpdColmnStr & "         CASE WHEN 時間帯開始 <= " & xO_HHMM & " OR 時間帯終了 >= " & xO_HHMM & " THEN "
                    xO_UpdColmnStr = xO_UpdColmnStr & "             店内飲食客数 + " & xCustomerCnt
                    xO_UpdColmnStr = xO_UpdColmnStr & "         ELSE "
                    xO_UpdColmnStr = xO_UpdColmnStr & "             店内飲食客数 "
                    xO_UpdColmnStr = xO_UpdColmnStr & "         END "
                    xO_UpdColmnStr = xO_UpdColmnStr & "     END "
                    'Rev 13.9.2  add
                    xO_UpdColmnStr = xO_UpdColmnStr & "   , 店内飲食金額     = "
                    xO_UpdColmnStr = xO_UpdColmnStr & "     CASE WHEN 時間帯開始 <= 時間帯終了 THEN "
                    xO_UpdColmnStr = xO_UpdColmnStr & "         CASE WHEN 時間帯開始 <= " & xO_HHMM & " AND 時間帯終了 >= " & xO_HHMM & " THEN "
                    xO_UpdColmnStr = xO_UpdColmnStr & "             店内飲食金額 + " & xTennaiKingaku
                    xO_UpdColmnStr = xO_UpdColmnStr & "         ELSE "
                    xO_UpdColmnStr = xO_UpdColmnStr & "             店内飲食金額 "
                    xO_UpdColmnStr = xO_UpdColmnStr & "         END "
                    xO_UpdColmnStr = xO_UpdColmnStr & "     ELSE "
                    xO_UpdColmnStr = xO_UpdColmnStr & "         CASE WHEN 時間帯開始 <= " & xO_HHMM & " OR 時間帯終了 >= " & xO_HHMM & " THEN "
                    xO_UpdColmnStr = xO_UpdColmnStr & "             店内飲食金額 + " & xTennaiKingaku
                    xO_UpdColmnStr = xO_UpdColmnStr & "         ELSE "
                    xO_UpdColmnStr = xO_UpdColmnStr & "             店内飲食金額 "
                    xO_UpdColmnStr = xO_UpdColmnStr & "         END "
                    xO_UpdColmnStr = xO_UpdColmnStr & "     END "
                    'Rev 13.9.2  end
                
                ElseIf xOutSum <> 0 Or xOutTen <> 0 Then
                    xO_UpdColmnStr = xO_UpdColmnStr & " SET ﾃｲｸｱｳﾄ点数組数 = "
                    xO_UpdColmnStr = xO_UpdColmnStr & "     CASE WHEN 時間帯開始 <= 時間帯終了 THEN "
                    xO_UpdColmnStr = xO_UpdColmnStr & "         CASE WHEN 時間帯開始 <= " & xO_HHMM & " AND 時間帯終了 >= " & xO_HHMM & " THEN "
                    xO_UpdColmnStr = xO_UpdColmnStr & "             ﾃｲｸｱｳﾄ点数組数 + " & xCustomerSet
                    xO_UpdColmnStr = xO_UpdColmnStr & "         ELSE "
                    xO_UpdColmnStr = xO_UpdColmnStr & "             ﾃｲｸｱｳﾄ点数組数 "
                    xO_UpdColmnStr = xO_UpdColmnStr & "         END "
                    xO_UpdColmnStr = xO_UpdColmnStr & "     ELSE "
                    xO_UpdColmnStr = xO_UpdColmnStr & "         CASE WHEN 時間帯開始 <= " & xO_HHMM & " OR 時間帯終了 >= " & xO_HHMM & " THEN "
                    xO_UpdColmnStr = xO_UpdColmnStr & "             ﾃｲｸｱｳﾄ点数組数 + " & xCustomerSet
                    xO_UpdColmnStr = xO_UpdColmnStr & "         ELSE "
                    xO_UpdColmnStr = xO_UpdColmnStr & "             ﾃｲｸｱｳﾄ点数組数 "
                    xO_UpdColmnStr = xO_UpdColmnStr & "         END "
                    xO_UpdColmnStr = xO_UpdColmnStr & "     END "
                    xO_UpdColmnStr = xO_UpdColmnStr & "   , ﾃｲｸｱｳﾄ客数     = "
                    xO_UpdColmnStr = xO_UpdColmnStr & "     CASE WHEN 時間帯開始 <= 時間帯終了 THEN "
                    xO_UpdColmnStr = xO_UpdColmnStr & "         CASE WHEN 時間帯開始 <= " & xO_HHMM & " AND 時間帯終了 >= " & xO_HHMM & " THEN "
                    xO_UpdColmnStr = xO_UpdColmnStr & "             ﾃｲｸｱｳﾄ客数 + " & xCustomerCnt
                    xO_UpdColmnStr = xO_UpdColmnStr & "         ELSE "
                    xO_UpdColmnStr = xO_UpdColmnStr & "             ﾃｲｸｱｳﾄ客数 "
                    xO_UpdColmnStr = xO_UpdColmnStr & "         END "
                    xO_UpdColmnStr = xO_UpdColmnStr & "     ELSE "
                    xO_UpdColmnStr = xO_UpdColmnStr & "         CASE WHEN 時間帯開始 <= " & xO_HHMM & " OR 時間帯終了 >= " & xO_HHMM & " THEN "
                    xO_UpdColmnStr = xO_UpdColmnStr & "             ﾃｲｸｱｳﾄ客数 + " & xCustomerCnt
                    xO_UpdColmnStr = xO_UpdColmnStr & "         ELSE "
                    xO_UpdColmnStr = xO_UpdColmnStr & "             ﾃｲｸｱｳﾄ客数 "
                    xO_UpdColmnStr = xO_UpdColmnStr & "         END "
                    xO_UpdColmnStr = xO_UpdColmnStr & "     END "
                    'Rev 13.9.2  add
                    xO_UpdColmnStr = xO_UpdColmnStr & "   , ﾃｲｸｱｳﾄ金額     = "
                    xO_UpdColmnStr = xO_UpdColmnStr & "     CASE WHEN 時間帯開始 <= 時間帯終了 THEN "
                    xO_UpdColmnStr = xO_UpdColmnStr & "         CASE WHEN 時間帯開始 <= " & xO_HHMM & " AND 時間帯終了 >= " & xO_HHMM & " THEN "
                    xO_UpdColmnStr = xO_UpdColmnStr & "             ﾃｲｸｱｳﾄ金額 + " & xTakeoutKingaku
                    xO_UpdColmnStr = xO_UpdColmnStr & "         ELSE "
                    xO_UpdColmnStr = xO_UpdColmnStr & "             ﾃｲｸｱｳﾄ金額 "
                    xO_UpdColmnStr = xO_UpdColmnStr & "         END "
                    xO_UpdColmnStr = xO_UpdColmnStr & "     ELSE "
                    xO_UpdColmnStr = xO_UpdColmnStr & "         CASE WHEN 時間帯開始 <= " & xO_HHMM & " OR 時間帯終了 >= " & xO_HHMM & " THEN "
                    xO_UpdColmnStr = xO_UpdColmnStr & "             ﾃｲｸｱｳﾄ金額 + " & xTakeoutKingaku
                    xO_UpdColmnStr = xO_UpdColmnStr & "         ELSE "
                    xO_UpdColmnStr = xO_UpdColmnStr & "             ﾃｲｸｱｳﾄ金額 "
                    xO_UpdColmnStr = xO_UpdColmnStr & "         END "
                    xO_UpdColmnStr = xO_UpdColmnStr & "     END "
                    'Rev 13.9.2  end
                
                ElseIf xSaleSum <> 0 Or xSaleTen <> 0 Then
                    xInOutKubun = 1 'OUT
                    xO_UpdColmnStr = xO_UpdColmnStr & " SET 店頭売上点数組数 = "
                    xO_UpdColmnStr = xO_UpdColmnStr & "     CASE WHEN 時間帯開始 <= 時間帯終了 THEN "
                    xO_UpdColmnStr = xO_UpdColmnStr & "         CASE WHEN 時間帯開始 <= " & xO_HHMM & " AND 時間帯終了 >= " & xO_HHMM & " THEN "
                    xO_UpdColmnStr = xO_UpdColmnStr & "             店頭売上点数組数 + " & xCustomerSet
                    xO_UpdColmnStr = xO_UpdColmnStr & "         ELSE "
                    xO_UpdColmnStr = xO_UpdColmnStr & "             店頭売上点数組数 "
                    xO_UpdColmnStr = xO_UpdColmnStr & "         END "
                    xO_UpdColmnStr = xO_UpdColmnStr & "     ELSE "
                    xO_UpdColmnStr = xO_UpdColmnStr & "         CASE WHEN 時間帯開始 <= " & xO_HHMM & " OR 時間帯終了 >= " & xO_HHMM & " THEN "
                    xO_UpdColmnStr = xO_UpdColmnStr & "             店頭売上点数組数 + " & xCustomerSet
                    xO_UpdColmnStr = xO_UpdColmnStr & "         ELSE "
                    xO_UpdColmnStr = xO_UpdColmnStr & "             店頭売上点数組数 "
                    xO_UpdColmnStr = xO_UpdColmnStr & "         END "
                    xO_UpdColmnStr = xO_UpdColmnStr & "     END "
                    xO_UpdColmnStr = xO_UpdColmnStr & "   , 店頭売上客数     = "
                    xO_UpdColmnStr = xO_UpdColmnStr & "     CASE WHEN 時間帯開始 <= 時間帯終了 THEN "
                    xO_UpdColmnStr = xO_UpdColmnStr & "         CASE WHEN 時間帯開始 <= " & xO_HHMM & " AND 時間帯終了 >= " & xO_HHMM & " THEN "
                    xO_UpdColmnStr = xO_UpdColmnStr & "             店頭売上客数 + " & xCustomerCnt
                    xO_UpdColmnStr = xO_UpdColmnStr & "         ELSE "
                    xO_UpdColmnStr = xO_UpdColmnStr & "             店頭売上客数 "
                    xO_UpdColmnStr = xO_UpdColmnStr & "         END "
                    xO_UpdColmnStr = xO_UpdColmnStr & "     ELSE "
                    xO_UpdColmnStr = xO_UpdColmnStr & "         CASE WHEN 時間帯開始 <= " & xO_HHMM & " OR 時間帯終了 >= " & xO_HHMM & " THEN "
                    xO_UpdColmnStr = xO_UpdColmnStr & "             店頭売上客数 + " & xCustomerCnt
                    xO_UpdColmnStr = xO_UpdColmnStr & "         ELSE "
                    xO_UpdColmnStr = xO_UpdColmnStr & "             店頭売上客数 "
                    xO_UpdColmnStr = xO_UpdColmnStr & "         END "
                    xO_UpdColmnStr = xO_UpdColmnStr & "     END "
                    'Rev 13.9.2  add
                    xO_UpdColmnStr = xO_UpdColmnStr & "   , 店頭売上金額     = "
                    xO_UpdColmnStr = xO_UpdColmnStr & "     CASE WHEN 時間帯開始 <= 時間帯終了 THEN "
                    xO_UpdColmnStr = xO_UpdColmnStr & "         CASE WHEN 時間帯開始 <= " & xO_HHMM & " AND 時間帯終了 >= " & xO_HHMM & " THEN "
                    xO_UpdColmnStr = xO_UpdColmnStr & "             店頭売上金額 + " & xSaleKingaku
                    xO_UpdColmnStr = xO_UpdColmnStr & "         ELSE "
                    xO_UpdColmnStr = xO_UpdColmnStr & "             店頭売上金額 "
                    xO_UpdColmnStr = xO_UpdColmnStr & "         END "
                    xO_UpdColmnStr = xO_UpdColmnStr & "     ELSE "
                    xO_UpdColmnStr = xO_UpdColmnStr & "         CASE WHEN 時間帯開始 <= " & xO_HHMM & " OR 時間帯終了 >= " & xO_HHMM & " THEN "
                    xO_UpdColmnStr = xO_UpdColmnStr & "             店頭売上金額 + " & xSaleKingaku
                    xO_UpdColmnStr = xO_UpdColmnStr & "         ELSE "
                    xO_UpdColmnStr = xO_UpdColmnStr & "             店頭売上金額 "
                    xO_UpdColmnStr = xO_UpdColmnStr & "         END "
                    xO_UpdColmnStr = xO_UpdColmnStr & "     END "
                    'Rev 13.9.2  end
                End If
            End If
                   
            If xS_UpdColmnStr <> "" Then
                If cDaoGetData("Z_TEC時間別INOUT会計", "企業CD", "企業CD=" & xKigyoCD & " AND 店NO=" & xTenpoCd & " AND 営業日付 = '" & xEigyoYMD & "' AND 日計ZCT=" & xZct, xTemp) = True Then
                    dbSQL = "UPDATE Z_TEC時間別INOUT会計 "
                    dbSQL = dbSQL & xS_UpdColmnStr
                    dbSQL = dbSQL & " WHERE 企業CD = " & xKigyoCD
                    dbSQL = dbSQL & "   AND 店NO = " & xTenpoCd
                    dbSQL = dbSQL & "   AND 営業日付 = '" & xEigyoYMD & "'"
                    dbSQL = dbSQL & "   AND REGNO = " & xPOSNo
                    dbSQL = dbSQL & "   AND 日計ZCT = " & xZct

                    adoConn.CommandTimeout = CON_ORIGIN_TIMEOUT
                    adoConn.Execute dbSQL
                End If
            End If
            If xO_UpdColmnStr <> "" Then
                If cDaoGetData("Z_TEC時間別INOUTｵｰﾀﾞｰ", "企業CD", "企業CD=" & xKigyoCD & " AND 店NO=" & xTenpoCd & " AND 営業日付 = '" & xEigyoYMD & "' AND 日計ZCT=" & xZct, xTemp) = True Then
                    dbSQL = "UPDATE Z_TEC時間別INOUTｵｰﾀﾞｰ "
                    dbSQL = dbSQL & xO_UpdColmnStr
                    dbSQL = dbSQL & " WHERE 企業CD = " & xKigyoCD
                    dbSQL = dbSQL & "   AND 店NO = " & xTenpoCd
                    dbSQL = dbSQL & "   AND 営業日付 = '" & xEigyoYMD & "'"
                    dbSQL = dbSQL & "   AND REGNO = " & xPOSNo
                    dbSQL = dbSQL & "   AND 日計ZCT = " & xZct

                    adoConn.CommandTimeout = CON_ORIGIN_TIMEOUT
                    adoConn.Execute dbSQL
                End If
            End If
            
            'Rev 13.9.2 add Z_TECレシート情報への登録
            If xRecietNo <> 0 Then
                dbSQL = "INSERT INTO Z_TECﾚｼｰﾄ情報 ("
                dbSQL = dbSQL & " 企業CD, 営業日付, 店NO, REGNO, 日計ZCT, ﾚｼｰﾄNO"
                dbSQL = dbSQL & ", ﾃｲｸｱｳﾄ区分, 時間, ﾏｲﾅｽﾌﾗｸﾞ, 取込ﾌﾗｸﾞ) "
                dbSQL = dbSQL & " VALUES("
                dbSQL = dbSQL & xKigyoCD
                dbSQL = dbSQL & ", '" & xEigyoYMD & "'"
                dbSQL = dbSQL & ", " & xTenpoCd
                dbSQL = dbSQL & ", " & xPOSNo
                dbSQL = dbSQL & ", " & xZct
                dbSQL = dbSQL & ", " & xRecietNo
                dbSQL = dbSQL & ", " & xInOutKubun
                dbSQL = dbSQL & ", '" & xS_HHMM & "'"
                dbSQL = dbSQL & ", " & xPlusMinusFlg
                dbSQL = dbSQL & ", " & xTorikomiFlg & ")"
                adoConn.CommandTimeout = CON_ORIGIN_TIMEOUT
                adoConn.Execute dbSQL
            End If
            'Rev 13.9.2 end
            
        Next i
    End If
    
    afUpdWKCount = True
    Exit Function
'☆☆☆　異常処理  ☆☆☆
Error_Proc:
    agErrFlg = 1
    xErrStr = Err.Description
    Call csErrorSet(xErrStr, agSysError(), "afUpdWKCount")
    'エラーログ出力と取込非対象配列へ格納
    Call csPutLog("afUpdWKCount", xErrStr & "【" & xKigyoCD & "】", agPosExeID)
    
    Call afinsErrCd(4, xKigyoCD, xTenpoCd, xEigyoYMD, aplngGyo)
End Function
' Add -E- Rev 13.3.21


Private Function afInsTranMenu() As Boolean
'************************************************************************
'*  関数名　　: afInsTranMenu()
'*  機能概要　: TITEMからINOUTメニューデータを登録
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: Rev 13.9.2 新規作成 by 土井
'*            : 2016/09/29 Rev 16.9.29  No.16_012 POS取込エラー時対応改善 商品ｺｰﾄﾞのClngを外す by 江崎
'*            : Rev 19.10.30 No.19_038 売上の出金データ｛テックPOS（ST-98F）｝の税区分種別に自動的に「０」をセットしたい。(s-1010) by 吉村み
'************************************************************************
    Dim i As Integer
    Dim xErrStr As String

    afInsTranMenu = False

    '更新可能企業かﾁｪｯｸ
    If Not (afchkErrCd(1, xKigyoCD, xTenpoCd, xEigyoYMD)) Then
        Exit Function
    End If

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afInsTranMenu", "配列→Z_ﾒﾆｭｰﾄﾗﾝ情報　企業【" & xKigyoCD & "】店舗【" & xTenpoCd & "】売上日【" & xEigyoYMD & "】", agPosExeID, CInt(agLogFlg))

    On Error GoTo Error_Proc

    'TITEMデータをZ_ﾒﾆｭｰﾄﾗﾝ情報に登録
    For i = 2 To UBound(agstrCsvData, 2)
        dbSQL = "INSERT INTO Z_TECﾒﾆｭｰﾄﾗﾝ情報 ("
        dbSQL = dbSQL & " 企業CD, 営業日付, 店NO, REGNO, 日計ZCT, ﾚｼｰﾄNO"
        dbSQL = dbSQL & ", ﾏｲﾅｽﾌﾗｸﾞ, 商品ｺｰﾄﾞ, 商品名称, 時刻, 単価, 数量, 合計金額)"
        dbSQL = dbSQL & " VALUES("
        dbSQL = dbSQL & xKigyoCD
        dbSQL = dbSQL & ", '" & xEigyoYMD & "'"
        dbSQL = dbSQL & ", " & xTenpoCd
        dbSQL = dbSQL & ", " & xPOSNo
        dbSQL = dbSQL & ", " & xZct
        dbSQL = dbSQL & ", " & CCur(agstrCsvData(1 - 1, i))             'レシートNO
        dbSQL = dbSQL & ", " & CInt(agstrCsvData(4 - 1, i))             'プラマイフラグ
        dbSQL = dbSQL & ", " & agstrCsvData(5 - 1, i)                   '商品コード
        dbSQL = dbSQL & ", '" & agstrCsvData(6 - 1, i) & "'"            '商品名
        dbSQL = dbSQL & ", '" & agstrCsvData(9 - 1, i) & "'"            '時刻
        dbSQL = dbSQL & ", " & CLng(agstrCsvData(20 - 1, i))            '単価
        dbSQL = dbSQL & ", " & CLng(agstrCsvData(21 - 1, i))            '数量
        dbSQL = dbSQL & ", " & CLng(agstrCsvData(23 - 1, i)) & ")"      '合計金額
        adoConn.CommandTimeout = CON_ORIGIN_TIMEOUT
        adoConn.Execute dbSQL
    Next

    'Z_ﾚｼｰﾄ情報、Z_ﾒﾆｭｰﾄﾗﾝ情報、Z_TECﾒﾆｭｰ別精算から、Z_TEC時間別ﾒﾆｭｰINOUTを登録
    dbSQL = "INSERT INTO Z_TEC時間別ﾒﾆｭｰINOUT ("
    dbSQL = dbSQL & " 企業CD, 営業日付, 店NO, REGNO, 日付, 時刻, 日計ZCT, ﾃｲｸｱｳﾄ区分"
    dbSQL = dbSQL & ", ﾒﾆｭｰｸﾞﾙｰﾌﾟCD, ﾒﾆｭｰ部門CD, MENU_CD, 商品区分, ｻﾌﾞﾒﾆｭｰCD"
    dbSQL = dbSQL & ", ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称, ﾒﾆｭｰ部門名称, ﾒﾆｭｰ名称, 売価, 原価"
    dbSQL = dbSQL & ", O数量, O売価金額, O原価金額, S数量, S売価金額, S原価金額) "
    dbSQL = dbSQL & "SELECT"
    dbSQL = dbSQL & "  Z_TECﾚｼｰﾄ情報.企業CD"
    dbSQL = dbSQL & ", Z_TECﾚｼｰﾄ情報.営業日付"
    dbSQL = dbSQL & ", Z_TECﾚｼｰﾄ情報.店NO"
    dbSQL = dbSQL & ", Z_TECﾚｼｰﾄ情報.REGNO"
    dbSQL = dbSQL & ", Z_TECﾒﾆｭｰ別精算.日付"
    dbSQL = dbSQL & ", CASE WHEN " & xTimeMinute & "=0 THEN left(right('0000' + convert(varchar, Z_TECﾒﾆｭｰﾄﾗﾝ情報.時刻),4),2) + ':00'"
    dbSQL = dbSQL & "  ELSE CASE WHEN right(Z_TECﾒﾆｭｰﾄﾗﾝ情報.時刻,2)<30 THEN left(right('0000' + convert(varchar, Z_TECﾒﾆｭｰﾄﾗﾝ情報.時刻), 4),2) + ':00'"
    dbSQL = dbSQL & "  ELSE left(right('0000' + convert(varchar, Z_TECﾒﾆｭｰﾄﾗﾝ情報.時刻), 4),2) + ':30' END END 時刻"
    dbSQL = dbSQL & ", Z_TECﾚｼｰﾄ情報.日計ZCT"
    dbSQL = dbSQL & ", Z_TECﾚｼｰﾄ情報.ﾃｲｸｱｳﾄ区分"
    dbSQL = dbSQL & ", Z_TECﾒﾆｭｰ別精算.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
    dbSQL = dbSQL & ", Z_TECﾒﾆｭｰ別精算.ﾒﾆｭｰ部門CD"
    dbSQL = dbSQL & ", Z_TECﾒﾆｭｰﾄﾗﾝ情報.商品ｺｰﾄﾞ"
    dbSQL = dbSQL & ", 0 AS 商品区分"
    dbSQL = dbSQL & ", 0 AS ｻﾌﾞﾒﾆｭｰCD"
    dbSQL = dbSQL & ", Z_TECﾒﾆｭｰ別精算.ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称"
    dbSQL = dbSQL & ", Z_TECﾒﾆｭｰ別精算.ﾒﾆｭｰ部門名称"
    dbSQL = dbSQL & ", Z_TECﾒﾆｭｰ別精算.ﾒﾆｭｰ名称"
    dbSQL = dbSQL & ", Z_TECﾒﾆｭｰ別精算.売価"
    dbSQL = dbSQL & ", Z_TECﾒﾆｭｰ別精算.原価"
    dbSQL = dbSQL & ", SUM(CASE WHEN Z_TECﾚｼｰﾄ情報.ﾏｲﾅｽﾌﾗｸﾞ=0 AND Z_TECﾒﾆｭｰﾄﾗﾝ情報.ﾏｲﾅｽﾌﾗｸﾞ=1 THEN Z_TECﾒﾆｭｰﾄﾗﾝ情報.数量 ELSE -Z_TECﾒﾆｭｰﾄﾗﾝ情報.数量 END) AS O数量"
    dbSQL = dbSQL & ", SUM(CASE WHEN Z_TECﾚｼｰﾄ情報.ﾏｲﾅｽﾌﾗｸﾞ=0 AND Z_TECﾒﾆｭｰﾄﾗﾝ情報.ﾏｲﾅｽﾌﾗｸﾞ=1 THEN Z_TECﾒﾆｭｰﾄﾗﾝ情報.数量 ELSE -Z_TECﾒﾆｭｰﾄﾗﾝ情報.数量 END)*Z_TECﾒﾆｭｰ別精算.売価 AS O売価金額"
    dbSQL = dbSQL & ", SUM(CASE WHEN Z_TECﾚｼｰﾄ情報.ﾏｲﾅｽﾌﾗｸﾞ=0 AND Z_TECﾒﾆｭｰﾄﾗﾝ情報.ﾏｲﾅｽﾌﾗｸﾞ=1 THEN Z_TECﾒﾆｭｰﾄﾗﾝ情報.数量 ELSE -Z_TECﾒﾆｭｰﾄﾗﾝ情報.数量 END)*Z_TECﾒﾆｭｰ別精算.原価 AS O原価金額"
    dbSQL = dbSQL & ", SUM(CASE WHEN Z_TECﾚｼｰﾄ情報.ﾏｲﾅｽﾌﾗｸﾞ=0 AND Z_TECﾒﾆｭｰﾄﾗﾝ情報.ﾏｲﾅｽﾌﾗｸﾞ=1 THEN Z_TECﾒﾆｭｰﾄﾗﾝ情報.数量 ELSE -Z_TECﾒﾆｭｰﾄﾗﾝ情報.数量 END) AS S数量"
    dbSQL = dbSQL & ", SUM(CASE WHEN Z_TECﾚｼｰﾄ情報.ﾏｲﾅｽﾌﾗｸﾞ=0 AND Z_TECﾒﾆｭｰﾄﾗﾝ情報.ﾏｲﾅｽﾌﾗｸﾞ=1 THEN Z_TECﾒﾆｭｰﾄﾗﾝ情報.数量 ELSE -Z_TECﾒﾆｭｰﾄﾗﾝ情報.数量 END)*Z_TECﾒﾆｭｰ別精算.売価 AS S売価金額"
    dbSQL = dbSQL & ", SUM(CASE WHEN Z_TECﾚｼｰﾄ情報.ﾏｲﾅｽﾌﾗｸﾞ=0 AND Z_TECﾒﾆｭｰﾄﾗﾝ情報.ﾏｲﾅｽﾌﾗｸﾞ=1 THEN Z_TECﾒﾆｭｰﾄﾗﾝ情報.数量 ELSE -Z_TECﾒﾆｭｰﾄﾗﾝ情報.数量 END)*Z_TECﾒﾆｭｰ別精算.原価 AS S原価金額"
    dbSQL = dbSQL & "  FROM Z_TECレシート情報"
    dbSQL = dbSQL & " INNER JOIN Z_TECﾒﾆｭｰﾄﾗﾝ情報"
    dbSQL = dbSQL & "    ON (Z_TECﾚｼｰﾄ情報.企業CD=Z_TECﾚｼｰﾄ情報.企業CD"
    dbSQL = dbSQL & "   AND Z_TECﾚｼｰﾄ情報.営業日付=Z_TECﾒﾆｭｰﾄﾗﾝ情報.営業日付"
    dbSQL = dbSQL & "   AND Z_TECﾚｼｰﾄ情報.店NO=Z_TECﾒﾆｭｰﾄﾗﾝ情報.店NO"
    dbSQL = dbSQL & "   AND Z_TECﾚｼｰﾄ情報.日計ZCT=Z_TECﾒﾆｭｰﾄﾗﾝ情報.日計ZCT"
    dbSQL = dbSQL & "   AND Z_TECﾚｼｰﾄ情報.ﾚｼｰﾄNO=Z_TECﾒﾆｭｰﾄﾗﾝ情報.ﾚｼｰﾄNO"
    dbSQL = dbSQL & " ) "
    dbSQL = dbSQL & " INNER JOIN Z_TECﾒﾆｭｰ別精算"
    dbSQL = dbSQL & "    ON (Z_TECﾒﾆｭｰ別精算.企業CD=Z_TECﾒﾆｭｰﾄﾗﾝ情報.企業CD"
    dbSQL = dbSQL & "   AND Z_TECﾒﾆｭｰ別精算.営業日付=Z_TECﾒﾆｭｰﾄﾗﾝ情報.営業日付"
    dbSQL = dbSQL & "   AND Z_TECﾒﾆｭｰ別精算.店NO=Z_TECﾒﾆｭｰﾄﾗﾝ情報.店NO"
    dbSQL = dbSQL & "   AND Z_TECﾒﾆｭｰ別精算.日計ZCT=Z_TECﾒﾆｭｰﾄﾗﾝ情報.日計ZCT"
    dbSQL = dbSQL & "   AND Z_TECﾒﾆｭｰ別精算.MENU_CD=Z_TECﾒﾆｭｰﾄﾗﾝ情報.商品ｺｰﾄﾞ"
    dbSQL = dbSQL & "   AND Z_TECﾒﾆｭｰ別精算.売価=Z_TECﾒﾆｭｰﾄﾗﾝ情報.単価"
    dbSQL = dbSQL & " ) "
    dbSQL = dbSQL & "WHERE Z_TECレシート情報.企業CD = " & xKigyoCD
    dbSQL = dbSQL & "  AND Z_TECレシート情報.営業日付 = '" & xEigyoYMD & "' "
    dbSQL = dbSQL & "  AND Z_TECレシート情報.店NO = " & xTenpoCd
    dbSQL = dbSQL & "  AND Z_TECレシート情報.REGNO = " & xPOSNo
    dbSQL = dbSQL & "  AND Z_TECレシート情報.日計ZCT = " & xZct
    dbSQL = dbSQL & " "
    dbSQL = dbSQL & "GROUP BY Z_TECﾚｼｰﾄ情報.企業CD"
    dbSQL = dbSQL & ", Z_TECﾚｼｰﾄ情報.営業日付"
    dbSQL = dbSQL & ", Z_TECﾚｼｰﾄ情報.店NO"
    dbSQL = dbSQL & ", Z_TECﾚｼｰﾄ情報.REGNO"
    dbSQL = dbSQL & ", Z_TECﾒﾆｭｰ別精算.日付"
    dbSQL = dbSQL & ", Z_TECﾒﾆｭｰﾄﾗﾝ情報.時刻"
    dbSQL = dbSQL & ", Z_TECﾚｼｰﾄ情報.日計ZCT"
    dbSQL = dbSQL & ", Z_TECﾚｼｰﾄ情報.ﾃｲｸｱｳﾄ区分"
    dbSQL = dbSQL & ", Z_TECﾒﾆｭｰ別精算.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
    dbSQL = dbSQL & ", Z_TECﾒﾆｭｰ別精算.ﾒﾆｭｰ部門CD"
    dbSQL = dbSQL & ", Z_TECﾒﾆｭｰﾄﾗﾝ情報.商品ｺｰﾄﾞ"
    dbSQL = dbSQL & ", Z_TECﾒﾆｭｰ別精算.ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称"
    dbSQL = dbSQL & ", Z_TECﾒﾆｭｰ別精算.ﾒﾆｭｰ部門名称"
    dbSQL = dbSQL & ", Z_TECﾒﾆｭｰ別精算.ﾒﾆｭｰ名称"
    dbSQL = dbSQL & ", Z_TECﾒﾆｭｰ別精算.売価"
    dbSQL = dbSQL & ", Z_TECﾒﾆｭｰ別精算.原価"
    dbSQL = dbSQL & ", Z_TECﾒﾆｭｰﾄﾗﾝ情報.ﾏｲﾅｽﾌﾗｸﾞ"
    adoConn.CommandTimeout = CON_ORIGIN_TIMEOUT
    adoConn.Execute dbSQL

    
    'Z_TEC時間別ﾒﾆｭｰINOUTの「数量」を更新
    '' 数量：ﾒﾆｭｰ部門CD IN (M_売上ﾃﾞｰﾀ取込管理.ﾃｲｸｱｳﾄ用ﾒﾆｭｰCD) の数量を「0」に更新
    If agstrTakeOutMenuCd <> "" Then
        dbSQL = "UPDATE Z_TEC時間別ﾒﾆｭｰINOUT"
        dbSQL = dbSQL & "  SET O数量 = 0, S数量 = 0 "
        dbSQL = dbSQL & "WHERE Z_TEC時間別ﾒﾆｭｰINOUT.企業CD = " & xKigyoCD
        dbSQL = dbSQL & "  AND Z_TEC時間別ﾒﾆｭｰINOUT.営業日付 = '" & xEigyoYMD & "' "
        dbSQL = dbSQL & "  AND Z_TEC時間別ﾒﾆｭｰINOUT.店NO = " & xTenpoCd
        dbSQL = dbSQL & "  AND Z_TEC時間別ﾒﾆｭｰINOUT.REGNO = " & xPOSNo
        dbSQL = dbSQL & "  AND Z_TEC時間別ﾒﾆｭｰINOUT.日計ZCT = " & xZct
        'dbSQL = dbSQL & "  AND Z_TEC時間別ﾒﾆｭｰINOUT.ﾃｲｸｱｳﾄ区分 = 1"
        dbSQL = dbSQL & "  AND Z_TEC時間別ﾒﾆｭｰINOUT.ﾒﾆｭｰ部門CD IN (" & agstrTakeOutMenuCd & ")"
        adoConn.CommandTimeout = CON_ORIGIN_TIMEOUT
        adoConn.Execute dbSQL
    End If

    'Z_TEC時間別ﾒﾆｭｰINOUTから、Z_TECﾒﾆｭｰ別精算INOUTを登録
    dbSQL = "insert into Z_TECﾒﾆｭｰ別精算INOUT( "
    dbSQL = dbSQL & " 企業CD, 営業日付, 店NO, REGNO, 日付, 時刻, 日計ZCT "
    dbSQL = dbSQL & ", ﾃｲｸｱｳﾄ区分, ﾒﾆｭｰｸﾞﾙｰﾌﾟCD, ﾒﾆｭｰ部門CD, MENU_CD "
    dbSQL = dbSQL & ", ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称, ﾒﾆｭｰ部門名称, ﾒﾆｭｰ名称 "
    dbSQL = dbSQL & ", 売価, 原価, 原価金額, 点数, 金額 "
    dbSQL = dbSQL & " ) select 企業CD "
    dbSQL = dbSQL & ", 営業日付 "
    dbSQL = dbSQL & ", 店NO "
    dbSQL = dbSQL & ", REGNO "
    dbSQL = dbSQL & ", 日付 "
    dbSQL = dbSQL & ", '" & Format(xKoushinYMD, "hh:mm") & "' as 時刻 "
    dbSQL = dbSQL & ", 日計ZCT "
    dbSQL = dbSQL & ", ﾃｲｸｱｳﾄ区分 "
    dbSQL = dbSQL & ", ﾒﾆｭｰｸﾞﾙｰﾌﾟCD "
    dbSQL = dbSQL & ", ﾒﾆｭｰ部門CD "
    dbSQL = dbSQL & ", MENU_CD "
    dbSQL = dbSQL & ", ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称 "
    dbSQL = dbSQL & ", ﾒﾆｭｰ部門名称 "
    dbSQL = dbSQL & ", ﾒﾆｭｰ名称 "
    dbSQL = dbSQL & ", 売価 "
    dbSQL = dbSQL & ", 原価 "
    dbSQL = dbSQL & ", CASE WHEN SUM(O数量)=0 THEN SUM(O原価金額) ELSE sum(O数量) * 原価 END "
    dbSQL = dbSQL & ", sum(O数量) "
    dbSQL = dbSQL & ", CASE WHEN SUM(O数量)=0 THEN SUM(O売価金額) ELSE sum(O数量) * 売価 END "
    dbSQL = dbSQL & " from Z_TEC時間別ﾒﾆｭｰINOUT "
    dbSQL = dbSQL & " where 企業CD = " & xKigyoCD
    dbSQL = dbSQL & " and 営業日付 = '" & xEigyoYMD & "' "
    dbSQL = dbSQL & " and 店NO = " & xTenpoCd
    dbSQL = dbSQL & " and REGNO = " & xPOSNo
    dbSQL = dbSQL & " and 日計ZCT = " & xZct
    dbSQL = dbSQL & " group by 企業CD, 営業日付, 店NO, REGNO, 日付, 日計ZCT "
    dbSQL = dbSQL & ", ﾃｲｸｱｳﾄ区分, ﾒﾆｭｰｸﾞﾙｰﾌﾟCD, ﾒﾆｭｰ部門CD, MENU_CD "
    dbSQL = dbSQL & ", ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称, ﾒﾆｭｰ部門名称, ﾒﾆｭｰ名称 "
    dbSQL = dbSQL & ", 売価, 原価 "
    adoConn.CommandTimeout = CON_ORIGIN_TIMEOUT
    adoConn.Execute dbSQL
    
    

    afInsTranMenu = True
    Exit Function

'☆☆☆　異常処理  ☆☆☆
Error_Proc:
    agErrFlg = 1
    xErrStr = Err.Description
    Call csErrorSet(xErrStr, agSysError(), "afInsTranMenu")
    'エラーログ出力と取込非対象配列へ格納
    Call csPutLog("afInsTranMenu", xErrStr & "【" & xKigyoCD & "】", agPosExeID)
    
    Call afinsErrCd(4, xKigyoCD, xTenpoCd, xEigyoYMD, i + 1)

End Function


Private Function afCreateHoryuArray()
'************************************************************************
'*  関数名　　: afCreateHoryuArray()
'*  機能概要　: Z系テーブルからデータを登録する先のテーブルを決定
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　: Z_TEC取引別精算の登録処理後に必ず行うこと
'*  更新履歴　: 2006/05/12 Rev 6.5.12 新規作成 by 安倍
'************************************************************************
    Dim xIdx As Long
    Dim xSql As String
    Dim xWhere As String
    Dim xWhereOld As String
    Dim xUri As Currency
    Dim xErrStr As String

    afCreateHoryuArray = False

    On Error GoTo Error_Proc

    Call csPutLog("afCreateHoryuArray", "ﾃﾞｰﾀﾁｪｯｸ(保留判断)", agPosExeID, CInt(agLogFlg))
    'Z_TEC取引別精算テーブルからデータ取得
    xSql = "select distinct 企業CD, 店NO, 営業日付, sum(純売上金額), '', 日計ZCT "
    xSql = xSql & " from Z_TEC取引別精算 "
    xSql = xSql & " group by 企業CD, 店NO, 営業日付, 日計ZCT "
    xSql = xSql & " order by 企業CD, 店NO, 営業日付, 日計ZCT "
    If cDaoSel2Mem(xSql, agstrKey()) = SQL_SUCCESS Then
        ' 取得データ件数分処理
        For xIdx = 0 To UBound(agstrKey, 2)
            ' 保留判断を設定
            ' 共通のWhere句を作成
            xWhere = "企業CD = " & agstrKey(0, xIdx) & " and 店舗CD = " & agstrKey(1, xIdx) & " and 売上日 = '" & agstrKey(2, xIdx) & "'"
            xWhereOld = "企業CD = " & agstrKey(0, xIdx) & " and 店舗CD = " & agstrKey(1, xIdx) & " and 旧売上日 = '" & agstrKey(2, xIdx) & "' and 売上額 = " & agstrKey(3, xIdx)

            If cDaoGetData("A_日別売上F", "純売上", xWhere, xUri) = True Then
                If CCur(agstrKey(3, xIdx)) = xUri Then
                    If cDaoGetData("WA_POS日別売上F", "純売上", xWhere, xUri) = True Then
                        agstrKey(4, xIdx) = "NO"
                    Else
                        agstrKey(4, xIdx) = "WA_"
                    End If
                End If
            Else
                If cDaoGetData("WA_POS日別売上F", "純売上", xWhere, xUri) = True Then
                    If CCur(agstrKey(3, xIdx)) = xUri Then
                        agstrKey(4, xIdx) = "NO"
                    Else
                        If cDaoGetData("WAK_POS日別売上F", "純売上", xWhere, xUri) = True Then
                            agstrKey(4, xIdx) = "NO"
                        Else
                            agstrKey(4, xIdx) = "WAK_"
                        End If
                    End If
                Else
                    If cDaoGetData("AK_履歴F", "売上額", xWhereOld, xUri) = True Then
                        agstrKey(4, xIdx) = "NO"
                    Else
                        '指定期間(1週間)以内のデータであれば通常登録
                        If Format(Now(), "YYYY/MM/DD") <= Format(DateAdd("d", agintSpan, agstrKey(2, xIdx)), "YYYY/MM/DD") Then
                            agstrKey(4, xIdx) = "WA_"
                        Else
                            If cDaoGetData("WAK_POS日別売上F", "純売上", xWhere, xUri) = True Then
                                agstrKey(4, xIdx) = "NO"
                            Else
                                agstrKey(4, xIdx) = "WAK_"
                            End If
                        End If
                    End If
                End If
            End If

            If agstrKey(4, xIdx) = "" Then
                If cDaoGetData("AK_履歴F", "売上額", xWhereOld, xUri) = True Then
                    agstrKey(4, xIdx) = "NO"
                Else
                    If cDaoGetData("WAK_POS日別売上F", "純売上", xWhere, xUri) = True Then
                        agstrKey(4, xIdx) = "NO"
                    Else
                        agstrKey(4, xIdx) = "WAK_"
                    End If
                End If
            End If
        Next xIdx
    Else
        Exit Function
    End If

    afCreateHoryuArray = True
    Exit Function

Error_Proc:
    agErrFlg = 1
    xErrStr = Err.Description
    Call csErrorSet(xErrStr, agSysError(), "afCreateHoryuArray")
    'エラーログ出力と取込非対象配列へ格納
    Call csPutLog("afCreateHoryuArray", xErrStr & "【" & xKigyoCD & "】", agPosExeID)
    
    Call afinsErrCd(4, xKigyoCD, xTenpoCd, xEigyoYMD, aplngGyo)
End Function

Public Function afZWkToDB() As Boolean
'************************************************************************
'*  関数名　　: afZWkToDB()
'*  機能概要　: WKDB → DB
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　: Z_TEC系のテーブルから WAもしくはWAK系のテーブルにデータ登録
'*  更新履歴　: 2006/05/12 Rev 6.5.12 新規作成 by 安倍
'*  　　　　  : 2017/03/15 Rev 17.3.15  No.16_083 TECPOS 客層別売上集信対応 by 江崎
'*            : Rev 17.11.20 No.17_067  TEC_POS　サーバ優先時の仕様変更(s-721) by 西野
'*            : Rev 18.8.21  No.18_034 売上データダウンロード項目追加の件②(s-853) by 松尾
'************************************************************************
Dim xRs As New Recordset
Dim xNow As String
Dim xSetTbl() As String
Dim apintindex As Long
Dim xCnt As Integer
Dim xSelect As String
Dim xResult As Integer
Dim xRet As Boolean

On Error GoTo Error_Proc:

    afZWkToDB = False

    xNow = Format(Now, "yyyy/mm/dd hh:mm:ss")     '更新日付

    'トランザクション開始
    adoConn.BeginTrans
    
    'ﾒﾆｭｰ項目SQL生成
    '時間別ﾒﾆｭｰ取込ﾌﾗｸﾞ/ﾒﾆｭｰ別取込ﾌﾗｸﾞ/INOUT取込ﾌﾗｸﾞ/TECﾒﾆｭｰ別ﾌﾘｰ集計区分いずれかが1の場合
    If apintJikanMenuInputFlg = P_CON_FLG_ON Or apintMenuInputFlg = P_CON_FLG_ON Or _
       agintInOutLoadFlg = P_CON_FLG_ON Or apintMenubetsuFreeShukeiKbn = P_CON_FLG_ON Then
        Call afGetMenuitemSql
    End If

    xRet = afChk_Uri(xNow)

    If xRet = True Then
        xRet = afChk_Time(xNow)
    End If

    If xRet = True Then
        xRet = afChk_Menu(xNow)
    End If

    'M_売上ﾃﾞｰﾀ取込管理.取消明細取込ﾌﾗｸﾞ = 1のときのみINSERT
    If apintTorikeshiInputFlg = P_CON_FLG_ON Then
        If xRet = True Then
            xRet = afIns_POSTorikeshiReceiptHF(xNow)
        End If
    
        If xRet = True Then
            xRet = afIns_POSTorikeshiReceiptMF(xNow)
        End If
    End If
    
    '日別時間別客層F、日別客層Fに登録
    If xRet = True Then
        xRet = afIns_POSJikanKyakuso(xNow)
    End If
    
    'コミット／ロールバック
    If xRet = True Then
        adoConn.CommitTrans
    Else
        adoConn.RollbackTrans
        Exit Function
    End If

    afZWkToDB = True

Exit Function

'☆☆☆　異常処理  ☆☆☆
Error_Proc:
    adoConn.RollbackTrans   'ﾛｰﾙﾊﾞｯｸ
    agstrDBError = Replace(Err.Description, "'", "")
    Call csErrorSet(agstrDBError, agSysError(), "afZWkToDB")     'ASPITﾒｰﾙ設定
End Function

Public Function cfGetWeekCd(xDate As String, xWeekFirst As Integer, xWeekDay As String, _
                            xKessan As String, xYFlg As Integer, xMFlg As Integer) As Long
'************************************************************************
'*  関数名　　: cfGetWeekCd()
'*  版数　　　: 001
'*  機能概要　: 週CDを返す
'*  引数　　　: xDate:対象日付(yyyy/mm/dd)
'*  引数　　　: xWeekFist:週初曜日, xWeedDay:週初日(mm/dd)
'*  引数　　　: xKessan:決算月&決算日(mm/dd), xYFlg:年度ﾌﾗｸﾞ, xMFlg:月度ﾌﾗｸﾞ
'*  戻り値　　: 週CD(yyyy99)
'*  備考　　　:
'*  更新履歴　: 2006/05/12 Rev 6.5.12 新規作成 by 安倍
'************************************************************************
Dim xFirstDay As String
Dim xEndDay As String
Dim xTempDay As String
Dim xTempWeekDay As String
Dim xYoubi As Integer
Dim xIdx As Integer
Dim xCnt As Integer
Dim xMonth As String
Dim xNendo As Long
Dim xSpan As Integer

    xTempWeekDay = DateAdd("yyyy", 1, Format(xDate, "yyyy") & "/" & xWeekDay)
    xYoubi = CInt(Format(xTempWeekDay, "w"))                        '週初日の曜日を取得
    xCnt = IIf(xYoubi - xWeekFirst < 0, xYoubi - xWeekFirst + 7, xYoubi - xWeekFirst)
    xTempDay = Format(DateAdd("d", -xCnt, xTempWeekDay), "yyyy/mm/dd")

    If xTempDay > xDate Then
        xTempWeekDay = Format(xDate, "yyyy") & "/" & xWeekDay
        xYoubi = CInt(Format(xTempWeekDay, "w"))                        '週初日の曜日を取得
        xCnt = IIf(xYoubi - xWeekFirst < 0, xYoubi - xWeekFirst + 7, xYoubi - xWeekFirst)
        xTempDay = Format(DateAdd("d", -xCnt, xTempWeekDay), "yyyy/mm/dd")

        If xTempDay <= xDate Then
            xFirstDay = xTempDay
        Else
            xTempWeekDay = DateAdd("yyyy", -1, Format(xDate, "yyyy") & "/" & xWeekDay)
            xYoubi = CInt(Format(xTempWeekDay, "w"))                        '週初日の曜日を取得
            xCnt = IIf(xYoubi - xWeekFirst < 0, xYoubi - xWeekFirst + 7, xYoubi - xWeekFirst)
            xFirstDay = Format(DateAdd("d", -xCnt, xTempWeekDay), "yyyy/mm/dd")
        End If
    Else
        xFirstDay = xTempDay
    End If

    xMonth = csGetGetudo(xTempWeekDay, CInt(Right(xKessan, 2)), xMFlg)      '月度取得
    xNendo = cfGetNendo(xMonth, CInt(Left(xKessan, 2)), xYFlg)                 '年度取得

    xSpan = DateDiff("w", xFirstDay, xDate) + 1        '日付の間隔を取得

    cfGetWeekCd = CCur(CStr(xNendo) & CStr(Format(xSpan, "00")))
End Function

Function csGetGetudo(xDate As String, xShime As Integer, xFlg As Integer) As String
'************************************************************************
'*  関数名　　: csGetGetudo()
'*  版数　　　: 001
'*  機能概要　: 月度を返す
'*  引数　　　: xDate:入力日付, xShime:締日
'*            : xFlg:
'*  戻り値　　: 月度
'*  備考　　　:
'*  更新履歴　: 2006/05/12 Rev 6.5.12 新規作成 by 安倍
'************************************************************************

    If CInt(xFlg) = 0 Then
        If CInt(Format(xDate, "d")) > CInt(xShime) Or CInt(xShime) = 99 Then
            csGetGetudo = Format(xDate, "yyyy/mm")
        Else
            csGetGetudo = Format(DateAdd("m", -1, xDate), "yyyy/mm")
        End If
    Else
        If CInt(Format(xDate, "d")) <= CInt(xShime) Then
            csGetGetudo = Format(xDate, "yyyy/mm")
        Else
            csGetGetudo = Format(DateAdd("m", 1, xDate), "yyyy/mm")
        End If
    End If

End Function

Function cfGetNendo(apstrTaishoYM, apstrKessanM, apintNendoFlg)
'************************************************************************
'*  関数名　　: function cfGetNendo(apstrTaishoYM,apstrKessanM,apstrNendoFlg)
'*  版数　　　: 001
'*  機能概要　: 年度を取得する
'*  引数　　　: apstrTaishoM：対象年月度(yyyy/mm)、apstrKessanM：決算月度(mm)、apstrNendoFlg：年度ﾌﾗｸﾞ
'*  戻り値　　: 年度(yyyy)
'*  備考　　　:
'*  更新履歴　: 2006/05/12 Rev 6.5.12 新規作成 by 安倍
'************************************************************************
    If (apstrKessanM = "12") Then
        cfGetNendo = DatePart("yyyy", apstrTaishoYM & "/01")
    Else
        If (DatePart("m", apstrTaishoYM) > CInt(apstrKessanM)) Then
            cfGetNendo = DatePart("yyyy", DateAdd("yyyy", apintNendoFlg, apstrTaishoYM & "/01"))
        Else
            cfGetNendo = DatePart("yyyy", DateAdd("yyyy", -1, DateAdd("yyyy", apintNendoFlg, apstrTaishoYM & "/01")))
        End If
    End If
End Function

Private Function GetDateData(xDate As String, ByRef xUriageNendo As Integer, _
ByRef xWeekCd As Currency, ByRef xHolidayKbn As Integer, ByVal xKigyo As Long, ByVal pFile As String) As Boolean
'************************************************************************
'*  関数名　　: Private Function GetDateData() As Boolean
'*  版数　　　: 001
'*  機能概要　: M_企業等からデータを取得する
'*  引数　　　: xDate           営業日付
'*  　　　　　: xUriageNendo    売上年度
'*  　　　　　: xWeekCd         週CD
'*  　　　　　: xHolidayKbn     休日区分
'*  　　　　　: xKigyo
'*  　　　　　: pFile
'*  戻り値　　: True : 成功 ,False : 異常終了
'*  備考　　　:
'*  更新履歴　: 2006/05/12 Rev 6.5.12 新規作成 by 安倍
'************************************************************************
Dim xRs As New Recordset
Dim i As Integer
Dim xTempStr As String
Dim xTemp As Variant

    GetDateData = False

On Error GoTo ErrorHandler

    'M_企業からデータを取得
    dbSQL = "SELECT 決算月,週初日,週初曜日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ,決算日 FROM M_企業 WHERE 企業CD = " & xKigyo
    xRs.ActiveConnection = adoConn
    xRs.Source = dbSQL
    xRs.CursorType = adOpenKeyset
    xRs.LockType = adLockOptimistic
    xRs.Open

    If xRs.EOF Then
        'ﾛｸﾞ出力
        Call afchkErrCd(0, xKigyo, 0, pFile)
        Exit Function
    End If

    '売上年度
    If (CInt(xRs("決算月")) = 12) Then
        xUriageNendo = CInt(Left(xDate, 4))
    Else

        If (CInt(xRs("決算月")) < CInt(Mid(xDate, 6, 2))) Then

            xUriageNendo = Format(DateAdd("yyyy", CInt(xRs("年度ﾌﾗｸﾞ")), xDate), "yyyy")
        Else
            xUriageNendo = Format(DateAdd("yyyy", CInt(xRs("年度ﾌﾗｸﾞ")) - 1, xDate), "yyyy")

        End If
    End If

    xWeekCd = cfGetWeekCd(xDate, CInt(xRs("週初曜日")), xRs("週初日"), CStr(Format(xRs("決算月"), "00") & "/" & Format(xRs("決算日"), "00")), _
                        CInt(xRs("年度ﾌﾗｸﾞ")), CInt(xRs("月度ﾌﾗｸﾞ")))     '週CD

    xRs.Close
    'M_祝祭日からデータを取得
    dbSQL = "SELECT 年月日 FROM M_祝祭日 WHERE 年月日 = '" & xDate & "'"
    xRs.ActiveConnection = adoConn
    xRs.Source = dbSQL
    xRs.CursorType = adOpenKeyset
    xRs.LockType = adLockReadOnly
    xRs.Open
    If xRs.EOF Then
        Select Case Weekday(xDate)
        Case 1
            xHolidayKbn = 2                                     '休日区分
        Case 7
            xHolidayKbn = 1
        Case Else
            xHolidayKbn = 0
        End Select
    Else
        xHolidayKbn = 2
    End If
    xRs.Close
    Set xRs = Nothing

    If Not (cDaoGetData("M_店舗", "企業CD", "企業CD = " & xKigyoCD & " AND 店舗CD = " & xTenpoCd, xTemp)) Then
        'ﾛｸﾞ出力
        Call afchkErrCd(0, xKigyo, xTenpoCd, pFile)
        Exit Function
    End If

    GetDateData = True

    Exit Function
'*------------------*
'*   異常終了処理   *
'*------------------*
ErrorHandler:
    xRs.Close
    Set xRs = Nothing
    agstrDBError = Replace(Err.Description, "'", "")
    Call csErrorSet(agstrDBError, agSysError(), "GetDateData")     'ASPITﾒｰﾙ設定
End Function

Private Function afGet_ReducedTaxRateSql(ByVal vIdx As Long, ByVal vReducedTaxRateStartDate As String, ByRef rReducedTaxRateSql() As String) As Boolean
'************************************************************************
'*  関数名　　: afGet_ReducedTaxRateSql
'*  機能概要　: 軽減税率対応項目用SQLを取得
'*  引数　　　: vIdx：インデックス(IN)
'*      　　　: vReducedTaxRateStartDate：軽減税率開始日(IN)
'*      　　　: rReducedTaxRateSql：軽減税率対応項目用SQL(OUT)
'*  戻り値　　: True：正常 False：エラー
'*  備考　　　:
'*  更新履歴　: Rev 19.8.2   No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 吉村み
'************************************************************************
Dim xSql As String
Dim xIdxReducedTaxRate As Long
Dim xTaxType() As String                    '税種類設定取得用
Dim xReducedTaxRateItem() As String         '軽減税率項目用
Dim xReducedTaxRateStartKubun As Integer    '軽減税率開始区分
Dim xReducedTaxRateStartKubunName As String '軽減税率開始区分名
Const X_CON_REDUCED_TAX_RATE_START_KUBUN_BEFORE = 1     '軽減税率開始前
Const X_CON_REDUCED_TAX_RATE_START_KUBUN_AFTER_OLD = 2  '軽減税率開始後かつ旧フォーマット
Const X_CON_REDUCED_TAX_RATE_START_KUBUN_AFTER_NEW = 3  '軽減税率開始後かつ新フォーマット

    afGet_ReducedTaxRateSql = False
    
    '軽減税率開始区分を取得
    If vReducedTaxRateStartDate <= agstrKey(2, vIdx) Then
        '軽減税率開始後
        '[Z_TEC取引別精算]の「軽減税率用」の項目のうち、いずれかの金額が「0」でないかを取得
        xSql = ""
        xSql = xSql & " SELECT"
        xSql = xSql & "   軽減税率用_課税1対象額金額"
        xSql = xSql & "   , 軽減税率用_課税2対象額金額"
        xSql = xSql & "   , 軽減税率用_課税3対象額金額"
        xSql = xSql & "   , 軽減税率用_課税4対象額金額"
        xSql = xSql & "   , 軽減税率用_課税5対象額金額"
        xSql = xSql & "   , 軽減税率用_課税1税額金額"
        xSql = xSql & "   , 軽減税率用_課税2税額金額"
        xSql = xSql & "   , 軽減税率用_課税3税額金額"
        xSql = xSql & "   , 軽減税率用_課税4税額金額"
        xSql = xSql & "   , 軽減税率用_課税5税額金額"
        xSql = xSql & " FROM Z_TEC取引別精算 WITH(NOLOCK)"
        xSql = xSql & " WHERE 企業CD = " & agstrKey(0, vIdx)
        xSql = xSql & "   AND 営業日付 = '" & agstrKey(2, vIdx) & "'"
        xSql = xSql & "   AND 店NO = " & agstrKey(1, vIdx)
        xSql = xSql & "   AND 日計ZCT = " & agstrKey(5, vIdx)
        Select Case cDaoSel2Mem(xSql, xReducedTaxRateItem())
            Case SQL_SUCCESS
                '軽減税率開始後_旧フォーマット
                xReducedTaxRateStartKubun = X_CON_REDUCED_TAX_RATE_START_KUBUN_AFTER_OLD
                xReducedTaxRateStartKubunName = "軽減税率開始後_旧フォーマット"
                For xIdxReducedTaxRate = 0 To UBound(xReducedTaxRateItem, 2)
                    If CLng(xReducedTaxRateItem(0, xIdxReducedTaxRate)) <> 0 _
                    Or CLng(xReducedTaxRateItem(1, xIdxReducedTaxRate)) <> 0 _
                    Or CLng(xReducedTaxRateItem(2, xIdxReducedTaxRate)) <> 0 _
                    Or CLng(xReducedTaxRateItem(3, xIdxReducedTaxRate)) <> 0 _
                    Or CLng(xReducedTaxRateItem(4, xIdxReducedTaxRate)) <> 0 _
                    Or CLng(xReducedTaxRateItem(5, xIdxReducedTaxRate)) <> 0 _
                    Or CLng(xReducedTaxRateItem(6, xIdxReducedTaxRate)) <> 0 _
                    Or CLng(xReducedTaxRateItem(7, xIdxReducedTaxRate)) <> 0 _
                    Or CLng(xReducedTaxRateItem(8, xIdxReducedTaxRate)) <> 0 _
                    Or CLng(xReducedTaxRateItem(9, xIdxReducedTaxRate)) <> 0 Then
                        '軽減税率開始後_新フォーマット
                        xReducedTaxRateStartKubun = X_CON_REDUCED_TAX_RATE_START_KUBUN_AFTER_NEW
                        xReducedTaxRateStartKubunName = "軽減税率開始後_新フォーマット"
                        Exit For
                    End If
                Next
            Case SQL_DATA_NONE
                '[Z_TEC取引別精算]がデータ無しの場合、POS日別売上Fの登録は行わないが軽減税率開始後_新フォーマットをセットしておく
                xReducedTaxRateStartKubun = X_CON_REDUCED_TAX_RATE_START_KUBUN_AFTER_NEW
            Case SQL_NG
                Exit Function
        End Select
    Else
        '軽減税率開始前
        xReducedTaxRateStartKubun = X_CON_REDUCED_TAX_RATE_START_KUBUN_BEFORE
        xReducedTaxRateStartKubunName = "軽減税率開始前"
    End If
    Call csPutLog("afGet_ReducedTaxRateSql", "【軽減税率開始日：" & vReducedTaxRateStartDate & "】 【売上日：" & agstrKey(2, vIdx) & "】 " & xReducedTaxRateStartKubunName, agPosExeID, CInt(agLogFlg))
                
    '初期化(軽減税率対応項目)
    rReducedTaxRateSql(0, 0) = "0"  '外税対象売上_標準税率分
    rReducedTaxRateSql(1, 0) = "0"  '外税対象売上_軽減税率分
    rReducedTaxRateSql(0, 1) = "0"  '内税対象売上_標準税率分
    rReducedTaxRateSql(1, 1) = "0"  '内税対象売上_軽減税率分
    rReducedTaxRateSql(0, 2) = "0"  '消費税_標準税率分
    rReducedTaxRateSql(1, 2) = "0"  '消費税_軽減税率分
    rReducedTaxRateSql(0, 3) = "0"  '内税消費税_標準税率分
    rReducedTaxRateSql(1, 3) = "0"  '内税消費税_軽減税率分
    
    Select Case xReducedTaxRateStartKubun
        Case X_CON_REDUCED_TAX_RATE_START_KUBUN_AFTER_OLD
            '軽減税率開始後かつ旧フォーマット
            rReducedTaxRateSql(0, 0) = "SUM(課税1対象額金額)"   '外税対象売上_標準税率分
            rReducedTaxRateSql(1, 0) = "0"                      '外税対象売上_軽減税率分
            rReducedTaxRateSql(0, 1) = "SUM(課税2対象額金額)"   '内税対象売上_標準税率分
            rReducedTaxRateSql(1, 1) = "0"                      '内税対象売上_軽減税率分
            rReducedTaxRateSql(0, 2) = "SUM(税合計金額)"        '消費税_標準税率分
            rReducedTaxRateSql(1, 2) = "0"                      '消費税_軽減税率分
            rReducedTaxRateSql(0, 3) = "SUM(課税2税額金額)"     '内税消費税_標準税率分
            rReducedTaxRateSql(1, 3) = "0"                      '内税消費税_軽減税率分
        Case X_CON_REDUCED_TAX_RATE_START_KUBUN_AFTER_NEW
            '軽減税率開始後かつ新フォーマット
            xSql = ""
            xSql = xSql & " SELECT"
            xSql = xSql & "   税種類CD"
            xSql = xSql & "   , CASE WHEN ISNULL(新税種類開始日, '9999/99/99') > '" & agstrKey(2, vIdx) & "' THEN 消費税区分 ELSE 新消費税区分 END 消費税区分"
            xSql = xSql & "   , CASE WHEN ISNULL(新税種類開始日, '9999/99/99') > '" & agstrKey(2, vIdx) & "' THEN 消費税率区分 ELSE 新消費税率区分 END 消費税率区分"
            xSql = xSql & " FROM M_売上ﾃﾞｰﾀ取込_税種類設定 WITH(NOLOCK)"
            xSql = xSql & "   LEFT JOIN M_売上ﾃﾞｰﾀ取込管理_付加情報 WITH(NOLOCK)"
            xSql = xSql & "     ON M_売上ﾃﾞｰﾀ取込管理_付加情報.企業CD = M_売上ﾃﾞｰﾀ取込_税種類設定.企業CD"
            xSql = xSql & "     AND M_売上ﾃﾞｰﾀ取込管理_付加情報.店舗CD = M_売上ﾃﾞｰﾀ取込_税種類設定.店舗CD"
            xSql = xSql & "     AND M_売上ﾃﾞｰﾀ取込管理_付加情報. POS種別 = M_売上ﾃﾞｰﾀ取込_税種類設定.POS種別"
            xSql = xSql & " WHERE"
            xSql = xSql & "   M_売上ﾃﾞｰﾀ取込_税種類設定.企業CD = " & agstrKey(0, vIdx)
            xSql = xSql & "   AND M_売上ﾃﾞｰﾀ取込_税種類設定.POS種別 IN (0, 14)"
            xSql = xSql & "   AND ("
            xSql = xSql & "     M_売上ﾃﾞｰﾀ取込_税種類設定.店舗CD = " & agstrKey(1, vIdx)
            xSql = xSql & "     OR ("
            xSql = xSql & "       M_売上ﾃﾞｰﾀ取込_税種類設定.店舗CD = 0"
            xSql = xSql & "       AND NOT EXISTS ("
            xSql = xSql & "         SELECT * "
            xSql = xSql & "         FROM M_売上ﾃﾞｰﾀ取込_税種類設定 WITH(NOLOCK)"
            xSql = xSql & "         WHERE 企業CD = " & agstrKey(0, vIdx)
            xSql = xSql & "         AND 店舗CD = " & agstrKey(1, vIdx)
            xSql = xSql & "         AND POS種別 IN (0, 14)"
            xSql = xSql & "       )"
            xSql = xSql & "     )"
            xSql = xSql & "   )"
            Select Case cDaoSel2Mem(xSql, xTaxType())
                Case SQL_SUCCESS
                    For xIdxReducedTaxRate = 0 To UBound(xTaxType, 2)
                        '外税かつ標準税率
                        If xTaxType(1, xIdxReducedTaxRate) = "0" And xTaxType(2, xIdxReducedTaxRate) = "1" Then
                            '外税対象売上_標準税率分
                            rReducedTaxRateSql(0, 0) = rReducedTaxRateSql(0, 0) & "+SUM(軽減税率用_課税" & xTaxType(0, xIdxReducedTaxRate) & "対象額金額)"
                            '消費税_標準税率分
                            rReducedTaxRateSql(0, 2) = rReducedTaxRateSql(0, 2) & "+SUM(軽減税率用_課税" & xTaxType(0, xIdxReducedTaxRate) & "税額金額)"
                        End If
                        '外税かつ軽減税率
                        If xTaxType(1, xIdxReducedTaxRate) = "0" And xTaxType(2, xIdxReducedTaxRate) = "0" Then
                            '外税対象売上_軽減税率分
                            rReducedTaxRateSql(1, 0) = rReducedTaxRateSql(1, 0) & "+SUM(軽減税率用_課税" & xTaxType(0, xIdxReducedTaxRate) & "対象額金額)"
                            '消費税_軽減税率分
                            rReducedTaxRateSql(1, 2) = rReducedTaxRateSql(1, 2) & "+SUM(軽減税率用_課税" & xTaxType(0, xIdxReducedTaxRate) & "税額金額)"
                        End If
                        '内税かつ標準税率
                        If xTaxType(1, xIdxReducedTaxRate) = "1" And xTaxType(2, xIdxReducedTaxRate) = "1" Then
                            '内税対象売上_標準税率分
                            rReducedTaxRateSql(0, 1) = rReducedTaxRateSql(0, 1) & "+SUM(軽減税率用_課税" & xTaxType(0, xIdxReducedTaxRate) & "対象額金額)"
                            '消費税_標準税率分
                            rReducedTaxRateSql(0, 2) = rReducedTaxRateSql(0, 2) & "+SUM(軽減税率用_課税" & xTaxType(0, xIdxReducedTaxRate) & "税額金額)"
                            '内税消費税_標準税率分
                            rReducedTaxRateSql(0, 3) = rReducedTaxRateSql(0, 3) & "+SUM(軽減税率用_課税" & xTaxType(0, xIdxReducedTaxRate) & "税額金額)"
                        End If
                        '内税かつ軽減税率
                        If xTaxType(1, xIdxReducedTaxRate) = "1" And xTaxType(2, xIdxReducedTaxRate) = "0" Then
                            '内税対象売上_軽減税率分
                            rReducedTaxRateSql(1, 1) = rReducedTaxRateSql(1, 1) & "+SUM(軽減税率用_課税" & xTaxType(0, xIdxReducedTaxRate) & "対象額金額)"
                            '消費税_軽減税率分
                            rReducedTaxRateSql(1, 2) = rReducedTaxRateSql(1, 2) & "+SUM(軽減税率用_課税" & xTaxType(0, xIdxReducedTaxRate) & "税額金額)"
                            '内税消費税_軽減税率分
                            rReducedTaxRateSql(1, 3) = rReducedTaxRateSql(1, 3) & "+SUM(軽減税率用_課税" & xTaxType(0, xIdxReducedTaxRate) & "税額金額)"
                        End If
                    Next
                Case SQL_DATA_NONE
                    'デフォルト設定
                    rReducedTaxRateSql(0, 0) = "SUM(軽減税率用_課税3対象額金額)"                                '外税対象売上_標準税率分
                    rReducedTaxRateSql(1, 0) = "SUM(軽減税率用_課税1対象額金額)"                                '外税対象売上_軽減税率分
                    rReducedTaxRateSql(0, 1) = "SUM(軽減税率用_課税4対象額金額)"                                '内税対象売上_標準税率分
                    rReducedTaxRateSql(1, 1) = "SUM(軽減税率用_課税2対象額金額)"                                '内税対象売上_軽減税率分
                    rReducedTaxRateSql(0, 2) = "SUM(軽減税率用_課税3税額金額)+SUM(軽減税率用_課税4税額金額)"    '消費税_標準税率分
                    rReducedTaxRateSql(1, 2) = "SUM(軽減税率用_課税1税額金額)+SUM(軽減税率用_課税2税額金額)"    '消費税_軽減税率分
                    rReducedTaxRateSql(0, 3) = "SUM(軽減税率用_課税4税額金額)"                                  '内税消費税_標準税率分
                    rReducedTaxRateSql(1, 3) = "SUM(軽減税率用_課税2税額金額)"                                  '内税消費税_軽減税率分
                Case SQL_NG
                    Exit Function
            End Select
    End Select

    afGet_ReducedTaxRateSql = True

End Function

Private Function afChk_Uri(ByVal pNow As String) As Boolean
'************************************************************************
'*  関数名　　: afChk_Uri(pNow As String) As Boolean
'*  版数　　　: 001
'*  機能概要　: 売上日チェック(Z_TEC取引別精算)・保留テーブル登録(AK_日別売上F･AK_日別売上支払明細F)
'*  引数　　　: pNow：更新日付
'*  戻り値　　: True：正常 False：エラー
'*  備考　　　: 正常：
'*  　　　　　: 1.日別売上データに同一売上日のデータがない AND SYSTEM日付 <= 7Day
'*  　　　　　: 2.日別売上データに同一売上日のデータが存在 AND CSV.総売上=A_日別売上F.総売上
'*  　　　　　: 異常:
'*  　　　　　: 上記、1.以外
'*  　　　　　: 保留テーブル(AK_＊＊＊)に保存  ※CSV.売上日 = AK_＊＊＊.売上日 が存在しない場合
'*  更新履歴　: 2006/05/12 Rev 6.5.12 新規作成 by 安倍
'*          　: 2011/09/04 Rev 11.9.4 値割引税項目追加対応 by 土井
'*          　: 2013/03/21 Rev 13.3.21 店内飲食/持ち帰りデータの取込み処理追加（虎Corp.対応） by 福岡
'*          　: Rev 13.7.22            足しこみ処理に「5：掛売」が含まれていなかったバグ対応  by 土井
'*          　: 2016/07/08 Rev 16.7.8  [No.16_027] TEC標準フォーマット取込（項目順修正）M_売上区分>3⇒M_売上区分>1に変更 by 江崎
'*  　　　　　: 2017/03/15 Rev 17.3.15 TECPOS 客層別売上集信対応 売上ﾃﾞｰﾀ取込管理.支払明細取込ﾌﾗｸﾞ、値引明細取込ﾌﾗｸﾞ、時間別ﾒﾆｭｰ取込ﾌﾗｸﾞの判定追加 by 江崎
'*            : Rev 17.11.20 No.17_067  TEC_POS　サーバ優先時の仕様変更(s-721) by 西野
'*            : Rev 18.6.15  No.17_067  No.18_019  売上データダウンロード項目追加の件(s-843) by 藤本
'*            : Rev 19.8.2   No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 吉村み
'*            : Rev 19.10.30 No.19_038 売上の出金データ｛テックPOS（ST-98F）｝の税区分種別に自動的に「０」をセットしたい。(s-1010) by 吉村み
'************************************************************************
Dim xSql As String
Dim xInt As Integer
Dim xIdx As Long
Dim xUri As Currency
Dim xStr As String
Dim xFlg As Boolean
Dim xUriKbn() As String             '売上区分取得用
Dim xUriKbnSql(1, 4) As String      '支払明細用SQL
Dim xNebikiKbn() As String          '値引区分取得用
Dim xNebikiKbnSql(1, 2) As String   '値引明細用SQL
Dim xRow As Integer
Dim xRow2 As Integer
Dim xWhere As String
Dim xWhereOld As String
Dim xReducedTaxRateSql(1, 3) As String      '軽減税率対応項目用SQL
Dim xReducedTaxRateStartDate As String      '軽減税率開始日

On Error GoTo ErrorHandler

    afChk_Uri = False
    
    '[M_ｺﾝﾄﾛｰﾙ].[軽減税率開始日]を取得
    If Not cDaoGetData("M_ｺﾝﾄﾛｰﾙ", "軽減税率開始日", "", xReducedTaxRateStartDate) Then
        agstrDBError = Replace(dbErrDescription, "'", "")
        Call csErrorSet(agstrDBError, agSysError(), "afChk_Uri")    'ASPITﾒｰﾙ設定
    End If
    
    aglngKey = cGetArrayCount(agstrKey) - 1
    'Z_TEC取引別精算件数分繰り返し
                    
    For xIdx = 0 To aglngKey
        'エラー時、保留テーブルに同一データがない場合登録
        If agstrKey(4, xIdx) <> "NO" Then
            Erase xUriKbn
            xFlg = False
            '初期化(支払明細)
            xUriKbnSql(0, 0) = ",0"             'ｸﾚｼﾞｯﾄ回数
            xUriKbnSql(1, 0) = ",0"             'ｸﾚｼﾞｯﾄ金額
            xUriKbnSql(0, 1) = ",SUM(MEDIA釣回数)"  '金券回数
            xUriKbnSql(1, 1) = ",SUM(MEDIA釣金額)"  '金券金額
            xUriKbnSql(0, 2) = ",0"             'ｸｰﾎﾟﾝ釣有回数
            xUriKbnSql(1, 2) = ",0"             'ｸｰﾎﾟﾝ釣有金額
            xUriKbnSql(0, 3) = ",0"             'ｸｰﾎﾟﾝ釣無回数
            xUriKbnSql(1, 3) = ",0"             'ｸｰﾎﾟﾝ釣無金額
            xUriKbnSql(0, 4) = ",0"             '掛売回数
            xUriKbnSql(1, 4) = ",0"             '掛売金額
            xSql = "SELECT 売上区分CD,売上区分,ﾁｹｯﾄCD FROM M_売上区分"
            xSql = xSql & " WHERE 企業CD=" & agstrKey(0, xIdx) & " AND 店舗CD=" & agstrKey(1, xIdx)
            xSql = xSql & " AND POS区分=0"
            xSql = xSql & " AND 売上区分CD>1"
            Select Case cDaoSel2Mem(xSql, xUriKbn())
                Case SQL_SUCCESS
                    '店舗設定有り
                    xFlg = True
                Case SQL_DATA_NONE
                    xSql = "SELECT 売上区分CD,売上区分,ﾁｹｯﾄCD FROM M_売上区分"
                    xSql = xSql & " WHERE 企業CD=" & agstrKey(0, xIdx) & " AND 店舗CD=0"
                    xSql = xSql & " AND POS区分=0"
                    xSql = xSql & " AND 売上区分CD>1"
                    Select Case cDaoSel2Mem(xSql, xUriKbn())
                        Case SQL_SUCCESS
                            '企業設定有り
                            xFlg = True
                        Case SQL_DATA_NONE
                            '企業設定,店舗設定共に無し
                        Case SQL_NG
                            agstrDBError = Replace(dbErrDescription, "'", "")
                            Call csErrorSet(agstrDBError, agSysError(), "afChk_Uri")    'ASPITﾒｰﾙ設定
                    End Select
                Case SQL_NG
                    agstrDBError = Replace(dbErrDescription, "'", "")
                    Call csErrorSet(agstrDBError, agSysError(), "afChk_Uri")    'ASPITﾒｰﾙ設定
            End Select

            If xFlg Then
                '売上区分ﾏｽﾀ有り
                For xRow = 0 To UBound(xUriKbn, 2)
                    'Rev 13.7.22 足しこみ処理に「5：掛売」が含まれていなかったバグ対応
                    'If CInt(xUriKbn(1, xRow)) < 5 Then
                    If CInt(xUriKbn(1, xRow)) > 0 And CInt(xUriKbn(1, xRow)) <= 5 Then
                        xUriKbnSql(0, xUriKbn(1, xRow) - 1) = xUriKbnSql(0, xUriKbn(1, xRow) - 1) & "+SUM(計" & xUriKbn(0, xRow) & "回数)"
                        xUriKbnSql(1, xUriKbn(1, xRow) - 1) = xUriKbnSql(1, xUriKbn(1, xRow) - 1) & "+SUM(計" & xUriKbn(0, xRow) & "金額)"
                    End If
                Next
            End If

            '初期化(値引明細)
            Erase xNebikiKbn
            xFlg = False
            xNebikiKbnSql(0, 0) = ",sum(税抜割引券支払合計回数)"  '割引回数
            xNebikiKbnSql(1, 0) = ",sum(税抜割引券支払合計金額)"  '割引金額
            xNebikiKbnSql(0, 1) = ",0"  '値引回数
            xNebikiKbnSql(1, 1) = ",0"  '値引金額
            xNebikiKbnSql(0, 2) = ",0"  '販促券回数
            xNebikiKbnSql(1, 2) = ",0"  '販促券金額
            
            '軽減税率対応項目用SQLを取得
            If Not afGet_ReducedTaxRateSql(xIdx, xReducedTaxRateStartDate, xReducedTaxRateSql) Then
                agstrDBError = Replace(dbErrDescription, "'", "")
                Call csErrorSet(agstrDBError, agSysError(), "afChk_Uri")    'ASPITﾒｰﾙ設定
            End If

            xSql = "INSERT INTO " & agstrKey(4, xIdx) & "POS日別売上F ("
            xSql = xSql & " 企業CD"
            xSql = xSql & " , 店舗CD"
            xSql = xSql & " , 売上日"
            xSql = xSql & " , 売上年度"
            xSql = xSql & " , 週CD"
            xSql = xSql & " , 曜日区分"
            xSql = xSql & " , 休日区分"
            xSql = xSql & " , 天候"
            xSql = xSql & " , 総売上"
            xSql = xSql & " , 割引件数"
            xSql = xSql & " , 割引金額"
            xSql = xSql & " , 値引件数"
            xSql = xSql & " , 値引金額"
            xSql = xSql & " , 販促券件数"
            xSql = xSql & " , 販促券金額"
            xSql = xSql & " , ｻｰﾋﾞｽ料"
            xSql = xSql & " , 純売上"
            xSql = xSql & " , 外税対象売上"
            xSql = xSql & " , 内税対象売上"
            xSql = xSql & " , 非課税対象売上"
            xSql = xSql & " , 消費税"
            xSql = xSql & " , 内税消費税"
            xSql = xSql & " , 組数"
            xSql = xSql & " , 客数"
            xSql = xSql & " , 現金売上件数"
            xSql = xSql & " , 現金売上金額"
            xSql = xSql & " , ｸﾚｼﾞｯﾄ売上件数"
            xSql = xSql & " , ｸﾚｼﾞｯﾄ売上金額"
            xSql = xSql & " , 金券売上件数"
            xSql = xSql & " , 金券売上金額"
            xSql = xSql & " , ｸｰﾎﾟﾝ売上釣銭あり件数"
            xSql = xSql & " , ｸｰﾎﾟﾝ売上釣銭あり金額"
            xSql = xSql & " , ｸｰﾎﾟﾝ売上釣銭なし件数"
            xSql = xSql & " , ｸｰﾎﾟﾝ売上釣銭なし金額"
            xSql = xSql & " , 掛売売上件数"
            xSql = xSql & " , 掛売売上金額"
            xSql = xSql & " , 端数値引件数"
            xSql = xSql & " , 端数値引金額"
            xSql = xSql & " , 戻し件数"
            xSql = xSql & " , 戻し金額"
            xSql = xSql & " , 訂正件数"
            xSql = xSql & " , 訂正金額"
            xSql = xSql & " , 準備金"
            xSql = xSql & " , 入金件数"
            xSql = xSql & " , 入金金額"
            xSql = xSql & " , 出金件数"
            xSql = xSql & " , 出金金額"
            xSql = xSql & " , 返金件数"
            xSql = xSql & " , 返金金額"
            xSql = xSql & " , ﾚｼﾞ残高"
            xSql = xSql & " , 銀行入金額"
            xSql = xSql & " , 釣銭回収額"
            xSql = xSql & " , 過不足"
            xSql = xSql & " , 仕入準備金"
            xSql = xSql & " , 仕入金"
            xSql = xSql & " , 繰越準備金"
            xSql = xSql & " , 入金後過不足"
            xSql = xSql & " , 金種10000"
            xSql = xSql & " , 金種5000"
            xSql = xSql & " , 金種2000"
            xSql = xSql & " , 金種1000"
            xSql = xSql & " , 金種500"
            xSql = xSql & " , 金種100"
            xSql = xSql & " , 金種50"
            xSql = xSql & " , 金種10"
            xSql = xSql & " , 金種5"
            xSql = xSql & " , 金種1"
            xSql = xSql & " , 値割引税"
            xSql = xSql & " , ﾕｰｻﾞID"
            xSql = xSql & " , 更新日付"
            xSql = xSql & " , 外税対象売上_標準税率分"
            xSql = xSql & " , 外税対象売上_軽減税率分"
            xSql = xSql & " , 内税対象売上_標準税率分"
            xSql = xSql & " , 内税対象売上_軽減税率分"
            xSql = xSql & " , 消費税_標準税率分"
            xSql = xSql & " , 消費税_軽減税率分"
            xSql = xSql & " , 内税消費税_標準税率分"
            xSql = xSql & " , 内税消費税_軽減税率分"
            xSql = xSql & " )"
            xSql = xSql & " SELECT 企業CD"
            xSql = xSql & ",店NO"
            xSql = xSql & ",営業日付"
            xSql = xSql & ",MIN(売上年度)"
            xSql = xSql & ",MIN(週CD)"
            xSql = xSql & ",MIN(曜日区分)"
            xSql = xSql & ",MIN(休日区分)"
            xSql = xSql & ",MIN(天候)"
            xSql = xSql & ",SUM(売上2金額 - 奉仕料1金額 - 奉仕料2金額)"
            xSql = xSql & xNebikiKbnSql(0, 0)                               '割引回数
            xSql = xSql & xNebikiKbnSql(1, 0)                               '割引金額
            xSql = xSql & xNebikiKbnSql(0, 1)                               '値引回数
            xSql = xSql & xNebikiKbnSql(1, 1)                               '値引金額
            xSql = xSql & xNebikiKbnSql(0, 2)                               '販促券回数
            xSql = xSql & xNebikiKbnSql(1, 2)                               '販促券金額
            xSql = xSql & ",SUM(奉仕料1金額 + 奉仕料2金額)"
            xSql = xSql & ",SUM(純売上金額)"
            xSql = xSql & ",SUM(課税1対象額金額)"
            xSql = xSql & ",SUM(課税2対象額金額)"
            xSql = xSql & ",SUM(非課税対象額金額)"
            xSql = xSql & ",SUM(税合計金額)"
            xSql = xSql & ",SUM(課税2税額金額)"
            xSql = xSql & ",SUM(総売上総組数)"
            xSql = xSql & ",SUM(純売上総客数)"
            xSql = xSql & ",SUM(計1回数)"
            xSql = xSql & ",SUM(計1金額)"
            xSql = xSql & xUriKbnSql(0, 0)                                  'ｸﾚｼﾞｯﾄ回数
            xSql = xSql & xUriKbnSql(1, 0)                                  'ｸﾚｼﾞｯﾄ金額
            xSql = xSql & xUriKbnSql(0, 1)                                  '金券回数
            xSql = xSql & xUriKbnSql(1, 1)                                  '金券金額
            xSql = xSql & xUriKbnSql(0, 2)                                  'ｸｰﾎﾟﾝ釣有回数
            xSql = xSql & xUriKbnSql(1, 2)                                  'ｸｰﾎﾟﾝ釣有金額
            xSql = xSql & xUriKbnSql(0, 3)                                  'ｸｰﾎﾟﾝ釣無回数
            xSql = xSql & xUriKbnSql(1, 3)                                  'ｸｰﾎﾟﾝ釣無金額
            xSql = xSql & xUriKbnSql(0, 4)                                  '掛売回数
            xSql = xSql & xUriKbnSql(1, 4)                                  '掛売金額
            xSql = xSql & ",SUM(端数値引回数)"
            xSql = xSql & ",SUM(端数値引金額)"
            xSql = xSql & ",SUM(一括取消回数)"
            xSql = xSql & ",SUM(一括取消金額)"
            xSql = xSql & ",SUM(取消回数)"
            xSql = xSql & ",SUM(取消金額)"
            xSql = xSql & ",SUM(釣銭準備金金額)"
            xSql = xSql & ",SUM(入金1回数)"
            xSql = xSql & ",SUM(入金1金額)"
            xSql = xSql & ",SUM(支払1回数)"
            xSql = xSql & ",SUM(支払1金額)"
            xSql = xSql & ",0"
            xSql = xSql & ",0"
            xSql = xSql & ",SUM(手持在高金額)"
            xSql = xSql & ",SUM(銀行入金額金額)"
            xSql = xSql & ",SUM(回収金額)"
            xSql = xSql & ",SUM(手持在高金額 - 現金在高金額)"
            xSql = xSql & ",0"
            xSql = xSql & ",0"
            xSql = xSql & ",0"
            xSql = xSql & ",0"
            xSql = xSql & ",0"
            xSql = xSql & ",0"
            xSql = xSql & ",0"
            xSql = xSql & ",0"
            xSql = xSql & ",0"
            xSql = xSql & ",0"
            xSql = xSql & ",0"
            xSql = xSql & ",0"
            xSql = xSql & ",0"
            xSql = xSql & ",0"
            xSql = xSql & ",0"  'Rev 11.9.4 値割引税 add
            xSql = xSql & ",'GAP620'"
            xSql = xSql & ",'" & pNow & "'"
            xSql = xSql & "," & xReducedTaxRateSql(0, 0)                    '外税対象売上_標準税率分
            xSql = xSql & "," & xReducedTaxRateSql(1, 0)                    '外税対象売上_軽減税率分
            xSql = xSql & "," & xReducedTaxRateSql(0, 1)                    '内税対象売上_標準税率分
            xSql = xSql & "," & xReducedTaxRateSql(1, 1)                    '内税対象売上_軽減税率分
            xSql = xSql & "," & xReducedTaxRateSql(0, 2)                    '消費税_標準税率分
            xSql = xSql & "," & xReducedTaxRateSql(1, 2)                    '消費税_軽減税率分
            xSql = xSql & "," & xReducedTaxRateSql(0, 3)                    '内税消費税_標準税率分
            xSql = xSql & "," & xReducedTaxRateSql(1, 3)                    '内税消費税_軽減税率分
            xSql = xSql & " FROM Z_TEC取引別精算"
            xSql = xSql & " WHERE 企業CD = " & agstrKey(0, xIdx)
            xSql = xSql & "   AND 営業日付 = '" & agstrKey(2, xIdx) & "'"
            xSql = xSql & "   AND 店NO = " & agstrKey(1, xIdx)
            xSql = xSql & "   AND 日計ZCT = " & agstrKey(5, xIdx)
            xSql = xSql & " GROUP BY 企業CD, 店NO, 営業日付,日計ZCT"
            adoConn.CommandTimeout = CON_ORIGIN_TIMEOUT
            adoConn.Execute xSql
            
            'M_売上ﾃﾞｰﾀ取込管理.支払明細取込ﾌﾗｸﾞ = 1のときのみINSERT
            If apintShiharaiInputFlg = P_CON_FLG_ON Then
              xSql = "INSERT INTO " & agstrKey(4, xIdx) & "POS日別売上支払明細F ("
              xSql = xSql & " 企業CD"
              xSql = xSql & " , 店舗CD"
              xSql = xSql & " , 売上日"
              xSql = xSql & " , 計0回数"
              xSql = xSql & " , 計0金額"
              xSql = xSql & " , 計1回数"
              xSql = xSql & " , 計1金額"
              xSql = xSql & " , 計2回数"
              xSql = xSql & " , 計2金額"
              xSql = xSql & " , 計3回数"
              xSql = xSql & " , 計3金額"
              xSql = xSql & " , 計4回数"
              xSql = xSql & " , 計4金額"
              xSql = xSql & " , 計5回数"
              xSql = xSql & " , 計5金額"
              xSql = xSql & " , 計6回数"
              xSql = xSql & " , 計6金額"
              xSql = xSql & " , 計7回数"
              xSql = xSql & " , 計7金額"
              xSql = xSql & " , 計8回数"
              xSql = xSql & " , 計8金額"
              xSql = xSql & " , 計9回数"
              xSql = xSql & " , 計9金額"
              xSql = xSql & " , 計10回数"
              xSql = xSql & " , 計10金額"
              xSql = xSql & " , 計11回数"
              xSql = xSql & " , 計11金額"
              xSql = xSql & " , 計12回数"
              xSql = xSql & " , 計12金額"
              xSql = xSql & " , 計13回数"
              xSql = xSql & " , 計13金額"
              xSql = xSql & " , 計14回数"
              xSql = xSql & " , 計14金額"
              xSql = xSql & " , 計15回数"
              xSql = xSql & " , 計15金額"
              xSql = xSql & " , 計16回数"
              xSql = xSql & " , 計16金額"
              xSql = xSql & " , 計17回数"
              xSql = xSql & " , 計17金額"
              xSql = xSql & " , 計18回数"
              xSql = xSql & " , 計18金額"
              xSql = xSql & " , 計19回数"
              xSql = xSql & " , 計19金額"
              xSql = xSql & " , 計20回数"
              xSql = xSql & " , 計20金額"
              xSql = xSql & " , 計21回数"
              xSql = xSql & " , 計21金額"
              xSql = xSql & " , ﾕｰｻﾞID"
              xSql = xSql & " , 更新日付"
              xSql = xSql & " )"
              xSql = xSql & " SELECT"
              xSql = xSql & " 企業CD"
              xSql = xSql & ",店NO"
              xSql = xSql & ",営業日付"
            '2008/10/09 ADD_S [券売機ICカード対応]テーブル定義変更による修正 by doi
              xSql = xSql & ",0"
              xSql = xSql & ",0"
            '2008/10/09 ADD_E
              xSql = xSql & ",SUM(計1回数)"
              xSql = xSql & ",SUM(計1金額)"
              xSql = xSql & ",SUM(計2回数)"
              xSql = xSql & ",SUM(計2金額)"
              xSql = xSql & ",SUM(計3回数)"
              xSql = xSql & ",SUM(計3金額)"
              xSql = xSql & ",SUM(計4回数)"
              xSql = xSql & ",SUM(計4金額)"
              xSql = xSql & ",SUM(計5回数)"
              xSql = xSql & ",SUM(計5金額)"
              xSql = xSql & ",SUM(計6回数)"
              xSql = xSql & ",SUM(計6金額)"
              xSql = xSql & ",SUM(計7回数)"
              xSql = xSql & ",SUM(計7金額)"
              xSql = xSql & ",SUM(計8回数)"
              xSql = xSql & ",SUM(計8金額)"
              xSql = xSql & ",SUM(計9回数)"
              xSql = xSql & ",SUM(計9金額)"
              xSql = xSql & ",SUM(計10回数)"
              xSql = xSql & ",SUM(計10金額)"
              xSql = xSql & ",SUM(計11回数)"
              xSql = xSql & ",SUM(計11金額)"
              xSql = xSql & ",SUM(計12回数)"
              xSql = xSql & ",SUM(計12金額)"
              xSql = xSql & ",SUM(計13回数)"
              xSql = xSql & ",SUM(計13金額)"
              xSql = xSql & ",SUM(計14回数)"
              xSql = xSql & ",SUM(計14金額)"
              xSql = xSql & ",SUM(計15回数)"
              xSql = xSql & ",SUM(計15金額)"
              xSql = xSql & ",SUM(計16回数)"
              xSql = xSql & ",SUM(計16金額)"
              xSql = xSql & ",SUM(計17回数)"
              xSql = xSql & ",SUM(計17金額)"
              xSql = xSql & ",SUM(計18回数)"
              xSql = xSql & ",SUM(計18金額)"
              xSql = xSql & ",SUM(計19回数)"
              xSql = xSql & ",SUM(計19金額)"
              xSql = xSql & ",SUM(計20回数)"
              xSql = xSql & ",SUM(計20金額)"
              xSql = xSql & ",0"
              xSql = xSql & ",0"
              xSql = xSql & ",'GAP620'"
              xSql = xSql & ",'" & pNow & "'"
              xSql = xSql & " FROM Z_TEC取引別精算"
              xSql = xSql & " WHERE 企業CD = " & agstrKey(0, xIdx)
              xSql = xSql & "   AND 営業日付 = '" & agstrKey(2, xIdx) & "'"
              xSql = xSql & "   AND 店NO = " & agstrKey(1, xIdx)
              xSql = xSql & "   AND 日計ZCT = " & agstrKey(5, xIdx)
              xSql = xSql & " GROUP BY 企業CD, 店NO, 営業日付,日計ZCT"
              adoConn.CommandTimeout = CON_ORIGIN_TIMEOUT
              adoConn.Execute xSql
            End If
            
            'M_売上ﾃﾞｰﾀ取込管理.値引明細取込ﾌﾗｸﾞ = 1のときのみINSERT
            If apintNebikiInputFlg = P_CON_FLG_ON Then
                xSql = "INSERT INTO " & agstrKey(4, xIdx) & "POS日別値引明細F ("
                xSql = xSql & " 企業CD"
                xSql = xSql & " , 店舗CD"
                xSql = xSql & " , 売上日"
                xSql = xSql & " , 単品値引回数"
                xSql = xSql & " , 単品値引金額"
                xSql = xSql & " , 値引1回数"
                xSql = xSql & " , 値引1金額"
                xSql = xSql & " , 値引2回数"
                xSql = xSql & " , 値引2金額"
                xSql = xSql & " , 値引3回数"
                xSql = xSql & " , 値引3金額"
                xSql = xSql & " , 値引4回数"
                xSql = xSql & " , 値引4金額"
                xSql = xSql & " , 値引5回数"
                xSql = xSql & " , 値引5金額"
                xSql = xSql & " , 値引6回数"
                xSql = xSql & " , 値引6金額"
                xSql = xSql & " , 値引7回数"
                xSql = xSql & " , 値引7金額"
                xSql = xSql & " , 値引8回数"
                xSql = xSql & " , 値引8金額"
                xSql = xSql & " , 値引9回数"
                xSql = xSql & " , 値引9金額"
                xSql = xSql & " , 値引10回数"
                xSql = xSql & " , 値引10金額"
                xSql = xSql & " , 値引11回数"
                xSql = xSql & " , 値引11金額"
                xSql = xSql & " , 値引12回数"
                xSql = xSql & " , 値引12金額"
                xSql = xSql & " , 値引13回数"
                xSql = xSql & " , 値引13金額"
                xSql = xSql & " , 値引14回数"
                xSql = xSql & " , 値引14金額"
                xSql = xSql & " , 値引15回数"
                xSql = xSql & " , 値引15金額"
                xSql = xSql & " , ﾕｰｻﾞID"
                xSql = xSql & " , 更新日付"
                xSql = xSql & " )"
                xSql = xSql & " SELECT"
                xSql = xSql & " 企業CD"
                xSql = xSql & ",店NO"
                xSql = xSql & ",営業日付"
                xSql = xSql & ",0"
                xSql = xSql & ",0"
                xSql = xSql & ",SUM(割引1回数)"
                xSql = xSql & ",SUM(割引1金額)"
                xSql = xSql & ",SUM(割引2回数)"
                xSql = xSql & ",SUM(割引2金額)"
                xSql = xSql & ",SUM(割引3回数)"
                xSql = xSql & ",SUM(割引3金額)"
                xSql = xSql & ",SUM(割引4回数)"
                xSql = xSql & ",SUM(割引4金額)"
                xSql = xSql & ",SUM(割引5回数)"
                xSql = xSql & ",SUM(割引5金額)"
                xSql = xSql & ",SUM(割引6回数)"
                xSql = xSql & ",SUM(割引6金額)"
                xSql = xSql & ",SUM(割引7回数)"
                xSql = xSql & ",SUM(割引7金額)"
                xSql = xSql & ",SUM(割引8回数)"
                xSql = xSql & ",SUM(割引8金額)"
                xSql = xSql & ",SUM(割引9回数)"
                xSql = xSql & ",SUM(割引9金額)"
                xSql = xSql & ",SUM(割引10回数)"
                xSql = xSql & ",SUM(割引10金額)"
                xSql = xSql & ",SUM(割引11回数)"
                xSql = xSql & ",SUM(割引11金額)"
                xSql = xSql & ",SUM(割引12回数)"
                xSql = xSql & ",SUM(割引12金額)"
                xSql = xSql & ",SUM(割引13回数)"
                xSql = xSql & ",SUM(割引13金額)"
                xSql = xSql & ",SUM(割引14回数)"
                xSql = xSql & ",SUM(割引14金額)"
                xSql = xSql & ",SUM(割引15回数)"
                xSql = xSql & ",SUM(割引15金額)"
                xSql = xSql & ",'GAP620'"
                xSql = xSql & ",'" & pNow & "'"
                xSql = xSql & " FROM Z_TEC取引別精算"
                xSql = xSql & " WHERE 企業CD = " & agstrKey(0, xIdx)
                xSql = xSql & "   AND 営業日付 = '" & agstrKey(2, xIdx) & "'"
                xSql = xSql & "   AND 店NO = " & agstrKey(1, xIdx)
                xSql = xSql & "   AND 日計ZCT = " & agstrKey(5, xIdx)
                xSql = xSql & " GROUP BY 企業CD, 店NO, 営業日付,日計ZCT"
                adoConn.CommandTimeout = CON_ORIGIN_TIMEOUT
                adoConn.Execute xSql
            End If

            'M_売上ﾃﾞｰﾀ取込管理.時間別ﾒﾆｭｰ取込ﾌﾗｸﾞ = 1のときのみINSERT
            If apintJikanMenuInputFlg = P_CON_FLG_ON Then
            
                xSql = "insert into " & agstrKey(4, xIdx) & "POS日別時間別ﾒﾆｭｰF ("
                xSql = xSql & " 企業CD"
                xSql = xSql & " , 店舗CD"
                xSql = xSql & " , 売上日"
                xSql = xSql & " , 売上時"
                xSql = xSql & " , 売上分"
                xSql = xSql & " , ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
                xSql = xSql & " , ﾒﾆｭｰ部門CD"
                xSql = xSql & " , ﾒﾆｭｰCD"
                xSql = xSql & " , ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称"
                xSql = xSql & " , ﾒﾆｭｰ部門名称"
                xSql = xSql & " , ﾒﾆｭｰ名称"
                xSql = xSql & " , 売価"
                xSql = xSql & " , 原価"
                xSql = xSql & " , O数量"
                xSql = xSql & " , O売価金額"
                xSql = xSql & " , O原価金額"
                xSql = xSql & " , S数量"
                xSql = xSql & " , S売価金額"
                xSql = xSql & " , S原価金額"
                xSql = xSql & " , ﾕｰｻﾞID"
                xSql = xSql & " , 更新日付"
                xSql = xSql & " )"
                xSql = xSql & " select "
                xSql = xSql & "    企業CD, "
                xSql = xSql & "    店NO, "
                xSql = xSql & "    営業日付, "
                xSql = xSql & "    Left(時刻, 2), "
                xSql = xSql & "    Right(時刻, 2), "
                xSql = xSql & apMenuSql.MenuSystem1 'ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,ﾒﾆｭｰ部門CD
                xSql = xSql & "    MENU_CD, "
                xSql = xSql & apMenuSql.MenuSystem2 'ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称,ﾒﾆｭｰ部門名称
                xSql = xSql & apMenuSql.MenuName    'ﾒﾆｭｰ名称
                xSql = xSql & "    売価, "
                xSql = xSql & apMenuSql.Cost        '原価
                xSql = xSql & "    sum(O数量), "
                xSql = xSql & "    sum(O売価金額), "
                xSql = xSql & "    sum(O原価金額), "
                xSql = xSql & "    sum(S数量), "
                xSql = xSql & "    sum(S売価金額), "
                xSql = xSql & "    sum(S原価金額), "
    ''            xSql = xSql & " ,   O数量 "
    ''            xSql = xSql & " ,   O売価金額 "
    ''            xSql = xSql & " ,   O原価金額 "
    ''            xSql = xSql & " ,   S数量 "
    ''            xSql = xSql & " ,   S売価金額 "
    ''            xSql = xSql & " ,   S原価金額 "
                xSql = xSql & "    'GAP620', "
                xSql = xSql & "    '" & pNow & "' "
                xSql = xSql & " from Z_TEC日別時間別ﾒﾆｭｰ精算 "
                xSql = xSql & " where 企業CD = " & agstrKey(0, xIdx)
                xSql = xSql & " and 店NO = " & agstrKey(1, xIdx)
                xSql = xSql & " and 営業日付 = '" & agstrKey(2, xIdx) & "' "
                xSql = xSql & " and 日計ZCT = " & agstrKey(5, xIdx)
                xSql = xSql & " group by 企業CD, 店NO, 営業日付, 時刻 "
                xSql = xSql & ", MENU_CD, 売価 "
                xSql = xSql & apMenuSql.Grouping    'GROUP化
                adoConn.CommandTimeout = CON_ORIGIN_TIMEOUT
                adoConn.Execute xSql
            End If

            xSql = "INSERT INTO " & agstrKey(4, xIdx) & "POS日別売上F2 ("
            xSql = xSql & "  [企業CD]"
            xSql = xSql & "  , [店舗CD]"
            xSql = xSql & "  , [売上日]"
            xSql = xSql & "  , [販促対象売上]"
            xSql = xSql & "  , [立替金]"
            xSql = xSql & "  , [領収証発行金額]"
            xSql = xSql & "  , [報告除外数]"
            xSql = xSql & "  , [報告除外金額]"
            xSql = xSql & "  , [店内飲食合計内税抜]"
            xSql = xSql & "  , [店内飲食合計内税込]"
            xSql = xSql & "  , [店内飲食外税対象]"
            xSql = xSql & "  , [店内飲食内税対象内税抜]"
            xSql = xSql & "  , [店内飲食内税対象内税込]"
            xSql = xSql & "  , [店内飲食非課税対象]"
            xSql = xSql & "  , [ﾃｲｸｱｳﾄ合計内税抜]"
            xSql = xSql & "  , [ﾃｲｸｱｳﾄ合計内税込]"
            xSql = xSql & "  , [ﾃｲｸｱｳﾄ外税対象]"
            xSql = xSql & "  , [ﾃｲｸｱｳﾄ内税対象内税抜]"
            xSql = xSql & "  , [ﾃｲｸｱｳﾄ内税対象内税込]"
            xSql = xSql & "  , [ﾃｲｸｱｳﾄ非課税対象]"
            xSql = xSql & "  , [店頭売上合計内税抜]"
            xSql = xSql & "  , [店頭売上合計内税込]"
            xSql = xSql & "  , [店頭売上外税対象]"
            xSql = xSql & "  , [店頭売上内税対象内税抜]"
            xSql = xSql & "  , [店頭売上内税対象内税込]"
            xSql = xSql & "  , [店頭売上非課税対象]"
            xSql = xSql & "  , [店内飲食客数]"
            xSql = xSql & "  , [ﾃｲｸｱｳﾄ客数]"
            xSql = xSql & "  , [店内飲食のみ取引客数]"
            xSql = xSql & "  , [ﾃｲｸｱｳﾄのみ取引客数]"
            xSql = xSql & "  , [ﾊﾝﾃﾞｨﾒﾆｭｰ取消件数]"
            xSql = xSql & "  , [ﾊﾝﾃﾞｨﾒﾆｭｰ取消金額]"
            xSql = xSql & "  , [会計前一括取消件数]"
            xSql = xSql & "  , [会計前一括取消金額]"
            xSql = xSql & "  , [ﾕｰｻﾞID]"
            xSql = xSql & "  , [更新日付]"
            xSql = xSql & ")"
            xSql = xSql & " SELECT Z_TEC取引別精算INOUT.企業CD"
            xSql = xSql & ",Z_TEC取引別精算INOUT.店NO"
            xSql = xSql & ",Z_TEC取引別精算INOUT.営業日付"
            xSql = xSql & ",0"
            xSql = xSql & ",0"
            xSql = xSql & ",0"
            xSql = xSql & ",0"
            xSql = xSql & ",0"
            xSql = xSql & ",SUM(店内飲食合計内税抜)"
            xSql = xSql & ",SUM(店内飲食合計内税込)"
            xSql = xSql & ",SUM(店内飲食外税対象)"
            xSql = xSql & ",SUM(店内飲食内税対象内税抜)"
            xSql = xSql & ",SUM(店内飲食内税対象内税込)"
            xSql = xSql & ",SUM(店内飲食非課税対象)"
            xSql = xSql & ",SUM(ﾃｲｸｱｳﾄ合計内税抜)"
            xSql = xSql & ",SUM(ﾃｲｸｱｳﾄ合計内税込)"
            xSql = xSql & ",SUM(ﾃｲｸｱｳﾄ外税対象)"
            xSql = xSql & ",SUM(ﾃｲｸｱｳﾄ内税対象内税抜)"
            xSql = xSql & ",SUM(ﾃｲｸｱｳﾄ内税対象内税込)"
            xSql = xSql & ",SUM(ﾃｲｸｱｳﾄ非課税対象)"
            xSql = xSql & ",SUM(店頭売上合計内税抜)"
            xSql = xSql & ",SUM(店頭売上合計内税込)"
            xSql = xSql & ",SUM(店頭売上外税対象)"
            xSql = xSql & ",SUM(店頭売上内税対象内税抜)"
            xSql = xSql & ",SUM(店頭売上内税対象内税込)"
            xSql = xSql & ",SUM(店頭売上非課税対象)"
            xSql = xSql & ",SUM(店内飲食客数)"
            xSql = xSql & ",SUM(ﾃｲｸｱｳﾄ客数)"
            xSql = xSql & ",SUM(店内飲食のみ取引客数)"
            xSql = xSql & ",SUM(ﾃｲｸｱｳﾄのみ取引客数)"
            xSql = xSql & ",SUM(ﾊﾝﾃﾞｨﾒﾆｭｰ取消件数)"
            xSql = xSql & ",SUM(ﾊﾝﾃﾞｨﾒﾆｭｰ取消金額)"
            xSql = xSql & ",SUM(会計前一括取消件数) + SUM(ISNULL(取引中止.件数,0)) "
            xSql = xSql & ",SUM(会計前一括取消金額) + SUM(ISNULL(取引中止.金額,0)) "
            xSql = xSql & ",'GAP620'"
            xSql = xSql & ",'" & pNow & "'"
            xSql = xSql & "  FROM Z_TEC取引別精算INOUT"
            '取引中止の件数と金額については日計ﾌｧｲﾙに値が無いため、ﾚｼｰﾄ単位である合計ﾄﾗﾝｻﾞｸｼｮﾝﾌｧｲﾙよりデータを集約して合算する
            xSql = xSql & "  LEFT JOIN ( "
            xSql = xSql & "    SELECT 企業CD ,営業日付 ,店番 "
            xSql = xSql & "      ,COUNT(*) AS 件数 "
            xSql = xSql & "      ,ISNULL(SUM(請求金額),0) AS 金額 "
            xSql = xSql & "    FROM Z_TEC合計ﾄﾗﾝｻﾞｸｼｮﾝ "
            xSql = xSql & "    WHERE "
            xSql = xSql & "      Z_TEC合計ﾄﾗﾝｻﾞｸｼｮﾝ.取引種別 = " & P_CON_COL_TORIHIKISYUBETSU_TORIHIKI_CHUSHI
            xSql = xSql & "    GROUP BY 企業CD ,営業日付 ,店番 "
            xSql = xSql & "  ) 取引中止 "
            xSql = xSql & "  ON Z_TEC取引別精算INOUT.企業CD = 取引中止.企業CD "
            xSql = xSql & " AND Z_TEC取引別精算INOUT.営業日付 = 取引中止.営業日付 "
            xSql = xSql & " AND Z_TEC取引別精算INOUT.店NO = 取引中止.店番 "
            xSql = xSql & " WHERE Z_TEC取引別精算INOUT.企業CD = " & agstrKey(0, xIdx)
            xSql = xSql & "   AND Z_TEC取引別精算INOUT.営業日付 = '" & agstrKey(2, xIdx) & "'"
            xSql = xSql & "   AND Z_TEC取引別精算INOUT.店NO = " & agstrKey(1, xIdx)
            xSql = xSql & "   AND 日計ZCT = " & agstrKey(5, xIdx)
            xSql = xSql & " GROUP BY "
            xSql = xSql & "   Z_TEC取引別精算INOUT.企業CD "
            xSql = xSql & "  ,Z_TEC取引別精算INOUT.店NO "
            xSql = xSql & "  ,Z_TEC取引別精算INOUT.営業日付 "
            xSql = xSql & "  ,Z_TEC取引別精算INOUT.日計ZCT "
            adoConn.CommandTimeout = CON_ORIGIN_TIMEOUT
            adoConn.Execute xSql
        End If
    Next xIdx

    afChk_Uri = True
    Exit Function

ErrorHandler:
    agstrDBError = Replace(Err.Description, "'", "")
    Call csErrorSet(agstrDBError, agSysError(), "afChk_Uri")    'ASPITﾒｰﾙ設定
End Function

Private Function afChk_Time(ByVal pNow As String) As Boolean
'************************************************************************
'*  関数名　　: afChk_Time(pNow As String) As Boolean
'*  版数　　　: 001
'*  機能概要　: 売上日チェック(Z_TEC時間別精算･Z_TEC時間別会計精算)・保留テーブル登録(AK_日別時間売上F)
'*  引数　　　: pNow：更新日付
'*  戻り値　　: True：正常 False：エラー
'*  備考　　　: 正常：
'*  　　　　　: 1.日別売上データに同一売上日のデータがない AND SYSTEM日付 <= 7Day
'*  　　　　　: 2.日別売上データに同一売上日のデータが存在 AND CSV.総売上=A_日別売上F.総売上
'*  　　　　　: 異常:
'*  　　　　　: 上記、1.以外
'*  　　　　　: 保留テーブル(AK_＊＊＊)に保存  ※CSV.売上日 = AK_＊＊＊.売上日 が存在しない場合
'*  更新履歴　: 2006/05/12 Rev 6.5.12 新規作成 by 安倍
'*          　: 2013/03/21 Rev 13.3.21 店内飲食/持ち帰りデータの取込み処理追加（虎Corp.対応） by 福岡
'*  　　　　　: 2017/03/15 Rev 17.3.15 TECPOS 客層別売上集信対応 売上ﾃﾞｰﾀ取込管理.時間別取込ﾌﾗｸﾞの判定追加 by 江崎
'*  　　　　　: Rev 19.8.2 No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 吉村み
'************************************************************************
Dim xSql As String
Dim xIdx As Long

On Error GoTo ErrorHandler

    afChk_Time = False


    For xIdx = 0 To aglngKey
        If agstrKey(4, xIdx) <> "NO" Then
        
            'M_売上ﾃﾞｰﾀ取込管理.時間別取込ﾌﾗｸﾞ = 1のときのみINSERT
            If apintJikanInputFlg = P_CON_FLG_ON Then
                xSql = "INSERT INTO " & agstrKey(4, xIdx) & "POS日別時間売上F ("
                xSql = xSql & " 企業CD"
                xSql = xSql & " , 店舗CD"
                xSql = xSql & " , 売上日"
                xSql = xSql & " , 時間"
                xSql = xSql & " , 分"
                xSql = xSql & " , O組数"
                xSql = xSql & " , O客数"
                xSql = xSql & " , O金額"
                xSql = xSql & " , S組数"
                xSql = xSql & " , S客数"
                xSql = xSql & " , S金額"
                xSql = xSql & " , ﾕｰｻﾞID"
                xSql = xSql & " , 更新日付"
                xSql = xSql & " )"
                xSql = xSql & " SELECT "
                xSql = xSql & " S_精算.企業CD,"
                xSql = xSql & " S_精算.店NO,"
                xSql = xSql & " S_精算.営業日付,"
                xSql = xSql & " LEFT(S_精算.時間帯設定DATA, 2),"
                xSql = xSql & " SUBSTRING (S_精算.時間帯設定DATA, 4, 2),"
                xSql = xSql & " O_精算.点数組数,"
                xSql = xSql & " O_精算.客数,"
                xSql = xSql & " O_精算.金額,"
                xSql = xSql & " S_精算.点数組数,"
                xSql = xSql & " S_精算.客数,"
                xSql = xSql & " S_精算.金額,"
                xSql = xSql & " 'GAP620',"
                xSql = xSql & " '" & pNow & "'"
                xSql = xSql & " FROM Z_TEC時間別精算 AS S_精算 "
                xSql = xSql & " LEFT JOIN Z_TEC時間別会計精算 AS O_精算 ON "
                xSql = xSql & " S_精算.企業CD = O_精算.企業CD"
                xSql = xSql & " AND S_精算.店NO = O_精算.店NO"
                xSql = xSql & " AND S_精算.営業日付 = O_精算.営業日付"
                xSql = xSql & " AND S_精算.日計ZCT = O_精算.日計ZCT"
                xSql = xSql & " AND S_精算.時間帯設定DATA = O_精算.時間帯設定DATA"
                xSql = xSql & " WHERE"
                xSql = xSql & " S_精算.企業CD = " & agstrKey(0, xIdx)
                xSql = xSql & " AND S_精算.営業日付 = '" & agstrKey(2, xIdx) & "'"
                xSql = xSql & " AND S_精算.店NO = " & agstrKey(1, xIdx)
                xSql = xSql & " AND S_精算.日計ZCT = " & agstrKey(5, xIdx)
                xSql = xSql & " AND ((S_精算.客数 <> 0 OR O_精算.客数 <> 0) "
                xSql = xSql & " OR (S_精算.金額 <> 0 OR O_精算.金額 <> 0)) "
                adoConn.CommandTimeout = CON_ORIGIN_TIMEOUT
                adoConn.Execute xSql
            End If
' Add -S- Rev 13.3.21
            If agintInOutLoadFlg = 1 Then
                ' IN
                xSql = "INSERT INTO " & agstrKey(4, xIdx) & "POS日別INOUT時間売上F ("
                xSql = xSql & " 企業CD"
                xSql = xSql & " , 店舗CD"
                xSql = xSql & " , 売上日"
                xSql = xSql & " , INOUT区分"
                xSql = xSql & " , 時間"
                xSql = xSql & " , 分"
                xSql = xSql & " , O組数"
                xSql = xSql & " , O客数"
                xSql = xSql & " , O金額"
                xSql = xSql & " , S組数"
                xSql = xSql & " , S客数"
                xSql = xSql & " , S金額"
                xSql = xSql & " , ﾕｰｻﾞID"
                xSql = xSql & " , 更新日付"
                xSql = xSql & " )"
                xSql = xSql & " SELECT "
                xSql = xSql & " S.企業CD,"
                xSql = xSql & " S.店NO,"
                xSql = xSql & " S.営業日付,"
                xSql = xSql & " 1,"
                xSql = xSql & " LEFT(S.時間帯設定DATA, 2),"
                xSql = xSql & " SUBSTRING (S.時間帯設定DATA, 4, 2),"
                xSql = xSql & " O.店内飲食点数組数,"
                xSql = xSql & " O.店内飲食客数,"
                xSql = xSql & " O.店内飲食金額,"
                xSql = xSql & " S.店内飲食点数組数,"
                xSql = xSql & " S.店内飲食客数,"
                xSql = xSql & " S.店内飲食金額,"
                xSql = xSql & " 'GAP620',"
                xSql = xSql & " '" & pNow & "'"
                xSql = xSql & " FROM      Z_TEC時間別INOUT会計  AS S "
                xSql = xSql & " LEFT JOIN Z_TEC時間別INOUTｵｰﾀﾞｰ AS O ON "
                xSql = xSql & " S.企業CD             = O.企業CD"
                xSql = xSql & " AND S.店NO           = O.店NO"
                xSql = xSql & " AND S.営業日付       = O.営業日付"
                xSql = xSql & " AND S.日計ZCT        = O.日計ZCT"
                xSql = xSql & " AND S.時間帯設定DATA = O.時間帯設定DATA"
                xSql = xSql & " WHERE"
                xSql = xSql & " S.企業CD       =  " & agstrKey(0, xIdx)
                xSql = xSql & " AND S.営業日付 = '" & agstrKey(2, xIdx) & "'"
                xSql = xSql & " AND S.店NO     =  " & agstrKey(1, xIdx)
                xSql = xSql & " AND S.日計ZCT  =  " & agstrKey(5, xIdx)
                xSql = xSql & " AND ("
                xSql = xSql & "    (S.店内飲食点数組数 <> 0 OR O.店内飲食点数組数 <> 0) "
                xSql = xSql & " OR (S.店内飲食客数     <> 0 OR O.店内飲食客数     <> 0) "
                xSql = xSql & " OR (S.店内飲食金額     <> 0 OR O.店内飲食金額     <> 0) "
                xSql = xSql & " ) "
                adoConn.CommandTimeout = CON_ORIGIN_TIMEOUT
                adoConn.Execute xSql
                ' OUT
                xSql = "INSERT INTO " & agstrKey(4, xIdx) & "POS日別INOUT時間売上F ("
                xSql = xSql & " 企業CD"
                xSql = xSql & " , 店舗CD"
                xSql = xSql & " , 売上日"
                xSql = xSql & " , INOUT区分"
                xSql = xSql & " , 時間"
                xSql = xSql & " , 分"
                xSql = xSql & " , O組数"
                xSql = xSql & " , O客数"
                xSql = xSql & " , O金額"
                xSql = xSql & " , S組数"
                xSql = xSql & " , S客数"
                xSql = xSql & " , S金額"
                xSql = xSql & " , ﾕｰｻﾞID"
                xSql = xSql & " , 更新日付"
                xSql = xSql & " )"
                xSql = xSql & " SELECT "
                xSql = xSql & " S.企業CD,"
                xSql = xSql & " S.店NO,"
                xSql = xSql & " S.営業日付,"
                xSql = xSql & " 2,"
                xSql = xSql & " LEFT(S.時間帯設定DATA, 2),"
                xSql = xSql & " SUBSTRING (S.時間帯設定DATA, 4, 2),"
                xSql = xSql & " O.ﾃｲｸｱｳﾄ点数組数 + O.店頭売上点数組数,"
                xSql = xSql & " O.ﾃｲｸｱｳﾄ客数 + O.店頭売上客数,"
                xSql = xSql & " O.ﾃｲｸｱｳﾄ金額 + O.店頭売上金額,"
                xSql = xSql & " S.ﾃｲｸｱｳﾄ点数組数 + S.店頭売上点数組数,"
                xSql = xSql & " S.ﾃｲｸｱｳﾄ客数 + S.店頭売上客数,"
                xSql = xSql & " S.ﾃｲｸｱｳﾄ金額 + S.店頭売上金額,"
                xSql = xSql & " 'GAP620',"
                xSql = xSql & " '" & pNow & "'"
                xSql = xSql & " FROM      Z_TEC時間別INOUT会計  AS S "
                xSql = xSql & " LEFT JOIN Z_TEC時間別INOUTｵｰﾀﾞｰ AS O ON "
                xSql = xSql & " S.企業CD             = O.企業CD"
                xSql = xSql & " AND S.店NO           = O.店NO"
                xSql = xSql & " AND S.営業日付       = O.営業日付"
                xSql = xSql & " AND S.日計ZCT        = O.日計ZCT"
                xSql = xSql & " AND S.時間帯設定DATA = O.時間帯設定DATA"
                xSql = xSql & " WHERE"
                xSql = xSql & " S.企業CD       =  " & agstrKey(0, xIdx)
                xSql = xSql & " AND S.営業日付 = '" & agstrKey(2, xIdx) & "'"
                xSql = xSql & " AND S.店NO     =  " & agstrKey(1, xIdx)
                xSql = xSql & " AND S.日計ZCT  =  " & agstrKey(5, xIdx)
                xSql = xSql & " AND ("
                xSql = xSql & "    (S.ﾃｲｸｱｳﾄ点数組数    <> 0 OR O.ﾃｲｸｱｳﾄ点数組数    <> 0) "
                xSql = xSql & " OR (S.ﾃｲｸｱｳﾄ客数        <> 0 OR O.ﾃｲｸｱｳﾄ客数        <> 0) "
                xSql = xSql & " OR (S.ﾃｲｸｱｳﾄ金額        <> 0 OR O.ﾃｲｸｱｳﾄ金額        <> 0) "
                xSql = xSql & " OR (S.店頭売上点数組数  <> 0 OR O.店頭売上点数組数  <> 0) "
                xSql = xSql & " OR (S.店頭売上客数      <> 0 OR O.店頭売上客数      <> 0) "
                xSql = xSql & " OR (S.店頭売上金額      <> 0 OR O.店頭売上金額      <> 0) "
                xSql = xSql & " ) "
                adoConn.CommandTimeout = CON_ORIGIN_TIMEOUT
                adoConn.Execute xSql
            End If
' Add -E- Rev 13.3.21
       End If
    Next xIdx

    afChk_Time = True
    Exit Function

ErrorHandler:

    agstrDBError = Replace(Err.Description, "'", "")
    Call csErrorSet(agstrDBError, agSysError(), "afChk_Time")     'ASPITﾒｰﾙ設定

End Function

Private Function afChk_Menu(ByVal pNow As String) As Boolean
'************************************************************************
'*  関数名　　: afChk_Menu(pNow As String) As Boolean
'*  版数　　　: 001
'*  機能概要　: 売上日チェック(Z_TECﾒﾆｭｰ別精算)・保留テーブル登録(AK_日別ﾒﾆｭｰF)
'*  引数　　　: pNow：更新日付
'*  戻り値　　: True：正常 False：エラー
'*  備考　　　: 正常：
'*  　　　　　: 1.日別売上データに同一売上日のデータがない AND SYSTEM日付 <= 7Day
'*  　　　　　: 2.日別売上データに同一売上日のデータが存在 AND CSV.総売上=A_日別売上F.総売上
'*  　　　　　: 異常:
'*  　　　　　: 上記、1.以外
'*  　　　　　: 保留テーブル(AK_＊＊＊)に保存  ※CSV.売上日 = AK_＊＊＊.売上日 が存在しない場合
'*  更新履歴　: 2006/05/12 Rev 6.5.12 新規作成 by 安倍
'*          　: 2013/03/21 Rev 13.3.21 店内飲食/持ち帰りデータの取込み処理追加（虎Corp.対応） by 福岡
'*          　: Rev 13.9.2   虎コーポレーション要望対応　by 土井
'*  　　　　　: 2017/03/15 Rev 17.3.15 TECPOS 客層別売上集信対応 売上ﾃﾞｰﾀ取込管理.ﾒﾆｭｰ別取込ﾌﾗｸﾞの判定追加 by 江崎
'*            : Rev 17.11.20 No.17_067  TEC_POS　サーバ優先時の仕様変更(s-721) by 西野
'*            : Rev 18.8.21  No.18_034 売上データダウンロード項目追加の件②(s-853) by 松尾
'*            : Rev 19.8.2   No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 吉村み
'************************************************************************
Dim xSql As String
Dim xIdx As Long
' Add -S- Rev 13.3.21
Dim xMenuInfo() As String
' Add -E- Rev 13.3.21
On Error GoTo ErrorHandler

    afChk_Menu = False

     For xIdx = 0 To aglngKey
        If agstrKey(4, xIdx) <> "NO" Then

            'M_売上ﾃﾞｰﾀ取込管理.ﾒﾆｭｰ別取込ﾌﾗｸﾞ = 1のときのみINSERT
            If apintMenuInputFlg = P_CON_FLG_ON Then
                                
                xSql = "INSERT INTO " & agstrKey(4, xIdx) & "POS日別ﾒﾆｭｰF ("
                xSql = xSql & " 企業CD"
                xSql = xSql & " , 店舗CD"
                xSql = xSql & " , 売上日"
                xSql = xSql & " , ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
                xSql = xSql & " , ﾒﾆｭｰ部門CD"
                xSql = xSql & " , ﾒﾆｭｰCD"
                xSql = xSql & " , ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称"
                xSql = xSql & " , ﾒﾆｭｰ部門名称"
                xSql = xSql & " , ﾒﾆｭｰ名称"
                xSql = xSql & " , 数量"
                xSql = xSql & " , 売価"
                xSql = xSql & " , 原価"
                xSql = xSql & " , 売価金額"
                xSql = xSql & " , 原価金額"
                xSql = xSql & " , ﾕｰｻﾞID"
                xSql = xSql & " , 更新日付"
                xSql = xSql & " )"
                xSql = xSql & " SELECT"
                xSql = xSql & " 企業CD,"
                xSql = xSql & " 店NO,"
                xSql = xSql & " 営業日付,"
                xSql = xSql & apMenuSql.MenuSystem1 'ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,ﾒﾆｭｰ部門CD
                xSql = xSql & " MENU_CD,"
                xSql = xSql & apMenuSql.MenuSystem2 'ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称,ﾒﾆｭｰ部門名称
                xSql = xSql & apMenuSql.MenuName    'ﾒﾆｭｰ名称
                xSql = xSql & " SUM(点数),"
                xSql = xSql & " 売価,"
                xSql = xSql & apMenuSql.Cost        '原価
                xSql = xSql & " SUM(金額),"
                xSql = xSql & " SUM(原価金額),"
                xSql = xSql & " 'GAP620',"
                xSql = xSql & " '" & pNow & "'"
                xSql = xSql & " FROM Z_TECﾒﾆｭｰ別精算"
                xSql = xSql & " WHERE"
                xSql = xSql & " 企業CD = " & agstrKey(0, xIdx)
                xSql = xSql & " AND 営業日付 = '" & agstrKey(2, xIdx) & "'"
                xSql = xSql & " AND 店NO = " & agstrKey(1, xIdx)
                xSql = xSql & " AND 日計ZCT = " & agstrKey(5, xIdx)
                xSql = xSql & " GROUP BY 企業CD,店NO,営業日付,MENU_CD,売価"
                xSql = xSql & apMenuSql.Grouping   'GROUP化項目
                adoConn.CommandTimeout = CON_ORIGIN_TIMEOUT
                adoConn.Execute xSql
            End If
' Add -S- Rev 13.3.21
            If agintInOutLoadFlg = 1 Then
            'Rev 13.9.2 edit
''                If agstrTakeOutMenuCd <> "" And agstrTakeOutMenuReplaceCd <> "" And agstrTakeOutMenuReplaceNm <> "" Then
''                    'M_売上データ取込管理に設定されたメニューCDのメニュー情報を取得
''                    If afGetMenuInfo(agstrKey(0, xIdx), agstrKey(2, xIdx), agstrKey(1, xIdx), agstrKey(5, xIdx), _
''                                    "Z_TEC時間別ﾒﾆｭｰINOUT", agstrTakeOutMenuCd, xMenuInfo) = False Then GoTo ErrorHandler
''
''                    'POS日別INOUT時間別ﾒﾆｭｰF IN
''                    xSql = "INSERT INTO " & agstrKey(4, xIdx) & "POS日別INOUT時間別ﾒﾆｭｰF"
''                    xSql = xSql & " SELECT"
''                    xSql = xSql & " 企業CD,"
''                    xSql = xSql & " 店NO,"
''                    xSql = xSql & " 営業日付,"
''                    xSql = xSql & " 1,"
''                    xSql = xSql & " LEFT(時刻, 2),"
''                    xSql = xSql & " RIGHT(時刻, 2),"
''                    xSql = xSql & " ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,"
''                    xSql = xSql & " ﾒﾆｭｰ部門CD,"
''                    xSql = xSql & " MENU_CD,"
''                    xSql = xSql & " ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称,"
''                    xSql = xSql & " ﾒﾆｭｰ部門名称,"
''                    xSql = xSql & " ﾒﾆｭｰ名称,"
''                    xSql = xSql & " 売価,"
''                    xSql = xSql & " 原価,"
''                    xSql = xSql & " SUM(O数量),"
''                    xSql = xSql & " SUM(O売価金額),"
''                    xSql = xSql & " SUM(O原価金額),"
''                    xSql = xSql & " SUM(S数量),"
''                    xSql = xSql & " SUM(S売価金額),"
''                    xSql = xSql & " SUM(S原価金額),"
''                    xSql = xSql & " 'GAP620',"
''                    xSql = xSql & " '" & pNow & "'"
''                    xSql = xSql & " FROM Z_TEC時間別ﾒﾆｭｰINOUT"
''                    xSql = xSql & " WHERE"
''                    xSql = xSql & " 企業CD = " & agstrKey(0, xIdx)
''                    xSql = xSql & " AND 営業日付 = '" & agstrKey(2, xIdx) & "'"
''                    xSql = xSql & " AND 店NO = " & agstrKey(1, xIdx)
''                    xSql = xSql & " AND 日計ZCT = " & agstrKey(5, xIdx)
''                    xSql = xSql & " AND ((O数量 <> 0 OR O売価金額 <> 0) "
''                    xSql = xSql & "  OR  (S数量 <> 0 OR S売価金額 <> 0)) "
''                    xSql = xSql & " AND ﾃｲｸｱｳﾄ区分 = 0"
''                    xSql = xSql & " GROUP BY 企業CD,"
''                    xSql = xSql & "          店NO,"
''                    xSql = xSql & "          営業日付,"
''                    xSql = xSql & "          LEFT(時刻, 2),"
''                    xSql = xSql & "          RIGHT(時刻, 2),"
''                    xSql = xSql & "          ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,"
''                    xSql = xSql & "          ﾒﾆｭｰ部門CD,"
''                    xSql = xSql & "          MENU_CD,"
''                    xSql = xSql & "          ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称,"
''                    xSql = xSql & "          ﾒﾆｭｰ部門名称,"
''                    xSql = xSql & "          ﾒﾆｭｰ名称,"
''                    xSql = xSql & "          売価,"
''                    xSql = xSql & "          原価 "
''                    adoConn.CommandTimeout = CON_ORIGIN_TIMEOUT
''                    adoConn.Execute xSql
''                    'POS日別INOUT時間別ﾒﾆｭｰF OUT (ﾒﾆｭｰ変換)
''                    xSql = "INSERT INTO " & agstrKey(4, xIdx) & "POS日別INOUT時間別ﾒﾆｭｰF"
''                    xSql = xSql & " SELECT"
''                    xSql = xSql & " 企業CD,"
''                    xSql = xSql & " 店NO,"
''                    xSql = xSql & " 営業日付,"
''                    xSql = xSql & " 2,"
''                    xSql = xSql & " LEFT(時刻, 2),"
''                    xSql = xSql & " RIGHT(時刻, 2),"
''                    xSql = xSql & " " & xMenuInfo(0) & ","
''                    xSql = xSql & " " & xMenuInfo(1) & ","
''                    xSql = xSql & " " & agstrTakeOutMenuReplaceCd & ","
''                    xSql = xSql & "'" & xMenuInfo(2) & "',"
''                    xSql = xSql & "'" & xMenuInfo(3) & "',"
''                    xSql = xSql & "'" & agstrTakeOutMenuReplaceNm & "',"
''                    xSql = xSql & " AVG(売価),"
''                    xSql = xSql & " AVG(原価),"
''                    xSql = xSql & " SUM(CASE WHEN MENU_CD IN (" & agstrTakeOutMenuCd & ") THEN O数量 ELSE 0 END),"
''                    xSql = xSql & " SUM(O売価金額),"
''                    xSql = xSql & " SUM(O原価金額),"
''                    xSql = xSql & " SUM(CASE WHEN MENU_CD IN (" & agstrTakeOutMenuCd & ") THEN S数量 ELSE 0 END),"
''                    xSql = xSql & " SUM(S売価金額),"
''                    xSql = xSql & " SUM(S原価金額),"
''                    xSql = xSql & " 'GAP620',"
''                    xSql = xSql & " '" & pNow & "'"
''                    xSql = xSql & " FROM Z_TEC時間別ﾒﾆｭｰINOUT"
''                    xSql = xSql & " WHERE"
''                    xSql = xSql & " 企業CD = " & agstrKey(0, xIdx)
''                    xSql = xSql & " AND 営業日付 = '" & agstrKey(2, xIdx) & "'"
''                    xSql = xSql & " AND 店NO = " & agstrKey(1, xIdx)
''                    xSql = xSql & " AND 日計ZCT = " & agstrKey(5, xIdx)
''                    xSql = xSql & " AND ((O数量 <> 0 OR O売価金額 <> 0) "
''                    xSql = xSql & "  OR  (S数量 <> 0 OR S売価金額 <> 0)) "
''                    xSql = xSql & " AND ﾃｲｸｱｳﾄ区分 = 1"
''                    xSql = xSql & " GROUP BY 企業CD,"
''                    xSql = xSql & "          店NO,"
''                    xSql = xSql & "          営業日付,"
''                    xSql = xSql & "          LEFT(時刻, 2),"
''                    xSql = xSql & "          RIGHT(時刻, 2)"
''                    adoConn.CommandTimeout = CON_ORIGIN_TIMEOUT
''                    adoConn.Execute xSql
''
''                    'POS日別INOUTﾒﾆｭｰF IN
''                     xSql = "INSERT INTO " & agstrKey(4, xIdx) & "POS日別INOUTﾒﾆｭｰF"
''                    xSql = xSql & " SELECT"
''                    xSql = xSql & " 企業CD,"
''                    xSql = xSql & " 店NO,"
''                    xSql = xSql & " 営業日付,"
''                    xSql = xSql & " 1,"
''                    xSql = xSql & " ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,"
''                    xSql = xSql & " ﾒﾆｭｰ部門CD,"
''                    xSql = xSql & " MENU_CD,"
''                    xSql = xSql & " ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称,"
''                    xSql = xSql & " ﾒﾆｭｰ部門名称,"
''                    xSql = xSql & " ﾒﾆｭｰ名称,"
''                    xSql = xSql & " 点数,"
''                    xSql = xSql & " 売価,"
''                    xSql = xSql & " 原価,"
''                    xSql = xSql & " 金額,"
''                    xSql = xSql & " 原価金額,"
''                    xSql = xSql & " 'GAP620',"
''                    xSql = xSql & " '" & pNow & "'"
''                    xSql = xSql & " FROM Z_TECﾒﾆｭｰ別精算INOUT"
''                    xSql = xSql & " WHERE"
''                    xSql = xSql & " 企業CD = " & agstrKey(0, xIdx)
''                    xSql = xSql & " AND 営業日付 = '" & agstrKey(2, xIdx) & "'"
''                    xSql = xSql & " AND 店NO = " & agstrKey(1, xIdx)
''                    xSql = xSql & " AND 日計ZCT = " & agstrKey(5, xIdx)
''                    xSql = xSql & " AND (点数 <> 0 "
''                    xSql = xSql & "  OR 売価 <> 0) "
''                    xSql = xSql & " AND ﾃｲｸｱｳﾄ区分 = 0"
''                    adoConn.CommandTimeout = CON_ORIGIN_TIMEOUT
''                    adoConn.Execute xSql
''                    'POS日別INOUTﾒﾆｭｰF OUT (ﾒﾆｭｰ変換)
''                    xSql = "INSERT INTO " & agstrKey(4, xIdx) & "POS日別INOUTﾒﾆｭｰF"
''                    xSql = xSql & " SELECT"
''                    xSql = xSql & " 企業CD,"
''                    xSql = xSql & " 店NO,"
''                    xSql = xSql & " 営業日付,"
''                    xSql = xSql & " 2,"
''                    xSql = xSql & " " & xMenuInfo(0) & ","
''                    xSql = xSql & " " & xMenuInfo(1) & ","
''                    xSql = xSql & " " & agstrTakeOutMenuReplaceCd & ","
''                    xSql = xSql & "'" & xMenuInfo(2) & "',"
''                    xSql = xSql & "'" & xMenuInfo(3) & "',"
''                    xSql = xSql & "'" & agstrTakeOutMenuReplaceNm & "',"
''                    xSql = xSql & " SUM(CASE WHEN MENU_CD IN (" & agstrTakeOutMenuCd & ") THEN 点数 ELSE 0 END),"
''                    xSql = xSql & " AVG(売価),"
''                    xSql = xSql & " AVG(原価),"
''                    xSql = xSql & " SUM(金額),"
''                    xSql = xSql & " SUM(原価金額),"
''                    xSql = xSql & " 'GAP620',"
''                    xSql = xSql & " '" & pNow & "'"
''                    xSql = xSql & " FROM Z_TECﾒﾆｭｰ別精算INOUT"
''                    xSql = xSql & " WHERE"
''                    xSql = xSql & " 企業CD = " & agstrKey(0, xIdx)
''                    xSql = xSql & " AND 営業日付 = '" & agstrKey(2, xIdx) & "'"
''                    xSql = xSql & " AND 店NO = " & agstrKey(1, xIdx)
''                    xSql = xSql & " AND 日計ZCT = " & agstrKey(5, xIdx)
''                    xSql = xSql & " AND (点数 <> 0 "
''                    xSql = xSql & "  OR 売価 <> 0) "
''                    xSql = xSql & " AND ﾃｲｸｱｳﾄ区分 = 1"
''                    xSql = xSql & " GROUP BY 企業CD,"
''                    xSql = xSql & "          店NO,"
''                    xSql = xSql & "          営業日付"
''                    adoConn.CommandTimeout = CON_ORIGIN_TIMEOUT
''                    adoConn.Execute xSql
''                Else
                    'POS日別INOUT時間別ﾒﾆｭｰF IN/OUT
                    xSql = "INSERT INTO " & agstrKey(4, xIdx) & "POS日別INOUT時間別ﾒﾆｭｰF ("
                    xSql = xSql & " 企業CD"
                    xSql = xSql & " , 店舗CD"
                    xSql = xSql & " , 売上日"
                    xSql = xSql & " , INOUT区分"
                    xSql = xSql & " , 売上時"
                    xSql = xSql & " , 売上分"
                    xSql = xSql & " , ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
                    xSql = xSql & " , ﾒﾆｭｰ部門CD"
                    xSql = xSql & " , ﾒﾆｭｰCD"
                    xSql = xSql & " , ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称"
                    xSql = xSql & " , ﾒﾆｭｰ部門名称"
                    xSql = xSql & " , ﾒﾆｭｰ名称"
                    xSql = xSql & " , 売価"
                    xSql = xSql & " , 原価"
                    xSql = xSql & " , O数量"
                    xSql = xSql & " , O売価金額"
                    xSql = xSql & " , O原価金額"
                    xSql = xSql & " , S数量"
                    xSql = xSql & " , S売価金額"
                    xSql = xSql & " , S原価金額"
                    xSql = xSql & " , ﾕｰｻﾞID"
                    xSql = xSql & " , 更新日付"
                    xSql = xSql & " )"
                    xSql = xSql & " SELECT"
                    xSql = xSql & " 企業CD,"
                    xSql = xSql & " 店NO,"
                    xSql = xSql & " 営業日付,"
                    xSql = xSql & " ﾃｲｸｱｳﾄ区分 + 1,"
                    xSql = xSql & " LEFT(時刻, 2),"
                    xSql = xSql & " RIGHT(時刻, 2),"
                    xSql = xSql & apMenuSql.MenuSystem1 'ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,ﾒﾆｭｰ部門CD
                    xSql = xSql & " MENU_CD,"
                    xSql = xSql & apMenuSql.MenuSystem2 'ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称,ﾒﾆｭｰ部門名称
                    xSql = xSql & apMenuSql.MenuName    'ﾒﾆｭｰ名称
                    xSql = xSql & " 売価,"
                    xSql = xSql & apMenuSql.Cost        '原価
                    xSql = xSql & " SUM(O数量),"
                    xSql = xSql & " SUM(O売価金額),"
                    xSql = xSql & " SUM(O原価金額),"
                    xSql = xSql & " SUM(S数量),"
                    xSql = xSql & " SUM(S売価金額),"
                    xSql = xSql & " SUM(S原価金額),"
                    xSql = xSql & " 'GAP620',"
                    xSql = xSql & " '" & pNow & "'"
                    xSql = xSql & " FROM Z_TEC時間別ﾒﾆｭｰINOUT"
                    xSql = xSql & " WHERE"
                    xSql = xSql & " 企業CD = " & agstrKey(0, xIdx)
                    xSql = xSql & " AND 営業日付 = '" & agstrKey(2, xIdx) & "'"
                    xSql = xSql & " AND 店NO = " & agstrKey(1, xIdx)
                    xSql = xSql & " AND 日計ZCT = " & agstrKey(5, xIdx)
                    xSql = xSql & " AND ((O数量 <> 0 OR O売価金額 <> 0) "
                    xSql = xSql & "  OR  (S数量 <> 0 OR S売価金額 <> 0)) "
                    xSql = xSql & " GROUP BY 企業CD,"
                    xSql = xSql & "          店NO,"
                    xSql = xSql & "          営業日付,"
                    xSql = xSql & "          ﾃｲｸｱｳﾄ区分 + 1,"
                    xSql = xSql & "          LEFT(時刻, 2),"
                    xSql = xSql & "          RIGHT(時刻, 2),"
                    xSql = xSql & "          MENU_CD,"
                    xSql = xSql & "          売価"
                    xSql = xSql & apMenuSql.Grouping     'GROUP化項目
                    adoConn.CommandTimeout = CON_ORIGIN_TIMEOUT
                    adoConn.Execute xSql

                    'POS日別INOUTﾒﾆｭｰF IN/OUT
                    xSql = "INSERT INTO " & agstrKey(4, xIdx) & "POS日別INOUTﾒﾆｭｰF ("
                    xSql = xSql & " 企業CD"
                    xSql = xSql & " , 店舗CD"
                    xSql = xSql & " , 売上日"
                    xSql = xSql & " , INOUT区分"
                    xSql = xSql & " , ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
                    xSql = xSql & " , ﾒﾆｭｰ部門CD"
                    xSql = xSql & " , ﾒﾆｭｰCD"
                    xSql = xSql & " , ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称"
                    xSql = xSql & " , ﾒﾆｭｰ部門名称"
                    xSql = xSql & " , ﾒﾆｭｰ名称"
                    xSql = xSql & " , 数量"
                    xSql = xSql & " , 売価"
                    xSql = xSql & " , 原価"
                    xSql = xSql & " , 売価金額"
                    xSql = xSql & " , 原価金額"
                    xSql = xSql & " , ﾕｰｻﾞID"
                    xSql = xSql & " , 更新日付"
                    xSql = xSql & " )"
                    xSql = xSql & " SELECT"
                    xSql = xSql & " 企業CD,"
                    xSql = xSql & " 店NO,"
                    xSql = xSql & " 営業日付,"
                    xSql = xSql & " ﾃｲｸｱｳﾄ区分 + 1,"
                    xSql = xSql & apMenuSql.MenuSystem1 'ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,ﾒﾆｭｰ部門CD
                    xSql = xSql & " MENU_CD,"
                    xSql = xSql & apMenuSql.MenuSystem2 'ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称,ﾒﾆｭｰ部門名称
                    xSql = xSql & apMenuSql.MenuName    'ﾒﾆｭｰ名称
                    xSql = xSql & " SUM(点数),"
                    xSql = xSql & " 売価,"
                    xSql = xSql & apMenuSql.Cost        '原価
                    xSql = xSql & " SUM(金額),"
                    xSql = xSql & " SUM(原価金額),"
                    xSql = xSql & " 'GAP620',"
                    xSql = xSql & " '" & pNow & "'"
                    xSql = xSql & " FROM Z_TECﾒﾆｭｰ別精算INOUT"
                    xSql = xSql & " WHERE"
                    xSql = xSql & " 企業CD = " & agstrKey(0, xIdx)
                    xSql = xSql & " AND 営業日付 = '" & agstrKey(2, xIdx) & "'"
                    xSql = xSql & " AND 店NO = " & agstrKey(1, xIdx)
                    xSql = xSql & " AND 日計ZCT = " & agstrKey(5, xIdx)
                    xSql = xSql & " AND (点数 <> 0 "
                    xSql = xSql & "  OR 売価 <> 0) "
                    xSql = xSql & " GROUP BY 企業CD,店NO,営業日付,ﾃｲｸｱｳﾄ区分 + 1,MENU_CD,売価"
                    xSql = xSql & apMenuSql.Grouping   'GROUP化項目
                    adoConn.CommandTimeout = CON_ORIGIN_TIMEOUT
                    adoConn.Execute xSql
''                End If
            
            End If
' Add -E- Rev 13.3.21

            'M_売上ﾃﾞｰﾀ取込管理.TECﾒﾆｭｰ別ﾌﾘｰ集計区分 = 1のときのみINSERT
            If apintMenubetsuFreeShukeiKbn = P_CON_FLG_ON Then
                xSql = "INSERT INTO " & agstrKey(4, xIdx) & "POS日別ﾒﾆｭｰﾌﾘｰ集計F ("
                xSql = xSql & " 企業CD"
                xSql = xSql & " , 店舗CD"
                xSql = xSql & " , 売上日"
                xSql = xSql & " , ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
                xSql = xSql & " , ﾒﾆｭｰ部門CD"
                xSql = xSql & " , ﾒﾆｭｰCD"
                xSql = xSql & " , ﾌﾘｰ1集計CD"
                xSql = xSql & " , ﾌﾘｰ2集計CD"
                xSql = xSql & " , ﾌﾘｰ3集計CD"
                xSql = xSql & " , ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称"
                xSql = xSql & " , ﾒﾆｭｰ部門名称"
                xSql = xSql & " , ﾒﾆｭｰ名称"
                xSql = xSql & " , ﾌﾘｰ1集計名称"
                xSql = xSql & " , ﾌﾘｰ2集計名称"
                xSql = xSql & " , ﾌﾘｰ3集計名称"
                xSql = xSql & " , 数量"
                xSql = xSql & " , 売価"
                xSql = xSql & " , 原価"
                xSql = xSql & " , 売価金額"
                xSql = xSql & " , 原価金額"
                xSql = xSql & " , ﾕｰｻﾞID"
                xSql = xSql & " , 更新日付"
                xSql = xSql & " )"
                xSql = xSql & " SELECT"
                xSql = xSql & " 企業CD,"
                xSql = xSql & " 店NO,"
                xSql = xSql & " 営業日付,"
                xSql = xSql & apMenuSql.MenuSystem1 'ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,ﾒﾆｭｰ部門CD
                xSql = xSql & " MENU_CD,"
                xSql = xSql & " ﾌﾘｰ1集計CD,"
                xSql = xSql & " ﾌﾘｰ2集計CD,"
                xSql = xSql & " ﾌﾘｰ3集計CD,"
                xSql = xSql & apMenuSql.MenuSystem2 'ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称,ﾒﾆｭｰ部門名称
                xSql = xSql & apMenuSql.MenuName    'ﾒﾆｭｰ名称
                xSql = xSql & " MAX(ﾌﾘｰ1集計名称),"
                xSql = xSql & " MAX(ﾌﾘｰ2集計名称),"
                xSql = xSql & " MAX(ﾌﾘｰ3集計名称),"
                xSql = xSql & " SUM(数量),"
                xSql = xSql & " 売価,"
                xSql = xSql & apMenuSql.Cost        '原価
                xSql = xSql & " SUM(売価金額),"
                xSql = xSql & " SUM(原価金額),"
                xSql = xSql & " 'GAP620',"
                xSql = xSql & " '" & pNow & "'"
                xSql = xSql & " FROM Z_TECﾒﾆｭｰ別精算ﾌﾘｰ集計"
                xSql = xSql & " WHERE"
                xSql = xSql & " 企業CD = " & agstrKey(0, xIdx)
                xSql = xSql & " AND 営業日付 = '" & agstrKey(2, xIdx) & "'"
                xSql = xSql & " AND 店NO = " & agstrKey(1, xIdx)
                xSql = xSql & " AND 日計ZCT = " & agstrKey(5, xIdx)
                xSql = xSql & " GROUP BY 企業CD,店NO,営業日付,MENU_CD"
                xSql = xSql & "         ,ﾌﾘｰ1集計CD, ﾌﾘｰ2集計CD, ﾌﾘｰ3集計CD, 売価"
                xSql = xSql & apMenuSql.Grouping   'GROUP化項目
                adoConn.CommandTimeout = CON_ORIGIN_TIMEOUT
                adoConn.Execute xSql
            End If
            
        End If

    Next xIdx

    afChk_Menu = True

    Exit Function

ErrorHandler:

    agstrDBError = Replace(Err.Description, "'", "")
    Call csErrorSet(agstrDBError, agSysError(), "afChk_Menu")     'ASPITﾒｰﾙ設定

End Function


Private Function afIns_POSTorikeshiReceiptHF(ByVal pNow As String) As Boolean
'************************************************************************
'*  関数名　　: afIns_POSTorikeshiReceiptHF(pNow As String) As Boolean
'*  版数　　　: 001
'*  機能概要　: WA(K)_POS取消レシートHFへの登録
'*  引数　　　: pNow：更新日付
'*  戻り値　　: True：正常 False：エラー
'*  備考　　　: 正常：
'*  　　　　　: 1.日別売上データに同一売上日のデータがない AND SYSTEM日付 <= 7Day
'*  　　　　　: 2.日別売上データに同一売上日のデータが存在 AND CSV.総売上=A_日別売上F.総売上
'*  　　　　　: 異常:
'*  　　　　　: 上記、1.以外
'*  　　　　　: 保留テーブル(AK_＊＊＊)に保存  ※CSV.売上日 = AK_＊＊＊.売上日 が存在しない場合
'*  更新履歴　: Rev 16.2.2 新規作成 by 藤本
'*            : Rev 16.9.29  No.16_012 POS取込エラー時対応改善 by 江崎
'************************************************************************
Dim xSql As String
Dim xIdx As Long

On Error GoTo ErrorHandler

    afIns_POSTorikeshiReceiptHF = False


    For xIdx = 0 To aglngKey
        If agstrKey(P_CON_KEYARR_IDX_WA_WAK_JUDGE, xIdx) <> "NO" Then
            xSql = ""
            xSql = xSql & "INSERT INTO " & agstrKey(P_CON_KEYARR_IDX_WA_WAK_JUDGE, xIdx) & "POS取消ﾚｼｰﾄHF( "
            xSql = xSql & "    [企業CD] "
            xSql = xSql & "  , [店舗CD] "
            xSql = xSql & "  , [売上日] "
            xSql = xSql & "  , [ﾚｼﾞNo] "
            xSql = xSql & "  , [会計日時] "
            xSql = xSql & "  , [ﾚｼｰﾄNo] "
            xSql = xSql & "  , [取消区分] "
            xSql = xSql & "  , [取消元ﾚｼｰﾄNo] "
            xSql = xSql & "  , [ﾚｼﾞ担当者CD] "
            xSql = xSql & "  , [ﾚｼﾞ担当者名] "
            xSql = xSql & "  , [伝票No] "
            xSql = xSql & "  , [ﾃｰﾌﾞﾙNo] "
            xSql = xSql & "  , [客数] "
            xSql = xSql & "  , [席料] "
            xSql = xSql & "  , [ｻｰﾋﾞｽ料] "
            xSql = xSql & "  , [外税消費税] "
            xSql = xSql & "  , [内税消費税] "
            xSql = xSql & "  , [端数値引金額] "
            xSql = xSql & "  , [単品値引金額] "
            xSql = xSql & "  , [小計値引金額] "
            xSql = xSql & "  , [取消金額] "
            xSql = xSql & "  , [取消後合計金額] "
            xSql = xSql & "  , [外税対象金額] "
            xSql = xSql & "  , [内税対象金額] "
            xSql = xSql & "  , [非課税対象金額] "
            xSql = xSql & "  , [ﾕｰｻﾞID] "
            xSql = xSql & "  , [更新日付] "
            xSql = xSql & ") "
            xSql = xSql & " SELECT "
            xSql = xSql & "    [Z_TEC合計ﾄﾗﾝｻﾞｸｼｮﾝ].[企業CD] "
            xSql = xSql & "  , [Z_TEC合計ﾄﾗﾝｻﾞｸｼｮﾝ].[店番] "
            xSql = xSql & "  , [Z_TEC合計ﾄﾗﾝｻﾞｸｼｮﾝ].[営業日付] "
            xSql = xSql & "  , '' AS ﾚｼﾞNo "
            xSql = xSql & "  , [Z_TEC合計ﾄﾗﾝｻﾞｸｼｮﾝ].[会計日時] "
            xSql = xSql & "  , RIGHT(RTRIM([Z_TEC合計ﾄﾗﾝｻﾞｸｼｮﾝ].[ﾚｼｰﾄNo]),4)"
            xSql = xSql & "  , CASE [Z_TEC合計ﾄﾗﾝｻﾞｸｼｮﾝ].[取引種別] "
            xSql = xSql & "    WHEN " & P_CON_COL_TORIHIKISYUBETSU_URIAGE & "          THEN " & P_CON_TORIKESHI_HF_TORIKESHI_NASHI
            xSql = xSql & "    WHEN " & P_CON_COL_TORIHIKISYUBETSU_MIKAIKEI_ORDER & "  THEN " & P_CON_TORIKESHI_HF_TORIKESHI_KAIKEIMAE
            xSql = xSql & "    WHEN " & P_CON_COL_TORIHIKISYUBETSU_TORIHIKI_CHUSHI & " THEN " & P_CON_TORIKESHI_HF_TORIKESHI_KAIKEIMAE
            xSql = xSql & "    ELSE " & P_CON_TORIKESHI_HF_TORIKESHI_KAIKEIGO
            xSql = xSql & "    END AS 取消区分 "
            xSql = xSql & "  , [Z_TEC合計ﾄﾗﾝｻﾞｸｼｮﾝ].[VOIDﾚｼｰﾄNo] "
            xSql = xSql & "  , [Z_TEC合計ﾄﾗﾝｻﾞｸｼｮﾝ].[扱者No] "
            xSql = xSql & "  , 扱者集計.[従業員氏名] "
            xSql = xSql & "  , [Z_TEC合計ﾄﾗﾝｻﾞｸｼｮﾝ].[伝票No] "
            xSql = xSql & "  , [Z_TEC合計ﾄﾗﾝｻﾞｸｼｮﾝ].[テーブルNo] "
            xSql = xSql & "  , [Z_TEC合計ﾄﾗﾝｻﾞｸｼｮﾝ].[会計人数] "
            xSql = xSql & "  , [Z_TEC合計ﾄﾗﾝｻﾞｸｼｮﾝ].[席料_金額] "
            xSql = xSql & "  , [Z_TEC合計ﾄﾗﾝｻﾞｸｼｮﾝ].[奉仕料1_金額] + [Z_TEC合計ﾄﾗﾝｻﾞｸｼｮﾝ].[奉仕料2_深夜料金_金額] "
            xSql = xSql & "  , [Z_TEC合計ﾄﾗﾝｻﾞｸｼｮﾝ].[消費税_外] "
            xSql = xSql & "  , [Z_TEC合計ﾄﾗﾝｻﾞｸｼｮﾝ].[消費税_内] "
            xSql = xSql & "  , [Z_TEC合計ﾄﾗﾝｻﾞｸｼｮﾝ].[端数値引金額] "
            xSql = xSql & "  , 支払明細ﾄﾗﾝ.単品値引金額 "
            xSql = xSql & "  , 支払明細ﾄﾗﾝ.小計値引金額 "
            xSql = xSql & "  , CASE WHEN [Z_TEC合計ﾄﾗﾝｻﾞｸｼｮﾝ].取引種別 = " & P_CON_COL_TORIHIKISYUBETSU_URIAGE
            xSql = xSql & "         THEN 商品明細ﾄﾗﾝ.取消分合計金額 "
            xSql = xSql & "         ELSE [Z_TEC合計ﾄﾗﾝｻﾞｸｼｮﾝ].[請求金額] END AS 取消金額 "
            xSql = xSql & "  , CASE WHEN [Z_TEC合計ﾄﾗﾝｻﾞｸｼｮﾝ].取引種別 = " & P_CON_COL_TORIHIKISYUBETSU_URIAGE
            xSql = xSql & "         THEN [Z_TEC合計ﾄﾗﾝｻﾞｸｼｮﾝ].[請求金額] "
            xSql = xSql & "         ELSE 0 END AS 取消後金額 "
            xSql = xSql & "  , [Z_TEC合計ﾄﾗﾝｻﾞｸｼｮﾝ].[消費税_外_対象額] "
            xSql = xSql & "  , [Z_TEC合計ﾄﾗﾝｻﾞｸｼｮﾝ].[消費税_内_対象額] "
            xSql = xSql & "  , [Z_TEC合計ﾄﾗﾝｻﾞｸｼｮﾝ].[消費税非課税対象額] "
            xSql = xSql & "  , '" & P_CON_PROGRAME_ID & "'"
            xSql = xSql & "  , '" & pNow & "'"
            xSql = xSql & " FROM Z_TEC合計ﾄﾗﾝｻﾞｸｼｮﾝ "
            xSql = xSql & "  LEFT JOIN ( "
            xSql = xSql & "    SELECT "
            xSql = xSql & "        企業CD "
            xSql = xSql & "      , 営業日付 "
            xSql = xSql & "      , 店番 "
            xSql = xSql & "      , 扱者No "
            xSql = xSql & "      , MAX(従業員氏名) AS 従業員氏名 "
            xSql = xSql & "    FROM Z_TEC扱者集計 "
            xSql = xSql & "    GROUP BY "
            xSql = xSql & "        企業CD "
            xSql = xSql & "      , 営業日付 "
            xSql = xSql & "      , 店番 "
            xSql = xSql & "      , 扱者No "
            xSql = xSql & "  ) 扱者集計 "
            xSql = xSql & "    ON Z_TEC合計ﾄﾗﾝｻﾞｸｼｮﾝ.企業CD   = 扱者集計.企業CD "
            xSql = xSql & "   AND Z_TEC合計ﾄﾗﾝｻﾞｸｼｮﾝ.営業日付 = 扱者集計.営業日付 "
            xSql = xSql & "   AND Z_TEC合計ﾄﾗﾝｻﾞｸｼｮﾝ.店番     = 扱者集計.店番 "
            xSql = xSql & "   AND Z_TEC合計ﾄﾗﾝｻﾞｸｼｮﾝ.扱者No   = 扱者集計.扱者No "
            xSql = xSql & "  LEFT JOIN ( "
            xSql = xSql & "    SELECT "
            xSql = xSql & "        企業CD "
            xSql = xSql & "      , 営業日付 "
            xSql = xSql & "      , 店番 "
            xSql = xSql & "      , ﾚｼｰﾄNo "
            xSql = xSql & "      , SUM(CASE WHEN 値引・割引種別  = " & P_CON_COL_NEWARIBIKI_SYUBETSU_SHOKEI1 & " THEN 値割引対象額 ELSE 0 END) AS 単品値引金額 "
            xSql = xSql & "      , SUM(CASE WHEN 値引・割引種別 <> " & P_CON_COL_NEWARIBIKI_SYUBETSU_SHOKEI1 & " THEN 値割引対象額 ELSE 0 END) AS 小計値引金額 "
            xSql = xSql & "    FROM Z_TEC支払明細ﾄﾗﾝｻﾞｸｼｮﾝ "
            xSql = xSql & "    GROUP BY "
            xSql = xSql & "      企業CD "
            xSql = xSql & "      , 営業日付 "
            xSql = xSql & "      , 店番 "
            xSql = xSql & "      , ﾚｼｰﾄNo "
            xSql = xSql & "  ) 支払明細ﾄﾗﾝ "
            xSql = xSql & "    ON Z_TEC合計ﾄﾗﾝｻﾞｸｼｮﾝ.企業CD = 支払明細ﾄﾗﾝ.企業CD "
            xSql = xSql & "    AND Z_TEC合計ﾄﾗﾝｻﾞｸｼｮﾝ.営業日付 = 支払明細ﾄﾗﾝ.営業日付 "
            xSql = xSql & "    AND Z_TEC合計ﾄﾗﾝｻﾞｸｼｮﾝ.店番 = 支払明細ﾄﾗﾝ.店番 "
            xSql = xSql & "    AND Z_TEC合計ﾄﾗﾝｻﾞｸｼｮﾝ.ﾚｼｰﾄNo = 支払明細ﾄﾗﾝ.ﾚｼｰﾄNo "
            xSql = xSql & "  LEFT JOIN ( "
            xSql = xSql & "    SELECT "
            xSql = xSql & "        企業CD "
            xSql = xSql & "      , 営業日付 "
            xSql = xSql & "      , 店番 "
            xSql = xSql & "      , ﾚｼｰﾄNo "
            xSql = xSql & "      , 会計日時 "
            xSql = xSql & "      , SUM(合計金額) AS 取消分合計金額 "
            xSql = xSql & "    FROM Z_TEC商品明細ﾄﾗﾝｻﾞｸｼｮﾝ "
            xSql = xSql & "    WHERE "
            xSql = xSql & "      Z_TEC商品明細ﾄﾗﾝｻﾞｸｼｮﾝ.処理種別2 IN (" & P_CON_TORIKESHI_MF_SHORI_SYUBETSU2_TORIKESHI_POS & ", " & P_CON_TORIKESHI_MF_SHORI_SYUBETSU2_TORIKESHI_HANDY & ") "
            xSql = xSql & "    GROUP BY "
            xSql = xSql & "      企業CD "
            xSql = xSql & "      , 営業日付 "
            xSql = xSql & "      , 店番 "
            xSql = xSql & "      , ﾚｼｰﾄNo "
            xSql = xSql & "      , 会計日時 "
            xSql = xSql & "  ) 商品明細ﾄﾗﾝ "
            xSql = xSql & "    ON Z_TEC合計ﾄﾗﾝｻﾞｸｼｮﾝ.企業CD = 商品明細ﾄﾗﾝ.企業CD "
            xSql = xSql & "    AND Z_TEC合計ﾄﾗﾝｻﾞｸｼｮﾝ.営業日付 = 商品明細ﾄﾗﾝ.営業日付 "
            xSql = xSql & "    AND Z_TEC合計ﾄﾗﾝｻﾞｸｼｮﾝ.店番 = 商品明細ﾄﾗﾝ.店番 "
            xSql = xSql & "    AND Z_TEC合計ﾄﾗﾝｻﾞｸｼｮﾝ.ﾚｼｰﾄNo = 商品明細ﾄﾗﾝ.ﾚｼｰﾄNo "
            xSql = xSql & "    AND Z_TEC合計ﾄﾗﾝｻﾞｸｼｮﾝ.会計日時 = 商品明細ﾄﾗﾝ.会計日時 "
            xSql = xSql & "WHERE "
            xSql = xSql & " ( Z_TEC合計ﾄﾗﾝｻﾞｸｼｮﾝ.取引種別 IN (" & P_CON_COL_TORIHIKISYUBETSU_MIKAIKEI_ORDER & ", " & P_CON_COL_TORIHIKISYUBETSU_TORIHIKI_CHUSHI & ", " & P_CON_COL_TORIHIKISYUBETSU_VOID & ") "
            xSql = xSql & "  OR (Z_TEC合計ﾄﾗﾝｻﾞｸｼｮﾝ.取引種別 = " & P_CON_COL_TORIHIKISYUBETSU_URIAGE & " AND 商品明細ﾄﾗﾝ.企業CD IS NOT NULL) ) "
            xSql = xSql & " AND Z_TEC合計ﾄﾗﾝｻﾞｸｼｮﾝ.企業CD = " & agstrKey(P_CON_KEYARR_IDX_KIGYO_CODE, xIdx)
            xSql = xSql & " AND Z_TEC合計ﾄﾗﾝｻﾞｸｼｮﾝ.営業日付 = '" & agstrKey(P_CON_KEYARR_IDX_EIGYO_HIDUKE, xIdx) & "'"
            xSql = xSql & " AND Z_TEC合計ﾄﾗﾝｻﾞｸｼｮﾝ.店番 = " & agstrKey(P_CON_KEYARR_IDX_TENPO_CODE, xIdx)

            adoConn.CommandTimeout = CON_ORIGIN_TIMEOUT
            adoConn.Execute xSql
        End If
    Next xIdx

    afIns_POSTorikeshiReceiptHF = True
    Exit Function

ErrorHandler:

    agstrDBError = Replace(Err.Description, "'", "")
    Call csErrorSet(agstrDBError, agSysError(), "afIns_POSTorikeshiReceiptHF")     'ASPITﾒｰﾙ設定

End Function


Private Function afIns_POSTorikeshiReceiptMF(ByVal pNow As String) As Boolean
'************************************************************************
'*  関数名　　: afIns_POSTorikeshiReceiptMF(pNow As String) As Boolean
'*  版数　　　: 001
'*  機能概要　: WA(K)_POS取消レシートMFへの登録
'*  引数　　　: pNow：更新日付
'*  戻り値　　: True：正常 False：エラー
'*  備考　　　: 正常：
'*  　　　　　: 1.日別売上データに同一売上日のデータがない AND SYSTEM日付 <= 7Day
'*  　　　　　: 2.日別売上データに同一売上日のデータが存在 AND CSV.総売上=A_日別売上F.総売上
'*  　　　　　: 異常:
'*  　　　　　: 上記、1.以外
'*  　　　　　: 保留テーブル(AK_＊＊＊)に保存  ※CSV.売上日 = AK_＊＊＊.売上日 が存在しない場合
'*  更新履歴　: Rev 16.2.2   新規作成 by 藤本
'*            : Rev 16.9.29  No.16_012 POS取込エラー時対応改善 by 江崎
'*            : Rev 19.8.2   No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 吉村み
'************************************************************************


Dim xSql As String
Dim xIdx As Long

On Error GoTo ErrorHandler

    afIns_POSTorikeshiReceiptMF = False


    For xIdx = 0 To aglngKey
        If agstrKey(P_CON_KEYARR_IDX_WA_WAK_JUDGE, xIdx) <> "NO" Then
            xSql = ""
            xSql = xSql & "INSERT INTO " & agstrKey(P_CON_KEYARR_IDX_WA_WAK_JUDGE, xIdx) & "POS取消ﾚｼｰﾄMF( "
            xSql = xSql & "  [企業CD] "
            xSql = xSql & "  , [店舗CD] "
            xSql = xSql & "  , [売上日] "
            xSql = xSql & "  , [ﾚｼﾞNo] "
            xSql = xSql & "  , [会計日時] "
            xSql = xSql & "  , [ﾚｼｰﾄNo] "
            xSql = xSql & "  , [行番号] "
            xSql = xSql & "  , [ﾒﾆｭｰ取消区分] "
            xSql = xSql & "  , [ﾒﾆｭｰCD] "
            xSql = xSql & "  , [ﾒﾆｭｰ名称] "
            xSql = xSql & "  , [消費税区分] "
            xSql = xSql & "  , [数量] "
            xSql = xSql & "  , [金額] "
            xSql = xSql & "  , [ﾕｰｻﾞID] "
            xSql = xSql & "  , [更新日付] "
            xSql = xSql & "  , [消費税率区分] "
            xSql = xSql & ") "
            xSql = xSql & "SELECT "
            xSql = xSql & "  Z_TEC合計ﾄﾗﾝｻﾞｸｼｮﾝ.企業CD "
            xSql = xSql & "  , Z_TEC合計ﾄﾗﾝｻﾞｸｼｮﾝ.店番 "
            xSql = xSql & "  , Z_TEC合計ﾄﾗﾝｻﾞｸｼｮﾝ.営業日付 "
            xSql = xSql & "  , '' AS ﾚｼﾞNo "
            xSql = xSql & "  , Z_TEC合計ﾄﾗﾝｻﾞｸｼｮﾝ.会計日時 "
            xSql = xSql & "  , RIGHT(RTRIM(Z_TEC合計ﾄﾗﾝｻﾞｸｼｮﾝ.ﾚｼｰﾄNo),4)"
            xSql = xSql & "  , Z_TEC商品明細ﾄﾗﾝｻﾞｸｼｮﾝ.行番号 "
            xSql = xSql & "  , CASE Z_TEC商品明細ﾄﾗﾝｻﾞｸｼｮﾝ.処理種別2 "
            xSql = xSql & "    WHEN " & P_CON_TORIKESHI_MF_SHORI_SYUBETSU2_TORIKESHI_HANDY & " THEN " & P_CON_TORIKESHI_MF_MENU_TORIKESHI_KUBUN_HANDY
            xSql = xSql & "    WHEN " & P_CON_TORIKESHI_MF_SHORI_SYUBETSU2_TORIKESHI_POS & "   THEN " & P_CON_TORIKESHI_MF_MENU_TORIKESHI_KUBUN_POS
            xSql = xSql & "    ELSE " & P_CON_TORIKESHI_MF_MENU_TORIKESHI_KUBUN_NASHI & " END AS ﾒﾆｭｰ取消区分 "
            xSql = xSql & "  , Z_TEC商品明細ﾄﾗﾝｻﾞｸｼｮﾝ.商品コード "
            xSql = xSql & "  , Z_TEC商品明細ﾄﾗﾝｻﾞｸｼｮﾝ.ﾒﾆｭｰ名称 "
            xSql = xSql & "  , Z_TEC商品明細ﾄﾗﾝｻﾞｸｼｮﾝ.消費税_種別 "
            xSql = xSql & "  , CASE Z_TEC商品明細ﾄﾗﾝｻﾞｸｼｮﾝ.処理種別2 "
            xSql = xSql & "    WHEN " & P_CON_TORIKESHI_MF_SHORI_SYUBETSU2_TORIKESHI_NORMAL
            xSql = xSql & "    THEN Z_TEC商品明細ﾄﾗﾝｻﾞｸｼｮﾝ.数量 "
            xSql = xSql & "    ELSE Z_TEC商品明細ﾄﾗﾝｻﾞｸｼｮﾝ.数量 * (-1) END AS 数量 "
            xSql = xSql & "  , CASE Z_TEC商品明細ﾄﾗﾝｻﾞｸｼｮﾝ.処理種別2 "
            xSql = xSql & "    WHEN " & P_CON_TORIKESHI_MF_SHORI_SYUBETSU2_TORIKESHI_NORMAL
            xSql = xSql & "    THEN Z_TEC商品明細ﾄﾗﾝｻﾞｸｼｮﾝ.合計金額 "
            xSql = xSql & "    ELSE Z_TEC商品明細ﾄﾗﾝｻﾞｸｼｮﾝ.合計金額 * (-1) END AS 合計金額 "
            xSql = xSql & "  , '" & P_CON_PROGRAME_ID & "'"
            xSql = xSql & "  , '" & pNow & "'"
            xSql = xSql & "  , 9 AS 消費税率区分 "
            xSql = xSql & " FROM Z_TEC合計ﾄﾗﾝｻﾞｸｼｮﾝ "
            xSql = xSql & " LEFT JOIN ( "
            xSql = xSql & "    SELECT "
            xSql = xSql & "      企業CD "
            xSql = xSql & "      , 営業日付 "
            xSql = xSql & "      , 店番 "
            xSql = xSql & "      , ﾚｼｰﾄNo "
            xSql = xSql & "      , SUM(合計金額) AS 取消分合計金額 "
            xSql = xSql & "    FROM  Z_TEC商品明細ﾄﾗﾝｻﾞｸｼｮﾝ "
            xSql = xSql & "    WHERE Z_TEC商品明細ﾄﾗﾝｻﾞｸｼｮﾝ.処理種別2 IN (" & P_CON_TORIKESHI_MF_SHORI_SYUBETSU2_TORIKESHI_POS & ", " & P_CON_TORIKESHI_MF_SHORI_SYUBETSU2_TORIKESHI_HANDY & ") "
            xSql = xSql & "    GROUP BY "
            xSql = xSql & "      企業CD "
            xSql = xSql & "      , 営業日付 "
            xSql = xSql & "      , 店番 "
            xSql = xSql & "      , ﾚｼｰﾄNo "
            xSql = xSql & "  ) 商品明細ﾄﾗﾝ "
            xSql = xSql & "    ON Z_TEC合計ﾄﾗﾝｻﾞｸｼｮﾝ.企業CD = 商品明細ﾄﾗﾝ.企業CD "
            xSql = xSql & "    AND Z_TEC合計ﾄﾗﾝｻﾞｸｼｮﾝ.営業日付 = 商品明細ﾄﾗﾝ.営業日付 "
            xSql = xSql & "    AND Z_TEC合計ﾄﾗﾝｻﾞｸｼｮﾝ.店番 = 商品明細ﾄﾗﾝ.店番 "
            xSql = xSql & "    AND Z_TEC合計ﾄﾗﾝｻﾞｸｼｮﾝ.ﾚｼｰﾄNo = 商品明細ﾄﾗﾝ.ﾚｼｰﾄNo "
            xSql = xSql & "  INNER JOIN Z_TEC商品明細ﾄﾗﾝｻﾞｸｼｮﾝ "
            xSql = xSql & "    ON Z_TEC合計ﾄﾗﾝｻﾞｸｼｮﾝ.企業CD = Z_TEC商品明細ﾄﾗﾝｻﾞｸｼｮﾝ.企業CD "
            xSql = xSql & "    AND Z_TEC合計ﾄﾗﾝｻﾞｸｼｮﾝ.営業日付 = Z_TEC商品明細ﾄﾗﾝｻﾞｸｼｮﾝ.営業日付 "
            xSql = xSql & "    AND Z_TEC合計ﾄﾗﾝｻﾞｸｼｮﾝ.店番 = Z_TEC商品明細ﾄﾗﾝｻﾞｸｼｮﾝ.店番 "
            xSql = xSql & "    AND Z_TEC合計ﾄﾗﾝｻﾞｸｼｮﾝ.ﾚｼｰﾄNo = Z_TEC商品明細ﾄﾗﾝｻﾞｸｼｮﾝ.ﾚｼｰﾄNo "
            xSql = xSql & "    AND Z_TEC合計ﾄﾗﾝｻﾞｸｼｮﾝ.会計日時 = Z_TEC商品明細ﾄﾗﾝｻﾞｸｼｮﾝ.会計日時 "
            xSql = xSql & "WHERE "
            xSql = xSql & "  ( Z_TEC合計ﾄﾗﾝｻﾞｸｼｮﾝ.取引種別 IN (" & P_CON_COL_TORIHIKISYUBETSU_TORIHIKI_CHUSHI & ", " & P_CON_COL_TORIHIKISYUBETSU_VOID & ") "
            xSql = xSql & "  OR (Z_TEC合計ﾄﾗﾝｻﾞｸｼｮﾝ.取引種別 = " & P_CON_COL_TORIHIKISYUBETSU_URIAGE & " AND 商品明細ﾄﾗﾝ.企業CD IS NOT NULL) ) "
            xSql = xSql & " AND Z_TEC合計ﾄﾗﾝｻﾞｸｼｮﾝ.企業CD = " & agstrKey(P_CON_KEYARR_IDX_KIGYO_CODE, xIdx)
            xSql = xSql & " AND Z_TEC合計ﾄﾗﾝｻﾞｸｼｮﾝ.営業日付 = '" & agstrKey(P_CON_KEYARR_IDX_EIGYO_HIDUKE, xIdx) & "'"
            xSql = xSql & " AND Z_TEC合計ﾄﾗﾝｻﾞｸｼｮﾝ.店番 = " & agstrKey(P_CON_KEYARR_IDX_TENPO_CODE, xIdx)
            
            'Z_TEC合計ﾄﾗﾝｻﾞｸｼｮﾝ.取引種別 = '22'のデータ(Z_TEC監査よりデータを持ってくる)
            xSql = xSql & "UNION ALL "
            xSql = xSql & "SELECT "
            xSql = xSql & "  Z_TEC合計ﾄﾗﾝｻﾞｸｼｮﾝ.企業CD "
            xSql = xSql & "  , Z_TEC合計ﾄﾗﾝｻﾞｸｼｮﾝ.店番 "
            xSql = xSql & "  , Z_TEC合計ﾄﾗﾝｻﾞｸｼｮﾝ.営業日付 "
            xSql = xSql & "  , '' AS ﾚｼﾞNo "
            xSql = xSql & "  , Z_TEC合計ﾄﾗﾝｻﾞｸｼｮﾝ.会計日時 "
            xSql = xSql & "  , Z_TEC合計ﾄﾗﾝｻﾞｸｼｮﾝ.ﾚｼｰﾄNo "
            xSql = xSql & "  , Z_TEC監査.行番号 "
            xSql = xSql & "  ,1 AS ﾒﾆｭｰ取消区分 "
            xSql = xSql & "  ,Z_TEC監査.商品ｺｰﾄﾞ AS ﾒﾆｭｰCD "
            xSql = xSql & "  ,Z_TEC監査.ﾒﾆｭｰ名称 "
            xSql = xSql & "  ,9 AS 消費税区分 "
            xSql = xSql & "  ,Z_TEC監査.数量 "
            xSql = xSql & "  ,Z_TEC監査.数量 * Z_TEC監査.単価  "
            xSql = xSql & "  , '" & P_CON_PROGRAME_ID & "'"
            xSql = xSql & "  , '" & pNow & "'"
            xSql = xSql & "  , 9 AS 消費税率区分 "
            xSql = xSql & "FROM "
            xSql = xSql & "  Z_TEC合計ﾄﾗﾝｻﾞｸｼｮﾝ "
            xSql = xSql & "  INNER JOIN Z_TEC監査 "
            xSql = xSql & "    ON Z_TEC合計ﾄﾗﾝｻﾞｸｼｮﾝ.企業CD = Z_TEC監査.企業CD "
            xSql = xSql & "    AND Z_TEC合計ﾄﾗﾝｻﾞｸｼｮﾝ.営業日付 = Z_TEC監査.営業日付 "
            xSql = xSql & "    AND Z_TEC合計ﾄﾗﾝｻﾞｸｼｮﾝ.店番 = Z_TEC監査.店番 "
            xSql = xSql & "    AND Z_TEC合計ﾄﾗﾝｻﾞｸｼｮﾝ.ﾚｼｰﾄNo = Z_TEC監査.ﾚｼｰﾄNo "
            '監査ﾌｧｲﾙとの会計日時のJOINは分単位でJOINを行う
            xSql = xSql & "    AND LEFT(Z_TEC合計ﾄﾗﾝｻﾞｸｼｮﾝ.会計日時,16) = LEFT(Z_TEC監査.会計日時,16) "
            xSql = xSql & "WHERE Z_TEC合計ﾄﾗﾝｻﾞｸｼｮﾝ.取引種別 = " & P_CON_COL_TORIHIKISYUBETSU_MIKAIKEI_ORDER
            xSql = xSql & "  AND Z_TEC合計ﾄﾗﾝｻﾞｸｼｮﾝ.企業CD = " & agstrKey(P_CON_KEYARR_IDX_KIGYO_CODE, xIdx)
            xSql = xSql & "  AND Z_TEC合計ﾄﾗﾝｻﾞｸｼｮﾝ.営業日付 = '" & agstrKey(P_CON_KEYARR_IDX_EIGYO_HIDUKE, xIdx) & "'"
            xSql = xSql & "  AND Z_TEC合計ﾄﾗﾝｻﾞｸｼｮﾝ.店番 = " & agstrKey(P_CON_KEYARR_IDX_TENPO_CODE, xIdx)

            adoConn.CommandTimeout = CON_ORIGIN_TIMEOUT
            adoConn.Execute xSql
        End If
    Next xIdx

    afIns_POSTorikeshiReceiptMF = True
    Exit Function

ErrorHandler:

    agstrDBError = Replace(Err.Description, "'", "")
    Call csErrorSet(agstrDBError, agSysError(), "afIns_POSTorikeshiReceiptMF")     'ASPITﾒｰﾙ設定

End Function

Private Function afIns_POSJikanKyakuso(ByVal pNow As String) As Boolean
'************************************************************************
'*  関数名　　: afIns_POSJikanKyakuso(pNow As String) As Boolean
'*  版数　　　: 001
'*  機能概要　: WA(K)_POS日別時間別客層2017F、WA(K)_POS日別客層Fへの登録
'*  引数　　　: pNow：更新日付
'*  戻り値　　: True：正常 False：エラー
'*  備考　　　: WA(K)_POS日別時間別客層2017FからWA(K)_POS日別客層Fへ登録する
'*  　　　　　:
'*  更新履歴　: Rev 17.3.15  No.16_083 TECPOS 客層別売上集信対応 新規作成 by 江崎
'************************************************************************


Dim xSql As String
Dim xIdx As Long

On Error GoTo ErrorHandler

    afIns_POSJikanKyakuso = False

    'WA(K)_POS日別時間別客層2017F、WA(K)_POS日別客層FへのINSERT
    For xIdx = 0 To aglngKey
        
        If agstrKey(P_CON_KEYARR_IDX_WA_WAK_JUDGE, xIdx) <> "NO" Then
            
            'M_売上ﾃﾞｰﾀ取込管理.時間別客層取込ﾌﾗｸﾞ = 1のときのみINSERT
            If apintJikanKyakusoInputFlg = P_CON_FLG_ON Then
                xSql = ""
                xSql = xSql & "INSERT INTO " & agstrKey(P_CON_KEYARR_IDX_WA_WAK_JUDGE, xIdx) & "POS日別時間別客層2017F( "
                xSql = xSql & "    [企業CD] "
                xSql = xSql & "  , [店舗CD] "
                xSql = xSql & "  , [売上日] "
                xSql = xSql & "  , [時間] "
                xSql = xSql & "  , [分] "
                xSql = xSql & "  , [客層CD] "
                xSql = xSql & "  , [O組数] "
                xSql = xSql & "  , [O客数] "
                xSql = xSql & "  , [O金額] "
                xSql = xSql & "  , [S組数] "
                xSql = xSql & "  , [S客数] "
                xSql = xSql & "  , [S金額] "
                xSql = xSql & "  , [ﾕｰｻﾞID] "
                xSql = xSql & "  , [更新日付] "
                xSql = xSql & ") "
                xSql = xSql & " SELECT "
                xSql = xSql & "    [企業CD] "
                xSql = xSql & "  , [店NO] "
                xSql = xSql & "  , [営業日付] "
                xSql = xSql & "  , LEFT([時刻], 2)"
                xSql = xSql & "  , SUBSTRING ([時刻], 4, 2)"
                xSql = xSql & "  , [客層CD] "
                xSql = xSql & "  , SUM([O組数]) "
                xSql = xSql & "  , SUM([O客数]) "
                xSql = xSql & "  , SUM([O金額]) "
                xSql = xSql & "  , SUM([S組数]) "
                xSql = xSql & "  , SUM([S客数]) "
                xSql = xSql & "  , SUM([S金額]) "
                xSql = xSql & "  , '" & P_CON_PROGRAME_ID & "'"
                xSql = xSql & "  , '" & pNow & "'"
                xSql = xSql & " FROM Z_TEC日別時間別客層 "
                xSql = xSql & "WHERE "
                xSql = xSql & "     [企業CD]   =  " & agstrKey(0, xIdx)
                xSql = xSql & " AND [営業日付] = '" & agstrKey(2, xIdx) & "'"
                xSql = xSql & " AND [店NO]     =  " & agstrKey(1, xIdx)
                xSql = xSql & " AND [日計ZCT]  =  " & agstrKey(5, xIdx)
                xSql = xSql & " AND (   ([O客数] <> 0 OR [S客数] <> 0)"
                xSql = xSql & "      OR ([O金額] <> 0 OR [S金額] <> 0))"
                'ﾌﾘｰ集計区分が複数存在する場合に対応
                xSql = xSql & " GROUP BY"
                xSql = xSql & "    [企業CD]"
                xSql = xSql & "  , [店NO] "
                xSql = xSql & "  , [営業日付] "
                xSql = xSql & "  , [時刻] "
                xSql = xSql & "  , [客層CD] "
    
                adoConn.CommandTimeout = CON_ORIGIN_TIMEOUT
                adoConn.Execute xSql
            End If
        
            'M_売上ﾃﾞｰﾀ取込管理.客層別取込ﾌﾗｸﾞ = 1のときのみINSERT
            If apintKyakusoInputFlg = P_CON_FLG_ON Then
                xSql = ""
                xSql = xSql & "INSERT INTO " & agstrKey(P_CON_KEYARR_IDX_WA_WAK_JUDGE, xIdx) & "POS日別客層F( "
                xSql = xSql & "    [企業CD] "
                xSql = xSql & "  , [店舗CD] "
                xSql = xSql & "  , [売上日] "
                xSql = xSql & "  , [客層CD] "
                xSql = xSql & "  , [組数] "
                xSql = xSql & "  , [客数] "
                xSql = xSql & "  , [金額] "
                xSql = xSql & "  , [ﾕｰｻﾞID] "
                xSql = xSql & "  , [更新日付] "
                xSql = xSql & ") "
                xSql = xSql & " SELECT "
                xSql = xSql & "    [企業CD] "
                xSql = xSql & "  , [店NO] "
                xSql = xSql & "  , [営業日付] "
                xSql = xSql & "  , [客層CD] "
                xSql = xSql & "  , [組数] "
                xSql = xSql & "  , [客数] "
                xSql = xSql & "  , [金額]"
                xSql = xSql & "  , '" & P_CON_PROGRAME_ID & "'"
                xSql = xSql & "  , '" & pNow & "'"
                xSql = xSql & " FROM Z_TEC日別客層 "
                xSql = xSql & "WHERE "
                xSql = xSql & "     [企業CD]   =  " & agstrKey(0, xIdx)
                xSql = xSql & " AND [営業日付] = '" & agstrKey(2, xIdx) & "'"
                xSql = xSql & " AND [店NO]     =  " & agstrKey(1, xIdx)
                xSql = xSql & " AND [日計ZCT]  =  " & agstrKey(5, xIdx)
                xSql = xSql & " AND ([客数] <> 0 OR [金額] <> 0)"
    
                adoConn.CommandTimeout = CON_ORIGIN_TIMEOUT
                adoConn.Execute xSql
            End If
        
        End If
    Next xIdx
    
    afIns_POSJikanKyakuso = True
    Exit Function

ErrorHandler:

    agstrDBError = Replace(Err.Description, "'", "")
    Call csErrorSet(agstrDBError, agSysError(), "afIns_POSJikanKyakuso")     'ASPITﾒｰﾙ設定

End Function

Private Function afchkErrCd(ByVal pFlg As Integer, ByVal pKigyoCd As Long, ByVal pTenpoCd As Long, ByVal pUriDate As String) As Boolean
'************************************************************************
'*  関数名　　: afchkErrCd
'*  版数　　　: 001
'*  機能概要　: 企業ﾏｽﾀとの存在ﾁｪｯｸ結果保存
'*  引数　　　: pFlg 1:ﾁｪｯｸ, 0:追加(配列にない場合のみ), pKigyoCd:検索対象企業, pTenpoCd:検索対象店舗, pUriDate:検索対象売上日
'*  戻り値　　: True：一致ﾃﾞｰﾀ有り False：一致ﾃﾞｰﾀ無し
'*  備考　　　: 一致ﾃﾞｰﾀありの場合はデータとして処理しない
'*  更新履歴　: 2006/05/12 Rev 6.5.12 新規作成 by 安倍
'************************************************************************
Dim xCnt As Integer
Dim xIdx As Integer

    afchkErrCd = False

    '企業CDが読み飛ばし対象になってるか確認
    xCnt = cGetArrayCount2(xErrKigyoCd())
    For xIdx = 0 To xCnt - 1
        If CLng(xErrKigyoCd(xIdx)) = pKigyoCd Then
            '一致ﾃﾞｰﾀ有り
            Exit Function
        End If
    Next

    '店舗CDが読み飛ばし対象になってるか確認
    xCnt = cGetArrayCount(xErrTenpoCd())
    For xIdx = 0 To xCnt - 1
        If CLng(xErrTenpoCd(0, xIdx)) = pKigyoCd And CLng(xErrTenpoCd(1, xIdx)) = pTenpoCd Then
            '一致ﾃﾞｰﾀ有り
            Exit Function
        End If
    Next

    '売上日(企業・店舗・売上日)が読み飛ばし対象になってるか確認 → 追加
    xCnt = cGetArrayCount(xErrUriDate())
    For xIdx = 0 To xCnt - 1
        If CLng(xErrUriDate(0, xIdx)) = pKigyoCd And _
           CLng(xErrUriDate(1, xIdx)) = pTenpoCd And _
           xErrUriDate(2, xIdx) = pUriDate Then
            '一致ﾃﾞｰﾀ有り → 読み飛ばすのでFalseで終了
            Exit Function
        End If
    Next

    afchkErrCd = True

End Function

Private Function afinsErrCd(ByVal pErrFlg As Long, ByVal pKigyoCd As Long, ByVal pTenpoCd As Long, _
                            ByVal pUriDate As String, Optional ByVal pGyo As Long = 0) As Boolean
'************************************************************************
'*  関数名　　: afinsErrCd
'*  版数　　　: 001
'*  機能概要　: 読み飛ばし用配列生成
'*  引数　　　: pErrFlg:エラー区分→1(企業) 2(店舗) 3(営業日) 4(その他),
'*  　　　　　: pKigyoCd:対象企業, pTenpoCd:対象店舗, pUriDate:対象売上日
'*  　　　　　: pGyo:
'*  戻り値　　: True：成功 False：失敗
'*  備考　　　:
'*  更新履歴　: 2006/05/12 Rev 6.5.12 新規作成 by 安倍
'*            : Rev 16.9.29 No.16_012 POS取込エラー時対応改善 by 江崎
'************************************************************************
Dim xCnt As Integer
Dim xIdx As Integer
Dim xExs As Integer

    afinsErrCd = False

    xExs = 0    '初期化

    'エラー区分により処理振り分け
    Select Case pErrFlg
    Case 1          '企業未存在
        '企業データ格納
        xCnt = cGetArrayCount2(xErrKigyoCd())

        For xIdx = 0 To xCnt - 1
            If CLng(xErrKigyoCd(xIdx)) = pKigyoCd Then
                '一致ﾃﾞｰﾀ有り → 追加不要
                xExs = 1
            End If
        Next

        If xExs = 0 Then
            ReDim Preserve xErrKigyoCd(xCnt)
            xErrKigyoCd(xCnt) = pKigyoCd
            Call csPutLog("afinsErrCd", "ﾏｽﾀに対象企業CDが存在しません【" & pKigyoCd & "】", agPosExeID)
            
            'ﾒｰﾙ設定
            Call csErrorSet("アスピットに対象企業CDが存在しません【" & pKigyoCd & "】", agSysError(), "afinsErrCd")        'ASPITﾒｰﾙ設定
            
        End If
    Case 2          '店舗未存在
        '店舗データ格納
        xCnt = cGetArrayCount(xErrTenpoCd())

        For xIdx = 0 To xCnt - 1
            If CLng(xErrTenpoCd(0, xIdx)) = pKigyoCd And CLng(xErrTenpoCd(1, xIdx)) = pTenpoCd Then
                '一致ﾃﾞｰﾀ有り → 追加不要
                xExs = 1
            End If
        Next

        If xExs = 0 Then
            ReDim Preserve xErrTenpoCd(1, xCnt)
            xErrTenpoCd(0, xCnt) = pKigyoCd
            xErrTenpoCd(1, xCnt) = pTenpoCd

            Call csPutLog("afinsErrCd", "ﾏｽﾀに対象店舗CDが存在しません  企業CD【" & pKigyoCd & "】店舗CD【" & pTenpoCd & "】", agPosExeID)
            
            'ﾒｰﾙ設定
            Call csErrorSet("アスピットに対象店舗CDが存在しません　企業CD【" & pKigyoCd & "】店舗CD【" & pTenpoCd & "】", agSysError(), "afinsErrCd")        'ASPITﾒｰﾙ設定
        
        End If
    Case 3, 4    '営業日ﾌｫｰﾏｯﾄｴﾗｰ／その他ｴﾗｰ
        '店舗データ格納
        xCnt = cGetArrayCount(xErrUriDate())

        For xIdx = 0 To xCnt - 1
            If CLng(xErrUriDate(0, xIdx)) = pKigyoCd And _
               CLng(xErrUriDate(1, xIdx)) = pTenpoCd And _
               xErrUriDate(2, xIdx) = pUriDate Then
                '一致ﾃﾞｰﾀ有り → 追加不要
                xExs = 1
            End If
        Next

        If xExs = 0 Then
            ReDim Preserve xErrUriDate(2, xCnt)
            xErrUriDate(0, xCnt) = pKigyoCd
            xErrUriDate(1, xCnt) = pTenpoCd
            xErrUriDate(2, xCnt) = pUriDate

            Select Case pErrFlg
            Case 3
                Call csPutLog("afinsErrCd", "営業日のﾌｫｰﾏｯﾄが正しくありません　企業CD【" & pKigyoCd & "】店舗CD【" & pTenpoCd & "】", agPosExeID)
            
                'ﾒｰﾙ設定
                Call csErrorSet("営業日のフォーマットが正しくありません　企業CD【" & pKigyoCd & "】店舗CD【" & pTenpoCd & "】【" & pGyo & "行目】", agSysError(), "afinsErrCd")        'ASPITﾒｰﾙ設定
            Case 4
                Call csPutLog("afinsErrCd", "その他のエラー  企業CD【" & pKigyoCd & "】店舗CD【" & pTenpoCd & "】売上日【" & pUriDate & "】【" & pGyo & "行目】", agPosExeID)
            
                'ﾒｰﾙ設定
                Call csErrorSet("その他のエラー　企業CD【" & pKigyoCd & "】店舗CD【" & pTenpoCd & "】売上日【" & pUriDate & "】【" & pGyo & "行目】", agSysError(), "afinsErrCd")        'ASPITﾒｰﾙ設定
            End Select
        End If
    End Select

    afinsErrCd = True

End Function

Private Function afGetKigyoCd(ByVal KigyoCd As Long)
'************************************************************************
'*  関数名　　: afGetKigyoCd
'*  版数　　　: 001
'*  機能概要　: POS登録企業CDからASPIT企業CDを取得する
'*  引数　　　: KigyoCd: POSから取得した企業CD
'*  戻り値　　: ASPIT登録企業CD
'*  備考　　　: M_企業修正テーブルを参照
'*            : 企業CD取得関数変更(afGetDataImportControl)のため未使用 2011/09/12 by 高木
'*  更新履歴　: 2006/05/12 Rev 6.5.12 新規作成 by 安倍
'************************************************************************
    Dim xSql As String
    Dim xTemp() As String

    afGetKigyoCd = 0

    xSql = "select 企業CD from M_企業修正 "
    xSql = xSql & " where POS企業CD = " & KigyoCd

    Select Case cDaoSel2Mem(xSql, xTemp())
        Case SQL_SUCCESS
            ' 企業修正マスタに登録あり
            afGetKigyoCd = xTemp(0, 0)
        Case SQL_DATA_NONE
            Erase xTemp
            ' 念のためPOS登録企業CDが企業マスタに存在するか調べる
            xSql = "select * from M_企業 where 企業CD = " & KigyoCd
            Select Case cDaoSel2Mem(xSql, xTemp())
                Case SQL_SUCCESS
                    afGetKigyoCd = KigyoCd
                Case SQL_DATA_NONE
                    agstrDBError = "ﾏｽﾀに対象企業CDが存在しません【" & KigyoCd & "】"
                    
                    'ﾒｰﾙ設定
                    Call asSetErrorArray(agstrDBError, "afGetKigyoCd")
                Case SQL_NG
                    agstrDBError = Replace(dbErrDescription, "'", "")
                    
                    'ﾒｰﾙ設定
                    Call asSetErrorArray(agstrDBError, "afGetKigyoCd")
            End Select
        Case SQL_NG
            agstrDBError = Replace(dbErrDescription, "'", "")
                    
            'ﾒｰﾙ設定
            Call asSetErrorArray(agstrDBError, "afGetKigyoCd")
    End Select

    Exit Function
End Function

Private Function afGetDataImportControl(ByVal vKigyoCd As Long, ByVal vTenpoCd As Integer, ByVal vFileName As String)
'************************************************************************
'*  関数名　　: afGetDataImportControl
'*  版数　　　: 001
'*  機能概要　: M_売上ﾃﾞｰﾀ取込管理から各設定を取得する
'*  引数　　　: vKigyoCd  As Long   ：POSから取得した企業CD
'*  　　　　　: vTenpoCd  As Integer：POSから取得した店舗CD
'*  　　　　　: vFileName As String ：対象ﾌｧｲﾙ名
'*  戻り値　　: ASPIT登録企業CD
'*  備考　　　: 各種設定値の取得
'*  更新履歴　: 2011/09/12 Rev 11.9.12  新規作成 by 高木
'*            : 2013/03/21 Rev 13.3.21  店内飲食/持ち帰りデータの取込み処理追加（虎Corp.対応） by 福岡
'*            : 2016/09/29 Rev 16.9.29  No.16_012 POS取込エラー時対応改善 データなしの場合の処理変更 by 江崎
'*            : 2017/03/15 Rev 17.3.15  No.16_083 TECPOS 客層別売上集信対応 by 江崎
'*            : 2017/11/20 Rev 17.11.20 No.17_067  TEC_POS　サーバ優先時の仕様変更(s-721) by 西野
'*            : Rev 18.8.21  No.18_034 売上データダウンロード項目追加の件②(s-853) by 松尾
'*            : Rev 19.8.2   No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 吉村み
'************************************************************************

Dim xSql         As String
Dim xTempArray() As String
Dim xUriageDate  As String          '売上日編集用
Dim xDataNoneMsg As String

    afGetDataImportControl = 0

    '■M_売上ﾃﾞｰﾀ取込管理から設定を取得
    xSql = ""
    xSql = xSql & " SELECT"
    xSql = xSql & "        M_売上ﾃﾞｰﾀ取込管理.企業CD" '0
    xSql = xSql & "       ,時間別税抜ﾌﾗｸﾞ"            '1
    xSql = xSql & "       ,時間別値引ﾌﾗｸﾞ"            '2
    xSql = xSql & "       ,INOUT取込ﾌﾗｸﾞ"             '3
    xSql = xSql & "       ,ﾃｲｸｱｳﾄ用ﾒﾆｭｰCD"            '4
    xSql = xSql & "       ,ﾃｲｸｱｳﾄ用ﾒﾆｭｰ置換CD"        '5
    xSql = xSql & "       ,ﾃｲｸｱｳﾄ用ﾒﾆｭｰ置換名称"      '6
    xSql = xSql & "       ,TECﾌﾘｰ1集計区分"           '7
    xSql = xSql & "       ,TECﾌﾘｰ2集計区分"           '8
    xSql = xSql & "       ,TECﾌﾘｰ3集計区分"           '9
    xSql = xSql & "       ,客層別税ﾌﾗｸﾞ"              '10
    xSql = xSql & "       ,客層別値引ﾌﾗｸﾞ"            '11
    
    xSql = xSql & "       ,時間別取込ﾌﾗｸﾞ"            '12
    xSql = xSql & "       ,ﾒﾆｭｰ別取込ﾌﾗｸﾞ"            '13
    xSql = xSql & "       ,時間別ﾒﾆｭｰ取込ﾌﾗｸﾞ"        '14
    xSql = xSql & "       ,客層別取込ﾌﾗｸﾞ"            '15
    xSql = xSql & "       ,時間別客層取込ﾌﾗｸﾞ"        '16
    xSql = xSql & "       ,支払明細取込ﾌﾗｸﾞ"          '17
    xSql = xSql & "       ,値引明細取込ﾌﾗｸﾞ"          '18
    xSql = xSql & "       ,ﾁｹｯﾄ売上取込ﾌﾗｸﾞ"          '19
    xSql = xSql & "       ,取消明細取込ﾌﾗｸﾞ"          '20
    
    xSql = xSql & "       ,CASE WHEN ISNULL(MNT_企業設定.ｻｰﾊﾞ優先ﾌﾗｸﾞ,0)=0 AND ISNULL(MNT_全企業設定.ｻｰﾊﾞ優先ﾌﾗｸﾞ,0)=0"
    xSql = xSql & "             THEN 0"
    xSql = xSql & "             ELSE M_売上ﾃﾞｰﾀ取込管理.ｻｰﾊﾞ優先ﾌﾗｸﾞ END AS ｻｰﾊﾞ優先ﾌﾗｸﾞ" '21
    xSql = xSql & "       ,ｻｰﾊﾞ優先ﾌﾗｸﾞ_ﾒﾆｭｰ体系"                                         '22
    xSql = xSql & "       ,ｻｰﾊﾞ優先ﾌﾗｸﾞ_ﾒﾆｭｰ名称"                                         '23
    xSql = xSql & "       ,ｻｰﾊﾞ優先ﾌﾗｸﾞ_原価"                                             '24
    xSql = xSql & "       ,TECﾒﾆｭｰ別ﾌﾘｰ集計区分"        '25
    xSql = xSql & "       ,TEC売上税抜計算"             '26
    xSql = xSql & "       ,TEC売上税抜計算端数処理区分" '27
    xSql = xSql & "  FROM M_売上ﾃﾞｰﾀ取込管理"
    xSql = xSql & "  LEFT JOIN"
    xSql = xSql & "     (SELECT 企業CD"
    xSql = xSql & "            ,POS種別"
    xSql = xSql & "            ,ｻｰﾊﾞ優先ﾌﾗｸﾞ"
    xSql = xSql & "     FROM MNT_売上データ取込_詳細フラグ"
    xSql = xSql & "     WHERE 企業CD = 0"
    xSql = xSql & "  ) AS MNT_全企業設定"
    xSql = xSql & "  ON MNT_全企業設定.POS種別 = M_売上ﾃﾞｰﾀ取込管理.POS種別"
    xSql = xSql & "  LEFT JOIN"
    xSql = xSql & "     (SELECT 企業CD"
    xSql = xSql & "            ,POS種別"
    xSql = xSql & "            ,MAX(ｻｰﾊﾞ優先ﾌﾗｸﾞ) AS ｻｰﾊﾞ優先ﾌﾗｸﾞ"
    xSql = xSql & "     FROM MNT_売上データ取込_詳細フラグ"
    xSql = xSql & "     GROUP BY 企業CD,POS種別"
    xSql = xSql & "     )AS MNT_企業設定"
    xSql = xSql & "  ON  MNT_企業設定.企業CD  = M_売上ﾃﾞｰﾀ取込管理.企業CD"
    xSql = xSql & "  AND MNT_企業設定.POS種別 = M_売上ﾃﾞｰﾀ取込管理.POS種別"
    xSql = xSql & " INNER JOIN M_売上データ取込管理_付加情報 付加情報"
    xSql = xSql & "   ON M_売上ﾃﾞｰﾀ取込管理.企業CD  = 付加情報.企業CD"
    xSql = xSql & "  AND M_売上ﾃﾞｰﾀ取込管理.店舗CD  = 付加情報.店舗CD"
    xSql = xSql & "  AND M_売上ﾃﾞｰﾀ取込管理.POS種別 = 付加情報.POS種別"

    xSql = xSql & " WHERE M_売上ﾃﾞｰﾀ取込管理.POS企業CD = " & vKigyoCd
    xSql = xSql & "   AND M_売上ﾃﾞｰﾀ取込管理.店舗CD IN(0, " & vTenpoCd & ")"
    xSql = xSql & "   AND M_売上ﾃﾞｰﾀ取込管理.POS種別 = 0"
    xSql = xSql & " ORDER BY M_売上ﾃﾞｰﾀ取込管理.店舗CD DESC"

    Select Case cDaoSel2Mem(xSql, xTempArray())
    Case SQL_SUCCESS
        '■各ﾃﾞｰﾀの値を変数にｾｯﾄ
        afGetDataImportControl = CLng(xTempArray(0, 0))                                             '--- 企業CD
        apintJikanbetuZeiFlg = IIf(IsNull(xTempArray(1, 0)), 0, CInt(xTempArray(1, 0)))             '--- 時間別税抜ﾌﾗｸﾞ
        agintZikanNebikiFlg = IIf(IsNull(xTempArray(2, 0)), 1, CInt(xTempArray(2, 0)))              '--- 時間別値引ﾌﾗｸﾞ
        agintInOutLoadFlg = IIf(IsNull(xTempArray(3, 0)), 0, CInt(xTempArray(3, 0)))                '--- INOUT取込ﾌﾗｸﾞ
        agstrTakeOutMenuCd = IIf(IsNull(xTempArray(4, 0)), "", CStr(xTempArray(4, 0)))              '--- ﾃｲｸｱｳﾄ用ﾒﾆｭｰCD
        agstrTakeOutMenuReplaceCd = IIf(IsNull(xTempArray(5, 0)), "", CStr(xTempArray(5, 0)))       '--- ﾃｲｸｱｳﾄ用ﾒﾆｭｰ置換CD
        agstrTakeOutMenuReplaceNm = IIf(IsNull(xTempArray(6, 0)), "", CStr(xTempArray(6, 0)))       '--- ﾃｲｸｱｳﾄ用ﾒﾆｭｰ置換名称
        
        apintFleeShukeiKbn1 = IIf(IsNull(xTempArray(7, 0)), 0, CInt(xTempArray(7, 0)))              '--- TECﾌﾘｰ1集計区分
        apintFleeShukeiKbn2 = IIf(IsNull(xTempArray(8, 0)), 0, CInt(xTempArray(8, 0)))              '--- TECﾌﾘｰ2集計区分
        apintFleeShukeiKbn3 = IIf(IsNull(xTempArray(9, 0)), 0, CInt(xTempArray(9, 0)))              '--- TECﾌﾘｰ3集計区分
        apintKyakusoZeiFlg = IIf(IsNull(xTempArray(10, 0)), 0, CInt(xTempArray(10, 0)))             '--- 客層別税ﾌﾗｸﾞ
        apintKyakusoNebikiFlg = IIf(IsNull(xTempArray(11, 0)), 0, CInt(xTempArray(11, 0)))          '--- 客層別値引ﾌﾗｸﾞ
    
        apintJikanInputFlg = IIf(IsNull(xTempArray(12, 0)), 0, CInt(xTempArray(12, 0)))             '--- 時間別取込ﾌﾗｸﾞ
        apintMenuInputFlg = IIf(IsNull(xTempArray(13, 0)), 0, CInt(xTempArray(13, 0)))              '--- ﾒﾆｭｰ別取込ﾌﾗｸﾞ
        apintJikanMenuInputFlg = IIf(IsNull(xTempArray(14, 0)), 0, CInt(xTempArray(14, 0)))         '--- 時間別ﾒﾆｭｰ取込ﾌﾗｸﾞ
        apintKyakusoInputFlg = IIf(IsNull(xTempArray(15, 0)), 0, CInt(xTempArray(15, 0)))           '--- 客層別取込ﾌﾗｸﾞ
        apintJikanKyakusoInputFlg = IIf(IsNull(xTempArray(16, 0)), 0, CInt(xTempArray(16, 0)))      '--- 時間別客層取込ﾌﾗｸﾞ
        apintShiharaiInputFlg = IIf(IsNull(xTempArray(17, 0)), 0, CInt(xTempArray(17, 0)))          '--- 支払明細取込ﾌﾗｸﾞ
        apintNebikiInputFlg = IIf(IsNull(xTempArray(18, 0)), 0, CInt(xTempArray(18, 0)))            '--- 値引明細取込ﾌﾗｸﾞ
        apintTicketInputFlg = IIf(IsNull(xTempArray(19, 0)), 0, CInt(xTempArray(19, 0)))            '--- ﾁｹｯﾄ売上取込ﾌﾗｸﾞ
        apintTorikeshiInputFlg = IIf(IsNull(xTempArray(20, 0)), 0, CInt(xTempArray(20, 0)))         '--- 取消明細取込ﾌﾗｸﾞ
        
        apintServerPriorityFlg = CInt(xTempArray(21, 0))                                            '--- ｻｰﾊﾞ優先ﾌﾗｸﾞ(2の場合、詳細設定参照)
        apintServerPriorityFlg_MenuSystem = CInt(xTempArray(22, 0))                                 '--- ｻｰﾊﾞ優先ﾌﾗｸﾞ_ﾒﾆｭｰ体系
        apintServerPriorityFlg_MenuName = CInt(xTempArray(23, 0))                                   '--- ｻｰﾊﾞ優先ﾌﾗｸﾞ_ﾒﾆｭｰ名称
        apintServerPriorityFlg_Cost = CInt(xTempArray(24, 0))                                       '--- ｻｰﾊﾞ優先ﾌﾗｸﾞ_ﾒﾆｭｰ原価
        
        apintMenubetsuFreeShukeiKbn = IIf(IsNull(xTempArray(25, 0)), 0, CInt(xTempArray(25, 0)))    '--- TECﾒﾆｭｰ別ﾌﾘｰ集計区分
        apintUriageTaxCalc = IIf(IsNull(xTempArray(26, 0)), 0, CInt(xTempArray(26, 0)))             '--- TEC売上税抜計算
        apintUriageTaxCalcHasuKubun = IIf(IsNull(xTempArray(27, 0)), 0, CInt(xTempArray(27, 0)))    '--- TEC売上税抜計算端数処理区分
    Case SQL_DATA_NONE
        'agstrDBError = "M_売上データ取込管理に登録のない企業/店舗です【 " & vKigyoCd & " / " & vTenpoCd & "】"
        'Call csErrorSet(agstrDBError, agSysError(), "afGetDataImportControl")    'ASPITﾒｰﾙ設定
        'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
        xDataNoneMsg = "M_売上データ取込管理に登録のない企業/店舗です【 " & vKigyoCd & " / " & vTenpoCd & "】"
        Call csPutLog("afGetDataImportControl", xDataNoneMsg, agPosExeID, CInt(agLogFlg))
        
        If afCheckInsPosResult(vFileName) Then
            'POS再取込指示情報(L_POS再取込指示F)へ登録
            agstrPosImportInfo_FileName = vFileName             'ﾌｧｲﾙ名セット
            xUriageDate = Left(agstrCsvData(3), 4) & "/" & Mid(agstrCsvData(3), 5, 2) & "/" & Mid(agstrCsvData(3), 7, 2)        '売上日セット
            agstrPosImportInfo_UriageDate = xUriageDate
            agstrPosImportInfo_ErrString = "（POS企業CD/店舗CD：" & agstrCsvData(0) & "/" & agstrCsvData(1) & "）売上取込設定が存在しません"        'ｴﾗｰ内容セット
            Call afInsReImpPosInst            'POS取込再指示情報(L_POS取込再指示F)へ登録
        End If
    Case SQL_NG
        agstrDBError = Replace(dbErrDescription, "'", "")
        'ﾒｰﾙ設定
        Call asSetErrorArray(agstrDBError, "afGetDataImportControl")
    End Select
    
End Function

' Add -S- Rev 13.3.21
Public Function afGetTenpoM(ByVal vKigyoCd As Long, vTenpoCd As Integer, vFileName As String)
'************************************************************************
'*  関数名　　: afGetTenpoM
'*  版数　　　: 001
'*  機能概要　: M_店舗を取得し、データの有無を判断する
'*  引数　　　: vKigyoCd：POSから取得した企業CD
'*  　　　　　: vTenpoCd：POSから取得した店舗CD
'*  　　　　　: vFileName As String ：対象ﾌｧｲﾙ名
'*  戻り値　　: True:有り / False:無し
'*  備考　　　: 各種設定値の取得
'*  更新履歴　: 2013/03/21 Rev 13.3.21 新規作成（虎Corp.対応） by 福岡
'*            : 2016/09/29 Rev 16.9.29 No.16_012 POS取込エラー時対応改善 データなしの場合の処理変更 by 江崎
'************************************************************************

Dim xSql         As String
Dim xTempArray() As String
Dim xUriageDate  As String          '売上日編集用
Dim xDataNoneMsg As String

    afGetTenpoM = False

    '■M_店舗からデータを取得
    xSql = ""
    xSql = xSql & " SELECT 店舗CD"
    xSql = xSql & "  FROM M_店舗"
    xSql = xSql & " WHERE 企業CD = " & vKigyoCd
    xSql = xSql & "   AND 店舗CD = " & vTenpoCd

    Select Case cDaoSel2Mem(xSql, xTempArray())
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        'agstrDBError = "M_店舗に登録のない企業/店舗です【 " & vKigyoCd & " / " & vTenpoCd & "】"
        'Call csErrorSet(agstrDBError, agSysError(), "afGetTenpoM")    'ASPITﾒｰﾙ設定
        'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
        xDataNoneMsg = "M_店舗に登録のない企業/店舗です【 " & vKigyoCd & " / " & vTenpoCd & "】"
        Call csPutLog("afGetTenpoM", xDataNoneMsg, agPosExeID, CInt(agLogFlg))
        
        If afCheckInsPosResult(vFileName) Then
            If agintDatSyoriFlg = P_CON_FLG_REIMPORT Then
                '再取込時は、ﾃｰﾌﾞﾙで設定されている企業、店舗を登録
                agstrPosImportInfo_UriageDate = ""
                agstrPosImportInfo_ErrString = "（取込企業CD/店舗CD：" & vKigyoCd & "/" & vTenpoCd & "）企業/店舗マスタが存在しません"     'ｴﾗｰ内容セット
            Else
                xUriageDate = Left(agstrCsvData(3), 4) & "/" & Mid(agstrCsvData(3), 5, 2) & "/" & Mid(agstrCsvData(3), 7, 2)        '売上日セット
                agstrPosImportInfo_UriageDate = xUriageDate
                agstrPosImportInfo_ErrString = "（POS企業CD/店舗CD：" & agstrCsvData(0) & "/" & agstrCsvData(1) & "）企業/店舗マスタが存在しません"     'ｴﾗｰ内容セット
            End If
            
            'POS取込再指示情報(L_POS取込再指示F)へ登録
            agstrPosImportInfo_FileName = vFileName             'ﾌｧｲﾙ名セット
            Call afInsReImpPosInst            'POS取込再指示情報(L_POS取込再指示F)へ登録
        End If
        Exit Function
    Case SQL_NG
        agstrDBError = Replace(dbErrDescription, "'", "")
        'ﾒｰﾙ設定
        Call asSetErrorArray(agstrDBError, "afGetTenpoM")
        Exit Function
    End Select
    
    afGetTenpoM = True

End Function

Private Function afGetMenuInfo(ByVal vKigyoCd As Long, ByVal vEigyobi As String, ByVal vMiseNo As Integer, ByVal vZCT As Long, _
                               ByVal vTableNm As String, ByVal vTakeOutMenuCd As String, ByRef rMenuInfo() As String)
'************************************************************************
'*  関数名　　: afGetMenuInfo
'*  版数　　　: 001
'*  機能概要　: M_売上データ取込管理に設定されたメニューCDのメニュー情報を取得する
'*  引数　　　: vKigyoCd：企業CD、vEigyobi：営業日付、vMiseNo：店No、vZCT：日計ZCT
'*  　　　　　: vTableNm：テーブル名、vTakeOutMenuCd：TakeoutメニューCD
'*  　　　　　: rMenuInfo()：メニュー情報(メニューグループCD/名称、メニュー部門CD/名称)
'*  戻り値　　: True:成功 / False:失敗
'*  備考　　　:
'*  更新履歴　: 2013/03/21 Rev 13.3.21 新規作成（虎Corp.対応） by 福岡
'************************************************************************

Dim xSql         As String
Dim xDataArray() As String

    afGetMenuInfo = False
        
    ReDim rMenuInfo(3)

    '■メニュー情報を取得
    xSql = ""
    xSql = xSql & " SELECT ISNULL(MAX(ﾒﾆｭｰｸﾞﾙｰﾌﾟCD),0),"
    xSql = xSql & "        ISNULL(MAX(ﾒﾆｭｰ部門CD),0),"
    xSql = xSql & "        ISNULL(MAX(ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称), ''),"
    xSql = xSql & "        ISNULL(MAX(ﾒﾆｭｰ部門名称), '')"
    xSql = xSql & "  FROM " & vTableNm
    xSql = xSql & " WHERE"
    xSql = xSql & " 企業CD = " & vKigyoCd
    xSql = xSql & " AND 営業日付 = '" & vEigyobi & "'"
    xSql = xSql & " AND 店NO = " & vMiseNo
    xSql = xSql & " AND 日計ZCT = " & vZCT
    xSql = xSql & " AND ﾃｲｸｱｳﾄ区分 = 1"
    xSql = xSql & " AND MENU_CD IN (" & vTakeOutMenuCd & ")"

    Select Case cDaoSel2Mem(xSql, xDataArray())
    Case SQL_SUCCESS
        '取得した値をセット
        rMenuInfo(0) = xDataArray(0, 0)
        rMenuInfo(1) = xDataArray(1, 0)
        rMenuInfo(2) = xDataArray(2, 0)
        rMenuInfo(3) = xDataArray(3, 0)
    Case SQL_DATA_NONE
        'データなし時はCD=0、名称=""をセット
        rMenuInfo(0) = "0"
        rMenuInfo(1) = "0"
        rMenuInfo(2) = ""
        rMenuInfo(3) = ""
    Case SQL_NG
        agstrDBError = Replace(dbErrDescription, "'", "")
        'ﾒｰﾙ設定
        Call asSetErrorArray(agstrDBError, "afGetMenuInfo")
        Exit Function
    End Select
        
    afGetMenuInfo = True

End Function
' Add -E- Rev 13.3.21

Public Function afGetDataImportPath() As Integer
'************************************************************************
'*  関数名　　: afGetDataImportPath
'*  版数　　　: 001
'*  機能概要　: M_売上ﾃﾞｰﾀ取込管理から受信パスを取得する
'*  引数　　　: なし
'*  戻り値　　: SQL実行結果
'*  備考　　　:
'*  更新履歴　: 2012/02/17 Rev 12.2.17 新規作成 by tanaka
'*          　: Rev 13.6.28 POS種別を条件に追加 by 土井
'*            : Rev 16.3.25 No.16_002 日本ｼｽﾃﾑﾌﾟﾛｼﾞｪｸﾄPOS対応 by 江崎
'************************************************************************

Dim xSql         As String
Dim xTempArray() As String

    afGetDataImportPath = 0

    '■M_売上ﾃﾞｰﾀ取込管理から個別取込対象企業を取得
    xSql = ""
    xSql = xSql & " select 企業CD"
    xSql = xSql & "       ,個別企業受信ﾊﾟｽ"
    xSql = xSql & "       ,POS種別"
    xSql = xSql & " from M_売上ﾃﾞｰﾀ取込管理"
    xSql = xSql & " where 個別取込ﾌﾗｸﾞ = 1"
    xSql = xSql & "   and POS種別 IN (0, 14)"
    xSql = xSql & " group by 企業CD"
    xSql = xSql & "         ,個別企業受信ﾊﾟｽ"
    xSql = xSql & "         ,POS種別"
    'xSql = xSql & " order by 店舗CD desc"

    afGetDataImportPath = cDaoSel2Mem(xSql, agstrKobetuArray())
    Select Case afGetDataImportPath
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case SQL_NG
        agstrDBError = Replace(dbErrDescription, "'", "")
        'ﾒｰﾙ設定
        Call asSetErrorArray(agstrDBError, "afGetDataImportPath")
    End Select
    
End Function


Private Function afGetDataImportControlKobetu(ByVal vKigyoCd As Long, ByVal vTenpoCd As Integer, ByVal vFileName As String)
'************************************************************************
'*  関数名　　: afGetDataImportControlKobetu
'*  版数　　　: 001
'*  機能概要　: M_売上ﾃﾞｰﾀ取込管理から各設定を取得する(個別企業取込用）
'*  引数　　　: vKigyoCd  As Long   ：POSから取得した企業CD
'*  　　　　　: vTenpoCd  As Integer：POSから取得した店舗CD
'*  　　　　　: vFileName As String ：対象ﾌｧｲﾙ名
'*  戻り値　　: ASPIT登録企業CD
'*  備考　　　: 各種設定値の取得
'*  更新履歴　: 2012/02/17 Rev 12.2.17 新規作成 by tanaka
'*            : 2013/03/21 Rev 13.3.21 店内飲食/持ち帰りデータの取込み処理追加（虎Corp.対応） by 福岡
'*            : 2016/03/25 Rev 16.3.25 No.16_002 日本ｼｽﾃﾑﾌﾟﾛｼﾞｪｸﾄPOS対応(POS種別14を追加) by 江崎
'*            : 2016/09/29 Rev 16.9.29 No.16_012 POS取込エラー時対応改善 データなしの場合の処理変更 by 江崎
'*            : 2017/03/15 Rev 17.3.15  No.16_083 TECPOS 客層別売上集信対応 by 江崎
'*            : 2017/11/20 Rev 17.11.20 No.17_067  TEC_POS　サーバ優先時の仕様変更(s-721) by 西野
'*            : Rev 18.8.21  No.18_034 売上データダウンロード項目追加の件②(s-853) by 松尾
'*            : Rev 19.8.2   No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 吉村み
'************************************************************************

Dim xSql         As String
Dim xTempArray() As String
Dim xUriageDate  As String          '売上日編集用
Dim xDataNoneMsg As String

    afGetDataImportControlKobetu = 0

    '■M_売上ﾃﾞｰﾀ取込管理から設定を取得
    xSql = ""
    xSql = xSql & " SELECT"
    xSql = xSql & "        M_売上ﾃﾞｰﾀ取込管理.企業CD" '0
    xSql = xSql & "       ,時間別税抜ﾌﾗｸﾞ"            '1
    xSql = xSql & "       ,時間別値引ﾌﾗｸﾞ"            '2
    xSql = xSql & "       ,INOUT取込ﾌﾗｸﾞ"             '3
    xSql = xSql & "       ,ﾃｲｸｱｳﾄ用ﾒﾆｭｰCD"            '4
    xSql = xSql & "       ,ﾃｲｸｱｳﾄ用ﾒﾆｭｰ置換CD"        '5
    xSql = xSql & "       ,ﾃｲｸｱｳﾄ用ﾒﾆｭｰ置換名称"      '6
    xSql = xSql & "       ,TECﾌﾘｰ1集計区分"           '7
    xSql = xSql & "       ,TECﾌﾘｰ2集計区分"           '8
    xSql = xSql & "       ,TECﾌﾘｰ3集計区分"           '9
    xSql = xSql & "       ,客層別税ﾌﾗｸﾞ"              '10
    xSql = xSql & "       ,客層別値引ﾌﾗｸﾞ"            '11
    
    xSql = xSql & "       ,時間別取込ﾌﾗｸﾞ"            '12
    xSql = xSql & "       ,ﾒﾆｭｰ別取込ﾌﾗｸﾞ"            '13
    xSql = xSql & "       ,時間別ﾒﾆｭｰ取込ﾌﾗｸﾞ"        '14
    xSql = xSql & "       ,客層別取込ﾌﾗｸﾞ"            '15
    xSql = xSql & "       ,時間別客層取込ﾌﾗｸﾞ"        '16
    xSql = xSql & "       ,支払明細取込ﾌﾗｸﾞ"          '17
    xSql = xSql & "       ,値引明細取込ﾌﾗｸﾞ"          '18
    xSql = xSql & "       ,ﾁｹｯﾄ売上取込ﾌﾗｸﾞ"          '19
    xSql = xSql & "       ,取消明細取込ﾌﾗｸﾞ"          '20
    
    xSql = xSql & "       ,CASE WHEN ISNULL(MNT_企業設定.ｻｰﾊﾞ優先ﾌﾗｸﾞ,0)=0 AND ISNULL(MNT_全企業設定.ｻｰﾊﾞ優先ﾌﾗｸﾞ,0)=0"
    xSql = xSql & "             THEN 0"
    xSql = xSql & "             ELSE M_売上ﾃﾞｰﾀ取込管理.ｻｰﾊﾞ優先ﾌﾗｸﾞ END AS ｻｰﾊﾞ優先ﾌﾗｸﾞ" '21
    xSql = xSql & "       ,ｻｰﾊﾞ優先ﾌﾗｸﾞ_ﾒﾆｭｰ体系                                "         '22
    xSql = xSql & "       ,ｻｰﾊﾞ優先ﾌﾗｸﾞ_ﾒﾆｭｰ名称"                                         '23
    xSql = xSql & "       ,ｻｰﾊﾞ優先ﾌﾗｸﾞ_原価"                                             '24
    xSql = xSql & "       ,TECﾒﾆｭｰ別ﾌﾘｰ集計区分"                                          '25
    xSql = xSql & "       ,TEC売上税抜計算"                                               '26
    xSql = xSql & "       ,TEC売上税抜計算端数処理区分"                                   '27
    
    xSql = xSql & "  FROM M_売上ﾃﾞｰﾀ取込管理"
    xSql = xSql & "  LEFT JOIN"
    xSql = xSql & "     (SELECT 企業CD"
    xSql = xSql & "            ,POS種別"
    xSql = xSql & "            ,MAX(ｻｰﾊﾞ優先ﾌﾗｸﾞ) AS ｻｰﾊﾞ優先ﾌﾗｸﾞ"
    xSql = xSql & "     FROM MNT_売上データ取込_詳細フラグ"
    xSql = xSql & "     WHERE 企業CD = 0"
    xSql = xSql & "     GROUP BY 企業CD,POS種別"
    xSql = xSql & "     ) AS MNT_全企業設定"
    xSql = xSql & "  ON MNT_全企業設定.POS種別 = M_売上ﾃﾞｰﾀ取込管理.POS種別"
    xSql = xSql & "  LEFT JOIN"
    xSql = xSql & "     (SELECT 企業CD"
    xSql = xSql & "            ,POS種別"
    xSql = xSql & "            ,MAX(ｻｰﾊﾞ優先ﾌﾗｸﾞ) AS ｻｰﾊﾞ優先ﾌﾗｸﾞ"
    xSql = xSql & "     FROM MNT_売上データ取込_詳細フラグ"
    xSql = xSql & "     GROUP BY 企業CD,POS種別"
    xSql = xSql & "     )AS MNT_企業設定"
    xSql = xSql & "  ON  MNT_企業設定.企業CD  = M_売上ﾃﾞｰﾀ取込管理.企業CD"
    xSql = xSql & "  AND MNT_企業設定.POS種別 = M_売上ﾃﾞｰﾀ取込管理.POS種別"
    xSql = xSql & " INNER JOIN M_売上データ取込管理_付加情報 付加情報"
    xSql = xSql & "   ON M_売上ﾃﾞｰﾀ取込管理.企業CD  = 付加情報.企業CD"
    xSql = xSql & "  AND M_売上ﾃﾞｰﾀ取込管理.店舗CD  = 付加情報.店舗CD"
    xSql = xSql & "  AND M_売上ﾃﾞｰﾀ取込管理.POS種別 = 付加情報.POS種別"
    
    xSql = xSql & " WHERE M_売上ﾃﾞｰﾀ取込管理.企業CD = " & vKigyoCd
    xSql = xSql & "   AND M_売上ﾃﾞｰﾀ取込管理.店舗CD IN(0, " & vTenpoCd & ")"
    xSql = xSql & "   AND M_売上ﾃﾞｰﾀ取込管理.POS種別 =" & agstrPosImportInfo_PosKind
    xSql = xSql & " ORDER BY M_売上ﾃﾞｰﾀ取込管理.店舗CD DESC"

    Select Case cDaoSel2Mem(xSql, xTempArray())
    Case SQL_SUCCESS
        '■各ﾃﾞｰﾀの値を変数にｾｯﾄ
        afGetDataImportControlKobetu = CLng(xTempArray(0, 0))                                       '--- 企業CD
        apintJikanbetuZeiFlg = IIf(IsNull(xTempArray(1, 0)), 0, CInt(xTempArray(1, 0)))             '--- 時間別税抜ﾌﾗｸﾞ
        agintZikanNebikiFlg = IIf(IsNull(xTempArray(2, 0)), 1, CInt(xTempArray(2, 0)))              '--- 時間別値引ﾌﾗｸﾞ
        agintInOutLoadFlg = IIf(IsNull(xTempArray(3, 0)), 0, CInt(xTempArray(3, 0)))                '--- INOUT取込ﾌﾗｸﾞ
        agstrTakeOutMenuCd = IIf(IsNull(xTempArray(4, 0)), "", CStr(xTempArray(4, 0)))              '--- ﾃｲｸｱｳﾄ用ﾒﾆｭｰCD
        agstrTakeOutMenuReplaceCd = IIf(IsNull(xTempArray(5, 0)), "", CStr(xTempArray(5, 0)))       '--- ﾃｲｸｱｳﾄ用ﾒﾆｭｰ置換CD
        agstrTakeOutMenuReplaceNm = IIf(IsNull(xTempArray(6, 0)), "", CStr(xTempArray(6, 0)))       '--- ﾃｲｸｱｳﾄ用ﾒﾆｭｰ置換名称
        
        apintFleeShukeiKbn1 = IIf(IsNull(xTempArray(7, 0)), 0, CInt(xTempArray(7, 0)))              '--- TECﾌﾘｰ1集計区分
        apintFleeShukeiKbn2 = IIf(IsNull(xTempArray(8, 0)), 0, CInt(xTempArray(8, 0)))              '--- TECﾌﾘｰ2集計区分
        apintFleeShukeiKbn3 = IIf(IsNull(xTempArray(9, 0)), 0, CInt(xTempArray(9, 0)))              '--- TECﾌﾘｰ3集計区分
        apintKyakusoZeiFlg = IIf(IsNull(xTempArray(10, 0)), 0, CInt(xTempArray(10, 0)))             '--- 客層別税ﾌﾗｸﾞ
        apintKyakusoNebikiFlg = IIf(IsNull(xTempArray(11, 0)), 0, CInt(xTempArray(11, 0)))          '--- 客層別値引ﾌﾗｸﾞ
    
        apintJikanInputFlg = IIf(IsNull(xTempArray(12, 0)), 0, CInt(xTempArray(12, 0)))             '--- 時間別取込ﾌﾗｸﾞ
        apintMenuInputFlg = IIf(IsNull(xTempArray(13, 0)), 0, CInt(xTempArray(13, 0)))              '--- ﾒﾆｭｰ別取込ﾌﾗｸﾞ
        apintJikanMenuInputFlg = IIf(IsNull(xTempArray(14, 0)), 0, CInt(xTempArray(14, 0)))         '--- 時間別ﾒﾆｭｰ取込ﾌﾗｸﾞ
        apintKyakusoInputFlg = IIf(IsNull(xTempArray(15, 0)), 0, CInt(xTempArray(15, 0)))           '--- 客層別取込ﾌﾗｸﾞ
        apintJikanKyakusoInputFlg = IIf(IsNull(xTempArray(16, 0)), 0, CInt(xTempArray(16, 0)))      '--- 時間別客層取込ﾌﾗｸﾞ
        apintShiharaiInputFlg = IIf(IsNull(xTempArray(17, 0)), 0, CInt(xTempArray(17, 0)))          '--- 支払明細取込ﾌﾗｸﾞ
        apintNebikiInputFlg = IIf(IsNull(xTempArray(18, 0)), 0, CInt(xTempArray(18, 0)))            '--- 値引明細取込ﾌﾗｸﾞ
        apintTicketInputFlg = IIf(IsNull(xTempArray(19, 0)), 0, CInt(xTempArray(19, 0)))            '--- ﾁｹｯﾄ売上取込ﾌﾗｸﾞ
        apintTorikeshiInputFlg = IIf(IsNull(xTempArray(20, 0)), 0, CInt(xTempArray(20, 0)))         '--- 取消明細取込ﾌﾗｸﾞ
        apintServerPriorityFlg = CInt(xTempArray(21, 0))                                            '--- ｻｰﾊﾞ優先ﾌﾗｸﾞ(2の場合、詳細設定参照)
        apintServerPriorityFlg_MenuSystem = CInt(xTempArray(22, 0))                                 '--- ｻｰﾊﾞ優先ﾌﾗｸﾞ_ﾒﾆｭｰ体系
        apintServerPriorityFlg_MenuName = CInt(xTempArray(23, 0))                                   '--- ｻｰﾊﾞ優先ﾌﾗｸﾞ_ﾒﾆｭｰ名称
        apintServerPriorityFlg_Cost = CInt(xTempArray(24, 0))                                       '--- ｻｰﾊﾞ優先ﾌﾗｸﾞ_ﾒﾆｭｰ原価
        apintMenubetsuFreeShukeiKbn = IIf(IsNull(xTempArray(25, 0)), 0, CInt(xTempArray(25, 0)))    '--- Z_TEC日別時間別ﾒﾆｭｰ精算
        apintUriageTaxCalc = IIf(IsNull(xTempArray(26, 0)), 0, CInt(xTempArray(26, 0)))             '--- TEC売上税抜計算
        apintUriageTaxCalcHasuKubun = IIf(IsNull(xTempArray(27, 0)), 0, CInt(xTempArray(27, 0)))    '--- TEC売上税抜計算端数処理区分
    Case SQL_DATA_NONE
        'agstrDBError = "M_売上データ取込管理に登録のない企業/店舗です【 " & vKigyoCd & " / " & vTenpoCd & "】"
        'ﾒｰﾙ設定
        'Call asSetErrorArray(agstrDBError, "afGetDataImportControlKobetu")
        'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
        xDataNoneMsg = "M_売上データ取込管理に登録のない企業/店舗です【 " & vKigyoCd & " / " & vTenpoCd & "】"
        Call csPutLog("afGetDataImportControlKobetu", xDataNoneMsg, agPosExeID, CInt(agLogFlg))
        
        If afCheckInsPosResult(vFileName) Then
            'ﾌｧｲﾙ名セット
            agstrPosImportInfo_FileName = vFileName
            '売上日セット
            xUriageDate = Left(agstrCsvData(3), 4) & "/" & Mid(agstrCsvData(3), 5, 2) & "/" & Mid(agstrCsvData(3), 7, 2)
            agstrPosImportInfo_UriageDate = xUriageDate
            'ｴﾗｰ内容セット
            agstrPosImportInfo_ErrString = "（POS企業CD/店舗CD：" & agstrCsvData(0) & "/" & agstrCsvData(1) & "）売上取込設定が存在しません"
            'POS取込再指示情報(L_POS取込再指示F)へ登録
            Call afInsReImpPosInst
        End If
    Case SQL_NG
        agstrDBError = Replace(dbErrDescription, "'", "")
        'ﾒｰﾙ設定
        Call asSetErrorArray(agstrDBError, "afGetDataImportControlKobetu")
    End Select
    
End Function

Public Function afInsReImpPosInst()
'************************************************************************
'*  関数名      : Function afInsReImpPosInst()
'*  機能概要    : POS再取込指示情報(L_POS再取込指示F)へ登録
'*  引数        : ByVal pZipFilePath           : ZIPファイルのパス(IN)
'*  　　        : ByVal pDestinarionFilePath   : 解凍先パス(IN)
'*  　　        : ByVal pGmn_hwnd              : 画面ハンドル（画面有り時のみ指定）(IN)
'*  戻り値　　  : ASPIT登録企業CD
'*  備考        :
'*  更新履歴    : Rev 16.9.29 No.16_012 POS取込エラー時対応改善 by 江崎
'************************************************************************
Dim xSql         As String
Dim xWhere       As String
Dim xTemp        As Variant

On Error GoTo Error_Proc

    afInsReImpPosInst = False
        
        '■受信ファイルをバックアップフォルダからコピー
        'バックアップフォルダが無い場合は作成
        If agstrPosImportInfo_FileName <> "" Then
            If Dir(agPosDataBkupPath & agstrPosImportInfo_FileName) <> "" Then
                If Dir(agReImportPath, vbDirectory) = "" Then
                    MkDir agReImportPath
                End If
                FileCopy agPosDataBkupPath & agstrPosImportInfo_FileName, agReImportPath & agstrPosImportInfo_FileName
            End If
        End If
        
        '■L_POS取込再指示Fへ登録
        xSql = ""
        xSql = xSql & "INSERT INTO L_POS再取込指示F"
        xSql = xSql & " ("
        xSql = xSql & "   POS種別"
        xSql = xSql & "  ,取込処理日時"
        xSql = xSql & "  ,処理ｽﾃｰﾀｽ"
        xSql = xSql & "  ,売上日"
        xSql = xSql & "  ,ﾌｧｲﾙ名"
        xSql = xSql & "  ,ﾌｧｲﾙﾊﾟｽ"
        xSql = xSql & "  ,ｴﾗｰ内容"
        xSql = xSql & "  ,取込企業CD"
        xSql = xSql & "  ,取込店舗CD"
        xSql = xSql & "  ,画面指定企業CD"
        xSql = xSql & "  ,画面指定店舗CD"
        xSql = xSql & "  ,再取込方法区分"
        xSql = xSql & "  ,再取込処理日時"
        xSql = xSql & "  ,再取込処理ﾕｰｻﾞID"
        xSql = xSql & "  ,ﾒｰﾙ送信ﾌﾗｸﾞ"
        xSql = xSql & "  ,ﾌﾟﾛｸﾞﾗﾑID"
        xSql = xSql & " ) VALUES"
        xSql = xSql & " ("
        xSql = xSql & "   " & agstrPosImportInfo_PosKind
        xSql = xSql & "  ,'" & agstrPosImportInfo_ImportDate & "'"
        xSql = xSql & "  ,0"
        xSql = xSql & "  ,'" & agstrPosImportInfo_UriageDate & "'"
        xSql = xSql & "  ,'" & agstrPosImportInfo_FileName & "'"
        xSql = xSql & "  ,'" & agstrPosImportInfo_FilePass & "'"
        xSql = xSql & "  ,'" & agstrPosImportInfo_ErrString & "'"
        xSql = xSql & "  ," & agstrPosImportInfo_KigyoCd
        xSql = xSql & "  ," & agstrPosImportInfo_TenpoCd
        xSql = xSql & "  ,0"
        xSql = xSql & "  ,0"
        xSql = xSql & "  ,1"
        xSql = xSql & "  ,''"
        xSql = xSql & "  ,''"
        xSql = xSql & "  ,0"
        xSql = xSql & "  ,'gap620'"
        xSql = xSql & " )"

        adoConn.CommandTimeout = CON_ORIGIN_TIMEOUT
        adoConn.Execute xSql
        
        'エラーファイルを配列に格納(複数ファイルチェック用)
        ReDim Preserve agstrErrFileName(aglngErrFileCount)
        agstrErrFileName(aglngErrFileCount) = agstrPosImportInfo_FileName
        aglngErrFileCount = aglngErrFileCount + 1
        
    afInsReImpPosInst = True

    Exit Function

'☆☆☆　異常処理  ☆☆☆
Error_Proc:
    agstrDBError = Err.Number & ":" & Err.Description
    Call csErrorSet(agstrDBError, agSysError(), "afInsReImpPosInst")    'ASPITﾒｰﾙ設定

End Function

Public Sub asUpdReImpPosInst(vShoriID As Long, vintStatus As Integer)
'************************************************************************
'*  関数名      : Sub asUpdReImpPosInst()
'*  機能概要    : POS取込再指示情報(L_POS取込再指示F)へ更新
'*  引数        : ByVal vShoriID               : 処理ID(IN)
'*  　　        : ByVal vintStatus             : 処理ｽﾃｰﾀｽ(100:正常終了/999:異常終了)(IN)
'*  戻り値　　  :
'*  備考        :
'*  更新履歴    : Rev 16.9.29 No.16_012 POS取込エラー時対応改善 by 江崎
'************************************************************************
Dim xSql         As String

On Error GoTo Error_Proc

    '■L_POS取込再指示Fへ更新
    xSql = ""
    xSql = xSql & " UPDATE L_POS再取込指示F SET"
    xSql = xSql & "   処理ｽﾃｰﾀｽ  = " & vintStatus
    xSql = xSql & " WHERE 処理ID = " & vShoriID

    adoConn.CommandTimeout = CON_ORIGIN_TIMEOUT
    adoConn.Execute xSql

    Exit Sub

'☆☆☆　異常処理  ☆☆☆
Error_Proc:
    If agstrDBError = "" Then
        agstrDBError = Err.Number & ":" & Err.Description
    End If
    Call csErrorSet(agstrDBError, agSysError(), "asUpdReImpPosInst")    'ASPITﾒｰﾙ設定

End Sub

Public Function afGetReImpPosInst() As Integer
'************************************************************************
'*  関数名　　: afGetReImpPosInst
'*  版数　　　: 001
'*  機能概要　: POS再取込指示情報(L_POS再取込指示F)取得
'*  引数　　　: なし
'*  戻り値　　: SQL実行結果
'*  備考　　　:
'*  更新履歴　: Rev 16.9.29 [No.16_012]POS取込エラー時対応改善 新規作成 by 江崎
'************************************************************************

Dim xSql         As String

    afGetReImpPosInst = 0

    '■L_POS取込再指示Fから取込対象ﾌｧｲﾙを取得
    xSql = ""
    xSql = xSql & " SELECT"
    xSql = xSql & "        処理ID"
    xSql = xSql & "       ,POS種別"
    xSql = xSql & "       ,CASE WHEN 画面指定企業CD IS NULL THEN 0 ELSE 画面指定企業CD END"
    xSql = xSql & "       ,CASE WHEN 画面指定店舗CD IS NULL THEN 0 ELSE 画面指定店舗CD END"
    xSql = xSql & "       ,ﾌｧｲﾙ名"
    xSql = xSql & "       ,ﾌｧｲﾙﾊﾟｽ"
    xSql = xSql & "       ,売上日"
    xSql = xSql & "       ,取込企業CD"
    xSql = xSql & "       ,取込店舗CD"
    xSql = xSql & "   FROM"
    xSql = xSql & "        L_POS再取込指示F"
    xSql = xSql & "  WHERE"
    xSql = xSql & "        POS種別 IN (0, 14)"              '0:TEC 14:JSP
    xSql = xSql & "    AND 処理ｽﾃｰﾀｽ = 1"                   '1:指示済かつ未取込(処理待ち)
    xSql = xSql & "  ORDER BY"
    xSql = xSql & "        取込処理日時"
    xSql = xSql & "       ,処理ID"

    afGetReImpPosInst = cDaoSel2Mem(xSql, agstrReImportPosArray())
    Select Case afGetReImpPosInst
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case SQL_NG
        agstrDBError = Replace(dbErrDescription, "'", "")
        'ﾒｰﾙ設定
        Call asSetErrorArray(agstrDBError, "afGetReImpPosInst")
    End Select
    
End Function

Public Sub asSetErrorArray(vstrErr As String, Optional vstrFunc As String = "", Optional vblnEndMsg As Boolean = False)
'************************************************************************
'*  関数名　　: asSetErrorArray
'*  版数　　　: 001
'*  機能概要　: ログ、L_ﾒｰﾙF用の文字列を作成する
'*  引数　　　: vstrErr As String(IN):エラー文字列
'*  　　　　　: Optional vstrFunc As String = ""(IN):ファンクション名がある場合、エラーログに出力される
'*  　　　　　: Optional vblnEndMsg As Boolean = False(IN):正常終了時は別配列に格納する(L_ﾒｰﾙへの出力条件とする)
'*  戻り値　　: SQL実行結果
'*  備考　　　: POS種別、再取込時にﾒｰﾙを送らない箇所があるため関数作成
'*  更新履歴　: Rev 16.9.29 [No.16_012]POS取込エラー時対応改善 新規作成 by 江崎
'************************************************************************
    
    Dim xstrErrString As String
    
    'メイン処理以外はファイル名をセット
    If vblnEndMsg Then
        If agintDatSyoriFlg <> P_CON_FLG_MAIN Then
            Call csErrorSet(vstrErr, agSysAspitEnd(), vstrFunc)     'ASPITﾒｰﾙ設定
        End If
    End If
    
    'POS種別 = 14または再取込の場合は、POS集信ｾﾝﾀｰにﾒｰﾙを送らない
    If (agstrPosImportInfo_PosKind = CON_POS_KIND_14) Or (agintDatSyoriFlg = P_CON_FLG_REIMPORT) Then
        If Not (vblnEndMsg) Then
            Call csErrorSet(vstrErr, agSysError(), vstrFunc)        'ASPITﾒｰﾙ設定
        End If
    Else
        Call csErrorSet(vstrErr, agDatError(), vstrFunc)     'POS集信ｾﾝﾀｰﾒｰﾙ設定
    End If

End Sub

Public Sub asInsPosResult(vStatus As Integer)
'************************************************************************
'*  関数名      : Sub asInsPosResult()
'*  機能概要    : POS取込結果F(L_POS取込結果F)へ登録
'*  引数        : vStatus As Integer : 処理ｽﾃｰﾀｽ(100:正常終了/999:異常終了)(IN)
'*  備考        :
'*  更新履歴    : Rev 16.9.29  No.16_012 POS取込エラー時対応改善 新規作成 by 江崎
'************************************************************************
Dim xSql As String
Dim xStatus As Long
Dim xlngCount As Long
Dim xArrData() As String
Dim xintMakerCd As Integer
Dim xBikoString As String

On Error GoTo Error_Proc

    '企業が設定できなかった場合は登録処理を行わない
    If xKigyoCD = 0 Then Exit Sub

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("asInsPosResult", "L_POS取込結果F登録", agPosExeID, CInt(agLogFlg))
    
    'ﾒｰｶｰCDを取得
    xSql = ""
    xSql = xSql & " SELECT"
    xSql = xSql & "        TOP 1 ﾒｰｶｰCD"
    xSql = xSql & "   FROM M_売上ﾃﾞｰﾀ取込管理_付加情報"
    xSql = xSql & "  WHERE"
    xSql = xSql & "        企業CD  = " & xKigyoCD
    xSql = xSql & "    AND 店舗CD  IN (0," & xTenpoCd & ")"
    xSql = xSql & "    AND POS種別 = " & agstrPosImportInfo_PosKind
    xSql = xSql & "  ORDER BY 店舗CD DESC"
    
    Select Case cDaoSel2Mem(xSql, xArrData())
    Case SQL_SUCCESS
        xintMakerCd = xArrData(0, 0)
    Case SQL_DATA_NONE
        'agstrDBError = "ﾒｰｶｰが取得できませんでした"
        Call csPutLog("asInsPosResult", "ﾒｰｶｰが取得できませんでした", "Err_" & agPosExeID)                'ｴﾗｰﾛｸﾞ
    Case SQL_NG
        'agstrDBError = Replace(dbErrDescription, "'", "")
        Call csPutLog("asInsPosResult", Replace(dbErrDescription, "'", ""), "Err_" & agPosExeID)          'ｴﾗｰﾛｸﾞ
    End Select
    
    '取込対象が存在しない場合、処理を抜ける
    xlngCount = cGetArrayCount(agstrKey)
    If xlngCount = 0 Then Exit Sub
    
    'ステータス編集
    If vStatus = 100 Then
        '正常終了
        Select Case agstrKey(4, 0)
        Case "WA_"
            xStatus = 1
            xBikoString = "正常取込み完了"
        Case "WAK_"
            xStatus = 2
            xBikoString = "(保留)営業日確定画面よりご確認ください"
        Case "NO"
            xStatus = 8
            xBikoString = "既に取り込まれている売上データです"
        End Select
    Else
        '異常終了
        xStatus = 9
        xBikoString = "売上データの取込に失敗しました"
    End If
        
    adoConn.BeginTrans
        
    '■L_POS取込結果Fへ登録
    xSql = ""
    xSql = xSql & "INSERT INTO L_POS取込結果F"
    xSql = xSql & " ("
    xSql = xSql & "   企業CD"
    xSql = xSql & "  ,店舗CD"
    xSql = xSql & "  ,売上日"
    xSql = xSql & "  ,取込日時"
    xSql = xSql & "  ,取込結果"
    xSql = xSql & "  ,備考"
    xSql = xSql & "  ,POS種別"
    xSql = xSql & "  ,ﾒｰｶｰCD"
    xSql = xSql & "  ,ﾌﾟﾛｸﾞﾗﾑID"
    xSql = xSql & "  ,結果送信ﾒｰﾙｱﾄﾞﾚｽ"
    xSql = xSql & "  ,送信済ﾌﾗｸﾞ"
    xSql = xSql & " ) VALUES"
    xSql = xSql & " ("
    xSql = xSql & "   " & xKigyoCD                                              '企業CD
    xSql = xSql & "  ," & xTenpoCd                                              '店舗CD
    xSql = xSql & "  ,'" & xEigyoYMD & "'"                                      '売上日
    xSql = xSql & "  ,'" & Format(Now, "yyyy/mm/dd hh:mm:ss") & "'"             '取込日時(システム日時)
    xSql = xSql & "  ," & xStatus                                               '取込結果
    xSql = xSql & "  ,'" & xBikoString & "'"                                    '備考
    xSql = xSql & "  ," & agstrPosImportInfo_PosKind                            'POS種別
    xSql = xSql & "  ," & xintMakerCd                                           'ﾒｰｶｰCD
    xSql = xSql & "  ,'gap620'"                                                 'ﾌﾟﾛｸﾞﾗﾑID
    xSql = xSql & "  ,''"                                                       '結果送信ﾒｰﾙｱﾄﾞﾚｽ
    xSql = xSql & "  ,0"                                                        '送信済ﾌﾗｸﾞ
    xSql = xSql & " )"

    adoConn.CommandTimeout = CON_ORIGIN_TIMEOUT
    adoConn.Execute xSql

    adoConn.CommitTrans

    Exit Sub

'☆☆☆　異常処理  ☆☆☆
Error_Proc:
    adoConn.RollbackTrans   'ﾛｰﾙﾊﾞｯｸ
    'agstrDBError = Replace(Err.Number & ":" & Err.Description, "'", "")
    Call csPutLog("asInsPosResult", Replace(Err.Number & ":" & Err.Description, "'", ""), "Err_" & agPosExeID)          'ｴﾗｰﾛｸﾞ
    On Error GoTo 0 'ｴﾗｰを初期化

End Sub

Private Function afCheckInsPosResult(vFileName As String)
'************************************************************************
'*  関数名      : Function afCheckInsPosResult()
'*  機能概要    : POS再取込指示情報(L_POS再取込指示F)登録判定
'*  引数        : vFileName As String(IN)：比較ファイル
'*  戻り値　　  : 登録する：True 登録しない：False
'*  備考        :
'*  更新履歴    : Rev 16.9.29  No.16_012 POS取込エラー時対応改善 新規作成 by 江崎
'************************************************************************
    Dim xErrFileExistFlg As Boolean
    Dim xIndex As Long

    xErrFileExistFlg = True
    If aglngErrFileCount > 0 Then
        'L_POS再取込指示Fに登録されているかチェック
        For xIndex = 0 To UBound(agstrErrFileName)
            If agstrErrFileName(xIndex) = vFileName Then
                'L_POS再取込指示Fに登録しない
                xErrFileExistFlg = False
                Exit For
            End If
        Next
    End If

    afCheckInsPosResult = xErrFileExistFlg
End Function

Private Sub afGetMenuitemSql()
'************************************************************************
'*  関数名      : Function afGetMenuitemSql()
'*  機能概要    : ﾒﾆｭｰ項目のSQL生成
'*  引数        :
'*  戻り値　　  :
'*  備考        : M_売上ﾃﾞｰﾀ取込管理.ｻｰﾊﾞ優先ﾌﾗｸﾞ=2(ｻｰﾊﾞ優先・詳細有)かつ
'*              : M_売上ﾃﾞｰﾀ取込管理_付加情報.ｻｰﾊﾞ優先ﾌﾗｸﾞ_***=1(ｻｰﾊﾞ優先)のときとそれ以外で処理分岐
'*  更新履歴    : Rev 17.11.20  No.17_067  TEC_POS　サーバ優先時の仕様変更(s-721) by 西野
'************************************************************************
Dim xTemp As apMenuItemSql

   '初期化
    apMenuSql = xTemp

    'ﾒﾆｭｰ項目のSQL生成
    If apintServerPriorityFlg = 2 And apintServerPriorityFlg_MenuSystem = 1 Then
        apMenuSql.MenuSystem1 = " MAX(ﾒﾆｭｰｸﾞﾙｰﾌﾟCD),MAX(ﾒﾆｭｰ部門CD),"
        apMenuSql.MenuSystem2 = " MAX(ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称),MAX(ﾒﾆｭｰ部門名称),"
    Else
        apMenuSql.MenuSystem1 = " ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,ﾒﾆｭｰ部門CD,"
        apMenuSql.MenuSystem2 = " ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称,ﾒﾆｭｰ部門名称,"
        apMenuSql.Grouping = ",ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,ﾒﾆｭｰ部門CD,ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称,ﾒﾆｭｰ部門名称"
    End If
    
    If apintServerPriorityFlg = 2 And apintServerPriorityFlg_MenuName = 1 Then
        apMenuSql.MenuName = " MAX(ﾒﾆｭｰ名称),"
    Else
        apMenuSql.MenuName = " ﾒﾆｭｰ名称,"
        apMenuSql.Grouping = apMenuSql.Grouping + ",ﾒﾆｭｰ名称"
    End If
    If apintServerPriorityFlg = 2 And apintServerPriorityFlg_Cost = 1 Then
        apMenuSql.Cost = " MAX(原価),"
    Else
        apMenuSql.Cost = " 原価,"
        apMenuSql.Grouping = apMenuSql.Grouping + ",原価"
    End If

End Sub
