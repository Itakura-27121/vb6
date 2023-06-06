Attribute VB_Name = "GNP030"
'*****************************************************************************************************
'   プログラム名    :発注データ更新(GNP030)
'   更新履歴        : Rev 1.0.2 2003/04/02 FTPﾁｪｯｸｴﾗｰ時はメールをはかないように修正 by yamamura
'   更新履歴        : Rev 1.0.3 2003/04/09 エラーメールに店舗CDを追加 by toho大森
'   更新履歴        : Rev 1.0.4 2003/04/16 店舗CDの取得不具合対応 by toho大森
'   更新履歴        : Rev 3.4.25 2003/04/25 ファイル操作時のエラー発生時のログ出力追加 by 山村
'   更新履歴        : Rev 3.6.26 2003/06/26 DTB対応(引継いだ企業CDで処理するように変更) by 山村
'   更新履歴        : Rev 3.8.1 2003/08/01 営業所CDがセットされていないバグ修正 by 山村
'   更新履歴        : Rev 4.1.16 2004/01/16 部門対応、FTPﾃﾞｰﾀの作成ﾀｲﾐﾝｸﾞの変更 by 山村
'   更新履歴        : Rev 5.2.2 2005/02/02 空ﾃﾞｰﾀ対策、ﾛｸﾞ出力機能追加 by 山村
'   更新履歴        : Rev 5.4.27 2005/04/27 旧仕入先で取引のない仕入先があった場合のバグ修正 by 山村
'   更新履歴        : Rev 7.10.31 2007/10/31 発注入力摘要文言対応でレイアウト変更されているための対応 by 安倍
'   更新履歴        : Rev 暫定 2010/1/14 エラー時のリトライ機能追加 by 山村
'   更新履歴        : Rev 14.7.24 業者食材CDTrim対応  by tamura
'   更新履歴        : Rev 15.6.18 No.14_037 各種メール受信設定対応 by 安田
'   更新履歴        : Rev 18.1.23【保守対応】発注締FTPデータ作成で作成されたshorityu.datがjyutyu.datにリネームされる問題を修正 by 末永
'   更新履歴        : Rev 19.9.3 No.18_015 軽減税率対応(s-57) - ②受発注：入力機能 by 鈴木
'   更新履歴        : Rev 23.5.16 V2A9-488トーホー様買掛システム（1次フェーズ） by 徳永
'*****************************************************************************************************
Option Explicit
Option Base 0

Private agAryFileNm() As String             'ファイル名格納配列
Private agintFileCnt As Long                'ファイル数
Private agAryErrMsg() As String             'エラーメッセージ用配列
Private aglngErrIDx As Long                 'エラー配列件数
Private agCtrlData() As String              'M_ｺﾝﾄﾛｰﾙデータ
Private agKigyoData() As String             'M_企業データ
Private agIdx As Long                       'カウンタ
Private apKigyoCd As String                 '企業CD
Private apKigyoPath As String               'PATH
Private apSendMail As String                'MAIL
Private agstrStartTime As String            '起動時間
Private agstrEndTime As String              '終了時間
Private agRecvPath As String                '発注データパス(受信用)
Private agBackPath As String                '発注データパス(バックアップ用)
Private agJDataPath As String               '受注データパス(送信用)
Private agJDataPath_SV As String            '受注データパス(送信用)退避
Private agCSVPath As String                 'CSVデータパス(送信用)
Private aglngDataCnt As Long                'データ入力件数
Private aglngErrCnt As Long                 '発生エラー件数
Private aglngDenCnt As Long                 '入力伝票件数
Private aglngUpdCnt As Long                 '更新伝票件数
Private aglngSyoriCnt As Long               '処理件数
Private aglngDataCntS As Long               'データ入力件数(仕入先毎)
Private aglngDenCntS As Long                '入力伝票件数(仕入先毎)
Private aglngDataCntS_SV As Long            'データ入力件数退避(仕入先毎)
Private aglngDenCntS_SV As Long             '入力伝票件数退避(仕入先毎)
Private agstrFileNm As String               'ファイル名
Private agstrFilePath As String             'ファイルパス
Private agFreefile As Integer               'ファイル番号
Private agstrDataStrAry() As String         'データ格納配列
Private agintFmtErr As Boolean              'フォーマットエラー
Private agKey1 As String                    'ブレイクキー(仕入先)
Private agKey2 As String                    'ブレイクキー(営業所)
Private agKey3 As String                    'ブレイクキー(店舗)
Private agStart As Boolean                  '処理開始フラグ
Private agDatNo As Integer                  'ファイル番号(syorityu.dat用)
Private agCsvNo As Integer                  'ファイル番号(jyutyu.csv用)
Private agTran As Boolean                   'トランザクションフラグ
Private agOpenY As Boolean                  'ファイルOPEN予定フラグ
Private agOpen As Boolean                   'ファイルOPENフラグ
Private agOpenCSV As Boolean                'ファイルOPENフラグ(CSV)
Private aglngRecCnt As Long                 'レコード件数(syorityu.datフッタ用)
Private agHFSyoriDate As String             'データ処理日付(ヘッダ・フッタ用)
Private agHFTime As String                  'データ処理時間(ヘッダ・フッタ用)
Private Type typ_NouhinDay
    ShiireCd As Long                        '仕入先CD
    EigyoCd As Long                         '営業所CD
    TenpoCd As Integer                      '店舗CD
    NouhinDay As Long                       '納品日
End Type
Private agTblNouhinDay() As typ_NouhinDay   '納品日テーブル
Private aglngTblNouhinDayCnt As Long        '納品日テーブル件数

'発注データ(ftphacyu.dat)ヘッダ情報
Private apDenpyoNo As String                '伝票番号
Private apHKigyoCd As String                '発注企業CD
Private apTenpoCd As String                 '店舗CD
Private apBumonCd As String                 '部門CD
Private apDenpyoKubun As String             '伝票区分
Private apHacchuDay As String               '発注日
Private apNouhinDay As String               '納品日
Private apJKigyoCd As String                '受注企業CD
Private apHacchuKubun As String             '発注区分
Private apKamokuCd As String                '科目CD
Private apHattyuNo As Variant                '発注CD

'発注データ(ftphacyu.dat)ヘッダ付加情報
Private apKigyoNm As String                 '企業名
Private apTenpoNm As String                 '店舗名
Private apJKigyoNm As String                '受注企業名
Private apJEigyoCd As Integer               '受注企業営業所CD
Private apJEigyoNm As String                '受注企業営業所名
Private apHFax As String                    '発注FAX番号
Private apHFax_SV As String                 '発注FAX番号(退避用)
Private apTFax As String                    'FAX番号(店舗)
Private apJidouKenpin As Integer            '自動検品区分
Private apHacchuKubun_SV As String          '発注区分(退避用)
Private apMSu As Integer                    '明細行数
Private apHasuKeta As Integer               '合計端数桁数
Private apHasuSyori As Integer              '合計端数処理区分
Private apZeiHasuKeta As Integer            '消費税端数桁数
Private apZeiHasuSyori As Integer           '消費税端数処理区分

'発注データ(ftphacyu.dat)明細情報
Private apGyoNo As Integer                  '行番号
Private apDenpyoNoM(1 To 6) As String       '伝票番号
Private apKigyoSCd(1 To 6) As String        '企業商品CD
Private apShiireSCd(1 To 6) As String       '仕入先商品CD
Private apTanisu(1 To 6) As String          '発注単位数
Private apLotsu(1 To 6) As String           '発注ロット数
Private apTani(1 To 6) As String            '発注単位
Private apFugou(1 To 6) As String           '数量符号
Private apSuryo(1 To 6) As String           '数量
Private apGentanka(1 To 6) As String        '原単価
Private apGenkaFugou(1 To 6) As String      '原価金額符号
Private apGenkaKin(1 To 6) As String        '原価金額

'発注データ(ftphacyu.dat)明細付加情報
Private apKigyoSNm(1 To 6) As String        '企業食材名称
Private apGyosyaSCd(1 To 6) As String       '業者食材CD
Private apHTani(1 To 6) As Currency         '発注単位
Private apHTaniNM(1 To 6) As String         '発注単位名
Private apTTani(1 To 6) As Currency         '単価単位
Private apTTaniNM(1 To 6) As String         '単価単位名
Private apHIrisu(1 To 6) As Currency        '発注入数
Private apKikaku(1 To 6) As String          '規格
Private apKamoku(1 To 6) As Integer         '科目CD
Private apZeiKubun(1 To 6) As Integer       '消費税区分

'受注データ(jyucyu.dat)ファイルレイアウト
Private Type TXT_FHead                      'ファイルヘッダ
    Kubun As String * 1                     'レコード区分
    Syubetu As String * 2                   'データ種別
    SyoriDate As String * 8                 'データ処理日付
    Time As String * 6                      'データ処理時間
    Date As String * 8                      'データ日付
    HKigyoCd As String * 8                  '発注企業CD
    JKigyoCd As String * 8                  '受注企業CD
    JEigyoCd As String * 3                  '受注企業営業所CD
    RecSize As String * 3                   'レコードサイズ
    TestId As String * 1                    'テストID
    Bikou As String * 80                    '備考
End Type
Private Type TXT_FFoot                      'ファイルフッタ
    Kubun As String * 1                     'レコード区分
    Syubetu As String * 2                   'データ種別
    SyoriDate As String * 8                 'データ処理日付
    Time As String * 6                      'データ処理時間
    Date As String * 8                      'データ日付
    HKigyoCd As String * 8                  '発注企業CD
    JKigyoCd As String * 8                  '受注企業CD
    JEigyoCd As String * 3                  '受注企業営業所CD
    Kensu As String * 6                     'レコード件数
    Bikou As String * 78                    '備考
End Type
Private Type Txt_Head                       '伝票ヘッダ
    Kubun As String * 1                     'レコード区分
    Syubetu As String * 2                   'データ種別
    DenpyoNo As String * 8                  '伝票番号
    HKigyoCd As String * 8                  '発注企業CD
    TenpoCd As String * 4                   '店舗CD
    BumonCd As String * 4                   '部門CD
    DenpyoKubun As String * 1               '伝票区分
    HacchuDay As String * 8                 '発注日
    NouhinDay As String * 8                 '納品日
    JKigyoCd As String * 8                  '受注企業CD
    JEigyoCd As String * 3                  '受注企業営業所CD
    HacchuKubun As String * 1               '発注区分
    KamokuCd As String * 4                  '科目CD
    Bikou As String * 68                    '備考
End Type
Private Type Txt_HeadOp                     '伝票ヘッダオプション
    Kubun As String * 1                     'レコード区分
    Syubetu As String * 2                   'データ種別
    DenpyoNo As String * 8                  '伝票番号
    HKigyoNm As String * 30                 '発注企業名
    TenpoNm As String * 30                  '店舗名
    JKigyoNm As String * 30                 '受注企業名
    Bikou As String * 27                    '備考
End Type
Private Type Txt_Meisai                     '伝票明細
    Kubun As String * 1                     'レコード区分
    Syubetu As String * 2                   'データ種別
    DenpyoNo As String * 8                  '伝票番号
    GyoNo As String * 2                     '行番号
    KigyoSCd As String * 13                 '企業商品CD
    ShiireSCd As String * 13                '仕入先商品CD
    Tanisu As String * 10                   '発注単位数
    Lotsu As String * 8                     '発注ロット数
    Tani As String * 8                      '発注単位
    Fugou As String * 1                     '数量符号
    Suryo As String * 10                    '数量
    Gentanka As String * 9                  '原単価
    GenkaFugou As String * 1                '原価金額符号
    GenkaKin As String * 10                 '原価金額
    Bikou As String * 32                    '備考
End Type
Private Type Txt_MeisaiOp                   '伝票明細オプション
    Kubun As String * 1                     'レコード区分
    Syubetu As String * 2                   'データ種別
    DenpyoNo As String * 8                  '伝票番号
    GyoNo As String * 2                     '行番号
    ShohinNm As String * 50                 '商品名
    Kikaku As String * 20                   '規格
    Bikou As String * 45                    '備考
End Type

Private apSokujiFlg As Boolean              '即時送信フラグ

'エラーテキスト用
Private apFno As Integer
Private apFlen As Integer
Private Const CON_TRYCNT As Integer = 5
Private agLogFlg As String          'ﾛｸﾞ吐出しﾌﾗｸﾞ(INIより取得)

Private agSysErrFlg As Boolean      'ｼｽﾃﾑｴﾗｰﾌﾗｸﾞ

'新しいプロセスとそのプライマリスレッドを作成する関数の宣言
Declare Function CreateProcess Lib "kernel32" Alias "CreateProcessA" _
   (ByVal lpApplicationName As String, ByVal lpCommandLine As String, _
    lpProcessAttributes As SECURITY_ATTRIBUTES, _
    lpThreadAttributes As SECURITY_ATTRIBUTES, _
    ByVal bInheritHandles As Long, _
    ByVal dwCreationFlags As Long, _
    lpEnvironment As Any, _
    ByVal lpCurrentDriectory As String, _
    lpStartupInfo As STARTUPINFO, _
    lpProcessInformation As PROCESS_INFORMATION) As Long
    
'指定されたプロセスの終了状態を取得する関数の宣言
Declare Function GetExitCodeProcess Lib "kernel32" _
   (ByVal hProcess As Long, _
    lpExitCode As Long) As Long
Public Const STATUS_PENDING = &H103&
Public Const STILL_ACTIVE = STATUS_PENDING

Private Declare Sub Sleep Lib "kernel32" (ByVal DWMILLISECONDS As Long)
    
'API用構造体変数
Private agudtProcessAtt As SECURITY_ATTRIBUTES
Private agudtThreadAtt As SECURITY_ATTRIBUTES
Private agudtStartupInfo As STARTUPINFO
Private agudtProcessInfo As PROCESS_INFORMATION

'セキュリティ属性に関する情報を定義する構造体
Type SECURITY_ATTRIBUTES
  nLength              As Long
  lpSecurityDescriptor As Long
  bInheritHandle       As Long
End Type

'新しいプロセスのメインウィンドウの表示状態を定義する構造体
Type STARTUPINFO
    cb              As Long
    lpReserved      As Long
    lpDesktop       As Long
    lpTitle         As Long
    dwX             As Long
    dwY             As Long
    dwXSize         As Long
    dwYSize         As Long
    dwXCountChars   As Long
    dwYCountChars   As Long
    dwFillAttribute As Long
    dwFlags         As Long
    wShowWindow     As Integer
    cbReserved2     As Integer
    lpReserved2     As Long
    hStdInput       As Long
    hStdOutput      As Long
    hStdError       As Long
End Type

'新しいプロセスに関する識別情報を定義する構造体
Type PROCESS_INFORMATION
    hProcess    As Long
    hThread     As Long
    DWPROCESSID As Long
    dwThreadId  As Long
End Type

Sub Main()
'************************************************************************
'*  関数名　　: Sub Main()
'*  版数　　　: 001
'*  機能概要　: 発注データ更新
'*  引数　　  : なし
'*  戻り値　  : なし
'*  備考　　  :
'*  更新履歴  : 2002/11/18 Ver 001 版数を001とする  by 不老
'*  更新履歴  : Rev 18.1.23【保守対応】発注締FTPデータ作成で作成されたshorityu.datがjyutyu.datにリネームされる問題を修正 by 末永
'*  更新履歴  : Rev 23.5.16 V2A9-488トーホー様買掛システム（1次フェーズ） by 徳永
'************************************************************************
Dim xIdx As Long
Dim xRet As Boolean
Dim xTemp() As String
Dim xFtpPathFlg As Integer  'ファイルパスフラグ
Dim xFtpPathName As String  'ファイルパス区分名
Dim xTry As Integer
Dim xFTPFlg As Boolean
Dim xFTPPath() As String
Dim xFileNm As String
Dim xSql As String
Dim xFreefile As Integer
Dim xSqlResult As String      'SQL結果

On Error Resume Next

    agLogFlg = Trim(INIGetSettingString("LOG", "GNP030", CurDir & "\CONST.INI"))
    If agLogFlg = "" Then agLogFlg = "0"

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("Main", "処理開始", "gnp030", CInt(agLogFlg))

    '初期化
    Erase agstrLogData
    Erase agstrError
    
    '即時フラグ初期化
    apSokujiFlg = False
    
    'ﾃﾞｰﾀﾍﾞｰｽ接続
    If Not (cfConnectDatabase) Then
        Call csPutLog("cfConnectDatabase", "ﾃﾞｰﾀﾍﾞｰｽ接続ｴﾗｰ", "Err_gnp030")
        Exit Sub
    End If
    
    '起動時間取得
    agstrStartTime = Format(Now, "yyyy/mm/dd hh:nn:ss")
    
    '引継ぎ情報
    apKigyoCd = Command()
    apKigyoCd = Format(apKigyoCd, "00000000")
       
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("Main", "M_FTP企業管理情報取得【" & apKigyoCd & "】", "gnp030", CInt(agLogFlg))
    
    'ファイルパスフラグ初期化
    xFtpPathFlg = 0
    'M_FTP企業管理 情報取得
    dbSQL = "SELECT FTPﾊﾟｽ, ﾒｰﾙｱﾄﾞﾚｽ " & _
            "FROM M_FTP企業管理 WHERE 企業CD = " & apKigyoCd
    xSqlResult = cDaoSel2Mem(dbSQL, xTemp())
    '異常終了の場合
    If xSqlResult = SQL_NG Then
        Call csPutLog("Main", dbErrDescription, "Err_gnp030")
        dbErrDescription = "ＦＴＰファイルパスの取得に失敗しました。　" & dbErrDescription
        Call asErrorSet(dbErrDescription)
        GoTo End_Proc
    ElseIf xSqlResult = SQL_SUCCESS Then
    'データが存在する場合
        xFtpPathFlg = 1 'M_FTP企業管理を使用
        xFtpPathName = "M_FTP企業管理"
        apKigyoPath = xTemp(0, 0)       'FTPパス
        apSendMail = xTemp(1, 0)        'メールアドレス
    End If
    
    If xFtpPathFlg <> 1 Then
        'M_FTP企業管理_新 情報取得
        dbSQL = "SELECT FTPﾊﾟｽ, ﾒｰﾙｱﾄﾞﾚｽ " & _
            "FROM M_FTP企業管理_新 WHERE 企業CD = " & apKigyoCd
        xSqlResult = cDaoSel2Mem(dbSQL, xTemp())
        '異常終了／M_FTP企業管理、M_FTP企業管理_新 にファイルパスが存在しない場合
        If xSqlResult <> SQL_SUCCESS Then
            Call csPutLog("Main", dbErrDescription, "Err_gnp030")
            dbErrDescription = "ＦＴＰファイルパスの取得に失敗しました。　" & dbErrDescription
            Call asErrorSet(dbErrDescription)
            GoTo End_Proc
        Else
        'データが存在する場合
            xFtpPathFlg = 2 'M_FTP企業管理_新を使用
            xFtpPathName = "M_FTP企業管理_新"
            apKigyoPath = xTemp(0, 0)       'FTPパス
            apSendMail = xTemp(1, 0)        'メールアドレス
        End If
    End If
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("Main", "M_ｺﾝﾄﾛｰﾙ情報取得", "gnp030", CInt(agLogFlg))
    
    'M_ｺﾝﾄﾛｰﾙ情報取得
    dbSQL = "SELECT ﾃﾞｰﾀ受信ﾌｧｲﾙﾊﾟｽ, ASP担当ﾒｰﾙｱﾄﾞﾚｽ, FAX送信ﾌｫﾙﾀﾞ, 新消費税率, 旧消費税率, 新消費税開始日, 発注日切替時間 " & _
            "FROM M_ｺﾝﾄﾛｰﾙ WHERE ID = 1"
    If cDaoSel2Mem(dbSQL, agCtrlData()) <> SQL_SUCCESS Then
'        dbErrDescription = "コントロールマスタの取得に失敗しました。" & dbErrDescription
        Call asErrorSet(dbErrDescription)
        Call csPutLog("Main", CStr(dbErrDescription), "Err_gnp030")
        GoTo End_Proc
    End If
    
    cSetYenMark (agCtrlData(0, 0))
    agRecvPath = agCtrlData(0, 0) & apKigyoPath & "\"
    agBackPath = agRecvPath & "BACK\"
    cSetYenMark (agCtrlData(2, 0))
    agCSVPath = agCtrlData(2, 0)
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("Main", "M_企業情報取得", "gnp030", CInt(agLogFlg))
    
    'M_企業情報取得
    dbSQL = "SELECT  ASP担当窓口ﾒｰﾙｱﾄﾞﾚｽ, 企業略称, 企業名称 " & _
            "FROM M_企業 WHERE 企業CD = " & CLng(apKigyoCd)
    If cDaoSel2Mem(dbSQL, agKigyoData()) <> SQL_SUCCESS Then
'        dbErrDescription = "企業マスタの取得に失敗しました。" & dbErrDescription
        Call asErrorSet(dbErrDescription)
        Call csPutLog("Main", CStr(dbErrDescription), "Err_gnp030")
        GoTo End_Proc
    End If
        
    'ファイル名取得
    If afFilesToArray(agRecvPath, False, False, agAryFileNm()) = False Then
'        agstrEndTime = Format(Now, "yyyy/mm/dd hh:nn:ss")
        GoTo End_Proc
    End If
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("Main", "受注ﾃﾞｰﾀｻｰﾊﾞｰﾊﾟｽ取得", "gnp030", CInt(agLogFlg))
    
    xFTPFlg = False
    xSql = " SELECT WK_ﾊﾟｽ.受注ﾃﾞｰﾀｻｰﾊﾞｰﾊﾟｽ FROM " & xFtpPathName & " AS FTPTABLE WITH(NOLOCK) " & _
           " INNER JOIN M_企業選択 WITH(NOLOCK) ON FTPTABLE.企業CD=M_企業選択.企業CD" & _
           " INNER JOIN (SELECT 仕入先CD,受注ﾃﾞｰﾀｻｰﾊﾞｰﾊﾟｽ FROM M_仕入先 WITH(NOLOCK) WHERE 発注区分 IN (0,1)" & _
           "      UNION SELECT 仕入先CD,受注ﾃﾞｰﾀｻｰﾊﾞｰﾊﾟｽ FROM M_仕入先営業所 WITH(NOLOCK) WHERE 発注区分 IN (0,1)) AS WK_ﾊﾟｽ " & _
           "      ON M_企業選択.仕入先CD=WK_ﾊﾟｽ.仕入先CD" & _
           " LEFT JOIN H_締対象店舗F " & _
           " ON H_締対象店舗F.受注ﾃﾞｰﾀｻｰﾊﾞｰﾊﾟｽ = WK_ﾊﾟｽ.受注ﾃﾞｰﾀｻｰﾊﾞｰﾊﾟｽ" & _
           " AND H_締対象店舗F.処理ﾌﾗｸﾞ <> 9" & _
           " WHERE FTPTABLE.企業CD=" & CLng(apKigyoCd) & _
           " GROUP BY WK_ﾊﾟｽ.受注ﾃﾞｰﾀｻｰﾊﾞｰﾊﾟｽ" & _
           " ORDER BY MAX(ISNULL(処理ﾌﾗｸﾞ, 0))" '締処理中でないパスから発注締処理中チェックしていく。
    Select Case cDaoSel2Mem(xSql, xFTPPath())
    Case SQL_SUCCESS
        xFTPFlg = True
        For xIdx = 0 To UBound(xFTPPath, 2)
            xFileNm = xFTPPath(0, xIdx) & "jyutyu.dat"
            'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
            Call csPutLog("Main", "ﾌｧｲﾙﾘﾈｰﾑ【" & xFTPPath(0, xIdx) & "】", "gnp030", CInt(agLogFlg))
            '★★★★★　発注締起動中ﾁｪｯｸ  ★★★★★
            xTry = 0
            Do
                If afShimeShoriCheck(xFTPPath(0, xIdx), xTry) Then
                '締処理中でなければ、チェックを抜ける
                    Exit Do
                End If
                
                '締処理中（H_締対象店舗.受注ﾃﾞｰﾀｻｰﾊﾞｰﾊﾟｽが取得した受注ﾃﾞｰﾀｻｰﾊﾞｰﾊﾟｽと一致かつH_締対象店舗.処理ﾌﾗｸﾞ<>9）ならば、10秒待機
                If xTry > 0 Then
                    If xTry > CON_TRYCNT Then
                        'リトライ数オーバー時の処理
                        Call asErrorSet("システムエラーが発生したため、データはバックアップフォルダには移動しません。(" & agRecvPath & ")")
                        Call csPutLog("FTPﾁｪｯｸ", "システムエラーが発生したため、データはバックアップフォルダには移動しません。(" & agRecvPath & ")", "Err_gnp030")
                        '終了処理
                        GoTo End_Proc
                    Else
                        Call csPutLog("FTPﾁｪｯｸ", "異常終了したためリトライします。" & xTry & "回目", "Err_gnp030")
                    End If
                Else
                    Call csPutLog("FTPﾁｪｯｸ", "発注締起動中【" & xFTPPath(0, xIdx) & "】", "Wait_gnp030")
                    DoEvents
                    Sleep 10000     '10秒待機
                    If Format(DateAdd("n", 2, agstrStartTime), "yyyy/mm/dd hh:nn:ss") < Format(Now, "yyyy/mm/dd hh:nn:ss") Then
                    '2分待って、処理中の場合は処理終了。次のバッチ起動に委ねる
                        Call asErrorSet("発注締処理が終わっていない可能性があります。処理を確認してください【" & xFTPPath(0, xIdx) & "】")
                        Call csPutLog("afGetData", "発注締処理が終わっていない可能性があります【" & xFTPPath(0, xIdx) & "】", "Err_gnp030")
                        Erase xFTPPath
                        '終了処理
                        GoTo End_Proc
                    End If
                End If
                
            Loop
            
            If Dir(xFTPPath(0, xIdx) & "gnp030") = "" Then
                Call csPutFile("gnp030", "FTP発注起動中", xFTPPath(0, xIdx) & "gnp030")
            End If
            If Dir(xFileNm) <> "" Then
                Name xFileNm As xFTPPath(0, xIdx) & "syorityu.dat"
                If Err <> 0 Then
                    Call asErrorSet(dbErrDescription)
                    Call csPutLog("Main", CStr(Err.Description), "Err_gnp030")
                    GoTo End_Proc
                End If
            End If
        Next
    Case SQL_NG
        Call asErrorSet(dbErrDescription)
        Call csPutLog("Main", CStr(dbErrDescription), "Err_gnp030")
        GoTo End_Proc
    End Select
    
    '発注データ更新(フォルダに存在するファイル数分)
    If agintFileCnt > 0 Then
        For xIdx = 0 To UBound(agAryFileNm(), 1)
            agSysErrFlg = True
            '発注データファイル(ftphacyu***.dat)データ取得
            If afGetDat(xIdx) = True Then
'                xRet = afChkAndData
                'WKの削除
                If Not (afDelWk) Then GoTo End_Proc
                'チェック・データ登録更新
                If Not (afChkAndData) Then GoTo End_Proc
                '即時フラグ確認
                If Not (afCheckSokuji) Then GoTo End_Proc
                
                aglngUpdCnt = 0
                xTry = 0
                Do
                'WK→DB
                    xTry = xTry + 1
                    If xTry > 1 Then
                        Erase agstrError
                        ReDim Preserve agstrError(0)
                        agstrError(0) = "異常終了したためリトライします。" & xTry - 1 & "回目"
                    End If
                Loop Until afWkToDB = True Or xTry > CON_TRYCNT
                If xTry > CON_TRYCNT Then
                    agSysErrFlg = False
                End If
                If agSysErrFlg = False Then
                    Call asErrorSet("システムエラーが発生したため、データはバックアップフォルダには移動しません。(" & agRecvPath & agstrFileNm & ")")
                End If
                '終了処理
                Call apEndTreatment
            Else
                GoTo End_Proc
            End If
            
            If agSysErrFlg = True Then
                '処理済発注データファイル(ftphacyu***.dat)退避
                If Dir(agBackPath, vbDirectory) = "" Then
                    MkDir agBackPath
                    If Err <> 0 Then
                        dbErrDescription = Replace(Err.Description, "'", "")
                        Call asErrorSet(dbErrDescription)
                        Call csPutLog("Main", CStr(dbErrDescription), "Err_gnp030")
                        GoTo End_Proc
                    End If
                End If
                Name agRecvPath & agstrFileNm As agBackPath & Format(Now(), "yyyymmddhhnnss") & agstrFileNm
                If Err <> 0 Then
                    dbErrDescription = Replace(Err.Description, "'", "")
                    Call asErrorSet(dbErrDescription)
                    Call csPutLog("Main", CStr(Err.Description), "Err_gnp030")
                    GoTo End_Proc
                End If
            End If
        Next xIdx
    End If
    
    If xFTPFlg = True Then
        For xIdx = 0 To UBound(xFTPPath, 2)
            xFileNm = xFTPPath(0, xIdx) & "syorityu.dat"
            If Dir(xFileNm) <> "" Then
                Name xFileNm As xFTPPath(0, xIdx) & "jyutyu.dat"
                If Err <> 0 Then
                    dbErrDescription = Replace(Err.Description, "'", "")
                    Call asErrorSet(dbErrDescription)
                    Call csPutLog("Main", CStr(Err.Description), "Err_gnp030")
                    GoTo End_Proc
                End If
            Else
                '空データ作成
                xFreefile = FreeFile
                xFileNm = xFTPPath(0, xIdx) & "jyutyu.dat"
                Open xFileNm For Binary Access Write As xFreefile
                Close xFreefile
                If Err <> 0 Then
                    dbErrDescription = Replace(Err.Description, "'", "")
                    Call asErrorSet(dbErrDescription)
                    Call csPutLog("Main", CStr(Err.Description), "Err_gnp030")
                    GoTo End_Proc
                End If
            End If
            If Dir(xFTPPath(0, xIdx) & "gnp030") <> "" Then
                Kill (xFTPPath(0, xIdx) & "gnp030")
            End If
        Next
    End If
    
    '即時メール送信：発注データ更新(GNP030) →　受注お知らせメール(TWP140)
    If apSokujiFlg = True Then
        Call csPutLog("Main", "即時送信【" & apKigyoCd & "】", "gnp030", CInt(agLogFlg))
        xRet = afExec("../BATCH_net/TWP140/TWP140.exe", "99:99")
    End If
    
    dbErrDescription = "正常終了"
           
End_Proc:
    
    '終了ログ出力
    agstrEndTime = Format(Now, "yyyy/mm/dd hh:nn:ss")
    Call csInsBatchLog("GNP030", agstrStartTime, agstrEndTime, CStr(dbErrDescription))
    Call asSetLogData(agstrStartTime, agstrEndTime)
    Call csLMailSet(agstrLogData())
    Call cfCloseDatabase
    
    '万が一の為の処理(ﾌｧｲﾙ名戻し作業)
    If cGetArrayCount2(xFTPPath) > 0 Then
        For xIdx = 0 To UBound(xFTPPath, 2)
            If Dir(xFTPPath(0, xIdx) & "gnp030") <> "" Then
                Kill (xFTPPath(0, xIdx) & "gnp030")
            End If
            If Dir(xFTPPath(0, xIdx) & "syorityu.dat") <> "" Then
                If Dir(xFTPPath(0, xIdx) & "jyutyu.dat") <> "" Then
                    Name xFTPPath(0, xIdx) & "syorityu.dat" As xFTPPath(0, xIdx) & "err_syorityu" & Format(agstrStartTime, "yyyymmddhhnnss") & ".dat"
                    Call csPutLog("Main", "ｴﾗｰ時：ﾌｧｲﾙ名戻し処理【" & xFTPPath(0, xIdx) & "err_syorityu" & Format(agstrStartTime, "yyyymmddhhnnss") & ".dat" & "】", "Err_gnp030")
                Else
                    Name xFTPPath(0, xIdx) & "syorityu.dat" As xFTPPath(0, xIdx) & "jyutyu.dat"
                    Call csPutLog("Main", "ｴﾗｰ時：ﾌｧｲﾙ名戻し処理【" & xFTPPath(0, xIdx) & "jyutyu.dat" & "】", "Err_gnp030")
                End If
            End If
        Next
    End If
    
     'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("Main", "処理終了", "gnp030", CInt(agLogFlg))
        
End Sub

Private Function afFilesToArray(apstrDir As String, fIncludeHidden As Boolean, _
                                fIncludeSystem As Boolean, astrIn() As String) As Boolean
'**************************************************************************************************
'*  関数名　　: Private Function afFilesToArray(apstrDir As String, fIncludeHidden As Boolean, _
'*                                fIncludeSystem As Boolean, astrIn() As String)
'*  版数　　　: 001
'*  機能概要　: 与えられた配列に指定されたディレクトリのファイルのリストを格納
'*  引数　　　: apstrDir:上位フォルダのパス
'*            : fIncludeHidden:隠しファイルを含めるかどうかのフラグ
'*            : fIncludeSystem:システムファイルを含めるかどうかのフラグ
'*            : astrIn():ファイル名格納配列
'*  戻り値　　:
'*  備考　　　:
'*  更新履歴　: 2002/11/19 Ver 001 版数を001とする  by 不老
'**************************************************************************************************
Dim apstrTempFile As String     'File名
Dim lngAttr As Long             'オプションフラグ
Dim apstrTempDir As String      'フォルダのパス
Dim FSO

On Error GoTo Err_Handler

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("Main", "処理対象ﾌｧｲﾙ取得", "gnp030", CInt(agLogFlg))

    'FileSystemObjectの作成
    Set FSO = CreateObject("Scripting.FileSystemObject")
    
    '初期化
    agintFileCnt = 0            'ファイル数
    afFilesToArray = False      '戻り値初期化
    Erase agAryFileNm
    
    ' オプションフラグを構築
    lngAttr = VBA.vbNormal
    
    If fIncludeHidden Then
      lngAttr = lngAttr + VBA.vbHidden
    End If
    
    If fIncludeSystem Then
      lngAttr = lngAttr + VBA.vbSystem
    End If
    
    ' 末尾の\マークを確認、なければ追加する
    If Right(apstrDir, 1) <> "\" Then
      apstrTempDir = apstrDir & "\"
    Else
      apstrTempDir = apstrDir
    End If
    
    'フォルダ存在チェック
    If Not FSO.FolderExists(apstrTempDir) Then
        dbErrDescription = "フォルダ「" & apstrTempDir & "」が存在しません"
        Call asErrorSet(dbErrDescription)
        Exit Function
    End If
    
    'パスで指定したフォルダの中の最初のファイル名を取得
    apstrTempFile = Dir(apstrTempDir, lngAttr)
    
    If apstrTempFile = "" Then
        'ファイル無し
        afFilesToArray = True
        Exit Function
    End If
       
    '個々のファイルを処理する
    Do Until apstrTempFile = ""
      'ファイル名が存在し、かつ頭7文字が"ftphacyu"か"FTPHACYU"のファイルを検索
        If LCase(Left(apstrTempFile, 8)) = "ftphacyu" Then
'        If (apstrTempFile <> "" And Left(apstrTempFile, 8) = "ftphacyu") Or (apstrTempFile <> "" And Left(apstrTempFile, 8) = "FTPHACYU") Then
            'ＦＴＰ送信済みチェック
            If Not (reName(apstrTempDir & apstrTempFile)) Then
'                Call asErrorLog_text(0, "発注データ更新:" & Format(Now, "yyyy/mm/dd hh:nn:ss") & "(" & apstrTempFile & ")", "ftpchk")
                Call csPutLog("gnp030", "ﾌｧｲﾙ名【" & apstrTempFile & "】", "ftpchk")
            Else
                ' 配列を拡張し、ファイル名を配列にセット
                ReDim Preserve astrIn(agintFileCnt)
                astrIn(agintFileCnt) = apstrTempFile
                agintFileCnt = agintFileCnt + 1
            End If
        End If
        '次のファイルを検索
        apstrTempFile = Dir
    Loop
    
    afFilesToArray = True
    
    Exit Function
    
Err_Handler:

    dbErrNumber = Err.Number
    dbErrDescription = Err.Description
    On Error GoTo 0
    Call asErrorSet(dbErrDescription)
    
    Call csPutLog("afFilesToArray", CStr(dbErrDescription), "Err_gnp030")
'    Call asErrorLog_text(1, "afFilesToArray:" & apDenpyoNo & " ERR:(" & dbErrNumber & ") DESCRIPTION:" & dbErrDescription, "Err_Gnp030")
    
End Function

Private Function afGetDat(apintIdx As Long) As Boolean
'************************************************************************
'*  関数名　　: Private Function afGetDat() As Boolean
'*  版数　　　: 001
'*  機能概要　: 発注データファイル(ftphacyu***.dat)データ取得
'*  引数　　　: apintIdx:配列添え字
'*  戻り値　　: True:成功        false:失敗
'*  備考　　　:
'*  更新履歴　: 2002/11/19 Ver 001 版数を001とする  by 不老
'************************************************************************
Dim apIdx As Long
    
On Error GoTo Err_Handler


    '初期値
    afGetDat = False
    apIdx = 0
    aglngDataCnt = 0
    aglngDenCnt = 0
    aglngErrCnt = 0
    aglngUpdCnt = 0
    Erase agAryErrMsg          'エラーメッセージ用配列初期化
    aglngErrIDx = 0
    
    'ファイル名設定
    agstrFileNm = agAryFileNm(apintIdx)
    agstrFilePath = agRecvPath & agstrFileNm
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afGetDat", "発注ﾃﾞｰﾀ取得【" & agstrFileNm & "】", "gnp030", CInt(agLogFlg))
        
    'ファイルオープン
    agFreefile = FreeFile
    Open agstrFilePath For Input As agFreefile
    
    'ファイルの終端までループを繰り返す
    Do While Not EOF(agFreefile)
        ReDim Preserve agstrDataStrAry(aglngDataCnt)
        Input #agFreefile, agstrDataStrAry(aglngDataCnt)
        If Left(agstrDataStrAry(aglngDataCnt), 3) = "H01" Then
            aglngDenCnt = aglngDenCnt + 1 '入力伝票件数
        End If
        If Left(agstrDataStrAry(aglngDataCnt), 1) <> "A" Or Left(agstrDataStrAry(aglngDataCnt), 1) <> "Z" Then
            aglngDataCnt = aglngDataCnt + 1 'ﾍｯﾀﾞ、ﾌｯﾀはｶｳﾝﾄしない
        End If
    Loop
'    aglngDataCnt = aglngDataCnt - 2 'データ入力件数
    
    'ファイルクローズ
    Close agFreefile
    
    afGetDat = True
    
    Exit Function

Err_Handler:

    dbErrNumber = Err.Number
    dbErrDescription = Err.Description
    On Error GoTo 0
    
    Call csPutLog("afGetDat", CStr(dbErrDescription), "Err_gnp030")
    Call asErrorSet(dbErrDescription)

End Function

Private Function afChkAndData() As Boolean
'************************************************************************
'*  関数名　　: Private Function afChkAndData() As Boolean
'*  版数　　　: 001
'*  機能概要　: チェック・登録更新処理
'*  引数　　　: なし
'*  戻り値　　: True:成功        false:失敗
'*  備考　　　:
'*  更新履歴　: 2002/11/19 Ver 001 版数を001とする  by 不老
'************************************************************************
Dim apintIdx As Integer         'ｶｳﾝﾀ
Dim xFlg As Boolean             'ﾌﾗｸﾞ
Dim aplngCnt As Long
Dim xIdx As Long

On Error GoTo Err_Handler

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afChkAndData", "ﾃﾞｰﾀﾁｪｯｸ/登録処理", "gnp030", CInt(agLogFlg))

    '初期化
    afChkAndData = True
    
    aplngCnt = cGetArrayCount2(agstrDataStrAry)
    agintFmtErr = True
    aglngSyoriCnt = 0
    aglngDataCntS = 0
    aglngDenCntS = 0
    xFlg = True
    agKey1 = ""
    agKey2 = ""
    agKey3 = ""
    agStart = False
    agOpen = False
    agOpenCSV = False
    agTran = False
    For xIdx = 1 To 6
        apDenpyoNoM(xIdx) = ""
    Next xIdx
    
    If aplngCnt = 0 Then
        Call apSetErrForArray("ファイルフォーマットエラー(空データ)")
        agintFmtErr = False
        aglngErrCnt = aglngErrCnt + 1
        Exit Function
    End If
    
    'ヘッダチェック(レコード区分／データ種別)
    If Left(agstrDataStrAry(0), 3) <> "A00" Then
        Call apSetErrForArray("ファイルヘッダフォーマットエラー")
        agintFmtErr = False
        aglngErrCnt = aglngErrCnt + 1
        Exit Function
    End If
    
    'フッタチェック(レコード区分／データ種別／レコード件数)
    If Left(agstrDataStrAry(aplngCnt - 1), 3) <> "Z00" Then
        Call apSetErrForArray("ファイルフッタフォーマットエラー")
        agintFmtErr = False
        aglngErrCnt = aglngErrCnt + 1
        Exit Function
    End If
    If IsNumeric(Mid(agstrDataStrAry(aplngCnt - 1), 34, 6)) = False Then
        Call apSetErrForArray("ファイルフッタ 『レコード件数』数値エラー")
        agintFmtErr = False
        aglngErrCnt = aglngErrCnt + 1
        Exit Function
    Else
        If CCur(Mid(agstrDataStrAry(aplngCnt - 1), 34, 6)) <> aplngCnt - 2 Then
            Call apSetErrForArray("ファイルフッタ レコード件数が入力件数と異なります(入力データ：" & CCur(Mid(agstrDataStrAry(aplngCnt - 1), 34, 6)) & "件,実レコード件数：" & aplngCnt - 2 & "件)")
            agintFmtErr = False
            aglngErrCnt = aglngErrCnt + 1
            Exit Function
        End If
    End If
    
    '伝票レコード件数分繰り返し
    For apintIdx = 1 To aplngCnt - 2
        
        'データ入力件数カウント
        aglngSyoriCnt = aglngSyoriCnt + 1
        
        'レコード区分・データ種別判別
        Select Case Left(agstrDataStrAry(apintIdx), 3)
                        
            Case "H01"  '伝票ヘッダ
                
                'データ登録更新(伝票ブレイク時)
                If aglngSyoriCnt > 1 Then
                    If xFlg = True Then
'                        If afData("") = False Then
                        If Not (afNyuSyuka) Then
                        
                            '次のファイルへ
'                            Call apRollBack
                            aglngErrCnt = aglngErrCnt + 1
                            Exit Function
                        End If
                    End If
                End If
                
                '伝票ヘッダチェック
                xFlg = afChkHD(apintIdx)
                If xFlg = False Then
                    aglngErrCnt = aglngErrCnt + 1
                End If
                
                '伝票明細テーブル初期化
                For xIdx = 1 To 6
                    apDenpyoNoM(xIdx) = ""
                Next xIdx
    
            Case "H02"  '伝票明細
                
                '伝票明細チェック
                If xFlg = True Then
                    xFlg = afChkMD(apintIdx)
                    If xFlg = False Then
                        aglngErrCnt = aglngErrCnt + 1
                    End If
                    
                    'データ登録更新(最終伝票時)
                    If aglngSyoriCnt = aplngCnt - 2 Then
                        If xFlg = True Then
'                        If afData("END") = False Then
                            If Not (afNyuSyuka) Then
                                '次のファイルへ
'                                Call apRollBack
                                aglngErrCnt = aglngErrCnt + 1
                                Exit Function
                            End If
                        Else
                        
                        End If
                    End If
                End If
            Case Else   '以外エラー
                '次のファイルへ
'                Call apRollBack
                agintFmtErr = False
                aglngErrCnt = aglngErrCnt + 1
                Exit Function
        End Select
    Next
           
    Exit Function
    
Err_Handler:

    afChkAndData = False
    
    dbErrNumber = Err.Number
    dbErrDescription = Err.Description
    On Error GoTo 0
    Call asErrorSet(dbErrDescription)
       
    Call csPutLog("afChkAndData", CStr(dbErrDescription), "Err_gnp030")
'    Call asErrorLog_text(3, "afChkAndData:" & apDenpyoNo & " ERR:(" & dbErrNumber & ") DESCRIPTION:" & dbErrDescription, "Err_Gnp030")
    
End Function

Private Function afChkHD(apintIdx As Integer) As Boolean
'********************************************************************************
'*  関数名　　: Private Function afChkHD(apintIdx As Long) As Boolean
'*  版数　　　: 002
'*  機能概要　: 伝票ヘッダチェック
'*  引数　　　: apintIdx:配列添え字
'*  戻り値　　: True:成功        false:失敗
'*  備考　　　:
'*  更新履歴　: 2002/11/19 Ver 001 版数を001とする  by 不老
'*  更新履歴　: 2003/04/09 Ver 002 エラーメールに店舗CDを追加 by toho大森
'*  更新履歴  : Rev 23.5.16 V2A9-488トーホー様買掛システム（1次フェーズ） by 徳永
'********************************************************************************
Dim xRet  As Integer
Dim xTbl() As String
Dim xBumonFlg As Boolean
Dim xIdx As Integer

On Error GoTo Error_Handler

    '戻り値初期化
    afChkHD = False
    
    '項目値取得
    apDenpyoNo = Mid(agstrDataStrAry(apintIdx), 4, 8)                    '伝票番号
    apHKigyoCd = Mid(agstrDataStrAry(apintIdx), 12, 8)                   '発注企業CD
    apTenpoCd = Mid(agstrDataStrAry(apintIdx), 20, 4)                    '店舗CD
    apBumonCd = Mid(agstrDataStrAry(apintIdx), 24, 4)                    '部門CD
    apDenpyoKubun = Mid(agstrDataStrAry(apintIdx), 28, 1)                '伝票区分
    apHacchuDay = Mid(agstrDataStrAry(apintIdx), 29, 8)                  '発注日
    apNouhinDay = Mid(agstrDataStrAry(apintIdx), 37, 8)                  '納品日
    apJKigyoCd = Mid(agstrDataStrAry(apintIdx), 45, 8)                   '受注企業CD
    apKamokuCd = Mid(agstrDataStrAry(apintIdx), 53, 4)                   '科目CD
    apHattyuNo = Mid(agstrDataStrAry(apintIdx), 57, 6)                   '発注NO
    
    '伝票番号チェック
    If IsNumeric(apDenpyoNo) = False Then
        Call apSetErrForArray("伝票番号(" & apDenpyoNo & "),店舗CD(" & apTenpoCd & ")『伝票番号』" & FieldErr2)
        Exit Function
    Else
        apDenpyoNo = CCur(apDenpyoNo)
        If apDenpyoNo <= 0 Then
            Call apSetErrForArray("伝票番号(" & apDenpyoNo & "),店舗CD(" & apTenpoCd & ")『伝票番号』" & FieldErr3)
            Exit Function
        End If
    End If
    
    '発注企業CDチェック
    If IsNumeric(apHKigyoCd) = False Then
        Call apSetErrForArray("伝票番号(" & apDenpyoNo & "),店舗CD(" & apTenpoCd & ")『発注企業CD』" & FieldErr2)
        Exit Function
    Else
        If CCur(apHKigyoCd) <> CCur(apKigyoCd) Then
            Call apSetErrForArray("伝票番号(" & apDenpyoNo & "),店舗CD(" & apTenpoCd & ") 発注企業CDとフォルダが一致しません")
            Exit Function
        Else
            apHKigyoCd = CCur(apHKigyoCd)
            If apHKigyoCd <= 0 Then
                Call apSetErrForArray("伝票番号(" & apDenpyoNo & "),店舗CD(" & apTenpoCd & ")『発注企業CD』" & FieldErr3)
                Exit Function
            End If
        End If
    End If
'    If Format(apHKigyoCd, "00000000") <> apKigyoCd Then
'        Call apSetErrForArray("伝票番号(" & apDenpyoNo & "),店舗CD(" & apTenpoCd & ")『発注企業CD』" & FieldErr3)
'        Exit Function
'    End If
    apKigyoNm = agKigyoData(2, 0)
    
    '伝票番号重複チェック
    dbSQL = " SELECT 企業伝票番号 " & _
            " FROM S_入出荷予定伝票HF " & _
            " WHERE 企業CD = " & apHKigyoCd & " AND 企業伝票番号 = " & apDenpyoNo & _
            " UNION " & _
            " SELECT 企業伝票番号 " & _
            " FROM S_仕入伝票HF " & _
            " WHERE 企業CD = " & apHKigyoCd & " AND 企業伝票番号 = " & apDenpyoNo
    xRet = cDaoSel2Mem(dbSQL, xTbl())
    Select Case xRet
        Case SQL_SUCCESS
            Call apSetErrForArray("伝票番号(" & apDenpyoNo & "),店舗CD(" & apTenpoCd & ")『伝票番号』" & FieldErr5)
            Exit Function
        Case SQL_NG
            agSysErrFlg = False
            Call asErrorSet(dbErrDescription & "(" & agstrFileNm & ")")
            Call csPutLog("afChkHD", "企業(" & apHKigyoCd & ") 伝票番号(" & apDenpyoNo & ")  " & CStr(dbErrDescription) & "【SQL】" & dbSQL, "Err_gnp030")
            Exit Function
    End Select
    
    '店舗CDチェック
    If IsNumeric(apTenpoCd) = False Then
        Call apSetErrForArray("伝票番号(" & apDenpyoNo & "),店舗CD(" & apTenpoCd & ")『店舗CD』" & FieldErr2)
        Exit Function
    Else
        apTenpoCd = CCur(apTenpoCd)
        If apTenpoCd <= 0 Then
            Call apSetErrForArray("伝票番号(" & apDenpyoNo & "),店舗CD(" & apTenpoCd & ")『店舗CD』" & FieldErr3)
            Exit Function
        End If
    End If
    dbSQL = "SELECT 店舗名称, FAX番号 " & _
            "FROM M_店舗 " & _
            "WHERE 企業CD = " & apHKigyoCd & " AND 店舗CD = " & apTenpoCd
    xRet = cDaoSel2Mem(dbSQL, xTbl())
    Select Case xRet
        Case SQL_SUCCESS
            apTenpoNm = xTbl(0, 0)
            apTFax = xTbl(1, 0)
        Case SQL_DATA_NONE
            Call apSetErrForArray("伝票番号(" & apDenpyoNo & "),店舗CD(" & apTenpoCd & ")『店舗CD』" & FieldErr4)
            Exit Function
        Case SQL_NG
            Call asErrorSet(dbErrDescription & "(" & agstrFileNm & ")")
            Call csPutLog("afChkHD", "企業(" & apHKigyoCd & ") 伝票番号(" & apDenpyoNo & ")  " & CStr(dbErrDescription) & "【SQL】" & dbSQL, "Err_gnp030")
            Exit Function
    End Select
    
    '部門CDチェック
    If IsNumeric(apBumonCd) = False Then
        Call apSetErrForArray("伝票番号(" & apDenpyoNo & "),店舗CD(" & apTenpoCd & ")『部門CD』" & FieldErr2)
        Exit Function
    Else
        apBumonCd = CCur(apBumonCd)
    End If
'    If apBumonCd <> 0 Then
        dbSQL = "SELECT 部門CD " & _
                "FROM M_部門 " & _
                "WHERE 企業CD = " & apHKigyoCd & " AND 店舗CD = " & apTenpoCd ' & " AND 部門CD = " & apBumonCd
        xRet = cDaoSel2Mem(dbSQL, xTbl())
        Select Case xRet
            Case SQL_SUCCESS
                For xIdx = 0 To UBound(xTbl, 2)
                    If CCur(xTbl(0, xIdx)) = apBumonCd Then
                        xBumonFlg = True
                        Exit For
                    End If
                    xBumonFlg = False
                Next
                If xBumonFlg = False Then
                    If apBumonCd = 0 Then
                        Call apSetErrForArray("伝票番号(" & apDenpyoNo & "),店舗CD(" & apTenpoCd & ")『部門CD』は必須です")
                        Exit Function
                    Else
                        Call apSetErrForArray("伝票番号(" & apDenpyoNo & "),店舗CD(" & apTenpoCd & ")『部門CD』" & FieldErr4)
                        Exit Function
                    End If
                End If
            Case SQL_DATA_NONE
                If apBumonCd <> 0 Then
                    Call apSetErrForArray("伝票番号(" & apDenpyoNo & "),店舗CD(" & apTenpoCd & ")『部門CD』" & FieldErr4)
                    Exit Function
                End If
            Case SQL_NG
                Call asErrorSet(dbErrDescription & "(" & agstrFileNm & ")")
                Call csPutLog("afChkHD", "企業(" & apHKigyoCd & ") 伝票番号(" & apDenpyoNo & ")  " & CStr(dbErrDescription), "Err_gnp030")
                Exit Function
        End Select
'    End If
    
    '伝票区分チェック
    apDenpyoKubun = 0
    
    '発注日チェック(無効な日付の場合、現在日を設定)
'    If IsNumeric(apHacchuDay) = False Then
'        Call apSetErrForArray("伝票番号(" & apDenpyoNo & ")『発注日』" & FieldErr2)
'        Exit Function
'    Else
'        If apHacchuDay <> "99999999" And apHacchuDay <> "00000000" Then
'            If IsDate(Mid(apHacchuDay, 1, 4) & "/" & Mid(apHacchuDay, 5, 2) & "/" & Mid(apHacchuDay, 7, 2)) = False Then
'                Call apSetErrForArray("伝票番号(" & apDenpyoNo & ")『発注日』" & FieldErr3)
'                Exit Function
'            End If
'        End If
'    End If
    If IsNumeric(apHacchuDay) = False Then
        apHacchuDay = Format(Now(), "yyyymmdd")
    Else
        If IsDate(Mid(apHacchuDay, 1, 4) & "/" & Mid(apHacchuDay, 5, 2) & "/" & Mid(apHacchuDay, 7, 2)) = False Then
            apHacchuDay = Format(Now(), "yyyymmdd")
        End If
    End If
    
    '納品日チェック(無効値の場合、後で設定)
    If apNouhinDay <> "        " And apNouhinDay <> "00000000" And apNouhinDay <> "99999999" Then
        If IsNumeric(apNouhinDay) = False Then
            Call apSetErrForArray("伝票番号(" & apDenpyoNo & "),店舗CD(" & apTenpoCd & ")『納品日』" & FieldErr2)
            Exit Function
        Else
            apNouhinDay = CCur(apNouhinDay)
            If IsDate(Mid(apNouhinDay, 1, 4) & "/" & Mid(apNouhinDay, 5, 2) & "/" & Mid(apNouhinDay, 7, 2)) = False Then
                Call apSetErrForArray("伝票番号(" & apDenpyoNo & "),店舗CD(" & apTenpoCd & ")『納品日』" & FieldErr3)
                Exit Function
            End If
        End If
    End If

    '受注企業CDチェック
    If IsNumeric(apJKigyoCd) = False Then
        Call apSetErrForArray("伝票番号(" & apDenpyoNo & "),店舗CD(" & apTenpoCd & ")『受注企業CD』" & FieldErr2)
        Exit Function
    Else
        apJKigyoCd = CCur(apJKigyoCd)
        If apJKigyoCd <= 0 Then
            Call apSetErrForArray("伝票番号(" & apDenpyoNo & "),店舗CD(" & apTenpoCd & ")『受注企業CD』" & FieldErr3)
            Exit Function
        End If
    End If
    dbSQL = "SELECT 仕入先名称, 発注区分, 受注ﾃﾞｰﾀｻｰﾊﾞｰﾊﾟｽ, 発注FAX番号1 " & _
            "FROM M_仕入先 " & _
            "WHERE 仕入先CD = " & apJKigyoCd
    xRet = cDaoSel2Mem(dbSQL, xTbl())
    Select Case xRet
        Case SQL_SUCCESS
            apJKigyoNm = xTbl(0, 0)
            apHacchuKubun = xTbl(1, 0)
            agJDataPath = xTbl(2, 0)
            apHFax = xTbl(3, 0)
        Case SQL_DATA_NONE
            Call apSetErrForArray("伝票番号(" & apDenpyoNo & "),店舗CD(" & apTenpoCd & ")『受注企業CD』" & FieldErr4)
            Exit Function
        Case SQL_NG
            agSysErrFlg = False
            Call asErrorSet(dbErrDescription & "(" & agstrFileNm & ")")
            Call csPutLog("afChkHD", "企業(" & apHKigyoCd & ") 伝票番号(" & apDenpyoNo & ")  " & CStr(dbErrDescription) & "【SQL】" & dbSQL, "Err_gnp030")
            Exit Function
    End Select
    
    If IsNumeric(apHKigyoCd) And IsNumeric(apJKigyoCd) And IsNumeric(apTenpoCd) Then
        '営業所の取得
        If Not (afGetEigyo) Then
            Exit Function
        End If
    End If
    
     '科目CDチェック
    If IsNumeric(apKamokuCd) Then
        apKamokuCd = CCur(apKamokuCd)
        If apKamokuCd <> 0 Then
            dbSQL = " SELECT 科目CD,科目名称 FROM M_科目"
            dbSQL = dbSQL & " WHERE 企業CD = " & apKigyoCd & " AND 集計区分=0"
            dbSQL = dbSQL & " AND 科目CD=" & apKamokuCd
            dbSQL = dbSQL & " ORDER BY 科目CD"
            xRet = cDaoSel2Mem(dbSQL, xTbl())
            Select Case xRet
                Case SQL_SUCCESS
                Case SQL_DATA_NONE
                    Call apSetErrForArray("伝票番号(" & apDenpyoNo & "),店舗CD(" & apTenpoCd & ")『科目CD』" & FieldErr4)
                    Exit Function
                Case SQL_NG
                    agSysErrFlg = False
                    Call asErrorSet(dbErrDescription & "(" & agstrFileNm & ")")
                    Call csPutLog("afChkHD", "企業(" & apHKigyoCd & ") 伝票番号(" & apDenpyoNo & ")  " & CStr(dbErrDescription) & "【SQL】" & dbSQL, "Err_gnp030")
                    Exit Function
            End Select
        End If
    End If
    
    '発注NOチェック
    '数値チェック
     If apHattyuNo = "" Then
        apHattyuNo = Null
    Else
        If IsNumeric(apHattyuNo) = False Then
            Call apSetErrForArray("伝票番号(" & apDenpyoNo & "),店舗CD(" & apTenpoCd & ")『発注NO』" & FieldErr2)
            Exit Function
        Else
            apHattyuNo = CCur(apHattyuNo)
            If apHattyuNo <= 0 Then
                Call apSetErrForArray("伝票番号(" & apDenpyoNo & "),店舗CD(" & apTenpoCd & ")『発注NO』" & FieldErr3)
                Exit Function
            End If
        End If
     End If
   
    '戻り値設定
    afChkHD = True
    
    Exit Function

Error_Handler:
    
    'エラー
    dbErrNumber = Err.Number
    dbErrDescription = Err.Description
    On Error GoTo 0
    Call asErrorSet(dbErrDescription)
    agSysErrFlg = False
       
    Call csPutLog("afChkHD", "企業(" & apHKigyoCd & ") 伝票番号(" & apDenpyoNo & ")  " & CStr(dbErrDescription), "Err_gnp030")
'    Call asErrorLog_text(4, "afChkHD:" & apDenpyoNo & " ERR:(" & dbErrNumber & ") DESCRIPTION:" & dbErrDescription, "Err_Gnp030")
    
End Function

Private Function afChkMD(apintIdx As Integer) As Boolean
'********************************************************************************
'*  関数名　　: Private Function afChkMD(apintIdx As Long) As Boolean
'*  版数　　　: 003
'*  機能概要　: 伝票明細チェック
'*  引数　　　: apintIdx:配列添え字
'*  戻り値　　: True:成功        false:失敗
'*  備考　　　:
'*  更新履歴　: 2002/11/19 Ver 001 版数を001とする  by 不老
'*  更新履歴　: 2003/04/09 Ver 002 エラーメールに店舗CDを追加 by toho大森
'*  更新履歴　: 2003/04/16 Ver 003 店舗CDの取得不具合対応 by toho大森
'             : Rev 19.9.3 No.18_015 軽減税率対応(s-57) - ②受発注：入力機能 by 藤本
'********************************************************************************
Dim xRet  As String
Dim xTbl() As String
Dim xStr As String
Dim xMojiCnt As Integer
Dim xIdx As Long
Dim xHasuKeta As Integer
Dim xHasuSyori As Integer
Dim xGoukei As Currency
Dim xPtn As Integer

On Error GoTo Error_Handler

    '戻り値初期化
    afChkMD = False
    
    '行番号チェック
    xStr = Mid(agstrDataStrAry(apintIdx), 12, 2)
    If IsNumeric(xStr) = False Then
        Call apSetErrForArray("伝票番号(" & Mid(agstrDataStrAry(apintIdx), 4, 8) & "),店舗CD(" & apTenpoCd & "),行番号(" & Mid(agstrDataStrAry(apintIdx), 12, 2) & ")『行番号』" & FieldErr2)
        Exit Function
    Else
        apGyoNo = CInt(xStr)
        If apGyoNo < 1 Or apGyoNo > 6 Then
            Call apSetErrForArray("伝票番号(" & Mid(agstrDataStrAry(apintIdx), 4, 8) & "),店舗CD(" & apTenpoCd & "),行番号(" & Mid(agstrDataStrAry(apintIdx), 12, 2) & ")『行番号』" & FieldErr3)
            Exit Function
        End If
    End If
    If apDenpyoNoM(apGyoNo) <> "" Then
        Call apSetErrForArray("伝票番号(" & Mid(agstrDataStrAry(apintIdx), 4, 8) & "),店舗CD(" & apTenpoCd & "),行番号(" & Mid(agstrDataStrAry(apintIdx), 12, 2) & ")『行番号』" & FieldErr3)
        Exit Function
    End If
    If apGyoNo = 1 Then
        For xIdx = 1 To 6
            If apDenpyoNoM(xIdx) <> "" Then
                Call apSetErrForArray("伝票番号(" & Mid(agstrDataStrAry(apintIdx), 4, 8) & "),店舗CD(" & apTenpoCd & "),行番号(" & Mid(agstrDataStrAry(apintIdx), 12, 2) & ")『行番号』" & FieldErr6)
                Exit Function
            End If
        Next xIdx
    Else
        If apDenpyoNoM(apGyoNo - 1) = "" Then
            Call apSetErrForArray("伝票番号(" & Mid(agstrDataStrAry(apintIdx), 4, 8) & "),店舗CD(" & apTenpoCd & "),行番号(" & Mid(agstrDataStrAry(apintIdx), 12, 2) & ")『行番号』" & FieldErr6)
            Exit Function
        End If
    End If

    '項目値取得
    apDenpyoNoM(apGyoNo) = Mid(agstrDataStrAry(apintIdx), 4, 8)                   '伝票番号
    apKigyoSCd(apGyoNo) = Trim(Mid(agstrDataStrAry(apintIdx), 14, 13))            '企業商品CD
    apShiireSCd(apGyoNo) = Mid(agstrDataStrAry(apintIdx), 27, 13)                 '仕入先商品CD
    apTanisu(apGyoNo) = Mid(agstrDataStrAry(apintIdx), 40, 10)                    '発注単位数
    apLotsu(apGyoNo) = Mid(agstrDataStrAry(apintIdx), 50, 8)                      '発注ロット数
    apTani(apGyoNo) = Mid(agstrDataStrAry(apintIdx), 58, 8)
    xMojiCnt = ZenCnt(CStr(apTani(apGyoNo)))                                      '全角を考慮
    apTani(apGyoNo) = Mid(agstrDataStrAry(apintIdx), 58, 8 - xMojiCnt)            '発注単位
    apFugou(apGyoNo) = Mid(agstrDataStrAry(apintIdx), 66 - xMojiCnt, 1)           '数量符号
    apSuryo(apGyoNo) = Mid(agstrDataStrAry(apintIdx), 67 - xMojiCnt, 10)          '数量
    apGentanka(apGyoNo) = Mid(agstrDataStrAry(apintIdx), 77 - xMojiCnt, 9)        '原単価
    apGenkaFugou(apGyoNo) = Mid(agstrDataStrAry(apintIdx), 86 - xMojiCnt, 1)      '原価金額符号
    apGenkaKin(apGyoNo) = Mid(agstrDataStrAry(apintIdx), 87 - xMojiCnt, 10)       '原価金額
    
    '伝票番号チェック
    If IsNumeric(apDenpyoNoM(apGyoNo)) = False Then
        Call apSetErrForArray("伝票番号(" & apDenpyoNoM(apGyoNo) & "),店舗CD(" & apTenpoCd & "),行番号(" & apGyoNo & ")『伝票番号』" & FieldErr2)
        Exit Function
    Else
        apDenpyoNoM(apGyoNo) = CCur(apDenpyoNoM(apGyoNo))
        If apDenpyoNoM(apGyoNo) <> apDenpyoNo Then
            Call apSetErrForArray("伝票番号(" & apDenpyoNoM(apGyoNo) & "),店舗CD(" & apTenpoCd & "),行番号(" & apGyoNo & ")『伝票番号』" & FieldErr3)
            Exit Function
        End If
    End If
    
'    '伝票番号重複チェック
'    dbSQL = "SELECT 企業伝票番号 " & _
'            "FROM S_入出荷予定伝票MF " & _
'            "WHERE 企業CD = " & apHKigyoCd & " AND 企業伝票番号 = " & apDenpyoNoM(apGyoNo)
'    xRet = cDaoSel2Mem(dbSQL, xTbl())
'    Select Case xRet
'        Case SQL_SUCCESS
'            Call apSetErrForArray("伝票番号(" & apDenpyoNoM(apGyoNo) & "),店舗CD(" & apTenpoCd & "),行番号(" & apGyoNo & ")『伝票番号』" & FieldErr5)
'            Exit Function
'        Case SQL_NG
'            Call asErrorSet(dbErrDescription & "(" & agstrFileNm & ")")
'            Exit Function
'    End Select
    
    '企業商品CDチェック(仕入先CDにより新旧取得)
    dbSQL = "SELECT isNull(仕入先CD,0), isNull(業者食材CD,''), isNull(発注単位,0), isNull(単価単位,0), isNull(発注入数,0), isNull(規格,''), isNull(消費税区分,0), " & _
            "isnull(新仕入先CD,0), isnull(新業者食材CD,''), isnull(新発注単位,0), isnull(新単価単位,0), isnull(新発注入数,0), isnull(新規格,''), isnull(新消費税区分,0), " & _
            "企業食材名称, isnull(科目CD,0),isnull(配送ﾊﾟﾀｰﾝCD,0), isnull(新配送ﾊﾟﾀｰﾝCD,0) " & _
            "FROM VM_企業店舗食材 LEFT JOIN M_大分類 ON M_大分類.企業CD = VM_企業店舗食材.企業CD AND M_大分類.大分類CD = VM_企業店舗食材.大分類CD " & _
            "WHERE VM_企業店舗食材.企業CD = " & apHKigyoCd & " AND VM_企業店舗食材.店舗CD = " & apTenpoCd & " AND VM_企業店舗食材.企業食材CD = '" & apKigyoSCd(apGyoNo) & "'"
    
    xRet = cDaoSel2Mem(dbSQL, xTbl())
    Select Case xRet
        Case SQL_SUCCESS
            Select Case apJKigyoCd
                Case CLng(xTbl(0, 0))
                    apGyosyaSCd(apGyoNo) = xTbl(1, 0) & Space(13 - Len(xTbl(1, 0)))
                    apHTani(apGyoNo) = xTbl(2, 0)
                    apTTani(apGyoNo) = xTbl(3, 0)
                    apHIrisu(apGyoNo) = xTbl(4, 0)
                    apKikaku(apGyoNo) = xTbl(5, 0)
                    apZeiKubun(apGyoNo) = xTbl(6, 0)
                    xPtn = xTbl(16, 0)
                Case CLng(xTbl(7, 0))
                    apGyosyaSCd(apGyoNo) = xTbl(8, 0) & Space(13 - Len(xTbl(8, 0)))
                    apHTani(apGyoNo) = xTbl(9, 0)
                    apTTani(apGyoNo) = xTbl(10, 0)
                    apHIrisu(apGyoNo) = xTbl(11, 0)
                    apKikaku(apGyoNo) = xTbl(12, 0)
                    apZeiKubun(apGyoNo) = xTbl(13, 0)
                    xPtn = xTbl(17, 0)
                Case Else
                    Call apSetErrForArray("伝票番号(" & apDenpyoNoM(apGyoNo) & "),店舗CD(" & apTenpoCd & "),行番号(" & apGyoNo & ")『企業商品CD』" & FieldErr3)
                    Exit Function
            End Select
            apKigyoSNm(apGyoNo) = xTbl(14, 0)
            apKamoku(apGyoNo) = xTbl(15, 0)
            dbSQL = "SELECT 単位名称 " & _
                    "FROM M_単位 " & _
                    "WHERE 単位CD = " & apHTani(apGyoNo)
            xRet = cDaoSel2Mem(dbSQL, xTbl())
            Select Case xRet
                Case SQL_SUCCESS
                    apHTaniNM(apGyoNo) = xTbl(0, 0)
                Case SQL_DATA_NONE
                    apHTaniNM(apGyoNo) = ""
                Case SQL_NG
                    agSysErrFlg = False
                    Call apSetErrForArray("伝票番号(" & apDenpyoNoM(apGyoNo) & "),店舗CD(" & apTenpoCd & "),行番号(" & apGyoNo & ")『企業商品CD』" & FieldErr3)
                    Call csPutLog("afChkMD", "企業(" & apHKigyoCd & ") 伝票番号(" & apDenpyoNo & ")  " & CStr(dbErrDescription) & "【SQL】" & dbSQL, "Err_gnp030")
                    Exit Function
            End Select
            dbSQL = "SELECT 単位名称 " & _
                    "FROM M_単位 " & _
                    "WHERE 単位CD = " & apTTani(apGyoNo)
            xRet = cDaoSel2Mem(dbSQL, xTbl())
            Select Case xRet
                Case SQL_SUCCESS
                    apTTaniNM(apGyoNo) = xTbl(0, 0)
                Case SQL_DATA_NONE
                    apTTaniNM(apGyoNo) = ""
                Case SQL_NG
                    agSysErrFlg = False
                    Call apSetErrForArray("伝票番号(" & apDenpyoNoM(apGyoNo) & "),店舗CD(" & apTenpoCd & "),行番号(" & apGyoNo & ")『企業商品CD』" & FieldErr3)
                    Exit Function
            End Select
            
        Case SQL_DATA_NONE
            Call apSetErrForArray("伝票番号(" & apDenpyoNoM(apGyoNo) & "),企業CD(" & apHKigyoCd & "),店舗CD(" & apTenpoCd & "),行番号(" & apGyoNo & "),企業商品CD(" & apKigyoSCd(apGyoNo) & ")『企業商品CD』" & FieldErr4)
            Exit Function
        Case SQL_NG
            agSysErrFlg = False
            Call asErrorSet(dbErrDescription & "(" & agstrFileNm & ")")
            Call csPutLog("afChkMD", "企業(" & apHKigyoCd & ") 伝票番号(" & apDenpyoNo & ")  " & CStr(dbErrDescription) & "【SQL】" & dbSQL, "Err_gnp030")
            Exit Function
    End Select
    
'    '仕入先商品CDチェック
'    If apShiireSCd(apGyoNo) <> apGyosyaSCd(apGyoNo) Then
'        Call apSetErrForArray("伝票番号(" & apDenpyoNoM(apGyoNo) & "),行番号(" & apGyoNo & ")『仕入先商品CD』" & FieldErr3)
'        Exit Function
'    End If

    '仕入先商品CD(TEXT)を業者食材CD(VM_企業店舗食材)で置換
    apShiireSCd(apGyoNo) = apGyosyaSCd(apGyoNo)
    
    '発注単位数チェック
    If IsNumeric(apTanisu(apGyoNo)) = False Then
        Call apSetErrForArray("伝票番号(" & apDenpyoNoM(apGyoNo) & "),店舗CD(" & apTenpoCd & "),行番号(" & apGyoNo & ")『発注単位数』" & FieldErr2)
        Exit Function
    Else
        apTanisu(apGyoNo) = CCur(apTanisu(apGyoNo)) / 1000
        If apTanisu(apGyoNo) <= 0 Then
            Call apSetErrForArray("伝票番号(" & apDenpyoNoM(apGyoNo) & "),店舗CD(" & apTenpoCd & "),行番号(" & apGyoNo & ")『発注単位数』" & FieldErr3)
            Exit Function
        End If
    End If
    
    '発注ロット数チェック
    If IsNumeric(apLotsu(apGyoNo)) = False Then
        Call apSetErrForArray("伝票番号(" & apDenpyoNoM(apGyoNo) & "),店舗CD(" & apTenpoCd & "),行番号(" & apGyoNo & ")『発注ロット数』" & FieldErr2)
        Exit Function
    Else
        apLotsu(apGyoNo) = CCur(apLotsu(apGyoNo)) / 10
        If apLotsu(apGyoNo) < 0 Then
            Call apSetErrForArray("伝票番号(" & apDenpyoNoM(apGyoNo) & "),店舗CD(" & apTenpoCd & "),行番号(" & apGyoNo & ")『発注ロット数』" & FieldErr3)
            Exit Function
        End If
    End If
    
    '数量符号チェック
'    If apFugou(apGyoNo) <> " " And apFugou(apGyoNo) <> "-" Then
    If apFugou(apGyoNo) <> " " Then
        Call apSetErrForArray("伝票番号(" & apDenpyoNoM(apGyoNo) & "),店舗CD(" & apTenpoCd & "),行番号(" & apGyoNo & ")『数量符号』" & FieldErr3)
        Exit Function
    End If
    
    '数量チェック
    If IsNumeric(apSuryo(apGyoNo)) = False Then
        Call apSetErrForArray("伝票番号(" & apDenpyoNoM(apGyoNo) & "),店舗CD(" & apTenpoCd & "),行番号(" & apGyoNo & ")『数量』" & FieldErr2)
        Exit Function
    Else
        apSuryo(apGyoNo) = CCur(apSuryo(apGyoNo)) / 1000
        If apSuryo(apGyoNo) < 0 Then
            Call apSetErrForArray("伝票番号(" & apDenpyoNoM(apGyoNo) & "),店舗CD(" & apTenpoCd & "),行番号(" & apGyoNo & ")『数量』" & FieldErr3)
            Exit Function
        End If
    End If
    
    '原単価チェック
    If IsNumeric(apGentanka(apGyoNo)) = False Then
        Call apSetErrForArray("伝票番号(" & apDenpyoNoM(apGyoNo) & "),店舗CD(" & apTenpoCd & "),行番号(" & apGyoNo & ")『原単価』" & FieldErr2)
        Exit Function
    Else
        apGentanka(apGyoNo) = CCur(apGentanka(apGyoNo)) / 100
        If apGentanka(apGyoNo) < 0 Then
            Call apSetErrForArray("伝票番号(" & apDenpyoNoM(apGyoNo) & "),店舗CD(" & apTenpoCd & "),行番号(" & apGyoNo & ")『原単価』" & FieldErr3)
            Exit Function
        End If
    End If
    
    '原価金額符号チェック
'    If apGenkaFugou(apGyoNo) <> " " And apGenkaFugou(apGyoNo) <> "-" Then
    If apGenkaFugou(apGyoNo) <> " " Then
        Call apSetErrForArray("伝票番号(" & apDenpyoNoM(apGyoNo) & "),店舗CD(" & apTenpoCd & "),行番号(" & apGyoNo & ")『原価金額符号』" & FieldErr3)
        Exit Function
    End If
    
    '原価金額チェック
    If IsNumeric(apGenkaKin(apGyoNo)) = False Then
        Call apSetErrForArray("伝票番号(" & apDenpyoNoM(apGyoNo) & "),店舗CD(" & apTenpoCd & "),行番号(" & apGyoNo & ")『原価金額』" & FieldErr2)
        Exit Function
    Else
        apGenkaKin(apGyoNo) = CCur(apGenkaKin(apGyoNo))
        If apGenkaKin(apGyoNo) < 0 Then
            Call apSetErrForArray("伝票番号(" & apDenpyoNoM(apGyoNo) & "),店舗CD(" & apTenpoCd & "),行番号(" & apGyoNo & ")『原価金額』" & FieldErr3)
            Exit Function
        End If
    End If
    
    '原単価×数量＝原価金額チェック
    dbSQL = "SELECT 合計端数桁数, 合計端数処理区分, 消費税端数桁数, 消費税端数処理区分 " & _
            " FROM M_企業仕入先 " & _
            " WHERE 企業CD = " & apHKigyoCd & " AND 仕入先CD = " & apJKigyoCd
    xRet = cDaoSel2Mem(dbSQL, xTbl())
    Select Case xRet
        Case SQL_SUCCESS
            xHasuKeta = CInt(xTbl(0, 0))                    '合計端数桁数
            xHasuSyori = CInt(xTbl(1, 0))                   '合計端数処理区分
        Case Else
            Call apSetErrForArray("伝票番号(" & apDenpyoNoM(apGyoNo) & "),店舗CD(" & apTenpoCd & "),行番号(" & apGyoNo & ")『端数処理区分』" & FieldErr4)
            Exit Function
    End Select
    If apFugou(apGyoNo) = "-" Then
        xGoukei = apGentanka(apGyoNo) * -1 * apSuryo(apGyoNo)
    Else
        xGoukei = apGentanka(apGyoNo) * apSuryo(apGyoNo)
    End If
    xGoukei = asKetaSyori(xGoukei, xHasuKeta, xHasuSyori)
    If apGenkaFugou(apGyoNo) = "-" Then
        If -1 * apGenkaKin(apGyoNo) <> xGoukei Then
            Call apSetErrForArray("伝票番号(" & apDenpyoNoM(apGyoNo) & "),店舗CD(" & apTenpoCd & "),行番号(" & apGyoNo & ")『原単価×数量＝原価金額』" & FieldErr3)
            Exit Function
        End If
    Else
        If apGenkaKin(apGyoNo) <> xGoukei Then
            Call apSetErrForArray("伝票番号(" & apDenpyoNoM(apGyoNo) & "),店舗CD(" & apTenpoCd & "),行番号(" & apGyoNo & ")『原単価×数量＝原価金額』" & FieldErr3)
            Exit Function
        End If
    End If
            
     '納品日設定(発注データの納品日が無効の場合)
    If (apNouhinDay = "        " Or apNouhinDay = "00000000" Or apNouhinDay = "99999999") And CInt(apGyoNo) = 1 Then
        xRet = afGetNearDayHaiso(apHacchuDay, xPtn)
        If xRet = "" Then
            Call apSetErrForArray("伝票番号(" & apDenpyoNo & ")" & FieldErr7)
            Exit Function
        Else
            apNouhinDay = Format(xRet, "yyyymmdd")
        End If
    End If
           
    '戻り値設定
    afChkMD = True
    
    Exit Function

Error_Handler:
    
    'エラー
    dbErrNumber = Err.Number
    dbErrDescription = Err.Description
    On Error GoTo 0
    Call asErrorSet(dbErrDescription)
    agSysErrFlg = False
       
    Call csPutLog("afChkMD", "企業(" & apHKigyoCd & ") 伝票番号(" & apDenpyoNo & ") 行番号(" & apGyoNo & ") " & CStr(dbErrDescription), "Err_gnp030")
'   Call asErrorLog_text(5, "afChkMD:" & apDenpyoNo & " ERR:(" & dbErrNumber & ") DESCRIPTION:" & dbErrDescription, "Err_Gnp030")
    
End Function
Private Function afCheckSokuji() As Boolean
'**************************************************************************************************
'*  関数名　　: afCheckSokuji
'*  版数　　　: Rev 23.5.16
'*  機能概要　: 即時送信確認
'*  引数　　　: 無し
'*  戻り値　　: True:成功 false:失敗
'*  備考　　　:
'   更新履歴  : Rev 23.5.16 V2A9-488トーホー様買掛システム（1次フェーズ） by 徳永
'**************************************************************************************************
Dim xSql As String
Dim xSqlResult As String      'SQL結果
Dim xTemp() As String

On Error GoTo Err_Handler

    afCheckSokuji = False

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afCheckSokuji", "即時送信確認処理", "gnp030", CInt(agLogFlg))

    xSql = ""
    xSql = xSql & "SELECT * "
    xSql = xSql & "FROM WS_入出荷予定伝票HF "
    xSql = xSql & "WHERE EXISTS "
    xSql = xSql & "(SELECT * FROM M_送信ﾒｰﾙ管理"
    xSql = xSql & " WHERE (M_送信メール管理.企業CD = 0 OR WS_入出荷予定伝票HF.企業CD = M_送信メール管理.企業CD)"
    xSql = xSql & " AND (M_送信ﾒｰﾙ管理.店舗CD = 0 OR WS_入出荷予定伝票HF.店舗CD = M_送信ﾒｰﾙ管理.店舗CD)"
    xSql = xSql & " AND M_送信ﾒｰﾙ管理.仕入先CD = WS_入出荷予定伝票HF.仕入先CD"
    xSql = xSql & " AND (M_送信ﾒｰﾙ管理.営業所CD = 9999 OR WS_入出荷予定伝票HF.仕入先営業所CD = M_送信ﾒｰﾙ管理.営業所CD)"
    xSql = xSql & " AND M_送信ﾒｰﾙ管理.送信時刻 = '99:99'"
    xSql = xSql & ")"
    xSqlResult = cDaoSel2Mem(xSql, xTemp())
    adoConn.Execute xSql
    
    'データが存在する場合
    If xSqlResult = SQL_SUCCESS Then
        apSokujiFlg = True
    End If
    
    afCheckSokuji = True
    
    Exit Function
    
Err_Handler:

    dbErrNumber = Err.Number
    dbErrDescription = Err.Description
    On Error GoTo 0
    Call asErrorSet(dbErrDescription)
       
    Call csPutLog("afCheckSokuji", CStr(dbErrDescription), "Err_gnp030")

End Function

Private Function afDelWk() As Boolean
'**************************************************************************************************
'*  関数名　　: afDelWk
'*  版数　　　: 001
'*  機能概要　: WK削除
'*  引数　　　: 無し
'*  戻り値　　:
'*  備考　　　:
'*  更新履歴　: 2003/06/26 Ver 001 版数を001とする  by 山村
'**************************************************************************************************
Dim xSql As String

On Error GoTo ErrorHandler

    afDelWk = False
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afDelWk", "WK削除", "gnp030", CInt(agLogFlg))

    adoConn.BeginTrans
    
    xSql = "DELETE FROM WS_入出荷予定伝票HF"
    adoConn.Execute xSql
    
    xSql = "DELETE FROM WS_入出荷予定伝票MF"
    adoConn.Execute xSql
    
    adoConn.CommitTrans
    
    afDelWk = True
    
    Exit Function
   
ErrorHandler:

    adoConn.RollbackTrans
    
    dbErrNumber = Err.Number
    dbErrDescription = Err.Description
    On Error GoTo 0
    Call asErrorSet(dbErrDescription)
    
    Call csPutLog("afDelWk", CStr(dbErrDescription), "Err_gnp030")
'    Call asErrorLog_text(6, "afDelWk:" & apDenpyoNo & " ERR:(" & dbErrNumber & ") DESCRIPTION:" & dbErrDescription, "Err_Gnp030")
    
End Function


Private Function afGetEigyo() As Boolean
'************************************************************************
'*  関数名　　: Private Function afGetEigyo() As Boolean
'*  版数　　　: 001
'*  機能概要　: 営業所情報取得
'*  引数　　　: なし
'*  戻り値　　: True:成功        false:失敗
'*  備考　　　:
'*  更新履歴　: 2002/11/19 Ver 001 版数を001とする  by 不老
'************************************************************************
Dim xRet  As Integer
Dim xTbl() As String

On Error GoTo Error_Handler

    '初期化
    afGetEigyo = False
    
    '受注企業営業所CD・発注区分・受注ﾃﾞｰﾀｻｰﾊﾞｰﾊﾟｽ設定
    '営業所CD = 0  : M_仕入先.発注区分/受注ﾃﾞｰﾀｻｰﾊﾞｰﾊﾟｽ/発注FAX番号1
    '営業所CD <> 0 : M_仕入先営業所.発注区分/受注ﾃﾞｰﾀｻｰﾊﾞｰﾊﾟｽ/発注FAX番号1
    dbSQL = "SELECT 営業所CD " & _
            "FROM M_仕入先営業所設定 " & _
            "WHERE 企業CD = " & apHKigyoCd & " AND 仕入先CD = " & apJKigyoCd & " AND 店舗CD = " & apTenpoCd
    xRet = cDaoSel2Mem(dbSQL, xTbl())
    Select Case xRet
        Case SQL_SUCCESS
            apJEigyoCd = xTbl(0, 0)
        Case SQL_DATA_NONE
            apJEigyoCd = 0
        Case SQL_NG
            Call asErrorSet(dbErrDescription & "(" & agstrFileNm & ")")
            Call csPutLog("afGetEigyo", "企業(" & apHKigyoCd & ") 伝票番号(" & apDenpyoNo & ")  " & CStr(dbErrDescription), "Err_gnp030")
            Exit Function
    End Select
    If apJEigyoCd <> 0 Then
        dbSQL = "SELECT 発注区分, 受注ﾃﾞｰﾀｻｰﾊﾞｰﾊﾟｽ, 発注FAX番号1, 営業所名称 " & _
                "FROM M_仕入先営業所 " & _
                "WHERE  仕入先CD = " & apJKigyoCd & " AND 営業所CD = " & apJEigyoCd
        xRet = cDaoSel2Mem(dbSQL, xTbl())
        Select Case xRet
            Case SQL_SUCCESS
                apHacchuKubun = xTbl(0, 0)
                agJDataPath = xTbl(1, 0)
                apHFax = xTbl(2, 0)
                apJEigyoNm = xTbl(3, 0)
            Case SQL_DATA_NONE
                Call apSetErrForArray("伝票番号(" & apDenpyoNo & ")『発注企業営業所CD』" & FieldErr4)
                Exit Function
            Case SQL_NG
                Call asErrorSet(dbErrDescription & "(" & agstrFileNm & ")")
                Call csPutLog("afGetEigyo", "企業(" & apHKigyoCd & ") 伝票番号(" & apDenpyoNo & ")  " & CStr(dbErrDescription), "Err_gnp030")
                Exit Function
        End Select
    End If
    Call cSetYenMark(agJDataPath)
    
    apJidouKenpin = 0
        
'    '納品日設定(発注データの納品日が無効の場合)
'    If apNouhinDay = "        " Or apNouhinDay = "00000000" Or apNouhinDay = "99999999" Then
'        xRet = afSetNouhonDay()
'        If xRet = False Then
'            Call apSetErrForArray("伝票番号(" & apDenpyoNo & ")" & FieldErr7)
'            Exit Function
'        End If
'    End If
        
    '戻り値設定
    afGetEigyo = True
    
    Exit Function

Error_Handler:
    
    'エラー
    dbErrNumber = Err.Number
    dbErrDescription = Err.Description
    On Error GoTo 0
    Call asErrorSet(dbErrDescription)
    
    Call csPutLog("afGetEigyo", "企業(" & apHKigyoCd & ") 伝票番号(" & apDenpyoNo & ")  " & CStr(dbErrDescription), "Err_gnp030")
'    Call asErrorLog_text(7, "afGetEigyo:" & apDenpyoNo & " ERR:(" & dbErrNumber & ") DESCRIPTION:" & dbErrDescription, "Err_Gnp030")
    
End Function

'Private Function afSetNouhonDay() As Boolean
''************************************************************************
''*  関数名　　: Private Function afSetNouhonDay() As Boolean
''*  版数　　　: 001
''*  機能概要　: 納品日設定
''*  引数　　　: なし
''*  戻り値　　: True:成功        false:失敗
''*  備考　　　:
''*  更新履歴　: 2002/12/18 Ver 001 版数を001とする  by 不老
''************************************************************************
'Dim xRet As Boolean
'Dim xIdx As Long
'
'On Error GoTo Err_Handler
'
'    '初期化
'    afSetNouhonDay = False
'
'    '納品日テーブル検索
'    xRet = False
'    For xIdx = 0 To aglngTblNouhinDayCnt - 1
'        If agTblNouhinDay(xIdx).ShiireCd = apJKigyoCd And agTblNouhinDay(xIdx).EigyoCd = apJEigyoCd And agTblNouhinDay(xIdx).TenpoCd = apTenpoCd Then
'            apNouhinDay = agTblNouhinDay(xIdx).NouhinDay
'            xRet = True
'            Exit For
'        End If
'    Next xIdx
'
'    '納品日テーブル該当なしの場合、納品日取得・テーブル追加
'    If xRet = False Then
'        xRet = afGetNouhinDay
'        If xRet = False Then
'            Exit Function
'        End If
'        ReDim Preserve agTblNouhinDay(aglngTblNouhinDayCnt)
'        agTblNouhinDay(aglngTblNouhinDayCnt).ShiireCd = apJKigyoCd
'        agTblNouhinDay(aglngTblNouhinDayCnt).EigyoCd = apJEigyoCd
'        agTblNouhinDay(aglngTblNouhinDayCnt).TenpoCd = apTenpoCd
'        agTblNouhinDay(aglngTblNouhinDayCnt).NouhinDay = apNouhinDay
'        aglngTblNouhinDayCnt = aglngTblNouhinDayCnt + 1
'    End If
'
'    '戻り値設定
'    afSetNouhonDay = True
'
'    Exit Function
'
'Err_Handler:
'
'    dbErrNumber = Err.Number
'    dbErrDescription = Err.Description
'    On Error GoTo 0
'    Call asErrorSet(dbErrDescription)
'
'    Call csPutLog("afSetNouhonDay", "企業(" & apHKigyoCd & ") 伝票番号(" & apDenpyoNo & ")  " & CStr(dbErrDescription), "Err_gnp030")
''    Call asErrorLog_text(8, "afSetNouhonDay:" & apDenpyoNo & " ERR:(" & dbErrNumber & ") DESCRIPTION:" & dbErrDescription, "Err_Gnp030")
'
'End Function

Function afGetNearDayHaiso(ByVal pSDate As String, ByVal pPtn As Integer) As String
'************************************************************************
'*  関数名　　: afGetNearDayHaiso()
'*  版数　　　: 001
'*  機能概要　: 直近納品日の取得
'*  引数　　　: pSDate    : 発注日(納品ﾁｪｯｸ開始日)
'*　　　　　　: pPtn      : 配送ﾊﾟﾀｰﾝ
'*  戻り値　　: 納品日
'*  備考　　　:
'*  更新履歴　: 2005/08/03 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xSql As String              'SQL
Dim xHaisoPtn() As String       '配送ﾊﾟﾀｰﾝ情報
Dim xRowPtn As Integer          '配送ﾊﾟﾀｰﾝ用ｲﾝﾃﾞｯｸｽ
Dim xDayLoop As Integer         '加算日
Dim xWkNohinDay                 '納品日

Dim xTempDay As String

    xTempDay = Left(pSDate, 4) & "/" & Mid(pSDate, 5, 2) & "/" & Right(pSDate, 2)
    '４週間先までﾁｪｯｸ
    For xDayLoop = 0 To 28
        '納品日取得
        xWkNohinDay = Format(DateAdd("d", xDayLoop, xTempDay), "yyyy/mm/dd")
        '配送可能かﾁｪｯｸ(引数：納品日,配送ﾊﾟﾀｰﾝ,当日納品区分)
        Select Case afGetShiireHattyuDay(xTempDay, xWkNohinDay, pPtn, 1)
        Case SQL_SUCCESS
            '納品日決定
            afGetNearDayHaiso = xWkNohinDay
            Exit Function
        Case SQL_DATA_NONE
            Select Case afGetShiireHattyuDay(xTempDay, xWkNohinDay, pPtn, 0)
            Case SQL_SUCCESS
                '納品日決定
                afGetNearDayHaiso = xWkNohinDay
                Exit Function
            Case SQL_DATA_NONE
            Case SQL_NG
                afGetNearDayHaiso = "ERR"
                Exit Function
            End Select
        Case SQL_NG
            afGetNearDayHaiso = "ERR"
            Exit Function
        End Select
    Next
        
End Function

Private Function afGetShiireHattyuDay(ByVal pHattyuDay As String, ByVal pNohinDay As String, ByVal pPtn As Integer, ByVal pKbn As Integer) As Integer
'************************************************************************
'*  関数名　　: cfGetShiireHattyuDay
'*  版数　　　: 001
'*  機能概要　: 納品日から最終発注日(+締時間)の取得
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2005/08/03 Rev 001 初版  by 山村
'************************************************************************
'一時変数（Temp)
Dim xTmpHacchuDay As String
Dim xWeekDay As Integer
Dim xTmpHaiso() As String
Dim xResult As Integer
Dim xGetWeekDay As Integer
Dim xTmpNohinDay As String
Dim xSpan As Integer

    
    afGetShiireHattyuDay = SQL_NG

    xWeekDay = Weekday(pNohinDay) '納品曜日取得
    
    '特殊設定の取得
    xTmpHacchuDay = afGetShiireSpecial(pNohinDay, pPtn, pKbn)
    Select Case xTmpHacchuDay
    Case ""
        '特殊ｶﾚﾝﾀﾞ無し
        xResult = afGetShiireHaisoInfo(xTmpHaiso(), pKbn, pPtn)
        Select Case xResult
        Case SQL_DATA_NONE
            afGetShiireHattyuDay = xResult
            Exit Function
        Case SQL_NG
            Call asErrorSet(dbErrDescription)
            Call csPutLog("afGetShiireHattyuDay", "企業(" & apHKigyoCd & ") 伝票番号(" & apDenpyoNo & ")  " & CStr(dbErrDescription), "Err_gnp030")
            afGetShiireHattyuDay = xResult
            Exit Function
        End Select
        
        If xTmpHaiso(xWeekDay + 3, 0) = "" Then
            xGetWeekDay = xWeekDay - 1
            If xGetWeekDay < 1 Then
                xGetWeekDay = 7
            End If
        Else
            xGetWeekDay = xTmpHaiso(xWeekDay + 3, 0)
        End If
    
        If pKbn = 1 Then
        '当日納品
            If xGetWeekDay <> xWeekDay Then
            'ﾏｽﾀが変更されている
                afGetShiireHattyuDay = SQL_DATA_NONE
                Exit Function
            Else
                xTmpHacchuDay = pNohinDay
                xTmpNohinDay = pNohinDay
            End If
        Else
        '通常納品
            If xGetWeekDay = 0 Then
            'ﾏｽﾀが変更されている
                afGetShiireHattyuDay = SQL_DATA_NONE
                Exit Function
            Else
                Do Until xGetWeekDay <= xWeekDay
                    xWeekDay = xWeekDay + 7
                Loop
                xSpan = xWeekDay - xGetWeekDay
                xTmpHacchuDay = Format(DateAdd("d", -xSpan, pNohinDay), "yyyy/mm/dd")
            End If
        End If
    Case "ERR"
        'ｴﾗｰ
        Exit Function
    Case "0000/00/00"
        'ﾏｽﾀが変更されている
        afGetShiireHattyuDay = SQL_DATA_NONE
        Exit Function
    Case Else
        '特殊ｶﾚﾝﾀﾞ設定有り
    End Select
                                   
    If xTmpHacchuDay >= pHattyuDay Then
        afGetShiireHattyuDay = SQL_SUCCESS
    Else
        afGetShiireHattyuDay = SQL_DATA_NONE
    End If
            
End Function

Private Function afGetShiireHaisoInfo(ByRef rHaisoInfo() As String, ByVal pKbn As Integer, ByVal pPtn As Integer)
'************************************************************************
'*  関数名　　: cfGetShiireHaisoInfo()
'*  版数　　　: 001
'*  機能概要　: 仕入先の配送ﾊﾟﾀｰﾝ取得
'*  引数　　　: pKbn:当日納品区分, pPtn:配送ﾊﾟﾀｰﾝCD
'*  戻り値　　: rHaisoInfo:配送ﾊﾟﾀｰﾝ, 成功時:SQL_SUCCESS, 失敗時:SQL_NG, ﾃﾞｰﾀ無:SQL_DATA_NONE
'*  備考　　　:
'*  更新履歴　: 2005/08/03 Rev 001 初版  by 山村
'************************************************************************
Dim xSql As String            'SQL
Dim xResult As Integer        '検索結果

    '仕入先の配送ﾊﾟﾀｰﾝ取得
    xSql = "SELECT M_企業仕入先.仕入先CD,M_企業仕入先.仕入先略称"
    xSql = xSql & ",IsNull(TBL_配送.配送ﾊﾟﾀｰﾝCD,0) 配送ﾊﾟﾀｰﾝCD"
    xSql = xSql & ",IsNull(IsNull(IsNull(TBL_店舗配送.当日納品区分,TBL_営業所配送.当日納品区分),TBL_企業配送.当日納品区分),0) 当日納品区分"
    xSql = xSql & ",IsNull(IsNull(TBL_店舗配送.納品日1,TBL_営業所配送.納品日1),TBL_企業配送.納品日1) 納品日1"
    xSql = xSql & ",IsNull(IsNull(TBL_店舗配送.納品日2,TBL_営業所配送.納品日2),TBL_企業配送.納品日2) 納品日2"
    xSql = xSql & ",IsNull(IsNull(TBL_店舗配送.納品日3,TBL_営業所配送.納品日3),TBL_企業配送.納品日3) 納品日3"
    xSql = xSql & ",IsNull(IsNull(TBL_店舗配送.納品日4,TBL_営業所配送.納品日4),TBL_企業配送.納品日4) 納品日4"
    xSql = xSql & ",IsNull(IsNull(TBL_店舗配送.納品日5,TBL_営業所配送.納品日5),TBL_企業配送.納品日5) 納品日5"
    xSql = xSql & ",IsNull(IsNull(TBL_店舗配送.納品日6,TBL_営業所配送.納品日6),TBL_企業配送.納品日6) 納品日6"
    xSql = xSql & ",IsNull(IsNull(TBL_店舗配送.納品日7,TBL_営業所配送.納品日7),TBL_企業配送.納品日7) 納品日7"
    xSql = xSql & ",IsNull(M_仕入先営業所設定.営業所CD,0) 営業所CD"
    xSql = xSql & ",M_店舗仕入先選択.優先順位"
    xSql = xSql & ",M_仕入先配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝ名称"
    xSql = xSql & " FROM (SELECT * FROM M_店舗仕入先選択 WHERE 企業CD=" & apKigyoCd & " AND 店舗CD=" & apTenpoCd & " AND 仕入先CD=" & apJKigyoCd & ") M_店舗仕入先選択"
    xSql = xSql & " INNER JOIN (SELECT * FROM M_企業仕入先 WHERE 企業CD=" & apKigyoCd & " AND 仕入先CD=" & apJKigyoCd & ") M_企業仕入先"
    xSql = xSql & "         ON M_店舗仕入先選択.企業CD=M_企業仕入先.企業CD"
    xSql = xSql & "        AND M_店舗仕入先選択.仕入先CD=M_企業仕入先.仕入先CD"
    xSql = xSql & " LEFT JOIN (SELECT * FROM M_仕入先営業所設定 WHERE 企業CD=" & apKigyoCd & " AND 店舗CD=" & apTenpoCd & ") M_仕入先営業所設定"
    xSql = xSql & "        ON M_店舗仕入先選択.企業CD=M_仕入先営業所設定.企業CD"
    xSql = xSql & "       AND M_店舗仕入先選択.仕入先CD=M_仕入先営業所設定.仕入先CD"
    xSql = xSql & "       AND M_店舗仕入先選択.店舗CD=M_仕入先営業所設定.店舗CD"
    xSql = xSql & " LEFT JOIN (SELECT M_企業仕入先.企業CD,M_企業仕入先.仕入先CD,0 配送ﾊﾟﾀｰﾝCD FROM M_企業仕入先 LEFT JOIN M_配送基本"
    xSql = xSql & "                   ON M_企業仕入先.企業CD=M_配送基本.企業CD AND M_企業仕入先.仕入先CD=M_配送基本.仕入先CD WHERE M_企業仕入先.企業CD=" & apKigyoCd
    xSql = xSql & "            UNION SELECT 企業CD,仕入先CD,配送ﾊﾟﾀｰﾝCD FROM M_配送基本 WHERE 企業CD=" & apKigyoCd
    xSql = xSql & "            UNION SELECT M_配送基本地区.企業CD,M_配送基本地区.仕入先CD,配送ﾊﾟﾀｰﾝCD FROM M_配送基本地区"
    xSql = xSql & "                  INNER JOIN (SELECT * FROM M_仕入先営業所設定 WHERE 企業CD=" & apKigyoCd & " AND 店舗CD=" & apTenpoCd & ") M_仕入先営業所設定"
    xSql = xSql & "                          ON M_配送基本地区.企業CD=M_仕入先営業所設定.企業CD"
    xSql = xSql & "                         AND M_配送基本地区.仕入先CD=M_仕入先営業所設定.仕入先CD"
    xSql = xSql & "                         AND M_配送基本地区.地区CD=M_仕入先営業所設定.営業所CD"
    xSql = xSql & "                  WHERE M_配送基本地区.企業CD=" & apKigyoCd
    xSql = xSql & "            UNION SELECT 企業CD,仕入先CD,配送ﾊﾟﾀｰﾝCD FROM M_配送基本店舗 WHERE 企業CD=" & apKigyoCd & " AND 店舗CD=" & apTenpoCd
    xSql = xSql & ") TBL_配送"
    xSql = xSql & "        ON M_店舗仕入先選択.企業CD=TBL_配送.企業CD"
    xSql = xSql & "       AND M_店舗仕入先選択.仕入先CD=TBL_配送.仕入先CD"
    xSql = xSql & " LEFT JOIN "
    xSql = xSql & " (SELECT * FROM M_配送基本 WHERE 企業CD=" & apKigyoCd & ") TBL_企業配送"
    xSql = xSql & "        ON TBL_配送.企業CD=TBL_企業配送.企業CD"
    xSql = xSql & "       AND TBL_配送.仕入先CD=TBL_企業配送.仕入先CD"
    xSql = xSql & "       AND TBL_配送.配送ﾊﾟﾀｰﾝCD=TBL_企業配送.配送ﾊﾟﾀｰﾝCD"
    xSql = xSql & " LEFT JOIN "
    xSql = xSql & " (SELECT * FROM M_配送基本地区 WHERE 企業CD=" & apKigyoCd & ") TBL_営業所配送"
    xSql = xSql & "        ON TBL_配送.企業CD=TBL_営業所配送.企業CD"
    xSql = xSql & "       AND TBL_配送.仕入先CD=TBL_営業所配送.仕入先CD"
    xSql = xSql & "       AND M_仕入先営業所設定.営業所CD=TBL_営業所配送.地区CD"
    xSql = xSql & "       AND TBL_配送.配送ﾊﾟﾀｰﾝCD=TBL_営業所配送.配送ﾊﾟﾀｰﾝCD"
    xSql = xSql & " LEFT JOIN "
    xSql = xSql & " (SELECT * FROM M_配送基本店舗 WHERE 企業CD=" & apKigyoCd & " AND 店舗CD=" & apTenpoCd & ") TBL_店舗配送"
    xSql = xSql & "        ON TBL_配送.企業CD=TBL_店舗配送.企業CD"
    xSql = xSql & "       AND TBL_配送.仕入先CD=TBL_店舗配送.仕入先CD"
    xSql = xSql & "       AND TBL_配送.配送ﾊﾟﾀｰﾝCD=TBL_店舗配送.配送ﾊﾟﾀｰﾝCD"
    xSql = xSql & " LEFT JOIN "
    xSql = xSql & " (SELECT * FROM M_仕入先配送ﾊﾟﾀｰﾝ WHERE 企業CD=" & apKigyoCd & ") M_仕入先配送ﾊﾟﾀｰﾝ"
    xSql = xSql & "        ON TBL_配送.企業CD=M_仕入先配送ﾊﾟﾀｰﾝ.企業CD"
    xSql = xSql & "       AND TBL_配送.仕入先CD=M_仕入先配送ﾊﾟﾀｰﾝ.仕入先CD"
    xSql = xSql & "       AND TBL_配送.配送ﾊﾟﾀｰﾝCD=M_仕入先配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD"
    xSql = xSql & " WHERE M_店舗仕入先選択.企業CD = " & apKigyoCd
    xSql = xSql & " AND IsNull(M_仕入先営業所設定.営業所CD,0)=" & apJEigyoCd
    xSql = xSql & " AND IsNull(IsNull(IsNull(TBL_店舗配送.当日納品区分,TBL_営業所配送.当日納品区分),TBL_企業配送.当日納品区分),0)=" & pKbn
    xSql = xSql & " AND IsNull(TBL_配送.配送ﾊﾟﾀｰﾝCD,0)=" & pPtn
    xSql = xSql & " GROUP BY M_企業仕入先.仕入先CD,M_企業仕入先.仕入先略称"
    xSql = xSql & "         ,IsNull(TBL_配送.配送ﾊﾟﾀｰﾝCD,0),M_仕入先配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝ名称"
    xSql = xSql & "         ,IsNull(IsNull(IsNull(TBL_店舗配送.当日納品区分,TBL_営業所配送.当日納品区分),TBL_企業配送.当日納品区分),0)"
    xSql = xSql & "         ,IsNull(IsNull(TBL_店舗配送.納品日1,TBL_営業所配送.納品日1),TBL_企業配送.納品日1)"
    xSql = xSql & "         ,IsNull(IsNull(TBL_店舗配送.納品日2,TBL_営業所配送.納品日2),TBL_企業配送.納品日2)"
    xSql = xSql & "         ,IsNull(IsNull(TBL_店舗配送.納品日3,TBL_営業所配送.納品日3),TBL_企業配送.納品日3)"
    xSql = xSql & "         ,IsNull(IsNull(TBL_店舗配送.納品日4,TBL_営業所配送.納品日4),TBL_企業配送.納品日4)"
    xSql = xSql & "         ,IsNull(IsNull(TBL_店舗配送.納品日5,TBL_営業所配送.納品日5),TBL_企業配送.納品日5)"
    xSql = xSql & "         ,IsNull(IsNull(TBL_店舗配送.納品日6,TBL_営業所配送.納品日6),TBL_企業配送.納品日6)"
    xSql = xSql & "         ,IsNull(IsNull(TBL_店舗配送.納品日7,TBL_営業所配送.納品日7),TBL_企業配送.納品日7)"
    xSql = xSql & "         ,IsNull(M_仕入先営業所設定.営業所CD,0),M_店舗仕入先選択.仕入先CD,M_店舗仕入先選択.優先順位"
    xSql = xSql & " ORDER BY M_店舗仕入先選択.優先順位,M_店舗仕入先選択.仕入先CD"
    xSql = xSql & "         ,IsNull(TBL_配送.配送ﾊﾟﾀｰﾝCD,0),IsNull(IsNull(IsNull(TBL_店舗配送.当日納品区分,TBL_営業所配送.当日納品区分),TBL_企業配送.当日納品区分),0) DESC"

    xResult = cDaoSel2Mem(xSql, rHaisoInfo())
    afGetShiireHaisoInfo = xResult

End Function

Private Function afGetShiireSpecial(ByVal pNohinDay As String, ByVal pPtn As Integer, ByVal pKbn As Integer) As String
'************************************************************************
'*  関数名　　: cfGetShiireSpecial()
'*  版数　　　: 001
'*  機能概要　: 仕入先の特殊配送ﾊﾟﾀｰﾝ取得
'*  引数　　　: pNohinDay:納品日, pPtn:配送ﾊﾟﾀｰﾝCD, pKbn:当日納品区分
'*  戻り値　　: ｴﾗｰ発生時:False, 成功時:発注日(休日設定時は"0000/00/00"を返す)
'*  備考　　　:
'*  更新履歴　: 2005/08/03 Rev 001 初版  by 山村
'************************************************************************
Dim xSql As String           'SQL
Dim xSpecial() As String
Dim xHacchuDay As String     '発注日

    '休日ﾃﾞｰﾀを取得
    xSql = "SELECT 休日区分,日付,発注日,配送ﾊﾟﾀｰﾝCD,営業所CD,店舗CD,企業CD FROM M_仕入先ｶﾚﾝﾀﾞ"
    xSql = xSql & " WHERE 仕入先CD = " & apJKigyoCd
    xSql = xSql & "   AND 日付 = '" & pNohinDay & "'"
    xSql = xSql & "   AND (配送ﾊﾟﾀｰﾝCD = " & pPtn & " OR 配送ﾊﾟﾀｰﾝCD=99999)"
    xSql = xSql & "   AND (営業所CD = " & apJEigyoCd & " OR 営業所CD = 0)"
    xSql = xSql & "   AND (店舗CD = " & apTenpoCd & " OR 店舗CD = 0)"
    xSql = xSql & "   AND (企業CD = " & apKigyoCd & " OR 企業CD = 0)"
    If pKbn = 1 Then
        xSql = xSql & " AND 休日区分=0"
    End If
    xSql = xSql & " ORDER BY 店舗CD DESC,営業所CD DESC,企業CD DESC,配送ﾊﾟﾀｰﾝCD,休日区分 DESC"
    Select Case cDaoSel2Mem(xSql, xSpecial())
    Case SQL_SUCCESS
        If CStr(xSpecial(0, 0)) = "0" Then
            xHacchuDay = "0000/00/00"
        Else
            If pKbn = 0 Then
                xHacchuDay = xSpecial(2, 0)
            End If
        End If
        If pKbn = 1 And UBound(xSpecial, 2) > 1 Then
            If CLng(xSpecial(3, 0)) = CLng(xSpecial(3, 1)) _
               And CLng(xSpecial(4, 0)) = CLng(xSpecial(4, 1)) _
               And CLng(xSpecial(5, 0)) = CLng(xSpecial(5, 1)) _
               And CCur(xSpecial(6, 0)) = CCur(xSpecial(6, 1)) _
               And CLng(xSpecial(0, 0)) = 0 Then
               xHacchuDay = "0000/00/00"
            End If
        End If
    Case SQL_NG
    'エラー
        afGetShiireSpecial = "ERR"
        Exit Function
    End Select
    
    afGetShiireSpecial = xHacchuDay
    
End Function

'Private Function afGetNouhinDay() As Boolean
''************************************************************************
''*  関数名　　: Private Function afGetNouhinDay() As Boolean
''*  版数　　　: 001
''*  機能概要　: 納品日取得
''*  引数　　　: なし
''*  戻り値　　: True:成功        false:失敗
''*  備考　　　:
''*  更新履歴　: 2002/12/18 Ver 001 版数を001とする  by 不老
''************************************************************************
'Dim xSql As String
'Dim xRet As Boolean
'Dim xTbl() As String
'Dim xTblVM() As String
'Dim xDate As String
'Dim xDateS As String
'Dim xNouhinDay As String
'Dim xWeekDay As Integer
'Dim xIdx As Long
'Dim xSa As Integer
'Dim xTime As Long
'
'On Error GoTo Err_Handler
'
'    '初期化
'    afGetNouhinDay = False
'    xDate = Format(Now, "yyyy/mm/dd")
'    If Format(agCtrlData(6, 0), "00:00") >= Mid(agstrStartTime, 12, 5) Then  '発注日切替時間判定
'        xDate = DateAdd("d", -1, xDate)
'    End If
'    xDateS = xDate
'    xWeekDay = Weekday(xDate)
'    apNouhinDay = "9999/99/99"
'    xTime = 0
'
'    'VM_配送店舗取得
'    xSql = "SELECT isnull(納品日1,7), isnull(納品日2,1), isnull(納品日3,2), isnull(納品日4,3), isnull(納品日5,4), isnull(納品日6,5), isnull(納品日7,6), isnull(当日納品日1,0), isnull(当日納品日2,0), isnull(当日納品日3,0), isnull(当日納品日4,0), isnull(当日納品日5,0), isnull(当日納品日6,0), isnull(当日納品日7,0) "
'    xSql = xSql & " From VM_配送店舗 "
'    xSql = xSql & " WHERE 企業CD = " & apHKigyoCd
'    xSql = xSql & " AND 店舗CD = " & apTenpoCd
'    xSql = xSql & " AND 仕入先CD = " & apJKigyoCd
'    xRet = cDaoSel2Mem(xSql, xTblVM())
'    Select Case xRet
'        Case SQL_DATA_NONE
'            Exit Function
'        Case SQL_NG
'            Call asErrorSet(dbErrDescription & "(" & agstrFileNm & ")")
'            Exit Function
'    End Select
'
'    '納品日が取得できるまで繰り返し
'    Do Until apNouhinDay <> "9999/99/99"
'
'        '仕入先カレンダ.配送判定(OKなら納品日設定)
'        xRet = afKarenda1(xDate, xDateS)
'
'        'VM_配送店舗.当日納品日判定
'        For xIdx = 7 To 13
'            If xTblVM(xIdx, 0) = xWeekDay Then
'
'                '納品日設定
'                xSa = xIdx - 6 - xWeekDay
'                If xSa < 0 Then
'                    xSa = xSa + 7
'                End If
'                xNouhinDay = DateAdd("d", xSa, xDate)
'
'                '仕入先カレンダ.休日判定(OKなら近い納品日設定)
'                If xNouhinDay < apNouhinDay Then
'                    xRet = afKarenda2(xNouhinDay, xDateS, 0)
'                    If xRet = True Then
'                        apNouhinDay = xNouhinDay
'                        Exit For
'                    End If
'                End If
'            End If
'        Next xIdx
'
'        'VM_配送店舗.通常納品日判定
'        For xIdx = 0 To 6
'            If xTblVM(xIdx, 0) = xWeekDay Then
'
'                '納品日設定
'                xSa = xIdx + 1 - xWeekDay
'                If xSa < 1 Then
'                    xSa = xSa + 7
'                End If
'                xNouhinDay = DateAdd("d", xSa, xDate)
'
'                '仕入先カレンダ.休日判定(OKなら近い納品日設定)
'                If xNouhinDay < apNouhinDay Then
'                    xRet = afKarenda2(xNouhinDay, xDateS, 1)
'                    If xRet = True Then
'                        apNouhinDay = xNouhinDay
'                        Exit For
'                    End If
'                End If
'            End If
'        Next xIdx
'
'        '納品日が取得できていない場合、1日加算して再チェック
'        If apNouhinDay = "9999/99/99" Then
'            xDate = DateAdd("d", 1, xDate)
'            xWeekDay = Weekday(xDate)
'            xTime = xTime + 1   '+21日まで検索
'            If xTime > 21 Then
'                Exit Function
'            End If
'        Else
'
'            '仕入先カレンダ.直近納品日取得(OKなら近い納品日設定)
'            xRet = afKarenda3(xDateS, xNouhinDay)
'            If xRet = True Then
'                If xNouhinDay < apNouhinDay Then
'                    apNouhinDay = xNouhinDay
'                End If
'            End If
'            apNouhinDay = Replace(apNouhinDay, "/", "")
'        End If
'    Loop
'
'    '戻り値設定
'    afGetNouhinDay = True
'
'    Exit Function
'
'Err_Handler:
'
'    dbErrNumber = Err.Number
'    dbErrDescription = Err.Description
'    On Error GoTo 0
'    Call asErrorSet(dbErrDescription)
'
'    Call csPutLog("afGetNouhinDay", "企業(" & apHKigyoCd & ") 伝票番号(" & apDenpyoNo & ")  " & CStr(dbErrDescription), "Err_gnp030")
''    Call asErrorLog_text(9, "afGetNouhinDay:" & apDenpyoNo & " ERR:(" & dbErrNumber & ") DESCRIPTION:" & dbErrDescription, "Err_Gnp030")
'
'End Function
'
'Private Function afKarenda1(YMD As String, YMDS As String) As Boolean
''************************************************************************
''*  関数名　　: Private Function afKarenda1(YMD As String, YMDS As String) As Boolean
''*  版数　　　: 001
''*  機能概要　: 仕入先カレンダ.配送判定
''*  引数　　　: YMD:判定する日付, YMDS:システム日付(発注日切替時間判定)
''*  戻り値　　: True:OK(配送日である)       False:NG
''*  備考　　　:
''*  更新履歴　: 2003/01/31 Ver 001 版数を001とする  by 不老
''************************************************************************
'Dim xSql As String
'Dim xRet As Boolean
'Dim xTbl() As String
'
'On Error GoTo Err_Handler
'
'    '初期化
'    afKarenda1 = False
'    apNouhinDay = "9999/99/99"
'
'    '仕入先カレンダ.配送判定
'    xSql = "SELECT 休日区分, 発注日, 納品日 "
'    xSql = xSql & " From M_仕入先カレンダ "
'    xSql = xSql & " Where 仕入先CD = " & apJKigyoCd
'    xSql = xSql & " AND (営業所CD = 0 OR 営業所CD = " & apJEigyoCd & ") "
'    xSql = xSql & " AND (店舗CD = 0 OR 店舗CD = " & apTenpoCd & ") "
'    xSql = xSql & " AND 日付 = '" & YMD & "' "
'    xSql = xSql & " AND (企業CD = 0 OR 企業CD = " & apHKigyoCd & ") "
'    xSql = xSql & " ORDER BY 店舗CD DESC, 営業所CD DESC, 企業CD DESC, 休日区分 DESC"
'    xRet = cDaoSel2Mem(xSql, xTbl())
'    Select Case xRet
'        Case SQL_SUCCESS
'            If xTbl(0, 0) = 0 Then
'                Exit Function
'            End If
'            If xTbl(1, 0) < YMDS Then
'                Exit Function
'            End If
'            apNouhinDay = xTbl(2, 0)
'        Case SQL_DATA_NONE
'            Exit Function
'        Case SQL_NG
'            Call asErrorSet(dbErrDescription & "(" & agstrFileNm & ")")
'            Exit Function
'    End Select
'
'    afKarenda1 = True
'
'    Exit Function
'
'Err_Handler:
'
'    dbErrNumber = Err.Number
'    dbErrDescription = Err.Description
'    On Error GoTo 0
'    Call asErrorSet(dbErrDescription)
'
'    Call csPutLog("afKarenda1", "企業(" & apHKigyoCd & ") 伝票番号(" & apDenpyoNo & ")  " & CStr(dbErrDescription), "Err_gnp030")
''    Call asErrorLog_text(10, "afKarenda1:" & apDenpyoNo & " ERR:(" & dbErrNumber & ") DESCRIPTION:" & dbErrDescription, "Err_Gnp030")
'
'End Function
'
'Private Function afKarenda2(YMD As String, YMDS As String, HATU As Integer) As Boolean
''************************************************************************
''*  関数名　　: Private Function afKarenda2(YMD As String, YMDS As String, HATU As Integer) As Boolean
''*  版数　　　: 001
''*  機能概要　: 仕入先カレンダ.休日判定
''*  引数　　　: YMD:判定する日付, YMDS:システム日付(発注日切替時間判定), HATU:発注(0:当日/1:通常)
''*  戻り値　　: True:OK(休日でない)       False:NG
''*  備考　　　:
''*  更新履歴　: 2003/01/31 Ver 001 版数を001とする  by 不老
''************************************************************************
'Dim xSql As String
'Dim xRet As Boolean
'Dim xTbl() As String
'
'On Error GoTo Err_Handler
'
'    afKarenda2 = False
'
'    '仕入先カレンダ.休日判定
'    xSql = "SELECT 休日区分, 発注日 "
'    xSql = xSql & " From M_仕入先カレンダ "
'    xSql = xSql & " Where 仕入先CD = " & apJKigyoCd
'    xSql = xSql & " AND (営業所CD = 0 OR 営業所CD = " & apJEigyoCd & ") "
'    xSql = xSql & " AND (店舗CD = 0 OR 店舗CD = " & apTenpoCd & ") "
'    xSql = xSql & " AND 日付 = '" & YMD & "' "
'    xSql = xSql & " AND (企業CD = 0 OR 企業CD = " & apHKigyoCd & ") "
'    xSql = xSql & " ORDER BY 店舗CD DESC, 営業所CD DESC, 企業CD DESC, 休日区分 DESC"
'    xRet = cDaoSel2Mem(xSql, xTbl())
'    Select Case xRet
'        Case SQL_SUCCESS
'            If xTbl(0, 0) = 0 Then
'                Exit Function
'            End If
'            If HATU = 1 Then
'                If xTbl(1, 0) < YMDS Then
'                    Exit Function
'                End If
'            End If
'        Case SQL_DATA_NONE
'
'            '通常発注の場合、納品日で検索し発注日を判定
'            If HATU = 1 Then
'                xSql = "SELECT 発注日 "
'                xSql = xSql & " From M_仕入先カレンダ "
'                xSql = xSql & " Where 仕入先CD = " & apJKigyoCd
'                xSql = xSql & " AND (営業所CD = 0 OR 営業所CD = " & apJEigyoCd & ") "
'                xSql = xSql & " AND (店舗CD = 0 OR 店舗CD = " & apTenpoCd & ") "
'                xSql = xSql & " AND (企業CD = 0 OR 企業CD = " & apHKigyoCd & ") "
'                xSql = xSql & " AND 納品日 = '" & YMD & "' "
'                xSql = xSql & " ORDER BY 店舗CD DESC, 営業所CD DESC, 企業CD DESC, 休日区分 DESC"
'                xRet = cDaoSel2Mem(xSql, xTbl())
'                Select Case xRet
'                    Case SQL_SUCCESS
'                        If xTbl(0, 0) < YMDS Then
'                            Exit Function
'                        End If
'                    Case SQL_DATA_NONE
'                    Case SQL_NG
'                        Call asErrorSet(dbErrDescription & "(" & agstrFileNm & ")")
'                        Exit Function
'                End Select
'            End If
'        Case SQL_NG
'            Call asErrorSet(dbErrDescription & "(" & agstrFileNm & ")")
'            Exit Function
'    End Select
'
'    afKarenda2 = True
'
'    Exit Function
'
'Err_Handler:
'
'    dbErrNumber = Err.Number
'    dbErrDescription = Err.Description
'    On Error GoTo 0
'    Call asErrorSet(dbErrDescription)
'
'    Call csPutLog("afKarenda2", "企業(" & apHKigyoCd & ") 伝票番号(" & apDenpyoNo & ")  " & CStr(dbErrDescription), "Err_gnp030")
''    Call asErrorLog_text(11, "afKarenda2:" & apDenpyoNo & " ERR:(" & dbErrNumber & ") DESCRIPTION:" & dbErrDescription, "Err_Gnp030")
'
'End Function
'
'Private Function afKarenda3(YMDS As String, ByRef NouhinDay As String) As Boolean
''************************************************************************
''*  関数名　　: Private Function afKarenda3(YMDS As String, NouhinDay As String) As Boolean
''*  版数　　　: 001
''*  機能概要　: 仕入先カレンダ.直近納品日取得
''*  引数　　　: YMDS:システム日付(発注日切替時間判定), NouhinDay:納品日
''*  戻り値　　: True:OK       False:NG
''*  備考　　　:
''*  更新履歴　: 2003/02/03 Ver 001 版数を001とする  by 不老
''************************************************************************
'Dim xSql As String
'Dim xRet As Boolean
'Dim xTbl() As String
'
'On Error GoTo Err_Handler
'
'    afKarenda3 = False
'
'    '仕入先カレンダ.直近納品日取得
'    xSql = "SELECT ISNULL(MIN(納品日),'9999/99/99') "
'    xSql = xSql & " From M_仕入先カレンダ "
'    xSql = xSql & " Where 仕入先CD = " & apJKigyoCd
'    xSql = xSql & " AND (営業所CD = 0 OR 営業所CD = " & apJEigyoCd & ") "
'    xSql = xSql & " AND (店舗CD = 0 OR 店舗CD = " & apTenpoCd & ") "
'    xSql = xSql & " AND (企業CD = 0 OR 企業CD = " & apHKigyoCd & ") "
'    xSql = xSql & " AND 発注日 >= '" & YMDS & "' "
'    xRet = cDaoSel2Mem(xSql, xTbl())
'    Select Case xRet
'        Case SQL_SUCCESS
'            NouhinDay = xTbl(0, 0)
'        Case SQL_DATA_NONE
'            Exit Function
'        Case SQL_NG
'            Call asErrorSet(dbErrDescription & "(" & agstrFileNm & ")")
'            Exit Function
'    End Select
'
'    afKarenda3 = True
'
'    Exit Function
'
'Err_Handler:
'
'    dbErrNumber = Err.Number
'    dbErrDescription = Err.Description
'    On Error GoTo 0
'    Call asErrorSet(dbErrDescription)
'
'    Call csPutLog("afKarenda3", "企業(" & apHKigyoCd & ") 伝票番号(" & apDenpyoNo & ")  " & CStr(dbErrDescription), "Err_gnp030")
''    Call asErrorLog_text(12, "afKarenda3:" & apDenpyoNo & " ERR:(" & dbErrNumber & ") DESCRIPTION:" & dbErrDescription, "Err_Gnp030")
'
'End Function

Private Function afFOpen(pPath) As Boolean
'************************************************************************
'*  関数名　　: Private Function afFOpen() As Boolean
'*  版数　　　: 001
'*  機能概要　: ファイルOPEN／既存ファイル取得
'*  引数　　　: なし
'*  戻り値　　: True:成功        false:失敗
'*  備考　　　:
'*  更新履歴　: 2002/11/19 Ver 001 版数を001とする  by 不老
'************************************************************************
Dim xDatNM As String
Dim xFLength As Integer
Dim xFMT As TXT_FHead

On Error GoTo Error_Handler

    '初期化
    afFOpen = False
    aglngRecCnt = 0 'レコード件数(フッタ用)
    agHFSyoriDate = Format(Now, "yyyymmdd")
    agHFTime = Format(Now, "hhmmss")
    agJDataPath = pPath
    'ファイルOPEN
    xDatNM = CurDir & "\jyutyudat.amp"
    'カレント削除
    If Dir(xDatNM) <> "" Then
        Kill xDatNM
    End If
    agDatNo = FreeFile
    Open xDatNM For Binary Access Write As agDatNo
    
    'フォルダ存在チェック
    If Dir(agJDataPath, vbDirectory) = "" Then
        MkDir agJDataPath
    End If
    
    
    'フォルダに既存の場合、名称変更後カレントにコピー
'    If Dir(agJDataPath & "syorityu.dat") <> "" Then
'        If Dir(agJDataPath & "tempsyorityu.dat") <> "" Then
'            Kill agJDataPath & "tempsyorityu.dat"
'        End If
'        Name agJDataPath & "syorityu.dat" As agJDataPath & "tempsyorityu.dat"
'        FileCopy agJDataPath & "\tempsyorityu.dat", CurDir & "\tempsyorityu.dat"
'    End If
    
    '受注データ(syorityu.dat)ヘッダ登録
    xFMT.Kubun = "A"
    xFMT.Syubetu = "00"
    xFMT.SyoriDate = agHFSyoriDate
    xFMT.Time = agHFTime
    xFMT.Date = agHFSyoriDate
    xFMT.HKigyoCd = Format(apHKigyoCd, "00000000")
    xFMT.JKigyoCd = Format(apJKigyoCd, "00000000")
    xFMT.JEigyoCd = Format(apJEigyoCd, "000")
    xFMT.RecSize = "128"
    xFMT.TestId = "0"
    xFMT.Bikou = Space(78) & Chr(13) & Chr(10)
    xFLength = LOF(agDatNo)
    Put agDatNo, xFLength + 1, xFMT
    
    '受注データパス退避(CLOSE時使用)
'    agJDataPath_SV = agJDataPath
        
    agOpen = False
    '戻り値設定
    afFOpen = True
    
    Exit Function

Error_Handler:
    
    'エラー
    dbErrNumber = Err.Number
    dbErrDescription = Err.Description
    On Error GoTo 0
    Call asErrorSet(dbErrDescription)
    Close agDatNo
       
    Call csPutLog("afFOpen", "企業(" & apHKigyoCd & ") 伝票番号(" & apDenpyoNo & ")  " & CStr(dbErrDescription), "Err_gnp030")
'    Call asErrorLog_text(13, "afFOpen:" & apDenpyoNo & " ERR:(" & dbErrNumber & ") DESCRIPTION:" & dbErrDescription, "Err_Gnp030")

End Function

Private Function afFOpenCSV() As Boolean
'************************************************************************
'*  関数名　　: Private Function afFOpenCSV() As Boolean
'*  版数　　　: 001
'*  機能概要　: ファイルOPEN／既存ファイル取得(CSV)
'*  引数　　　: なし
'*  戻り値　　: True:成功        false:失敗
'*  備考　　　:
'*  更新履歴　: 2002/11/19 Ver 001 版数を001とする  by 不老
'************************************************************************
Dim xCsvNM As String
Dim xFLength As Integer
Dim xFMT As TXT_FHead

On Error GoTo Error_Handler

    '初期化
    afFOpenCSV = False
    
    'ファイルOPEN
    xCsvNM = CurDir & "\jyutyucsv.amp"
    'カレント削除
    If Dir(xCsvNM) <> "" Then
        Kill xCsvNM
    End If
    agCsvNo = FreeFile
    Open xCsvNM For Binary Access Write As agCsvNo
    
    'フォルダ存在チェック
    If Dir(agCSVPath, vbDirectory) = "" Then
        MkDir agCSVPath
    End If
      
'    'フォルダに既存の場合、名称変更後カレントにコピー
'    If Dir(agCSVPath & "jyutyu.csv") <> "" Then
'        If Dir(agCSVPath & "tempjyutyu.csv") <> "" Then
'            Kill agCSVPath & "tempjyutyu.csv"
'        End If
'        Name agCSVPath & "jyutyu.csv" As agCSVPath & "tempjyutyu.csv"
'        FileCopy agCSVPath & "\tempjyutyu.csv", CurDir & "\tempjyutyu.csv"
'    End If
       
    agOpen = False
    '戻り値設定
    afFOpenCSV = True
    
    Exit Function

Error_Handler:
    
    'エラー
    dbErrNumber = Err.Number
    dbErrDescription = Err.Description
    On Error GoTo 0
    Call asErrorSet(dbErrDescription)
    Close agCsvNo
    
    Call csPutLog("afFOpenCSV", "企業(" & apHKigyoCd & ") 伝票番号(" & apDenpyoNo & ")  " & CStr(dbErrDescription), "Err_gnp030")
'    Call asErrorLog_text(14, "afFOpenCSV:" & apDenpyoNo & " ERR:(" & dbErrNumber & ") DESCRIPTION:" & dbErrDescription, "Err_Gnp030")

End Function

Private Function afFClose() As Boolean
'************************************************************************
'*  関数名　　: Private Function afFClose( JKigyoCd As Long, JEigyoCd As Long) As Boolean
'*  版数　　　: 001
'*  機能概要　: ファイルCLOSE／ファイル名称変更
'*  引数　　　:
'*  戻り値　　: True:成功        false:失敗
'*  備考　　　:
'*  更新履歴　: 2002/11/20 Ver 001 版数を001とする  by 不老
'************************************************************************
Dim xFLength As Long
Dim xFMT As TXT_FFoot

On Error GoTo Error_Handler

    '初期化
    afFClose = False
    
    '受注データ(syorityu.dat)フッタ登録
    xFMT.Kubun = "Z"
    xFMT.Syubetu = "00"
    xFMT.SyoriDate = agHFSyoriDate
    xFMT.Time = agHFTime
    xFMT.Date = agHFSyoriDate
    xFMT.HKigyoCd = Format(apHKigyoCd, "00000000")
    xFMT.JKigyoCd = Format(apJKigyoCd, "00000000")
    xFMT.JEigyoCd = Format(apJEigyoCd, "000")
    xFMT.Kensu = Format(aglngRecCnt, "000000")
    xFMT.Bikou = Space(76) & Chr(13) & Chr(10)
    xFLength = LOF(agDatNo)
    Put agDatNo, xFLength + 1, xFMT
    
    'ファイルCLOSE
    Close agDatNo
    
    'フォルダに既存の場合、名称変更後カレントにコピー
    If Dir(agJDataPath & "syorityu.dat") <> "" Then
        If Dir(agJDataPath & "apsyorityu.dat") <> "" Then
            Kill agJDataPath & "apsyorityu.dat"
        End If
        Name agJDataPath & "syorityu.dat" As agJDataPath & "apsyorityu.dat"
        FileCopy agJDataPath & "\apsyorityu.dat", CurDir & "\apsyorityu.dat"
    End If

    '既存データがある場合、受注データ追加
'    If Dir(CurDir & "\apsyorityu.dat") <> "" Then
        If afAddData_Dat() = False Then
            Exit Function
        End If
'    End If
    
    '受注データファイルの移動と名前の変更
'    Name CurDir & "\apjyutyu.tmp" As agJDataPath_SV & "syorityu.dat"
    Name CurDir & "\jyutyudat.amp" As agJDataPath & "syorityu.dat"
    
    'tempファイル削除
    If Dir(agJDataPath & "\apsyorityu.dat") <> "" Then
        Kill agJDataPath & "apsyorityu.dat"
    End If
    
    'フラグ設定
    agOpen = True
    
    '戻り値設定
    afFClose = True
    
    Exit Function

Error_Handler:
    
    'エラー
    dbErrNumber = Err.Number
    dbErrDescription = Err.Description
    On Error GoTo 0
    Call asErrorSet(dbErrDescription)
    
    Call csPutLog("afFClose", "企業(" & apHKigyoCd & ") 伝票番号(" & apDenpyoNo & ")  " & CStr(dbErrDescription), "Err_gnp030")
'   Call asErrorLog_text(15, "afFClose:" & apDenpyoNo & " ERR:(" & dbErrNumber & ") DESCRIPTION:" & dbErrDescription, "Err_Gnp030")

End Function

Private Function afFCloseCSV() As Boolean
'************************************************************************
'*  関数名　　: Private Function afFCloseCSV() As Boolean
'*  版数　　　: 001
'*  機能概要　: ファイルCLOSE／ファイル名称変更
'*  引数　　　:
'*  戻り値　　: True:成功        false:失敗
'*  備考　　　:
'*  更新履歴　: 2002/11/20 Ver 001 版数を001とする  by 不老
'************************************************************************
Dim xFLength As Long
Dim xFMT As TXT_FFoot

On Error GoTo Error_Handler

    '初期化
    afFCloseCSV = False
    
    'ファイルCLOSE
    Close agCsvNo
    agOpenCSV = False
    
    '念のため。。
    If Dir(agCSVPath & "apjyutyu.csv") <> "" Then
        Name agCSVPath & "apjyutyu.csv" As agCSVPath & "jyutyu.csv"
    End If
   'フォルダに既存の場合、名称変更後カレントにコピー
    If Dir(agCSVPath & "jyutyu.csv") <> "" Then
        If Dir(agCSVPath & "apjyutyu.csv") <> "" Then
            Kill agCSVPath & "apjyutyu.csv"
        End If
        Name agCSVPath & "jyutyu.csv" As agCSVPath & "apjyutyu.csv"
        FileCopy agCSVPath & "\apjyutyu.csv", CurDir & "\apjyutyu.csv"
    End If
    
    '既存データがある場合、受注データ追加
'    If Dir(CurDir & "\apjyutyu.csv") <> "" Then
        If afAddData_Csv() = False Then
            Exit Function
        End If
'    End If
    
    '受注データファイルの移動と名前の変更
    Name CurDir & "\jyutyucsv.amp" As agCSVPath & "jyutyu.csv"
    
    'tempファイル削除
    If Dir(agCSVPath & "\apjyutyu.csv") <> "" Then
        Kill agCSVPath & "apjyutyu.csv"
    End If
   
    'フラグ設定
    agOpen = True
    
    '戻り値設定
    afFCloseCSV = True
    
    Exit Function

Error_Handler:
    
    'エラー
    dbErrNumber = Err.Number
    dbErrDescription = Err.Description
    On Error GoTo 0
    Call asErrorSet(dbErrDescription)
    
    Call csPutLog("afFCloseCSV", "企業(" & apHKigyoCd & ") 伝票番号(" & apDenpyoNo & ")  " & CStr(dbErrDescription), "Err_gnp030")
'    Call asErrorLog_text(16, "afFCloseCSV:" & apDenpyoNo & " ERR:(" & dbErrNumber & ") DESCRIPTION:" & dbErrDescription, "Err_Gnp030")

End Function

Private Function afWkToDB() As Boolean
'************************************************************************
'*  関数名　　: afWkToDB()
'*  版数　　　: 001
'*  機能概要　: WK→DB
'*  引数　　　: なし
'*  戻り値　　:
'*  備考　　　:
'*  更新履歴　: 2003/06/26 Ver 001 版数を001とする  by 山村
'*            : Rev 15.6.18 No.14_037 各種メール受信設定対応 by 安田
'*            : Rev 19.9.3 No.18_015 軽減税率対応(s-57) - ②受発注：入力機能 by 鈴木
'************************************************************************
Dim xSql As String
Dim xResult As Integer
Dim xTbl() As String
Dim xDenp() As String
Dim xIdx As Integer
Dim xCnt As Integer
Dim xWkPath As String
Dim xWkKbn As Integer
Dim xDenpUpCnt As Integer
Dim xWkShiire As Long
Dim xWkTenpo As Long
Dim xDenpCnt As Long
Dim xMeisaiCnt As Long
Dim xSyoriLine As Integer
Dim xAspitID As String
Dim xCreateDate As String

On Error GoTo Error_Handler
    
    afWkToDB = False
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afWkToDB", "WK→DB", "gnp030", CInt(agLogFlg))
    
    'ワーク利用値をセット
    xAspitID = "GNP030"
    xCreateDate = Format(Now, "yyyy/mm/dd hh:nn:ss")
    
    xDenpUpCnt = 0
    
    xSql = " SELECT WS_入出荷予定伝票HF.企業CD,WS_入出荷予定伝票HF.企業伝票番号," & _
           " WS_入出荷予定伝票HF.仕入先CD,WS_入出荷予定伝票HF.仕入先営業所CD," & _
           " ISNULL(M_仕入先営業所.発注区分,M_仕入先.発注区分) 区分," & _
           " ISNULL(M_仕入先営業所.受注ﾃﾞｰﾀｻｰﾊﾞｰﾊﾟｽ,M_仕入先.受注ﾃﾞｰﾀｻｰﾊﾞｰﾊﾟｽ) 受注ﾊﾟｽ," & _
           " WS_入出荷予定伝票HF.店舗CD,部門CD,伝票区分,発注日,仕入日," & _
           " ISNULL(M_仕入先営業所.発注FAX番号1,M_仕入先.発注FAX番号1) 業者FAX," & _
           " M_店舗.FAX番号,M_店舗.店舗名称,M_企業.企業名称," & _
           " M_仕入先.仕入先名称,M_仕入先営業所.営業所名称,科目CD" & _
           " FROM WS_入出荷予定伝票HF " & _
           " LEFT JOIN M_仕入先 " & _
           " ON   WS_入出荷予定伝票HF.仕入先CD = M_仕入先.仕入先CD " & _
           " LEFT JOIN M_仕入先営業所 " & _
           " ON   WS_入出荷予定伝票HF.仕入先CD = M_仕入先営業所.仕入先CD " & _
           " AND  WS_入出荷予定伝票HF.仕入先営業所CD = M_仕入先営業所.営業所CD " & _
           " LEFT JOIN M_企業 " & _
           " ON   WS_入出荷予定伝票HF.企業CD = M_企業.企業CD " & _
           " LEFT JOIN M_店舗 " & _
           " ON   WS_入出荷予定伝票HF.企業CD = M_店舗.企業CD " & _
           " AND  WS_入出荷予定伝票HF.店舗CD = M_店舗.店舗CD " & _
           " ORDER BY 受注ﾊﾟｽ,区分,WS_入出荷予定伝票HF.仕入先CD,WS_入出荷予定伝票HF.仕入先営業所CD," & _
           " WS_入出荷予定伝票HF.企業CD,WS_入出荷予定伝票HF.店舗CD,WS_入出荷予定伝票HF.企業伝票番号"
    
    xResult = cDaoSel2Mem(xSql, xTbl())
    Select Case xResult
    Case SQL_DATA_NONE
        afWkToDB = True
        Exit Function
    Case SQL_NG
        Call asErrorSet(dbErrDescription)
'        Call asErrorLog_text(17, "afWkToDB: ERR:(" & dbErrNumber & ") DESCRIPTION:" & dbErrDescription, "Err_Gnp030")
        Call csPutLog("afWkToDB", CStr(dbErrDescription), "Err_gnp030")
        Exit Function
    End Select
    
    '金額、消費税計算ワークの事前削除
    xSql = ""
    xSql = xSql & "DELETE "
    xSql = xSql & "  FROM W_消費税計算_伝票単位HF"
    xSql = xSql & " WHERE 作成日時 = '" & xCreateDate & "'"
    xSql = xSql & "   AND AspitID  = '" & xAspitID & "'"
    adoConn.Execute xSql
    
    xSql = ""
    xSql = xSql & "DELETE "
    xSql = xSql & "  FROM W_消費税計算_伝票単位MF"
    xSql = xSql & " WHERE 作成日時 = '" & xCreateDate & "'"
    xSql = xSql & "   AND AspitID  = '" & xAspitID & "'"
    adoConn.Execute xSql
    
    '消費税計算ワークへのデータ登録
    xSql = ""
    xSql = xSql & "INSERT INTO W_消費税計算_伝票単位HF"
    xSql = xSql & "     ( 作成日時"
    xSql = xSql & "     , AspitID"
    xSql = xSql & "     , IN_伝票種類区分"
    xSql = xSql & "     , IN_企業CD"
    xSql = xSql & "     , IN_企業伝票番号"
    xSql = xSql & "     , IN_店舗CD"
    xSql = xSql & "     , IN_部門CD"
    xSql = xSql & "     , IN_仕入先CD"
    xSql = xSql & "     , IN_仕入先営業所CD"
    xSql = xSql & "     , IN_科目CD"
    xSql = xSql & "     , IN_基準日"
    xSql = xSql & "     , IN_伝票区分"
    xSql = xSql & "     , IN_返品元年月"
    xSql = xSql & "     , IN_旧税率フラグ"
    xSql = xSql & "     , IN_M企業仕入先_締日"
    xSql = xSql & "     , IN_M企業仕入先_消費税端数桁数"
    xSql = xSql & "     , IN_M企業仕入先_消費税端数処理区分"
    xSql = xSql & "     , IN_M企業仕入先_合計端数桁数"
    xSql = xSql & "     , IN_M企業仕入先_合計端数処理区分"
    xSql = xSql & "     , IN_M企業仕入先_消費税計算方法切替月度"
    xSql = xSql & "     , IN_M企業仕入先_消費税計算方法区分"
    xSql = xSql & "     ) "
    xSql = xSql & "SELECT '" & xCreateDate & "'"
    xSql = xSql & "     , '" & xAspitID & "'"
    xSql = xSql & "     , 0"
    xSql = xSql & "     , WS_入出荷予定伝票HF.企業CD"
    xSql = xSql & "     , WS_入出荷予定伝票HF.企業伝票番号"
    xSql = xSql & "     , WS_入出荷予定伝票HF.店舗CD"
    xSql = xSql & "     , WS_入出荷予定伝票HF.部門CD"
    xSql = xSql & "     , WS_入出荷予定伝票HF.仕入先CD"
    xSql = xSql & "     , WS_入出荷予定伝票HF.仕入先営業所CD"
    xSql = xSql & "     , WS_入出荷予定伝票HF.科目CD"
    xSql = xSql & "     , WS_入出荷予定伝票HF.精算仕入日"
    xSql = xSql & "     , WS_入出荷予定伝票HF.伝票区分"
    xSql = xSql & "     , CASE WHEN WS_入出荷予定伝票HF.伝票区分 = 1 AND M_ｺﾝﾄﾛｰﾙ.軽減税率開始日 <= WS_入出荷予定伝票HF.精算仕入日 "
    xSql = xSql & "            THEN CASE WHEN 元伝票情報.精算仕入日 IS NOT NULL "
    xSql = xSql & "                      THEN LEFT(元伝票情報.精算仕入日,7) "
    xSql = xSql & "                      ELSE LEFT(WS_入出荷予定伝票HF.精算仕入日, 7) END"
    xSql = xSql & "            ELSE ''"
    xSql = xSql & "        END "
    xSql = xSql & "     , 0"
    xSql = xSql & "     , M_企業仕入先.締日"
    xSql = xSql & "     , M_企業仕入先.消費税端数桁数"
    xSql = xSql & "     , M_企業仕入先.消費税端数処理区分"
    xSql = xSql & "     , M_企業仕入先.合計端数桁数"
    xSql = xSql & "     , M_企業仕入先.合計端数処理区分"
    xSql = xSql & "     , M_企業仕入先.消費税計算方法切替月度"
    xSql = xSql & "     , M_企業仕入先.消費税計算方法区分"
    xSql = xSql & "  FROM WS_入出荷予定伝票HF WITH(NOLOCK)"
    xSql = xSql & "  LEFT JOIN"
    xSql = xSql & "       M_企業仕入先 WITH(NOLOCK)"
    xSql = xSql & "    ON M_企業仕入先.企業CD = WS_入出荷予定伝票HF.企業CD"
    xSql = xSql & "   AND M_企業仕入先.仕入先CD = WS_入出荷予定伝票HF.仕入先CD"
    xSql = xSql & "  LEFT JOIN S_入出荷予定伝票HF 元伝票情報 WITH(NOLOCK) "
    xSql = xSql & "    ON 元伝票情報.企業CD = WS_入出荷予定伝票HF.企業CD "
    xSql = xSql & "   AND 元伝票情報.企業伝票番号 = WS_入出荷予定伝票HF.元企業伝票番号 "
    
    xSql = xSql & "  INNER JOIN M_ｺﾝﾄﾛｰﾙ WITH(NOLOCK) "
    xSql = xSql & "   ON M_ｺﾝﾄﾛｰﾙ.ID = 1 "
    
    adoConn.Execute xSql
    
    xSql = ""
    xSql = xSql & "INSERT INTO W_消費税計算_伝票単位MF"
    xSql = xSql & "     ( 作成日時"
    xSql = xSql & "     , AspitID"
    xSql = xSql & "     , IN_伝票種類区分"
    xSql = xSql & "     , IN_企業CD"
    xSql = xSql & "     , IN_企業伝票番号"
    xSql = xSql & "     , IN_行番号"
    xSql = xSql & "     , IN_企業食材CD"
    xSql = xSql & "     , IN_業者食材CD"
    xSql = xSql & "     , IN_仕入数量"
    xSql = xSql & "     , IN_店舗単価"
    xSql = xSql & "     , IN_単価"
    xSql = xSql & "     , IN_消費税区分"
    xSql = xSql & "     , IN_消費税率区分"
    xSql = xSql & "     ) "
    xSql = xSql & "SELECT '" & xCreateDate & "'"
    xSql = xSql & "     , '" & xAspitID & "'"
    xSql = xSql & "     , 0"
    xSql = xSql & "     , WS_入出荷予定伝票HF.企業CD"
    xSql = xSql & "     , WS_入出荷予定伝票HF.企業伝票番号"
    xSql = xSql & "     , WS_入出荷予定伝票MF.行番号"
    xSql = xSql & "     , WS_入出荷予定伝票MF.企業食材CD"
    xSql = xSql & "     , WS_入出荷予定伝票MF.業者食材CD"
    xSql = xSql & "     , WS_入出荷予定伝票MF.仕入数量"
    xSql = xSql & "     , WS_入出荷予定伝票MF.店舗仕入単価"
    xSql = xSql & "     , WS_入出荷予定伝票MF.仕入単価"
    xSql = xSql & "     , CASE WHEN M_業者企業食材.新消費税区分開始日 <= WS_入出荷予定伝票HF.仕入日"
    xSql = xSql & "            THEN M_業者企業食材.新消費税区分"
    xSql = xSql & "            ELSE M_業者企業食材.消費税区分"
    xSql = xSql & "        END "
    xSql = xSql & "     , M_業者企業食材.消費税率区分"
    xSql = xSql & "  FROM WS_入出荷予定伝票HF WITH(NOLOCK)"
    xSql = xSql & "  LEFT JOIN"
    xSql = xSql & "       WS_入出荷予定伝票MF WITH(NOLOCK)"
    xSql = xSql & "    ON WS_入出荷予定伝票HF.企業CD = WS_入出荷予定伝票MF.企業CD"
    xSql = xSql & "   AND WS_入出荷予定伝票HF.企業伝票番号 = WS_入出荷予定伝票MF.企業伝票番号"
    xSql = xSql & "  LEFT JOIN"
    xSql = xSql & "       M_業者企業食材 WITH(NOLOCK)"
    xSql = xSql & "    ON M_業者企業食材.企業CD = WS_入出荷予定伝票HF.企業CD"
    xSql = xSql & "   AND M_業者企業食材.業者CD = WS_入出荷予定伝票HF.仕入先CD"
    xSql = xSql & "   AND M_業者企業食材.企業食材CD = WS_入出荷予定伝票MF.企業食材CD"
    xSql = xSql & "   AND M_業者企業食材.業者食材CD = WS_入出荷予定伝票MF.業者食材CD"
    
    adoConn.Execute xSql
    
    '[PW_消費税計算_伝票単位] の実行
    If Not afExecutePWTaxCalcDenpyoUnit(xCreateDate, xAspitID) Then
        Call asErrorSet(dbErrDescription)
        Call csPutLog("afWkToDB", CStr(dbErrDescription), "Err_gnp030")
        Exit Function
    End If
    
    adoConn.BeginTrans      'ﾄﾗﾝｻﾞｸｼｮﾝ開始
    xWkPath = xTbl(5, 0)
    xWkKbn = CInt(xTbl(4, 0))
    xWkShiire = CLng(xTbl(2, 0))
    xWkTenpo = CLng(xTbl(6, 0))
    xMeisaiCnt = 0
    xDenpCnt = 0
    agOpen = True
    
    For xIdx = 0 To UBound(xTbl, 2)
        xSyoriLine = 0
        '-----------------------------------------
        ' S_入出荷予定伝票登録
        '-----------------------------------------
        'SQL発行 FTP業者は摘要文言に対応していないため「摘要設定」は「0」固定
        xSql = ""
        xSql = xSql & "INSERT INTO S_入出荷予定伝票HF"
        xSql = xSql & "     ( 企業CD"
        xSql = xSql & "     , 企業伝票番号"
        xSql = xSql & "     , 元企業伝票番号"
        xSql = xSql & "     , 仕入先伝票番号"
        xSql = xSql & "     , 店舗CD"
        xSql = xSql & "     , 部門CD "
        xSql = xSql & "     , 仕入先CD"
        xSql = xSql & "     , 仕入先営業所CD"
        xSql = xSql & "     , 科目CD"
        xSql = xSql & "     , 発注日"
        xSql = xSql & "     , 仕入日"
        xSql = xSql & "     , 精算仕入日 "
        xSql = xSql & "     , 検品区分"
        xSql = xSql & "     , 伝票区分"
        xSql = xSql & "     , 支払区分"
        xSql = xSql & "     , 出荷確定ﾌﾗｸﾞ"
        xSql = xSql & "     , 出荷修正ﾌﾗｸﾞ"
        xSql = xSql & "     , 検品ﾌﾗｸﾞ"
        xSql = xSql & "     , 明細件数 "
        xSql = xSql & "     , 店舗伝票合計金額"
        xSql = xSql & "     , 店舗伝票外税対象金額"
        xSql = xSql & "     , 店舗伝票外税消費税金額 "
        xSql = xSql & "     , 伝票合計金額"
        xSql = xSql & "     , 伝票外税対象金額"
        xSql = xSql & "     , 伝票外税消費税金額 "
        xSql = xSql & "     , 伝票発行区分"
        xSql = xSql & "     , 検品日時"
        xSql = xSql & "     , 更新ﾌﾗｸﾞ"
        xSql = xSql & "     , 摘要設定"
        xSql = xSql & "     , ﾕｰｻﾞID"
        xSql = xSql & "     , 更新日付 "
        xSql = xSql & "     , 返品元年月"
        xSql = xSql & "     , 旧税率ﾌﾗｸﾞ"
        xSql = xSql & "     , 店舗伝票外税対象金額_標準税率対象"
        xSql = xSql & "     , 店舗伝票外税対象金額_軽減税率対象"
        xSql = xSql & "     , 店舗伝票外税消費税金額_標準税率対象"
        xSql = xSql & "     , 店舗伝票外税消費税金額_軽減税率対象"
        xSql = xSql & "     , 伝票外税対象金額_標準税率対象"
        xSql = xSql & "     , 伝票外税対象金額_軽減税率対象"
        xSql = xSql & "     , 伝票外税消費税金額_標準税率対象"
        xSql = xSql & "     , 伝票外税消費税金額_軽減税率対象"
        xSql = xSql & "     ) "
        xSql = xSql & "SELECT WS_入出荷予定伝票HF.企業CD"
        xSql = xSql & "     , WS_入出荷予定伝票HF.企業伝票番号"
        xSql = xSql & "     , WS_入出荷予定伝票HF.元企業伝票番号"
        xSql = xSql & "     , WS_入出荷予定伝票HF.仕入先伝票番号"
        xSql = xSql & "     , WS_入出荷予定伝票HF.店舗CD"
        xSql = xSql & "     , WS_入出荷予定伝票HF.部門CD "
        xSql = xSql & "     , WS_入出荷予定伝票HF.仕入先CD"
        xSql = xSql & "     , WS_入出荷予定伝票HF.仕入先営業所CD"
        xSql = xSql & "     , WS_入出荷予定伝票HF.科目CD"
        xSql = xSql & "     , WS_入出荷予定伝票HF.発注日"
        xSql = xSql & "     , WS_入出荷予定伝票HF.仕入日"
        xSql = xSql & "     , WS_入出荷予定伝票HF.精算仕入日 "
        xSql = xSql & "     , WS_入出荷予定伝票HF.検品区分"
        xSql = xSql & "     , WS_入出荷予定伝票HF.伝票区分"
        xSql = xSql & "     , WS_入出荷予定伝票HF.支払区分"
        xSql = xSql & "     , WS_入出荷予定伝票HF.出荷確定ﾌﾗｸﾞ"
        xSql = xSql & "     , WS_入出荷予定伝票HF.出荷修正ﾌﾗｸﾞ"
        xSql = xSql & "     , WS_入出荷予定伝票HF.検品ﾌﾗｸﾞ"
        xSql = xSql & "     , WS_入出荷予定伝票HF.明細件数 "
        xSql = xSql & "     , W_消費税計算_伝票単位HF.OUT_店舗伝票合計金額"
        xSql = xSql & "     , W_消費税計算_伝票単位HF.OUT_店舗伝票外税対象金額"
        xSql = xSql & "     , W_消費税計算_伝票単位HF.OUT_店舗伝票外税消費税金額 "
        xSql = xSql & "     , W_消費税計算_伝票単位HF.OUT_伝票合計金額"
        xSql = xSql & "     , W_消費税計算_伝票単位HF.OUT_伝票外税対象金額"
        xSql = xSql & "     , W_消費税計算_伝票単位HF.OUT_伝票外税消費税金額 "
        xSql = xSql & "     , WS_入出荷予定伝票HF.伝票発行区分"
        xSql = xSql & "     , WS_入出荷予定伝票HF.検品日時"
        xSql = xSql & "     , WS_入出荷予定伝票HF.更新ﾌﾗｸﾞ"
        xSql = xSql & "     , 0"
        xSql = xSql & "     , WS_入出荷予定伝票HF.ﾕｰｻﾞID"
        xSql = xSql & "     , WS_入出荷予定伝票HF.更新日付"
        xSql = xSql & "     , W_消費税計算_伝票単位HF.IN_返品元年月"
        xSql = xSql & "     , W_消費税計算_伝票単位HF.OUT_旧税率ﾌﾗｸﾞ"
        xSql = xSql & "     , W_消費税計算_伝票単位HF.OUT_店舗伝票外税対象金額_標準税率対象"
        xSql = xSql & "     , W_消費税計算_伝票単位HF.OUT_店舗伝票外税対象金額_軽減税率対象"
        xSql = xSql & "     , W_消費税計算_伝票単位HF.OUT_店舗伝票外税消費税金額_標準税率対象"
        xSql = xSql & "     , W_消費税計算_伝票単位HF.OUT_店舗伝票外税消費税金額_軽減税率対象"
        xSql = xSql & "     , W_消費税計算_伝票単位HF.OUT_伝票外税対象金額_標準税率対象"
        xSql = xSql & "     , W_消費税計算_伝票単位HF.OUT_伝票外税対象金額_軽減税率対象"
        xSql = xSql & "     , W_消費税計算_伝票単位HF.OUT_伝票外税消費税金額_標準税率対象"
        xSql = xSql & "     , W_消費税計算_伝票単位HF.OUT_伝票外税消費税金額_軽減税率対象"
        xSql = xSql & "  FROM WS_入出荷予定伝票HF "
        xSql = xSql & "  LEFT JOIN "
        xSql = xSql & "       W_消費税計算_伝票単位HF WITH(NOLOCK) "
        xSql = xSql & "    ON W_消費税計算_伝票単位HF.作成日時        = '" & xCreateDate & "'"
        xSql = xSql & "   AND W_消費税計算_伝票単位HF.AspitID         = '" & xAspitID & "'"
        xSql = xSql & "   AND W_消費税計算_伝票単位HF.IN_伝票種類区分 = 0"
        xSql = xSql & "   AND W_消費税計算_伝票単位HF.IN_企業CD       = WS_入出荷予定伝票HF.企業CD"
        xSql = xSql & "   AND W_消費税計算_伝票単位HF.IN_企業伝票番号 = WS_入出荷予定伝票HF.企業伝票番号"
        xSql = xSql & " WHERE WS_入出荷予定伝票HF.企業CD = " & xTbl(0, xIdx)
        xSql = xSql & "   AND WS_入出荷予定伝票HF.企業伝票番号 = " & xTbl(1, xIdx)
        adoConn.Execute xSql
        
        'サブHFに登録
        xSql = ""
        xSql = xSql & "INSERT INTO S_入出荷予定伝票ｻﾌﾞHF ("
        xSql = xSql & "       企業CD"
        xSql = xSql & "     , 企業伝票番号"
        xSql = xSql & "     , 配送ﾊﾟﾀｰﾝCD"
        xSql = xSql & "     , 消費税率"
        xSql = xSql & "     , ﾋﾟｯｷﾝｸﾞ日"
        xSql = xSql & "     , 伝票内税消費税金額"
        xSql = xSql & "     , 店舗伝票内税消費税金額"
        xSql = xSql & "     , 追加配送区分"
        xSql = xSql & "     , ﾕｰｻﾞID"
        xSql = xSql & "     , 更新日付"
        xSql = xSql & "     , 消費税率_軽減"
        xSql = xSql & "     , 店舗伝票内税対象金額"
        xSql = xSql & "     , 店舗伝票内税対象金額_標準税率対象"
        xSql = xSql & "     , 店舗伝票内税対象金額_軽減税率対象"
        xSql = xSql & "     , 店舗伝票内税消費税金額_標準税率対象"
        xSql = xSql & "     , 店舗伝票内税消費税金額_軽減税率対象"
        xSql = xSql & "     , 伝票内税対象金額"
        xSql = xSql & "     , 伝票内税対象金額_標準税率対象"
        xSql = xSql & "     , 伝票内税対象金額_軽減税率対象"
        xSql = xSql & "     , 伝票内税消費税金額_標準税率対象"
        xSql = xSql & "     , 伝票内税消費税金額_軽減税率対象"
        xSql = xSql & "     , 伝票非課税対象金額"
        xSql = xSql & "     , 店舗伝票非課税対象金額"
        xSql = xSql & "     ) "
        xSql = xSql & "SELECT WS_入出荷予定伝票HF.企業CD"
        xSql = xSql & "     , WS_入出荷予定伝票HF.企業伝票番号"
        xSql = xSql & "     , 0 AS 配送ﾊﾟﾀｰﾝCD"
        xSql = xSql & "     , W_消費税計算_伝票単位HF.OUT_消費税率"
        xSql = xSql & "     , '' AS ﾋﾟｯｷﾝｸﾞ日"
        xSql = xSql & "     , W_消費税計算_伝票単位HF.OUT_伝票内税消費税金額"
        xSql = xSql & "     , W_消費税計算_伝票単位HF.OUT_店舗伝票内税消費税金額"
        xSql = xSql & "     , 0 AS 追加配送区分"
        xSql = xSql & "     , WS_入出荷予定伝票HF.ﾕｰｻﾞID"
        xSql = xSql & "     , WS_入出荷予定伝票HF.更新日付"
        xSql = xSql & "     , W_消費税計算_伝票単位HF.OUT_消費税率_軽減"
        xSql = xSql & "     , W_消費税計算_伝票単位HF.OUT_店舗伝票内税対象金額"
        xSql = xSql & "     , W_消費税計算_伝票単位HF.OUT_店舗伝票内税対象金額_標準税率対象"
        xSql = xSql & "     , W_消費税計算_伝票単位HF.OUT_店舗伝票内税対象金額_軽減税率対象"
        xSql = xSql & "     , W_消費税計算_伝票単位HF.OUT_店舗伝票内税消費税金額_標準税率対象"
        xSql = xSql & "     , W_消費税計算_伝票単位HF.OUT_店舗伝票内税消費税金額_軽減税率対象"
        xSql = xSql & "     , W_消費税計算_伝票単位HF.OUT_伝票内税対象金額"
        xSql = xSql & "     , W_消費税計算_伝票単位HF.OUT_伝票内税対象金額_標準税率対象"
        xSql = xSql & "     , W_消費税計算_伝票単位HF.OUT_伝票内税対象金額_軽減税率対象"
        xSql = xSql & "     , W_消費税計算_伝票単位HF.OUT_伝票内税消費税金額_標準税率対象"
        xSql = xSql & "     , W_消費税計算_伝票単位HF.OUT_伝票内税消費税金額_軽減税率対象"
        xSql = xSql & "     , W_消費税計算_伝票単位HF.OUT_伝票非課税対象金額"
        xSql = xSql & "     , W_消費税計算_伝票単位HF.OUT_店舗伝票非課税対象金額"
        xSql = xSql & "  FROM WS_入出荷予定伝票HF WITH(NOLOCK)"
        xSql = xSql & "  LEFT JOIN "
        xSql = xSql & "       W_消費税計算_伝票単位HF WITH(NOLOCK) "
        xSql = xSql & "    ON W_消費税計算_伝票単位HF.作成日時        = '" & xCreateDate & "'"
        xSql = xSql & "   AND W_消費税計算_伝票単位HF.AspitID         = '" & xAspitID & "'"
        xSql = xSql & "   AND W_消費税計算_伝票単位HF.IN_伝票種類区分 = 0"
        xSql = xSql & "   AND W_消費税計算_伝票単位HF.IN_企業CD       = WS_入出荷予定伝票HF.企業CD"
        xSql = xSql & "   AND W_消費税計算_伝票単位HF.IN_企業伝票番号 = WS_入出荷予定伝票HF.企業伝票番号"
        xSql = xSql & " WHERE WS_入出荷予定伝票HF.企業CD = " & xTbl(0, xIdx)
        xSql = xSql & "   AND WS_入出荷予定伝票HF.企業伝票番号 = " & xTbl(1, xIdx)
        adoConn.Execute xSql
        
        ' FTP業者は摘要文言に対応していないため「摘要CD」「摘要文言」は初期値を設定
        xSql = ""
        xSql = xSql & "INSERT INTO S_入出荷予定伝票MF"
        xSql = xSql & "     ( 企業CD"
        xSql = xSql & "     , 企業伝票番号"
        xSql = xSql & "     , 行番号"
        xSql = xSql & "     , 企業食材CD"
        xSql = xSql & "     , 業者食材CD "
        xSql = xSql & "     , 発注数量"
        xSql = xSql & "     , 出荷数量"
        xSql = xSql & "     , 仕入数量 "
        xSql = xSql & "     , 店舗仕入単価"
        xSql = xSql & "     , 店舗仕入金額"
        xSql = xSql & "     , 仕入単価"
        xSql = xSql & "     , 仕入金額 "
        xSql = xSql & "     , 摘要CD"
        xSql = xSql & "     , 摘要文言"
        xSql = xSql & "     , ﾕｰｻﾞID"
        xSql = xSql & "     , 更新日付 "
        xSql = xSql & "     , 消費税区分"
        xSql = xSql & "     , 消費税率区分"
        xSql = xSql & "     , 税抜単価"
        xSql = xSql & "     , 店舗税抜単価"
        xSql = xSql & "     , 単価消費税"
        xSql = xSql & "     , 店舗単価消費税"
        xSql = xSql & "     , 明細出荷確定ﾌﾗｸﾞ"
        xSql = xSql & "     ) "
        xSql = xSql & "SELECT WS_入出荷予定伝票MF.企業CD"
        xSql = xSql & "     , WS_入出荷予定伝票MF.企業伝票番号"
        xSql = xSql & "     , WS_入出荷予定伝票MF.行番号"
        xSql = xSql & "     , WS_入出荷予定伝票MF.企業食材CD"
        xSql = xSql & "     , WS_入出荷予定伝票MF.業者食材CD "
        xSql = xSql & "     , WS_入出荷予定伝票MF.発注数量"
        xSql = xSql & "     , WS_入出荷予定伝票MF.出荷数量"
        xSql = xSql & "     , WS_入出荷予定伝票MF.仕入数量 "
        xSql = xSql & "     , WS_入出荷予定伝票MF.店舗仕入単価"
        xSql = xSql & "     , W_消費税計算_伝票単位MF.OUT_店舗仕入金額"
        xSql = xSql & "     , WS_入出荷予定伝票MF.仕入単価"
        xSql = xSql & "     , W_消費税計算_伝票単位MF.OUT_仕入金額 "
        xSql = xSql & "     , 0"
        xSql = xSql & "     , ''"
        xSql = xSql & "     , WS_入出荷予定伝票MF.ﾕｰｻﾞID"
        xSql = xSql & "     , WS_入出荷予定伝票MF.更新日付 "
        xSql = xSql & "     , W_消費税計算_伝票単位MF.IN_消費税区分"
        xSql = xSql & "     , W_消費税計算_伝票単位MF.IN_消費税率区分"
        xSql = xSql & "     , W_消費税計算_伝票単位MF.OUT_税抜単価"
        xSql = xSql & "     , W_消費税計算_伝票単位MF.OUT_店舗税抜単価"
        xSql = xSql & "     , W_消費税計算_伝票単位MF.OUT_単価消費税"
        xSql = xSql & "     , W_消費税計算_伝票単位MF.OUT_店舗単価消費税"
        xSql = xSql & "     , 0 AS 明細出荷確定ﾌﾗｸﾞ "
        xSql = xSql & "  FROM WS_入出荷予定伝票MF WITH(NOLOCK)"
        xSql = xSql & "  LEFT JOIN "
        xSql = xSql & "       W_消費税計算_伝票単位MF WITH(NOLOCK) "
        xSql = xSql & "    ON W_消費税計算_伝票単位MF.作成日時        = '" & xCreateDate & "'"
        xSql = xSql & "   AND W_消費税計算_伝票単位MF.AspitID         = '" & xAspitID & "'"
        xSql = xSql & "   AND W_消費税計算_伝票単位MF.IN_伝票種類区分 = 0"
        xSql = xSql & "   AND W_消費税計算_伝票単位MF.IN_企業CD       = WS_入出荷予定伝票MF.企業CD"
        xSql = xSql & "   AND W_消費税計算_伝票単位MF.IN_企業伝票番号 = WS_入出荷予定伝票MF.企業伝票番号"
        xSql = xSql & "   AND W_消費税計算_伝票単位MF.IN_行番号       = WS_入出荷予定伝票MF.行番号"
        xSql = xSql & " WHERE WS_入出荷予定伝票MF.企業CD = " & xTbl(0, xIdx)
        xSql = xSql & "   AND WS_入出荷予定伝票MF.企業伝票番号 = " & xTbl(1, xIdx)
        adoConn.Execute xSql, xSyoriLine
        
        
        
        '-----------------------------------------
        ' TMP_入出荷予定伝票_FTP連携登録
        '-----------------------------------------
        'SQL発行 FTP業者は摘要文言に対応していないため「摘要設定」は「0」固定
        xSql = ""
        xSql = xSql & "INSERT INTO TMP_入出荷予定伝票_FTP連携HF"
        xSql = xSql & "     ( 企業CD"
        xSql = xSql & "     , 企業伝票番号"
        xSql = xSql & "     , 元企業伝票番号"
        xSql = xSql & "     , 仕入先伝票番号"
        xSql = xSql & "     , 店舗CD"
        xSql = xSql & "     , 部門CD "
        xSql = xSql & "     , 仕入先CD"
        xSql = xSql & "     , 仕入先営業所CD"
        xSql = xSql & "     , 科目CD"
        xSql = xSql & "     , 発注日"
        xSql = xSql & "     , 仕入日"
        xSql = xSql & "     , 精算仕入日"
        xSql = xSql & "     , 検品区分"
        xSql = xSql & "     , 伝票区分"
        xSql = xSql & "     , 支払区分"
        xSql = xSql & "     , 出荷確定ﾌﾗｸﾞ"
        xSql = xSql & "     , 出荷修正ﾌﾗｸﾞ"
        xSql = xSql & "     , 検品ﾌﾗｸﾞ"
        xSql = xSql & "     , 明細件数"
        xSql = xSql & "     , 店舗伝票合計金額"
        xSql = xSql & "     , 店舗伝票外税対象金額"
        xSql = xSql & "     , 店舗伝票外税消費税金額 "
        xSql = xSql & "     , 伝票合計金額"
        xSql = xSql & "     , 伝票外税対象金額"
        xSql = xSql & "     , 伝票外税消費税金額 "
        xSql = xSql & "     , 伝票発行区分"
        xSql = xSql & "     , 検品日時"
        xSql = xSql & "     , 更新ﾌﾗｸﾞ"
        xSql = xSql & "     , 摘要設定"
        xSql = xSql & "     , ﾕｰｻﾞID"
        xSql = xSql & "     , 更新日付"
        xSql = xSql & "     ) "
        xSql = xSql & "SELECT WS_入出荷予定伝票HF.企業CD"
        xSql = xSql & "     , WS_入出荷予定伝票HF.企業伝票番号"
        xSql = xSql & "     , WS_入出荷予定伝票HF.元企業伝票番号"
        xSql = xSql & "     , WS_入出荷予定伝票HF.仕入先伝票番号"
        xSql = xSql & "     , WS_入出荷予定伝票HF.店舗CD"
        xSql = xSql & "     , WS_入出荷予定伝票HF.部門CD "
        xSql = xSql & "     , WS_入出荷予定伝票HF.仕入先CD"
        xSql = xSql & "     , WS_入出荷予定伝票HF.仕入先営業所CD"
        xSql = xSql & "     , WS_入出荷予定伝票HF.科目CD"
        xSql = xSql & "     , WS_入出荷予定伝票HF.発注日"
        xSql = xSql & "     , WS_入出荷予定伝票HF.仕入日"
        xSql = xSql & "     , WS_入出荷予定伝票HF.精算仕入日 "
        xSql = xSql & "     , WS_入出荷予定伝票HF.検品区分"
        xSql = xSql & "     , WS_入出荷予定伝票HF.伝票区分"
        xSql = xSql & "     , WS_入出荷予定伝票HF.支払区分"
        xSql = xSql & "     , WS_入出荷予定伝票HF.出荷確定ﾌﾗｸﾞ"
        xSql = xSql & "     , WS_入出荷予定伝票HF.出荷修正ﾌﾗｸﾞ"
        xSql = xSql & "     , WS_入出荷予定伝票HF.検品ﾌﾗｸﾞ"
        xSql = xSql & "     , WS_入出荷予定伝票HF.明細件数 "
        xSql = xSql & "     , W_消費税計算_伝票単位HF.OUT_店舗伝票合計金額"
        xSql = xSql & "     , W_消費税計算_伝票単位HF.OUT_店舗伝票外税対象金額"
        xSql = xSql & "     , W_消費税計算_伝票単位HF.OUT_店舗伝票外税消費税金額 "
        xSql = xSql & "     , W_消費税計算_伝票単位HF.OUT_伝票合計金額"
        xSql = xSql & "     , W_消費税計算_伝票単位HF.OUT_伝票外税対象金額"
        xSql = xSql & "     , W_消費税計算_伝票単位HF.OUT_伝票外税消費税金額 "
        xSql = xSql & "     , WS_入出荷予定伝票HF.伝票発行区分"
        xSql = xSql & "     , WS_入出荷予定伝票HF.検品日時"
        xSql = xSql & "     , WS_入出荷予定伝票HF.更新ﾌﾗｸﾞ"
        xSql = xSql & "     , 0"
        xSql = xSql & "     , WS_入出荷予定伝票HF.ﾕｰｻﾞID"
        xSql = xSql & "     , WS_入出荷予定伝票HF.更新日付 "
        xSql = xSql & "  FROM WS_入出荷予定伝票HF WITH(NOLOCK)"
        xSql = xSql & "  LEFT JOIN "
        xSql = xSql & "       W_消費税計算_伝票単位HF WITH(NOLOCK) "
        xSql = xSql & "    ON W_消費税計算_伝票単位HF.作成日時        = '" & xCreateDate & "'"
        xSql = xSql & "   AND W_消費税計算_伝票単位HF.AspitID         = '" & xAspitID & "'"
        xSql = xSql & "   AND W_消費税計算_伝票単位HF.IN_伝票種類区分 = 0"
        xSql = xSql & "   AND W_消費税計算_伝票単位HF.IN_企業CD       = WS_入出荷予定伝票HF.企業CD"
        xSql = xSql & "   AND W_消費税計算_伝票単位HF.IN_企業伝票番号 = WS_入出荷予定伝票HF.企業伝票番号"
        xSql = xSql & " WHERE WS_入出荷予定伝票HF.企業CD = " & xTbl(0, xIdx)
        xSql = xSql & "   AND WS_入出荷予定伝票HF.企業伝票番号 = " & xTbl(1, xIdx)

        adoConn.Execute xSql
        
        ' FTP業者は摘要文言に対応していないため「摘要CD」「摘要文言」は初期値を設定
        xSql = ""
        xSql = xSql & "INSERT INTO TMP_入出荷予定伝票_FTP連携MF"
        xSql = xSql & "     ( 企業CD"
        xSql = xSql & "     , 企業伝票番号"
        xSql = xSql & "     , 行番号"
        xSql = xSql & "     , 企業食材CD"
        xSql = xSql & "     , 業者食材CD"
        xSql = xSql & "     , 発注数量"
        xSql = xSql & "     , 発注単位"
        xSql = xSql & "     , 出荷数量"
        xSql = xSql & "     , 仕入数量"
        xSql = xSql & "     , 店舗仕入単価"
        xSql = xSql & "     , 店舗仕入金額"
        xSql = xSql & "     , 仕入単価"
        xSql = xSql & "     , 仕入金額"
        xSql = xSql & "     , 摘要CD"
        xSql = xSql & "     , 摘要文言"
        xSql = xSql & "     , ﾕｰｻﾞID"
        xSql = xSql & "     , 更新日付"
        xSql = xSql & "     ) "
        xSql = xSql & "SELECT MF.企業CD"
        xSql = xSql & "     , MF.企業伝票番号"
        xSql = xSql & "     , MF.行番号"
        xSql = xSql & "     , MF.企業食材CD"
        xSql = xSql & "     , MF.業者食材CD"
        xSql = xSql & "     , MF.発注数量"
        xSql = xSql & "     , M_業者企業食材.発注単位"
        xSql = xSql & "     , MF.出荷数量"
        xSql = xSql & "     , MF.仕入数量"
        xSql = xSql & "     , MF.店舗仕入単価"
        xSql = xSql & "     , W_消費税計算_伝票単位MF.OUT_店舗仕入金額"
        xSql = xSql & "     , MF.仕入単価"
        xSql = xSql & "     , W_消費税計算_伝票単位MF.OUT_仕入金額"
        xSql = xSql & "     , 0"
        xSql = xSql & "     , ''"
        xSql = xSql & "     , MF.ﾕｰｻﾞID"
        xSql = xSql & "     , MF.更新日付 "
        xSql = xSql & "  FROM WS_入出荷予定伝票MF MF "
        xSql = xSql & "  LEFT JOIN WS_入出荷予定伝票HF HF "
        xSql = xSql & "    ON MF.企業CD = HF.企業CD "
        xSql = xSql & "   AND MF.企業伝票番号 = HF.企業伝票番号 "
        xSql = xSql & "  LEFT JOIN M_業者企業食材 WITH(NOLOCK)"
        xSql = xSql & "    ON MF.企業CD = M_業者企業食材.企業CD "
        xSql = xSql & "   AND HF.仕入先CD = M_業者企業食材.業者CD "
        xSql = xSql & "   AND MF.企業食材CD = M_業者企業食材.企業食材CD "
        xSql = xSql & "   AND MF.業者食材CD = M_業者企業食材.業者食材CD "
        xSql = xSql & "  LEFT JOIN "
        xSql = xSql & "       W_消費税計算_伝票単位MF WITH(NOLOCK) "
        xSql = xSql & "    ON W_消費税計算_伝票単位MF.作成日時        = '" & xCreateDate & "'"
        xSql = xSql & "   AND W_消費税計算_伝票単位MF.AspitID         = '" & xAspitID & "'"
        xSql = xSql & "   AND W_消費税計算_伝票単位MF.IN_伝票種類区分 = 0"
        xSql = xSql & "   AND W_消費税計算_伝票単位MF.IN_企業CD       = MF.企業CD"
        xSql = xSql & "   AND W_消費税計算_伝票単位MF.IN_企業伝票番号 = MF.企業伝票番号"
        xSql = xSql & "   AND W_消費税計算_伝票単位MF.IN_行番号       = MF.行番号"
        xSql = xSql & " WHERE MF.企業CD = " & xTbl(0, xIdx)
        xSql = xSql & "   AND MF.企業伝票番号 = " & xTbl(1, xIdx)

        adoConn.Execute xSql
        
        Select Case CInt(xTbl(4, xIdx))
        Case 2, 4 'HTML
            If xWkShiire <> CLng(xTbl(2, xIdx)) Then
                If Not (afShimeH(xWkShiire)) Then
                    adoConn.RollbackTrans
                    Exit Function
                End If
            End If
            
            If xWkShiire <> CLng(xTbl(2, xIdx)) Or xWkTenpo <> CLng(xTbl(6, xIdx)) Then
                If Not (afShimeD(xWkTenpo, xWkShiire, xMeisaiCnt, xDenpCnt)) Then
                    adoConn.RollbackTrans
                    Exit Function
                End If
                xMeisaiCnt = 0
                xDenpCnt = 0
            End If
            
            'ﾌｧｲﾙ作成無し
            Select Case CInt(xWkKbn)
            Case 0, 1
                If agOpen = False Then
                    If Not (afFClose) Then
                        adoConn.RollbackTrans
                        Exit Function
                    End If
                End If
            Case 3
                If agOpen = False Then
                    If Not (afFCloseCSV) Then
                        adoConn.RollbackTrans
                        Exit Function
                    End If
                End If
            Case Else
            End Select
            aglngUpdCnt = aglngUpdCnt + xDenpUpCnt
            xDenpUpCnt = 0
            adoConn.CommitTrans     'ｺﾐｯﾄ
            adoConn.BeginTrans      'ﾄﾗﾝｻﾞｸｼｮﾝ開始
        Case Else
            xSql = ""
            xSql = xSql & "SELECT 行番号"
            xSql = xSql & "     , WS_入出荷予定伝票MF.企業食材CD"
            xSql = xSql & "     , WS_入出荷予定伝票MF.業者食材CD"
            xSql = xSql & "     , WS_入出荷予定伝票MF.発注数量"
            xSql = xSql & "     , WS_入出荷予定伝票MF.仕入数量"
            xSql = xSql & "     , WS_入出荷予定伝票MF.仕入単価"
            xSql = xSql & "     , W_消費税計算_伝票単位MF.OUT_仕入金額"
            xSql = xSql & "     , M_業者企業食材.企業食材名称"
            xSql = xSql & "     , M_業者企業食材.規格"
            xSql = xSql & "     , M_業者企業食材.発注入数"
            xSql = xSql & "     , M_業者企業食材.発注単位"
            xSql = xSql & "     , M_単位.単位名称"
            xSql = xSql & "  FROM WS_入出荷予定伝票MF"
            xSql = xSql & "  LEFT JOIN"
            xSql = xSql & "       WS_入出荷予定伝票HF "
            xSql = xSql & "    ON WS_入出荷予定伝票MF.企業CD = WS_入出荷予定伝票HF.企業CD "
            xSql = xSql & "   AND WS_入出荷予定伝票MF.企業伝票番号 = WS_入出荷予定伝票HF.企業伝票番号 "
            xSql = xSql & "  LEFT JOIN"
            xSql = xSql & "       M_業者企業食材 "
            xSql = xSql & "    ON WS_入出荷予定伝票MF.企業CD = M_業者企業食材.企業CD "
            xSql = xSql & "   AND WS_入出荷予定伝票HF.仕入先CD = M_業者企業食材.業者CD "
            xSql = xSql & "   AND WS_入出荷予定伝票MF.企業食材CD = M_業者企業食材.企業食材CD "
            xSql = xSql & "   AND WS_入出荷予定伝票MF.業者食材CD = M_業者企業食材.業者食材CD "
            xSql = xSql & "  LEFT JOIN"
            xSql = xSql & "       M_単位 "
            xSql = xSql & "    ON M_業者企業食材.発注単位 = M_単位.単位CD "
            xSql = xSql & "  LEFT JOIN "
            xSql = xSql & "       W_消費税計算_伝票単位MF WITH(NOLOCK) "
            xSql = xSql & "    ON W_消費税計算_伝票単位MF.作成日時        = '" & xCreateDate & "'"
            xSql = xSql & "   AND W_消費税計算_伝票単位MF.AspitID         = '" & xAspitID & "'"
            xSql = xSql & "   AND W_消費税計算_伝票単位MF.IN_伝票種類区分 = 0"
            xSql = xSql & "   AND W_消費税計算_伝票単位MF.IN_企業CD       = WS_入出荷予定伝票MF.企業CD"
            xSql = xSql & "   AND W_消費税計算_伝票単位MF.IN_企業伝票番号 = WS_入出荷予定伝票MF.企業伝票番号"
            xSql = xSql & "   AND W_消費税計算_伝票単位MF.IN_行番号       = WS_入出荷予定伝票MF.行番号"
            xSql = xSql & " WHERE WS_入出荷予定伝票MF.企業CD = " & xTbl(0, xIdx)
            xSql = xSql & "   AND WS_入出荷予定伝票MF.企業伝票番号 = " & xTbl(1, xIdx)
            xSql = xSql & " ORDER BY 行番号"

            xResult = cDaoSel2Mem(xSql, xDenp())
            Select Case xResult
            Case SQL_DATA_NONE, SQL_NG
                Call asErrorSet(dbErrDescription)
                Call csPutLog("afWkToDB", CStr(dbErrDescription), "Err_gnp030")
                adoConn.RollbackTrans
                Exit Function
            End Select
            
            If xWkShiire <> CLng(xTbl(2, xIdx)) Then
                If Not (afShimeH(xWkShiire)) Then
                    adoConn.RollbackTrans
                    Exit Function
                End If
            End If
            
            If xWkShiire <> CLng(xTbl(2, xIdx)) Or xWkTenpo <> CLng(xTbl(6, xIdx)) Then
                If Not (afShimeD(xWkTenpo, xWkShiire, xMeisaiCnt, xDenpCnt)) Then
                    adoConn.RollbackTrans
                    Exit Function
                End If
                xMeisaiCnt = 0
                xDenpCnt = 0
            End If
                    
            If xWkPath <> xTbl(5, xIdx) Or xWkKbn <> CInt(xTbl(4, xIdx)) Then
                Select Case CInt(xWkKbn)
                Case 0, 1
                    If agOpen = False Then
                        If Not (afFClose) Then
                            adoConn.RollbackTrans
                            Exit Function
                        End If
                    End If
                Case 3
                    If agOpen = False Then
                        If Not (afFCloseCSV) Then
                            adoConn.RollbackTrans
                            Exit Function
                        End If
                    End If
                Case Else
                End Select
                aglngUpdCnt = aglngUpdCnt + xDenpUpCnt
                xDenpUpCnt = 0
                adoConn.CommitTrans     'ｺﾐｯﾄ
                adoConn.BeginTrans      'ﾄﾗﾝｻﾞｸｼｮﾝ開始
            End If
                    
            'ﾌｧｲﾙ作成用値ｾｯﾄ(ﾍｯﾀﾞ情報)
            apDenpyoNo = xTbl(1, xIdx)
            apHKigyoCd = xTbl(0, xIdx)
            apTenpoCd = xTbl(6, xIdx)
            apBumonCd = xTbl(7, xIdx)
            apDenpyoKubun = xTbl(8, xIdx)
            apHacchuDay = Format(xTbl(9, xIdx), "yyyymmdd")
            apNouhinDay = Format(xTbl(10, xIdx), "yyyymmdd")
            apJKigyoCd = xTbl(2, xIdx)
            apJEigyoCd = xTbl(3, xIdx)
            apKigyoNm = xTbl(14, xIdx)
            apTenpoNm = xTbl(13, xIdx)
            apJKigyoNm = xTbl(15, xIdx)
            apJEigyoNm = xTbl(16, xIdx)
            apHFax = xTbl(11, xIdx)
            apTFax = xTbl(12, xIdx)
            apKamokuCd = xTbl(17, xIdx)
            For xCnt = 0 To UBound(xDenp, 2)
                apDenpyoNoM(xCnt + 1) = apDenpyoNo
                apKigyoSCd(xCnt + 1) = xDenp(1, xCnt)
                apShiireSCd(xCnt + 1) = xDenp(2, xCnt)
                apTanisu(xCnt + 1) = xDenp(9, xCnt)
                apLotsu(xCnt + 1) = xDenp(3, xCnt)
                apTani(xCnt + 1) = xDenp(11, xCnt)
                apFugou(xCnt + 1) = IIf(xDenp(4, xCnt) < 0, "-", " ")
                apSuryo(xCnt + 1) = Abs(xDenp(4, xCnt))
                apGentanka(xCnt + 1) = xDenp(5, xCnt)
                apGenkaFugou(xCnt + 1) = IIf(xDenp(6, xCnt) < 0, "-", " ")
                apGenkaKin(xCnt + 1) = Abs(xDenp(6, xCnt))
                apKigyoSNm(xCnt + 1) = xDenp(7, xCnt)
                apKikaku(xCnt + 1) = xDenp(8, xCnt)
            Next
            
            For xCnt = xCnt To 5
                apDenpyoNoM(xCnt + 1) = ""
            Next
            
            If CInt(xTbl(4, xIdx)) = 3 Then
                If agOpen = True Then
                    If Not (afFOpenCSV) Then
                        adoConn.RollbackTrans
                        Exit Function
                    End If
                End If
                If Not (afJyutyu_Csv) Then
                    adoConn.RollbackTrans
                    Exit Function
                End If
            Else
                If agOpen = True Then
                    If Not (afFOpen(xTbl(5, xIdx))) Then
                        adoConn.RollbackTrans
                        Exit Function
                    End If
                End If
                If Not (afJyutyu_Dat) Then
                    adoConn.RollbackTrans
                    Exit Function
                End If
            End If
        
        End Select
        
         'SQL発行
        xSql = " DELETE FROM WS_入出荷予定伝票HF " & _
               " WHERE 企業CD = " & xTbl(0, xIdx) & _
               "   AND 企業伝票番号 = " & xTbl(1, xIdx)
        adoConn.Execute xSql
        
        xSql = " DELETE FROM WS_入出荷予定伝票MF " & _
               " WHERE 企業CD = " & xTbl(0, xIdx) & _
               "   AND 企業伝票番号 = " & xTbl(1, xIdx)
        adoConn.Execute xSql
      
        xWkPath = xTbl(5, xIdx)
        xWkKbn = CInt(xTbl(4, xIdx))
        xWkTenpo = CLng(xTbl(6, xIdx))
        xWkShiire = CLng(xTbl(2, xIdx))
        xDenpUpCnt = xDenpUpCnt + 1
        xDenpCnt = xDenpCnt + 1
        xMeisaiCnt = xMeisaiCnt + xSyoriLine
    Next
    
    If Not (afShimeH(xWkShiire)) Then
        adoConn.RollbackTrans
        Exit Function
    End If

    If Not (afShimeD(xWkTenpo, xWkShiire, xMeisaiCnt, xDenpCnt)) Then
        adoConn.RollbackTrans
        Exit Function
    End If
    
    Select Case xWkKbn
    Case 0, 1
        If agOpen = False Then
            If Not (afFClose) Then
                adoConn.RollbackTrans
                Exit Function
            End If
        End If
    Case 3
        If agOpen = False Then
            If Not (afFCloseCSV) Then
                adoConn.RollbackTrans
                Exit Function
            End If
        End If
    Case Else
    End Select
        
    aglngUpdCnt = aglngUpdCnt + xDenpUpCnt
    
    adoConn.CommitTrans     'ｺﾐｯﾄ
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afWkToDB", "WK→DB(" & aglngUpdCnt & ")件", "gnp030", CInt(agLogFlg))
    
    afWkToDB = True
  
Exit Function

Error_Handler:

    'エラー
    dbErrNumber = Err.Number
    dbErrDescription = Err.Description
    adoConn.RollbackTrans
    On Error GoTo 0
    Call asErrorSet(dbErrDescription)
'    Call asErrorLog_text(17, "afWkToDB:" & apDenpyoNo & " ERR:(" & dbErrNumber & ") DESCRIPTION:" & dbErrDescription, "Err_Gnp030")
    Call csPutLog("afWkToDB", CStr(dbErrDescription), "Err_gnp030")

End Function


Function afExecutePWTaxCalcDenpyoUnit(ByVal vCreateDateTime As String, ByVal vAspitID As String) As Boolean
'*******************************************************************************
'* 関数名    : Function afExecutePWTaxCalcDenpyoUnit
'* 処理概要  : ﾌﾟﾛｼｰｼﾞｬ[PW_消費税計算_伝票単位]を起動
'* 引数      : vCreateDateTime  : 作成日時
'*           : vAspitID         : AspitID
'* 戻り値    : True:正常 False:異常
'* 更新履歴  : 19.9.4 新規作成 by 藤本
'*******************************************************************************
Dim xObjCommand As Variant 'ｺﾏﾝﾄﾞ
Dim xErrCd      As Integer 'ｴﾗｰCD

On Error GoTo Error_Handler

    afExecutePWTaxCalcDenpyoUnit = False

    'ｵﾌﾞｼﾞｪｸﾄ生成
    Set xObjCommand = CreateObject("ADODB.Command")
    
    'PB_勤怠ｻﾌﾞ更新
    With xObjCommand
        'ｺﾈｸﾄ
        Set .ActiveConnection = adoConn
        'TimeOut時間の設定
        .CommandTimeout = TIME_OUT
        'ｺﾏﾝﾄﾞﾀｲﾌﾟをｽﾄｱﾄﾞに設定
        .CommandType = 4
        'ｽﾄｱﾄﾞ名設定
        .CommandText = "PW_消費税計算_伝票単位"
        'ﾊﾟﾗﾒｰﾀ設定
        .Parameters.Append .CreateParameter("Return_Value", adInteger, 4)                   '結果戻り値
        .Parameters.Append .CreateParameter("CreateDateTime", adVarChar, adParamInput, 19, vCreateDateTime)  '作成日時
        .Parameters.Append .CreateParameter("AspitID", adVarChar, adParamInput, 60, vAspitID)     'AspitID
        
        '実行
        .Execute
    End With
        
    'ｴﾗｰｺｰﾄﾞｾｯﾄ
    xErrCd = xObjCommand.Parameters("Return_Value").Value

    'ｴﾗｰﾁｪｯｸ
    If xErrCd <> 0 Then
        Call csPutLog("afExecuteProcedure", "ﾌﾟﾛｼｰｼﾞｬ[PW_消費税計算_伝票単位]の起動に失敗しました【作成日時】:" & vCreateDateTime & "【AspitID】:" & vAspitID, "Err_gnp040")
        Exit Function
    End If

    afExecutePWTaxCalcDenpyoUnit = True
    
    Exit Function

Error_Handler:
    Call asErrorSet(dbErrDescription)
    Call csPutLog("afExecuteProcedure", "異常終了 : " & Err.Description, "Err_gnp040")
End Function


Private Function afNyuSyuka() As Boolean
'************************************************************************
'*  関数名　　: Private Function afNyuSyuka() As Boolean
'*  版数　　　: 001
'*  機能概要　: WS_入出荷予定伝票HF／MF登録
'*  引数　　　: なし
'*  戻り値　　: True:成功        false:失敗
'*  備考　　　:
'*  更新履歴　: 2002/11/20 Ver 001 版数を001とする  by 不老
'*  更新履歴　: Rev 14.7.24 業者食材CDTrim対応  by tamura
'*  更新履歴  : Rev 23.5.16 V2A9-488トーホー様買掛システム（1次フェーズ） by 徳永
'************************************************************************
Dim xRet  As Integer
Dim xTbl() As String
Dim xIdx As Long
Dim xStr As String
Dim xSuryo As Currency
Dim xGentanka As Currency
Dim xGenkaKin As Currency
Dim xGoukeiKin As Currency
Dim xTaisyoKin As Currency
Dim xZeikin As Currency
Dim xZeiRitu As Currency
Dim xShiireCd As Long
Dim xTankaFrom As String
Dim xTenOldBaika As Currency
Dim xTenNewBaika As Currency
Dim xIrisu As Currency
Dim xNewShiireCd As Long
Dim xNewTankaFrom As String
Dim xNewTenOldBaika As Currency
Dim xNewTenNewBaika As Currency
Dim xNewIrisu As Currency
Dim xTenTan As Currency
Dim xTenIri As Currency
Dim xTenKin As Currency
Dim xTenGoukeiKin As Currency
Dim xTenTaisyoKin As Currency
Dim xTenZeikin As Currency

On Error GoTo Error_Handler

    '初期化
    afNyuSyuka = False
    xStr = Format(Now, "yyyy/mm/dd hh:nn:ss")
    apMSu = 0
    xGoukeiKin = 0
    xTaisyoKin = 0
    xZeikin = 0
    
    adoConn.BeginTrans
    
    '仕入先ブレイク時、端数処理区分の取得
    If agKey1 <> Format(apJKigyoCd, "00000000") Then
        dbSQL = "SELECT 合計端数桁数, 合計端数処理区分, 消費税端数桁数, 消費税端数処理区分 " & _
                " FROM M_企業仕入先 " & _
                " WHERE 企業CD = " & apHKigyoCd & " AND 仕入先CD = " & apJKigyoCd
        xRet = cDaoSel2Mem(dbSQL, xTbl())
        Select Case xRet
            Case SQL_SUCCESS
                apHasuKeta = CInt(xTbl(0, 0))                 '合計端数桁数
                apHasuSyori = CInt(xTbl(1, 0))                '合計端数処理区分
                apZeiHasuKeta = CInt(xTbl(2, 0))              '消費税端数桁数
                apZeiHasuSyori = CInt(xTbl(3, 0))             '消費税端数処理区分
            Case SQL_DATA_NONE
                GoTo Error_Handler
            Case SQL_NG
                GoTo Error_Handler
        End Select
    End If
    
    '明細件数分繰り返し
    For xIdx = 1 To 6
        If apDenpyoNoM(xIdx) <> "" Then
            
            '発注数量・出荷数量・仕入数量・仕入単価・仕入金額 編集
            xSuryo = apSuryo(xIdx)
            xGentanka = apGentanka(xIdx)
            xGenkaKin = apGenkaKin(xIdx)
            If apFugou(xIdx) = "-" Then
                xSuryo = xSuryo * -1
            End If
            If apGenkaFugou(xIdx) = "-" Then
                xGenkaKin = xGenkaKin * -1
            End If
                        
            '店舗仕入単価・店舗仕入金額 編集(TEXTより)
            xTenTan = xGentanka
            xTenKin = xGenkaKin
            
            'WS_入出荷予定伝票MF追加
            dbSQL = "Insert Into WS_入出荷予定伝票MF " & _
                    "(企業CD, 企業伝票番号, 行番号, 企業食材CD, 業者食材CD, " & _
                    " 発注数量, 出荷数量, 仕入数量, 店舗仕入単価, 店舗仕入金額, 仕入単価, 仕入金額, " & _
                    " ﾕｰｻﾞID, 更新日付) " & _
                    "Values(" & _
                    apHKigyoCd & "," & apDenpyoNo & "," & xIdx & ",'" & apKigyoSCd(xIdx) & "','" & Trim(apShiireSCd(xIdx)) & "'," & _
                    xSuryo & "," & xSuryo & ", " & xSuryo & "," & xTenTan & "," & xTenKin & "," & xGentanka & "," & xGenkaKin & "," & _
                    "'GNP030','" & xStr & "')"
            adoConn.Execute dbSQL
            apMSu = apMSu + 1
            
            '合計金額・外税対象金額　加算
            xTenGoukeiKin = xTenGoukeiKin + xTenKin
            If apZeiKubun(xIdx) = 0 Then
                xTenTaisyoKin = xTenTaisyoKin + xTenKin
            End If
            xGoukeiKin = xGoukeiKin + xGenkaKin
            If apZeiKubun(xIdx) = 0 Then
                xTaisyoKin = xTaisyoKin + xGenkaKin
            End If
        End If
    Next xIdx
    
    'WS_入出荷予定伝票HF追加
    xTenGoukeiKin = asKetaSyori(xTenGoukeiKin, apHasuKeta, apHasuSyori)
    xTenTaisyoKin = asKetaSyori(xTenTaisyoKin, apHasuKeta, apHasuSyori)
    xGoukeiKin = asKetaSyori(xGoukeiKin, apHasuKeta, apHasuSyori)
    xTaisyoKin = asKetaSyori(xTaisyoKin, apHasuKeta, apHasuSyori)
    If Replace(agCtrlData(5, 0), "/", "") > apNouhinDay Then
        xZeiRitu = agCtrlData(4, 0)    '税率ｾｯﾄ(旧)
    Else
        xZeiRitu = agCtrlData(3, 0)    '税率ｾｯﾄ(新)
    End If
    If xZeiRitu = 0 Then
        xZeikin = 0
    Else
        xTenZeikin = asKetaSyori(xTenTaisyoKin * xZeiRitu / 100, apZeiHasuKeta, apZeiHasuSyori)
        xZeikin = asKetaSyori(xTaisyoKin * xZeiRitu / 100, apZeiHasuKeta, apZeiHasuSyori)
    End If
    dbSQL = "Insert Into WS_入出荷予定伝票HF " & _
            "(企業CD, 企業伝票番号, 元企業伝票番号, 仕入先伝票番号, 店舗CD, 部門CD, " & _
            " 仕入先CD, 仕入先営業所CD, 科目CD, " & _
            " 発注日, " & _
            " 仕入日, " & _
            " 精算仕入日, " & _
            " 検品区分, 伝票区分, 支払区分, 出荷確定ﾌﾗｸﾞ, 出荷修正ﾌﾗｸﾞ, 検品ﾌﾗｸﾞ, 明細件数, " & _
            " 店舗伝票合計金額, 店舗伝票外税対象金額, 店舗伝票外税消費税金額, " & _
            " 伝票合計金額, 伝票外税対象金額, 伝票外税消費税金額, " & _
            " 検品日時, 更新ﾌﾗｸﾞ, ﾕｰｻﾞID, 更新日付) " & _
            "Values(" & _
            apHKigyoCd & "," & apDenpyoNo & ",0,0," & apTenpoCd & "," & apBumonCd & "," & _
            apJKigyoCd & "," & apJEigyoCd & ", " & apKamoku(1) & "," & _
            "'" & Mid(apHacchuDay, 1, 4) & "/" & Mid(apHacchuDay, 5, 2) & "/" & Mid(apHacchuDay, 7, 2) & "'," & _
            "'" & Mid(apNouhinDay, 1, 4) & "/" & Mid(apNouhinDay, 5, 2) & "/" & Mid(apNouhinDay, 7, 2) & "'," & _
            "'" & Mid(apNouhinDay, 1, 4) & "/" & Mid(apNouhinDay, 5, 2) & "/" & Mid(apNouhinDay, 7, 2) & "'," & _
            apJidouKenpin & ",0,0,0,0,0," & apMSu & "," & _
            xTenGoukeiKin & "," & xTenTaisyoKin & ", " & xTenZeikin & "," & _
            xGoukeiKin & "," & xTaisyoKin & ", " & xZeikin & "," & _
            "'',0,'GNP030','" & xStr & "')"
    adoConn.Execute dbSQL
    
    '--------------------------------------------------------------
    'S_ﾄｰﾎｰ発注NO伝票関連　登録／更新／削除
    '--------------------------------------------------------------
    
    'S_ﾄｰﾎｰ発注NO伝票関連 削除処理
    If IsNull(apHattyuNo) Then
        dbSQL = ""
        dbSQL = dbSQL & " DELETE FROM [S_ﾄｰﾎｰ発注NO伝票関連]"
        dbSQL = dbSQL & " WHERE [企業CD]   = " & apHKigyoCd
        dbSQL = dbSQL & "   AND [企業伝票番号] = " & apDenpyoNo
        adoConn.Execute dbSQL
    Else
        'S_ﾄｰﾎｰ発注NO伝票関連 登録／更新処理
        dbSQL = ""
        dbSQL = dbSQL & " MERGE [S_ﾄｰﾎｰ発注NO伝票関連] "
        dbSQL = dbSQL & " USING (SELECT " & apHKigyoCd & " AS 企業CD"
        dbSQL = dbSQL & "             , " & apDenpyoNo & " AS 企業伝票番号"
        dbSQL = dbSQL & "             , " & apHattyuNo & " AS 発注NO"
        dbSQL = dbSQL & "       ) AS TOHOHACHUNO"
        dbSQL = dbSQL & "    ON TOHOHACHUNO.[企業CD]      = [S_ﾄｰﾎｰ発注NO伝票関連].[企業CD]"
        dbSQL = dbSQL & "   AND TOHOHACHUNO.[企業伝票番号] = [S_ﾄｰﾎｰ発注NO伝票関連].[企業伝票番号]"
        dbSQL = dbSQL & "  WHEN MATCHED THEN "
        dbSQL = dbSQL & "UPDATE "
        dbSQL = dbSQL & "   SET 発注NO       = TOHOHACHUNO.[発注NO]"
        dbSQL = dbSQL & "  WHEN NOT MATCHED THEN "
        dbSQL = dbSQL & "INSERT "
        dbSQL = dbSQL & "     ( 企業CD"
        dbSQL = dbSQL & "     , 企業伝票番号"
        dbSQL = dbSQL & "     , 発注NO"
        dbSQL = dbSQL & ") VALUES"
        dbSQL = dbSQL & "     (TOHOHACHUNO.[企業CD]"
        dbSQL = dbSQL & "     ,TOHOHACHUNO.[企業伝票番号]"
        dbSQL = dbSQL & "     ,TOHOHACHUNO.[発注NO]"
        dbSQL = dbSQL & ");"
        
        'SQL実行
        adoConn.Execute dbSQL
    End If

    adoConn.CommitTrans
    
    '戻り値設定
    afNyuSyuka = True
    
    Exit Function

Error_Handler:
    
    adoConn.RollbackTrans
    'エラー
    dbErrNumber = Err.Number
    dbErrDescription = Err.Description
    On Error GoTo 0
    Call asErrorSet(dbErrDescription)
       
'    Call asErrorLog_text(18, "afNyuSyuka:" & apDenpyoNo & " ERR:(" & dbErrNumber & ") DESCRIPTION:" & dbErrDescription, "Err_Gnp030")
    Call csPutLog("afNyuSyuka", "企業(" & apHKigyoCd & ") 伝票番号(" & apDenpyoNo & ")  " & CStr(dbErrDescription), "Err_gnp030")

End Function

Private Function afJyutyu_Dat() As Boolean
'************************************************************************
'*  関数名　　: Private Function afJyutyu_Dat() As Boolean
'*  版数　　　: 001
'*  機能概要　: 受注データ(syorityu.dat)作成
'*  引数　　　: なし
'*  戻り値　　: True:成功        false:失敗
'*  備考　　　:
'*  更新履歴　: 2002/11/21 Ver 001 版数を001とする  by 不老
'************************************************************************
Dim xFLength As Long
Dim xFMT_H As Txt_Head
Dim xFMT_HOP As Txt_HeadOp
Dim xFMT_M As Txt_Meisai
Dim xFMT_MOP As Txt_MeisaiOp
Dim xIdx As Long
Dim xRet As Boolean

On Error GoTo Error_Handler

    '初期化
    afJyutyu_Dat = False
        
    '受注データ(syorityu.dat)受注伝票ヘッダ登録
    xFMT_H.Kubun = "H"
    xFMT_H.Syubetu = "01"
    xFMT_H.DenpyoNo = Format(apDenpyoNo, "00000000")
    xFMT_H.HKigyoCd = Format(apHKigyoCd, "00000000")
    xFMT_H.TenpoCd = Format(apTenpoCd, "0000")
    xFMT_H.BumonCd = Format(apBumonCd, "0000")
    xFMT_H.DenpyoKubun = "0"
    xFMT_H.HacchuDay = Format(apHacchuDay, "00000000")
    xFMT_H.NouhinDay = Format(apNouhinDay, "00000000")
    xFMT_H.JKigyoCd = Format(apJKigyoCd, "00000000")
    xFMT_H.JEigyoCd = Format(apJEigyoCd, "000")
    xFMT_H.HacchuKubun = "0"
    xFMT_H.KamokuCd = Format(apKamokuCd, "0000")
    xFMT_H.Bikou = Space(66) & Chr(13) & Chr(10)
    xFLength = LOF(agDatNo)
    Put agDatNo, xFLength + 1, xFMT_H
    aglngRecCnt = aglngRecCnt + 1
    xFMT_HOP.Kubun = "H"
    xFMT_HOP.Syubetu = "02"
    xFMT_HOP.DenpyoNo = Format(apDenpyoNo, "00000000")
    xFMT_HOP.HKigyoNm = apKigyoNm
    xFMT_HOP.TenpoNm = apTenpoNm
    xFMT_HOP.JKigyoNm = apJKigyoNm
    xFMT_HOP.Bikou = Space(25) & Chr(13) & Chr(10)
    xFLength = LOF(agDatNo)
    Put agDatNo, xFLength + 1, xFMT_HOP
    aglngRecCnt = aglngRecCnt + 1

    '受注データ(syorityu.dat)受注伝票明細登録
    For xIdx = 1 To 6
        If apDenpyoNoM(xIdx) <> "" Then
            xFMT_M.Kubun = "H"
            xFMT_M.Syubetu = "03"
            xFMT_M.DenpyoNo = Format(apDenpyoNoM(xIdx), "00000000")
            xFMT_M.GyoNo = Format(xIdx, "00")
            xFMT_M.KigyoSCd = apKigyoSCd(xIdx)
            xFMT_M.ShiireSCd = apShiireSCd(xIdx)
            xFMT_M.Tanisu = Format(CCur(apTanisu(xIdx)) * 1000, "0000000000")
            xFMT_M.Lotsu = Format(CCur(apLotsu(xIdx)) * 10, "00000000")
            xFMT_M.Tani = apHTaniNM(xIdx)
            xFMT_M.Fugou = Format(apFugou(xIdx), "@")
            xFMT_M.Suryo = Format(CCur(apSuryo(xIdx)) * 1000, "0000000000")
            xFMT_M.Gentanka = Format(CCur(apGentanka(xIdx)) * 100, "000000000")
            xFMT_M.GenkaFugou = Format(apGenkaFugou(xIdx), "@")
            xFMT_M.GenkaKin = Format(apGenkaKin(xIdx), "0000000000")
            xFMT_M.Bikou = Space(30) & Chr(13) & Chr(10)
            xFLength = LOF(agDatNo)
            Put agDatNo, xFLength + 1, xFMT_M
            aglngRecCnt = aglngRecCnt + 1
            xFMT_MOP.Kubun = "H"
            xFMT_MOP.Syubetu = "04"
            xFMT_MOP.DenpyoNo = Format(apDenpyoNoM(xIdx), "00000000")
            xFMT_MOP.GyoNo = Format(xIdx, "00")
            xFMT_MOP.ShohinNm = apKigyoSNm(xIdx)
            xFMT_MOP.Kikaku = apKikaku(xIdx)
            xFMT_MOP.Bikou = Space(43) & Chr(13) & Chr(10)
            xFLength = LOF(agDatNo)
            Put agDatNo, xFLength + 1, xFMT_MOP
            aglngRecCnt = aglngRecCnt + 1
        End If
    Next xIdx
    
    '戻り値設定
    afJyutyu_Dat = True
    
    Exit Function

Error_Handler:
    
    'エラー
    dbErrNumber = Err.Number
    dbErrDescription = Err.Description
    On Error GoTo 0
    Call asErrorSet(dbErrDescription)
    'ファイルCLOSE
    Close agDatNo

'    Call asErrorLog_text(19, "afJyutyu_Dat:" & apDenpyoNo & " ERR:(" & dbErrNumber & ") DESCRIPTION:" & dbErrDescription, "Err_Gnp030")
    Call csPutLog("afJyutyu_Dat", "企業(" & apHKigyoCd & ") 伝票番号(" & apDenpyoNo & ")  " & CStr(dbErrDescription), "Err_gnp030")

End Function

Private Function afJyutyu_Csv() As Boolean
'************************************************************************
'*  関数名　　: Private Function afJyutyu_Csv() As Boolean
'*  版数　　　: 001
'*  機能概要　: 受注データ(jyutyu.csv)作成
'*  引数　　　: なし
'*  戻り値　　: True:成功        false:失敗
'*  備考　　　:
'*  更新履歴　: 2002/11/21 Ver 001 版数を001とする  by 不老
'************************************************************************
Dim xFLength As Integer
Dim xIdx As Long
Dim xHead As String
Dim xMeisai As String
Dim xSuryo As Currency
Dim xKingaku As Currency

On Error GoTo Error_Handler

    '初期化
    afJyutyu_Csv = False
    
    '受注データ(jyutyu.csv)受注伝票ヘッダ設定
    xHead = apHFax & ","
    xHead = xHead & apHFax & ","
    xHead = xHead & apJKigyoNm & ","
    xHead = xHead & apTFax & ","
    xHead = xHead & apJKigyoCd & ","
    xHead = xHead & apJKigyoNm & ","
    xHead = xHead & apJEigyoCd & ","
    xHead = xHead & apJEigyoNm & ","
    xHead = xHead & apHKigyoCd & ","
    xHead = xHead & apKigyoNm & ","
    xHead = xHead & apBumonCd & ","
    xHead = xHead & apNouhinDay & ","
    xHead = xHead & apTenpoCd & ","
    xHead = xHead & apTenpoNm & ","
    xHead = xHead & apDenpyoNo & ","
    xHead = xHead & apHacchuDay & ","

    '合計数量・合計金額(伝票単位集計)設定
    For xIdx = 1 To 6
        If apDenpyoNoM(xIdx) <> "" Then
            xSuryo = xSuryo + CCur(apSuryo(xIdx))
            xKingaku = xKingaku + CCur(apGenkaKin(xIdx))
        End If
    Next xIdx
    
    '受注データ(syorityu.dat)受注伝票明細設定・登録
    For xIdx = 1 To 6
        If apDenpyoNoM(xIdx) <> "" Then
            xMeisai = apKigyoSNm(xIdx) & ","
            xMeisai = xMeisai & apKikaku(xIdx) & ","
            xMeisai = xMeisai & RTrim(apKigyoSCd(xIdx)) & ","
            xMeisai = xMeisai & Chr(34) & afFormatCSV(CCur(apHIrisu(xIdx)), 7, 3) & Chr(34) & ","
            xMeisai = xMeisai & Chr(34) & afFormatCSV(CCur(apLotsu(xIdx)), 7, 1) & Chr(34) & ","
            xMeisai = xMeisai & apHTaniNM(xIdx) & ","
            xMeisai = xMeisai & Chr(34) & afFormatCSV(CCur(apSuryo(xIdx)), 7, 3) & Chr(34) & ","
            xMeisai = xMeisai & apTTaniNM(xIdx) & ","
            xMeisai = xMeisai & Chr(34) & afFormatCSV(CCur(apGentanka(xIdx)), 6, 2) & Chr(34) & ","
            xMeisai = xMeisai & apGenkaKin(xIdx) & ","
            xMeisai = xMeisai & Chr(34) & afFormatCSV(CCur(xSuryo), 7, 3) & Chr(34) & ","
            xMeisai = xMeisai & xKingaku & Chr(13) & Chr(10)
            xFLength = LOF(agCsvNo)
            Put agCsvNo, xFLength + 1, xHead & xMeisai
        End If
    Next xIdx
    '戻り値設定
    afJyutyu_Csv = True
    
    Exit Function

Error_Handler:
    
    'エラー
    dbErrNumber = Err.Number
    dbErrDescription = Err.Description
    On Error GoTo 0
    Call asErrorSet(dbErrDescription)
    'ファイルCLOSE
    Close agCsvNo
       
'    Call asErrorLog_text(20, "afJyutyu_Csv:" & apDenpyoNo & " ERR:(" & dbErrNumber & ") DESCRIPTION:" & dbErrDescription, "Err_Gnp030")
    Call csPutLog("afJyutyu_Csv", "企業(" & apHKigyoCd & ") 伝票番号(" & apDenpyoNo & ")  " & CStr(dbErrDescription), "Err_gnp030")

End Function

Private Function afShimeH(JKigyoCd As Long) As Boolean
'************************************************************************
'*  関数名　　: Private Function afShimeH() As Boolean
'*  版数　　　: 001
'*  機能概要　: H_発注締管理F 登録更新
'*  引数　　　: なし
'*  戻り値　　: True:成功        false:失敗
'*  備考　　　:
'*  更新履歴　: 2002/11/20 Ver 001 版数を001とする  by 不老
'************************************************************************
Dim xRet  As Integer
Dim xTbl() As String
Dim xStr As String

On Error GoTo Error_Handler
    
    '初期化
    afShimeH = False
'    xStr = Format(Now, "yyyy/mm/dd hh:nn:ss")
    
    'H_発注締管理F既存判定
    dbSQL = "SELECT COUNT(*) " & _
            "FROM H_発注締管理F " & _
            "WHERE 企業CD = " & apHKigyoCd & " AND 仕入先CD = " & JKigyoCd & " AND 発注締日 = '" & Left(agstrStartTime, 10) & "'"
    xRet = cDaoSel2Mem(dbSQL, xTbl())
    Select Case xRet
        Case SQL_SUCCESS
            xRet = xTbl(0, 0)
        Case SQL_NG
            GoTo Error_Handler
    End Select
        
    'H_発注締管理F追加/更新
    If xRet = 0 Then
        dbSQL = "Insert Into H_発注締管理F " & _
                "(企業CD, 仕入先CD, 発注締日," & _
                " 発注締時間, ﾕｰｻﾞID, 更新日付) " & _
                " Values(" & _
                apHKigyoCd & "," & JKigyoCd & ",'" & Left(agstrStartTime, 10) & "'," & _
                "'" & agstrStartTime & "'," & "'GNP030','" & agstrStartTime & "')"
        adoConn.Execute dbSQL
    Else
        dbSQL = "UPDATE H_発注締管理F " & _
                " SET " & _
                " 発注締時間 = '" & agstrStartTime & "'," & _
                " ﾕｰｻﾞID = 'GNP030'," & _
                " 更新日付 = '" & agstrStartTime & "'" & _
                " WHERE 企業CD = " & apHKigyoCd & " AND 仕入先CD = " & JKigyoCd & " AND 発注締日 = '" & Left(agstrStartTime, 10) & "'"
        adoConn.Execute dbSQL
    End If
    
    '戻り値設定
    afShimeH = True
    
    Exit Function

Error_Handler:
    
    'エラー
    dbErrNumber = Err.Number
    dbErrDescription = Err.Description
    On Error GoTo 0
    Call asErrorSet(dbErrDescription)
       
'    Call asErrorLog_text(21, "afShimeH:" & apDenpyoNo & " ERR:(" & dbErrNumber & ") DESCRIPTION:" & dbErrDescription, "Err_Gnp030")
    Call csPutLog("afShimeH", "企業(" & apHKigyoCd & ") 伝票番号(" & apDenpyoNo & ")  " & CStr(dbErrDescription), "Err_gnp030")

End Function

Private Function afShimeD(TenpoCd As Long, JKigyoCd As Long, DataCntS As Long, DenCntS As Long) As Boolean
'************************************************************************
'*  関数名　　: Private Function afShimeD(TenpoCd As Long, JKigyoCd As Long, DataCntS As Long, DenCntS As Long) As Boolean
'*  版数　　　: 001
'*  機能概要　: D_発注締め 登録
'*  引数　　　: TenpoCd:店舗CD, JKigyoCd:仕入先CD, DataCntS:発注行数, DenCntS:伝票枚数
'*  戻り値　　: True:成功        false:失敗
'*  備考　　　:
'*  更新履歴　: 2002/11/20 Ver 001 版数を001とする  by 不老
'************************************************************************
Dim xStr As String
Dim xRet  As Integer
Dim xTbl() As String

On Error GoTo Error_Handler
    
    '初期化
    afShimeD = False
'    xStr = Format(Now, "yyyy/mm/dd hh:nn:ss")
    
    'H_発注締管理F既存判定
    dbSQL = "SELECT COUNT(*) " & _
            "FROM D_発注締め " & _
            "WHERE 企業CD = " & apHKigyoCd & " AND 仕入先CD = " & JKigyoCd & " AND 店舗CD = " & TenpoCd & _
            " AND 発注締年月日 = '" & Left(agstrStartTime, 10) & "'" & _
            " AND 発注締時間 = '" & Right(agstrStartTime, 8) & "'"
    xRet = cDaoSel2Mem(dbSQL, xTbl())
    Select Case xRet
        Case SQL_SUCCESS
            xRet = xTbl(0, 0)
        Case SQL_NG
            GoTo Error_Handler
    End Select
    
    If xRet = 0 Then
        'D_発注締め追加
        dbSQL = "Insert Into D_発注締め " & _
                "(企業CD, 店舗CD, 仕入先CD, 発注締年月日, 発注締時間," & _
                " 発注行数, 伝票枚数, 更新日付) " & _
                "Values(" & _
                apHKigyoCd & "," & TenpoCd & "," & JKigyoCd & ",'" & Left(agstrStartTime, 10) & "','" & Right(agstrStartTime, 8) & "'," & _
                DataCntS & "," & DenCntS & ",'" & agstrStartTime & "')"
        adoConn.Execute dbSQL
    Else
        dbSQL = "UPDATE D_発注締め " & _
                " SET " & _
                " 発注行数 = 発注行数 + " & DataCntS & "," & _
                " 伝票枚数 = 伝票枚数 + " & DenCntS & "," & _
                " 更新日付 = '" & xStr & "'" & _
                "WHERE 企業CD = " & apHKigyoCd & " AND 仕入先CD = " & JKigyoCd & " AND 店舗CD = " & TenpoCd & _
                " AND 発注締年月日 = '" & Left(agstrStartTime, 10) & "'" & _
                " AND 発注締時間 = '" & Right(agstrStartTime, 8) & "'"
        adoConn.Execute dbSQL
    End If
    
    '戻り値設定
    afShimeD = True
    
    Exit Function

Error_Handler:
    
    'エラー
    dbErrNumber = Err.Number
    dbErrDescription = Err.Description
    On Error GoTo 0
    Call asErrorSet(dbErrDescription)
       
'    Call asErrorLog_text(22, "afShimeD:" & apDenpyoNo & " ERR:(" & dbErrNumber & ") DESCRIPTION:" & dbErrDescription, "Err_Gnp030")
    Call csPutLog("afShimeD", "企業(" & apHKigyoCd & ") 伝票番号(" & apDenpyoNo & ")  " & CStr(dbErrDescription), "Err_gnp030")

End Function

Private Sub apEndTreatment()
'********************************************************************************
'*  関数名　　: Private Sub apEndTreatment()
'*  版数　　　: 001
'*  機能概要　: 終了処理を行う(L_メールFに更新.ﾌｧｲﾙのｸﾛｰｽﾞ.ﾌｧｲﾙの削除)
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2002/11/19 Ver 001 版数を001とする  by 不老
'********************************************************************************
'Dim xAddress As String      'メールアドレス
Dim xIdx3 As Long           'ｶｳﾝﾀｰ
Dim xMsgStrErr As String    'エラーメッセージ
Dim xSqlHina As String      'sql雛型
Dim xSql As String
Dim apintLoopCnt As Long    'ﾙｰﾌﾟｶｳﾝﾄ

On Error GoTo Error_Handler

    xSqlHina = "Insert Into L_ﾒｰﾙF (ﾒｰﾙｱﾄﾞﾚｽ,ﾌｧｲﾙ名,企業名,営業所名,行番号,ﾒｯｾｰｼﾞ,ProgramID) " & _
               "Values ('" & apSendMail & "','" & agstrFileNm & "','" & agKigyoData(1, 0) & "','',"
    
    
    If aglngDenCnt <> aglngUpdCnt + aglngErrCnt And agintFmtErr = True Then
        Call apSetErrForArray("入力伝票件数と更新伝票件数が異なります、ASPIT管理者に連絡してください")
        Call asErrorSet("システムのエラーにより処理の行われていない伝票があります。対象伝票数=" & _
            aglngDenCnt & "件 更新伝票件数=" & aglngUpdCnt & "件 未処理伝票件数=" & _
            aglngDenCnt - (aglngUpdCnt + aglngErrCnt) & "件 ")
    End If
    
    adoConn.BeginTrans
    
    'エラーなしの場合
    If aglngErrCnt = 0 Then
        xSql = xSqlHina & "0,'～発注データ更新(FTP)_結果報告～','GNP030')"
        adoConn.Execute (xSql)
        
        For xIdx3 = 0 To 1
            Select Case xIdx3
                Case 0
                    xMsgStrErr = "正常終了"
                Case 1
                    xIdx3 = 99998
                    xMsgStrErr = "データ入力件数=" & aglngDataCnt & "件 入力伝票件数=" & aglngDenCnt & "件 更新伝票件数=" & aglngUpdCnt & "件"
            End Select
            xSql = xSqlHina & xIdx3 + 1 & ",'" & xMsgStrErr & "','GNP030')"
            adoConn.Execute (xSql)
        Next
    
    Else
        xSql = xSqlHina & "0,'～発注データ更新(FTP)_異常終了～','GNP030')"
        adoConn.Execute (xSql)
        xMsgStrErr = FieldErr1
        xSql = xSqlHina & "1,'" & xMsgStrErr & "','GNP030')"
        adoConn.Execute (xSql)
        
        apintLoopCnt = aglngErrIDx - 1
        
        'エラーメッセージ配列数分L_メールに吐き出す
        For xIdx3 = 0 To apintLoopCnt
            
            xMsgStrErr = agAryErrMsg(1, xIdx3)
            xSql = xSqlHina & xIdx3 + 2 & ",'" & xMsgStrErr & "','GNP030')"
            adoConn.Execute (xSql)
        Next
   
        xMsgStrErr = FmtErr3
        xSql = xSqlHina & apintLoopCnt + 3 & ",'" & xMsgStrErr & "','GNP030')"
        adoConn.Execute (xSql)
        
        xMsgStrErr = "データ入力件数=" & aglngDataCnt & "件 発生エラー件数=" & aglngErrCnt & "件 入力伝票件数=" & aglngDenCnt & "件 更新伝票件数=" & aglngUpdCnt & "件"
        xSql = xSqlHina & "99999,'" & xMsgStrErr & "','GNP030')"
        adoConn.Execute (xSql)
        
    End If
    
    adoConn.CommitTrans

    Exit Sub

Error_Handler:
    dbErrNumber = Err.Number
    dbErrDescription = Err.Description
    On Error GoTo 0
    Call asErrorSet(dbErrDescription)
       
'    Call asErrorLog_text(23, "apEndTreatment:" & apDenpyoNo & " ERR:(" & dbErrNumber & ") DESCRIPTION:" & dbErrDescription, "Err_Gnp030")
    Call csPutLog("apEndTreatment", "企業(" & apKigyoCd & ") " & CStr(dbErrDescription), "Err_gnp030")

End Sub

Sub asSetLogData(apstrST As String, apstrET As String)
'************************************************************************
'* 関数名　　: asSetLogData()
'* 版数　　　: 001
'* 機能概要　: ﾒｯｾｰｼﾞ作成
'* 引数　　　:
'* 戻り値　　:
'* 備考　　　:
'* 更新履歴　: 2002/11/19 Ver 001 版数を001とする  by 不老
'************************************************************************
Dim apIdx As Long
Dim apstrMail As String
Dim aplngCnt As Long
Dim xMsg As String

    aplngCnt = cGetArrayCount2(agstrError)
    
    Call cDaoGetData("M_ｺﾝﾄﾛｰﾙ", "ASP担当ﾒｰﾙｱﾄﾞﾚｽ", "ID=1", apstrMail)
    
    If aplngCnt <> 0 Then
        ReDim Preserve agstrLogData(6, aplngCnt + 4)
        For apIdx = 0 To UBound(agstrLogData, 2)
            agstrLogData(0, apIdx) = "GNP030"   'ﾌﾟﾛｸﾞﾗﾑID
            agstrLogData(1, apIdx) = apstrMail  'ﾒｰﾙｱﾄﾞﾚｽ
            agstrLogData(2, apIdx) = ""         'ﾌｧｲﾙ名
            agstrLogData(3, apIdx) = apIdx      '行番号
            agstrLogData(4, apIdx) = ""         '企業名
            agstrLogData(5, apIdx) = ""         '営業所名
            
            'ﾒｯｾｰｼﾞ
            Select Case apIdx
            Case 0
                agstrLogData(6, apIdx) = "～発注データ更新(FTP)_異常終了～"
            Case 1
                agstrLogData(6, apIdx) = "データ更新処理で以下のエラーが発生しました"
            Case aplngCnt + 2
                agstrLogData(6, apIdx) = "処理開始時間：" & agstrStartTime
            Case aplngCnt + 3
                agstrLogData(6, apIdx) = "処理終了時間：" & agstrEndTime
            Case aplngCnt + 4
                agstrLogData(3, apIdx) = 99999
                agstrLogData(6, apIdx) = "データ更新処理は､上記エラーの為失敗しました"
            Case Else
                agstrLogData(6, apIdx) = Replace(agstrError(apIdx - 2), "'", "")
            End Select
            
            xMsg = "Mail:" & agstrLogData(6, apIdx) & Chr(13) & Chr(10)
            apFno = FreeFile
            Open CurDir & "\Mail_gnp030.txt" For Binary Access Write As apFno
            apFlen = LOF(apFno)
            Put apFno, apFlen + 1, xMsg
            Close apFno
       
       Next
    Else
        ReDim Preserve agstrLogData(6, 3)
        For apIdx = 0 To UBound(agstrLogData, 2)
            agstrLogData(0, apIdx) = "GNP030"   'ﾌﾟﾛｸﾞﾗﾑID
            agstrLogData(1, apIdx) = apstrMail  'ﾒｰﾙｱﾄﾞﾚｽ
            agstrLogData(2, apIdx) = ""         'ﾌｧｲﾙ名
            agstrLogData(3, apIdx) = apIdx      '行番号
            agstrLogData(4, apIdx) = ""         '企業名
            agstrLogData(5, apIdx) = ""         '営業所名
            'ﾒｯｾｰｼﾞ
            Select Case apIdx
            Case 0
                agstrLogData(6, apIdx) = "～発注データ更新(FTP)_結果報告～"
            Case 1
                agstrLogData(6, apIdx) = "正常終了"
            Case 2
                agstrLogData(6, apIdx) = "処理開始時間：" & agstrStartTime
            Case 3
                agstrLogData(3, apIdx) = 99999
                agstrLogData(6, apIdx) = "処理終了時間：" & agstrEndTime
            End Select
        Next
    End If
    
End Sub

Private Function apSetErrForArray(apMsgStr As String)
'********************************************************************************
'*  関数名　　: Private Function apSetErrForArray(apMsgStr As String) As Integer
'*  版数　　　: 001
'*  機能概要　: エラーメッセージ配列にエラーメッセージを格納
'*  引数　　　: apMsgStr : エラーメッセージ
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2001/03/12 Ver 001 版数を001とする  by 山本
'********************************************************************************

    ReDim Preserve agAryErrMsg(1, aglngErrIDx)
    aglngErrIDx = aglngErrIDx + 1     'エラー件数カウント
    '行番号
    agAryErrMsg(0, aglngErrIDx - 1) = aglngErrIDx
    'メッセージ
    agAryErrMsg(1, aglngErrIDx - 1) = apMsgStr
    
End Function

Sub asErrorSet(apstrMsg As Variant)
'********************************************************************************
'*  関数名　　: asErrorSet
'*  版数　　　: 001
'*  機能概要　: ｴﾗｰﾒｯｾｰｼﾞｾｯﾄ
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2001/06/19 Ver 001 版数を001とする  by 山村
'********************************************************************************
Dim xIdx As Long

    xIdx = cGetArrayCount2(agstrError)
    ReDim Preserve agstrError(xIdx)
    agstrError(xIdx) = Replace(apstrMsg, "'", "")
    
End Sub

'時間ﾌｫｰﾏｯﾄチェック
Function IsTime(xTime As String)
    
    IsTime = False
    
    If 0 > CInt(Left(xTime, 2)) Or 23 < CInt(Left(xTime, 2)) Then Exit Function
    If 0 > CInt(Mid(xTime, 3, 2)) Or 59 < CInt(Mid(xTime, 3, 2)) Then Exit Function
    If 0 > CInt(Right(xTime, 2)) Or 59 < CInt(Right(xTime, 2)) Then Exit Function
    
    IsTime = True
    
End Function

Private Function afAddData_Dat() As Boolean
'************************************************************************
'*  関数名　　: Private Function afAddData_Dat() As Boolean
'*  版数　　　: 001
'*  機能概要　: 受注データ(DAT)追加
'*  引数　　　:
'*  戻り値　　:
'*  備考　　　:
'*  更新履歴　: 2002/11/20 Ver 001 版数を001とする  by 不老
'************************************************************************
Dim xFreeFile1 As Integer
Dim xFreeFile2 As Integer
Dim xBuf As String
Dim xFilelength As Long
Dim xSize As Long
Dim xRead As Long
Dim xErrRowStr As String

On Error GoTo Error_Handler
    
    afAddData_Dat = False
    
    xErrRowStr = "0:apsyorityu.datオープン "
    'ファイルオープン
    xFreeFile1 = FreeFile
    Open CurDir & "\apsyorityu.dat" For Binary Access Write As xFreeFile1
    xErrRowStr = "1:jyutyudat.ampオープン "
    xFreeFile2 = FreeFile
    Open CurDir & "\jyutyudat.amp" For Binary Access Read As xFreeFile2

    'ファイルサイズ取得
    xSize = LOF(xFreeFile2)
    xRead = 0
    
    xErrRowStr = "2:apsyorityu.dat追加 "
    
    '受注データ(DAT)追加
    Do Until xRead = xSize
        Line Input #xFreeFile2, xBuf
        xBuf = xBuf & Chr(13) & Chr(10)
        xFilelength = LOF(xFreeFile1)
        Put xFreeFile1, xFilelength + 1, xBuf
        xRead = xRead + 128
    Loop
          
    'ファイルクローズ
    xErrRowStr = "3:apsyorityu.datクローズ "
    Close xFreeFile1
    xErrRowStr = "4:jyutyudat.ampクローズ "
    Close xFreeFile2
    
    xErrRowStr = "3:apsyorityu.dat削除 "
    Kill CurDir & "\jyutyudat.amp"
    xErrRowStr = "4:jyutyudat.ampリネーム "
    Name CurDir & "\apsyorityu.dat" As CurDir & "\jyutyudat.amp"
    
    afAddData_Dat = True
    
    Exit Function

Error_Handler:
    
    'エラー
    dbErrNumber = Err.Number
    dbErrDescription = Err.Description & "(" & xErrRowStr & ")"
    On Error GoTo 0
    Call asErrorSet(dbErrDescription)
      
'    Call asErrorLog_text(25, "afAddData_Dat:" & apDenpyoNo & " ERR:(" & dbErrNumber & ") DESCRIPTION:" & dbErrDescription, "Err_Gnp030")
    Call csPutLog("afAddData_Dat", "企業(" & apHKigyoCd & ") 伝票番号(" & apDenpyoNo & ")  " & CStr(dbErrDescription), "Err_gnp030")

End Function

Private Function afAddData_Csv() As Boolean
'************************************************************************
'*  関数名　　: Private Function afAddData_Csv() As Boolean
'*  版数　　　: 001
'*  機能概要　: 受注データ(CSV)追加
'*  引数　　　:
'*  戻り値　　:
'*  備考　　　:
'*  更新履歴　: 2002/11/20 Ver 001 版数を001とする  by 不老
'************************************************************************
Dim xFreeFile1 As Integer
Dim xFreeFile2 As Integer
Dim xBuf As String
Dim xFilelength As Long
Dim xSize As Long
Dim xRead As Long

On Error GoTo Error_Handler
    
    afAddData_Csv = False
    
    'ファイルオープン
    xFreeFile1 = FreeFile
    Open CurDir & "\apjyutyu.csv" For Binary Access Write As xFreeFile1
    xFreeFile2 = FreeFile
    Open CurDir & "\jyutyucsv.amp" For Input As xFreeFile2

    'ファイルサイズ取得
    xSize = LOF(xFreeFile2)
    xRead = 0
    
    '受注データ(CSV)追加
    Do Until xRead = xSize
        Line Input #xFreeFile2, xBuf
        xBuf = xBuf & Chr(13) & Chr(10)
        xFilelength = LOF(xFreeFile1)
        Put xFreeFile1, xFilelength + 1, xBuf
        xRead = xRead + LenMbcs(xBuf)
    Loop
          
DataEnd:

    'ファイルクローズ
    Close xFreeFile1
    Close xFreeFile2
    
    Kill CurDir & "\jyutyucsv.amp"
    Name CurDir & "\apjyutyu.csv" As CurDir & "\jyutyucsv.amp"
    
    afAddData_Csv = True
    
    Exit Function

Error_Handler:
    
    'エラー
    dbErrNumber = Err.Number
    dbErrDescription = Err.Description
    On Error GoTo 0
    Call asErrorSet(dbErrDescription)
       
'    Call asErrorLog_text(26, "afAddData_Csv:" & apDenpyoNo & " ERR:(" & dbErrNumber & ") DESCRIPTION:" & dbErrDescription, "Err_Gnp030")
    Call csPutLog("afAddData_Csv", "企業(" & apHKigyoCd & ") 伝票番号(" & apDenpyoNo & ")  " & CStr(dbErrDescription), "Err_gnp030")

End Function

Private Function afFormatCSV(apvarData As Variant, apintKeta As Integer, apintFloatKeta As Integer) As String
'************************************************************************
'* 関数名　　: afFormatCSV()
'* 版数　　　: 001
'* 機能概要　: 数値項目編集
'* 引数　　　: apvarData:編集する数値, apintKeta:整数部桁数, apintFloatKeta:小数部桁数
'* 戻り値　　: 編集後文字列
'* 備考　　　: 桁数に満たない場合は空白埋め(","分も考慮し付加する)
'* 　　　　　: ex) 引数(1234.5, 5, 3) -> " 1,234.5  "
'* 更新履歴　: 2003/01/30 Ver 001 版数を001とする  by 不老
'************************************************************************
Dim xC As Integer
Dim xP As Long
Dim xStr As String
    
    xStr = Format(apvarData, "###,###,###,###,##0." & String(apintFloatKeta, "#"))
    xC = Fix((apintKeta - 1) / 3)
    xP = InStr(xStr, ".")
    If Right(xStr, 1) = "." Then
        afFormatCSV = Space(apintKeta + xC + 1 - xP) & Replace(xStr, ".", "") & Space(apintFloatKeta + 1)
    Else
        afFormatCSV = Space(apintKeta + xC + 1 - xP) & xStr & Space(apintFloatKeta - (Len(xStr) - xP))
    End If

End Function

Private Function asKetaSyori(apNum As Currency, apKeta As Integer, apKbn As Integer) As Currency
'********************************************************************************
'*  関数名　　: Private Function asKetaSyori(apNum As Currency, apKeta As Integer, apKbn As Integer) as Currency
'*  版数　　　: 001
'*  機能概要　: 端数桁処理を行う
'*  引数　　　: apNum:数値  apKeta:端数桁   apKbn:処理区分
'*  戻り値　　: 端数処理済数値
'*  備考　　　:
'*  更新履歴　: 2001/06/04 Ver 001 版数を001とする  by 山村
'********************************************************************************
Dim apKetasu As Integer

    apKetasu = (apKeta - 1) * -1
    
    Select Case apKbn
    Case 0
        '切り捨て
        asKetaSyori = RoundDown(apNum, apKetasu)
    Case 1
        '四捨五入
        asKetaSyori = Round2(apNum, apKetasu)
    Case 2
        '切上げ
        asKetaSyori = RoundUp(apNum, apKetasu)
    End Select
    
End Function

Public Function ZenCnt(xStr As String) As Integer
'************************************************************************
'*  関数名　　: Public Function StrCount() As Integer
'*  版数　　　: 001
'*  機能概要　: 全角の文字数をカウント(両端のスペースは除かない)
'*  引数　　　: xStr As String : 対象文字列
'*  戻り値　　: 文字数
'*  備考　　　:
'*  更新履歴　: 2001/05/16 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim i As Integer
Dim xResult As Integer
    
    
    If IsNull(xStr) Then
        ZenCnt = 0
        Exit Function
    End If
    
    xResult = 0
    For i = 1 To Len(xStr)
        If Asc(Mid(xStr, i, 1)) >= 0 And Asc(Mid(xStr, i, 1)) <= &HFF Then
        '半角文字
        Else
        '全角文字
            xResult = xResult + 1
        End If
    Next
    ZenCnt = xResult
    
End Function

Private Function LenMbcs(ByVal str As String) As Integer
'************************************************************************
'*  関数名　　: Private Function LenMbcs(ByVal str As String) As Integer
'*  版数　　　: 001
'*  機能概要　: 文字列(引数)のバイト数を返す
'*  引数　　　: str:文字列
'*  戻り値　　: バイト数
'*  備考　　　:
'*  更新履歴　: 2002/11/15 Ver 001 版数を001とする  by 不老
'************************************************************************

   LenMbcs = LenB(StrConv(str, vbFromUnicode))
   
End Function


Public Sub csPutFile(ByVal pFunc As String, ByVal pMsg As String, ByVal pLogNm As String)
'************************************************************************
'*  関数名　　: csPutFile
'*  版数　　　: 001
'*  機能概要　: 処理中ﾌｧｲﾙの出力
'*  引数　　　: pFunc:関数名 , pMsg:ｴﾗｰﾒｯｾｰｼﾞ, pLogNm:LOGﾌｧｲﾙ名称(ﾊﾟｽ込み)
'*  戻り値　　:
'*  備考　　　: ﾛｸﾞの吐出し(pFlgにより吐出し制御)
'*  更新履歴　: 2005/10/18 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xFreefile As Integer
Dim xFilelength As Long
Dim xMsg As String
Dim xFunc As String * 20
Dim xSysDate As String

    On Error GoTo Err_Proc
        
    xFunc = pFunc
    xMsg = ""
    xSysDate = Format(Now, "yyyy/mm/dd hh:nn:ss")
    xMsg = xMsg & "発生時間：" & xSysDate & "　処理関数：" & xFunc & "処理内容：" & pMsg & Chr(13) & Chr(10)
    
    'ﾛｸﾞ出力
    xFreefile = FreeFile
    Open pLogNm For Binary Access Write As xFreefile
    xFilelength = LOF(xFreefile)
    Put xFreefile, xFilelength + 1, xMsg
    Close xFreefile
    
Exit Sub

Err_Proc:
    On Error GoTo 0 'ｴﾗｰを初期化
End Sub

Private Function afShimeShoriCheck(ByVal vRecvPath As String, ByRef vTry As Integer) As Boolean
'************************************************************************
'*  関数名　　: Private Function afShimeShoriCheck
'*  版数　　　: 001
'*  機能概要　: 締処理中かどうかのチェックを実施
'*  引数　　　: ByVal vRecvPath:受信ﾃﾞｰﾀｻｰﾊﾞｰﾊﾟｽ
'*            : ByRef vTry:リトライ回数
'*  戻り値　　: True:チェックOK False:チェックNG
'*  備考　　　:
'*  更新履歴　: Rev 18.1.23【保守対応】発注締FTPデータ作成で作成されたshorityu.datがjyutyu.datにリネームされる問題を修正 by 末永
'************************************************************************
Dim xSql As String
Dim xRet  As Integer
Dim xTbl() As String

On Error GoTo Error_Handler

    afShimeShoriCheck = False
    
    xSql = " SELECT TOP 1 * FROM H_締対象店舗F " & _
           " WHERE 処理ﾌﾗｸﾞ <> 9" & _
           " AND 受注ﾃﾞｰﾀｻｰﾊﾞｰﾊﾟｽ = '" & vRecvPath & "'"
           
    Select Case cDaoSel2Mem(xSql, xTbl())
    Case SQL_SUCCESS
        Exit Function
    Case SQL_NG
        GoTo Error_Handler
    End Select
    
    afShimeShoriCheck = True
    
    Exit Function
    
Error_Handler:
    
    'エラー
    Call csPutLog("afShimeShoriCheck", "企業(" & apKigyoCd & ") 受注ﾃﾞｰﾀｻｰﾊﾞｰﾊﾟｽ(" & vRecvPath & ")  " & CStr(dbErrDescription), "Err_gnp030")

    On Error GoTo 0
    Call asErrorSet(dbErrDescription)
    vTry = vTry + 1
    
End Function

'************************************************************************
'*  関数名　　: Private Function afExec
'*  版数　　　: 001
'*  機能概要　: プログラム実行(同期)処理
'*  引数　　　: EXE_NM :実行するファイル名
'*            : lpCommandLine:コマンドライン引数
'*  戻り値　　: True:チェックOK False:チェックNG
'*  備考　　　:
'*  更新履歴  : Rev 23.5.16 V2A9-488トーホー様買掛システム（1次フェーズ） by 徳永
'************************************************************************
Private Function afExec(EXE_NM As String, Optional lpCommandLine As String)

Dim xlngExitCd As Long
Dim xlngRet As Long
Dim xMsg As String

    afExec = False
    
    'プロセス作成
    xlngRet = CreateProcess(EXE_NM, lpCommandLine, agudtProcessAtt, agudtThreadAtt, False, 0, ByVal vbNullString, vbNullString, agudtStartupInfo, agudtProcessInfo)
'    xlngRet = CreateProcess(EXE_NM & " 1", vbNullString, agudtProcessAtt, agudtThreadAtt, False, 0, ByVal vbNullString, vbNullString, agudtStartupInfo, agudtProcessInfo)
    
    If xlngRet <> False Then
        
        'プロセス終了までループ
        Do
            xlngRet = GetExitCodeProcess(agudtProcessInfo.hProcess, xlngExitCd)
            DoEvents
            Sleep 10000 'CPU負荷軽減の為10秒待機
        Loop While xlngExitCd = STILL_ACTIVE
    Else
        'Call asTextOut("E", Format(Now(), "yyyy/mm/dd hh:nn:ss") & "　プロセス作成エラー:" & EXE_NM)
        xMsg = Err.Description
        If xMsg = "" Then
            xMsg = "ﾌﾟﾛｾｽ作成ｴﾗｰ:" & EXE_NM
        End If
'        Call asErrorLog_gnp080("afExec", xMsg)
        Call csPutLog("afExec", xMsg, "Err_gnp030")
        Exit Function
    End If
    
    afExec = True
    
End Function
