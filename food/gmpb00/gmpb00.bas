Attribute VB_Name = "gmpb00"
'************************************************************************
'* プログラム名：食材アンマッチﾃﾞｰﾀ抽出(GMPB00)
'* 機能概要    : FTPを使用している仕入先に対して、所定のﾌｫﾙﾀﾞに食材のｱﾝﾏｯﾁﾃﾞｰﾀ(DAT)を作成
'* 作成条件    : 発注区分がFTP AND 所定ﾌｫﾙﾀﾞにﾌｧｲﾙ"unsyokuzai.dat"が存在する
'* 更新履歴    : 2004/08/20 Ver 4.8.20 初版登録  by 山村
'* 更新履歴    : 2005/05/03 Ver 5.5.3 対象仕入先の取得方法をﾊﾟｽを元に作成するように変更  by 山村
'* 更新履歴    : 2005/08/19 Rev5.8.19 ファイルフォーマット変更(単価適用区分、配送パターンCD)に対応 by 安倍
'* 更新履歴    : Rev 19.4.5 No.18_015 軽減税率対応(s-57)  by 藤本
'* 更新履歴    : Rev 20.8.3 【保守対応】No.178 FTP食材アンマッチデータ抽出の条件を変更(s-967) by 吉村み
'* 更新履歴    : Rev 23.4.24 V2A9-488トーホー様買掛システム（1次フェーズ）by 田中
'************************************************************************
Option Explicit
Option Base 0

'変数宣言
Private apShiireCd As Currency      '仕入先CD
Private apSendPath As String        'ﾊﾟｽ名(ﾃﾞｰﾀ配置先ﾊﾟｽ)
Private apFlg As Integer            'ﾊﾟｽ名(ﾃﾞｰﾀ配置先ﾊﾟｽ)
Private apTempFile As String        'ﾌｧｲﾙ名(作業用)
Private apDataFlg As Boolean        '処理対象ﾃﾞｰﾀ有無ﾌﾗｸﾞ
Private apSyoriData() As String     '処理対象ﾃﾞｰﾀ(食材ｱﾝﾏｯﾁﾃﾞｰﾀ)
Private apSyokuzaiCnt As Long       '処理対象食材件数
Private apMesai6Data() AS String    '処理対象ﾃﾞｰﾀ(食材_店舗毎_アンマッチデータ）
Private apMesai6DataCnt As Long     '処理対象件数（食材_店舗毎_アンマッチデータ）

Private apFreeFile As Integer       'ファイル番号
Private apIdx As Long               'カウンタ
Private apIdxM06 As Long            'M06用カウンタ
Private apStartTime As String       '起動時間
Private apEndTime As String         '終了時間

Private FTP_SYORI_DATE As String    'ﾃﾞｰﾀ処理日付(ヘッダ・フッタ用)
Private FTP_SYORI_TIME As String    'ﾃﾞｰﾀ処理時間(ヘッダ・フッタ用)

'FTPヘッダ構造体
Private Type FTP_HEAD
    Kubun       As String * 1       'ﾚｺｰﾄﾞ区分
    Syubetu     As String * 2       'ﾃﾞｰﾀ種別
    SyoriDate   As String * 8       'ﾃﾞｰﾀ処理日付
    Time        As String * 6       'ﾃﾞｰﾀ処理時間
    KigyoCd     As String * 8       '企業CD
    Bikou       As String * 105      '備考(改行ｺｰﾄﾞ2Byte含む)
End Type

'FTPフッタ構造体
Private Type FTP_FOOT
    Kubun       As String * 1       'ﾚｺｰﾄﾞ区分
    Syubetu     As String * 2       'ﾃﾞｰﾀ種別
    SyoriDate   As String * 8       'ﾃﾞｰﾀ処理日付
    Time        As String * 6       'ﾃﾞｰﾀ処理時間
    KigyoCd     As String * 8       '企業CD
    Kensu       As String * 6       'ﾚｺｰﾄﾞ件数
    Bikou       As String * 99      '備考(改行ｺｰﾄﾞ2Byte含む)
End Type

'FTPﾃﾞｰﾀ明細１構造体
Private Type TXT_MEISAI1
    Kubun       As String * 1       'ﾚｺｰﾄﾞ区分
    Syubetu     As String * 2       'ﾃﾞｰﾀ種別
    GyosyaCd    As String * 8       '業者CD
    GyosyaSCd   As String * 13      '業者食材CD
    KigyoCd     As String * 8       '企業CD
    KigyoSCd    As String * 13      '企業食材CD
    ToriSDay    As String * 8       '取扱開始日
    ToriEDay    As String * 8       '取扱終了日
    GTankaSDay  As String * 8       '新単価開始日
    GHOBaika    As String * 9       '本部旧売価*100
    GHNBaika    As String * 9       '本部新売価*100
    GTOBaika    As String * 9       '店舗旧売価*100
    GTNBaika    As String * 9       '店舗新売価*100
    GTankaTani  As String * 4       '単価単位
    GIrisu      As String * 9       '発注入数*1000
    GHacchuTani As String * 4       '発注単位
    GZei        As String * 1       '消費税区分
    GHacchu     As String * 1       '発注区分
    GButuryu    As String * 1       '物流区分
    Syokuti     As String * 1       '諸口区分
    GSoubahin   As String * 1       '相場品区分
    Unmuch      As String * 3       'ｱﾝﾏｯﾁ区分(改行ｺｰﾄﾞ2Byte含む)
End Type

'FTPﾃﾞｰﾀ明細２構造体
Private Type TXT_MEISAI2
    Kubun       As String * 1       'ﾚｺｰﾄﾞ区分
    Syubetu     As String * 2       'ﾃﾞｰﾀ種別
    GyosyaNm    As String * 50      '業者食材名称
    GyosyaKNm   As String * 30      '業者食材カナ名称
    Kikaku      As String * 20      '規格
    KikakuKNm   As String * 20      '規格カナ名称
    Bikou       As String * 7       '備考(改行ｺｰﾄﾞ2Byte含む)
End Type

'FTPﾃﾞｰﾀ明細３構造体
Private Type TXT_MEISAI3
    Kubun       As String * 1       'ﾚｺｰﾄﾞ区分
    Syubetu     As String * 2       'ﾃﾞｰﾀ種別
    KigyoSNm    As String * 50      '企業食材名称
    KigyoSKNm   As String * 30      '企業食材カナ名称
    NSDay       As String * 8       '新二次店開始日
    NShiireCd   As String * 8       '二次店仕入先CD
    NNShiireCd  As String * 8       '二次店新仕入先CD
    DBunruiCd   As String * 4       '大分類CD
    TBunruiCd   As String * 4       '中分類CD
    OldTankaTekiyouKbn As String * 1        '店舗旧単価適用区分
    NewTankaTekiyouKbn As String * 1        '店舗新単価適用区分
    HaisoPatternCd As String * 4    '配送パターンCD
    Bikou       As String * 9           '備考(改行ｺｰﾄﾞ2Byte含む)
End Type

'FTPﾃﾞｰﾀ明細４構造体
Private Type TXT_MEISAI4
    Kubun       As String * 1       'ﾚｺｰﾄﾞ区分
    Syubetu     As String * 2       'ﾃﾞｰﾀ種別
    GHOBaika    As String * 9       '本部旧売価*100
    GHNBaika    As String * 9       '本部新売価*100
    GTOBaika    As String * 9       '店舗旧売価*100
    GTNBaika    As String * 9       '店舗新売価*100
    GTankaTani  As String * 4       '単価単位
    GIrisu      As String * 9       '発注入数*1000
    GHacchuTani As String * 4       '発注単位
    GZei        As String * 1       '消費税区分
    GHacchu     As String * 1       '発注区分
    GButuryu    As String * 1       '物流区分
    Syokuti     As String * 1       '諸口区分
    GSoubahin   As String * 1       '相場品区分
    OldTankaTekiyouKbn As String * 1        '店舗旧単価適用区分
    NewTankaTekiyouKbn As String * 1        '店舗新単価適用区分
    GyoshaNewTaxKubunStartDate  As String * 8  '仕入先新消費税区分開始日
    GyoshaNewTaxKubun As String * 1       '仕入先新消費税区分
    Bikou       As String * 58          '備考(改行ｺｰﾄﾞ2Byte含む)
End Type

'FTPﾃﾞｰﾀ明細５構造体
Private Type TXT_MEISAI5
    Kubun       As String * 1       'ﾚｺｰﾄﾞ区分
    Syubetu     As String * 2       'ﾃﾞｰﾀ種別
    KigyoSNm    As String * 50      '企業食材名称
    KigyoSKNm   As String * 30      '企業食材カナ名称
    DBunruiCd   As String * 4       '大分類CD
    TBunruiCd   As String * 4       '中分類CD
    NewTaxKubunStartDate  As String * 8  '新消費税区分開始日
    NewTaxKubun As String * 1       '新消費税区分
    Bikou       As String * 30          '備考(改行ｺｰﾄﾞ2Byte含む)
End Type

'FTPﾃﾞｰﾀ明細６構造体
Private Type TXT_MEISAI6
    Kubun        As String * 1       'ﾚｺｰﾄﾞ区分
    Syubetu      As String * 2       'ﾃﾞｰﾀ種別
    TenpoCd      As String * 4       '店舗CD
    TekiyoSDay   As String * 8       '適用開始日
    TekiyoEDay   As String * 8       '適用終了日
    NTankaSDay   As String * 8       '新単価開始日
    HonbuOBaika  As String * 9       '本部旧売価
    HonbuNBaika  As String * 9       '本部新売価
    TenpoOBaika  As String * 9       '店舗旧売価
    TenpoNBaika  As String * 9       '店舗新売価
    Bikou        As String * 63      '備考(改行ｺｰﾄﾞ2Byte含む)
End Type

Private agLogFlg As String          'ﾛｸﾞ出力判定


Private Sub Main()
'************************************************************************
'* 関数名　　: Main()
'* 版数　　　: 001
'* 機能概要　: メイン
'* 引数　　　:
'* 戻り値　　:
'* 備考　　　:
'* 更新履歴　: 2004/08/19 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xSql As String          'SQL文
Dim xRow As Integer         'ﾚｺｰﾄﾞ件数
Dim xIdx As Integer         'ｶｳﾝﾀ
Dim xResult As Integer      '検索結果
Dim xKigyoInfo() As String  '企業情報
Dim xErr As Boolean         'ｴﾗｰ発生区分

On Error GoTo ErrorHandler
   
    apDataFlg = False
    xErr = False

    
    agLogFlg = Trim(INIGetSettingString("LOG", "GMPB00", CurDir & "\CONST.INI"))
    If agLogFlg = "" Then agLogFlg = "0"
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("Main", "処理開始", "gmpb00", CInt(agLogFlg))
    
    'ﾃﾞｰﾀﾍﾞｰｽ接続
    If Not (cfConnectDatabase) Then
        'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
        Call csPutLog("cfConnectDatabase", "ﾃﾞｰﾀﾍﾞｰｽ接続ｴﾗｰ", "Err_gmpb00")
        Exit Sub
    End If

    'L_メール用配列クリア
    Erase agstrLogData
    Erase agstrError
    
    '起動時間取得
    apStartTime = Format(Now, "yyyy/mm/dd hh:nn:ss")
        
    xSql = "SELECT M_仕入先.食材ﾃﾞｰﾀｻｰﾊﾞｰﾊﾟｽ,仕入先CD,0 営業所CD,0 ﾌﾗｸﾞ,仕入先略称"
    xSql = xSql & " FROM M_仕入先 WHERE 発注区分=1"
    xSql = xSql & " UNION"
    xSql = xSql & " SELECT M_仕入先営業所.食材ﾃﾞｰﾀｻｰﾊﾞｰﾊﾟｽ,M_仕入先営業所.仕入先CD"
    xSql = xSql & ",CASE WHEN M_仕入先営業所.食材ﾃﾞｰﾀｻｰﾊﾞｰﾊﾟｽ=M_仕入先.食材ﾃﾞｰﾀｻｰﾊﾞｰﾊﾟｽ THEN 0 ELSE 営業所CD END,0 ﾌﾗｸﾞ,仕入先略称"
    xSql = xSql & " FROM M_仕入先営業所 LEFT JOIN M_仕入先 ON M_仕入先営業所.仕入先CD=M_仕入先.仕入先CD"
    xSql = xSql & " WHERE M_仕入先営業所.発注区分=1 AND NOT M_仕入先営業所.食材ﾃﾞｰﾀｻｰﾊﾞｰﾊﾟｽ Is Null"
'受注ﾊﾟｽもﾁｪｯｸに行くように変更 -- s yamamura 2005/04/29
    xSql = xSql & " UNION"
    xSql = xSql & " SELECT M_仕入先.受注ﾃﾞｰﾀｻｰﾊﾞｰﾊﾟｽ,仕入先CD,0 営業所CD,1 ﾌﾗｸﾞ,仕入先略称"
    xSql = xSql & " FROM M_仕入先 WHERE 発注区分=1"
    xSql = xSql & " UNION"
    xSql = xSql & " SELECT M_仕入先営業所.受注ﾃﾞｰﾀｻｰﾊﾞｰﾊﾟｽ,M_仕入先営業所.仕入先CD"
    xSql = xSql & ",CASE WHEN M_仕入先営業所.受注ﾃﾞｰﾀｻｰﾊﾞｰﾊﾟｽ=M_仕入先.受注ﾃﾞｰﾀｻｰﾊﾞｰﾊﾟｽ THEN 0 ELSE 営業所CD END,1 ﾌﾗｸﾞ,仕入先略称"
    xSql = xSql & " FROM M_仕入先営業所 LEFT JOIN M_仕入先 ON M_仕入先営業所.仕入先CD=M_仕入先.仕入先CD"
    xSql = xSql & " WHERE M_仕入先営業所.発注区分=1 AND NOT M_仕入先営業所.受注ﾃﾞｰﾀｻｰﾊﾞｰﾊﾟｽ Is Null"
'受注ﾊﾟｽもﾁｪｯｸに行くように変更 -- e yamamura 2005/04/29
    
    
    xResult = cDaoSel2Mem(xSql, xKigyoInfo())      'ﾃﾞｰﾀ取得（戻り値ｾｯﾄ）
    Select Case xResult
    Case SQL_SUCCESS
        xRow = cGetArrayCount(xKigyoInfo)
        
        For xIdx = 0 To xRow - 1
            apShiireCd = xKigyoInfo(1, xIdx)
            apSendPath = xKigyoInfo(0, xIdx)
            apFlg = xKigyoInfo(3, xIdx)
            If Dir(apSendPath & "unsyokuzai.dat") <> "" Then
                If reName(apSendPath & "unsyokuzai.dat") Then
                'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
                Call csPutLog("Main", "FTP受信確認OK", "gmpb00", CInt(agLogFlg))
                    apDataFlg = True
                    '食材未承認ﾃﾞｰﾀ抽出起動
                    If Not (GMPB00_Main) Then xErr = True
                End If
            End If
        Next
    Case Else
        Call csPutLog("Main", dbErrDescription, "Err_gmpb00")
        GoTo ErrorHandler
    End Select
    
    If (xErr) Then GoTo ErrorHandler
    
    '正常時はﾃﾞｰﾀ有の場合のみﾒｰﾙ送信
    If apDataFlg Then
        '終了ログ出力
        apEndTime = Format(Now, "yyyy/mm/dd hh:nn:ss") '終了時間取得
        Call csInsBatchLog("GMPB00", apStartTime, apEndTime, CStr(dbErrDescription))
        Call asSetLogData(apStartTime, apEndTime)
        Call csLMailSet(agstrLogData())
    End If
    
    'ﾃﾞｰﾀﾍﾞｰｽ切断
    Call cfCloseDatabase
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("Main", "処理終了", "gmpb00", CInt(agLogFlg))
    
Exit Sub

ErrorHandler:
    
    '終了ログ出力
    apEndTime = Format(Now, "yyyy/mm/dd hh:nn:ss") '終了時間取得
    Call csInsBatchLog("GMPB00", apStartTime, apEndTime, CStr(dbErrDescription))
    Call asSetLogData(apStartTime, apEndTime)
    Call csLMailSet(agstrLogData())
    
    'ﾃﾞｰﾀﾍﾞｰｽ切断
    Call cfCloseDatabase
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("Main", "処理終了(異常終了)", "gmpb00", CInt(agLogFlg))
    
End Sub

Private Function GMPB00_Main() As Boolean
'************************************************************************
'* 関数名　　: GMPB00_Main()
'* 版数　　　: 001
'* 機能概要　: 食材ｱﾝﾏｯﾁﾃﾞｰﾀ抽出(仕入先単位処理)
'* 引数　　　:
'* 戻り値　　:
'* 備考　　　:
'* 更新履歴　: 2004/08/19 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xShiire() As String
Dim xSql As String
Dim xIdx As Integer

    GMPB00_Main = False
    
    
    If apFlg = 1 Then
        xSql = "SELECT 仕入先CD FROM M_仕入先"
        xSql = xSql & " WHERE 受注ﾃﾞｰﾀｻｰﾊﾞｰﾊﾟｽ='" & apSendPath & "'"
        If cDaoSel2Mem(xSql, xShiire()) <> SQL_SUCCESS Then
            Call csPutLog("GMPB00_Main", dbErrDescription, "gmpb00", CInt(agLogFlg))
            Exit Function
        End If
    Else
        ReDim xShiire(0, 0)
        xShiire(0, 0) = apShiireCd
    End If
    
    For xIdx = 0 To UBound(xShiire, 2)
        apShiireCd = CCur(xShiire(0, xIdx))
        'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
        Call csPutLog("GMPB00_Main", "抽出対象仕入先【" & apShiireCd & "】 ﾌﾗｸﾞ(" & apFlg & ")", "gmpb00", CInt(agLogFlg))
    
        '食材ｱﾝﾏｯﾁﾃﾞｰﾀ取得
        If afGetData = False Then Exit Function
        '一時作業ファイル出力
        If afMakeDat(xIdx) = False Then Exit Function
    Next
    
    '食材未承認ﾃﾞｰﾀファイルの移動と名前の変更
    If afRenameFile = False Then Exit Function
    
    GMPB00_Main = True
    
End Function

Private Function afGetData() As Boolean
'************************************************************************
'*  関数名　　: Private Function afGetData() As Boolean
'*  版数　　　: 001
'*  機能概要　: 食材ｱﾝﾏｯﾁﾃﾞｰﾀ取得
'*  引数　　　:
'*  戻り値　　: True : 成功 ,False : 異常終了
'*  備考　　　:
'*  更新履歴　: 2004/08/19 Ver 001 版数を001とする  by 山村
'*            : 2005/08/19 Rev5.8.19 ファイルフォーマット変更対応 by 安倍
'*            : Rev 19.4.5 No.18_015 軽減税率対応(s-57)  by 藤本
'*            : Rev 20.8.3 【保守対応】No.178 FTP食材アンマッチデータ抽出の条件を変更(s-967) by 吉村み
'************************************************************************
Dim xTempTbl() As String
'システム日付より半年前の日時を取得
Dim xLatestUpdateLimit As String: xLatestUpdateLimit = Format(DateAdd("m", -6, Now), "yyyy/MM/dd hh:mm:ss")
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afGetData", "食材ｱﾝﾏｯﾁﾃﾞｰﾀ取得", "gmpb00", CInt(agLogFlg))
    
    afGetData = False
    
    adoConn.CommandTimeout = 120

    '食材未承認ﾃﾞｰﾀの取得
    dbSQL = "SELECT   M_業者企業食材.業者CD"
    dbSQL = dbSQL & ",M_業者企業食材.業者食材CD"
    dbSQL = dbSQL & ",M_業者企業食材.企業CD"
    dbSQL = dbSQL & ",M_業者企業食材.企業食材CD"
    dbSQL = dbSQL & ",M_業者企業食材.取扱開始日"
    dbSQL = dbSQL & ",M_業者企業食材.取扱終了日"
    dbSQL = dbSQL & ",M_業者企業食材.新単価開始日"
    dbSQL = dbSQL & ",M_業者企業食材.本部旧売価"
    dbSQL = dbSQL & ",M_業者企業食材.本部新売価"
    dbSQL = dbSQL & ",M_業者企業食材.店舗旧売価"
    dbSQL = dbSQL & ",M_業者企業食材.店舗新売価"        '10
    dbSQL = dbSQL & ",M_業者企業食材.単価単位"
    dbSQL = dbSQL & ",M_業者企業食材.発注入数"
    dbSQL = dbSQL & ",M_業者企業食材.発注単位"
    dbSQL = dbSQL & ",M_業者企業食材.消費税区分"
    dbSQL = dbSQL & ",M_業者企業食材.発注区分"
    dbSQL = dbSQL & ",M_業者企業食材.物流区分"
    dbSQL = dbSQL & ",M_業者企業食材.諸口区分"
    dbSQL = dbSQL & ",M_業者企業食材.相場品区分"
    dbSQL = dbSQL & ",M_業者企業食材.業者食材名称"
    dbSQL = dbSQL & ",M_業者企業食材.業者食材ｶﾅ名称"    ' 20
    dbSQL = dbSQL & ",M_業者企業食材.規格"
    dbSQL = dbSQL & ",M_業者企業食材.規格ｶﾅ名称"
    dbSQL = dbSQL & ",ISNULL(M_企業食材.企業食材名称,M_業者企業食材.企業食材名称)"
    dbSQL = dbSQL & ",ISNULL(M_企業食材.企業食材ｶﾅ名称,M_業者企業食材.企業食材ｶﾅ名称)"
    dbSQL = dbSQL & ",ISNULL(M_企業食材.大分類CD,0)"
    dbSQL = dbSQL & ",ISNULL(M_企業食材.中分類CD,0)"
    dbSQL = dbSQL & ",M_業者企業食材.業者新単価開始日"              '27
    dbSQL = dbSQL & ",M_業者企業食材.業者本部旧売価"
    dbSQL = dbSQL & ",M_業者企業食材.業者本部新売価"
    dbSQL = dbSQL & ",M_業者企業食材.業者店舗旧売価"
    dbSQL = dbSQL & ",M_業者企業食材.業者店舗新売価"
    dbSQL = dbSQL & ",M_業者企業食材.業者単価単位"
    dbSQL = dbSQL & ",M_業者企業食材.業者発注入数"
    dbSQL = dbSQL & ",M_業者企業食材.業者発注単位"
    dbSQL = dbSQL & ",M_業者企業食材.業者消費税区分"
    dbSQL = dbSQL & ",M_業者企業食材.業者発注区分"
    dbSQL = dbSQL & ",M_業者企業食材.業者物流区分"
    dbSQL = dbSQL & ",M_業者企業食材.業者相場品区分"
    dbSQL = dbSQL & ",M_業者企業食材.大分類CD"
    dbSQL = dbSQL & ",M_業者企業食材.中分類CD"                  '40
    dbSQL = dbSQL & ",IsNull(M_業者企業食材.修正日付,M_業者企業食材.登録日付)"
    dbSQL = dbSQL & ",M_業者企業食材.企業反映日付"
    dbSQL = dbSQL & ",M_企業仕入先.業者委任ﾌﾗｸﾞ"
    dbSQL = dbSQL & ", M_業者企業食材.業者店舗旧単価適用区分 "
    dbSQL = dbSQL & ", M_業者企業食材.業者店舗新単価適用区分 "
    dbSQL = dbSQL & ", M_業者企業食材.店舗旧単価適用区分 "
    dbSQL = dbSQL & ", M_業者企業食材.店舗新単価適用区分 "
    dbSQL = dbSQL & ", M_業者企業食材.配送パターンCD "
    dbSQL = dbSQL & ", M_業者企業食材.企業食材名称 "
    dbSQL = dbSQL & ", M_業者企業食材.企業食材ｶﾅ名称 "      ' 50
    dbSQL = dbSQL & ", M_業者企業食材.諸口区分 "
    dbSQL = dbSQL & ", 承認履歴.ステータス "
    dbSQL = dbSQL & ", CASE WHEN ISNULL(M_業者企業食材.業者新消費税区分開始日, '') = '' THEN '9999/99/99' ELSE M_業者企業食材.業者新消費税区分開始日 END "
    dbSQL = dbSQL & ", M_業者企業食材.業者新消費税区分 "
    dbSQL = dbSQL & ", CASE WHEN ISNULL(M_業者企業食材.新消費税区分開始日, '') = '' THEN '9999/99/99' ELSE M_業者企業食材.新消費税区分開始日 END "
    dbSQL = dbSQL & ", M_業者企業食材.新消費税区分 "
    dbSQL = dbSQL & ", M_業者企業食材.食材ID "
    dbSQL = dbSQL & " FROM M_業者企業食材"
    dbSQL = dbSQL & " LEFT JOIN M_企業食材"
    dbSQL = dbSQL & "   ON M_業者企業食材.企業CD = M_企業食材.企業CD"
    dbSQL = dbSQL & "  AND M_業者企業食材.企業食材CD = M_企業食材.企業食材CD"
    dbSQL = dbSQL & " LEFT JOIN ( "
    dbSQL = dbSQL & "   SELECT "
    dbSQL = dbSQL & "      食材ID "
    dbSQL = dbSQL & "    , ステータス "
    dbSQL = dbSQL & "   FROM M_業者企業食材_承認履歴 "
    dbSQL = dbSQL & "   WHERE "
    dbSQL = dbSQL & "     EXISTS ( "
    dbSQL = dbSQL & "       SELECT "
    dbSQL = dbSQL & "          * "
    dbSQL = dbSQL & "       FROM M_業者企業食材_承認履歴 TMP "
    dbSQL = dbSQL & "       WHERE "
    dbSQL = dbSQL & "         TMP.食材ID = M_業者企業食材_承認履歴.食材ID "
    dbSQL = dbSQL & "       GROUP BY "
    dbSQL = dbSQL & "         食材ID "
    dbSQL = dbSQL & "       HAVING "
    dbSQL = dbSQL & "         MAX(TMP.更新日時) = M_業者企業食材_承認履歴.更新日時 "
    dbSQL = dbSQL & "     ) "
    dbSQL = dbSQL & " ) AS 承認履歴 "
    dbSQL = dbSQL & "   ON 承認履歴.食材ID = M_業者企業食材.食材ID "
    dbSQL = dbSQL & " INNER JOIN M_企業仕入先"
    dbSQL = dbSQL & "   ON M_業者企業食材.企業CD = M_企業仕入先.企業CD"
    dbSQL = dbSQL & "  AND M_業者企業食材.業者CD = M_企業仕入先.仕入先CD"
    dbSQL = dbSQL & " WHERE M_業者企業食材.業者CD = " & apShiireCd
    dbSQL = dbSQL & "   AND (( "
    dbSQL = dbSQL & "  ( M_業者企業食材.企業反映日付 < CASE WHEN M_業者企業食材.修正日付 IS NULL THEN M_業者企業食材.登録日付 ELSE M_業者企業食材.修正日付 END"
    dbSQL = dbSQL & "    OR  M_業者企業食材.企業反映日付 IS NULL"
    dbSQL = dbSQL & "    OR  M_業者企業食材.新単価開始日 <> M_業者企業食材.業者新単価開始日"
    dbSQL = dbSQL & "    OR  M_業者企業食材.本部旧売価 <> M_業者企業食材.業者本部旧売価"
    dbSQL = dbSQL & "    OR  M_業者企業食材.本部新売価 <> M_業者企業食材.業者本部新売価"
    dbSQL = dbSQL & "    OR  M_業者企業食材.店舗旧売価 <> M_業者企業食材.業者店舗旧売価"
    dbSQL = dbSQL & "    OR  M_業者企業食材.店舗新売価 <> M_業者企業食材.業者店舗新売価"
    dbSQL = dbSQL & "    OR  M_業者企業食材.発注入数 <> M_業者企業食材.業者発注入数"
    dbSQL = dbSQL & "    OR  M_業者企業食材.消費税区分 <> M_業者企業食材.業者消費税区分"
    dbSQL = dbSQL & "    OR  M_業者企業食材.新消費税区分 <> M_業者企業食材.業者新消費税区分"
    dbSQL = dbSQL & "    OR (CASE WHEN ISNULL(M_業者企業食材.新消費税区分開始日, '') = '' THEN '9999/99/99' ELSE M_業者企業食材.新消費税区分開始日 END)"
    dbSQL = dbSQL & "     <> (CASE WHEN ISNULL(M_業者企業食材.業者新消費税区分開始日, '') = '' THEN '9999/99/99' ELSE M_業者企業食材.業者新消費税区分開始日 END) "
    dbSQL = dbSQL & "    OR  M_業者企業食材.発注区分 <> M_業者企業食材.業者発注区分"
    dbSQL = dbSQL & "    OR  M_業者企業食材.物流区分 <> M_業者企業食材.業者物流区分"
    dbSQL = dbSQL & "    OR  M_業者企業食材.相場品区分 <> M_業者企業食材.業者相場品区分"
    dbSQL = dbSQL & "    OR  M_業者企業食材.業者店舗旧単価適用区分 <> M_業者企業食材.業者店舗新単価適用区分 "
    dbSQL = dbSQL & "    OR  M_業者企業食材.店舗旧単価適用区分 <> M_業者企業食材.店舗新単価適用区分 "
    dbSQL = dbSQL & "    OR  (M_企業仕入先.業者委任ﾌﾗｸﾞ=1"
    dbSQL = dbSQL & "    AND  M_業者企業食材.大分類CD <> M_企業食材.大分類CD"
    dbSQL = dbSQL & "    AND  M_業者企業食材.中分類CD <> M_企業食材.中分類CD"
    dbSQL = dbSQL & "    AND  M_業者企業食材.企業食材名称 <> M_企業食材.企業食材名称"
    dbSQL = dbSQL & "    AND  M_業者企業食材.企業食材ｶﾅ名称 <> M_企業食材.企業食材ｶﾅ名称))"
    '最新更新がシステム日付よりも半年以上前の食材は抽出対象外とする
    dbSQL = dbSQL & "    AND ( "
    dbSQL = dbSQL & "         ISNULL(M_業者企業食材.企業反映日付, '') > '" & xLatestUpdateLimit & "'"
    dbSQL = dbSQL & "      OR ISNULL(M_業者企業食材.確認日付, '')     > '" & xLatestUpdateLimit & "'"
    dbSQL = dbSQL & "      OR ISNULL(M_業者企業食材.修正日付, '')     > '" & xLatestUpdateLimit & "'"
    dbSQL = dbSQL & "      OR ISNULL(M_業者企業食材.登録日付, '')     > '" & xLatestUpdateLimit & "'"
    dbSQL = dbSQL & "    ) "
    dbSQL = dbSQL & "   ) "
    dbSQL = dbSQL & "   OR EXISTS ( "
    dbSQL = dbSQL & "     SELECT "
    dbSQL = dbSQL & "       食材ID "
    dbSQL = dbSQL & "     FROM "
    dbSQL = dbSQL & "       M_業者企業食材_店舗毎 "
    dbSQL = dbSQL & "     WHERE "
    dbSQL = dbSQL & "       ( "
    dbSQL = dbSQL & "         M_業者企業食材_店舗毎.企業反映日付 < CASE WHEN M_業者企業食材_店舗毎.修正日付 IS NULL THEN M_業者企業食材_店舗毎.登録日付 ELSE M_業者企業食材_店舗毎.修正日付 END "
    dbSQL = dbSQL & "         OR M_業者企業食材_店舗毎.企業反映日付 IS NULL "
    dbSQL = dbSQL & "         OR M_業者企業食材_店舗毎.業者適用開始日 <> M_業者企業食材_店舗毎.適用開始日 "
    dbSQL = dbSQL & "         OR M_業者企業食材_店舗毎.業者適用終了日 <> M_業者企業食材_店舗毎.適用終了日 "
    dbSQL = dbSQL & "         OR M_業者企業食材_店舗毎.業者新単価開始日 <> M_業者企業食材_店舗毎.新単価開始日 "
    dbSQL = dbSQL & "         OR M_業者企業食材_店舗毎.業者本部旧売価 <> M_業者企業食材_店舗毎.本部旧売価 "
    dbSQL = dbSQL & "         OR M_業者企業食材_店舗毎.業者本部新売価 <> M_業者企業食材_店舗毎.本部新売価 "
    dbSQL = dbSQL & "         OR M_業者企業食材_店舗毎.業者店舗旧売価 <> M_業者企業食材_店舗毎.店舗旧売価 "
    dbSQL = dbSQL & "         OR M_業者企業食材_店舗毎.業者店舗新売価 <> M_業者企業食材_店舗毎.店舗新売価 "
    dbSQL = dbSQL & "         OR M_業者企業食材_店舗毎.業者店舗旧単価適用区分 <> M_業者企業食材_店舗毎.店舗旧単価適用区分 "
    dbSQL = dbSQL & "         OR M_業者企業食材_店舗毎.業者店舗新単価適用区分 <> M_業者企業食材_店舗毎.店舗新単価適用区分 "
    dbSQL = dbSQL & "       ) "
    dbSQL = dbSQL & "       AND ( "
    dbSQL = dbSQL & "            ISNULL(M_業者企業食材_店舗毎.登録日付, '')     > '" & xLatestUpdateLimit & "'"
    dbSQL = dbSQL & "         OR ISNULL(M_業者企業食材_店舗毎.修正日付, '')     > '" & xLatestUpdateLimit & "'"
    dbSQL = dbSQL & "         OR ISNULL(M_業者企業食材_店舗毎.企業反映日付, '') > '" & xLatestUpdateLimit & "'"
    dbSQL = dbSQL & "       ) "
    dbSQL = dbSQL & "       AND "
    dbSQL = dbSQL & "         M_業者企業食材.食材ID = M_業者企業食材_店舗毎.食材ID "
    dbSQL = dbSQL & "   ) "
    dbSQL = dbSQL & "   ) "
    dbSQL = dbSQL & " ORDER BY M_業者企業食材.企業CD, M_業者企業食材.業者食材CD"
    Select Case cDaoSel2Mem(dbSQL, apSyoriData())
    Case SQL_NG
        Call asErrorSet(Replace(dbErrDescription, "'", ""))
        Call csPutLog("afGetData", dbErrDescription, "Err_gmpb00")
'        Call asErrorLog_text(6, Format(Now, "yyyy/mm/dd hh:nn:ss") & ":仕入先CD(" & apShiireCd & ") " & CStr(dbErrDescription), "err_gmpb00")
        Exit Function
    Case SQL_SUCCESS
        apSyokuzaiCnt = UBound(apSyoriData, 2) + 1
    Case Else
        apSyokuzaiCnt = 0
    End Select
    
    afGetData = True

End Function

Private Function afGetDataMesai6( apSyokuzaiId As String ) As Boolean
'************************************************************************
'*  関数名　　: Private Function afGetDataMeisai6() As Boolean
'*  版数　　　: 001
'*  機能概要　: 食材ｱﾝﾏｯﾁﾃﾞｰﾀ取得
'*  引数　　　:
'*  戻り値　　: True : 成功 ,False : 異常終了
'*  備考　　　:
'*  更新履歴　: 2023/04/27 Ver 001 版数を001とする  by 田中
'************************************************************************
Dim xTempTbl() As String
'システム日付より半年前の日時を取得
Dim xLatestUpdateLimit As String: xLatestUpdateLimit = Format(DateAdd("m", -6, Now), "yyyy/MM/dd hh:mm:ss")

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afGetDataMeisai6", "店舗毎食材（" & apSyokuzaiId & "）ｱﾝﾏｯﾁﾃﾞｰﾀ取得", "gmpb00", CInt(agLogFlg))
    
    afGetDataMesai6 = False
    
    adoConn.CommandTimeout = 120

    '食材未承認ﾃﾞｰﾀの取得
    dbSQL = "SELECT "
    dbSQL = dbSQL & "  M_業者企業食材_店舗毎.店舗CD "
    dbSQL = dbSQL & "  , M_業者企業食材_店舗毎.適用開始日 "
    dbSQL = dbSQL & "  , M_業者企業食材_店舗毎.適用終了日 "
    dbSQL = dbSQL & "  , M_業者企業食材_店舗毎.新単価開始日 "
    dbSQL = dbSQL & "  , M_業者企業食材_店舗毎.本部旧売価 "
    dbSQL = dbSQL & "  , M_業者企業食材_店舗毎.本部新売価 "
    dbSQL = dbSQL & "  , M_業者企業食材_店舗毎.店舗旧売価 "
    dbSQL = dbSQL & "  , M_業者企業食材_店舗毎.店舗新売価 "
    dbSQL = dbSQL & "FROM "
    dbSQL = dbSQL & "  M_業者企業食材_店舗毎 "
    dbSQL = dbSQL & "WHERE "
    dbSQL = dbSQL & "  M_業者企業食材_店舗毎.食材ID = " & apSyokuzaiId & " "
    dbSQL = dbSQL & "  AND ( "
    dbSQL = dbSQL & "    M_業者企業食材_店舗毎.企業反映日付 < CASE WHEN M_業者企業食材_店舗毎.修正日付 IS NULL THEN M_業者企業食材_店舗毎.登録日付 ELSE M_業者企業食材_店舗毎.修正日付 END "
    dbSQL = dbSQL & "    OR M_業者企業食材_店舗毎.企業反映日付 IS NULL "
    dbSQL = dbSQL & "    OR M_業者企業食材_店舗毎.業者適用開始日 <> M_業者企業食材_店舗毎.適用開始日 "
    dbSQL = dbSQL & "    OR M_業者企業食材_店舗毎.業者適用終了日 <> M_業者企業食材_店舗毎.適用終了日 "
    dbSQL = dbSQL & "    OR M_業者企業食材_店舗毎.業者新単価開始日 <> M_業者企業食材_店舗毎.新単価開始日 "
    dbSQL = dbSQL & "    OR M_業者企業食材_店舗毎.業者本部旧売価 <> M_業者企業食材_店舗毎.本部旧売価 "
    dbSQL = dbSQL & "    OR M_業者企業食材_店舗毎.業者本部新売価 <> M_業者企業食材_店舗毎.本部新売価 "
    dbSQL = dbSQL & "    OR M_業者企業食材_店舗毎.業者店舗旧売価 <> M_業者企業食材_店舗毎.店舗旧売価 "
    dbSQL = dbSQL & "    OR M_業者企業食材_店舗毎.業者店舗新売価 <> M_業者企業食材_店舗毎.店舗新売価 "
    dbSQL = dbSQL & "    OR M_業者企業食材_店舗毎.業者店舗旧単価適用区分 <> M_業者企業食材_店舗毎.店舗旧単価適用区分 "
    dbSQL = dbSQL & "    OR M_業者企業食材_店舗毎.業者店舗新単価適用区分 <> M_業者企業食材_店舗毎.店舗新単価適用区分 "
    dbSQL = dbSQL & "  ) "
    dbSQL = dbSQL & "  AND ( "
    dbSQL = dbSQL & "       ISNULL(M_業者企業食材_店舗毎.登録日付, '')     > '" & xLatestUpdateLimit & "' "
    dbSQL = dbSQL & "    OR ISNULL(M_業者企業食材_店舗毎.修正日付, '')     > '" & xLatestUpdateLimit & "' "
    dbSQL = dbSQL & "    OR ISNULL(M_業者企業食材_店舗毎.企業反映日付, '') > '" & xLatestUpdateLimit & "' "
    dbSQL = dbSQL & "  ) "
    dbSQL = dbSQL & "ORDER BY M_業者企業食材_店舗毎.店舗CD "
    Select Case cDaoSel2Mem(dbSQL, apMesai6Data())
    Case SQL_NG
        Call asErrorSet(Replace(dbErrDescription, "'", ""))
        Call csPutLog("afGetDataMeisai6", dbErrDescription, "Err_gmpb00")
        Exit Function
    Case SQL_SUCCESS
        apMesai6DataCnt = UBound(apMesai6Data, 2) + 1
    Case Else
        apMesai6DataCnt = 0
    End Select
    
    afGetDataMesai6 = True

End Function

Private Function afMakeDat(ByVal pIdx As Integer) As Boolean
'************************************************************************
'*  関数名　　: Private Function afMakeDat() As Boolean
'*  版数　　　: 001
'*  機能概要　: 食材ｱﾝﾏｯﾁﾃﾞｰﾀ(テキスト)を出力する
'*  引数　　　:
'*  戻り値　　: True : 成功 ,False : 異常終了
'*  備考　　　:
'*  更新履歴　: 2004/08/19 Ver 001 版数を001とする  by 山村
'************************************************************************

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afMakeDat", "食材ｱﾝﾏｯﾁﾃﾞｰﾀ(ﾃｷｽﾄ)を出力", "gmpb00", CInt(agLogFlg))

    '初期化
    afMakeDat = False
    
    '作業ファイル名設定
    apTempFile = CurDir & "\tmpunmuchsyokuzai.dat"
    
    'tmpファイルの消去
    If Dir(apTempFile) <> "" And pIdx = 0 Then
        Kill apTempFile
    End If
    
    'ファイルオープン
    apFreeFile = FreeFile
    Open apTempFile For Binary Access Write As apFreeFile

    'ファイルヘッダ出力
    If afMakeFile_Head = False Then GoTo Error_Proc
    
    '食材件数分ループ
    If apSyokuzaiCnt > 0 Then        '対象0件の場合は、ヘッダフッタのみ出力
        For apIdx = 0 To UBound(apSyoriData, 2)
            '明細１出力
            If afMakeTXT_MEISAI1 = False Then GoTo Error_Proc
            '明細２出力
            If afMakeTXT_MEISAI2 = False Then GoTo Error_Proc
            '明細３出力
            If afMakeTXT_MEISAI3 = False Then GoTo Error_Proc
            '明細４出力
            If afMakeTXT_MEISAI4 = False Then GoTo Error_Proc
            '明細５出力
            If afMakeTXT_MEISAI5 = False Then GoTo Error_Proc
            '明細６データ抽出
            If afGetDataMesai6(apSyoriData(57, apIdx)) = False Then GoTo Error_Proc
            
            '明細６データ件数を確認
            If apMesai6DataCnt <> 0 Then
                '明細６データ（店舗毎食材）件数分ループ
                For apIdxM06 = 0 To UBound(apMesai6Data, 2)
                    '明細６出力
                    If afMakeTXT_MEISAI6 = False Then GoTo Error_Proc
                Next
             End If
        Next
    End If
        
    'ファイルフッタ出力
    If afMakeFile_Foot = False Then GoTo Error_Proc
          
    'ファイルクローズ
    Close #apFreeFile
    
    '戻り値(正常終了)設定
    afMakeDat = True
    
    Exit Function
    
Error_Proc:

'    Call asErrorLog_text(9, Format(Now, "yyyy/mm/dd hh:nn:ss") & ":仕入先CD(" & apShiireCd & ") " & CStr(dbErrDescription), "err_gmpb00")
    Close #apFreeFile
    
    On Error GoTo 0
    
End Function

Private Function afMakeFile_Head() As Boolean
'************************************************************************
'*  関数名　　: Private Function afMakeFile_Head As Boolean
'*  版数　　　: 001
'*  機能概要　: ファイルヘッダ出力
'*  引数　　　:
'*  戻り値　　: True : 成功 ,False : 異常終了
'*  備考　　　:
'*  更新履歴　: 2004/08/19 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim FileHead As FTP_HEAD
Dim xFilelength As Long

On Error GoTo ErrorHandler

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afMakeFile_Head", "ﾌｧｲﾙﾍｯﾀﾞ出力", "gmpb00", CInt(agLogFlg))

    '初期化
    afMakeFile_Head = False
    FTP_SYORI_DATE = Format(Now, "yyyymmdd")
    FTP_SYORI_TIME = Format(Now, "hhmmss")

    'ファイルヘッダ出力
    FileHead.Kubun = "F"
    FileHead.Syubetu = "00"
    FileHead.SyoriDate = FTP_SYORI_DATE
    FileHead.Time = FTP_SYORI_TIME
    FileHead.KigyoCd = Format(apShiireCd, "00000000")
    FileHead.Bikou = Space(103) & Chr(13) & Chr(10)
    xFilelength = LOF(apFreeFile)
    Put apFreeFile, xFilelength + 1, FileHead
'    Put apFreeFile, 1, FileHead
    
    afMakeFile_Head = True
    
Exit Function

ErrorHandler:
    
    dbErrDescription = Replace(Err.Description, "'", "")
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afMakeFile_Head", dbErrDescription, "Err_gmpb00")
'    Call asErrorLog_text(0, Format(Now, "yyyy/mm/dd hh:nn:ss") & ":仕入先CD(" & apShiireCd & ") " & CStr(dbErrDescription), "err_gmpb00")
    On Error GoTo 0

End Function

Private Function afMakeFile_Foot() As Boolean
'************************************************************************
'*  関数名　　: Private Function afMakeFile_Foot As Boolean
'*  版数　　　: 001
'*  機能概要　: ファイルフッタ出力
'*  引数　　　:
'*  戻り値　　: True : 成功 ,False : 異常終了
'*  備考　　　:
'*  更新履歴　: 2004/08/19 Ver 001 版数を001とする  by 山村
'*            : 2005/08/19 Rev5.8.19 ファイルフォーマット変更対応 by 安倍
'************************************************************************
Dim FileFoot As FTP_FOOT
Dim xFilelength As Long

On Error GoTo ErrorHandler

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afMakeFile_Foot", "ﾌｧｲﾙﾌｯﾀ作成", "gmpb00", CInt(agLogFlg))

    afMakeFile_Foot = False

    'ファイルヘッダ出力
    FileFoot.Kubun = "E"
    FileFoot.Syubetu = "00"
    FileFoot.SyoriDate = FTP_SYORI_DATE
    FileFoot.Time = FTP_SYORI_TIME
    FileFoot.KigyoCd = Format(apShiireCd, "00000000")
    FileFoot.Kensu = Format(apSyokuzaiCnt * 5, "000000")
    FileFoot.Bikou = Space(97) & Chr(13) & Chr(10)
    xFilelength = LOF(apFreeFile)
    Put apFreeFile, xFilelength + 1, FileFoot
    
    afMakeFile_Foot = True
    
Exit Function

ErrorHandler:
    
    dbErrDescription = Replace(Err.Description, "'", "")
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afMakeFile_Foot", dbErrDescription, "gmpb00", CInt(agLogFlg))
    'Call asErrorLog_text(4, Format(Now, "yyyy/mm/dd hh:nn:ss") & ":仕入先CD(" & apShiireCd & ") " & CStr(dbErrDescription), "err_gmpb00")
    On Error GoTo 0

End Function

Private Function afMakeTXT_MEISAI1() As Boolean
'************************************************************************
'*  関数名　　: Private Function afMakeTXT_MEISAI1() As Boolean
'*  版数　　　: 001
'*  機能概要　: 食材ﾃﾞｰﾀ明細１出力
'*  引数　　　:
'*  戻り値　　: True : 成功 ,False : 異常終了
'*  備考　　　:
'*  更新履歴　: 2004/08/19 Ver 001 版数を001とする  by 山村
'*            : 2005/08/19 Rev5.8.19 ファイルフォーマット変更対応 by 安倍
'*            : Rev 19.4.5 No.18_015 軽減税率対応(s-57)  by 藤本
'************************************************************************
Dim TxtMeisai1 As TXT_MEISAI1
Dim xFilelength As Long
Dim xUnmuch As Integer

On Error GoTo ErrorHandler

    afMakeTXT_MEISAI1 = False
    
    'デフォルトは単価関連ｱﾝﾏｯﾁの区分値とする
    xUnmuch = 2
    
    If Not IsNull(apSyoriData(52, apIdx)) And (apSyoriData(52, apIdx) = "9" Or apSyoriData(52, apIdx) = "8") Then
        '食材却下
        xUnmuch = 4
    ElseIf IsNull(apSyoriData(41, apIdx)) Or apSyoriData(41, apIdx) = "" Then
        '業者未確認(新規食材_企業登録)
        xUnmuch = 1
    ElseIf IsNull(apSyoriData(42, apIdx)) Or apSyoriData(42, apIdx) = "" Then
        '企業未承認(新規食材)
        xUnmuch = 0
    ElseIf apSyoriData(42, apIdx) < apSyoriData(41, apIdx) Then
        '修正食材未承認
        xUnmuch = 3
    End If
    
    '食材未承認ﾃﾞｰﾀ明細１出力
    TxtMeisai1.Kubun = "M"
    TxtMeisai1.Syubetu = "01"
    TxtMeisai1.GyosyaCd = Format(apSyoriData(0, apIdx), "00000000")
    TxtMeisai1.GyosyaSCd = apSyoriData(1, apIdx) & Space(Len(TxtMeisai1.GyosyaSCd) - LenMbcs(apSyoriData(1, apIdx)))
    TxtMeisai1.KigyoCd = Format(apSyoriData(2, apIdx), "00000000")
    TxtMeisai1.KigyoSCd = apSyoriData(3, apIdx) & Space(Len(TxtMeisai1.KigyoSCd) - LenMbcs(apSyoriData(3, apIdx)))
    TxtMeisai1.ToriSDay = Format(Replace(apSyoriData(4, apIdx), "/", ""), "00000000")
    TxtMeisai1.ToriEDay = Format(Replace(apSyoriData(5, apIdx), "/", ""), "00000000")
    TxtMeisai1.GTankaSDay = Format(Replace(apSyoriData(6, apIdx), "/", ""), "00000000")
    TxtMeisai1.GHOBaika = Format(CCur(apSyoriData(7, apIdx)) * 100, "000000000")
    TxtMeisai1.GHNBaika = Format(CCur(apSyoriData(8, apIdx)) * 100, "000000000")
    TxtMeisai1.GTOBaika = Format(CCur(apSyoriData(9, apIdx)) * 100, "000000000")
    TxtMeisai1.GTNBaika = Format(CCur(apSyoriData(10, apIdx)) * 100, "000000000")
    TxtMeisai1.GTankaTani = Format(apSyoriData(11, apIdx), "0000")
    TxtMeisai1.GIrisu = Format(CCur(apSyoriData(12, apIdx)) * 1000, "000000000")
    TxtMeisai1.GHacchuTani = Format(apSyoriData(13, apIdx), "0000")
    TxtMeisai1.GZei = Format(apSyoriData(14, apIdx), "0")
    TxtMeisai1.GHacchu = Format(apSyoriData(15, apIdx), "0")
    TxtMeisai1.GButuryu = Format(apSyoriData(16, apIdx), "0")
    TxtMeisai1.Syokuti = Format(apSyoriData(17, apIdx), "0")
    TxtMeisai1.GSoubahin = Format(apSyoriData(18, apIdx), "0")
    TxtMeisai1.Unmuch = xUnmuch & Chr(13) & Chr(10)
    xFilelength = LOF(apFreeFile)
    Put apFreeFile, xFilelength + 1, TxtMeisai1
    
    afMakeTXT_MEISAI1 = True
    
Exit Function

ErrorHandler:
    
    dbErrDescription = Replace(Err.Description, "'", "")
     'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afMakeTXT_MEISAI1", dbErrDescription, "Err_gmpb00")
'    Call asErrorLog_text(1, Format(Now, "yyyy/mm/dd hh:nn:ss") & ":仕入先CD(" & apShiireCd & ") " & CStr(dbErrDescription), "err_gmpb00")
    On Error GoTo 0

End Function

Private Function afMakeTXT_MEISAI2() As Boolean
'************************************************************************
'*  関数名　　: Private Function afMakeTXT_MEISAI2() As Boolean
'*  版数　　　: 001
'*  機能概要　: 食材ﾃﾞｰﾀ明細２出力
'*  引数　　　:
'*  戻り値　　: True : 成功 ,False : 異常終了
'*  備考　　　:
'*  更新履歴　: 2004/08/19 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim TxtMeisai2 As TXT_MEISAI2
Dim xFilelength As Long
Dim xStr As String

On Error GoTo ErrorHandler

    afMakeTXT_MEISAI2 = False
    
    '食材未承認ﾃﾞｰﾀ明細２出力
    TxtMeisai2.Kubun = "M"
    TxtMeisai2.Syubetu = "02"
    TxtMeisai2.GyosyaNm = apSyoriData(19, apIdx) & Space(Len(TxtMeisai2.GyosyaNm) - LenMbcs(apSyoriData(19, apIdx)))
    TxtMeisai2.GyosyaKNm = apSyoriData(20, apIdx) & Space(Len(TxtMeisai2.GyosyaKNm) - LenMbcs(apSyoriData(20, apIdx)))
    TxtMeisai2.Kikaku = apSyoriData(21, apIdx) & Space(Len(TxtMeisai2.Kikaku) - LenMbcs(apSyoriData(21, apIdx)))
    TxtMeisai2.KikakuKNm = apSyoriData(22, apIdx) & Space(Len(TxtMeisai2.KikakuKNm) - LenMbcs(apSyoriData(22, apIdx)))
    TxtMeisai2.Bikou = Space(5) & Chr(13) & Chr(10)
    xFilelength = LOF(apFreeFile)
    Put apFreeFile, xFilelength + 1, TxtMeisai2
    
    afMakeTXT_MEISAI2 = True
    
Exit Function

ErrorHandler:
    
    dbErrDescription = Replace(Err.Description, "'", "")
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afMakeTXT_MEISAI2", dbErrDescription, "Err_gmpb00")
    
'    Call asErrorLog_text(2, Format(Now, "yyyy/mm/dd hh:nn:ss") & ":仕入先CD(" & apShiireCd & ") " & CStr(dbErrDescription), "err_gmpb00")
    On Error GoTo 0

End Function

Private Function afMakeTXT_MEISAI3() As Boolean
'************************************************************************
'*  関数名　　: Private Function afMakeTXT_MEISAI3() As Boolean
'*  版数　　　: 001
'*  機能概要　: 食材ﾃﾞｰﾀ明細３出力
'*  引数　　　:
'*  戻り値　　: True : 成功 ,False : 異常終了
'*  備考　　　:
'*  更新履歴　: 2004/08/19 Ver 001 版数を001とする  by 山村
'*            : 2005/08/19 Rev5.8.19 ファイルフォーマット変更対応 by 安倍
'************************************************************************
Dim TxtMeisai3 As TXT_MEISAI3
Dim xFilelength As Long
Dim xStr As String

On Error GoTo ErrorHandler

    afMakeTXT_MEISAI3 = False
    
    '食材未承認ﾃﾞｰﾀ明細３出力
    TxtMeisai3.Kubun = "M"
    TxtMeisai3.Syubetu = "03"
    TxtMeisai3.KigyoSNm = apSyoriData(23, apIdx) & Space(Len(TxtMeisai3.KigyoSNm) - LenMbcs(apSyoriData(23, apIdx)))
    TxtMeisai3.KigyoSKNm = apSyoriData(24, apIdx) & Space(Len(TxtMeisai3.KigyoSKNm) - LenMbcs(apSyoriData(24, apIdx)))
    TxtMeisai3.NSDay = "99999999"
    TxtMeisai3.NShiireCd = "00000000"
    TxtMeisai3.NNShiireCd = "00000000"
    TxtMeisai3.DBunruiCd = Format(apSyoriData(25, apIdx), "0000")
    TxtMeisai3.TBunruiCd = Format(apSyoriData(26, apIdx), "0000")
    TxtMeisai3.OldTankaTekiyouKbn = Format(apSyoriData(46, apIdx), "0")
    TxtMeisai3.NewTankaTekiyouKbn = Format(apSyoriData(47, apIdx), "0")
    TxtMeisai3.HaisoPatternCd = Format(apSyoriData(48, apIdx), "0000")
    TxtMeisai3.Bikou = Space(7) & Chr(13) & Chr(10)
    xFilelength = LOF(apFreeFile)
    Put apFreeFile, xFilelength + 1, TxtMeisai3
    
    afMakeTXT_MEISAI3 = True
    
Exit Function

ErrorHandler:
    
    dbErrDescription = Replace(Err.Description, "'", "")
    Call csPutLog("afMakeTXT_MEISAI3", dbErrDescription, "Err_gmpb00")
'    Call asErrorLog_text(3, Format(Now, "yyyy/mm/dd hh:nn:ss") & ":仕入先CD(" & apShiireCd & ") " & CStr(dbErrDescription), "err_gmpb00")
    On Error GoTo 0

End Function

Private Function afMakeTXT_MEISAI4() As Boolean
'************************************************************************
'*  関数名　　: Private Function afMakeTXT_MEISAI4() As Boolean
'*  版数　　　: 001
'*  機能概要　: 食材ﾃﾞｰﾀ明細４出力
'*  引数　　　:
'*  戻り値　　: True : 成功 ,False : 異常終了
'*  備考　　　:
'*  更新履歴　: 2005/08/19 Ver 001 版数を001とする by 安倍
'*            : Rev 19.4.5 No.18_015 軽減税率対応(s-57)  by 藤本
'************************************************************************
    Dim TxtMeisai4 As TXT_MEISAI4
    Dim xFilelength As Long
    Dim xStr As String

    On Error GoTo ErrorHandler

    afMakeTXT_MEISAI4 = False
    
    ' 出力データを構造体に設定
    With TxtMeisai4
        .Kubun = "M"
        .Syubetu = "04"
        .GHOBaika = Format(CCur(apSyoriData(28, apIdx)) * 100, "000000000")
        .GHNBaika = Format(CCur(apSyoriData(29, apIdx)) * 100, "000000000")
        .GTOBaika = Format(CCur(apSyoriData(30, apIdx)) * 100, "000000000")
        .GTNBaika = Format(CCur(apSyoriData(31, apIdx)) * 100, "000000000")
        .GTankaTani = Format(apSyoriData(32, apIdx), "0000")
        .GIrisu = Format(CCur(apSyoriData(33, apIdx)) * 1000, "000000000")
        .GHacchuTani = Format(apSyoriData(34, apIdx), "0000")
        .GZei = Format(apSyoriData(35, apIdx), "0")
        .GHacchu = Format(apSyoriData(36, apIdx), "0")
        .GButuryu = Format(apSyoriData(37, apIdx), "0")
        .Syokuti = Format(apSyoriData(51, apIdx), "0")
        .GSoubahin = Format(apSyoriData(38, apIdx), "0")
        .OldTankaTekiyouKbn = Format(apSyoriData(44, apIdx), "0")
        .NewTankaTekiyouKbn = Format(apSyoriData(45, apIdx), "0")
        .GyoshaNewTaxKubunStartDate = Format(Replace(apSyoriData(53, apIdx), "/", ""), "00000000")
        .GyoshaNewTaxKubun = Format(apSyoriData(54, apIdx), "0")
        .Bikou = Space(56) & Chr(13) & Chr(10)
    End With
    
    xFilelength = LOF(apFreeFile)
    Put apFreeFile, xFilelength + 1, TxtMeisai4
    
    afMakeTXT_MEISAI4 = True
    Exit Function

ErrorHandler:
    
    dbErrDescription = Replace(Err.Description, "'", "")
    Call csPutLog("afMakeTXT_MEISAI4", dbErrDescription, "Err_gmpb00")
    On Error GoTo 0
End Function

Private Function afMakeTXT_MEISAI5() As Boolean
'************************************************************************
'*  関数名　　: Private Function afMakeTXT_MEISAI5() As Boolean
'*  版数　　　: 001
'*  機能概要　: 食材ﾃﾞｰﾀ明細５出力
'*  引数　　　:
'*  戻り値　　: True : 成功 ,False : 異常終了
'*  備考　　　:
'*  更新履歴　: 2005/08/19 Ver 001 版数を001とする by 安倍
'*            : Rev 19.4.5 No.18_015 軽減税率対応(s-57)  by 藤本
'************************************************************************
    Dim TxtMeisai5 As TXT_MEISAI5
    Dim xFilelength As Long
    Dim xStr As String

    On Error GoTo ErrorHandler

    afMakeTXT_MEISAI5 = False
    
    ' 出力データを構造体に設定
    With TxtMeisai5
        .Kubun = "M"
        .Syubetu = "05"
        .KigyoSNm = apSyoriData(49, apIdx) & Space(Len(.KigyoSNm) - LenMbcs(apSyoriData(49, apIdx)))
        .KigyoSKNm = apSyoriData(50, apIdx) & Space(Len(.KigyoSKNm) - LenMbcs(apSyoriData(50, apIdx)))
        .DBunruiCd = Format(apSyoriData(39, apIdx), "0000")
        .TBunruiCd = Format(apSyoriData(40, apIdx), "0000")
        .NewTaxKubunStartDate = Format(Replace(apSyoriData(55, apIdx), "/", ""), "00000000")
        .NewTaxKubun = Format(apSyoriData(56, apIdx), "0")
        .Bikou = Space(28) & Chr(13) & Chr(10)
    End With
    
    xFilelength = LOF(apFreeFile)
    Put apFreeFile, xFilelength + 1, TxtMeisai5
    
    afMakeTXT_MEISAI5 = True
    Exit Function

ErrorHandler:
    
    dbErrDescription = Replace(Err.Description, "'", "")
    Call csPutLog("afMakeTXT_MEISAI5", dbErrDescription, "Err_gmpb00")
    On Error GoTo 0
End Function

Private Function afMakeTXT_MEISAI6() As Boolean
'************************************************************************
'*  関数名　　: Private Function afMakeTXT_MEISAI6() As Boolean
'*  版数　　　: 001
'*  機能概要　: 食材ﾃﾞｰﾀ明細６出力
'*  引数　　　:
'*  戻り値　　: True : 成功 ,False : 異常終了
'*  備考　　　:
'*  更新履歴　: Rev 23.4.24 Ver 001 版数を001とする by 田中
'************************************************************************
    Dim TxtMeisai6 As TXT_MEISAI6
    Dim xFilelength As Long
    Dim xStr As String

    On Error GoTo ErrorHandler

    afMakeTXT_MEISAI6 = False
    
    ' 出力データを構造体に設定
    With TxtMeisai6
        .Kubun = "M"
        .Syubetu = "06"
        .TenpoCd = Format(apMesai6Data(0, apIdxM06), "0000")
        .TekiyoSDay = Format(Replace(apMesai6Data(1, apIdxM06), "/", ""), "00000000")
        .TekiyoEDay = Format(Replace(apMesai6Data(2, apIdxM06), "/", ""), "00000000")
        .NTankaSDay = Format(Replace(apMesai6Data(3, apIdxM06), "/", ""), "00000000")
        .HonbuOBaika = Format(CCur(apMesai6Data(4, apIdxM06)) * 100, "000000000")
        .HonbuNBaika = Format(CCur(apMesai6Data(5, apIdxM06)) * 100, "000000000")
        .TenpoOBaika = Format(CCur(apMesai6Data(6, apIdxM06)) * 100, "000000000")
        .TenpoNBaika = Format(CCur(apMesai6Data(7, apIdxM06)) * 100, "000000000")
        .Bikou = Space(61) & Chr(13) & Chr(10)
    End With
    
    xFilelength = LOF(apFreeFile)
    Put apFreeFile, xFilelength + 1, TxtMeisai6
    
    afMakeTXT_MEISAI6 = True
    Exit Function

ErrorHandler:
    
    dbErrDescription = Replace(Err.Description, "'", "")
    Call csPutLog("afMakeTXT_MEISAI6", dbErrDescription, "Err_gmpb00")
    On Error GoTo 0
End Function


Private Function afRenameFile() As Boolean
'************************************************************************
'*  関数名　　: Private Function afRenameFile() As Boolean
'*  版数　　　: 001
'*  機能概要　: 食材ﾃﾞｰﾀファイルの移動と名前の変更
'*  引数　　　:
'*  戻り値　　:
'*  備考　　　:
'*  更新履歴　: 2002/11/15 Ver 001 版数を001とする  by 山村
'************************************************************************
On Error GoTo ErrorHandler
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afRenameFile", "ﾌｧｲﾙﾘﾈｰﾑ", "gmpb00", CInt(agLogFlg))
    
    afRenameFile = False
    
    '送信用フォルダ存在チェック
    If Dir(apSendPath, vbDirectory) = "" Then
        MkDir apSendPath
    End If
    
    '食材未承認ﾃﾞｰﾀファイルの移動と名前の変更
    If Dir(apSendPath & "unmuchsyokuzai.dat") <> "" Then
        'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
        Call csPutLog("afRenameFile", "ﾌｧｲﾙ削除:" & apSendPath & "unmuchsyokuzai.dat", "gmpb00", CInt(agLogFlg))
        Kill apSendPath & "unmuchsyokuzai.dat"
    End If
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afRenameFile", "ﾌｧｲﾙ移動:" & apSendPath & "unmuchsyokuzai.dat", "gmpb00", CInt(agLogFlg))
    Name apTempFile As apSendPath & "unmuchsyokuzai.dat"
    If Dir(apSendPath & "unsyokuzai.dat") <> "" Then
        'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
        Call csPutLog("afRenameFile", "ﾄﾘｶﾞﾌｧｲﾙ削除:" & apSendPath & "unsyokuzai.dat", "gmpb00", CInt(agLogFlg))
        Kill apSendPath & "unsyokuzai.dat"
    End If
    
    afRenameFile = True
    
Exit Function

ErrorHandler:
    
    dbErrDescription = Replace(Err.Description, "'", "")
    Call csPutLog("afRenameFile", dbErrDescription, "Err_gmpb00")
'    Call asErrorLog_text(7, Format(Now, "yyyy/mm/dd hh:nn:ss") & ":仕入先CD(" & apShiireCd & ") " & CStr(dbErrDescription), "err_gmpb00")
    On Error GoTo 0
    
End Function

Sub asErrorSet(apstrMsg As Variant)
'********************************************************************************
'*  関数名　　: asErrorSet
'*  版数　　　: 001
'*  機能概要　: ｴﾗｰﾒｯｾｰｼﾞｾｯﾄ
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2004/08/19 Ver 001 版数を001とする  by 山村
'********************************************************************************
Dim xIdx As Long

    xIdx = cGetArrayCount2(agstrError)
    ReDim Preserve agstrError(xIdx)
    agstrError(xIdx) = Replace(apstrMsg, "'", "")
    
End Sub

Sub asSetLogData(apstrST As String, apstrET As String)
'************************************************************************
'* 関数名　　: asSetLogData()
'* 版数　　　: 001
'* 機能概要　: ﾒｯｾｰｼﾞ作成
'* 引数　　　:
'* 戻り値　　:
'* 備考　　　:
'* 更新履歴　: 2004/08/19 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apIdx As Long
Dim apstrMail As String
Dim aplngCnt As Long
    aplngCnt = cGetArrayCount2(agstrError)
    
    Call cDaoGetData("M_ｺﾝﾄﾛｰﾙ", "ASP担当ﾒｰﾙｱﾄﾞﾚｽ", "ID=1", apstrMail)
    
    If aplngCnt <> 0 Then
        ReDim Preserve agstrLogData(6, aplngCnt + 4)
        For apIdx = 0 To UBound(agstrLogData, 2)
            agstrLogData(0, apIdx) = "GMPB00"   'ﾌﾟﾛｸﾞﾗﾑID
            agstrLogData(1, apIdx) = apstrMail  'ﾒｰﾙｱﾄﾞﾚｽ
            agstrLogData(2, apIdx) = ""         'ﾌｧｲﾙ名
            agstrLogData(3, apIdx) = apIdx      '行番号
            agstrLogData(4, apIdx) = ""         '企業名
            agstrLogData(5, apIdx) = ""         '営業所名
            
            'ﾒｯｾｰｼﾞ
            Select Case apIdx
            Case 0
                agstrLogData(6, apIdx) = "～食材アンマッチデータ抽出(FTP)_異常終了～"   'subject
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
            agstrLogData(0, apIdx) = "GMPB00"   'ﾌﾟﾛｸﾞﾗﾑID
            agstrLogData(1, apIdx) = apstrMail  'ﾒｰﾙｱﾄﾞﾚｽ
            agstrLogData(2, apIdx) = ""         'ﾌｧｲﾙ名
            agstrLogData(3, apIdx) = apIdx      '行番号
            agstrLogData(4, apIdx) = ""         '企業名
            agstrLogData(5, apIdx) = ""         '営業所名
            'ﾒｯｾｰｼﾞ
            Select Case apIdx
            Case 0
                agstrLogData(6, apIdx) = "～食材アンマッチデータ抽出(FTP)_結果報告～"   'subject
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

Function LenMbcs(ByVal str As String)
'************************************************************************
'*  関数名　　: LenMbcs(ByVal str As String)
'*  版数　　　: 001
'*  機能概要　: 文字列(引数)のバイト数を返す
'*  引数　　　: str:文字列
'*  戻り値　　: バイト数
'*  備考　　　:
'*  更新履歴　: 2004/08/19 Ver 001 版数を001とする  by 山村
'************************************************************************

   LenMbcs = LenB(StrConv(str, vbFromUnicode))
   
End Function

