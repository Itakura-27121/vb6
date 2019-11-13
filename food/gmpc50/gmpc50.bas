Attribute VB_Name = "gmpc50"
'************************************************************************
'*  プログラム名：業者企業食材データ抽出(gmpc50)
'*  更新履歴　  : 2006/04/24 Rev 6.4.24 新規作成 by 安倍
'*  更新履歴　  : Rev 12.7.17 FTP食材マスタのCSVフォーマット対応 by tamura
'*          　  : Rev 19.4.15 No.18_015 軽減税率対応(s-57) by 藤本
'************************************************************************
Option Explicit
Option Base 0

'「待ち」を入れるためのAPI
Private Declare Sub Sleep Lib "Kernel32" _
     (ByVal DWMILLISECONDS As Long)

Private agSyoriData() As String     '処理データ
Private agCtrlData() As String      'M_ｺﾝﾄﾛｰﾙデータ
Private agIdx As Long               'カウンタ
Private agComCd As String           '企業CD
Private agExecuteTime As String     '抽出実行時刻(引数)
Private agFreefile As Integer       'ファイル番号
Private agSendPath As String        'パス名(送信用)
Private agTempFile As String        'ﾌｧｲﾙ名(作業用)
Private agFileError As String       'DATファイルエラーメッセージ
Private agRetryCnt As Integer       'エラー時は5回までリトライ
Private agstrStartTime As String    '起動時間
Private agstrEndTime As String      '終了時間
Private agRecCnt As Long            'レコード件数
Private agHFSyoriDate As String     'データ処理日付(ヘッダ・フッタ用)
Private agHFTime As String          'データ処理時間(ヘッダ・フッタ用)
Private agTyusyutuKbn As String     '食材抽出区分(0:更新なし 1:更新分のみ 2:使用分のみ 9:全件)
Private agYuusenKbn As String       '仕入先優先区分(0:自社仕入先 1:ASPIT仕入先)
Private agZenkaiTyusyutuDate As String  '前回抽出日時
Private agMailLog() As String        ' L_メール出力用データバッファ(企業CD, 企業略称, 抽出件数)

'ＦＴＰヘッダ構造体(DAT)
Private Type FTP_Head
    Kubun As String * 1             'レコード区分
    Syubetu As String * 2           'データ種別
    SyoriDate As String * 8         'データ処理日付
    Time As String * 6              'データ処理時間
    KigyoCd As String * 8           '企業CD
    Bikou As String * 105           '備考
End Type

'ＦＴＰフッタ構造体(DAT)
Private Type FTP_Foot
    Kubun As String * 1             'レコード区分
    Syubetu As String * 2           'データ種別
    SyoriDate As String * 8         'データ処理日付
    Time As String * 6              'データ処理時間
    KigyoCd As String * 8           '企業CD
    Kensu As String * 6             'レコード件数
    Bikou As String * 99            '備考
End Type

'ＦＴＰデータ明細１構造体(DAT)
Private Type TXT_Meisai1
    Kubun As String * 1             'レコード区分
    Syubetu As String * 2           'データ種別
    GyosyaCd As String * 8          '業者CD
    GyosyaSCd As String * 13        '業者食材CD
    KigyoCd As String * 8           '企業CD
    KigyoSCd As String * 13         '業者企業食材CD
    ToriSDay As String * 8          '取扱開始日
    ToriEDay As String * 8          '取扱終了日
    GTankaSDay As String * 8        '新単価開始日
    GHOBaika As String * 9          '本部旧売価*100
    GHNBaika As String * 9          '本部新売価*100
    GTOBaika As String * 9          '店舗旧売価*100
    GTNBaika As String * 9          '店舗新売価*100
    GTankaTani As String * 4        '単価単位
    GHacchuIrisu As String * 9      '発注入数*1000
    GHacchuTani As String * 4       '発注単位
    GZeiKubun As String * 1         '消費税区分
    GHacchuKubun As String * 1      '発注区分
    GButuryuKubun As String * 1     '物流区分
    SyokutiKubun As String * 1      '諸口区分
    GSoubahinKubun As String * 1    '相場品区分
    Bikou As String * 3             '備考
End Type

'ＦＴＰデータ明細２構造体(DAT)
Private Type TXT_Meisai2
    Kubun As String * 1             'レコード区分
    Syubetu As String * 2           'データ種別
    GyosyaNm As String * 50         '業者食材名称
    GyosyaKNm As String * 30        '業者食材カナ名称
    Kikaku As String * 20           '規格
    KikakuKNm As String * 20        '規格カナ名称
    Bikou As String * 7             '備考
End Type

'ＦＴＰデータ明細３構造体(DAT)
Private Type TXT_Meisai3
    Kubun As String * 1             'レコード区分
    Syubetu As String * 2           'データ種別
    KigyoSNm As String * 50         '業者企業食材名称
    KigyoSKNm As String * 30        '業者企業食材カナ名称
    NSDay As String * 8             '新二次店開始日
    NShiireCd As String * 8         '二次店仕入先CD
    NNShiireCd As String * 8        '二次店新仕入先CD
    DBunruiCd As String * 4         '大分類CD
    TBunruiCd As String * 4         '中分類CD
    NewTaxKubunStartDate  As String * 8  '新消費税区分開始日
    NewTaxKubun As String * 1       '新消費税区分
    TaxRateKubun As String * 1      '消費税率区分
    Bikou As String * 5             '備考
End Type


Private agLogFlg As String          'ﾛｸﾞ吐出しﾌﾗｸﾞ(INIより取得)

Private Sub Main()
'************************************************************************
'* 関数名　　: Main()
'* 版数　　　: 001
'* 機能概要　: FTP業者企業食材データ抽出起動の上位関数(再度実行のため)
'* 引数　　　:
'* 戻り値　　:
'* 備考　　　:
'* 更新履歴　: 2006/04/24 Rev 6.4.24 新規作成 by 安倍
'* 更新履歴  : Rev 12.7.17 FTP食材マスタのCSVフォーマット対応 by tamura
'*           : Rev 19.4.15 No.18_015 軽減税率対応(s-57) by 藤本
'************************************************************************
    Dim xSql As String          'SQL文
    Dim xRow As Integer         'ﾚｺｰﾄﾞ件数
    Dim xIdx As Integer         'ｶｳﾝﾀ
    Dim xResult As Integer      '検索結果
    Dim xKigyoInfo() As String  '企業情報
    Dim xArgv As String         '引数一時保持バッファ
    Dim xArgArray() As String   '引数配列

    On Error GoTo ErrorHandler

    'エラー時は5回までリトライ
    agRetryCnt = 0
    
    ' 処理ログファイル出力を行うかをINIファイルから取得
    agLogFlg = Trim(INIGetSettingString("LOG", "gmpc50", CurDir & "\CONST.INI"))
    If agLogFlg = "" Then agLogFlg = "0"
    
    '起動時間取得
    agstrStartTime = Format(Now, "yyyy/mm/dd hh:nn:ss")
    
    'ﾛｸﾞ出力 (基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("Main", "処理開始", "gmpc50", CInt(agLogFlg))
    
    'ﾃﾞｰﾀﾍﾞｰｽ接続
    If Not (cfConnectDatabase) Then
        Call csPutLog("cfConnectDatabase", "ﾃﾞｰﾀﾍﾞｰｽ接続ｴﾗｰ", "Err_gmpc50")
        Exit Sub
    End If
    'L_メール用配列クリア
    Erase agstrLogData
    Erase agstrError
    Erase agMailLog
   
    ' コマンドライン引数(企業CD)を取得
    xArgv = Command()
    agExecuteTime = Format(Now(), "hh:nn")
    If Format(agExecuteTime, "nn") < 30 Then
        ' システム時刻の「分」が 00分から29分までの間は「00分」扱いにする
        agExecuteTime = CStr(Left(agExecuteTime, 3)) & "00"
    Else
        ' システム時刻の「分」が 30分から59分までの間は「30分」扱いにする
        agExecuteTime = CStr(Left(agExecuteTime, 3)) & "30"
    End If
''    If "00" <= CStr(Right(agExecuteTime, 2)) And CStr(Right(agExecuteTime, 2)) < "29" Then
''        ' システム時刻の「分」が 00分から29分までの間は「00分」扱いにする
''        agExecuteTime = CStr(Left(agExecuteTime, 3)) & "00"
''    Else
''        ' システム時刻の「分」が 30分から59分までの間は「30分」扱いにする
''        agExecuteTime = CStr(Left(agExecuteTime, 3)) & "30"
''    End If
    agComCd = ""
    If xArgv <> "" Then
        xArgArray = Split(xArgv, " ")
        For xIdx = 0 To UBound(xArgArray)
            If xIdx = 0 Then
                '食材ﾃﾞｰﾀ抽出実行時刻を引数から取得
                agExecuteTime = xArgArray(xIdx)
            ElseIf xIdx = 1 Then
                '企業CDを引数から取得/
                agComCd = xArgArray(xIdx)
            End If
        Next xIdx
    End If
''    agComCd = Command()
    dbErrDescription = "正常終了"   '初期化

    'ﾛｸﾞ出力 (基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("Main", "企業CD：" & agComCd, "gmpc50", CInt(agLogFlg))
    
    ' FTP抽出条件管理ﾏｽﾀﾃｰﾌﾞﾙから出力条件情報を取得
    xSql = "select 企業CD, isnull(食材抽出区分, 0), isnull(仕入先優先区分, 0), "
    xSql = xSql & " FTP出力先ﾊﾟｽ, isnull(食材ﾃﾞｰﾀ抽出日時, '') "
    xSql = xSql & " from M_FTP抽出条件管理 WITH(NOLOCK) "
    If agComCd <> "" Then
        ' 引数にて企業CDの指定があった場合
        xSql = xSql & " where 企業CD=" & agComCd
        xSql = xSql & " and 食材ﾃﾞｰﾀ抽出実行時刻 = '" & agExecuteTime & "' "
    Else
        xSql = xSql & " where 食材ﾃﾞｰﾀ抽出実行時刻 = '" & agExecuteTime & "' "
    End If
    xSql = xSql & " and (食材ﾃﾞｰﾀ抽出実行時刻 is not null "
    xSql = xSql & " and 食材ﾃﾞｰﾀ抽出実行時刻 <> '') "
    xSql = xSql & " and 食材抽出形式 = 0 " '0:DATのみの出力とする
    xSql = xSql & " and 食材抽出区分 <> 0 " '0:抽出無し は対象としない

    xResult = cDaoSel2Mem(xSql, xKigyoInfo())      'ﾃﾞｰﾀ取得（戻り値ｾｯﾄ）
    Select Case xResult
    Case SQL_DATA_NONE
        Call csPutLog("Main", "『M_FTP抽出条件管理』に抽出可能な設定がありません", "gmpc50", CInt(agLogFlg))
    Case SQL_NG
        Call csPutLog("Main", dbErrDescription, "Err_gmpc50")
        Call asErrorSet(dbErrDescription)
        GoTo ErrorHandler
        Exit Sub
    Case SQL_SUCCESS
        xRow = cGetArrayCount(xKigyoInfo)
        For xIdx = 0 To xRow - 1
            agComCd = xKigyoInfo(0, xIdx)
            agTyusyutuKbn = xKigyoInfo(1, xIdx)
            agYuusenKbn = xKigyoInfo(2, xIdx)
            agSendPath = xKigyoInfo(3, xIdx)
            agZenkaiTyusyutuDate = Format(xKigyoInfo(4, xIdx), "yyyy/mm/dd hh:nn:ss")

            'DATファイル出力の主処理実行
            Call gmpc50_Main
        Next
    End Select
    
    '終了ログ出力
    agstrEndTime = Format(Now, "yyyy/mm/dd hh:nn:ss") '終了時間取得
    Call csInsBatchLog("gmpc50", agstrStartTime, agstrEndTime, "正常終了")
    Call asSetLogData(agstrStartTime, agstrEndTime)
    Call csLMailSet(agstrLogData())
    
    'データベース切断
    Call cfCloseDatabase
    
    'ﾛｸﾞ出力 (基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("Main", "処理終了", "gmpc50", CInt(agLogFlg))
    Exit Sub

ErrorHandler:
    
    If dbErrDescription = "正常終了" Then
        dbErrDescription = Replace(Err.Description, "'", "")
    End If
    '終了ログ出力
    agstrEndTime = Format(Now, "yyyy/mm/dd hh:nn:ss") '終了時間取得
    Call csInsBatchLog("gmpc50", agstrStartTime, agstrEndTime, CStr(dbErrDescription))
    Call asSetLogData(agstrStartTime, agstrEndTime)
    Call csLMailSet(agstrLogData())
    'データベース切断
    Call cfCloseDatabase
    'ﾛｸﾞ出力 (基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("Main", "処理終了", "gmpc50", CInt(agLogFlg))
    
End Sub

Private Sub gmpc50_Main()
'************************************************************************
'* 関数名　　: gmpc50_Main()
'* 版数　　　: 001
'* 機能概要　: 業者企業食材データ抽出実行
'* 引数　　　:
'* 戻り値　　:
'* 備考　　　:
'* 更新履歴　: 2006/04/24 Rev 6.4.24 新規作成 by 安倍
'*           : Rev 19.4.15 No.18_015 軽減税率対応(s-57) by 藤本
'************************************************************************
    Dim agLogMsg As String

    'ﾛｸﾞ出力 (基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("gmpc50_Main", "ﾒｲﾝ処理 企業【" & agComCd & "】", "gmpc50", CInt(agLogFlg))
    
    'L_メールＦ出力用文字列作成(企業CD)
    agLogMsg = "企業(" & agComCd & ")"
    'データ送信パス取得
    dbSQL = "select ﾃﾞｰﾀ送信ﾌｧｲﾙﾊﾟｽ from M_ｺﾝﾄﾛｰﾙ where ID = 1"
    If cDaoSel2Mem(dbSQL, agCtrlData()) <> SQL_SUCCESS Then
        Call csPutLog("gmpc50_Main", dbErrDescription, "Err_gmpc50")
        Exit Sub
    End If

    cSetYenMark (agCtrlData(0, 0))
    agSendPath = agCtrlData(0, 0) & agSendPath & "\"        ' "

    '企業略称を取得
    dbSQL = "select 企業略称 from M_企業 where 企業CD = " & agComCd
    If cDaoSel2Mem(dbSQL, agCtrlData()) <> SQL_SUCCESS Then
        Call csPutLog("gmpc50_Main", dbErrDescription, "Err_gmpc50")
        Exit Sub
    End If
    
    'L_メールＦ出力用文字列作成(企業略称)
    agLogMsg = agLogMsg & " " & agCtrlData(0, 0)
    
    '業者企業食材データ取得(DAT出力)
    If Not (afGetData) Then Exit Sub
        
    'L_メールＦ出力用文字列作成(食材件数)
    agLogMsg = agLogMsg & " 食材件数【" & dbRecCnt & "件】"
        
    '一時作業ファイル出力(DAT出力)
    If Not (afMakeDat) Then Exit Sub
        
    '業者企業食材データファイルの移動と名前の変更
    If Not (afRenameFile) Then Exit Sub
    
    ' M_FTP抽出条件管理ﾃｰﾌﾞﾙの前回抽出日時を更新
    If Not afUpdateCtrlTable Then Exit Sub
     
    ' L_ﾒｰﾙ出力用文字列を配列に格納
    Call asSetMailLog(agLogMsg)
End Sub

Private Function afGetData() As Boolean
'************************************************************************
'*  関数名　　: Private Function afGetData() As Boolean
'*  版数　　　: 001
'*  機能概要　: 業者企業食材データ取得
'*  引数　　　:
'*  戻り値　　: True : 成功 ,False : 異常終了
'*  備考　　　:
'*  更新履歴　: 2006/04/24 Rev 6.4.24 新規作成 by 安倍
'*          　: Rev 19.4.15 No.18_015 軽減税率対応(s-57) by 藤本
'************************************************************************
Dim xTempTbl() As String
Dim xRetry As Integer
    
    afGetData = False
    
    'ﾛｸﾞ出力 (基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afGetData", "業者企業食材ﾃﾞｰﾀ取得", "gmpc50", CInt(agLogFlg))
        
    adoConn.CommandTimeout = 300
    xRetry = 0  'リトライ回数初期化
    
SQLRetry:
    dbRecCnt = 0

    '業者企業食材データの取得
    dbSQL = "select "
    If agYuusenKbn = 0 Then
        ' 自社仕入先CDを優先して取得
''        dbSQL = dbSQL & " isnull(M_企業仕入先.自社仕入先CD, isnull(M_業者企業食材.業者CD, 0)) as 業者CD, "
        dbSQL = dbSQL & " case when M_企業仕入先.自社仕入先CD is null then "
        dbSQL = dbSQL & "   isnull(M_業者企業食材.業者CD, 0) "
        dbSQL = dbSQL & " else "
        dbSQL = dbSQL & "   case when M_企業仕入先.自社仕入先CD = '' then "
        dbSQL = dbSQL & "       isnull(M_業者企業食材.業者CD, 0) "
        dbSQL = dbSQL & "   else "
        dbSQL = dbSQL & "       M_企業仕入先.自社仕入先CD "
        dbSQL = dbSQL & " end end as 業者CD, "
    Else
        ' ASPIT仕入先CDを優先して取得
        dbSQL = dbSQL & " isnull(M_業者企業食材.業者CD, 0) as 業者CD, "
    End If
    dbSQL = dbSQL & " M_業者企業食材.業者食材CD, "
    dbSQL = dbSQL & " isnull(M_業者企業食材.企業CD, 0), M_業者企業食材.企業食材CD, "
    dbSQL = dbSQL & " isnull(M_業者企業食材.取扱開始日, 0), isnull(M_業者企業食材.取扱終了日, 0), "
    dbSQL = dbSQL & " isnull(M_業者企業食材.新単価開始日, 0), "
    dbSQL = dbSQL & " isnull(M_業者企業食材.本部旧売価, 0), isnull(M_業者企業食材.本部新売価, 0), "
    dbSQL = dbSQL & " case when isnull(M_業者企業食材.店舗旧単価適用区分, 0) = 0 then "
    dbSQL = dbSQL & "   round(isnull(M_業者企業食材.本部旧売価, 0) + (isnull(M_業者企業食材.本部旧売価, 0) * (isnull(M_業者企業食材.店舗旧売価, 0) / 100)), 2) "
    dbSQL = dbSQL & " else case when isnull(M_業者企業食材.店舗旧単価適用区分, 0) = 1 then "
    dbSQL = dbSQL & "   isnull(M_業者企業食材.本部旧売価, 0) + isnull(M_業者企業食材.店舗旧売価, 0) "
    dbSQL = dbSQL & " else "
    dbSQL = dbSQL & "   isnull(M_業者企業食材.店舗旧売価, 0) end end, "
    dbSQL = dbSQL & " case when isnull(M_業者企業食材.店舗新単価適用区分, 0) = 0 then "
    dbSQL = dbSQL & "   round(isnull(M_業者企業食材.本部新売価, 0) + (isnull(M_業者企業食材.本部新売価, 0) * (isnull(M_業者企業食材.店舗新売価, 0) / 100)), 2) "
    dbSQL = dbSQL & " else case when isnull(M_業者企業食材.店舗新単価適用区分, 0) = 1 then "
    dbSQL = dbSQL & "   isnull(M_業者企業食材.本部新売価, 0) + isnull(M_業者企業食材.店舗新売価, 0) "
    dbSQL = dbSQL & " else "
    dbSQL = dbSQL & "   isnull(M_業者企業食材.店舗新売価, 0) end end, "
    dbSQL = dbSQL & " isnull(M_業者企業食材.単価単位, 0), isnull(M_業者企業食材.発注入数, 0), "
    dbSQL = dbSQL & " isnull(M_業者企業食材.発注単位, 0), isnull(M_業者企業食材.消費税区分, 0), "
    dbSQL = dbSQL & " isnull(M_業者企業食材.発注区分, 0), isnull(M_業者企業食材.物流区分, 0), "
    dbSQL = dbSQL & " isnull(M_業者企業食材.諸口区分, 0), isnull(M_業者企業食材.相場品区分, 0), "
    dbSQL = dbSQL & " M_業者企業食材.業者食材名称, M_業者企業食材.業者食材ｶﾅ名称, "
    dbSQL = dbSQL & " isnull(M_業者企業食材.規格, 0), M_業者企業食材.規格ｶﾅ名称, "
    dbSQL = dbSQL & " M_企業食材.企業食材名称, M_企業食材.企業食材ｶﾅ名称, "
    dbSQL = dbSQL & " isnull(M_企業食材.大分類CD, 0), isnull(M_企業食材.中分類CD, 0) "
    dbSQL = dbSQL & " ,CASE WHEN ISNULL(M_業者企業食材.新消費税区分開始日, '') = '' THEN '9999/99/99' ELSE M_業者企業食材.新消費税区分開始日 END  "
    dbSQL = dbSQL & " ,M_業者企業食材.新消費税区分  "
    dbSQL = dbSQL & " ,M_業者企業食材.消費税率区分  "

    dbSQL = dbSQL & " from (select * from M_業者企業食材 where 企業CD = " & agComCd & ") as M_業者企業食材 "
    dbSQL = dbSQL & " inner join (select * from M_企業食材 where 企業CD = " & agComCd & ") as M_企業食材 on "
    dbSQL = dbSQL & " M_業者企業食材.企業CD = M_企業食材.企業CD "
    dbSQL = dbSQL & " and M_業者企業食材.企業食材CD = M_企業食材.企業食材CD "
    dbSQL = dbSQL & " left join (select * from M_企業仕入先 where 企業CD = " & agComCd & ") as M_企業仕入先 on "
    dbSQL = dbSQL & " M_業者企業食材.企業CD = M_企業仕入先.企業CD "
    dbSQL = dbSQL & " and M_業者企業食材.業者CD = M_企業仕入先.仕入先CD "
    dbSQL = dbSQL & " left join (select * from M_食材地区単価 where 企業CD = " & agComCd & ") as M_食材地区単価 on "
    dbSQL = dbSQL & " M_業者企業食材.企業CD = M_食材地区単価.企業CD "
    dbSQL = dbSQL & " and M_業者企業食材.企業食材CD = M_食材地区単価.企業食材CD "
    dbSQL = dbSQL & " and ('" & Left(agstrStartTime, 10) & "' < M_業者企業食材.取扱開始日 "
    dbSQL = dbSQL & " and M_業者企業食材.取扱終了日 < '" & Left(agstrStartTime, 10) & "') "
    dbSQL = dbSQL & " left join (select * from M_食材店舗単価 where 企業CD = " & agComCd & ") as M_食材店舗単価 on "
    dbSQL = dbSQL & " M_業者企業食材.企業CD = M_食材店舗単価.企業CD "
    dbSQL = dbSQL & " and M_業者企業食材.企業食材CD = M_食材店舗単価.企業食材CD "
    dbSQL = dbSQL & " and ('" & Left(agstrStartTime, 10) & "' < M_業者企業食材.取扱開始日 "
    dbSQL = dbSQL & " and M_業者企業食材.取扱終了日 < '" & Left(agstrStartTime, 10) & "') "

    dbSQL = dbSQL & " where M_業者企業食材.企業CD = " & agComCd
    Select Case agTyusyutuKbn
        Case 1  '更新分のみ
            If agZenkaiTyusyutuDate <> "" And Not IsNull(agZenkaiTyusyutuDate) Then
                ' 前回抽出日時に値が入っている場合のみ
                dbSQL = dbSQL & " and ( (('" & agZenkaiTyusyutuDate & "' <= M_業者企業食材.企業反映日付) "
                dbSQL = dbSQL & " and (M_業者企業食材.企業反映日付 < '" & agstrStartTime & "')) "
                dbSQL = dbSQL & " or (('" & agZenkaiTyusyutuDate & "' <= M_企業食材.更新日付) "
                dbSQL = dbSQL & " and (M_企業食材.更新日付 < '" & agstrStartTime & "')) ) "
            End If
        Case 2  '使用分のみ
            dbSQL = dbSQL & " and (M_業者企業食材.取扱開始日 <= '" & Left(agstrStartTime, 10) & "' "
            dbSQL = dbSQL & " and '" & Left(agstrStartTime, 10) & "' <= M_業者企業食材.取扱終了日) "
            dbSQL = dbSQL & " and M_業者企業食材.企業食材CD = M_企業食材.企業食材CD"
            dbSQL = dbSQL & " and M_業者企業食材.食材ID in ( "
            dbSQL = dbSQL & "   select 旧食材ID from M_企業食材 where 企業CD = " & agComCd
            dbSQL = dbSQL & "   union select 新食材ID from M_企業食材 where 企業CD = " & agComCd
            dbSQL = dbSQL & "   union select 旧食材ID from M_食材地区単価 where 企業CD = " & agComCd
            dbSQL = dbSQL & "   union select 新食材ID from M_食材地区単価 where 企業CD = " & agComCd
            dbSQL = dbSQL & "   union select 旧食材ID from M_食材店舗単価 where 企業CD = " & agComCd
            dbSQL = dbSQL & "   union select 新食材ID from M_食材店舗単価 where 企業CD = " & agComCd
            dbSQL = dbSQL & " ) "
        Case 9  '全件
    End Select
    dbSQL = dbSQL & " order by M_業者企業食材.企業食材CD, 業者CD, M_業者企業食材.業者食材CD "

    Select Case cDaoSel2Mem(dbSQL, agSyoriData())
        Case SQL_SUCCESS
        Case SQL_DATA_NONE
        Case SQL_NG
            If xRetry < 5 Then
                xRetry = xRetry + 1
                DoEvents
                Sleep 20000
                'ﾛｸﾞ出力
                Call csPutLog("afGetData", "業者企業食材ﾃﾞｰﾀ取得　ﾘﾄﾗｲ【" & xRetry & "】 ｴﾗｰ【" & dbErrDescription & "】", "Err_gmpc50")
                GoTo SQLRetry
            End If
            Call asErrorSet(dbErrDescription)
            Exit Function
    End Select

    afGetData = True
    Exit Function

ErrorHandler:
    dbErrNumber = Err.Number
    dbErrDescription = Replace(Err.Description, "'", "")
    'ﾛｸﾞ出力
    Call csPutLog("afGetData", dbErrDescription, "Err_gmpc50")
    Call asErrorSet(Err.Description)
    On Error GoTo 0

End Function

Private Function afMakeDat() As Boolean
'************************************************************************
'*  関数名　　: Private Function afMakeDat() As Boolean
'*  版数　　　: 001
'*  機能概要　: 業者企業食材データ(テキスト)を出力する
'*  引数　　　:
'*  戻り値　　: True : 成功 ,False : 異常終了
'*  備考　　　:
'*  更新履歴　: 2006/04/24 Rev 6.4.24 新規作成 by 安倍
'************************************************************************
Dim xDenpyoNo As Long

    'ﾛｸﾞ出力 (基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afMakeDat", "業者企業食材ﾃﾞｰﾀ出力　処理件数【" & dbRecCnt & "件】", "gmpc50", CInt(agLogFlg))

    '初期化
    afMakeDat = False
    
    '作業ファイル名設定
    agTempFile = CurDir & "\tempupdsyokuzai.dat"
    '過去の作業ファイルの消去
    If Dir(agTempFile) <> "" Then
        Kill agTempFile
    End If
    
    If CStr(agTyusyutuKbn) = "1" Then
        ' 抽出条件が「更新のみ」の場合は既存の抽出ﾌｧｲﾙに追記
        If Dir(agSendPath & "updsyokuzai.dat") <> "" Then
            ' 既存ファイルを作業ファイルにしてカレントディレクトリに移動
            Name agSendPath & "updsyokuzai.dat" As agTempFile
        End If
    End If
    '作業ファイルオープン
    agFreefile = FreeFile
    Open agTempFile For Binary Access Write As agFreefile

    'ファイルヘッダ出力
    If afMakeFile_Head = False Then GoTo afMakeDat_Err
    
    '食材データ件数分ループ
    If dbRecCnt > 0 Then        '対象0件の場合は、ヘッダフッタのみ出力
        For agIdx = 0 To UBound(agSyoriData, 2)
            '業者企業食材データ明細１出力
            If afMakeTxt_Meisai1 = False Then GoTo afMakeDat_Err
            '業者企業食材データ明細２出力
            If afMakeTxt_Meisai2 = False Then GoTo afMakeDat_Err
            '業者企業食材データ明細３出力
            If afMakeTxt_Meisai3 = False Then GoTo afMakeDat_Err
        Next agIdx  '業者企業食材データ件数分ループ
    End If
        
    'ファイルフッタ出力
    If afMakeFile_Foot = False Then GoTo afMakeDat_Err
          
    'ファイルクローズ
    Close agFreefile
    
    '戻り値(正常終了)設定
    afMakeDat = True
    
    Exit Function
    
afMakeDat_Err:

    'ﾛｸﾞ出力
    Call csPutLog("afMakeDat", Err.Description, "Err_gmpc50")
    Call asErrorSet(Err.Description)

    Close #agFreefile
    On Error GoTo 0
    
End Function

Private Function afUpdateCtrlTable() As Boolean
'************************************************************************
'*  関数名　　: Private Function afUpdateCtrlTable As Boolean
'*  版数　　　: 001
'*  機能概要　: M_FTP抽出条件管理ﾃｰﾌﾞﾙの前回抽出日時を更新
'*  引数　　　:
'*  戻り値　　: True : 成功 ,False : 異常終了
'*  備考　　　:
'*  更新履歴　: 2006/04/25 Rev 6.4.24 新規作成 by 安倍
'************************************************************************
    Dim xSql As String

    afUpdateCtrlTable = False

    xSql = "update M_FTP抽出条件管理 set "
    xSql = xSql & " 食材ﾃﾞｰﾀ抽出日時 = '" & Format(agstrStartTime, "yyyy/mm/dd hh:nn:ss") & "' "
    xSql = xSql & " where 企業CD = " & agComCd

    If cAdoExecSql(xSql, False) = False Then
        ' 更新処理に失敗したのでエラーログ出力
        Call csPutLog("afUpdateCtrlTable", dbErrDescription, "Err_gmpc50")
        Call asErrorSet(dbErrDescription)
        Exit Function
    End If

    afUpdateCtrlTable = True
End Function

Private Function afMakeFile_Head() As Boolean
'************************************************************************
'*  関数名　　: Private Function afMakeFile_Head As Boolean
'*  版数　　　: 001
'*  機能概要　: ファイルヘッダ出力
'*  引数　　　:
'*  戻り値　　: True : 成功 ,False : 異常終了
'*  備考　　　:
'*  更新履歴　: 2006/04/24 Rev 6.4.24 新規作成 by 安倍
'************************************************************************
Dim FileHead As FTP_Head
Dim xFilelength As Long


On Error GoTo ErrorHandler

    'ﾛｸﾞ出力 (基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afMakeFile_Head", "ﾌｧｲﾙﾍｯﾀﾞ出力", "gmpc50", CInt(agLogFlg))

    '初期化
    afMakeFile_Head = False
    agHFSyoriDate = Format(Now, "yyyymmdd")
    agHFTime = Format(Now, "hhmmss")

    'ファイルヘッダ出力
    FileHead.Kubun = "F"
    FileHead.Syubetu = "00"
    FileHead.SyoriDate = agHFSyoriDate
    FileHead.Time = agHFTime
    FileHead.KigyoCd = Format(agComCd, "00000000")
''    FileHead.Kensu = "000000"
    FileHead.Bikou = Space(103) & Chr(13) & Chr(10)
    xFilelength = LOF(agFreefile)
    Put agFreefile, xFilelength + 1, FileHead
    agRecCnt = 0
    
    afMakeFile_Head = True
    Exit Function

ErrorHandler:
    'ﾛｸﾞ出力
    Call csPutLog("afMakeFile_Head", Err.Description, "Err_gmpc50")
    Call asErrorSet(Err.Description)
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
'*  更新履歴　: 2006/04/24 Rev 6.4.24 新規作成 by 安倍
'************************************************************************
Dim FileFoot As FTP_Foot
Dim xFilelength As Long

On Error GoTo ErrorHandler

    'ﾛｸﾞ出力 (基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afMakeFile_Foot", "ﾌｧｲﾙﾌｯﾀ出力", "gmpc50", CInt(agLogFlg))

    afMakeFile_Foot = False

    'ファイルヘッダ出力
    FileFoot.Kubun = "E"
    FileFoot.Syubetu = "00"
    FileFoot.SyoriDate = agHFSyoriDate
    FileFoot.Time = agHFTime
    FileFoot.KigyoCd = Format(agComCd, "00000000")
    FileFoot.Kensu = Format(agRecCnt, "000000")
    FileFoot.Bikou = Space(97) & Chr(13) & Chr(10)
    xFilelength = LOF(agFreefile)
    Put agFreefile, xFilelength + 1, FileFoot
    
    afMakeFile_Foot = True
    Exit Function

ErrorHandler:
    
    'ﾛｸﾞ出力
    Call csPutLog("afMakeFile_Foot", Err.Description, "Err_gmpc50")
    Call asErrorSet(Err.Description)
    
    On Error GoTo 0
End Function

Private Function afMakeTxt_Meisai1() As Boolean
'************************************************************************
'*  関数名　　: Private Function afMakeTxt_Meisai1() As Boolean
'*  版数　　　: 001
'*  機能概要　: 業者企業食材データ明細１出力
'*  引数　　　:
'*  戻り値　　: True : 成功 ,False : 異常終了
'*  備考　　　:
'*  更新履歴　: 2006/04/24 Rev 6.4.24 新規作成 by 安倍
'************************************************************************
Dim TxtMeisai1 As TXT_Meisai1
Dim xFilelength As Long
Dim xCur As Currency

On Error GoTo ErrorHandler

    afMakeTxt_Meisai1 = False
    
    '業者企業食材データ明細１出力
    TxtMeisai1.Kubun = "M"
    TxtMeisai1.Syubetu = "01"
    TxtMeisai1.GyosyaCd = Format(agSyoriData(0, agIdx), "00000000")
    TxtMeisai1.GyosyaSCd = agSyoriData(1, agIdx) & Space(Len(TxtMeisai1.GyosyaSCd) - LenMbcs(agSyoriData(1, agIdx)))
    TxtMeisai1.KigyoCd = Format(agSyoriData(2, agIdx), "00000000")
    TxtMeisai1.KigyoSCd = agSyoriData(3, agIdx) & Space(Len(TxtMeisai1.KigyoSCd) - LenMbcs(agSyoriData(3, agIdx)))
    TxtMeisai1.ToriSDay = Format(Replace(agSyoriData(4, agIdx), "/", ""), "00000000")
    TxtMeisai1.ToriEDay = Format(Replace(agSyoriData(5, agIdx), "/", ""), "00000000")
    TxtMeisai1.GTankaSDay = Format(Replace(agSyoriData(6, agIdx), "/", ""), "00000000")
    xCur = agSyoriData(7, agIdx)
    TxtMeisai1.GHOBaika = Format(xCur * 100, "000000000")
    xCur = agSyoriData(8, agIdx)
    TxtMeisai1.GHNBaika = Format(xCur * 100, "000000000")
    xCur = agSyoriData(9, agIdx)
    TxtMeisai1.GTOBaika = Format(xCur * 100, "000000000")
    xCur = agSyoriData(10, agIdx)
    TxtMeisai1.GTNBaika = Format(xCur * 100, "000000000")
    TxtMeisai1.GTankaTani = Format(agSyoriData(11, agIdx), "0000")
    xCur = agSyoriData(12, agIdx)
    TxtMeisai1.GHacchuIrisu = Format(xCur * 1000, "000000000")
    TxtMeisai1.GHacchuTani = Format(agSyoriData(13, agIdx), "0000")
    TxtMeisai1.GZeiKubun = Format(agSyoriData(14, agIdx), "0")
    TxtMeisai1.GHacchuKubun = Format(agSyoriData(15, agIdx), "0")
    TxtMeisai1.GButuryuKubun = Format(agSyoriData(16, agIdx), "0")
    TxtMeisai1.SyokutiKubun = Format(agSyoriData(17, agIdx), "0")
    TxtMeisai1.GSoubahinKubun = Format(agSyoriData(18, agIdx), "0")
    TxtMeisai1.Bikou = Space(1) & Chr(13) & Chr(10)
    xFilelength = LOF(agFreefile)

    Put agFreefile, xFilelength + 1, TxtMeisai1
    agRecCnt = agRecCnt + 1

    afMakeTxt_Meisai1 = True
    Exit Function

ErrorHandler:
    
    'ﾛｸﾞ出力
    Call csPutLog("afMakeTxt_Meisai1", Err.Description, "Err_gmpc50")
    Call asErrorSet(Err.Description)
    
    On Error GoTo 0
End Function

Private Function afMakeTxt_Meisai2() As Boolean
'************************************************************************
'*  関数名　　: Private Function afMakeTxt_Meisai2() As Boolean
'*  版数　　　: 001
'*  機能概要　: 業者企業食材データ明細２出力
'*  引数　　　:
'*  戻り値　　: True : 成功 ,False : 異常終了
'*  備考　　　:
'*  更新履歴　: 2006/04/24 Rev 6.4.24 新規作成 by 安倍
'************************************************************************
Dim TxtMeisai2 As TXT_Meisai2
Dim xFilelength As Long
Dim xCur As Currency
Dim xStr As String

On Error GoTo ErrorHandler

    afMakeTxt_Meisai2 = False
    
    '業者企業食材データ明細２出力
    TxtMeisai2.Kubun = "M"
    TxtMeisai2.Syubetu = "02"
    TxtMeisai2.GyosyaNm = agSyoriData(19, agIdx) & Space(Len(TxtMeisai2.GyosyaNm) - LenMbcs(agSyoriData(19, agIdx)))
    TxtMeisai2.GyosyaKNm = agSyoriData(20, agIdx) & Space(Len(TxtMeisai2.GyosyaKNm) - LenMbcs(agSyoriData(20, agIdx)))
    TxtMeisai2.Kikaku = agSyoriData(21, agIdx) & Space(Len(TxtMeisai2.Kikaku) - LenMbcs(agSyoriData(21, agIdx)))
    TxtMeisai2.KikakuKNm = agSyoriData(22, agIdx) & Space(Len(TxtMeisai2.KikakuKNm) - LenMbcs(agSyoriData(22, agIdx)))
    TxtMeisai2.Bikou = Space(5) & Chr(13) & Chr(10)
    xFilelength = LOF(agFreefile)
    Put agFreefile, xFilelength + 1, TxtMeisai2
    agRecCnt = agRecCnt + 1

    afMakeTxt_Meisai2 = True
    Exit Function

ErrorHandler:
    'ﾛｸﾞ出力
    Call csPutLog("afMakeTxt_Meisai2", Err.Description, "Err_gmpc50")
    Call asErrorSet(Err.Description)

    On Error GoTo 0
End Function

Private Function afMakeTxt_Meisai3() As Boolean
'************************************************************************
'*  関数名　　: Private Function afMakeTxt_Meisai3() As Boolean
'*  版数　　　: 001
'*  機能概要　: 業者企業食材データ明細３出力
'*  引数　　　:
'*  戻り値　　: True : 成功 ,False : 異常終了
'*  備考　　　:
'*  更新履歴　: 2006/04/24 Rev 6.4.24 新規作成 by 安倍
'*          　: Rev 19.4.15 No.18_015 軽減税率対応(s-57) by 藤本
'************************************************************************
Dim TxtMeisai3 As TXT_Meisai3
Dim xFilelength As Long
Dim xCur As Currency
Dim xStr As String

On Error GoTo ErrorHandler

    afMakeTxt_Meisai3 = False
    
    '業者企業食材データ明細３出力
    TxtMeisai3.Kubun = "M"
    TxtMeisai3.Syubetu = "03"
    TxtMeisai3.KigyoSNm = agSyoriData(23, agIdx) & Space(Len(TxtMeisai3.KigyoSNm) - LenMbcs(agSyoriData(23, agIdx)))
    TxtMeisai3.KigyoSKNm = agSyoriData(24, agIdx) & Space(Len(TxtMeisai3.KigyoSKNm) - LenMbcs(agSyoriData(24, agIdx)))
    TxtMeisai3.NSDay = "99999999"
    TxtMeisai3.NShiireCd = "00000000"
    TxtMeisai3.NNShiireCd = "00000000"
    TxtMeisai3.DBunruiCd = Format(agSyoriData(25, agIdx), "0000")
    TxtMeisai3.TBunruiCd = Format(agSyoriData(26, agIdx), "0000")
    TxtMeisai3.NewTaxKubunStartDate = Format(Replace(agSyoriData(27, agIdx), "/", ""), "00000000")
    TxtMeisai3.NewTaxKubun = Format(agSyoriData(28, agIdx), "0")
    TxtMeisai3.TaxRateKubun = Format(agSyoriData(29, agIdx), "0")
    TxtMeisai3.Bikou = Space(3) & Chr(13) & Chr(10)
    xFilelength = LOF(agFreefile)
    Put agFreefile, xFilelength + 1, TxtMeisai3
    agRecCnt = agRecCnt + 1

    afMakeTxt_Meisai3 = True
    Exit Function

ErrorHandler:

    'ﾛｸﾞ出力
    Call csPutLog("afMakeTxt_Meisai3", Err.Description, "Err_gmpc50")
    Call asErrorSet(Err.Description)

    On Error GoTo 0
End Function

Private Function afRenameFile() As Boolean
'************************************************************************
'*  関数名　　: Private Function afRenameFile() As Boolean
'*  版数　　　: 001
'*  機能概要　: 業者企業食材データファイルの移動と名前の変更
'*  引数　　　:
'*  戻り値　　:
'*  備考　　　:
'*  更新履歴　: 2006/04/24 Rev 6.4.24 新規作成 by 安倍
'*  更新履歴　: Rev 12.7.17 FTP食材マスタのCSVフォーマット対応 by tamura
'*          　: Rev 19.4.15 No.18_015 軽減税率対応(s-57) by 藤本
'************************************************************************
On Error GoTo ErrorHandler
    
    'ﾛｸﾞ出力 (基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afRenameFile", "ﾌｧｲﾙ名変更", "gmpc50", CInt(agLogFlg))
    
    afRenameFile = False

    '送信用フォルダ存在チェック
    If Dir(agSendPath, vbDirectory) = "" Then
        MkDir agSendPath
    End If

    '業者企業食材データファイルの移動と名前の変更
    If Dir(agSendPath & "updsyokuzai.dat") <> "" Then
        Kill agSendPath & "updsyokuzai.dat"
    End If
    Name agTempFile As agSendPath & "updsyokuzai.dat"

    afRenameFile = True
    Exit Function

ErrorHandler:
    
    'ﾛｸﾞ出力
    Call csPutLog("afRenameFile", Err.Description, "Err_gmpc50")
    Call asErrorSet(Err.Description)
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
'*  更新履歴　: 2006/04/24 Rev 6.4.24 新規作成 by 安倍
'********************************************************************************
Dim xIdx As Long

    xIdx = cGetArrayCount2(agstrError)
    ReDim Preserve agstrError(xIdx)
    agstrError(xIdx) = Replace(apstrMsg, "'", "")
End Sub

Sub asSetMailLog(apstrMsg As String)
'********************************************************************************
'*  関数名　　: asSetMailLog
'*  版数　　　: 001
'*  機能概要　: L_ﾒｰﾙF出力文字列配列を作成
'*  引数　　　: apstrMsg: 出力文字列
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2006/04/24 Rev 6.4.24 新規作成 by 安倍
'********************************************************************************
    Dim xIdx As Long

    xIdx = cGetArrayCount2(agMailLog)
    ReDim Preserve agMailLog(xIdx)
    agMailLog(xIdx) = apstrMsg
End Sub

Sub asSetLogData(apstrST As String, apstrET As String)
'************************************************************************
'* 関数名　　: asSetLogData()
'* 版数　　　: 001
'* 機能概要　: ﾒｯｾｰｼﾞ作成
'* 引数　　　:
'* 戻り値　　:
'* 備考　　　:
'* 更新履歴　: 2006/04/24 Rev 6.4.24 新規作成 by 安倍
'************************************************************************
Dim apIdx As Long
Dim apstrMail As String
Dim aplngCnt As Long
    
    Call cDaoGetData("M_ｺﾝﾄﾛｰﾙ", "ASP担当ﾒｰﾙｱﾄﾞﾚｽ", "ID=1", apstrMail)
    
    aplngCnt = cGetArrayCount2(agstrError)
    If aplngCnt <> 0 Then
        ReDim Preserve agstrLogData(6, aplngCnt + 4)
        For apIdx = 0 To UBound(agstrLogData, 2)
            agstrLogData(0, apIdx) = "gmpc50"   'ﾌﾟﾛｸﾞﾗﾑID
            agstrLogData(1, apIdx) = apstrMail  'ﾒｰﾙｱﾄﾞﾚｽ
            agstrLogData(2, apIdx) = ""         'ﾌｧｲﾙ名
            agstrLogData(3, apIdx) = apIdx      '行番号
            agstrLogData(4, apIdx) = ""         '企業名
            agstrLogData(5, apIdx) = ""         '営業所名
            
            'ﾒｯｾｰｼﾞ
            Select Case apIdx
            Case 0
                agstrLogData(6, apIdx) = "～食材データ抽出_異常終了～"   'subject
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
        aplngCnt = cGetArrayCount2(agMailLog)
        ReDim Preserve agstrLogData(6, aplngCnt + 3)
        For apIdx = 0 To UBound(agstrLogData, 2)
            agstrLogData(0, apIdx) = "gmpc50"   'ﾌﾟﾛｸﾞﾗﾑID
            agstrLogData(1, apIdx) = apstrMail  'ﾒｰﾙｱﾄﾞﾚｽ
            agstrLogData(2, apIdx) = ""         'ﾌｧｲﾙ名
            agstrLogData(3, apIdx) = apIdx      '行番号
            agstrLogData(4, apIdx) = ""         '企業名
            agstrLogData(5, apIdx) = ""         '営業所名
            'ﾒｯｾｰｼﾞ
            Select Case apIdx
            Case 0
                agstrLogData(6, apIdx) = "～食材データ抽出_結果報告～"   'subject
            Case 1
                agstrLogData(6, apIdx) = "正常終了"
            Case aplngCnt + 2
                agstrLogData(6, apIdx) = "処理開始時間：" & apstrST
            Case aplngCnt + 3
                agstrLogData(6, apIdx) = "処理終了時間：" & apstrET
                agstrLogData(3, apIdx) = 99999      '行番号
            Case Else
                agstrLogData(6, apIdx) = agMailLog(apIdx - 2)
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
'*  更新履歴　: 2006/04/24 Rev 6.4.24 新規作成 by 安倍
'************************************************************************

   LenMbcs = LenB(StrConv(str, vbFromUnicode))
   
End Function
