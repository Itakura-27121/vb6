Attribute VB_Name = "GNP040m"
Option Explicit
Option Base 0
'*****************************************************************************
'*  ◆◆◆◆◆プログラム名 ：検品データ更新(GNP040)◆◆◆◆◆
'*
'*  仕様:テキストファイルより情報を取得・テキストの妥当性チェックと
'*       更新時使用するテーブルのチェックを行い、エラー時にはエラー内容を
'*       配列に溜め込む。
'*       更新可能な状態ならばコミット後,更新処理、上記チェックでエラーが
'*       発生すればロールバック後溜め込んだエラーをL_ﾒｰﾙFに吐き出す。
'*
'*  更新履歴  : 2002/11/11 Ver 001 版数を001とする  by 不老
'*  更新履歴  : 2003/04/07 Rev 1.0.2 更新時の業者食材CD取得部修正  by 山村
'*  更新履歴　: 2003/06/27 Ver 3.6.27 複数企業対応  by 藤田
'*  更新履歴　: 2004/10/01 Ver 4.10.1 諸口の検品時のバグ修正  by 山村
'*  更新履歴　: 2005/08/23 Ver 5.8.23 科目コード変更対応、店舗単価UP率、UP金額対応  by 山村
'*  更新履歴　: 2006/03/30 Ver 6.3.31 発注データの場合仕入日は入出荷予定より取得,店舗金額セット部のバグ修正  by 山村
'*  更新履歴　: 2011/10/06 Ver 002 更新フラグの初期化処理追加(営業所CDｾｯﾄのバグ対応)  by 土井
'*  更新履歴  : 2016/11/17 食材の税区分取得処理のコメントアウトを削除 by 末永
'*  更新履歴  : 2019/06/21 Ver 19.6.21 No.18_015 軽減税率対応(s-57) - ②受発注：入力機能 by 松尾み
'*  更新履歴  : 2019/10/1  Ver 19.10.1 No.18_015 軽減税率対応(s-57) - ②受発注：入力機能 対応追加 by 鈴木
'*  更新履歴　: 2023/05/08 Ver 004 V2A9-488トーホー様買掛システム（1次フェーズ）  by 徳永
'*****************************************************************************

'変数定義
Private agAryFileNm() As String             'ファイル名格納配列
Private agintFileCnt As Long                'ファイル数

Private agAryErrMsg() As String             'エラーメッセージ用配列
Private aglngErrIdx As Long                 'エラーメッセージ件数

Private agCtrlData() As String              'M_ｺﾝﾄﾛｰﾙデータ
Private agKigyoData() As String             'M_企業データ
Private agIdx As Long                       'カウンタ
Private aglngFtpKigyoCd As String           'FTP企業:CD
Private agstrFtpPath As String              'FTP企業:PATH
Private agstrSendMail As String             'FTP企業:MAIL
Private agstrStartTime As String            '起動時間
Private agstrEndTime As String              '終了時間
Private agRecvPath As String                '検品データパス名(受信用)
Private agBackPath As String                '検品データパス名(バックアップ用)
Private aglngDataCnt As Long                'データ入力件数
Private aglngErrCnt As Long                 '発生エラー件数
Private aglngDenCnt As Long                 '入力伝票件数
Private aglngUpdCnt As Long                 '更新伝票件数
Private aglngSyoriCnt As Long               '処理件数

Private agstrNyukaDenpyoHF() As String      '伝票ﾍｯﾀﾞｰ(中間データ)
Private agstrNyukaDenpyoMF() As String      '伝票明細(中間データ)
Private agstrDenpyoHF() As String           '伝票ﾍｯﾀﾞｰ(SQL用)
Private agstrDenpyoMF() As String           '伝票明細(SQL用)
Private agintMeisaiCnt As Integer           '明細件数
Private aglngDaibunrui As Long              '大分類CD

Private agstrFileNm As String               'ファイル名
Private agstrFilePath As String             'ファイルのパス
Private agFreefile As Integer               'ファイル番号
Private agstrDataStrAry() As String         'データ格納配列

Private agblnSyokuti As Boolean             '諸口ﾌﾗｸﾞ
Private agblnSoubahin As Boolean            '相場品ﾌﾗｸﾞ
Private agstrSyokutiSyokuzaiCd As String    '業者食材CD

Private agblnInsFlg As Integer              '更新ﾌﾗｸﾞ
Private Const CON_KOUSIN = 0
Private Const CON_TSUIKA = 1
Private Const CON_NOCHECK = 2
Private agHattyubi As String                '発注日
Private agSyukkaFlg As Integer              '出荷確定ﾌﾗｸﾞ
Private agKenpinFlg As Integer              '検品ﾌﾗｸﾞ
Private agKenpinKbn As Integer              '検品区分
Private agSDenpyoNo As Long                 '仕入先伝票番号
Private agKamokuCd As Integer               '科目コード
Private agHattyuNo As Variant               '発注NO
Private agcurSubDenpyoNo As Variant         '伝票番号控え
Private agGyo As Integer                    '明細行数
Private agTTanka As Currency                '店舗単価
Private agHTanka As Currency                '本部単価
Private agIriSU As Currency                 '発注入数
Private agSouba As Integer                  '相場品区分
Private agTekiyo As Currency                '適用区分
Private agTekiyoKbn As Integer              '店舗単価適用値

Private agstrKaikakeDay As String           '買掛締日
Private agintFCKbn As Variant               'FC区分
Private agintSyokutiKbn As Integer
Private agstrVMShokuzaiInfo() As String     'VM_企業店舗食材情報
Private agstrShiiresakiKaishibi As String   '新仕入先開始日
Private agstrZeiNewKbnKaishibi As String    '消費税新区分開始日
Private agstrNewZeiNewKbnKaishibi As String '新消費税新区分開始日

Private agintHasuKeta As Integer            '合計端数桁数
Private agintHasuSyori As Integer           '合計端数処理区分
Private agintZeiHasuKeta As Integer         '消費税端数桁数
Private agintZeiHasuSyori As Integer        '消費税端数処理区分
Private agintZeiKbn As Integer              '消費税区分
Private agcurZeiRitu As Currency            '消費税率
Private agintZeiRituKbn As Integer          '消費税率区分

Private aglngDenpyoCnt As Long              '伝票件数
Private aglngErrDenpyoCnt As Long           'エラー伝票件数
Private agintErrDenpyoFlg As Integer
Private agintFmtErr As Boolean              'フォーマットエラー

Private agstrFileOld As String              '処理済ファイル名
Private agLogFlg As String                  'ﾛｸﾞ吐出しﾌﾗｸﾞ(INIより取得)

Private agstrCreateDate As String           '作成日時
Private agstrAspitId As String              'AspitID
Private agstrStartReducedTaxRate As String  '軽減税率開始日

Sub Main()
'************************************************************************
'*  関数名　　: Sub Main()
'*  版数　　　: 001
'*  機能概要　: 検品データ更新
'*  引数　　  : なし
'*  戻り値　  : なし
'*  備考　　  :
'*  更新履歴  : 2002/11/11 Ver 001 版数を001とする  by 不老
'*  更新履歴  : 2019/06/21 Ver 19.6.21 No.18_015 軽減税率対応(s-57) - ②受発注：入力機能 by 松尾み
'*  更新履歴　: 2023/05/08 Ver 004 V2A9-488トーホー様買掛システム（1次フェーズ）  by 徳永
'************************************************************************
Dim xIdx As Long
Dim xRet As Boolean
Dim xTempFTP() As String      'データ格納配列
Dim xFtpPathFlg As Integer  'ファイルパスフラグ
Dim apstrStartTime As String
Dim apstrEndTime As String
Dim apstrTempFolda As String            'ﾌｫﾙﾀﾞﾁｪｯｸ用
Dim apstrTempSiiresaki As Currency      'ﾌｫﾙﾀﾞﾁｪｯｸ用
Dim xSqlResult As String         'SQL結果

On Error GoTo Err_Proc

    '初期化
    Erase agstrLogData
    Erase agstrError
    
    'APRICE:CD/PATH(INI)取得
'    aglngFtpKigyoCd = Trim(INIGetSettingString("APRICE", "COMCD", CurDir & "\CONST.INI"))
'    aglngFtpKigyoCd = Format(aglngFtpKigyoCd, "00000000")
'    agstrFtpPath = Trim(INIGetSettingString("APRICE", "PATH", CurDir & "\CONST.INI"))
    
    agLogFlg = Trim(INIGetSettingString("LOG", "GNP040", CurDir & "\CONST.INI"))
    If agLogFlg = "" Then agLogFlg = "0"

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("Main", "処理開始", "gnp040", CInt(agLogFlg))

    'ﾃﾞｰﾀﾍﾞｰｽ接続
    If Not (cfConnectDatabase) Then
        Call csPutLog("cfConnectDatabase", "ﾃﾞｰﾀﾍﾞｰｽ接続ｴﾗｰ", "Err_gnp040")
        Exit Sub
    End If
    
    'タイムアウト300秒
    adoConn.CommandTimeout = 300
    
    aglngFtpKigyoCd = Command()
'    aglngFtpKigyoCd = 4817741      'デバッグ用
    aglngFtpKigyoCd = Format(aglngFtpKigyoCd, "00000000")
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("Main", "企業CD:" & aglngFtpKigyoCd, "gnp040", CInt(agLogFlg))
    
'   Call asErrorLog_text(0, "企業CD:" & aglngFtpKigyoCd, "Err_Gnp040")

    'ファイルパスフラグの初期化
    xFtpPathFlg = 0
    
    'M_FTP企業管理 情報取得
    dbSQL = "SELECT FTPﾊﾟｽ, ﾒｰﾙｱﾄﾞﾚｽ " & _
            "FROM M_FTP企業管理 WHERE 企業CD = " & aglngFtpKigyoCd
    xSqlResult = cDaoSel2Mem(dbSQL, xTempFTP())
    '異常終了の場合
    If xSqlResult = SQL_NG Then
        Call csPutLog("Main", dbErrDescription, "Err_gnp040")
        dbErrDescription = "ＦＴＰファイルパスの取得に失敗しました。　" & dbErrDescription
        Call asErrorSet(dbErrDescription)
        GoTo Err_Proc
    ElseIf xSqlResult = SQL_SUCCESS Then
    'データが存在する場合
        xFtpPathFlg = 1 'M_FTP企業管理を使用
        agstrFtpPath = xTempFTP(0, 0)       'FTPパス
        agstrSendMail = xTempFTP(1, 0)      'メールアドレス
    End If
    
    If xFtpPathFlg <> 1 Then
        'M_FTP企業管理_新 情報取得
        dbSQL = "SELECT FTPﾊﾟｽ, ﾒｰﾙｱﾄﾞﾚｽ " & _
             "FROM M_FTP企業管理_新 WHERE 企業CD = " & aglngFtpKigyoCd
        xSqlResult = cDaoSel2Mem(dbSQL, xTempFTP())
         '異常終了／M_FTP企業管理、M_FTP企業管理_新 にファイルパスが存在しない場合
        If xSqlResult <> SQL_SUCCESS Then
            Call csPutLog("Main", dbErrDescription, "Err_gnp040")
            dbErrDescription = "ＦＴＰファイルパスの取得に失敗しました。　" & dbErrDescription
            Call asErrorSet(dbErrDescription)
            GoTo Err_Proc
        Else
        'データが存在する場合
            xFtpPathFlg = 2 'M_FTP企業管理_新を使用
            agstrFtpPath = xTempFTP(0, 0)       'FTPパス
            agstrSendMail = xTempFTP(1, 0)      'メールアドレス
        End If
    End If
       
    '起動時間取得
    agstrStartTime = Format(Now, "yyyy/mm/dd hh:nn:ss")
    
    'M_ｺﾝﾄﾛｰﾙ情報取得
    dbSQL = "SELECT  新消費税率, 旧消費税率, 新消費税開始日, ﾃﾞｰﾀ受信ﾌｧｲﾙﾊﾟｽ, ASP担当ﾒｰﾙｱﾄﾞﾚｽ, 軽減税率開始日 FROM M_ｺﾝﾄﾛｰﾙ WHERE ID = 1"
    If cDaoSel2Mem(dbSQL, agCtrlData()) <> SQL_SUCCESS Then
        agstrEndTime = Format(Now, "yyyy/mm/dd hh:nn:ss")
        dbErrDescription = "コントロールマスタが設定されていません"
        GoTo Err_Proc
'        Call csPutLog("Main", dbErrDescription, "Err_gnp040")
'        Call asErrorSet(dbErrDescription)
'        Call csInsBatchLog("GNP040", agstrStartTime, agstrEndTime, CStr(dbErrDescription))
'        Call asSetLogData(agstrStartTime, agstrEndTime)
'        Call csLMailSet(agstrLogData())
'        Call cfCloseDatabase
'        'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
'        Call csPutLog("Main", "処理終了", "gnp040", CInt(agLogFlg))
'        Exit Sub
    End If
    cSetYenMark (agCtrlData(3, 0))
    agRecvPath = agCtrlData(3, 0) & agstrFtpPath & "\"
    agBackPath = agRecvPath & "BACK\"
    agstrStartReducedTaxRate = agCtrlData(5, 0)
    
    'M_企業情報取得
    dbSQL = "SELECT ASP担当窓口ﾒｰﾙｱﾄﾞﾚｽ, 企業略称 FROM M_企業 WHERE 企業CD = " & CLng(aglngFtpKigyoCd)
    If cDaoSel2Mem(dbSQL, agKigyoData()) <> SQL_SUCCESS Then
        agstrEndTime = Format(Now, "yyyy/mm/dd hh:nn:ss")
        dbErrDescription = "企業マスタが設定されていません"
        GoTo Err_Proc
'        Call csPutLog("Main", dbErrDescription, "Err_gnp040")
'        Call asErrorSet(dbErrDescription)
'        Call csInsBatchLog("GNP040", agstrStartTime, agstrEndTime, CStr(dbErrDescription))
'        Call asSetLogData(agstrStartTime, agstrEndTime)
'        Call csLMailSet(agstrLogData())
'        Call cfCloseDatabase
'        'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
'        Call csPutLog("Main", "処理終了", "gnp040", CInt(agLogFlg))
'        Exit Sub
    End If
    
    'ワーク初期化
    agstrCreateDate = Format(Now, "yyyy/mm/dd hh:nn:ss")
    agstrAspitId = "GNP040"
    
    dbSQL = ""
    dbSQL = dbSQL & "DELETE "
    dbSQL = dbSQL & "  FROM W_違算チェック_対象伝票"
    dbSQL = dbSQL & " WHERE 作成日時 =  '" & agstrCreateDate & "'"
    dbSQL = dbSQL & "   AND AspitID = '" & agstrAspitId & "'"
    'SQL実行
    If cAdoExecSql(dbSQL, False) = False Then
        dbErrDescription = "ワークの初期化に失敗しました"
        GoTo Err_Proc
    End If
        
    'ファイル名取得
    If afFilesToArray(agRecvPath, False, False, agAryFileNm()) = False Then
        agstrEndTime = Format(Now, "yyyy/mm/dd hh:nn:ss")
        If dbErrDescription = "" Then
            dbErrDescription = "フォルダ「" & agRecvPath & "」が存在しません"
        End If
        GoTo Err_Proc
'        Call asErrorSet(dbErrDescription)
'        Call csInsBatchLog("GNP040", agstrStartTime, agstrEndTime, CStr(dbErrDescription))
'        Call asSetLogData(agstrStartTime, agstrEndTime)
'        Call csLMailSet(agstrLogData())
'        'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
'        Call csPutLog("Main", "処理終了", "gnp040", CInt(agLogFlg))
'        Call cfCloseDatabase
'        Exit Sub
    End If
    
    
    
        
    '検品データ更新(フォルダに存在するファイル数分)
    If agintFileCnt > 0 Then
        For xIdx = 0 To UBound(agAryFileNm(), 1)
            
            'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
            Call csPutLog("Main", "処理対象ﾌｧｲﾙ『" & agRecvPath & agAryFileNm(xIdx) & "』", "gnp040", CInt(agLogFlg))
            
            '検品データファイル(ftpkenpin***.dat)データ取得
            If afGetDat(xIdx) = True Then
            
                '更新処理
                Call afChkAndKoushin
                
                '終了処理
                Call apEndTreatment
            
                '検品データ名称変更・移動
                If Dir(agBackPath, vbDirectory) = "" Then
                    MkDir agBackPath
                End If
                If afBackDat(agAryFileNm(xIdx)) = False Then
                    agstrEndTime = Format(Now, "yyyy/mm/dd hh:nn:ss")
                    dbErrDescription = agAryFileNm(xIdx) & "のバックアップに失敗しました"
                    GoTo Err_Proc
'                    Call asErrorSet(dbErrDescription)
'                    Call csInsBatchLog("GNP040", agstrStartTime, agstrEndTime, CStr(dbErrDescription))
'                    Call asSetLogData(agstrStartTime, agstrEndTime)
'                    Call csLMailSet(agstrLogData())
'                    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
'                    Call csPutLog("Main", "処理終了", "gnp040", CInt(agLogFlg))
'                    Call cfCloseDatabase
'                    Exit Sub
                End If
            End If
        Next xIdx
        
        '[PW_違算チェック_複数伝票] の実行
        If afExecutePWIsanCheckMultiDenpyo(agstrCreateDate, agstrAspitId) = False Then
            agstrEndTime = Format(Now, "yyyy/mm/dd hh:nn:ss")
            dbErrDescription = "違算チェック処理に失敗しました"
            GoTo Err_Proc
        End If
        
    End If
    
    '終了ログ出力
    agstrEndTime = Format(Now, "yyyy/mm/dd hh:nn:ss")
    Call csInsBatchLog("GNP040", agstrStartTime, agstrEndTime, "正常終了")
    Call asSetLogData(agstrStartTime, agstrEndTime)
    Call csLMailSet(agstrLogData())
    
    'データベース接続解除
    Call cfCloseDatabase
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("Main", "処理終了", "gnp040", CInt(agLogFlg))
    
    Exit Sub

Err_Proc:
    
    '終了ログ出力
    If dbErrDescription = "" Then
        dbErrDescription = Err.Description
        Call asErrorSet(dbErrDescription)
    End If
    Call csPutLog("Main", dbErrDescription, "Err_gnp040")
    agstrEndTime = Format(Now, "yyyy/mm/dd hh:nn:ss")
    Call csInsBatchLog("GNP040", agstrStartTime, agstrEndTime, CStr(dbErrDescription))
    Call asSetLogData(agstrStartTime, agstrEndTime)
    Call csLMailSet(agstrLogData())
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("Main", "処理終了", "gnp040", CInt(agLogFlg))
    
    'データベース切断
    Call cfCloseDatabase
    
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
'*  更新履歴　: 2002/11/11 Ver 001 版数を001とする  by 不老
'**************************************************************************************************
Dim apstrTempFile As String     'File名
Dim lngAttr As Long             'オプションフラグ
Dim apstrTempDir As String      'フォルダのパス
Dim FSO

On Error GoTo Err_Proc

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afFilesToArray", "ﾌｧｲﾙ取得", "gnp040", CInt(agLogFlg))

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
        Call csPutLog("afFilesToArray", "ﾌｫﾙﾀﾞ『" & apstrTempDir & "』が存在しません", "Err_gnp040")
        Exit Function
    End If
    
    'パスで指定したフォルダの中の最初のファイル名を取得
    apstrTempFile = Dir(apstrTempDir, lngAttr)
    
    If apstrTempFile = "" Then
        'ファイル無し
        afFilesToArray = True
        Call csPutLog("afFilesToArray", "ﾌｧｲﾙが『" & apstrTempDir & "』に存在しません", "Err_gnp040")
        Exit Function
    End If
       
    '個々のファイルを処理する
    Do Until apstrTempFile = ""
        'ファイル名が存在し、かつ頭6文字が"ftpkenpin"か"FTPKENPIN"のファイルを検索
        If (apstrTempFile <> "" And LCase(Left(apstrTempFile, 9)) = "ftpkenpin") Then
'        If (apstrTempFile <> "" And Left(apstrTempFile, 9) = "ftpkenpin") Or (apstrTempFile <> "" And Left(apstrTempFile, 9) = "FTPKENPIN") Then
            ' 配列を拡張し、ファイル名を配列にセット
            ReDim Preserve astrIn(agintFileCnt)
            astrIn(agintFileCnt) = apstrTempFile
            agintFileCnt = agintFileCnt + 1
        End If
        '次のファイルを検索
        apstrTempFile = Dir
    Loop
    
    afFilesToArray = True

Exit Function

Err_Proc:
    dbErrDescription = Err.Description
    Call csPutLog("afFilesToArray", Err.Description, "Err_gnp040")

End Function

Private Function afGetDat(apintIdx As Long) As Boolean
'************************************************************************
'*  関数名　　: Private Function afGetDat() As Boolean
'*  版数　　　: 001
'*  機能概要　: 検品データファイル(ftpkenpin***.dat)データ取得
'*  引数　　　: apintIdx:配列添え字
'*  戻り値　　: True:成功        false:失敗
'*  備考　　　:
'*  更新履歴　: 2002/11/11 Ver 001 版数を001とする  by 不老
'************************************************************************
Dim apIdx As Long
Dim xCnt As Integer
    
On Error GoTo Err_Handler

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afGetDat", "ﾌｧｲﾙ読込み", "gnp040", CInt(agLogFlg))

    '初期値
    afGetDat = False
    apIdx = 0
    aglngDataCnt = 0
    aglngDenCnt = 0
    aglngErrCnt = 0
    aglngUpdCnt = 0
    Erase agAryErrMsg          'エラーメッセージ用配列初期化
    aglngErrIdx = 0
    
    'ファイルのオープン
    agstrFileNm = agAryFileNm(apintIdx)
    agstrFilePath = agRecvPath & agstrFileNm
    
    'ＦＴＰ送信済みチェック
    If Not (reName(agstrFilePath)) Then
        Call csPutLog("gnp040", "FTP検品更新", "ftpchk")
'        Call asErrorLog_text(0, "検品更新:" & Format(Now, "yyyy/mm/dd hh:nn:ss") & "(" & agstrFilePath & ")", "ftpchk")
        Exit Function
    End If
    
    agstrFileOld = agRecvPath & Format(Now, "yyyymmddhhnnss") & agstrFileNm
    
    'ファイルオープン
    agFreefile = FreeFile
    Open agstrFilePath For Input As agFreefile
    xCnt = 0
    'ファイルの終端までループを繰り返す
    Do While Not EOF(agFreefile)
        ReDim Preserve agstrDataStrAry(aglngDataCnt)
        Input #agFreefile, agstrDataStrAry(aglngDataCnt)
        If Left(agstrDataStrAry(aglngDataCnt), 3) = "K01" Then
            aglngDenCnt = aglngDenCnt + 1 '入力伝票件数
        End If
        If Left(agstrDataStrAry(aglngDataCnt), 3) = "F00" Or Left(agstrDataStrAry(aglngDataCnt), 3) = "E00" Then
        'ﾌｧｲﾙﾍｯﾀﾞ,ﾌｧｲﾙﾌｯﾀ
            xCnt = xCnt + 1
        End If
        aglngDataCnt = aglngDataCnt + 1
    Loop
    aglngDataCnt = aglngDataCnt - xCnt 'データ入力件数
    
    'ファイルクローズ
    Close agFreefile
    
    afGetDat = True
    
    Exit Function

Err_Handler:

    dbErrNumber = Err.Number
    dbErrDescription = Err.Description
    On Error GoTo 0
    Call csPutLog("afGetDat", dbErrDescription, "Err_gnp040")
    Call asErrorSet(dbErrDescription & "(" & agstrFileOld & ")")

End Function

Private Function afChkAndKoushin() As Boolean
'************************************************************************
'*  関数名　　: Private Function afChkAndKoushin() As Boolean
'*  版数　　　: 001
'*  機能概要　: DATファイルの情報のチェック
'*  引数　　　: なし
'*  戻り値　　: True:成功        false:失敗
'*  備考　　　:
'*  更新履歴　: 2002/11/11 Ver 001 版数を001とする  by 不老
'*  更新履歴  : 2019/06/21 Ver 19.6.21 No.18_015 軽減税率対応(s-57) - ②受発注：入力機能 by 松尾み
'************************************************************************
Dim apintIdx As Integer         'ｶｳﾝﾀ
Dim apstrDataKbn As String      'ﾃﾞｰﾀ種別
Dim xFlg As Boolean             '更新ﾌﾗｸﾞ
Dim aplngCnt As Long
Dim xRet As Boolean

On Error Resume Next

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afChkAndKoushin", "DATﾌｧｲﾙ内容ﾁｪｯｸ", "gnp040", CInt(agLogFlg))

    '初期化
    aplngCnt = cGetArrayCount2(agstrDataStrAry)
    afChkAndKoushin = False
    agintFmtErr = True
    agintErrDenpyoFlg = 0
    aglngSyoriCnt = 0
    xFlg = True
    Erase agstrNyukaDenpyoHF    'ﾍｯﾀﾞｰ情報格納配列初期化
    Erase agstrNyukaDenpyoMF    '明細情報格納配列初期化
    
    If aglngDataCnt = 0 Then
        Call apSetErrForArray("ファイルが空です")
        agintFmtErr = False
        aglngErrCnt = aglngErrCnt + 1
        Exit Function
    End If

    'ヘッダーチェック
    If FtpChkHF(0) = False Then
        agintFmtErr = False
        aglngErrCnt = aglngErrCnt + 1
        Exit Function
    End If
    
    'フッターチェック
    If FtpChkEF(CInt(aplngCnt - 1)) = False Then
        agintFmtErr = False
        aglngErrCnt = aglngErrCnt + 1
        Exit Function
    End If
    
    '[W_消費税計算_伝票単位HF],[W_消費税計算_伝票単位MF]の事前削除
    If Not afDeleteWTaxCalcDenpyoUnit(agstrCreateDate, agstrAspitId) Then
        aglngErrCnt = aglngErrCnt + 1
    End If
    
    '伝票チェック
    For apintIdx = 1 To aplngCnt - 2
        
        'データ入力件数
        aglngSyoriCnt = aglngSyoriCnt + 1
        If aglngErrCnt <= 99 Then
        
            'レコード区分チェック(K)
            If Left(agstrDataStrAry(apintIdx), 1) <> "K" Then
                Call apSetErrForArray(aglngSyoriCnt & FmtErr2)
                agintFmtErr = False
                aglngErrCnt = aglngErrCnt + 1
                Exit Function
            End If
            
            'データ種別チェック
            apstrDataKbn = Mid(agstrDataStrAry(apintIdx), 2, 2) 'ﾃﾞｰﾀ種別ｾｯﾄ
            Select Case apstrDataKbn
            Case "01"
                '更新
                If apintIdx > 1 And xFlg = True Then
                    
                    '伝票の明細件数チェック
                    If (agintMeisaiCnt <> agGyo And agGyo <> 0) Or agGyo > 6 Then
                        Call apSetErrForArray("伝票番号(" & apDenpyoNo & "),企業CD(" & apKigyoCd & "),店舗CD(" & apTenpoCd & ") " & MFieldErr11)
                        aglngErrCnt = aglngErrCnt + 1
                        If aglngErrCnt > 99 Then
                            Exit Function
                        End If
                    Else
                        'データ更新
                        If xFlg = True Then
                            '[PW_消費税計算_伝票単位] の実行
                            If Not afExecutePWTaxCalcDenpyoUnit(agstrCreateDate, agstrAspitId) Then
                                aglngErrCnt = aglngErrCnt + 1
                            End If
                            
                            '[W_違算チェック_対象伝票]の登録
                            If Not afCreateWIsanCheckTaishoDenpyo(agstrCreateDate, agstrAspitId) Then
                                aglngErrCnt = aglngErrCnt + 1
                            End If
                            
                            xRet = afUpdData
                            If xRet = False Then
                                    aglngErrCnt = aglngErrCnt + 1
                            End If
                        End If
                    End If
                    
                    'ワークの事前削除
                    If Not afDeleteWTaxCalcDenpyoUnit(agstrCreateDate, agstrAspitId) Then
                        aglngErrCnt = aglngErrCnt + 1
                    End If
                    
                End If
                
                xFlg = True                 '初期化
                agintMeisaiCnt = 0          '明細件数初期化
                
                'ﾍｯﾀﾞｰ情報取得
                If Not (afChkHeadder(apintIdx)) Then
                    xFlg = False
                    aglngErrCnt = aglngErrCnt + 1
                Else
                    'ﾍｯﾀﾞｰ情報ｾｯﾄ
                    Call afSetDataHF
                    Erase agstrDenpyoMF
                    
                    '[W_消費税計算_伝票単位HF]の登録
                    If Not afCreateWTaxCalcDenpyoUnitHF(agstrCreateDate, agstrAspitId) Then
                        aglngErrCnt = aglngErrCnt + 1
                    End If
                                        
                End If
                
            Case "02"
                '1行目が明細の場合
                If apintIdx = 1 Then
                    Call apSetErrForArray("フォーマットエラー 先頭行(2行目)が伝票ヘッダー情報ではありません")
                    agintFmtErr = False
                    aglngErrCnt = aglngErrCnt + 1
                    Exit Function
                End If
                agintMeisaiCnt = agintMeisaiCnt + 1
                
                
                If xFlg = True Then
                
                    '明細情報の取得
                    If Not (afChkMeisai(apintIdx)) Then
                        xFlg = False
                        aglngErrCnt = aglngErrCnt + 1
                    Else
                        '明細情報のｾｯﾄ
                        Call afSetDataMF
                        
                        '[W_消費税計算_伝票単位MF]の登録
                        If Not afCreateWTaxCalcDenpyoUnitMF(agstrCreateDate, agstrAspitId) Then
                            aglngErrCnt = aglngErrCnt + 1
                        End If
                        
                    End If
                    
                    If apintIdx = aglngDataCnt Then
                    
                        '明細件数チェック
                        If (agintMeisaiCnt <> agGyo And agGyo <> 0) Or agGyo > 6 Then
                            Call apSetErrForArray("伝票番号(" & apDenpyoNo & "),企業CD(" & apKigyoCd & "),店舗CD(" & apTenpoCd & ") " & MFieldErr11)
                            aglngErrCnt = aglngErrCnt + 1
                            If aglngErrCnt > 99 Then
                                Exit Function
                            End If
                        Else
                            If xFlg = True Then
                            
                                '[PW_消費税計算_伝票単位] の実行
                                If Not afExecutePWTaxCalcDenpyoUnit(agstrCreateDate, agstrAspitId) Then
                                    aglngErrCnt = aglngErrCnt + 1
                                End If
                                
                                '[W_違算チェック_対象伝票]の登録
                                If Not afCreateWIsanCheckTaishoDenpyo(agstrCreateDate, agstrAspitId) Then
                                    aglngErrCnt = aglngErrCnt + 1
                                End If
                                
                                'データ更新
                                xRet = afUpdData
                                If xRet = False Then
                                    aglngErrCnt = aglngErrCnt + 1
                                End If
                            End If
                        End If
                    End If
                    
                End If
            Case Else
                'エラーメッセージを配列に格納後,次のファイルへ
                Call apSetErrForArray(aglngSyoriCnt & FmtErr2)
                agintFmtErr = False
                aglngErrCnt = aglngErrCnt + 1
                Exit Function
            End Select
        End If

    Next
    
    afChkAndKoushin = True
    agintFmtErr = False
    
End Function

Private Function FtpChkHF(apintIdx As Integer) As Boolean
'************************************************************************
'*  関数名　　: FtpChkHF(apintIdx As Integer) As Boolean
'*  版数　　　: 001
'*  機能概要　: ヘッダーファイルチェック
'*  引数　　　: apintIdx:配列添え字
'*  戻り値　　: True:エラーなし        false:エラー有り
'*  備考　　　:
'*  更新履歴　: 2002/11/11 Ver 001 版数を001とする  by 不老
'************************************************************************
Dim wDate As String

    On Error GoTo Err_Handler
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("FtpChkHF", "ﾌｧｲﾙﾍｯﾀﾞｰﾁｪｯｸ", "gnp040", CInt(agLogFlg))
    
    '初期値(正常)
    FtpChkHF = True

    'レコード区分／データ種別
    If Left(agstrDataStrAry(apintIdx), 3) <> "F00" Then
        Call apSetErrForArray("ヘッダーファイルフォーマットエラー")
        FtpChkHF = False
        Exit Function
    End If

    'データ処理日付
'    If IsNumeric(Mid(agstrDataStrAry(apintIdx), 4, 8)) = False Then
'        Call apSetErrForArray("ヘッダーファイル 『データ処理日付』数値エラー")
'        FtpChkHF = False
'        If aglngErrCnt > 99 Then
'            Exit Function
'        End If
'    Else
'        If CCur(Mid(agstrDataStrAry(apintIdx), 4, 8)) <> 0 Then
'            wDate = Mid(agstrDataStrAry(apintIdx), 4, 4) & "/" & Mid(agstrDataStrAry(apintIdx), 8, 2) & "/" & Mid(agstrDataStrAry(apintIdx), 10, 2)
'            If IsDate(wDate) = False Then
'                Call apSetErrForArray("ヘッダーファイル 『データ処理日付』フォーマットエラー")
'                FtpChkHF = False
'                If aglngErrCnt > 99 Then
'                    Exit Function
'                End If
'            End If
'        End If
'    End If
'
'    'データ処理時間
'    If IsNumeric(Mid(agstrDataStrAry(apintIdx), 12, 6)) = False Then
'            Call apSetErrForArray("ヘッダーファイル 『データ処理時間』数値エラー")
'        FtpChkHF = False
'        If aglngErrCnt > 99 Then
'            Exit Function
'        End If
'    Else
'        If IsTime(CStr(Mid(agstrDataStrAry(apintIdx), 12, 6))) = False Then
'            Call apSetErrForArray("ヘッダーファイル 『データ処理時間』フォーマットエラー")
'            FtpChkHF = False
'            If aglngErrCnt > 99 Then
'                Exit Function
'            End If
'        End If
'    End If
    
    '企業CD
'    If IsNumeric(Mid(agstrDataStrAry(apintIdx), 18, 8)) = False Then
'        Call apSetErrForArray("ヘッダーファイル 『企業コード』" & HFieldErr2)
'        FtpChkHF = False
'        If aglngErrCnt > 99 Then
'            Exit Function
'        End If
'    Else
'        If CCur(Mid(agstrDataStrAry(apintIdx), 18, 8)) <= 0 Then
'            Call apSetErrForArray("ヘッダーファイル 『企業コード』" & HFieldErr3)
'            FtpChkHF = False
'            If aglngErrCnt > 99 Then
'                Exit Function
'            End If
'        End If
'    End If
'    If Mid(agstrDataStrAry(apintIdx), 18, 8) <> aglngFtpKigyoCd Then
'        Call apSetErrForArray("ヘッダーファイル 『企業コード』" & HFieldErr2)
'        FtpChkHF = False
'        If aglngErrCnt > 99 Then
'            Exit Function
'        End If
'    End If
    
    'レコード件数
'    If IsNumeric(Mid(agstrDataStrAry(apintIdx), 26, 6)) = False Then
'            Call apSetErrForArray("ヘッダーファイル 『レコード件数』数値エラー")
'        FtpChkHF = False
'        If aglngErrCnt > 99 Then
'            Exit Function
'        End If
'    End If

    Exit Function

Err_Handler:
    
    dbErrDescription = Err.Description
    Call csPutLog("FtpChkHF", dbErrDescription, "Err_gnp040")
    Call apSetErrForArray(CStr(dbErrDescription))
    FtpChkHF = False

End Function

Private Function afChkHeadder(apintIdx As Integer) As Boolean
'********************************************************************************
'*  関数名　　: Private Function afChkHeadder(apintIdx As Long) As Boolean
'*  版数　　　: 001
'*  機能概要　: ﾍｯﾀﾞｰ情報のチェックおよび配列格納
'*  引数　　　: apintIdx:配列添え字
'*  戻り値　　: True:成功        false:失敗
'*  備考　　　:
'*  更新履歴　: 2002/11/11 Ver 001 版数を001とする  by 不老
'*  更新履歴　: 2011/10/06 Ver 002 更新フラグの初期化処理追加(営業所CDｾｯﾄのバグ対応)  by 土井
'*  更新履歴　: 2023/05/08 Ver 004 V2A9-488トーホー様買掛システム（1次フェーズ）  by 徳永
'********************************************************************************
Dim apintResultFlg  As Integer  '検索結果

    afChkHeadder = True    '戻り値初期化
    
    apKigyoCd = Mid(agstrDataStrAry(apintIdx), 12, 8)         '企業CD
    apDenpyoNo = Mid(agstrDataStrAry(apintIdx), 4, 8)         '伝票番号
    apTenpoCd = Mid(agstrDataStrAry(apintIdx), 20, 4)         '店舗CD
    apBumonCd = Mid(agstrDataStrAry(apintIdx), 24, 4)         '部門CD
    apDenpyoKbn = Mid(agstrDataStrAry(apintIdx), 28, 1)       '伝票区分
    apShiharaiKbn = Mid(agstrDataStrAry(apintIdx), 29, 1)     '支払区分
    apHattyubi = Mid(agstrDataStrAry(apintIdx), 30, 8)        '発注日
    apHattyubi = Left(apHattyubi, 4) & "/" & Mid(apHattyubi, 5, 2) & "/" & Right(apHattyubi, 2)
    apShiirebi = Mid(agstrDataStrAry(apintIdx), 38, 8)        '仕入日
    apShiirebi = Left(apShiirebi, 4) & "/" & Mid(apShiirebi, 5, 2) & "/" & Right(apShiirebi, 2)
    apSShiirebi = Mid(agstrDataStrAry(apintIdx), 46, 8)       '精算仕入日
    apSShiirebi = Left(apSShiirebi, 4) & "/" & Mid(apSShiirebi, 5, 2) & "/" & Right(apSShiirebi, 2)
    apSKigyoCd = Mid(agstrDataStrAry(apintIdx), 54, 8)        '仕入先企業CD
    apSKigyoEigyoCd = Mid(agstrDataStrAry(apintIdx), 62, 3)   '仕入先企業営業所CD
    apShiireKbn = Mid(agstrDataStrAry(apintIdx), 65, 1)       '仕入区分
    apKamoku = Mid(agstrDataStrAry(apintIdx), 66, 4)          '科目CD
    apHattyuNo = Mid(agstrDataStrAry(apintIdx), 70, 6)        '発注NO
    apBiko = Mid(agstrDataStrAry(apintIdx), 76, 53)           '備考
    
    agcurSubDenpyoNo = apDenpyoNo
    
    'ヘッダー情報チェック(企業CD,企業伝票番号)
    If Not (afChkKigyo()) Then
        afChkHeadder = False
        Exit Function
    Else
        'ヘッダー情報チェック(その他)
        If Not (afChkHF()) Then
            afChkHeadder = False
            Exit Function
        End If
    End If
    
    'S_入出荷予定伝票HF情報取得
    agblnInsFlg = 0     'Rev 11.10.6 add フラグの初期化 by doi
    dbSQL = " SELECT 仕入先伝票番号,店舗CD,部門CD,仕入先CD,仕入先営業所CD,発注日,仕入日,精算仕入日,検品区分,伝票区分,支払区分,出荷確定ﾌﾗｸﾞ,明細件数,科目CD,検品ﾌﾗｸﾞ " & _
            " FROM S_入出荷予定伝票HF " & _
            " WHERE 企業CD = " & apKigyoCd & " AND 企業伝票番号 = " & apDenpyoNo
    dbSQL = dbSQL & _
            " UNION " & _
            " SELECT 仕入先伝票番号,店舗CD,部門CD,仕入先CD,仕入先営業所CD,発注日,仕入日,精算仕入日,検品区分,伝票区分,支払区分,0,明細件数,科目CD,1 " & _
            " FROM (SELECT * FROM S_仕入伝票HF WHERE 企業CD = " & apKigyoCd & " AND 企業伝票番号 = " & apDenpyoNo & ") WK_HF" & _
            " LEFT JOIN (SELECT 企業CD,企業伝票番号,COUNT(行番号) 明細件数 FROM S_仕入伝票MF WHERE 企業CD=" & apKigyoCd & " AND 企業伝票番号 = " & apDenpyoNo & " GROUP BY 企業CD,企業伝票番号) WK_明細" & _
            " ON WK_HF.企業CD=WK_明細.企業CD AND WK_HF.企業伝票番号=WK_明細.企業伝票番号"
    apintResultFlg = cDaoSel2Mem(dbSQL, agstrNyukaDenpyoHF())    'ﾃﾞｰﾀ取得（戻り値ｾｯﾄ）
    Select Case apintResultFlg
        Case SQL_SUCCESS
            agcurSubDenpyoNo = apDenpyoNo
            agSDenpyoNo = agstrNyukaDenpyoHF(0, 0)               '仕入先伝票番号
            agHattyubi = agstrNyukaDenpyoHF(5, 0)                '発注日
            '仕入日も設定するように変更(DATデータは無視)    Rev 6.3.30
            apShiirebi = agstrNyukaDenpyoHF(6, 0)                '仕入日
            agKenpinKbn = agstrNyukaDenpyoHF(8, 0)               '検品区分
            agSyukkaFlg = agstrNyukaDenpyoHF(11, 0)              '出荷確定フラグ
            agGyo = agstrNyukaDenpyoHF(12, 0)                    '明細行数
            If agKamokuCd = 0 Then
                agKamokuCd = agstrNyukaDenpyoHF(13, 0)               '科目コード
            End If
            agKenpinFlg = agstrNyukaDenpyoHF(14, 0)              '検品フラグ
            If Not (afCompHF) Then
                afChkHeadder = False
            Else
                agblnInsFlg = CON_KOUSIN  '更新
            End If
        Case SQL_DATA_NONE
            agcurSubDenpyoNo = apDenpyoNo
            agblnInsFlg = CON_TSUIKA
            agSDenpyoNo = 0
            agHattyubi = ""
            agKenpinKbn = 0
            agSyukkaFlg = 0
            agGyo = 0
'            agKamokuCd = 0
            agKenpinFlg = 0
            apSKigyoEigyoCd = 0
            Call cDaoGetData("M_店舗仕入先選択", "自動検品区分", "企業CD=" & apKigyoCd & " AND 仕入先CD=" & apSKigyoCd & " AND 店舗CD=" & apTenpoCd, agKenpinKbn)
            Call cDaoGetData("M_仕入先営業所設定", "営業所CD", "企業CD=" & apKigyoCd & " AND 店舗CD=" & apTenpoCd & " AND 仕入先CD=" & apSKigyoCd, apSKigyoEigyoCd)
       Case SQL_NG
        'エラー
            Call asErrorSet(dbErrDescription & "(" & agstrFileOld & ")")
            Call csPutLog("afChkHeadder", dbErrDescription, "Err_gnp040")
            afChkHeadder = False
    End Select
    
End Function

Private Function afChkKigyo() As Boolean
'********************************************************************************
'*  関数名　　: Private Function afChkKigyo() As Boolean
'*  版数　　　: 001
'*  機能概要　: ﾍｯﾀﾞｰ情報のチェックおよび配列格納
'*  引数　　　:
'*  戻り値　　:
'*  備考　　　: 企業CDおよび企業伝票番号チェック
'*  更新履歴　: 2002/11/11 Ver 001 版数を001とする  by 不老
'********************************************************************************
    
    On Error GoTo Err_Handler

    afChkKigyo = True  '戻り値初期化
    
    '伝票番号Numericチェック
    If IsNumeric(apDenpyoNo) = False Then
        Call apSetErrForArray("伝票番号(" & apDenpyoNo & "),企業CD(" & apKigyoCd & "),店舗CD(" & apTenpoCd & ")『伝票番号』" & HFieldErr2)
        afChkKigyo = False
        If aglngErrCnt > 99 Then
            Exit Function
        End If
    Else
        apDenpyoNo = CCur(apDenpyoNo)
        If apDenpyoNo <= 0 Then
            Call apSetErrForArray("伝票番号(" & apDenpyoNo & "),企業CD(" & apKigyoCd & "),店舗CD(" & apTenpoCd & ") 『伝票番号』" & HFieldErr3)
            afChkKigyo = False
            If aglngErrCnt > 99 Then
                Exit Function
            End If
        Else
            apDenpyoNo = CLng(apDenpyoNo)
        End If
    End If
    
    '企業チェック
    '数値チェック
    If IsNumeric(apKigyoCd) = False Then
        Call apSetErrForArray("伝票番号(" & apDenpyoNo & "),企業CD(" & apKigyoCd & "),店舗CD(" & apTenpoCd & ") 『企業』" & HFieldErr2)
        afChkKigyo = False
        If aglngErrCnt > 99 Then
            Exit Function
        End If
    Else
        apKigyoCd = CCur(apKigyoCd)
        If apKigyoCd <= 0 Then
            Call apSetErrForArray("伝票番号(" & apDenpyoNo & "),企業CD(" & apKigyoCd & "),店舗CD(" & apTenpoCd & ") 『企業』" & HFieldErr3)
            afChkKigyo = False
            If aglngErrCnt > 99 Then
                Exit Function
            End If
        Else
            '企業CD存在チェック(INIのAPRICE)
            If Format(apKigyoCd, "00000000") <> aglngFtpKigyoCd Then
                Call apSetErrForArray("伝票番号(" & apDenpyoNo & "),企業CD(" & apKigyoCd & "),店舗CD(" & apTenpoCd & ") 『企業』" & HFieldErr7)
                afChkKigyo = False
                If aglngErrCnt > 99 Then
                    Exit Function
                End If
            End If
        End If
    End If

    '買掛締日取得
    If (afChkKigyo) Then
        Call cDaoGetData("S_買掛締F", "Max(買掛締年月日)", "企業CD=" & apKigyoCd & " AND 仕入先CD=" & apSKigyoCd, agstrKaikakeDay)
    End If

    Exit Function

Err_Handler:
    
    dbErrDescription = Err.Description
    Call csPutLog("afChkKigyo", dbErrDescription, "Err_gnp040")
    Call apSetErrForArray(CStr(dbErrDescription))
    afChkKigyo = False
    
End Function

Private Function afChkHF() As Boolean
'********************************************************************************
'*  関数名　　: Private Function afChkHF() As Boolean
'*  版数　　　: 001
'*  機能概要　: ﾍｯﾀﾞｰ情報のチェック
'*  引数　　　:
'*  戻り値　　:
'*  備考　　　: 企業CDおよび企業伝票番号以外チェック
'*  更新履歴　: 2002/11/11 Ver 001 版数を001とする  by 不老
'*  更新履歴  : 2023/05/08 Ver 004 V2A9-488トーホー様買掛システム（1次フェーズ）  by 徳永
'********************************************************************************
    
    On Error GoTo Err_Handler

    afChkHF = True  '戻り値初期化
    
    '店舗コードチェック
    '数値チェック
    If IsNumeric(apTenpoCd) = False Then
        'エラーメッセージを配列に格納
        Call apSetErrForArray("伝票番号(" & apDenpyoNo & "),企業CD(" & apKigyoCd & "),店舗CD(" & apTenpoCd & ")『店舗コード』" & HFieldErr2)
        afChkHF = False
        If aglngErrCnt > 99 Then
            Exit Function
        End If
    Else
        apTenpoCd = CLng(apTenpoCd)
        If apTenpoCd <= 0 Then
             'エラーメッセージを配列に格納
            Call apSetErrForArray("伝票番号(" & apDenpyoNo & "),企業CD(" & apKigyoCd & "),店舗CD(" & apTenpoCd & ")『店舗コード』" & HFieldErr3)
            afChkHF = False
            If aglngErrCnt > 99 Then
                Exit Function
            End If
        Else
            '店舗CDの存在チェック
            If Not (cDaoGetData("M_店舗", "FC区分", "企業CD=" & apKigyoCd & " AND 店舗CD = " & apTenpoCd, agintFCKbn)) Then
                'エラーメッセージを配列に格納
                Call apSetErrForArray("伝票番号(" & apDenpyoNo & "),企業CD(" & apKigyoCd & "),店舗CD(" & apTenpoCd & ") " & HFieldErr8)
                afChkHF = False
                If aglngErrCnt > 99 Then
                    Exit Function
                End If
            End If
        End If
    End If
    
    '部門コードチェック
    '数値チェック
    If IsNumeric(apBumonCd) = False Then
        'エラーメッセージを配列に格納
        Call apSetErrForArray("伝票番号(" & apDenpyoNo & "),企業CD(" & apKigyoCd & "),店舗CD(" & apTenpoCd & ")『部門コード』" & HFieldErr2)
        afChkHF = False
        If aglngErrCnt > 99 Then
            Exit Function
        End If
    Else
        apBumonCd = CLng(apBumonCd)
        If apBumonCd < 0 Then
             'エラーメッセージを配列に格納
            Call apSetErrForArray("伝票番号(" & apDenpyoNo & "),企業CD(" & apKigyoCd & "),店舗CD(" & apTenpoCd & ")『部門コード』" & HFieldErr3)
            afChkHF = False
            If aglngErrCnt > 99 Then
                Exit Function
            End If
        ElseIf apBumonCd <> 0 Then
            '部門CDの存在チェック
            If Not (cDaoGetData("M_部門", "部門CD", "企業CD=" & apKigyoCd & " AND 店舗CD = " & apTenpoCd & " AND 部門CD = " & apBumonCd)) Then
                'エラーメッセージを配列に格納
                Call apSetErrForArray("伝票番号(" & apDenpyoNo & "),企業CD(" & apKigyoCd & "),店舗CD(" & apTenpoCd & ") " & HFieldErr9)
                afChkHF = False
                If aglngErrCnt > 99 Then
                    Exit Function
                End If
            End If
        End If
    End If
    
    '伝票区分チェック
    '数値チェック
    If IsNumeric(apDenpyoKbn) = False Then
        'エラーメッセージを配列に格納
        Call apSetErrForArray("伝票番号(" & apDenpyoNo & "),企業CD(" & apKigyoCd & "),店舗CD(" & apTenpoCd & ")『伝票区分』" & HFieldErr2)
        afChkHF = False
        If aglngErrCnt > 99 Then
            Exit Function
        End If
    Else
        apDenpyoKbn = CInt(apDenpyoKbn)
        '伝票区分範囲チェック
        If Not (apDenpyoKbn = 0 Or apDenpyoKbn = 1) Then
            'エラーメッセージを配列に格納
            Call apSetErrForArray("伝票番号(" & apDenpyoNo & "),企業CD(" & apKigyoCd & "),店舗CD(" & apTenpoCd & ")" & " 『伝票区分』 " & HFieldErr3)
            afChkHF = False
            If aglngErrCnt > 99 Then
                Exit Function
            End If
        End If
    End If
    
    '支払区分チェック
    '数値チェック
    If IsNumeric(apShiharaiKbn) = False Then
        'エラーメッセージを配列に格納
        Call apSetErrForArray("伝票番号(" & apDenpyoNo & "),企業CD(" & apKigyoCd & "),店舗CD(" & apTenpoCd & ")『支払区分』" & HFieldErr2)
        afChkHF = False
        If aglngErrCnt > 99 Then
            Exit Function
        End If
    Else
        apShiharaiKbn = CInt(apShiharaiKbn)
        '支払区分チェック
        If Not (apShiharaiKbn = 0 Or apShiharaiKbn = 1) Then
            'エラーメッセージを配列に格納
            Call apSetErrForArray("伝票番号(" & apDenpyoNo & "),企業CD(" & apKigyoCd & "),店舗CD(" & apTenpoCd & ")『支払区分』" & HFieldErr3)
            afChkHF = False
            If aglngErrCnt > 99 Then
                Exit Function
            End If
        End If
    End If
    
    '発注日チェック
    '発注日妥当性チェック
'    If apHattyubi <> "9999/99/99" And apHattyubi <> "0000/00/00" And apHattyubi = "//" Then
'        If IsDate(apHattyubi) = False Then
'            'エラーメッセージを配列に格納
'            Call apSetErrForArray("伝票番号(" & apDenpyoNo & "),企業CD(" & apKigyoCd & "),店舗CD(" & apTenpoCd & ")『発注日』" & HFieldErr4)
'            afChkHF = False
'            If aglngErrCnt > 99 Then
'                Exit Function
'            End If
'        End If
'    End If
    
    '仕入日チェック
    '仕入日妥当性チェック
    If IsDate(apShiirebi) = False Then
        'エラーメッセージを配列に格納
        Call apSetErrForArray("伝票番号(" & apDenpyoNo & "),企業CD(" & apKigyoCd & "),店舗CD(" & apTenpoCd & ")『仕入日』" & HFieldErr4)
        afChkHF = False
        If aglngErrCnt > 99 Then
            Exit Function
        End If
    End If
    
    '精算仕入日チェック
    '精算仕入日妥当性チェック
    If IsDate(apSShiirebi) = False Then
        'エラーメッセージを配列に格納
        Call apSetErrForArray("伝票番号(" & apDenpyoNo & "),企業CD(" & apKigyoCd & "),店舗CD(" & apTenpoCd & ")『精算仕入日』" & HFieldErr4)
        afChkHF = False
        If aglngErrCnt > 99 Then
            Exit Function
        End If
    Else
        If apSShiirebi <= agstrKaikakeDay Then
            Call apSetErrForArray("伝票番号(" & apDenpyoNo & "),企業CD(" & apKigyoCd & "),店舗CD(" & apTenpoCd & ") 買掛締日以前のデータは入力できません")
            afChkHF = False  '戻り値ｾｯﾄ
            If aglngErrCnt > 99 Then
                Exit Function
            End If
        End If
    End If
    
    '(仕入先企業ｺｰﾄﾞ)コードチェック
    '数値チェック
    If IsNumeric(apSKigyoCd) = False Then
        'エラーメッセージを配列に格納
        Call apSetErrForArray("伝票番号(" & apDenpyoNo & "),企業CD(" & apKigyoCd & "),店舗CD(" & apTenpoCd & ")『仕入先企業コード』" & HFieldErr2)
        afChkHF = False  '戻り値ｾｯﾄ
        If aglngErrCnt > 99 Then
            Exit Function
        End If
    Else
        apSKigyoCd = CCur(apSKigyoCd)
        If apSKigyoCd <= 0 Then
             'エラーメッセージを配列に格納
            Call apSetErrForArray("伝票番号(" & apDenpyoNo & "),企業CD(" & apKigyoCd & ")『仕入先企業コード』" & HFieldErr3)
            afChkHF = False  '戻り値ｾｯﾄ
            If aglngErrCnt > 99 Then
                Exit Function
            End If
        Else
            '仕入先企業CDの存在チェック
            If Not (cDaoGetData("M_店舗仕入先選択", "仕入先CD", "企業CD=" & apKigyoCd & " And 店舗CD=" & apTenpoCd & " And 仕入先CD=" & apSKigyoCd)) Then
                '企業コードが存在しないとき
                Call apSetErrForArray("伝票番号(" & apDenpyoNo & "),企業CD(" & apKigyoCd & "),店舗CD(" & apTenpoCd & ") " & HFieldErr11)
                afChkHF = False  '戻り値ｾｯﾄ
                If aglngErrCnt > 99 Then
                    Exit Function
                End If
            End If
        End If
    End If
    
    '仕入先営業所コードチェック
    If IsNumeric(apSKigyoEigyoCd) = False Then
        'エラーメッセージを配列に格納
        Call apSetErrForArray("伝票番号(" & apDenpyoNo & "),企業CD(" & apKigyoCd & "),店舗CD(" & apTenpoCd & ")『仕入先営業所コード』" & HFieldErr2)
        afChkHF = False
        If aglngErrCnt > 99 Then
            Exit Function
        End If
    Else
        apSKigyoEigyoCd = CLng(apSKigyoEigyoCd)
        If apSKigyoEigyoCd < 0 Then
             'エラーメッセージを配列に格納
            Call apSetErrForArray("伝票番号(" & apDenpyoNo & "),企業CD(" & apKigyoCd & "),店舗CD(" & apTenpoCd & ")『仕入先営業所コード』" & HFieldErr3)
            afChkHF = False
            If aglngErrCnt > 99 Then
                Exit Function
            End If
        ElseIf apSKigyoEigyoCd <> 0 Then
            '営業所CDの存在チェック
            If Not (cDaoGetData("M_仕入先営業所設定", "営業所CD", "企業CD=" & apKigyoCd & " And 仕入先CD=" & apSKigyoCd & " And 店舗CD=" & apTenpoCd & " AND 営業所CD = " & apSKigyoEigyoCd)) Then
                'エラーメッセージを配列に格納
                Call apSetErrForArray("伝票番号(" & apDenpyoNo & "),企業CD(" & apKigyoCd & "),店舗CD(" & apTenpoCd & ")『仕入先営業所コード』(" & apSKigyoEigyoCd & ") " & HFieldErr5)
                afChkHF = False
                If aglngErrCnt > 99 Then
                    Exit Function
                End If
            End If
        End If
    End If
    
'    '仕入区分チェック
'    If IsNumeric(apShiireKbn) = False Then
'        'エラーメッセージを配列に格納
'        Call apSetErrForArray("伝票番号(" & apDenpyoNo & "),企業CD(" & apKigyoCd & "),店舗CD(" & apTenpoCd & ")『仕入区分』" & HFieldErr2)
'        afChkHF = False
'        If aglngErrCnt > 99 Then
'            Exit Function
'        End If
'    Else
'        apShiireKbn = CInt(apShiireKbn)
'        If apShiireKbn <> 0 Then
'            'エラーメッセージを配列に格納
'            Call apSetErrForArray("伝票番号(" & apDenpyoNo & "),企業CD(" & apKigyoCd & "),店舗CD(" & apTenpoCd & ") " & HFieldErr13)
'            afChkHF = False
'            If aglngErrCnt > 99 Then
'                Exit Function
'            End If
'        End If
'    End If
    
    apShiireKbn = 1
    
    '科目コードチェック
    If IsNumeric(apKamoku) = False Then
       agKamokuCd = 0
    Else
        apKamoku = CLng(apKamoku)
        If apKamoku <> 0 Then
            '店舗CDの存在チェック
            If Not (cDaoGetData("M_科目", "科目CD", "企業CD=" & apKigyoCd & " AND 科目CD = " & apKamoku & " AND 集計区分=0")) Then
                'エラーメッセージを配列に格納
                Call apSetErrForArray("伝票番号(" & apDenpyoNo & "),企業CD(" & apKigyoCd & "),店舗CD(" & apTenpoCd & ") " & HFieldErr15)
                afChkHF = False
                If aglngErrCnt > 99 Then
                    Exit Function
                End If
            End If
        End If
        agKamokuCd = apKamoku
    End If
    
    '発注NOチェック
    '数値チェック
    If apHattyuNo = "" Then
        agHattyuNo = Null
    Else
        If IsNumeric(apHattyuNo) = False Then
            'エラーメッセージを配列に格納
            Call apSetErrForArray("伝票番号(" & apDenpyoNo & "),企業CD(" & apKigyoCd & "),店舗CD(" & apTenpoCd & ")『発注NO』" & HFieldErr2)
            afChkHF = False
            If aglngErrCnt > 99 Then
                Exit Function
            End If
        Else
            agHattyuNo = CLng(apHattyuNo)
        End If
     End If

    Exit Function

Err_Handler:
    
    dbErrDescription = Err.Description
    Call csPutLog("afChkHF", dbErrDescription, "Err_gnp040")
    Call apSetErrForArray(CStr(dbErrDescription))
    afChkHF = False

End Function

Private Function afSetDataHF() As Boolean
'********************************************************************************
'*  関数名　　: Private Function afSetDataHF() As Boolean
'*  版数　　　: 001
'*  機能概要　: HFのデータ格納
'*  引数　　　:
'*  戻り値　　:
'*  備考　　　:
'*  更新履歴　: 2002/11/12 Ver 001 版数を001とする  by 不老
'********************************************************************************
Dim apstrTemp() As String
Dim apintResultFlg As Integer

    '端数処理区分の取得
    If IsNumeric(apKigyoCd) Then
        dbSQL = "select 合計端数桁数,合計端数処理区分,消費税端数桁数,消費税端数処理区分 from M_企業仕入先 Where 企業CD = " & apKigyoCd & " AND 仕入先CD = " & apSKigyoCd
        apintResultFlg = cDaoSel2Mem(dbSQL, apstrTemp())    'ﾃﾞｰﾀ取得（戻り値ｾｯﾄ）
        Select Case apintResultFlg
            Case SQL_SUCCESS
                agintHasuKeta = CInt(apstrTemp(0, 0))                 '合計端数桁数
                agintHasuSyori = CInt(apstrTemp(1, 0))                '合計端数処理区分
                agintZeiHasuKeta = CInt(apstrTemp(2, 0))              '消費税端数桁数
                agintZeiHasuSyori = CInt(apstrTemp(3, 0))             '消費税端数処理区分
            Case SQL_NG
            'エラー
                Call asErrorSet(dbErrDescription & "(" & agstrFileOld & ")")
        End Select
    End If
    
    ReDim Preserve agstrDenpyoHF(21, 0)
    
    'ﾍｯﾀﾞｰ情報初期ｾｯﾄ
    agstrDenpyoHF(0, 0) = apKigyoCd                 '企業CD
    agstrDenpyoHF(1, 0) = apDenpyoNo                '企業伝票番号
    agstrDenpyoHF(2, 0) = 0                         '元企業伝票番号
    agstrDenpyoHF(3, 0) = agSDenpyoNo               '仕入先伝票番号
    agstrDenpyoHF(4, 0) = apTenpoCd                 '店舗CD
    agstrDenpyoHF(5, 0) = apBumonCd                 '部門CD
    agstrDenpyoHF(6, 0) = apSKigyoCd                '仕入先CD
    agstrDenpyoHF(7, 0) = apSKigyoEigyoCd           '仕入先営業所CD
    agstrDenpyoHF(8, 0) = agKamokuCd                '科目CD
    agstrDenpyoHF(9, 0) = agHattyubi                '発注日
    agstrDenpyoHF(10, 0) = apShiirebi               '仕入日
    agstrDenpyoHF(11, 0) = apSShiirebi              '精算仕入日
    agstrDenpyoHF(12, 0) = agKenpinKbn              '検品区分
    agstrDenpyoHF(13, 0) = apDenpyoKbn              '伝票区分
    agstrDenpyoHF(14, 0) = apShiharaiKbn            '支払区分
    agstrDenpyoHF(15, 0) = 0                        '店舗伝票合計金額
    agstrDenpyoHF(16, 0) = 0                        '店舗伝票外税対象金額
    agstrDenpyoHF(17, 0) = 0                        '店舗伝票外税消費税金額
    agstrDenpyoHF(18, 0) = 0                        '伝票合計金額
    agstrDenpyoHF(19, 0) = 0                        '伝票外税対象金額
    agstrDenpyoHF(20, 0) = 0                        '伝票外税消費税金額
    If agblnInsFlg = CON_KOUSIN Then                '更新フラグ
        agstrDenpyoHF(21, 0) = 0
    Else
        agstrDenpyoHF(21, 0) = 1
    End If

End Function

Private Function afCompHF() As Boolean
'********************************************************************************
'*  関数名　　: Private Function afCompHF() As Boolean
'*  版数　　　: 001
'*  機能概要　: ﾍｯﾀﾞｰ情報のチェック
'*  引数　　　:
'*  戻り値　　:
'*  備考　　　: データベースとの照合
'*  更新履歴　: 2002/11/12 Ver 001 版数を001とする  by 不老
'********************************************************************************
Dim xValue As Variant

    afCompHF = True  '戻り値初期化
    
    '店舗CD
    If Not (CLng(agstrNyukaDenpyoHF(1, 0)) = apTenpoCd) Then
        Call apSetErrForArray("伝票番号(" & apDenpyoNo & "),企業CD(" & apKigyoCd & "),店舗CD(" & apTenpoCd & ")『店舗コード』" & HFieldErr12)
        afCompHF = False  '戻り値ｾｯﾄ
        If aglngErrCnt > 99 Then
            Exit Function
        End If
    End If
    
    '部門CD
    If Not (CLng(agstrNyukaDenpyoHF(2, 0)) = apBumonCd) Then
        Call apSetErrForArray("伝票番号(" & apDenpyoNo & "),企業CD(" & apKigyoCd & "),店舗CD(" & apTenpoCd & ")『部門コード』" & HFieldErr12)
        afCompHF = False  '戻り値ｾｯﾄ
        If aglngErrCnt > 99 Then
            Exit Function
        End If
    End If
    
    '仕入先CD
    If Not (CCur(agstrNyukaDenpyoHF(3, 0)) = apSKigyoCd) Then
        Call apSetErrForArray("伝票番号(" & apDenpyoNo & "),企業CD(" & apKigyoCd & "),店舗CD(" & apTenpoCd & ")『仕入先コード』" & HFieldErr12)
        afCompHF = False  '戻り値ｾｯﾄ
        If aglngErrCnt > 99 Then
            Exit Function
        End If
    End If
    
    '営業所CD
'    If Not (CLng(agstrNyukaDenpyoHF(4, 0)) = apSKigyoEigyoCd) Then
'        Call apSetErrForArray("伝票番号(" & apDenpyoNo & "),企業CD(" & apKigyoCd & "),店舗CD(" & apTenpoCd & ")『営業所コード』" & HFieldErr12)
'        afCompHF = False  '戻り値ｾｯﾄ
'        If aglngErrCnt > 99 Then
'            Exit Function
'        End If
'    End If
    'S_入出荷予定伝票HF既存の場合は、S_入出荷予定伝票HF.仕入先営業所CDを設定
    If agblnInsFlg = CON_KOUSIN Then
        apSKigyoEigyoCd = agstrNyukaDenpyoHF(4, 0)
    End If
    
    '仕入日
'    If Not (CStr(agstrNyukaDenpyoHF(6, 0)) = apShiirebi) Then
'        Call apSetErrForArray("伝票番号(" & apDenpyoNo & "),企業CD(" & apKigyoCd & "),店舗CD(" & apTenpoCd & ")『仕入日』" & HFieldErr12)
'        afCompHF = False  '戻り値ｾｯﾄ
'        If aglngErrCnt > 99 Then
'            Exit Function
'        End If
'    End If
    'S_入出荷予定伝票HF既存の場合は、S_入出荷予定伝票HF.仕入日を設定
    If agblnInsFlg = CON_KOUSIN Then
        apShiirebi = agstrNyukaDenpyoHF(6, 0)
    End If
    
    '精算仕入日(買掛締めチェック)
    If apSShiirebi <= agstrKaikakeDay Then
    Else
'        If agstrNyukaDenpyoHF(7, 0) <= agstrKaikakeDay And agstrNyukaDenpyoHF(11, 0) = 1 Then
'            Call apSetErrForArray("伝票番号(" & apDenpyoNo & "),企業CD(" & apKigyoCd & "),店舗CD(" & apTenpoCd & ") 買掛締日以前のデータは変更できません")
'            afCompHF = False  '戻り値ｾｯﾄ
'            If aglngErrCnt > 99 Then
'                Exit Function
'            End If
'        End If
    End If
    
    '伝票区分
    If Not (CInt(agstrNyukaDenpyoHF(9, 0)) = apDenpyoKbn) Then
        Call apSetErrForArray("伝票番号(" & apDenpyoNo & "),企業CD(" & apKigyoCd & "),店舗CD(" & apTenpoCd & ")『伝票区分』" & HFieldErr12)
        afCompHF = False  '戻り値ｾｯﾄ
        If aglngErrCnt > 99 Then
            Exit Function
        End If
    End If
    
    '支払区分
    If Not (CInt(agstrNyukaDenpyoHF(10, 0)) = apShiharaiKbn) Then
        Call apSetErrForArray("伝票番号(" & apDenpyoNo & "),企業CD(" & apKigyoCd & "),店舗CD(" & apTenpoCd & ")『支払区分』" & HFieldErr12)
        afCompHF = False  '戻り値ｾｯﾄ
        If aglngErrCnt > 99 Then
            Exit Function
        End If
    End If
    
End Function

Private Function afChkMeisai(apintIdx As Integer) As Boolean
'********************************************************************************
'*  関数名　　: Private Function afChkMeisai(apintIdx As Long) As Boolean
'*  版数　　　: 001
'*  機能概要　: 明細情報のチェックおよび配列格納
'*  引数　　　: apintIdx:配列添え字
'*  戻り値　　: True:成功        false:失敗
'*  備考　　　:
'*  更新履歴　: 2002/11/11 Ver 001 版数を001とする  by 不老
'*  更新履歴　: 2023/05/08 Ver 004 V2A9-488トーホー様買掛システム（1次フェーズ）  by 徳永
'********************************************************************************
Dim apintResultFlg As Integer   '検索結果
Dim xMojiCnt As Integer
Dim xTblTmp() As String
Dim apTenpogotoTankaUseKubun() As Integer '店舗毎単価使用区分フラグ

On Error GoTo Err_Handler

    afChkMeisai = True    '戻り値初期化
    
    'データ分割
    apMDenpyoNo = Mid(agstrDataStrAry(apintIdx), 4, 8)                  '伝票ナンバー
    apMGyoNo = Mid(agstrDataStrAry(apintIdx), 12, 2)                    '行番号
    apMKigyoSyohinCd = Mid(agstrDataStrAry(apintIdx), 14, 13)           '企業商品コード
    apMShiireSyohinCd = Mid(agstrDataStrAry(apintIdx), 27, 13)          '仕入先商品コード
    apMTaniSu = Mid(agstrDataStrAry(apintIdx), 40, 10)                  '発注単位数
    apMLotSu = Mid(agstrDataStrAry(apintIdx), 50, 8)                    '発注ロット数
    apMHattyuTani = Mid(agstrDataStrAry(apintIdx), 58, 8)               '発注単位
    xMojiCnt = ZenCnt(CStr(apMHattyuTani))                              '全角を考慮
    apMHattyuTani = Mid(agstrDataStrAry(apintIdx), 58, 8 - xMojiCnt)
    apMFugo = Mid(agstrDataStrAry(apintIdx), 66 - xMojiCnt, 1)          '数量符号
    apMSuryo = Mid(agstrDataStrAry(apintIdx), 67 - xMojiCnt, 10)        '数量
    apMGentanka = Mid(agstrDataStrAry(apintIdx), 77 - xMojiCnt, 9)      '原単価
    apMGenkaFugo = Mid(agstrDataStrAry(apintIdx), 86 - xMojiCnt, 1)     '原価金額符号
    apMGenkaKin = Mid(agstrDataStrAry(apintIdx), 87 - xMojiCnt, 10)     '原価金額
    apMBiko = Mid(agstrDataStrAry(apintIdx), 97 - xMojiCnt, 32)         '備考
    
    '企業伝票番号,行番号チェック
    If Not (afChkLine()) Then
        afChkMeisai = False
        Exit Function
    End If

    'VM_企業店舗食材情報取得
    dbSQL = "SELECT 店舗単価=CASE"
    dbSQL = dbSQL & " WHEN 新仕入先開始日 <='" & apShiirebi & "' THEN"
    dbSQL = dbSQL & " CASE"
    dbSQL = dbSQL & "    WHEN IsNull(新適用開始日_店舗毎,'') <> '' AND ('" & apShiirebi & "' BETWEEN IsNull(新適用開始日_店舗毎,'') AND IsNull(新適用終了日_店舗毎,'')) AND 新店舗毎単価使用区分 = 1"
    dbSQL = dbSQL & "    THEN"
    dbSQL = dbSQL & "      CASE WHEN IsNull(新新単価開始日_店舗毎,0)<= '" & apShiirebi & "'"
    dbSQL = dbSQL & "      THEN IsNull(新店舗新売価_店舗毎,0) ELSE IsNull(新店舗旧売価_店舗毎,0) END"
    dbSQL = dbSQL & "    ELSE"
    dbSQL = dbSQL & "      CASE WHEN IsNull(新新単価開始日,0)<= '" & apShiirebi & "'"
    dbSQL = dbSQL & "      THEN IsNull(新店舗新売価,0) ELSE IsNull(新店舗旧売価,0) END"
    dbSQL = dbSQL & "    END"
    dbSQL = dbSQL & " ELSE"
    dbSQL = dbSQL & "   CASE"
    dbSQL = dbSQL & "    WHEN IsNull(適用開始日_店舗毎,'') <> '' AND ('" & apShiirebi & "' BETWEEN IsNull(適用開始日_店舗毎,'') AND IsNull(適用終了日_店舗毎,'')) AND 店舗毎単価使用区分 = 1"
    dbSQL = dbSQL & "    THEN"
    dbSQL = dbSQL & "      CASE WHEN IsNull(新単価開始日_店舗毎,0)<= '" & apShiirebi & "'"
    dbSQL = dbSQL & "      THEN IsNull(店舗新売価_店舗毎,0) ELSE IsNull(店舗旧売価_店舗毎,0) END"
    dbSQL = dbSQL & "    ELSE"
    dbSQL = dbSQL & "      CASE WHEN IsNull(新単価開始日,0)<= '" & apShiirebi & "'"
    dbSQL = dbSQL & "      THEN IsNull(店舗新売価,0) ELSE IsNull(店舗旧売価,0) END"
    dbSQL = dbSQL & "    END"
    dbSQL = dbSQL & " END"
    
    dbSQL = dbSQL & ",IsNull(仕入先CD,0),IsNull(発注入数,0), IsNull(相場品区分,0)"
    dbSQL = dbSQL & ",適用区分  = CASE WHEN IsNull(新単価開始日,'')<='" & apShiirebi & "' THEN IsNull(店舗新単価適用区分,0) ELSE IsNull(店舗旧単価適用区分,0) END"
    dbSQL = dbSQL & ",適用値  = CASE WHEN IsNull(新単価開始日,'')<='" & apShiirebi & "' THEN IsNull(元店舗新売価,0) ELSE IsNull(元店舗旧売価,0) END"
    dbSQL = dbSQL & ",IsNull(新仕入先CD,0),IsNull(新発注入数,0), IsNull(新相場品区分,0)"
    dbSQL = dbSQL & ",新適用区分  = CASE WHEN IsNull(新新単価開始日,'')<='" & apShiirebi & "' THEN IsNull(新店舗新単価適用区分,0) ELSE IsNull(新店舗旧単価適用区分,0) END"
    dbSQL = dbSQL & ",新適用値  = CASE WHEN IsNull(新新単価開始日,'')<='" & apShiirebi & "' THEN IsNull(新元店舗新売価,0) ELSE IsNull(新元店舗旧売価,0) END"
    
    dbSQL = dbSQL & " FROM VM_企業店舗食材 "
    dbSQL = dbSQL & " WHERE 企業CD = " & apKigyoCd & " AND 店舗CD = " & apTenpoCd & " AND 企業食材CD = '" & apMKigyoSyohinCd & "' "
    apintResultFlg = cDaoSel2Mem(dbSQL, xTblTmp())    'ﾃﾞｰﾀ取得（戻り値ｾｯﾄ）
    Select Case apintResultFlg
    Case SQL_DATA_NONE
        Call apSetErrForArray("伝票番号(" & apDenpyoNo & "),企業CD(" & apKigyoCd & "),店舗CD(" & apTenpoCd & "),行番号(" & apMGyoNo & ")" & MFieldErr4)
        afChkMeisai = False
    Case SQL_SUCCESS
'        agTTanka = xTblTmp(0, 0) 店舗仕入単価はTEXTより
        Select Case CCur(apSKigyoCd)
        Case CCur(xTblTmp(1, 0))
        '旧仕入先
            agIriSU = xTblTmp(2, 0)
            agSouba = xTblTmp(3, 0)
            agTekiyo = xTblTmp(5, 0)
            agTekiyoKbn = xTblTmp(4, 0)
        Case CCur(xTblTmp(6, 0))
        '新仕入先
            agIriSU = xTblTmp(7, 0)
            agSouba = xTblTmp(8, 0)
            agTekiyo = xTblTmp(10, 0)
            agTekiyoKbn = xTblTmp(9, 0)
        Case Else
            Call apSetErrForArray("伝票番号(" & apDenpyoNo & "),企業CD(" & apKigyoCd & "),店舗CD(" & apTenpoCd & "),行番号(" & apMGyoNo & ")" & MFieldErr13)
            aglngErrCnt = aglngErrCnt + 1
            afChkMeisai = False
        End Select
        If agintFCKbn = 1 Then
        'FC
            Select Case agTekiyoKbn
            Case 0
                agTTanka = asKetaSyori(CCur(apMGentanka) / 100 * (1 + CCur(agTekiyo) / 100), 1, 1)
            Case 1
                agTTanka = CCur(apMGentanka) / 100 + CCur(agTekiyo)
            Case Else
                agTTanka = xTblTmp(0, 0)
            End Select
        Else
        '直営
            agTTanka = apMGentanka / 100
        End If
        
    Case SQL_NG
        Call asErrorSet(Replace(dbErrDescription, "'", "") & "(" & agstrFileOld & ")")
        Call csPutLog("afChkMeisai", dbErrDescription, "Err_gnp040")
        afChkMeisai = False
        Exit Function
    End Select

    '明細部チェック
    If Not (afChkMF()) Then
        aglngErrCnt = aglngErrCnt + 1
        afChkMeisai = False
    End If

    If agblnInsFlg = CON_KOUSIN Then
        '更新時
        dbSQL = "SELECT 企業CD,企業伝票番号,行番号,企業食材CD,業者食材CD," & _
                "発注数量,出荷数量,仕入数量,店舗仕入単価,店舗仕入金額,仕入単価,仕入金額 " & _
                "FROM S_入出荷予定伝票MF " & _
                "WHERE 企業CD = " & apKigyoCd & " AND 企業伝票番号 = " & agcurSubDenpyoNo & " AND 行番号 = " & apMGyoNo
        apintResultFlg = cDaoSel2Mem(dbSQL, agstrNyukaDenpyoMF())    'ﾃﾞｰﾀ取得（戻り値ｾｯﾄ）
        Select Case apintResultFlg
        Case SQL_DATA_NONE
'            Call apSetErrForArray("伝票番号(" & apDenpyoNo & "),企業CD(" & apKigyoCd & "),店舗CD(" & apTenpoCd & "),行番号(" & apMGyoNo & ")" & MFieldErr9)
'            afChkMeisai = False
        Case SQL_SUCCESS
'            agTTanka = agstrNyukaDenpyoMF(8, 0) 店舗仕入単価はTEXTより
            If Not (afCompMF) Then
                afChkMeisai = False
            End If
        Case SQL_NG
            Call asErrorSet(Replace(dbErrDescription, "'", "") & "(" & agstrFileOld & ")")
            Call csPutLog("afChkMeisai", dbErrDescription, "Err_gnp040")
            afChkMeisai = False
            Exit Function
        End Select
    Else
        '新規登録時
        '科目CD取得
        If apMGyoNo = 1 And aglngDaibunrui <> 0 And agKamokuCd = 0 Then
            Call cDaoGetData("M_大分類", "科目CD", "企業CD=" & apKigyoCd & " AND 大分類CD=" & aglngDaibunrui, agKamokuCd)
            agstrDenpyoHF(8, 0) = agKamokuCd
        End If
    End If

Exit Function

Err_Handler:
    
    Call asErrorSet(Replace(Err.Description, "'", "") & "(" & agstrFileOld & ")")
    Call csPutLog("afChkMeisai", dbErrDescription, "Err_gnp040")
    afChkMeisai = False

End Function

Private Function afChkLine() As Boolean
'********************************************************************************
'*  関数名　　: Private Function afChkLine() As Boolean
'*  版数　　　: 001
'*  機能概要　: 明細情報のチェック(企業伝票番号,行番号チェック)
'*  引数　　　:
'*  戻り値　　:
'*  備考　　　:
'*  更新履歴　: 2002/11/12 Ver 001 版数を001とする  by 不老
'********************************************************************************
Dim i As Integer
Dim xCnt As Integer
Dim xMsu As Integer

On Error GoTo Err_Handler

    afChkLine = True  '戻り値初期化
'    agstrDenpyoHF(18, 0) = CCur(agstrDenpyoHF(18, 0)) + 1                                   '明細件数

    '伝票番号Numericチェック
    If IsNumeric(apMDenpyoNo) = False Then
        'エラーメッセージを配列に格納
        Call apSetErrForArray("伝票番号(" & apDenpyoNo & "),企業CD(" & apKigyoCd & "),店舗CD(" & apTenpoCd & "),行番号(" & apMGyoNo & ")『伝票番号』 " & MFieldErr1)
        afChkLine = False  '戻り値ｾｯﾄ
        If aglngErrCnt > 99 Then
            Exit Function
        End If
    Else
        apMDenpyoNo = CLng(apMDenpyoNo)
        If Not (apMDenpyoNo = apDenpyoNo) Then
            'エラーメッセージを配列に格納
            Call apSetErrForArray("伝票番号(" & apDenpyoNo & "),企業CD(" & apKigyoCd & "),店舗CD(" & apTenpoCd & "),行番号(" & apMGyoNo & ")" & MFieldErr5)
            afChkLine = False  '戻り値ｾｯﾄ
            If aglngErrCnt > 99 Then
                Exit Function
            End If
        End If
    End If
    
    '行番号Numericチェック
    '数値チェック
    If IsNumeric(apMGyoNo) = False Then
        'エラーメッセージを配列に格納
        Call apSetErrForArray("伝票番号(" & apDenpyoNo & "),企業CD(" & apKigyoCd & "),店舗CD(" & apTenpoCd & "),行番号(" & apMGyoNo & ")『行番号』" & MFieldErr1)
        afChkLine = False  '戻り値ｾｯﾄ
        If aglngErrCnt > 99 Then
            Exit Function
        End If
    Else
        apMGyoNo = CLng(apMGyoNo)
        If CLng(apMGyoNo) <= 0 Or CLng(apMGyoNo) > 6 Then
            Call apSetErrForArray("伝票番号(" & apDenpyoNo & "),企業CD(" & apKigyoCd & "),店舗CD(" & apTenpoCd & "),行番号(" & apMGyoNo & ")『行番号』" & HFieldErr3)
            afChkLine = False  '戻り値ｾｯﾄ
            If aglngErrCnt > 99 Then
                Exit Function
            End If
        Else
        
            '行番号並びチェック
            xMsu = cGetArrayCount(agstrDenpyoMF)
            If apMGyoNo = 1 Then
                If xMsu <> 0 Then
                    Call apSetErrForArray("伝票番号(" & apDenpyoNo & "),企業CD(" & apKigyoCd & "),店舗CD(" & apTenpoCd & "),行番号(" & apMGyoNo & ")" & MFieldErr6)
                    afChkLine = False  '戻り値ｾｯﾄ
                    If aglngErrCnt > 99 Then
                        Exit Function
                    End If
                End If
            Else
                
                '行番号重複チェック
                xCnt = xMsu - 1
                For i = 0 To xCnt
                    If agstrDenpyoMF(2, i) = apMGyoNo Then
                        Call apSetErrForArray("伝票番号(" & apDenpyoNo & "),企業CD(" & apKigyoCd & "),店舗CD(" & apTenpoCd & ") 同じ行番号(" & apMGyoNo & ")が存在します")
                        afChkLine = False  '戻り値ｾｯﾄ
                        If aglngErrCnt > 99 Then
                            Exit Function
                        End If
                    End If
                Next
                
                '行番号並びチェック
                If xCnt < 0 Or xCnt = xMsu Then
                    If xMsu <> apMGyoNo - 1 Then
                        Call apSetErrForArray("伝票番号(" & apDenpyoNo & "),企業CD(" & apKigyoCd & "),店舗CD(" & apTenpoCd & "),行番号(" & apMGyoNo & ")" & MFieldErr6)
                        afChkLine = False  '戻り値ｾｯﾄ
                        If aglngErrCnt > 99 Then
                            Exit Function
                        End If
                    End If
                End If
            End If
        End If
    End If
    
    Exit Function

Err_Handler:
    
    If Err.Description = "" Then
        dbErrDescription = ""
    End If
    Call csPutLog("afChkLine", dbErrDescription, "Err_gnp040")
    Call apSetErrForArray(CStr(dbErrDescription))
    afChkLine = False

End Function

Private Function afChkMF() As Boolean
'********************************************************************************
'*  関数名　　: Private Function afChkMF() As Boolean
'*  版数　　　: 001
'*  機能概要　: 明細情報のチェック(企業CDおよび企業伝票番号以外)
'*  引数　　　:
'*  戻り値　　:
'*  備考　　　:
'*  更新履歴　: 2002/11/12 Ver 001 版数を001とする  by 不老
'*            : 2016/11/17 食材の税区分取得処理のコメントアウトを削除 by 末永
'********************************************************************************
Dim apblnErrorFlg As Boolean
Dim xTemp As Variant
Dim xstrTemp() As String
Dim xSql As String

    apblnErrorFlg = True
    agstrSyokutiSyokuzaiCd = Trim(apMShiireSyohinCd)
    afChkMF = True  '戻り値初期化
    
    '企業商品コードチェック
    '文字チェック
    apMKigyoSyohinCd = Trim(apMKigyoSyohinCd)
    If StringChk(apMKigyoSyohinCd) = False Then
        'エラーメッセージを配列に格納
        Call apSetErrForArray("伝票番号(" & apMDenpyoNo & "),企業CD(" & apKigyoCd & "),店舗CD(" & apTenpoCd & "),行番号(" & apMGyoNo & ")" & " 『企業商品コード』 不正な文字を使用しています ")
        afChkMF = False
        If aglngErrCnt > 99 Then
            Exit Function
        End If
    Else
        If agblnInsFlg <> CON_KOUSIN Then
        
            '企業商品CDの存在チェック(VM_企業店舗食材に企業食材CDが存在しない場合エラー)
'            If Not (cDaoGetData("VM_企業店舗食材", "大分類CD", "企業CD=" & apKigyoCd & " AND 店舗CD=" & apTenpoCd & " And 企業食材CD='" & apMKigyoSyohinCd & _
'               "' And CASE WHEN 新仕入先開始日 >= '" & agstrDenpyoHF(10, 0) & "' THEN 業者食材CD ELSE 新業者食材CD END = '" & agstrSyokutiSyokuzaiCd & "'", aglngDaibunrui)) Then
'                agstrSyokutiSyokuzaiCd = Trim(apMShiireSyohinCd)
'                xSql = "SELECT 企業食材CD,CASE WHEN 新仕入先開始日 >= '" & agstrDenpyoHF(10, 0) & "' THEN 業者食材CD ELSE 新業者食材CD END" & _
'                       ",大分類CD FROM VM_企業店舗食材 WHERE 企業CD = " & apKigyoCd & " AND 店舗CD=" & apTenpoCd & " And 諸口区分=1 AND " & _
'                       "CASE WHEN 新仕入先開始日 >= '" & agstrDenpyoHF(10, 0) & "' THEN 仕入先CD ELSE 新仕入先CD END = " & apSKigyoCd
'                Select Case cDaoSel2Mem(xSql, xstrTemp())
'                Case SQL_SUCCESS
'                    apMKigyoSyohinCd = xstrTemp(0, 0)
'                    agstrSyokutiSyokuzaiCd = xstrTemp(1, 0)
'                    aglngDaibunrui = CInt(xstrTemp(2, 0))
'                Case SQL_DATA_NONE
'                    Call apSetErrForArray("伝票番号(" & apMDenpyoNo & "),企業CD(" & apKigyoCd & "),店舗CD(" & apTenpoCd & "),行番号(" & apMGyoNo & ")" & MFieldErr13)
'                    afChkMF = False
'                    If aglngErrCnt > 99 Then
'                        Exit Function
'                    End If
'                End Select
'            End If
            If Not (cDaoGetData("VM_企業店舗食材", "大分類CD", "企業CD=" & apKigyoCd & " AND 店舗CD=" & apTenpoCd & " And 企業食材CD='" & apMKigyoSyohinCd & "'", aglngDaibunrui)) Then
                agstrSyokutiSyokuzaiCd = Trim(apMShiireSyohinCd)
                Call apSetErrForArray("伝票番号(" & apMDenpyoNo & "),企業CD(" & apKigyoCd & "),店舗CD(" & apTenpoCd & "),行番号(" & apMGyoNo & ")" & MFieldErr14)
                afChkMF = False
                If aglngErrCnt > 99 Then
                    Exit Function
                End If
            End If
        End If
    End If
    
    '仕入先商品コードチェック
    '文字チェック
    apMShiireSyohinCd = Trim(apMShiireSyohinCd)
    If StringChk(apMShiireSyohinCd) = False Then
        'エラーメッセージを配列に格納
        Call apSetErrForArray("伝票番号(" & apMDenpyoNo & "),企業CD(" & apKigyoCd & "),店舗CD(" & apTenpoCd & "),行番号(" & apMGyoNo & ")" & " 『仕入先商品コード』 不正な文字を使用しています ")
        afChkMF = False
        If aglngErrCnt > 99 Then
            Exit Function
        End If
    Else
        dbSQL = " SELECT 新仕入先開始日, ISNULL(消費税区分, 0), ISNULL(新消費税区分, 0),　消費税新区分開始日, 新消費税新区分開始日, ISNULL(消費税新区分, 0), ISNULL(新消費税新区分, 0)  " & _
                " , ISNULL(消費税率区分, 0), ISNULL(新消費税率区分, 0) " & _
                " FROM VM_企業店舗食材 " & _
                " WHERE 企業CD = " & apKigyoCd & " AND 店舗CD = " & apTenpoCd & " AND 企業食材CD ='" & apMKigyoSyohinCd & "'"

        Select Case cDaoSel2Mem(dbSQL, agstrVMShokuzaiInfo())
            Case SQL_SUCCESS
                agstrShiiresakiKaishibi = agstrVMShokuzaiInfo(0, 0)               '新仕入先開始日
                agstrZeiNewKbnKaishibi = agstrVMShokuzaiInfo(3, 0)                '消費税新区分開始日
                agstrNewZeiNewKbnKaishibi = agstrVMShokuzaiInfo(4, 0)             '新消費税新区分開始日

                '消費税区分・消費税率区分の取得
                If apShiirebi < agstrShiiresakiKaishibi Then
                    If apShiirebi < agstrZeiNewKbnKaishibi Then
                        agintZeiKbn = CInt(agstrVMShokuzaiInfo(1, 0))                '消費税区分
                    Else
                        agintZeiKbn = CInt(agstrVMShokuzaiInfo(5, 0))                '消費税新区分
                    End If
                    agintZeiRituKbn = CInt(agstrVMShokuzaiInfo(7, 0))                '消費税率区分
                Else
                    If apShiirebi < agstrNewZeiNewKbnKaishibi Then
                        agintZeiKbn = CInt(agstrVMShokuzaiInfo(2, 0))                '新消費税区分
                    Else
                        agintZeiKbn = CInt(agstrVMShokuzaiInfo(6, 0))                '新消費税新区分
                    End If
                    agintZeiRituKbn = CInt(agstrVMShokuzaiInfo(8, 0))                '新消費税率区分
                End If
                
                
                
            Case Else
                'エラー
                Call apSetErrForArray("伝票番号(" & apMDenpyoNo & "),企業CD(" & apKigyoCd & "),店舗CD(" & apTenpoCd & "),行番号(" & apMGyoNo & ")" & MFieldErr14)
                afChkMF = False
                If aglngErrCnt > 99 Then
                    Exit Function
                End If
        End Select


'        '業者食材CDの存在チェック
'        If Not (cDaoGetData("M_業者企業食材", "消費税区分", "企業CD=" & apKigyoCd & " AND 業者CD=" & apSKigyoCd & " And 業者食材CD='" & apMShiireSyohinCd & "'", agintZeiKbn)) Then
'            'エラーメッセージを配列に格納
'            Call apSetErrForArray("伝票番号(" & apMDenpyoNo & "),企業CD(" & apKigyoCd & "),店舗CD(" & apTenpoCd & "),行番号(" & apMGyoNo & ")業者食材マスタに業者食材CD(" & apMShiireSyohinCd & ")存在しません")
'            afChkMF = False
'            If aglngErrCnt > 99 Then
'                Exit Function
'            End If
'        End If
    End If
    
    '発注単位数チェック
    '数値チェック
    If IsNumeric(apMTaniSu) = False Then
        'エラーメッセージを配列に格納
        Call apSetErrForArray("伝票番号(" & apMDenpyoNo & "),企業CD(" & apKigyoCd & "),店舗CD(" & apTenpoCd & "),行番号(" & apMGyoNo & ")" & " 『発注単位数』 " & MFieldErr1)
        afChkMF = False
        apMTaniSu = 0
        If aglngErrCnt > 99 Then
            Exit Function
        End If
    Else
        apMTaniSu = CCur(apMTaniSu) / 1000
        If apMTaniSu <= 0 Then
            'エラーメッセージを配列に格納
            Call apSetErrForArray("伝票番号(" & apMDenpyoNo & "),企業CD(" & apKigyoCd & "),店舗CD(" & apTenpoCd & "),行番号(" & apMGyoNo & ")" & " 『発注単位数』 " & MFieldErr2)
            afChkMF = False
            If aglngErrCnt > 99 Then
                Exit Function
            End If
        End If
    End If
    
    '発注ロット数チェック
    '数値チェック
    If IsNumeric(apMLotSu) = False Then
        'エラーメッセージを配列に格納
        Call apSetErrForArray("伝票番号(" & apMDenpyoNo & "),企業CD(" & apKigyoCd & "),店舗CD(" & apTenpoCd & "),行番号(" & apMGyoNo & ")" & " 『発注ロット数』 " & MFieldErr1)
        afChkMF = False
        apMLotSu = 0
        If aglngErrCnt > 99 Then
            Exit Function
        End If
    Else
        apMLotSu = CCur(apMLotSu) / 10
    End If
    
    '発注単位チェック
    'NULLチェック
    If IsNull(apMHattyuTani) Then
        'エラーメッセージを配列に格納
        Call apSetErrForArray("伝票番号(" & apMDenpyoNo & "),企業CD(" & apKigyoCd & "),店舗CD(" & apTenpoCd & "),行番号(" & apMGyoNo & ")" & " 『発注単位』 " & MFieldErr8)
        afChkMF = False
        If aglngErrCnt > 99 Then
            Exit Function
        End If
    End If
    
    '数量符号チェック
    If Not (apMFugo = " " Or apMFugo = "-") Then
        'エラーメッセージを配列に格納
        Call apSetErrForArray("伝票番号(" & apMDenpyoNo & "),企業CD(" & apKigyoCd & "),店舗CD(" & apTenpoCd & "),行番号(" & apMGyoNo & ")" & " 『数量符号』 " & MFieldErr2)
        afChkMF = False
        apblnErrorFlg = False
        If aglngErrCnt > 99 Then
            Exit Function
        End If
    ElseIf apMFugo = "-" Then
        If apDenpyoKbn = 1 Then
            'エラーメッセージを配列に格納
            Call apSetErrForArray("伝票番号(" & apMDenpyoNo & "),企業CD(" & apKigyoCd & "),店舗CD(" & apTenpoCd & "),行番号(" & apMGyoNo & ")" & " 返品データは数量マイナス入力は不可です")
            afChkMF = False
            apblnErrorFlg = False
            If aglngErrCnt > 99 Then
                Exit Function
            End If
        End If
    End If
    
    '数量チェック
    '数値チェック
    If IsNumeric(apMSuryo) = False Then
        'エラーメッセージを配列に格納
        Call apSetErrForArray("伝票番号(" & apMDenpyoNo & "),企業CD(" & apKigyoCd & "),店舗CD(" & apTenpoCd & "),行番号(" & apMGyoNo & ")" & " 『数量』 " & MFieldErr1)
        afChkMF = False
        apMSuryo = 0
        apblnErrorFlg = False
        If aglngErrCnt > 99 Then
            Exit Function
        End If
    Else
        apMSuryo = CCur(apMSuryo) / 1000
        If apMFugo = "-" Then
            apMSuryo = -1 * CCur(apMSuryo)
        End If
    End If
    
    '原単価チェック
    '数値チェック
    If IsNumeric(apMGentanka) = False Then
        'エラーメッセージを配列に格納
        Call apSetErrForArray("伝票番号(" & apMDenpyoNo & "),企業CD(" & apKigyoCd & "),店舗CD(" & apTenpoCd & "),行番号(" & apMGyoNo & ")" & " 原単価 " & MFieldErr1)
        afChkMF = False
        apMGentanka = 0
        apblnErrorFlg = False
        If aglngErrCnt > 99 Then
            Exit Function
        End If
    Else
        apMGentanka = CCur(apMGentanka) / 100
    End If
    
    '原価金額符号チェック
    If Not (apMGenkaFugo = "-" Or apMGenkaFugo = " ") Then
        'エラーメッセージを配列に格納
        Call apSetErrForArray("伝票番号(" & apMDenpyoNo & "),企業CD(" & apKigyoCd & "),店舗CD(" & apTenpoCd & "),行番号(" & apMGyoNo & ")" & " 『原価金額符号』 " & MFieldErr2)
        afChkMF = False
        If aglngErrCnt > 99 Then
            Exit Function
        End If
    End If
    
    '原価金額チェック
    If IsNumeric(apMGenkaKin) = False Then
        'エラーメッセージを配列に格納
        Call apSetErrForArray("伝票番号(" & apMDenpyoNo & "),企業CD(" & apKigyoCd & "),店舗CD(" & apTenpoCd & "),行番号(" & apMGyoNo & ")" & " 『原価金額』 " & MFieldErr1)
        afChkMF = False
        apMGenkaKin = 0
        If aglngErrCnt > 99 Then
            Exit Function
        End If
    Else
        apMGenkaKin = CCur(apMGenkaKin)
        If apMGenkaFugo = "-" Then
            apMGenkaKin = -1 * apMGenkaKin
        End If
        If (apblnErrorFlg) Then
            If asKetaSyori(apMSuryo * apMGentanka, agintHasuKeta, agintHasuSyori) <> apMGenkaKin Then
                'エラーメッセージを配列に格納
                Call apSetErrForArray("伝票番号(" & apMDenpyoNo & "),企業CD(" & apKigyoCd & "),店舗CD(" & apTenpoCd & "),行番号(" & apMGyoNo & ")" & MFieldErr10)
                afChkMF = False
                If aglngErrCnt > 99 Then
                    Exit Function
                End If
            End If
            'オーバーフローチェック  店舗仕入単価はTEXTより
'            If Abs(asKetaSyori(apMSuryo * apMGentanka, agintHasuKeta, agintHasuSyori)) > 99999999 _
'                Or Abs(asKetaSyori(apMSuryo * agTTanka, agintHasuKeta, agintHasuSyori)) > 99999999 Then
            If Abs(asKetaSyori(apMSuryo * apMGentanka, agintHasuKeta, agintHasuSyori)) > 99999999 Then
                 Call apSetErrForArray("伝票番号(" & apDenpyoNo & "),企業CD(" & apKigyoCd & "),店舗CD(" & apTenpoCd & "),行番号(" & apMGyoNo & ")" & MFieldErr12)
                afChkMF = False  '戻り値ｾｯﾄ
                If aglngErrCnt > 99 Then
                    Exit Function
                End If
            End If
            'オーバーフローチェック  店舗仕入単価はTEXTより
'            If Abs(asKetaSyori(apMSuryo * apMGentanka, agintHasuKeta, agintHasuSyori) + agstrDenpyoHF(15, 0)) > 99999999 _
'                Or Abs(asKetaSyori(apMSuryo * agTTanka, agintHasuKeta, agintHasuSyori) + agstrDenpyoHF(15, 0)) > 99999999 Then
            If Abs(asKetaSyori(apMSuryo * apMGentanka, agintHasuKeta, agintHasuSyori) + agstrDenpyoHF(15, 0)) > 99999999 Then
                Call apSetErrForArray("伝票番号(" & apDenpyoNo & "),企業CD(" & apKigyoCd & "),店舗CD(" & apTenpoCd & ") " & HFieldErr14)
                afChkMF = False
                If aglngErrCnt > 99 Then
                    Exit Function
                End If
            End If
        End If
    End If

End Function

Private Function afSetDataMF() As Boolean
'********************************************************************************
'*  関数名　　: Private Function afSetDataMF()
'*  版数　　　: 001
'*  機能概要　: MFのデータ格納
'*  引数　　　:
'*  戻り値　　:
'*  備考　　　:
'*  更新履歴　: 2002/11/12 Ver 001 版数を001とする  by 不老
'********************************************************************************
Dim apIdx As Integer
Dim xTSKingaku As Currency
Dim xHSKingaku As Currency

    afSetDataMF = True
    ReDim Preserve agstrDenpyoMF(13, apMGyoNo - 1)
    
    apIdx = apMGyoNo - 1
    
    '明細情報ｾｯﾄ
    agstrDenpyoMF(0, apIdx) = apKigyoCd                                         '企業CD
    agstrDenpyoMF(1, apIdx) = apMDenpyoNo                                       '企業伝票番号
    agstrDenpyoMF(2, apIdx) = apMGyoNo                                          '行番号
    agstrDenpyoMF(3, apIdx) = apMKigyoSyohinCd                                  '企業食材CD
    agstrDenpyoMF(4, apIdx) = apMShiireSyohinCd                                 '仕入食材CD
    agstrDenpyoMF(5, apIdx) = apMLotSu                                          '発注数量
    agstrDenpyoMF(6, apIdx) = apMSuryo                                          '出荷数量
    agstrDenpyoMF(7, apIdx) = apMSuryo                                          '仕入数量
'    If agSouba = 2 Then
'        agstrDenpyoMF(8, apIdx) = apMGentanka                                   '店舗仕入単価
''        xTSKingaku = apMGenkaKin
'        agstrDenpyoMF(9, apIdx) = apMGenkaKin                                   '店舗仕入金額
'    Else
        '店舗仕入単価はTEXTより
'        agstrDenpyoMF(8, apIdx) = agTTanka                                      '店舗仕入単価
'        xTSKingaku = asKetaSyori((apMLotSu * agIriSU * agTTanka), agintHasuKeta, agintHasuSyori)
'        agstrDenpyoMF(8, apIdx) = apMGentanka                                   '店舗仕入単価
'        agstrDenpyoMF(9, apIdx) = apMGenkaKin                                   '店舗仕入金額
        agstrDenpyoMF(8, apIdx) = agTTanka                                      '店舗仕入単価
        xTSKingaku = asKetaSyori((apMSuryo * agTTanka), agintHasuKeta, agintHasuSyori)
        agstrDenpyoMF(9, apIdx) = xTSKingaku
'    End If
    agstrDenpyoMF(10, apIdx) = apMGentanka                                      '仕入単価
    agstrDenpyoMF(11, apIdx) = apMGenkaKin                                      '仕入金額
    
    agstrDenpyoMF(12, apIdx) = apMTaniSu                                         '発注単位数
    agstrDenpyoMF(13, apIdx) = apMHattyuTani                                     '発注単位
    
    'ヘッダ情報加算
    agstrDenpyoHF(15, 0) = CCur(agstrDenpyoHF(15, 0)) + xTSKingaku              '店舗伝票合計金額
'    agstrDenpyoHF(15, 0) = CCur(agstrDenpyoHF(15, 0)) + apMGenkaKin             '店舗伝票合計金額
    agstrDenpyoHF(18, 0) = CCur(agstrDenpyoHF(18, 0)) + apMGenkaKin             '伝票合計金額
    If agintZeiKbn = 0 Then
        agstrDenpyoHF(16, 0) = CCur(agstrDenpyoHF(16, 0)) + xTSKingaku          '店舗伝票外税対象金額
'        agstrDenpyoHF(16, 0) = CCur(agstrDenpyoHF(16, 0)) + apMGenkaKin         '店舗伝票外税対象金額
        agstrDenpyoHF(19, 0) = CCur(agstrDenpyoHF(19, 0)) + apMGenkaKin         '伝票外税対象金額
    End If
    
    
    
End Function

Private Function afCompMF() As Boolean
'********************************************************************************
'*  関数名　　: Private Function afCompMF() As Boolean
'*  版数　　　: 001
'*  機能概要　: 明細情報のチェック
'*  引数　　　:
'*  戻り値　　:
'*  備考　　　: データベースとの照合
'*  更新履歴　: 2002/11/12 Ver 001 版数を001とする  by 不老
'********************************************************************************
Dim xTemp As Variant

    afCompMF = True  '戻り値初期化
    
    Call cDaoGetData("M_業者企業食材", "諸口区分", "企業CD=" & apKigyoCd & " AND 業者CD=" & apSKigyoCd & " And 業者食材CD='" & Trim(agstrNyukaDenpyoMF(4, 0)) & "'", xTemp)
    If xTemp <> 1 Then
        '企業食材CD
        If Not (Trim(agstrNyukaDenpyoMF(3, 0)) = Trim(apMKigyoSyohinCd)) Then
            Call apSetErrForArray("伝票番号(" & apDenpyoNo & "),企業CD(" & apKigyoCd & "),店舗CD(" & apTenpoCd & "),行番号(" & apMGyoNo & ")" & " 『企業食材コード』 " & HFieldErr12)
            afCompMF = False  '戻り値ｾｯﾄ
            If aglngErrCnt > 99 Then
                Exit Function
            End If
        End If
        apMShiireSyohinCd = agstrNyukaDenpyoMF(4, 0)
'        '業者食材CD
'        If Not (Trim(agstrNyukaDenpyoMF(4, 0)) = Trim(apMShiireSyohinCd)) Then
'            Call apSetErrForArray("伝票番号(" & apDenpyoNo & "),企業CD(" & apKigyoCd & "),店舗CD(" & apTenpoCd & "),行番号(" & apMGyoNo & ")" & " 『業者食材コード』 " & HFieldErr12)
'            afCompMF = False  '戻り値ｾｯﾄ
'            If aglngErrCnt > 99 Then
'                Exit Function
'            End If
'        End If
    Else
        apMKigyoSyohinCd = agstrNyukaDenpyoMF(3, 0)
        apMShiireSyohinCd = agstrNyukaDenpyoMF(4, 0)
    End If
    
    '数量
    If IsNumeric(apMSuryo) = False Then
    Else
        '仕入単価
        If IsNumeric(apMGentanka) = False Then
        Else
            'オーバーフローチェック
            If Abs(apMGentanka * apMSuryo) > 99999999 Or Abs(agTTanka * apMSuryo) > 99999999 Then
                 Call apSetErrForArray("伝票番号(" & apDenpyoNo & "),企業CD(" & apKigyoCd & "),店舗CD(" & apTenpoCd & "),行番号(" & apMGyoNo & ")" & MFieldErr12)
                afCompMF = False  '戻り値ｾｯﾄ
                If aglngErrCnt > 99 Then
                    Exit Function
                End If
            End If
            'オーバーフローチェック
            If Abs(agstrDenpyoHF(15, 0) + (agTTanka * apMSuryo)) > 99999999 Or Abs(agstrDenpyoHF(18, 0) + (apMGentanka * apMSuryo)) > 99999999 Then
                Call apSetErrForArray("伝票番号(" & apDenpyoNo & "),企業CD(" & apKigyoCd & "),店舗CD(" & apTenpoCd & ") " & HFieldErr14)
                afCompMF = False
                If aglngErrCnt > 99 Then
                    Exit Function
                End If
           End If

        End If
    End If

End Function

Private Function afUpdData() As Boolean
'********************************************************************************
'*  関数名　　: Function afUpdData() As Boolean
'*  版数　　　: 001
'*  機能概要　: データ更新/追加
'*  引数　　　:
'*  戻り値　　:
'*  備考　　　:
'*  更新履歴　: 2002/11/12 Ver 001 版数を001とする  by 不老
'*  更新履歴  : 2023/05/08 Ver 004 V2A9-488トーホー様買掛システム（1次フェーズ）  by 徳永
'********************************************************************************
Dim apintIdx As Integer
Dim xCnt As Long
Dim xTblTmp() As String
Dim xRet As Integer

    afUpdData = False
    
On Error GoTo Err_Handler

    'トランザクション開始
    adoConn.BeginTrans
    
    
    '--------------------------------------------------------------
    ' 仕入伝票登録
    '--------------------------------------------------------------
    'S_仕入伝票 既存判定
    Call cDaoGetData("S_仕入伝票HF", "企業CD", " 企業CD = " & agstrDenpyoHF(0, 0) & " AND 企業伝票番号 = " & agstrDenpyoHF(1, 0), xCnt)
    If xCnt = 0 Then
        
        'S_仕入伝票HF追加処理
        dbSQL = ""
        dbSQL = dbSQL & " INSERT INTO [S_仕入伝票HF] ( "
        dbSQL = dbSQL & "     [企業CD] "
        dbSQL = dbSQL & "   , [企業伝票番号] "
        dbSQL = dbSQL & "   , [元企業伝票番号] "
        dbSQL = dbSQL & "   , [仕入先伝票番号] "
        dbSQL = dbSQL & "   , [店舗CD] "
        dbSQL = dbSQL & "   , [部門CD] "
        dbSQL = dbSQL & "   , [仕入先CD] "
        dbSQL = dbSQL & "   , [仕入先営業所CD] "
        dbSQL = dbSQL & "   , [科目CD] "
        dbSQL = dbSQL & "   , [発注日] "
        dbSQL = dbSQL & "   , [仕入日] "
        dbSQL = dbSQL & "   , [精算仕入日] "
        dbSQL = dbSQL & "   , [検品区分] "
        dbSQL = dbSQL & "   , [伝票区分] "
        dbSQL = dbSQL & "   , [支払区分] "
        dbSQL = dbSQL & "   , [店舗伝票合計金額] "
        dbSQL = dbSQL & "   , [店舗伝票外税対象金額] "
        dbSQL = dbSQL & "   , [店舗伝票外税消費税金額] "
        dbSQL = dbSQL & "   , [伝票合計金額] "
        dbSQL = dbSQL & "   , [伝票外税対象金額] "
        dbSQL = dbSQL & "   , [伝票外税消費税金額] "
        dbSQL = dbSQL & "   , [検品日時] "
        dbSQL = dbSQL & "   , [更新ﾌﾗｸﾞ] "
        dbSQL = dbSQL & "   , [伝票発行区分] "
        dbSQL = dbSQL & "   , [ﾕｰｻﾞID] "
        dbSQL = dbSQL & "   , [更新日付] "
        dbSQL = dbSQL & "   , [返品元年月] "
        dbSQL = dbSQL & "   , [旧税率ﾌﾗｸﾞ] "
        dbSQL = dbSQL & "   , [店舗伝票外税対象金額_標準税率対象] "
        dbSQL = dbSQL & "   , [店舗伝票外税対象金額_軽減税率対象] "
        dbSQL = dbSQL & "   , [店舗伝票外税消費税金額_標準税率対象] "
        dbSQL = dbSQL & "   , [店舗伝票外税消費税金額_軽減税率対象] "
        dbSQL = dbSQL & "   , [伝票外税対象金額_標準税率対象] "
        dbSQL = dbSQL & "   , [伝票外税対象金額_軽減税率対象] "
        dbSQL = dbSQL & "   , [伝票外税消費税金額_標準税率対象] "
        dbSQL = dbSQL & "   , [伝票外税消費税金額_軽減税率対象] "
        dbSQL = dbSQL & " ) "
        dbSQL = dbSQL & " SELECT "
        dbSQL = dbSQL & "     " & agstrDenpyoHF(0, 0) & "    AS [企業CD] "
        dbSQL = dbSQL & "   , " & agstrDenpyoHF(1, 0) & "    AS [企業伝票番号] "
        dbSQL = dbSQL & "   , " & agstrDenpyoHF(2, 0) & "    AS [元企業伝票番号] "
        dbSQL = dbSQL & "   , " & agstrDenpyoHF(3, 0) & "    AS [仕入先伝票番号] "
        dbSQL = dbSQL & "   , " & agstrDenpyoHF(4, 0) & "    AS [店舗CD] "
        dbSQL = dbSQL & "   , " & agstrDenpyoHF(5, 0) & "    AS [部門CD] "
        dbSQL = dbSQL & "   , " & agstrDenpyoHF(6, 0) & "    AS [仕入先CD] "
        dbSQL = dbSQL & "   , " & agstrDenpyoHF(7, 0) & "    AS [仕入先営業所CD] "
        dbSQL = dbSQL & "   , " & agstrDenpyoHF(8, 0) & "    AS [科目CD] "
        dbSQL = dbSQL & "   ,'" & agstrDenpyoHF(9, 0) & "'  AS [発注日] "
        dbSQL = dbSQL & "   ,'" & agstrDenpyoHF(10, 0) & "' AS [仕入日] "
        dbSQL = dbSQL & "   ,'" & agstrDenpyoHF(11, 0) & "' AS [精算仕入日] "
        dbSQL = dbSQL & "   , " & agstrDenpyoHF(12, 0) & "   AS [検品区分] "
        dbSQL = dbSQL & "   , " & agstrDenpyoHF(13, 0) & "   AS [伝票区分] "
        dbSQL = dbSQL & "   , " & agstrDenpyoHF(14, 0) & "   AS [支払区分] "
        dbSQL = dbSQL & "   , [W_消費税計算_伝票単位HF].[OUT_店舗伝票合計金額]        AS [店舗伝票合計金額] "
        dbSQL = dbSQL & "   , [W_消費税計算_伝票単位HF].[OUT_店舗伝票外税対象金額]    AS [店舗伝票外税対象金額] "
        dbSQL = dbSQL & "   , [W_消費税計算_伝票単位HF].[OUT_店舗伝票外税消費税金額]  AS [店舗伝票外税消費税金額] "
        dbSQL = dbSQL & "   , [W_消費税計算_伝票単位HF].[OUT_伝票合計金額]            AS [伝票合計金額] "
        dbSQL = dbSQL & "   , [W_消費税計算_伝票単位HF].[OUT_伝票外税対象金額]        AS [伝票外税対象金額] "
        dbSQL = dbSQL & "   , [W_消費税計算_伝票単位HF].[OUT_伝票外税消費税金額]      AS [伝票外税消費税金額] "
        dbSQL = dbSQL & "   ,'" & Format(Now, "yyyy/mm/dd hh:nn:ss") & "'             AS [検品日時] "
        dbSQL = dbSQL & "   ,9                                                        AS [更新ﾌﾗｸﾞ] "
        dbSQL = dbSQL & "   ,1                                                        AS [伝票発行区分] "
        dbSQL = dbSQL & "   ,'GNP040'                                                 AS [ﾕｰｻﾞID] "
        dbSQL = dbSQL & "   ,'" & Format(Now, "yyyy/mm/dd hh:nn:ss") & "'             AS [更新日付] "
        dbSQL = dbSQL & "   , [W_消費税計算_伝票単位HF].[IN_返品元年月]                           AS [返品元年月] "
        dbSQL = dbSQL & "   , [W_消費税計算_伝票単位HF].[OUT_旧税率フラグ]                        AS [旧税率ﾌﾗｸﾞ] "
        dbSQL = dbSQL & "   , [W_消費税計算_伝票単位HF].[OUT_店舗伝票外税対象金額_標準税率対象]   AS [店舗伝票外税対象金額_標準税率対象] "
        dbSQL = dbSQL & "   , [W_消費税計算_伝票単位HF].[OUT_店舗伝票外税対象金額_軽減税率対象]   AS [店舗伝票外税対象金額_軽減税率対象] "
        dbSQL = dbSQL & "   , [W_消費税計算_伝票単位HF].[OUT_店舗伝票外税消費税金額_標準税率対象] AS [店舗伝票外税消費税金額_標準税率対象] "
        dbSQL = dbSQL & "   , [W_消費税計算_伝票単位HF].[OUT_店舗伝票外税消費税金額_軽減税率対象] AS [店舗伝票外税消費税金額_軽減税率対象] "
        dbSQL = dbSQL & "   , [W_消費税計算_伝票単位HF].[OUT_伝票外税対象金額_標準税率対象]       AS [伝票外税対象金額_標準税率対象] "
        dbSQL = dbSQL & "   , [W_消費税計算_伝票単位HF].[OUT_伝票外税対象金額_軽減税率対象]       AS [伝票外税対象金額_軽減税率対象] "
        dbSQL = dbSQL & "   , [W_消費税計算_伝票単位HF].[OUT_伝票外税消費税金額_標準税率対象]     AS [伝票外税消費税金額_標準税率対象] "
        dbSQL = dbSQL & "   , [W_消費税計算_伝票単位HF].[OUT_伝票外税消費税金額_軽減税率対象]     AS [伝票外税消費税金額_軽減税率対象] "
        dbSQL = dbSQL & "  FROM [W_消費税計算_伝票単位HF] WITH(NOLOCK) "
        dbSQL = dbSQL & " WHERE [W_消費税計算_伝票単位HF].[作成日時]   = '" & agstrCreateDate & "'"
        dbSQL = dbSQL & "   AND [W_消費税計算_伝票単位HF].[AspitID] = '" & agstrAspitId & "'"
        dbSQL = dbSQL & "   AND [W_消費税計算_伝票単位HF].[IN_伝票種類区分] = 3"
        dbSQL = dbSQL & "   AND [W_消費税計算_伝票単位HF].[IN_企業CD] = " & agstrDenpyoHF(0, 0)
        dbSQL = dbSQL & "   AND [W_消費税計算_伝票単位HF].[IN_企業伝票番号] = " & agstrDenpyoHF(1, 0)
        adoConn.Execute dbSQL
       
            
        'S_仕入伝票MF追加処理
        apintIdx = 0
        Do Until apintIdx > UBound(agstrDenpyoMF, 2)
        
            If agblnInsFlg <> CON_KOUSIN Then
            '業者食材CDはマスタより取得
'            Call cDaoGetData("VM_企業店舗食材", "業者食材CD", "企業CD=" & agstrDenpyoHF(0, 0) & " AND 店舗CD=" & agstrDenpyoHF(4, 0) & " And 企業食材CD='" & agstrDenpyoMF(3, apintIdx) & "'", agstrDenpyoMF(4, apintIdx))
                dbSQL = "SELECT  仕入先CD, 新仕入先CD, 業者食材CD, 新業者食材CD "
                dbSQL = dbSQL & "FROM VM_企業店舗食材 "
                dbSQL = dbSQL & "WHERE 企業CD = " & agstrDenpyoHF(0, 0) & " AND 店舗CD = " & agstrDenpyoHF(4, 0) & " AND 企業食材CD = '" & agstrDenpyoMF(3, apintIdx) & "' "
                xRet = cDaoSel2Mem(dbSQL, xTblTmp())
                Select Case xRet
                    Case SQL_DATA_NONE
                        agstrDenpyoMF(4, apintIdx) = ""
                    Case SQL_SUCCESS
                        Select Case agstrDenpyoHF(6, 0)
                            Case xTblTmp(0, 0)
                                agstrDenpyoMF(4, apintIdx) = xTblTmp(2, 0)
                            Case xTblTmp(1, 0)
                                agstrDenpyoMF(4, apintIdx) = xTblTmp(3, 0)
                            Case Else
                                agstrDenpyoMF(4, apintIdx) = ""
                        End Select
                    Case SQL_NG
                        GoTo Err_Handler
                End Select
            End If
            
            'S_仕入伝票MF追加処理
            dbSQL = ""
            dbSQL = dbSQL & " INSERT INTO [S_仕入伝票MF] ( "
            dbSQL = dbSQL & "     [企業CD] "
            dbSQL = dbSQL & "   , [企業伝票番号] "
            dbSQL = dbSQL & "   , [行番号] "
            dbSQL = dbSQL & "   , [企業食材CD] "
            dbSQL = dbSQL & "   , [業者食材CD] "
            dbSQL = dbSQL & "   , [発注数量] "
            dbSQL = dbSQL & "   , [出荷数量] "
            dbSQL = dbSQL & "   , [仕入数量] "
            dbSQL = dbSQL & "   , [店舗仕入単価] "
            dbSQL = dbSQL & "   , [店舗仕入金額] "
            dbSQL = dbSQL & "   , [仕入単価] "
            dbSQL = dbSQL & "   , [仕入金額] "
            dbSQL = dbSQL & "   , [ﾕｰｻﾞID] "
            dbSQL = dbSQL & "   , [更新日付] "
            dbSQL = dbSQL & "   , [消費税区分] "
            dbSQL = dbSQL & "   , [消費税率区分] "
            dbSQL = dbSQL & "   , [税抜単価] "
            dbSQL = dbSQL & "   , [店舗税抜単価] "
            dbSQL = dbSQL & "   , [単価消費税] "
            dbSQL = dbSQL & "   , [店舗単価消費税] "
            dbSQL = dbSQL & " ) "
            dbSQL = dbSQL & " SELECT "
            dbSQL = dbSQL & "     " & agstrDenpyoMF(0, apintIdx) & "    AS [企業CD] "
            dbSQL = dbSQL & "   , " & agstrDenpyoMF(1, apintIdx) & "    AS [企業伝票番号] "
            dbSQL = dbSQL & "   , " & agstrDenpyoMF(2, apintIdx) & "    AS [行番号] "
            dbSQL = dbSQL & "   ,'" & agstrDenpyoMF(3, apintIdx) & "'   AS [企業食材CD] "
            dbSQL = dbSQL & "   ,'" & agstrDenpyoMF(4, apintIdx) & "'   AS [業者食材CD] "
            dbSQL = dbSQL & "   , " & agstrDenpyoMF(5, apintIdx) & "    AS [発注数量] "
            dbSQL = dbSQL & "   , " & agstrDenpyoMF(6, apintIdx) & "    AS [出荷数量] "
            dbSQL = dbSQL & "   , " & agstrDenpyoMF(7, apintIdx) & "    AS [仕入数量] "
            dbSQL = dbSQL & "   , [W_消費税計算_伝票単位MF].[IN_店舗単価]           AS [店舗仕入単価] "
            dbSQL = dbSQL & "   , [W_消費税計算_伝票単位MF].[OUT_店舗仕入金額]      AS [店舗仕入金額] "
            dbSQL = dbSQL & "   , [W_消費税計算_伝票単位MF].[IN_単価]               AS [仕入単価] "
            dbSQL = dbSQL & "   , [W_消費税計算_伝票単位MF].[OUT_仕入金額]          AS [仕入金額] "
            dbSQL = dbSQL & "   ,'GNP040'                                           AS [ﾕｰｻﾞID] "
            dbSQL = dbSQL & "   ,'" & Format(Now, "yyyy/mm/dd hh:nn:ss") & "'       AS [更新日付] "
            dbSQL = dbSQL & "   , [W_消費税計算_伝票単位MF].[IN_消費税区分]         AS [消費税区分] "
            dbSQL = dbSQL & "   , [W_消費税計算_伝票単位MF].[IN_消費税率区分]       AS [消費税率区分] "
            dbSQL = dbSQL & "   , [W_消費税計算_伝票単位MF].[OUT_税抜単価]          AS [税抜単価] "
            dbSQL = dbSQL & "   , [W_消費税計算_伝票単位MF].[OUT_店舗税抜単価]      AS [店舗税抜単価] "
            dbSQL = dbSQL & "   , [W_消費税計算_伝票単位MF].[OUT_単価消費税]        AS [単価消費税] "
            dbSQL = dbSQL & "   , [W_消費税計算_伝票単位MF].[OUT_店舗単価消費税]    AS [店舗単価消費税] "
            dbSQL = dbSQL & "  FROM [W_消費税計算_伝票単位MF] WITH(NOLOCK) "
            dbSQL = dbSQL & " WHERE [W_消費税計算_伝票単位MF].[作成日時] = '" & agstrCreateDate & "'"
            dbSQL = dbSQL & "   AND [W_消費税計算_伝票単位MF].[AspitID] = '" & agstrAspitId & "'"
            dbSQL = dbSQL & "   AND [W_消費税計算_伝票単位MF].[IN_伝票種類区分] = 3"
            dbSQL = dbSQL & "   AND [W_消費税計算_伝票単位MF].[IN_企業CD] = " & agstrDenpyoMF(0, apintIdx)
            dbSQL = dbSQL & "   AND [W_消費税計算_伝票単位MF].[IN_企業伝票番号] = " & agstrDenpyoMF(1, apintIdx)
            dbSQL = dbSQL & "   AND [W_消費税計算_伝票単位MF].[IN_行番号] = " & agstrDenpyoMF(2, apintIdx)
            
            adoConn.Execute dbSQL
            apintIdx = apintIdx + 1
        Loop
    Else
        'S_仕入伝票HF更新処理
        dbSQL = ""
        dbSQL = dbSQL & " UPDATE [S_仕入伝票HF]  "
        dbSQL = dbSQL & "   SET "
        dbSQL = dbSQL & "     [S_仕入伝票HF].[科目CD] = " & agstrDenpyoHF(8, 0)
        dbSQL = dbSQL & "   , [S_仕入伝票HF].[精算仕入日] = '" & agstrDenpyoHF(11, 0) & "'"
        dbSQL = dbSQL & "   , [S_仕入伝票HF].[店舗伝票合計金額] = [W_消費税計算_伝票単位HF].[OUT_店舗伝票合計金額]"
        dbSQL = dbSQL & "   , [S_仕入伝票HF].[店舗伝票外税対象金額] = [W_消費税計算_伝票単位HF].[OUT_店舗伝票外税対象金額]"
        dbSQL = dbSQL & "   , [S_仕入伝票HF].[店舗伝票外税消費税金額] = [W_消費税計算_伝票単位HF].[OUT_店舗伝票外税消費税金額]"
        dbSQL = dbSQL & "   , [S_仕入伝票HF].[伝票合計金額] = [W_消費税計算_伝票単位HF].[OUT_伝票合計金額]"
        dbSQL = dbSQL & "   , [S_仕入伝票HF].[伝票外税対象金額] = [W_消費税計算_伝票単位HF].[OUT_伝票外税対象金額]"
        dbSQL = dbSQL & "   , [S_仕入伝票HF].[伝票外税消費税金額] = [W_消費税計算_伝票単位HF].[OUT_伝票外税消費税金額]"
        dbSQL = dbSQL & "   , [S_仕入伝票HF].[検品日時] = '" & Format(Now, "yyyy/mm/dd hh:nn:ss") & "'"
        dbSQL = dbSQL & "   , [S_仕入伝票HF].[更新ﾌﾗｸﾞ] = 2"
        dbSQL = dbSQL & "   , [S_仕入伝票HF].[伝票発行区分] = 1"
        dbSQL = dbSQL & "   , [S_仕入伝票HF].[ﾕｰｻﾞID] ='GNP040'"
        dbSQL = dbSQL & "   , [S_仕入伝票HF].[更新日付] = '" & Format(Now, "yyyy/mm/dd hh:nn:ss") & "'"
        dbSQL = dbSQL & "   , [S_仕入伝票HF].[返品元年月] = [W_消費税計算_伝票単位HF].[IN_返品元年月]"
        dbSQL = dbSQL & "   , [S_仕入伝票HF].[旧税率ﾌﾗｸﾞ] = [W_消費税計算_伝票単位HF].[OUT_旧税率フラグ]"
        dbSQL = dbSQL & "   , [S_仕入伝票HF].[店舗伝票外税対象金額_標準税率対象] = [W_消費税計算_伝票単位HF].[OUT_店舗伝票外税対象金額_標準税率対象]"
        dbSQL = dbSQL & "   , [S_仕入伝票HF].[店舗伝票外税対象金額_軽減税率対象] = [W_消費税計算_伝票単位HF].[OUT_店舗伝票外税対象金額_軽減税率対象]"
        dbSQL = dbSQL & "   , [S_仕入伝票HF].[店舗伝票外税消費税金額_標準税率対象] = [W_消費税計算_伝票単位HF].[OUT_店舗伝票外税消費税金額_標準税率対象]"
        dbSQL = dbSQL & "   , [S_仕入伝票HF].[店舗伝票外税消費税金額_軽減税率対象] = [W_消費税計算_伝票単位HF].[OUT_店舗伝票外税消費税金額_軽減税率対象]"
        dbSQL = dbSQL & "   , [S_仕入伝票HF].[伝票外税対象金額_標準税率対象] = [W_消費税計算_伝票単位HF].[OUT_伝票外税対象金額_標準税率対象]"
        dbSQL = dbSQL & "   , [S_仕入伝票HF].[伝票外税対象金額_軽減税率対象] = [W_消費税計算_伝票単位HF].[OUT_伝票外税対象金額_軽減税率対象]"
        dbSQL = dbSQL & "   , [S_仕入伝票HF].[伝票外税消費税金額_標準税率対象] = [W_消費税計算_伝票単位HF].[OUT_伝票外税消費税金額_標準税率対象]"
        dbSQL = dbSQL & "   , [S_仕入伝票HF].[伝票外税消費税金額_軽減税率対象] = [W_消費税計算_伝票単位HF].[OUT_伝票外税消費税金額_軽減税率対象]"
        dbSQL = dbSQL & "  FROM [S_仕入伝票HF] WITH(NOLOCK) "
        dbSQL = dbSQL & " INNER JOIN [W_消費税計算_伝票単位HF] WITH(NOLOCK) "
        dbSQL = dbSQL & "    ON [S_仕入伝票HF].[企業CD] = [W_消費税計算_伝票単位HF].[IN_企業CD]"
        dbSQL = dbSQL & "   AND [S_仕入伝票HF].[企業伝票番号] = [W_消費税計算_伝票単位HF].[IN_企業伝票番号]"
        dbSQL = dbSQL & " WHERE [W_消費税計算_伝票単位HF].[作成日時]   = '" & agstrCreateDate & "'"
        dbSQL = dbSQL & "   AND [W_消費税計算_伝票単位HF].[AspitID] = '" & agstrAspitId & "'"
        dbSQL = dbSQL & "   AND [W_消費税計算_伝票単位HF].[IN_伝票種類区分] = 3"
        dbSQL = dbSQL & "   AND [W_消費税計算_伝票単位HF].[IN_企業CD] = " & agstrDenpyoHF(0, 0)
        dbSQL = dbSQL & "   AND [W_消費税計算_伝票単位HF].[IN_企業伝票番号] = " & agstrDenpyoHF(1, 0)
        adoConn.Execute dbSQL
        
        'S_仕入伝票MF更新処理
        apintIdx = 0
        Do Until apintIdx > UBound(agstrDenpyoMF, 2)
            dbSQL = ""
            dbSQL = dbSQL & " UPDATE [S_仕入伝票MF]  "
            dbSQL = dbSQL & "   SET "
            dbSQL = dbSQL & "     [S_仕入伝票MF].[発注数量] = " & agstrDenpyoMF(5, apintIdx)
            dbSQL = dbSQL & "   , [S_仕入伝票MF].[出荷数量] = " & agstrDenpyoMF(6, apintIdx)
            dbSQL = dbSQL & "   , [S_仕入伝票MF].[仕入数量] = " & agstrDenpyoMF(7, apintIdx)
            dbSQL = dbSQL & "   , [S_仕入伝票MF].[店舗仕入単価] = [W_消費税計算_伝票単位MF].[IN_店舗単価]"
            dbSQL = dbSQL & "   , [S_仕入伝票MF].[店舗仕入金額] = [W_消費税計算_伝票単位MF].[OUT_店舗仕入金額]"
            dbSQL = dbSQL & "   , [S_仕入伝票MF].[仕入単価] = [W_消費税計算_伝票単位MF].[IN_単価]"
            dbSQL = dbSQL & "   , [S_仕入伝票MF].[仕入金額] = [W_消費税計算_伝票単位MF].[OUT_仕入金額]"
            dbSQL = dbSQL & "   , [S_仕入伝票MF].[ﾕｰｻﾞID] = 'GNP040'"
            dbSQL = dbSQL & "   , [S_仕入伝票MF].[更新日付] = '" & Format(Now, "yyyy/mm/dd hh:nn:ss") & "'"
            dbSQL = dbSQL & "   , [S_仕入伝票MF].[消費税区分] = [W_消費税計算_伝票単位MF].[IN_消費税区分]"
            dbSQL = dbSQL & "   , [S_仕入伝票MF].[消費税率区分] = [W_消費税計算_伝票単位MF].[IN_消費税率区分]"
            dbSQL = dbSQL & "   , [S_仕入伝票MF].[税抜単価] = [W_消費税計算_伝票単位MF].[OUT_税抜単価]"
            dbSQL = dbSQL & "   , [S_仕入伝票MF].[店舗税抜単価] = [W_消費税計算_伝票単位MF].[OUT_店舗税抜単価]"
            dbSQL = dbSQL & "   , [S_仕入伝票MF].[単価消費税] = [W_消費税計算_伝票単位MF].[OUT_単価消費税]"
            dbSQL = dbSQL & "   , [S_仕入伝票MF].[店舗単価消費税] = [W_消費税計算_伝票単位MF].[OUT_店舗単価消費税]"
            dbSQL = dbSQL & "  FROM [S_仕入伝票MF] WITH(NOLOCK) "
            dbSQL = dbSQL & " INNER JOIN [W_消費税計算_伝票単位MF] WITH(NOLOCK) "
            dbSQL = dbSQL & "    ON [S_仕入伝票MF].[企業CD] = [W_消費税計算_伝票単位MF].[IN_企業CD]"
            dbSQL = dbSQL & "   AND [S_仕入伝票MF].[企業伝票番号] = [W_消費税計算_伝票単位MF].[IN_企業伝票番号]"
            dbSQL = dbSQL & "   AND [S_仕入伝票MF].[行番号] = [W_消費税計算_伝票単位MF].[IN_行番号]"
            dbSQL = dbSQL & " WHERE [W_消費税計算_伝票単位MF].[作成日時]   = '" & agstrCreateDate & "'"
            dbSQL = dbSQL & "   AND [W_消費税計算_伝票単位MF].[AspitID] = '" & agstrAspitId & "'"
            dbSQL = dbSQL & "   AND [W_消費税計算_伝票単位MF].[IN_伝票種類区分] = 3"
            dbSQL = dbSQL & "   AND [W_消費税計算_伝票単位MF].[IN_企業CD] = " & agstrDenpyoMF(0, apintIdx)
            dbSQL = dbSQL & "   AND [W_消費税計算_伝票単位MF].[IN_企業伝票番号] = " & agstrDenpyoMF(1, apintIdx)
            dbSQL = dbSQL & "   AND [W_消費税計算_伝票単位MF].[IN_行番号] = " & agstrDenpyoMF(2, apintIdx)
            'SQL実行
            adoConn.Execute dbSQL
            apintIdx = apintIdx + 1
        Loop
    End If
    
    'S_仕入伝票ｻﾌﾞHF追加処理
    dbSQL = ""
    dbSQL = dbSQL & " MERGE [S_仕入伝票ｻﾌﾞHF] USING"
    dbSQL = dbSQL & " ("
    dbSQL = dbSQL & "   SELECT"
    dbSQL = dbSQL & "   " & agstrDenpyoHF(0, 0) & "                                             AS [企業CD]"
    dbSQL = dbSQL & "   ," & agstrDenpyoHF(1, 0) & "                                            AS [企業伝票番号]"
    dbSQL = dbSQL & "   ,[W_消費税計算_伝票単位HF].[OUT_消費税率]                               AS [消費税率]"
    dbSQL = dbSQL & "   ,[W_消費税計算_伝票単位HF].[OUT_伝票内税消費税金額]                     AS [伝票内税消費税金額]"
    dbSQL = dbSQL & "   ,[W_消費税計算_伝票単位HF].[OUT_店舗伝票内税消費税金額]                 AS [店舗伝票内税消費税金額]"
    dbSQL = dbSQL & "   ,'GNP040'                                                               AS [ﾕｰｻﾞID]"
    dbSQL = dbSQL & "   ,'" & Format(Now, "yyyy/mm/dd hh:nn:ss") & "'                           AS [更新日付]"
    dbSQL = dbSQL & "   ,[W_消費税計算_伝票単位HF].[OUT_消費税率_軽減]                          AS [消費税率_軽減]"
    dbSQL = dbSQL & "   ,[W_消費税計算_伝票単位HF].[OUT_店舗伝票内税対象金額]                   AS [店舗伝票内税対象金額]"
    dbSQL = dbSQL & "   ,[W_消費税計算_伝票単位HF].[OUT_店舗伝票内税対象金額_標準税率対象]      AS [店舗伝票内税対象金額_標準税率対象]"
    dbSQL = dbSQL & "   ,[W_消費税計算_伝票単位HF].[OUT_店舗伝票内税対象金額_軽減税率対象]      AS [店舗伝票内税対象金額_軽減税率対象]"
    dbSQL = dbSQL & "   ,[W_消費税計算_伝票単位HF].[OUT_店舗伝票内税消費税金額_標準税率対象]    AS [店舗伝票内税消費税金額_標準税率対象]"
    dbSQL = dbSQL & "   ,[W_消費税計算_伝票単位HF].[OUT_店舗伝票内税消費税金額_軽減税率対象]    AS [店舗伝票内税消費税金額_軽減税率対象]"
    dbSQL = dbSQL & "   ,[W_消費税計算_伝票単位HF].[OUT_伝票内税対象金額]                       AS [伝票内税対象金額]"
    dbSQL = dbSQL & "   ,[W_消費税計算_伝票単位HF].[OUT_伝票内税対象金額_標準税率対象]          AS [伝票内税対象金額_標準税率対象]"
    dbSQL = dbSQL & "   ,[W_消費税計算_伝票単位HF].[OUT_伝票内税対象金額_軽減税率対象]          AS [伝票内税対象金額_軽減税率対象]"
    dbSQL = dbSQL & "   ,[W_消費税計算_伝票単位HF].[OUT_伝票内税消費税金額_標準税率対象]    AS [伝票内税消費税金額_標準税率対象]"
    dbSQL = dbSQL & "   ,[W_消費税計算_伝票単位HF].[OUT_伝票内税消費税金額_軽減税率対象]    AS [伝票内税消費税金額_軽減税率対象]"
    dbSQL = dbSQL & "   ,[W_消費税計算_伝票単位HF].[OUT_伝票非課税対象金額]                     AS [伝票非課税対象金額]"
    dbSQL = dbSQL & "   ,[W_消費税計算_伝票単位HF].[OUT_店舗伝票非課税対象金額]                 AS [店舗伝票非課税対象金額]"
    dbSQL = dbSQL & "   FROM [W_消費税計算_伝票単位HF] WITH(NOLOCK)"
    dbSQL = dbSQL & "   WHERE [W_消費税計算_伝票単位HF].[作成日時] = '" & agstrCreateDate & "'"
    dbSQL = dbSQL & "     AND [W_消費税計算_伝票単位HF].[AspitID] = '" & agstrAspitId & "'"
    dbSQL = dbSQL & "     AND [W_消費税計算_伝票単位HF].[IN_伝票種類区分] = 3"
    dbSQL = dbSQL & "     AND [W_消費税計算_伝票単位HF].[IN_企業CD] = " & agstrDenpyoHF(0, 0)
    dbSQL = dbSQL & "     AND [W_消費税計算_伝票単位HF].[IN_企業伝票番号] = " & agstrDenpyoHF(1, 0)
    dbSQL = dbSQL & " ) AS WORK"
    dbSQL = dbSQL & "   ON WORK.[企業CD] = [S_仕入伝票ｻﾌﾞHF].[企業CD]"
    dbSQL = dbSQL & "  AND WORK.[企業伝票番号] = [S_仕入伝票ｻﾌﾞHF].[企業伝票番号]"
    dbSQL = dbSQL & " WHEN MATCHED THEN"
    dbSQL = dbSQL & "       UPDATE SET"
    dbSQL = dbSQL & "       [消費税率] = WORK.[消費税率]"
    dbSQL = dbSQL & "       ,[伝票内税消費税金額] = WORK.[伝票内税消費税金額]"
    dbSQL = dbSQL & "       ,[店舗伝票内税消費税金額] = WORK.[店舗伝票内税消費税金額]"
    dbSQL = dbSQL & "       ,[ﾕｰｻﾞID] = WORK.[ﾕｰｻﾞID]"
    dbSQL = dbSQL & "       ,[更新日付] = WORK.[更新日付]"
    dbSQL = dbSQL & "       ,[消費税率_軽減] = WORK.[消費税率_軽減]"
    dbSQL = dbSQL & "       ,[店舗伝票内税対象金額] = WORK.[店舗伝票内税対象金額]"
    dbSQL = dbSQL & "       ,[店舗伝票内税対象金額_標準税率対象] = WORK.[店舗伝票内税対象金額_標準税率対象]"
    dbSQL = dbSQL & "       ,[店舗伝票内税対象金額_軽減税率対象] = WORK.[店舗伝票内税対象金額_軽減税率対象]"
    dbSQL = dbSQL & "       ,[店舗伝票内税消費税金額_標準税率対象] = WORK.[店舗伝票内税消費税金額_標準税率対象]"
    dbSQL = dbSQL & "       ,[店舗伝票内税消費税金額_軽減税率対象] = WORK.[店舗伝票内税消費税金額_軽減税率対象]"
    dbSQL = dbSQL & "       ,[伝票内税対象金額] = WORK.[伝票内税対象金額]"
    dbSQL = dbSQL & "       ,[伝票内税対象金額_標準税率対象] = WORK.[伝票内税対象金額_標準税率対象]"
    dbSQL = dbSQL & "       ,[伝票内税対象金額_軽減税率対象] = WORK.[伝票内税対象金額_軽減税率対象]"
    dbSQL = dbSQL & "       ,[伝票内税消費税金額_標準税率対象] = WORK.[伝票内税消費税金額_標準税率対象]"
    dbSQL = dbSQL & "       ,[伝票内税消費税金額_軽減税率対象] = WORK.[伝票内税消費税金額_軽減税率対象]"
    dbSQL = dbSQL & "       ,[伝票非課税対象金額] = WORK.[伝票非課税対象金額]"
    dbSQL = dbSQL & "       ,[店舗伝票非課税対象金額] = WORK.[店舗伝票非課税対象金額]"
    dbSQL = dbSQL & " WHEN NOT MATCHED THEN"
    dbSQL = dbSQL & "       INSERT"
    dbSQL = dbSQL & "       ("
    dbSQL = dbSQL & "       [企業CD]"
    dbSQL = dbSQL & "       ,[企業伝票番号]"
    dbSQL = dbSQL & "       ,[消費税率]"
    dbSQL = dbSQL & "       ,[伝票内税消費税金額]"
    dbSQL = dbSQL & "       ,[店舗伝票内税消費税金額]"
    dbSQL = dbSQL & "       ,[ﾕｰｻﾞID]"
    dbSQL = dbSQL & "       ,[更新日付]"
    dbSQL = dbSQL & "       ,[消費税率_軽減]"
    dbSQL = dbSQL & "       ,[店舗伝票内税対象金額]"
    dbSQL = dbSQL & "       ,[店舗伝票内税対象金額_標準税率対象]"
    dbSQL = dbSQL & "       ,[店舗伝票内税対象金額_軽減税率対象]"
    dbSQL = dbSQL & "       ,[店舗伝票内税消費税金額_標準税率対象]"
    dbSQL = dbSQL & "       ,[店舗伝票内税消費税金額_軽減税率対象]"
    dbSQL = dbSQL & "       ,[伝票内税対象金額]"
    dbSQL = dbSQL & "       ,[伝票内税対象金額_標準税率対象]"
    dbSQL = dbSQL & "       ,[伝票内税対象金額_軽減税率対象]"
    dbSQL = dbSQL & "       ,[伝票内税消費税金額_標準税率対象]"
    dbSQL = dbSQL & "       ,[伝票内税消費税金額_軽減税率対象]"
    dbSQL = dbSQL & "       ,[伝票非課税対象金額]"
    dbSQL = dbSQL & "       ,[店舗伝票非課税対象金額]"
    dbSQL = dbSQL & "       )"
    dbSQL = dbSQL & "       VALUES"
    dbSQL = dbSQL & "       ("
    dbSQL = dbSQL & "       WORK.[企業CD]"
    dbSQL = dbSQL & "       ,WORK.[企業伝票番号]"
    dbSQL = dbSQL & "       ,WORK.[消費税率]"
    dbSQL = dbSQL & "       ,WORK.[伝票内税消費税金額]"
    dbSQL = dbSQL & "       ,WORK.[店舗伝票内税消費税金額]"
    dbSQL = dbSQL & "       ,WORK.[ﾕｰｻﾞID]"
    dbSQL = dbSQL & "       ,WORK.[更新日付]"
    dbSQL = dbSQL & "       ,WORK.[消費税率_軽減]"
    dbSQL = dbSQL & "       ,WORK.[店舗伝票内税対象金額]"
    dbSQL = dbSQL & "       ,WORK.[店舗伝票内税対象金額_標準税率対象]"
    dbSQL = dbSQL & "       ,WORK.[店舗伝票内税対象金額_軽減税率対象]"
    dbSQL = dbSQL & "       ,WORK.[店舗伝票内税消費税金額_標準税率対象]"
    dbSQL = dbSQL & "       ,WORK.[店舗伝票内税消費税金額_軽減税率対象]"
    dbSQL = dbSQL & "       ,WORK.[伝票内税対象金額]"
    dbSQL = dbSQL & "       ,WORK.[伝票内税対象金額_標準税率対象]"
    dbSQL = dbSQL & "       ,WORK.[伝票内税対象金額_軽減税率対象]"
    dbSQL = dbSQL & "       ,WORK.[伝票内税消費税金額_標準税率対象]"
    dbSQL = dbSQL & "       ,WORK.[伝票内税消費税金額_軽減税率対象]"
    dbSQL = dbSQL & "       ,WORK.[伝票非課税対象金額]"
    dbSQL = dbSQL & "       ,WORK.[店舗伝票非課税対象金額]"
    dbSQL = dbSQL & "       );"
    'SQL実行
    adoConn.Execute dbSQL
    
    
    '--------------------------------------------------------------
    ' 入出荷予定伝票登録（マージ）
    '--------------------------------------------------------------
    '【HF】
    dbSQL = ""
    dbSQL = dbSQL & " MERGE [S_入出荷予定伝票HF] USING"
    dbSQL = dbSQL & "       ( SELECT S_仕入伝票HF.企業CD"
    dbSQL = dbSQL & "              , S_仕入伝票HF.企業伝票番号"
    dbSQL = dbSQL & "              , S_仕入伝票HF.元企業伝票番号"
    dbSQL = dbSQL & "              , S_仕入伝票HF.仕入先伝票番号"
    dbSQL = dbSQL & "              , S_仕入伝票HF.店舗CD"
    dbSQL = dbSQL & "              , S_仕入伝票HF.部門CD"
    dbSQL = dbSQL & "              , S_仕入伝票HF.仕入先CD"
    dbSQL = dbSQL & "              , S_仕入伝票HF.仕入先営業所CD"
    dbSQL = dbSQL & "              , S_仕入伝票HF.科目CD"
    dbSQL = dbSQL & "              , S_仕入伝票HF.発注日"
    dbSQL = dbSQL & "              , S_仕入伝票HF.仕入日"
    dbSQL = dbSQL & "              , S_仕入伝票HF.精算仕入日"
    dbSQL = dbSQL & "              , S_仕入伝票HF.検品区分"
    dbSQL = dbSQL & "              , S_仕入伝票HF.伝票区分"
    dbSQL = dbSQL & "              , S_仕入伝票HF.支払区分"
    dbSQL = dbSQL & "              , S_仕入伝票HF.店舗伝票合計金額"
    dbSQL = dbSQL & "              , S_仕入伝票HF.店舗伝票外税対象金額"
    dbSQL = dbSQL & "              , S_仕入伝票HF.店舗伝票外税消費税金額"
    dbSQL = dbSQL & "              , S_仕入伝票HF.伝票合計金額"
    dbSQL = dbSQL & "              , S_仕入伝票HF.伝票外税対象金額"
    dbSQL = dbSQL & "              , S_仕入伝票HF.伝票外税消費税金額"
    dbSQL = dbSQL & "              , S_仕入伝票HF.検品日時"
    dbSQL = dbSQL & "              , S_仕入伝票HF.更新ﾌﾗｸﾞ"
    dbSQL = dbSQL & "              , S_仕入伝票HF.伝票発行区分"
    dbSQL = dbSQL & "              , S_仕入伝票HF.備考"
    dbSQL = dbSQL & "              , S_仕入伝票HF.摘要設定"
    dbSQL = dbSQL & "              , S_仕入伝票HF.ﾕｰｻﾞID"
    dbSQL = dbSQL & "              , S_仕入伝票HF.更新日付"
    dbSQL = dbSQL & "              , S_仕入伝票HF.返品元年月"
    dbSQL = dbSQL & "              , S_仕入伝票HF.旧税率ﾌﾗｸﾞ"
    dbSQL = dbSQL & "              , S_仕入伝票HF.店舗伝票外税対象金額_標準税率対象"
    dbSQL = dbSQL & "              , S_仕入伝票HF.店舗伝票外税対象金額_軽減税率対象"
    dbSQL = dbSQL & "              , S_仕入伝票HF.店舗伝票外税消費税金額_標準税率対象"
    dbSQL = dbSQL & "              , S_仕入伝票HF.店舗伝票外税消費税金額_軽減税率対象"
    dbSQL = dbSQL & "              , S_仕入伝票HF.伝票外税対象金額_標準税率対象"
    dbSQL = dbSQL & "              , S_仕入伝票HF.伝票外税対象金額_軽減税率対象"
    dbSQL = dbSQL & "              , S_仕入伝票HF.伝票外税消費税金額_標準税率対象"
    dbSQL = dbSQL & "              , S_仕入伝票HF.伝票外税消費税金額_軽減税率対象"
    dbSQL = dbSQL & "           FROM S_仕入伝票HF WITH(NOLOCK)"
    dbSQL = dbSQL & "          WHERE S_仕入伝票HF.企業CD       = " & agstrDenpyoHF(0, 0)
    dbSQL = dbSQL & "            AND S_仕入伝票HF.企業伝票番号 = " & agstrDenpyoHF(1, 0)
    dbSQL = dbSQL & "       ) AS WORK"
    dbSQL = dbSQL & "    ON WORK.[企業CD]       = [S_入出荷予定伝票HF].[企業CD]"
    dbSQL = dbSQL & "   AND WORK.[企業伝票番号] = [S_入出荷予定伝票HF].[企業伝票番号]"
    dbSQL = dbSQL & "  WHEN MATCHED THEN "
    dbSQL = dbSQL & "UPDATE "
    dbSQL = dbSQL & "   SET 検品ﾌﾗｸﾞ                            = 1"
    dbSQL = dbSQL & "     , 検品日時                            = WORK.更新日付"
    dbSQL = dbSQL & "     , ﾕｰｻﾞID                              = WORK.ﾕｰｻﾞID"
    dbSQL = dbSQL & "     , 更新日付                            = WORK.更新日付"
    dbSQL = dbSQL & "     , 更新ﾌﾗｸﾞ                            = WORK.更新ﾌﾗｸﾞ"
    dbSQL = dbSQL & "     , 返品元年月                          = WORK.返品元年月"
    dbSQL = dbSQL & "     , 旧税率ﾌﾗｸﾞ                          = WORK.旧税率ﾌﾗｸﾞ"
    dbSQL = dbSQL & "     , 店舗伝票合計金額                    = WORK.店舗伝票合計金額"
    dbSQL = dbSQL & "     , 店舗伝票外税対象金額                = WORK.店舗伝票外税対象金額"
    dbSQL = dbSQL & "     , 店舗伝票外税対象金額_標準税率対象   = WORK.店舗伝票外税対象金額_標準税率対象"
    dbSQL = dbSQL & "     , 店舗伝票外税対象金額_軽減税率対象   = WORK.店舗伝票外税対象金額_軽減税率対象"
    dbSQL = dbSQL & "     , 店舗伝票外税消費税金額              = WORK.店舗伝票外税消費税金額"
    dbSQL = dbSQL & "     , 店舗伝票外税消費税金額_標準税率対象 = WORK.店舗伝票外税消費税金額_標準税率対象"
    dbSQL = dbSQL & "     , 店舗伝票外税消費税金額_軽減税率対象 = WORK.店舗伝票外税消費税金額_軽減税率対象"
    dbSQL = dbSQL & "     , 伝票合計金額                        = WORK.伝票合計金額"
    dbSQL = dbSQL & "     , 伝票外税対象金額                    = WORK.伝票外税対象金額"
    dbSQL = dbSQL & "     , 伝票外税対象金額_標準税率対象       = WORK.伝票外税対象金額_標準税率対象"
    dbSQL = dbSQL & "     , 伝票外税対象金額_軽減税率対象       = WORK.伝票外税対象金額_軽減税率対象"
    dbSQL = dbSQL & "     , 伝票外税消費税金額                  = WORK.伝票外税消費税金額"
    dbSQL = dbSQL & "     , 伝票外税消費税金額_標準税率対象     = WORK.伝票外税消費税金額_標準税率対象"
    dbSQL = dbSQL & "     , 伝票外税消費税金額_軽減税率対象     = WORK.伝票外税消費税金額_軽減税率対象"
    dbSQL = dbSQL & "  WHEN NOT MATCHED THEN "
    dbSQL = dbSQL & "INSERT "
    dbSQL = dbSQL & "     ( 企業CD"
    dbSQL = dbSQL & "     , 企業伝票番号"
    dbSQL = dbSQL & "     , 元企業伝票番号"
    dbSQL = dbSQL & "     , 仕入先伝票番号"
    dbSQL = dbSQL & "     , 店舗CD"
    dbSQL = dbSQL & "     , 部門CD"
    dbSQL = dbSQL & "     , 仕入先CD"
    dbSQL = dbSQL & "     , 仕入先営業所CD"
    dbSQL = dbSQL & "     , 科目CD"
    dbSQL = dbSQL & "     , 発注日"
    dbSQL = dbSQL & "     , 仕入日"
    dbSQL = dbSQL & "     , 精算仕入日"
    dbSQL = dbSQL & "     , 検品区分"
    dbSQL = dbSQL & "     , 伝票区分"
    dbSQL = dbSQL & "     , 支払区分"
    dbSQL = dbSQL & "     , 出荷確定ﾌﾗｸﾞ"
    dbSQL = dbSQL & "     , 出荷修正ﾌﾗｸﾞ"
    dbSQL = dbSQL & "     , 検品ﾌﾗｸﾞ"
    dbSQL = dbSQL & "     , 明細件数"
    dbSQL = dbSQL & "     , 店舗伝票合計金額"
    dbSQL = dbSQL & "     , 店舗伝票外税対象金額"
    dbSQL = dbSQL & "     , 店舗伝票外税消費税金額"
    dbSQL = dbSQL & "     , 伝票合計金額"
    dbSQL = dbSQL & "     , 伝票外税対象金額"
    dbSQL = dbSQL & "     , 伝票外税消費税金額"
    dbSQL = dbSQL & "     , 伝票発行区分"
    dbSQL = dbSQL & "     , 検品日時"
    dbSQL = dbSQL & "     , 更新ﾌﾗｸﾞ"
    dbSQL = dbSQL & "     , 摘要設定"
    dbSQL = dbSQL & "     , ﾕｰｻﾞID"
    dbSQL = dbSQL & "     , 更新日付"
    dbSQL = dbSQL & "     , 返品元年月"
    dbSQL = dbSQL & "     , 旧税率ﾌﾗｸﾞ"
    dbSQL = dbSQL & "     , 店舗伝票外税対象金額_標準税率対象"
    dbSQL = dbSQL & "     , 店舗伝票外税対象金額_軽減税率対象"
    dbSQL = dbSQL & "     , 店舗伝票外税消費税金額_標準税率対象"
    dbSQL = dbSQL & "     , 店舗伝票外税消費税金額_軽減税率対象"
    dbSQL = dbSQL & "     , 伝票外税対象金額_標準税率対象"
    dbSQL = dbSQL & "     , 伝票外税対象金額_軽減税率対象"
    dbSQL = dbSQL & "     , 伝票外税消費税金額_標準税率対象"
    dbSQL = dbSQL & "     , 伝票外税消費税金額_軽減税率対象"
    dbSQL = dbSQL & ") VALUES"
    dbSQL = dbSQL & "     ( WORK.企業CD"
    dbSQL = dbSQL & "     , WORK.企業伝票番号"
    dbSQL = dbSQL & "     , WORK.元企業伝票番号"
    dbSQL = dbSQL & "     , WORK.仕入先伝票番号"
    dbSQL = dbSQL & "     , WORK.店舗CD"
    dbSQL = dbSQL & "     , WORK.部門CD"
    dbSQL = dbSQL & "     , WORK.仕入先CD"
    dbSQL = dbSQL & "     , WORK.仕入先営業所CD"
    dbSQL = dbSQL & "     , WORK.科目CD"
    dbSQL = dbSQL & "     , WORK.発注日"
    dbSQL = dbSQL & "     , WORK.仕入日"
    dbSQL = dbSQL & "     , WORK.精算仕入日"
    dbSQL = dbSQL & "     , WORK.検品区分"
    dbSQL = dbSQL & "     , WORK.伝票区分"
    dbSQL = dbSQL & "     , WORK.支払区分"
    dbSQL = dbSQL & "     , 0"
    dbSQL = dbSQL & "     , 0"
    dbSQL = dbSQL & "     , 1"
    dbSQL = dbSQL & "     , " & (UBound(agstrDenpyoMF, 2) + 1)
    dbSQL = dbSQL & "     , WORK.店舗伝票合計金額"
    dbSQL = dbSQL & "     , WORK.店舗伝票外税対象金額"
    dbSQL = dbSQL & "     , WORK.店舗伝票外税消費税金額"
    dbSQL = dbSQL & "     , WORK.伝票合計金額"
    dbSQL = dbSQL & "     , WORK.伝票外税対象金額"
    dbSQL = dbSQL & "     , WORK.伝票外税消費税金額"
    dbSQL = dbSQL & "     , WORK.伝票発行区分"
    dbSQL = dbSQL & "     , WORK.更新日付"
    dbSQL = dbSQL & "     , WORK.更新ﾌﾗｸﾞ"
    dbSQL = dbSQL & "     , WORK.摘要設定"
    dbSQL = dbSQL & "     , WORK.ﾕｰｻﾞID"
    dbSQL = dbSQL & "     , WORK.更新日付"
    dbSQL = dbSQL & "     , WORK.返品元年月"
    dbSQL = dbSQL & "     , WORK.旧税率ﾌﾗｸﾞ"
    dbSQL = dbSQL & "     , WORK.店舗伝票外税対象金額_標準税率対象"
    dbSQL = dbSQL & "     , WORK.店舗伝票外税対象金額_軽減税率対象"
    dbSQL = dbSQL & "     , WORK.店舗伝票外税消費税金額_標準税率対象"
    dbSQL = dbSQL & "     , WORK.店舗伝票外税消費税金額_軽減税率対象"
    dbSQL = dbSQL & "     , WORK.伝票外税対象金額_標準税率対象"
    dbSQL = dbSQL & "     , WORK.伝票外税対象金額_軽減税率対象"
    dbSQL = dbSQL & "     , WORK.伝票外税消費税金額_標準税率対象"
    dbSQL = dbSQL & "     , WORK.伝票外税消費税金額_軽減税率対象"
    dbSQL = dbSQL & ");"
    'SQL実行
    adoConn.Execute dbSQL
    
    '【MF】
    dbSQL = ""
    dbSQL = dbSQL & " MERGE [S_入出荷予定伝票MF] USING"
    dbSQL = dbSQL & "       ( SELECT S_仕入伝票MF.企業CD"
    dbSQL = dbSQL & "              , S_仕入伝票MF.企業伝票番号"
    dbSQL = dbSQL & "              , S_仕入伝票MF.行番号"
    dbSQL = dbSQL & "              , S_仕入伝票MF.企業食材CD"
    dbSQL = dbSQL & "              , S_仕入伝票MF.業者食材CD"
    dbSQL = dbSQL & "              , S_仕入伝票MF.発注数量"
    dbSQL = dbSQL & "              , S_仕入伝票MF.出荷数量"
    dbSQL = dbSQL & "              , S_仕入伝票MF.仕入数量"
    dbSQL = dbSQL & "              , S_仕入伝票MF.店舗仕入単価"
    dbSQL = dbSQL & "              , S_仕入伝票MF.店舗仕入金額"
    dbSQL = dbSQL & "              , S_仕入伝票MF.仕入単価"
    dbSQL = dbSQL & "              , S_仕入伝票MF.仕入金額"
    dbSQL = dbSQL & "              , S_仕入伝票MF.摘要CD"
    dbSQL = dbSQL & "              , S_仕入伝票MF.摘要文言"
    dbSQL = dbSQL & "              , S_仕入伝票MF.ﾕｰｻﾞID"
    dbSQL = dbSQL & "              , S_仕入伝票MF.更新日付"
    dbSQL = dbSQL & "              , S_仕入伝票MF.消費税区分"
    dbSQL = dbSQL & "              , S_仕入伝票MF.消費税率区分"
    dbSQL = dbSQL & "              , S_仕入伝票MF.税抜単価"
    dbSQL = dbSQL & "              , S_仕入伝票MF.店舗税抜単価"
    dbSQL = dbSQL & "              , S_仕入伝票MF.単価消費税"
    dbSQL = dbSQL & "              , S_仕入伝票MF.店舗単価消費税"
    dbSQL = dbSQL & "           FROM S_仕入伝票MF WITH(NOLOCK)"
    dbSQL = dbSQL & "          WHERE S_仕入伝票MF.企業CD       = " & agstrDenpyoHF(0, 0)
    dbSQL = dbSQL & "            AND S_仕入伝票MF.企業伝票番号 = " & agstrDenpyoHF(1, 0)
    dbSQL = dbSQL & "       ) AS WORK"
    dbSQL = dbSQL & "    ON WORK.[企業CD]       = [S_入出荷予定伝票MF].[企業CD]"
    dbSQL = dbSQL & "   AND WORK.[企業伝票番号] = [S_入出荷予定伝票MF].[企業伝票番号]"
    dbSQL = dbSQL & "   AND WORK.[行番号]       = [S_入出荷予定伝票MF].[行番号]"
    dbSQL = dbSQL & "  WHEN MATCHED THEN "
    dbSQL = dbSQL & "UPDATE "
    dbSQL = dbSQL & "   SET 発注数量       = WORK.発注数量"
    dbSQL = dbSQL & "     , 出荷数量       = WORK.出荷数量"
    dbSQL = dbSQL & "     , 仕入数量       = WORK.仕入数量"
    dbSQL = dbSQL & "     , 店舗仕入単価   = WORK.店舗仕入単価"
    dbSQL = dbSQL & "     , 店舗仕入金額   = WORK.店舗仕入金額"
    dbSQL = dbSQL & "     , 仕入単価       = WORK.仕入単価"
    dbSQL = dbSQL & "     , 仕入金額       = WORK.仕入金額"
    dbSQL = dbSQL & "     , 摘要CD         = WORK.摘要CD"
    dbSQL = dbSQL & "     , 摘要文言       = WORK.摘要文言"
    dbSQL = dbSQL & "     , ﾕｰｻﾞID         = WORK.ﾕｰｻﾞID"
    dbSQL = dbSQL & "     , 更新日付       = WORK.更新日付"
    dbSQL = dbSQL & "     , 消費税区分     = WORK.消費税区分"
    dbSQL = dbSQL & "     , 消費税率区分   = WORK.消費税率区分"
    dbSQL = dbSQL & "     , 税抜単価       = WORK.税抜単価"
    dbSQL = dbSQL & "     , 店舗税抜単価   = WORK.店舗税抜単価"
    dbSQL = dbSQL & "     , 単価消費税     = WORK.単価消費税"
    dbSQL = dbSQL & "     , 店舗単価消費税 = WORK.店舗単価消費税"
    dbSQL = dbSQL & "  WHEN NOT MATCHED THEN "
    dbSQL = dbSQL & "INSERT "
    dbSQL = dbSQL & "     ( 企業CD"
    dbSQL = dbSQL & "     , 企業伝票番号"
    dbSQL = dbSQL & "     , 行番号"
    dbSQL = dbSQL & "     , 企業食材CD"
    dbSQL = dbSQL & "     , 業者食材CD"
    dbSQL = dbSQL & "     , 発注数量"
    dbSQL = dbSQL & "     , 出荷数量"
    dbSQL = dbSQL & "     , 仕入数量"
    dbSQL = dbSQL & "     , 店舗仕入単価"
    dbSQL = dbSQL & "     , 店舗仕入金額"
    dbSQL = dbSQL & "     , 仕入単価"
    dbSQL = dbSQL & "     , 仕入金額"
    dbSQL = dbSQL & "     , 摘要CD"
    dbSQL = dbSQL & "     , 摘要文言"
    dbSQL = dbSQL & "     , ﾕｰｻﾞID"
    dbSQL = dbSQL & "     , 更新日付"
    dbSQL = dbSQL & "     , 消費税区分"
    dbSQL = dbSQL & "     , 消費税率区分"
    dbSQL = dbSQL & "     , 税抜単価"
    dbSQL = dbSQL & "     , 店舗税抜単価"
    dbSQL = dbSQL & "     , 単価消費税"
    dbSQL = dbSQL & "     , 店舗単価消費税"
    dbSQL = dbSQL & "     , 明細出荷確定ﾌﾗｸﾞ"
    dbSQL = dbSQL & ") VALUES"
    dbSQL = dbSQL & "     ( WORK.企業CD"
    dbSQL = dbSQL & "     , WORK.企業伝票番号"
    dbSQL = dbSQL & "     , WORK.行番号"
    dbSQL = dbSQL & "     , WORK.企業食材CD"
    dbSQL = dbSQL & "     , WORK.業者食材CD"
    dbSQL = dbSQL & "     , WORK.発注数量"
    dbSQL = dbSQL & "     , WORK.出荷数量"
    dbSQL = dbSQL & "     , WORK.仕入数量"
    dbSQL = dbSQL & "     , WORK.店舗仕入単価"
    dbSQL = dbSQL & "     , WORK.店舗仕入金額"
    dbSQL = dbSQL & "     , WORK.仕入単価"
    dbSQL = dbSQL & "     , WORK.仕入金額"
    dbSQL = dbSQL & "     , WORK.摘要CD"
    dbSQL = dbSQL & "     , WORK.摘要文言"
    dbSQL = dbSQL & "     , WORK.ﾕｰｻﾞID"
    dbSQL = dbSQL & "     , WORK.更新日付"
    dbSQL = dbSQL & "     , WORK.消費税区分"
    dbSQL = dbSQL & "     , WORK.消費税率区分"
    dbSQL = dbSQL & "     , WORK.税抜単価"
    dbSQL = dbSQL & "     , WORK.店舗税抜単価"
    dbSQL = dbSQL & "     , WORK.単価消費税"
    dbSQL = dbSQL & "     , WORK.店舗単価消費税"
    dbSQL = dbSQL & "     , 0"
    dbSQL = dbSQL & ");"
    'SQL実行
    adoConn.Execute dbSQL
    
    '【ｻﾌﾞHF】
        dbSQL = ""
    dbSQL = dbSQL & " MERGE [S_入出荷予定伝票ｻﾌﾞHF] USING"
    dbSQL = dbSQL & "       ( SELECT S_仕入伝票ｻﾌﾞHF.企業CD"
    dbSQL = dbSQL & "              , S_仕入伝票ｻﾌﾞHF.企業伝票番号"
    dbSQL = dbSQL & "              , S_仕入伝票ｻﾌﾞHF.配送ﾊﾟﾀｰﾝCD"
    dbSQL = dbSQL & "              , S_仕入伝票ｻﾌﾞHF.消費税率"
    dbSQL = dbSQL & "              , S_仕入伝票ｻﾌﾞHF.伝票内税消費税金額"
    dbSQL = dbSQL & "              , S_仕入伝票ｻﾌﾞHF.店舗伝票内税消費税金額"
    dbSQL = dbSQL & "              , S_仕入伝票ｻﾌﾞHF.ﾕｰｻﾞID"
    dbSQL = dbSQL & "              , S_仕入伝票ｻﾌﾞHF.更新日付"
    dbSQL = dbSQL & "              , S_仕入伝票ｻﾌﾞHF.消費税率_軽減"
    dbSQL = dbSQL & "              , S_仕入伝票ｻﾌﾞHF.店舗伝票内税対象金額"
    dbSQL = dbSQL & "              , S_仕入伝票ｻﾌﾞHF.店舗伝票内税対象金額_標準税率対象"
    dbSQL = dbSQL & "              , S_仕入伝票ｻﾌﾞHF.店舗伝票内税対象金額_軽減税率対象"
    dbSQL = dbSQL & "              , S_仕入伝票ｻﾌﾞHF.店舗伝票内税消費税金額_標準税率対象"
    dbSQL = dbSQL & "              , S_仕入伝票ｻﾌﾞHF.店舗伝票内税消費税金額_軽減税率対象"
    dbSQL = dbSQL & "              , S_仕入伝票ｻﾌﾞHF.伝票内税対象金額"
    dbSQL = dbSQL & "              , S_仕入伝票ｻﾌﾞHF.伝票内税対象金額_標準税率対象"
    dbSQL = dbSQL & "              , S_仕入伝票ｻﾌﾞHF.伝票内税対象金額_軽減税率対象"
    dbSQL = dbSQL & "              , S_仕入伝票ｻﾌﾞHF.伝票内税消費税金額_標準税率対象"
    dbSQL = dbSQL & "              , S_仕入伝票ｻﾌﾞHF.伝票内税消費税金額_軽減税率対象"
    dbSQL = dbSQL & "              , S_仕入伝票ｻﾌﾞHF.伝票非課税対象金額"
    dbSQL = dbSQL & "              , S_仕入伝票ｻﾌﾞHF.店舗伝票非課税対象金額"
    dbSQL = dbSQL & "           FROM S_仕入伝票ｻﾌﾞHF WITH(NOLOCK)"
    dbSQL = dbSQL & "          WHERE S_仕入伝票ｻﾌﾞHF.企業CD       = " & agstrDenpyoHF(0, 0)
    dbSQL = dbSQL & "            AND S_仕入伝票ｻﾌﾞHF.企業伝票番号 = " & agstrDenpyoHF(1, 0)
    dbSQL = dbSQL & "       ) AS WORK"
    dbSQL = dbSQL & "    ON WORK.[企業CD]       = [S_入出荷予定伝票ｻﾌﾞHF].[企業CD]"
    dbSQL = dbSQL & "   AND WORK.[企業伝票番号] = [S_入出荷予定伝票ｻﾌﾞHF].[企業伝票番号]"
    dbSQL = dbSQL & "  WHEN MATCHED THEN "
    dbSQL = dbSQL & "UPDATE "
    dbSQL = dbSQL & "   SET 消費税率                            = WORK.消費税率"
    dbSQL = dbSQL & "     , 伝票内税消費税金額                  = WORK.伝票内税消費税金額"
    dbSQL = dbSQL & "     , 店舗伝票内税消費税金額              = WORK.店舗伝票内税消費税金額"
    dbSQL = dbSQL & "     , ﾕｰｻﾞID                              = WORK.ﾕｰｻﾞID"
    dbSQL = dbSQL & "     , 更新日付                            = WORK.更新日付"
    dbSQL = dbSQL & "     , 消費税率_軽減                       = WORK.消費税率_軽減"
    dbSQL = dbSQL & "     , 店舗伝票内税対象金額                = WORK.店舗伝票内税対象金額"
    dbSQL = dbSQL & "     , 店舗伝票内税対象金額_標準税率対象   = WORK.店舗伝票内税対象金額_標準税率対象"
    dbSQL = dbSQL & "     , 店舗伝票内税対象金額_軽減税率対象   = WORK.店舗伝票内税対象金額_軽減税率対象"
    dbSQL = dbSQL & "     , 店舗伝票内税消費税金額_標準税率対象 = WORK.店舗伝票内税消費税金額_標準税率対象"
    dbSQL = dbSQL & "     , 店舗伝票内税消費税金額_軽減税率対象 = WORK.店舗伝票内税消費税金額_軽減税率対象"
    dbSQL = dbSQL & "     , 伝票内税対象金額                    = WORK.伝票内税対象金額"
    dbSQL = dbSQL & "     , 伝票内税対象金額_標準税率対象       = WORK.伝票内税対象金額_標準税率対象"
    dbSQL = dbSQL & "     , 伝票内税対象金額_軽減税率対象       = WORK.伝票内税対象金額_軽減税率対象"
    dbSQL = dbSQL & "     , 伝票内税消費税金額_標準税率対象     = WORK.伝票内税消費税金額_標準税率対象"
    dbSQL = dbSQL & "     , 伝票内税消費税金額_軽減税率対象     = WORK.伝票内税消費税金額_軽減税率対象"
    dbSQL = dbSQL & "     , 伝票非課税対象金額                  = WORK.伝票非課税対象金額"
    dbSQL = dbSQL & "     , 店舗伝票非課税対象金額              = WORK.店舗伝票非課税対象金額"
    dbSQL = dbSQL & "  WHEN NOT MATCHED THEN "
    dbSQL = dbSQL & "INSERT "
    dbSQL = dbSQL & "     ( 企業CD"
    dbSQL = dbSQL & "     , 企業伝票番号"
    dbSQL = dbSQL & "     , 配送ﾊﾟﾀｰﾝCD"
    dbSQL = dbSQL & "     , 消費税率"
    dbSQL = dbSQL & "     , ﾋﾟｯｷﾝｸﾞ日"
    dbSQL = dbSQL & "     , 伝票内税消費税金額"
    dbSQL = dbSQL & "     , 店舗伝票内税消費税金額"
    dbSQL = dbSQL & "     , 追加配送区分"
    dbSQL = dbSQL & "     , ﾕｰｻﾞID"
    dbSQL = dbSQL & "     , 更新日付"
    dbSQL = dbSQL & "     , 消費税率_軽減"
    dbSQL = dbSQL & "     , 店舗伝票内税対象金額"
    dbSQL = dbSQL & "     , 店舗伝票内税対象金額_標準税率対象"
    dbSQL = dbSQL & "     , 店舗伝票内税対象金額_軽減税率対象"
    dbSQL = dbSQL & "     , 店舗伝票内税消費税金額_標準税率対象"
    dbSQL = dbSQL & "     , 店舗伝票内税消費税金額_軽減税率対象"
    dbSQL = dbSQL & "     , 伝票内税対象金額"
    dbSQL = dbSQL & "     , 伝票内税対象金額_標準税率対象"
    dbSQL = dbSQL & "     , 伝票内税対象金額_軽減税率対象"
    dbSQL = dbSQL & "     , 伝票内税消費税金額_標準税率対象"
    dbSQL = dbSQL & "     , 伝票内税消費税金額_軽減税率対象"
    dbSQL = dbSQL & "     , 伝票非課税対象金額"
    dbSQL = dbSQL & "     , 店舗伝票非課税対象金額"
    dbSQL = dbSQL & ") VALUES"
    dbSQL = dbSQL & "     ( WORK.企業CD"
    dbSQL = dbSQL & "     , WORK.企業伝票番号"
    dbSQL = dbSQL & "     , WORK.配送ﾊﾟﾀｰﾝCD"
    dbSQL = dbSQL & "     , WORK.消費税率"
    dbSQL = dbSQL & "     , ''"
    dbSQL = dbSQL & "     , WORK.伝票内税消費税金額"
    dbSQL = dbSQL & "     , WORK.店舗伝票内税消費税金額"
    dbSQL = dbSQL & "     , 0"
    dbSQL = dbSQL & "     , WORK.ﾕｰｻﾞID"
    dbSQL = dbSQL & "     , WORK.更新日付"
    dbSQL = dbSQL & "     , WORK.消費税率_軽減"
    dbSQL = dbSQL & "     , WORK.店舗伝票内税対象金額"
    dbSQL = dbSQL & "     , WORK.店舗伝票内税対象金額_標準税率対象"
    dbSQL = dbSQL & "     , WORK.店舗伝票内税対象金額_軽減税率対象"
    dbSQL = dbSQL & "     , WORK.店舗伝票内税消費税金額_標準税率対象"
    dbSQL = dbSQL & "     , WORK.店舗伝票内税消費税金額_軽減税率対象"
    dbSQL = dbSQL & "     , WORK.伝票内税対象金額"
    dbSQL = dbSQL & "     , WORK.伝票内税対象金額_標準税率対象"
    dbSQL = dbSQL & "     , WORK.伝票内税対象金額_軽減税率対象"
    dbSQL = dbSQL & "     , WORK.伝票内税消費税金額_標準税率対象"
    dbSQL = dbSQL & "     , WORK.伝票内税消費税金額_軽減税率対象"
    dbSQL = dbSQL & "     , WORK.伝票非課税対象金額"
    dbSQL = dbSQL & "     , WORK.店舗伝票非課税対象金額"
    dbSQL = dbSQL & ");"
    'SQL実行
    adoConn.Execute dbSQL
    
    '--------------------------------------------------------------
    ''S_ﾄｰﾎｰ発注伝票付加情報HF　登録／更新
    '--------------------------------------------------------------
    
    dbSQL = ""
    dbSQL = dbSQL & " MERGE [S_ﾄｰﾎｰ発注伝票付加情報HF] "
    dbSQL = dbSQL & " USING (SELECT " & agstrDenpyoHF(0, 0) & " AS 企業CD"
    dbSQL = dbSQL & "             , " & agstrDenpyoHF(1, 0) & " AS 企業伝票番号"
    
    If IsNull(agHattyuNo) Then
        dbSQL = dbSQL & " , NULL AS 発注NO"
    Else
        dbSQL = dbSQL & " , " & agHattyuNo & " AS 発注NO"
    End If
    
    dbSQL = dbSQL & "             , 'GNP040' AS ﾕｰｻﾞID"
    dbSQL = dbSQL & "             , '" & Format(Now, "yyyy/mm/dd hh:nn:ss") & "' AS 更新日付"
    dbSQL = dbSQL & "       ) AS TOHOHACHUNO"
    dbSQL = dbSQL & "    ON TOHOHACHUNO.[企業CD]      = [S_ﾄｰﾎｰ発注伝票付加情報HF].[企業CD]"
    dbSQL = dbSQL & "   AND TOHOHACHUNO.[企業伝票番号] = [S_ﾄｰﾎｰ発注伝票付加情報HF].[企業伝票番号]"
    dbSQL = dbSQL & "  WHEN MATCHED THEN "
    dbSQL = dbSQL & "UPDATE "
    dbSQL = dbSQL & "   SET 発注NO       = TOHOHACHUNO.[発注NO]"
    dbSQL = dbSQL & "     , ﾕｰｻﾞID       = TOHOHACHUNO.[ﾕｰｻﾞID]"
    dbSQL = dbSQL & "     , 更新日付     = TOHOHACHUNO.[更新日付]"
    dbSQL = dbSQL & "  WHEN NOT MATCHED THEN "
    dbSQL = dbSQL & "INSERT "
    dbSQL = dbSQL & "     ( 企業CD"
    dbSQL = dbSQL & "     , 企業伝票番号"
    dbSQL = dbSQL & "     , 発注NO"
    dbSQL = dbSQL & "     , ﾕｰｻﾞID"
    dbSQL = dbSQL & "     , 更新日付"
    dbSQL = dbSQL & ") VALUES"
    dbSQL = dbSQL & "     (TOHOHACHUNO.[企業CD]"
    dbSQL = dbSQL & "     ,TOHOHACHUNO.[企業伝票番号]"
    dbSQL = dbSQL & "     ,TOHOHACHUNO.[発注NO]"
    dbSQL = dbSQL & "     ,TOHOHACHUNO.[ﾕｰｻﾞID]"
    dbSQL = dbSQL & "     ,TOHOHACHUNO.[更新日付]"
    dbSQL = dbSQL & ");"
    
    'SQL実行
    adoConn.Execute dbSQL
    
    '--------------------------------------------------------------
    'S_ﾄｰﾎｰ発注伝票付加情報MF　登録／更新
    '--------------------------------------------------------------
    
    '明細件数分繰り返し
    apintIdx = 0
    Do Until apintIdx > UBound(agstrDenpyoMF, 2)
        
        dbSQL = ""
        dbSQL = dbSQL & " MERGE [S_ﾄｰﾎｰ発注伝票付加情報MF] "
        dbSQL = dbSQL & " USING (SELECT " & agstrDenpyoHF(0, 0) & " AS 企業CD"
        dbSQL = dbSQL & "             , " & agstrDenpyoHF(1, 0) & " AS 企業伝票番号"
        dbSQL = dbSQL & "             , " & agstrDenpyoMF(2, apintIdx) & " AS 行番号"
        dbSQL = dbSQL & "             , " & agstrDenpyoMF(12, apintIdx) & " AS 発注単位数"
        dbSQL = dbSQL & "             , '" & Trim(agstrDenpyoMF(13, apintIdx)) & "' AS 発注単位"
        dbSQL = dbSQL & "             , 'GNP040' AS ﾕｰｻﾞID"
        dbSQL = dbSQL & "             , '" & Format(Now, "yyyy/mm/dd hh:nn:ss") & "' AS 更新日付"
        dbSQL = dbSQL & "       ) AS TOHOHACHUNO"
        dbSQL = dbSQL & "    ON TOHOHACHUNO.[企業CD]      = [S_ﾄｰﾎｰ発注伝票付加情報MF].[企業CD]"
        dbSQL = dbSQL & "   AND TOHOHACHUNO.[企業伝票番号] = [S_ﾄｰﾎｰ発注伝票付加情報MF].[企業伝票番号]"
        dbSQL = dbSQL & "   AND TOHOHACHUNO.[行番号] = [S_ﾄｰﾎｰ発注伝票付加情報MF].[行番号]"
        dbSQL = dbSQL & "  WHEN MATCHED THEN "
        dbSQL = dbSQL & "UPDATE "
        dbSQL = dbSQL & "   SET 発注単位数     = TOHOHACHUNO.[発注単位数]"
        dbSQL = dbSQL & "     , 発注単位       = TOHOHACHUNO.[発注単位]"
        dbSQL = dbSQL & "   　, ﾕｰｻﾞID       　= TOHOHACHUNO.[ﾕｰｻﾞID]"
        dbSQL = dbSQL & "     , 更新日付       = TOHOHACHUNO.[更新日付]"
        dbSQL = dbSQL & "  WHEN NOT MATCHED THEN "
        dbSQL = dbSQL & "INSERT "
        dbSQL = dbSQL & "     ( 企業CD"
        dbSQL = dbSQL & "     , 企業伝票番号"
        dbSQL = dbSQL & "     , 行番号"
        dbSQL = dbSQL & "     , 発注単位数"
        dbSQL = dbSQL & "     , 発注単位"
        dbSQL = dbSQL & "     , ﾕｰｻﾞID"
        dbSQL = dbSQL & "     , 更新日付"
        dbSQL = dbSQL & ") VALUES"
        dbSQL = dbSQL & "     (TOHOHACHUNO.[企業CD]"
        dbSQL = dbSQL & "     ,TOHOHACHUNO.[企業伝票番号]"
        dbSQL = dbSQL & "     ,TOHOHACHUNO.[行番号]"
        dbSQL = dbSQL & "     ,TOHOHACHUNO.[発注単位数]"
        dbSQL = dbSQL & "     ,TOHOHACHUNO.[発注単位]"
        dbSQL = dbSQL & "     ,TOHOHACHUNO.[ﾕｰｻﾞID]"
        dbSQL = dbSQL & "     ,TOHOHACHUNO.[更新日付]"
        dbSQL = dbSQL & ");"
        'SQL実行
        adoConn.Execute dbSQL
        apintIdx = apintIdx + 1
        
    Loop
        
    'コミット
    adoConn.CommitTrans
    
    '初期化
    Erase agstrDenpyoHF
    Erase agstrDenpyoMF
    
    '更新件数カウント
    aglngUpdCnt = aglngUpdCnt + 1
    
    afUpdData = True
    
Exit Function

Err_Handler:
    
    'エラー
    dbErrNumber = Err.Number
    dbErrDescription = Err.Description
    'ロールバック
    adoConn.RollbackTrans
    On Error GoTo 0
    Call asErrorSet(dbErrDescription & "(" & agstrFileOld & ")")

    Call csPutLog("afUpdData", dbErrDescription, "Err_gnp040")

End Function

Private Function afGetSaishinDenpyou() As Currency
'********************************************************************************
'*  関数名　　: Private Function afGetSaishinDenpyou() As Currency
'*  版数　　　: 001
'*  機能概要　: 伝票番号の取得
'*  引数　　　:
'*  戻り値　　:
'*  備考　　　:
'*  更新履歴　: 2001/06/04 Ver 001 版数を001とする  by 山村
'********************************************************************************
Dim xLastDenpyoNo As Long       '最終伝票番号
Dim xSql As String
    
 On Error GoTo Err_Proc
 
'2002/07/30 他ﾕｰｻﾞより同伝票番号取得防止対策--s

'    '仕入最終伝票番号の更新
'    xSql = "Select 仕入最終伝票番号 From M_企業 Where 企業CD=" & CCur(agstrDenpyoHF(0, 0))
'    'レコードセット作成
'    adoRS.Open xSql, adoConn
'    xLastDenpyoNo = adoRS("仕入最終伝票番号") + 1
'    afGetSaishinDenpyou = CLng(xLastDenpyoNo)
'    'レコードセットオブジェクトの開放
'    adoRS.Close
'    Set adoRS = Nothing
'    '更新
'    xSql = "Update M_企業 Set 仕入最終伝票番号=" & xLastDenpyoNo & _
'           ",ﾕｰｻﾞID='GNP040',更新日付='" & Format(Now, "yyyy/mm/dd hh:nn:ss") & "'" & _
'           " Where 企業CD=" & CCur(agstrDenpyoHF(0, 0))
    
    xSql = "Update M_企業 Set 仕入最終伝票番号=CASE WHEN 仕入最終伝票番号+1>仕入終了伝票番号 THEN 仕入開始伝票番号 ELSE 仕入最終伝票番号+1 END " & _
           ",ﾕｰｻﾞID='GNP040',更新日付='" & Format(Now, "yyyy/mm/dd hh:nn:ss") & "'" & _
           " Where 企業CD=" & CCur(agstrDenpyoHF(0, 0))
    adoConn.Execute (xSql)
    
    '仕入最終伝票番号の更新
    xSql = "Select 仕入最終伝票番号 From M_企業 Where 企業CD=" & CCur(agstrDenpyoHF(0, 0))
    'レコードセット作成
    adoRS.Open xSql, adoConn
    
    xLastDenpyoNo = adoRS("仕入最終伝票番号")
    afGetSaishinDenpyou = CLng(xLastDenpyoNo)
    
    'レコードセットオブジェクトの開放
    adoRS.Close
    Set adoRS = Nothing
    
'2002/07/30 他ﾕｰｻﾞより同伝票番号取得防止対策--e
Exit Function

Err_Proc:
    If Err.Description = "" Then
        dbErrDescription = ""
    End If
    Call csPutLog("afGetSaishinDenpyou", dbErrDescription, "Err_gnp040")
    Call apSetErrForArray(CStr(dbErrDescription))
    On Error GoTo 0
    
End Function

Private Function FtpChkEF(apintIdx As Integer) As Boolean
'************************************************************************
'*  関数名　　: FtpChkEF(apintIdx As Integer) As Boolean
'*  版数　　　: 001
'*  機能概要　: フッターファイルチェック
'*  引数　　　: apintIdx:配列添え字
'*  戻り値　　: True:エラーなし        false:エラー有り
'*  備考　　　:
'*  更新履歴　: 2002/11/11 Ver 001 版数を001とする  by 不老
'************************************************************************
Dim wDate As String

    '初期値(正常)
    FtpChkEF = True
    
    'レコード区分／データ種別
    If Left(agstrDataStrAry(apintIdx), 3) <> "E00" Then
        Call apSetErrForArray("ファイルフッタ フォーマットエラー")
        FtpChkEF = False
        Exit Function
    End If

'    'データ処理日付
'    If IsNumeric(Mid(agstrDataStrAry(apintIdx), 4, 8)) = False Then
'        Call apSetErrForArray("フッターファイル 『データ処理日付』数値エラー")
'        FtpChkEF = False
'        If aglngErrCnt > 99 Then
'            Exit Function
'        End If
'    Else
'        If CCur(Mid(agstrDataStrAry(apintIdx), 4, 8)) <> 0 Then
'            wDate = Mid(agstrDataStrAry(apintIdx), 4, 4) & "/" & Mid(agstrDataStrAry(apintIdx), 8, 2) & "/" & Mid(agstrDataStrAry(apintIdx), 10, 2)
'            If IsDate(wDate) = False Then
'                Call apSetErrForArray("フッターファイル 『データ処理日付』フォーマットエラー")
'                FtpChkEF = False
'                If aglngErrCnt > 99 Then
'                    Exit Function
'                End If
'            End If
'        End If
'    End If
'    'データ時間
'    If IsNumeric(Mid(agstrDataStrAry(apintIdx), 12, 6)) = False Then
'        Call apSetErrForArray("フッターファイル 『データ処理時間』数値エラー")
'        FtpChkEF = False
'        If aglngErrCnt > 99 Then
'            Exit Function
'        End If
'    Else
'        If IsTime(CStr(Mid(agstrDataStrAry(apintIdx), 12, 6))) = False Then
'            Call apSetErrForArray("フッターファイル 『データ処理時間』フォーマットエラー")
'            FtpChkEF = False
'            If aglngErrCnt > 99 Then
'                Exit Function
'            End If
'        End If
'    End If
'
'    '企業CD
'    If IsNumeric(Mid(agstrDataStrAry(apintIdx), 18, 8)) = False Then
'        Call apSetErrForArray("フッターファイル 『企業コード』数値エラー")
'        If aglngErrCnt > 99 Then
'            Exit Function
'        End If
'    Else
'        If CCur(Mid(agstrDataStrAry(apintIdx), 18, 8)) <= 0 Then
'            Call apSetErrForArray("フッターファイル 『企業コード』対象範囲エラー")
'            FtpChkEF = False
'            If aglngErrCnt > 99 Then
'                Exit Function
'            End If
'        End If
'    End If
'    If Mid(agstrDataStrAry(apintIdx), 18, 8) <> aglngFtpKigyoCd Then
'        Call apSetErrForArray("ヘッダーファイル 『企業コード』" & HFieldErr2)
'        FtpChkEF = False
'        If aglngErrCnt > 99 Then
'            Exit Function
'        End If
'    End If
    
    'レコード件数
    If IsNumeric(Mid(agstrDataStrAry(apintIdx), 26, 6)) = False Then
        Call apSetErrForArray("ファイルフッタ 『レコード件数』数値エラー")
        FtpChkEF = False
        If aglngErrCnt > 99 Then
            Exit Function
        End If
    Else
        If CCur(Mid(agstrDataStrAry(apintIdx), 26, 6)) <> apintIdx - 1 Then
            Call apSetErrForArray("ファイルフッタ レコード件数が入力件数と異なります(入力データ：" & CCur(Mid(agstrDataStrAry(apintIdx), 26, 6)) & "件,実レコード件数：" & apintIdx - 1 & "件)")
            FtpChkEF = False
            If aglngErrCnt > 99 Then
                Exit Function
            End If
        End If
    End If

End Function

Private Sub apEndTreatment()
'********************************************************************************
'*  関数名　　: Private Sub apEndTreatment()
'*  版数　　　: 001
'*  機能概要　: 終了処理を行う(L_メールFに更新.ﾌｧｲﾙのｸﾛｰｽﾞ.ﾌｧｲﾙの削除)
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2002/11/13 Ver 001 版数を001とする  by 不老
'********************************************************************************
'Dim xAddress As String      'メールアドレス
Dim xIdx3 As Long           'ｶｳﾝﾀｰ
Dim xMsgStrErr As String    'エラーメッセージ
Dim xSqlHina As String      'sql雛型
Dim xSql As String
Dim apintLoopCnt As Long    'ﾙｰﾌﾟｶｳﾝﾄ

    xSqlHina = "Insert Into L_ﾒｰﾙF (ﾒｰﾙｱﾄﾞﾚｽ,ﾌｧｲﾙ名,企業名,営業所名,行番号,ﾒｯｾｰｼﾞ,ProgramID) " & _
               "Values ('" & agstrSendMail & "','" & agstrFileNm & "','" & agKigyoData(1, 0) & "','',"
    
    
    If aglngDenCnt <> aglngUpdCnt + aglngErrCnt And agintFmtErr = True And aglngErrCnt < 100 Then
        Call apSetErrForArray("入力伝票件数と更新伝票件数が異なります、ASPIT管理者に連絡してください")
        Call asErrorSet("システムのエラーにより処理の行われていない伝票があります。対象伝票数=" & _
            aglngDenCnt & "件 更新伝票件数=" & aglngUpdCnt & "件 未処理伝票件数=" & _
            aglngDenCnt - (aglngUpdCnt + aglngErrCnt) & "件 (" & agstrFileOld & ")")
    End If
    
    adoConn.BeginTrans
    
    'エラーなしの場合
    If aglngErrCnt = 0 Then
        xSql = xSqlHina & "0,'～検品データ更新(FTP)_結果報告～','GNP040')"
        adoConn.Execute (xSql)
        
        For xIdx3 = 0 To 1
            Select Case xIdx3
                Case 0
                    xMsgStrErr = "正常終了"
                Case 1
                    xIdx3 = 99998
                    xMsgStrErr = "データ入力件数=" & aglngDataCnt & "件 入力伝票件数=" & aglngDenCnt & "件 更新伝票件数=" & aglngUpdCnt & "件"
            End Select
            xSql = xSqlHina & xIdx3 + 1 & ",'" & xMsgStrErr & "','GNP040')"
            adoConn.Execute (xSql)
        Next
    
    Else
        xSql = xSqlHina & "0,'～検品データ更新(FTP)_異常終了～','GNP040')"
        adoConn.Execute (xSql)
        xMsgStrErr = HFieldErr1
        xSql = xSqlHina & "1,'" & xMsgStrErr & "','GNP040')"
        adoConn.Execute (xSql)
        
        apintLoopCnt = aglngErrIdx - 1
        
        'エラーメッセージ配列数分L_メールに吐き出す
        For xIdx3 = 0 To apintLoopCnt
            
            xMsgStrErr = agAryErrMsg(1, xIdx3)
            xSql = xSqlHina & xIdx3 + 2 & ",'" & xMsgStrErr & "','GNP040')"
            adoConn.Execute (xSql)
        Next
   
        xMsgStrErr = FmtErr3
        xSql = xSqlHina & apintLoopCnt + 3 & ",'" & xMsgStrErr & "','GNP040')"
        adoConn.Execute (xSql)
        
        If aglngErrCnt > 99 Then
            xMsgStrErr = "エラー件数が100件を超えましたので処理を中断しました"
            xSql = xSqlHina & apintLoopCnt + 4 & ",'" & xMsgStrErr & "','GNP040')"
            adoConn.Execute (xSql)
        End If
    
        xMsgStrErr = "データ入力件数=" & aglngDataCnt & "件 発生エラー件数=" & aglngErrCnt & "件 入力伝票件数=" & aglngDenCnt & "件 更新伝票件数=" & aglngUpdCnt & "件"
        xSql = xSqlHina & "99999,'" & xMsgStrErr & "','GNP040')"
        adoConn.Execute (xSql)
        
    End If
    
    adoConn.CommitTrans

End Sub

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

Sub asSetLogData(apstrST As String, apstrET As String)
'************************************************************************
'* 関数名　　: asSetLogData()
'* 版数　　　: 001
'* 機能概要　: ﾒｯｾｰｼﾞ作成
'* 引数　　　:
'* 戻り値　　:
'* 備考　　　:
'* 更新履歴　: 2002/11/11 Ver 001 版数を001とする  by 不老
'************************************************************************
Dim apIdx As Long
Dim apstrMail As String
Dim aplngCnt As Long

    aplngCnt = cGetArrayCount2(agstrError)
    
    Call cDaoGetData("M_ｺﾝﾄﾛｰﾙ", "ASP担当ﾒｰﾙｱﾄﾞﾚｽ", "ID=1", apstrMail)
    
    If aplngCnt <> 0 Then
        ReDim Preserve agstrLogData(6, aplngCnt + 4)
        For apIdx = 0 To UBound(agstrLogData, 2)
            agstrLogData(0, apIdx) = "GNP040"   'ﾌﾟﾛｸﾞﾗﾑID
            agstrLogData(1, apIdx) = apstrMail  'ﾒｰﾙｱﾄﾞﾚｽ
            agstrLogData(2, apIdx) = ""         'ﾌｧｲﾙ名
            agstrLogData(3, apIdx) = apIdx      '行番号
            agstrLogData(4, apIdx) = ""         '企業名
            agstrLogData(5, apIdx) = ""         '営業所名
            
            'ﾒｯｾｰｼﾞ
            Select Case apIdx
            Case 0
                agstrLogData(6, apIdx) = "～検品データ更新(FTP)_異常終了～"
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
                agstrLogData(6, apIdx) = agstrError(apIdx - 2)
            End Select
        Next
    Else
        ReDim Preserve agstrLogData(6, 3)
        For apIdx = 0 To UBound(agstrLogData, 2)
            agstrLogData(0, apIdx) = "GNP040"   'ﾌﾟﾛｸﾞﾗﾑID
            agstrLogData(1, apIdx) = apstrMail  'ﾒｰﾙｱﾄﾞﾚｽ
            agstrLogData(2, apIdx) = ""         'ﾌｧｲﾙ名
            agstrLogData(3, apIdx) = apIdx      '行番号
            agstrLogData(4, apIdx) = ""         '企業名
            agstrLogData(5, apIdx) = ""         '営業所名
            'ﾒｯｾｰｼﾞ
            Select Case apIdx
            Case 0
                agstrLogData(6, apIdx) = "～検品データ更新(FTP)_結果報告～"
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

    ReDim Preserve agAryErrMsg(1, aglngErrIdx)
    aglngErrIdx = aglngErrIdx + 1     'エラー件数カウント
    '行番号
    agAryErrMsg(0, aglngErrIdx - 1) = aglngErrIdx
    'メッセージ
    agAryErrMsg(1, aglngErrIdx - 1) = apMsgStr
    agintErrDenpyoFlg = 1
    
End Function

Sub asErrorSet(ByRef apstrMsg As Variant)
'********************************************************************************
'*  関数名　　: asErrorSet
'*  版数　　　: 001
'*  機能概要　: ｴﾗｰﾒｯｾｰｼﾞｾｯﾄ
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2001/06/19 Ver 001 版数を001とする  by 山村
'********************************************************************************
Dim aplngIdx As Long
    aplngIdx = cGetArrayCount2(agstrError)
    ReDim Preserve agstrError(aplngIdx)
    apstrMsg = cfKanaWide(Replace(apstrMsg, "'", ""))
    agstrError(aplngIdx) = apstrMsg
    
End Sub

'時間ﾌｫｰﾏｯﾄチェック
Function IsTime(xTime As String)
    
    IsTime = False
    
    If 0 > CInt(Left(xTime, 2)) Or 23 < CInt(Left(xTime, 2)) Then Exit Function
    If 0 > CInt(Mid(xTime, 3, 2)) Or 59 < CInt(Mid(xTime, 3, 2)) Then Exit Function
    If 0 > CInt(Right(xTime, 2)) Or 59 < CInt(Right(xTime, 2)) Then Exit Function
    
    IsTime = True
    
End Function

Private Function afBackDat(apFileNM As String) As Boolean
'********************************************************************************
'*  関数名　　: Private Function afBackDat() As Boolean
'*  版数　　　: 001
'*  機能概要　: DATファイルのバックアップ
'*  引数　　　: apFileNM:ファイル名
'*  戻り値　　: True:エラーなし        false:エラー有り
'*  備考　　　:
'*  更新履歴　: 2002/11/14 Ver 001 版数を001とする  by 不老
'********************************************************************************
On Error GoTo ErrorHandler

Dim xFile As String
    
    afBackDat = False

    'ファイルの移動と名前の変更
    xFile = agBackPath & Format(Now(), "yyyymmddhhnnss") & apFileNM
    Name agRecvPath & apFileNM As xFile
    
    afBackDat = True
    
    Exit Function

ErrorHandler:
    
    dbErrDescription = Replace(Err.Description, "'", "")
    On Error GoTo 0
    
End Function

Function afDeleteWTaxCalcDenpyoUnit(ByVal vCreateDateTime As String, ByVal vAspitID As String)
'*******************************************************************************
'*  関数名    : Function afDeleteWTaxCalcDenpyoUnit
'*  処理概要  : [W_消費税計算_伝票単位HF],[W_消費税計算_伝票単位MF]の事前削除
'*  引数      : vCreateDateTime  : 作成日時
'*            : vAspitID         : AspitID
'*  戻り値    : True:正常 False:異常
'*  更新履歴  : 2019/06/21 Ver 19.6.21 No.18_015 軽減税率対応(s-57) - ②受発注：入力機能 by 松尾み
'*******************************************************************************
    Dim xSql As String
    
    afDeleteWTaxCalcDenpyoUnit = False
    
    '[W_消費税計算_伝票単位HF]の事前削除を行う
    xSql = " DELETE FROM [W_消費税計算_伝票単位HF] "
    xSql = xSql & " WHERE [作成日時] = '" & vCreateDateTime & "'"
    xSql = xSql & "   AND  [AspitID] = '" & vAspitID & "'"

    If cAdoExecSql(xSql, False) = False Then
        ' 異常発生
        dbErrDescription = Replace(dbErrDescription, "'", "")
        Call csPutLog("afDeleteWTaxCalcDenpyoUnit", "[W_消費税計算_伝票単位HF] 事前削除時エラー : " & dbErrDescription & " : " & xSql, "Err_gnp040")
        GoTo Error_Handler
    End If

    '[W_消費税計算_伝票単位MF]の事前削除を行う
    xSql = " DELETE FROM [W_消費税計算_伝票単位MF] "
    xSql = xSql & " WHERE [作成日時] = '" & vCreateDateTime & "'"
    xSql = xSql & "   AND  [AspitID] = '" & vAspitID & "'"

    If cAdoExecSql(xSql, False) = False Then
        ' 異常発生
        dbErrDescription = Replace(dbErrDescription, "'", "")
        Call csPutLog("afDeleteWTaxCalcDenpyoUnit", "[W_消費税計算_伝票単位MF] 事前削除時エラー : " & dbErrDescription & " : " & xSql, "Err_gnp040")
        GoTo Error_Handler
    End If
    
    afDeleteWTaxCalcDenpyoUnit = True
    Exit Function

Error_Handler:
    Call asErrorSet(dbErrDescription & "(" & agstrFileOld & ")")
    Call csPutLog("afDeleteWTaxCalcDenpyoUnit", "異常終了", "Err_gnp040")
End Function


Function afCreateWTaxCalcDenpyoUnitHF(ByVal vCreateDateTime As String, ByVal vAspitID As String)
'*******************************************************************************
'*  関数名    : Function afCreateWTaxCalcDenpyoUnitHF
'*  処理概要  : [W_消費税計算_伝票単位HF]を作成
'*  引数      : vCreateDateTime  : 作成日時
'*            : vAspitID         : AspitID
'*  戻り値    : True:正常 False:異常
'*  更新履歴  : 2019/06/21 Ver 19.6.21 No.18_015 軽減税率対応(s-57) - ②受発注：入力機能 by 松尾み
'*******************************************************************************
    Dim xSql As String
    Dim xYm As String '年月
    Dim xTblTmp() As String
    Dim xOldTaxRateFlag '旧税率ﾌﾗｸﾞ
    Dim xRet As Boolean
    
    afCreateWTaxCalcDenpyoUnitHF = False
    
    If agstrStartReducedTaxRate <= apSShiirebi And apDenpyoKbn = 1 Then
        xYm = Mid(apSShiirebi, 1, 7)
    Else
        xYm = ""
    End If
        
    xSql = ""
    xSql = xSql & " INSERT INTO [W_消費税計算_伝票単位HF] ( "
    xSql = xSql & "     [作成日時] "
    xSql = xSql & "   , [AspitID] "
    xSql = xSql & "   , [IN_伝票種類区分] "
    xSql = xSql & "   , [IN_企業CD] "
    xSql = xSql & "   , [IN_企業伝票番号] "
    xSql = xSql & "   , [IN_店舗CD] "
    xSql = xSql & "   , [IN_仕入先CD] "
    xSql = xSql & "   , [IN_仕入先営業所CD] "
    xSql = xSql & "   , [IN_基準日] "
    xSql = xSql & "   , [IN_伝票区分] "
    xSql = xSql & "   , [IN_返品元年月] "
    xSql = xSql & "   , [IN_旧税率フラグ] "
    xSql = xSql & "   , [IN_M企業仕入先_締日] "
    xSql = xSql & "   , [IN_M企業仕入先_消費税端数桁数] "
    xSql = xSql & "   , [IN_M企業仕入先_消費税端数処理区分] "
    xSql = xSql & "   , [IN_M企業仕入先_合計端数桁数] "
    xSql = xSql & "   , [IN_M企業仕入先_合計端数処理区分] "
    xSql = xSql & "   , [IN_M企業仕入先_消費税計算方法切替月度] "
    xSql = xSql & "   , [IN_M企業仕入先_消費税計算方法区分] "
    xSql = xSql & " ) "
    xSql = xSql & " SELECT "
    xSql = xSql & "     '" & vCreateDateTime & "'   AS [作成日時] "
    xSql = xSql & "   , '" & vAspitID & "'          AS [AspitID] "
    xSql = xSql & "   , 3                           AS [IN_伝票種類区分] "
    xSql = xSql & "   , " & apKigyoCd & "           AS [IN_企業CD] "
    xSql = xSql & "   , " & apDenpyoNo & "          AS [IN_企業伝票番号] "
    xSql = xSql & "   , " & apTenpoCd & "           AS [IN_店舗CD] "
    xSql = xSql & "   , " & apSKigyoCd & "          AS [IN_仕入先CD] "
    xSql = xSql & "   , " & apSKigyoEigyoCd & "     AS [IN_仕入先営業所CD] "
    xSql = xSql & "   , '" & apSShiirebi & "'       AS [IN_基準日] "
    xSql = xSql & "   , " & apDenpyoKbn & "         AS [IN_伝票区分] "
    xSql = xSql & "   , '" & xYm & "'               AS [IN_返品元年月] "
    xSql = xSql & "   , ISNULL("
    xSql = xSql & "             ( SELECT 旧税率ﾌﾗｸﾞ"
    xSql = xSql & "                 FROM S_仕入伝票HF WITH(NOLOCK)"
    xSql = xSql & "                WHERE 企業CD = " & apKigyoCd
    xSql = xSql & "                  AND 企業伝票番号 = " & apDenpyoNo
    xSql = xSql & "             )"
    xSql = xSql & "     ,0)                                    AS [IN_旧税率フラグ]"
    xSql = xSql & "   , [M_企業仕入先].[締日]                   AS [IN_M企業仕入先_締日] "
    xSql = xSql & "   , [M_企業仕入先].[消費税端数桁数]         AS [IN_M企業仕入先_消費税端数桁数] "
    xSql = xSql & "   , [M_企業仕入先].[消費税端数処理区分]     AS [IN_M企業仕入先_消費税端数処理区分] "
    xSql = xSql & "   , [M_企業仕入先].[合計端数桁数]           AS [IN_M企業仕入先_合計端数桁数] "
    xSql = xSql & "   , [M_企業仕入先].[合計端数処理区分]       AS [IN_M企業仕入先_合計端数処理区分] "
    xSql = xSql & "   , [M_企業仕入先].[消費税計算方法切替月度] AS [IN_M企業仕入先_消費税計算方法切替月度] "
    xSql = xSql & "   , [M_企業仕入先].[消費税計算方法区分]     AS [IN_M企業仕入先_消費税計算方法区分] "
    xSql = xSql & "  FROM M_企業仕入先 WITH(NOLOCK) "
    xSql = xSql & " WHERE M_企業仕入先.企業CD   = " & apKigyoCd
    xSql = xSql & "   AND M_企業仕入先.仕入先CD = " & apSKigyoCd

    If cAdoExecSql(xSql, False) = False Then
        ' 異常発生
        dbErrDescription = Replace(dbErrDescription, "'", "")
        Call csPutLog("afCreateWTaxCalcDenpyoUnitHF", "[W_消費税計算_伝票単位HF] 作成時エラー : " & dbErrDescription & " : " & xSql, "Err_gnp040")
        GoTo Error_Handler
    End If

    afCreateWTaxCalcDenpyoUnitHF = True
    Exit Function

Error_Handler:
    Call asErrorSet(dbErrDescription & "(" & agstrFileOld & ")")
    Call csPutLog("afCreateWTaxCalcDenpyoUnitHF", "異常終了", "Err_gnp040")
End Function


Function afCreateWTaxCalcDenpyoUnitMF(ByVal vCreateDateTime As String, ByVal vAspitID As String)
'*******************************************************************************
'*  関数名    : Function afCreateWTaxCalcDenpyoUnitMF
'*  処理概要  : [W_消費税計算_伝票単位MF]を作成
'*  引数      : vCreateDateTime  : 作成日時
'*            : vAspitID         : AspitID
'*  戻り値    : True:正常 False:異常
'*  更新履歴  : 2019/06/21 Ver 19.6.21 No.18_015 軽減税率対応(s-57) - ②受発注：入力機能 by 松尾み
'*******************************************************************************
    Dim xSql As String
    
    afCreateWTaxCalcDenpyoUnitMF = False

    xSql = ""
    xSql = xSql & " INSERT INTO [W_消費税計算_伝票単位MF] ( "
    xSql = xSql & "     [作成日時] "
    xSql = xSql & "   , [AspitID] "
    xSql = xSql & "   , [IN_伝票種類区分] "
    xSql = xSql & "   , [IN_企業CD] "
    xSql = xSql & "   , [IN_企業伝票番号] "
    xSql = xSql & "   , [IN_行番号] "
    xSql = xSql & "   , [IN_企業食材CD] "
    xSql = xSql & "   , [IN_業者食材CD] "
    xSql = xSql & "   , [IN_仕入数量] "
    xSql = xSql & "   , [IN_店舗単価] "
    xSql = xSql & "   , [IN_単価] "
    xSql = xSql & "   , [IN_消費税区分] "
    xSql = xSql & "   , [IN_消費税率区分] "
    xSql = xSql & " ) "
    
    xSql = xSql & " VALUES( "
    xSql = xSql & "     '" & vCreateDateTime & "'"
    xSql = xSql & "   , '" & vAspitID & "'"
    xSql = xSql & "   , 3"  '3:仕入伝票
    xSql = xSql & "   , " & apKigyoCd
    xSql = xSql & "   , " & apMDenpyoNo
    xSql = xSql & "   , " & apMGyoNo
    xSql = xSql & "   , '" & apMKigyoSyohinCd & "'"
    xSql = xSql & "   , '" & apMShiireSyohinCd & "'"
    xSql = xSql & "   , " & apMSuryo
    xSql = xSql & "   , " & agTTanka
    xSql = xSql & "   , " & apMGentanka
    xSql = xSql & "   , " & agintZeiKbn
    xSql = xSql & "   , " & agintZeiRituKbn
    xSql = xSql & "   ) "
    

    If cAdoExecSql(xSql, False) = False Then
        ' 異常発生
        dbErrDescription = Replace(dbErrDescription, "'", "")
        Call csPutLog("afCreateWTaxCalcDenpyoUnitMF", "[W_消費税計算_伝票単位MF] 作成時エラー : " & dbErrDescription & " : " & xSql, "Err_gnp040")
        GoTo Error_Handler
    End If

    afCreateWTaxCalcDenpyoUnitMF = True
    Exit Function

Error_Handler:
    Call asErrorSet(dbErrDescription & "(" & agstrFileOld & ")")
    Call csPutLog("afCreateWTaxCalcDenpyoUnitMF", "異常終了", "Err_gnp040")
End Function

Function afExecutePWTaxCalcDenpyoUnit(ByVal vCreateDateTime As String, ByVal vAspitID As String) As Boolean
'*******************************************************************************
'* 関数名    : Function afExecutePWTaxCalcDenpyoUnit
'* 処理概要  : ﾌﾟﾛｼｰｼﾞｬ[PW_消費税計算_伝票単位]を起動
'* 引数      : vCreateDateTime  : 作成日時
'*           : vAspitID         : AspitID
'* 戻り値    : True:正常 False:異常
'* 更新履歴  : 2019/06/21 Ver 19.6.21 No.18_015 軽減税率対応(s-57) - ②受発注：入力機能 by 松尾み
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
    Call asErrorSet(dbErrDescription & "(" & agstrFileOld & ")")
    Call csPutLog("afExecuteProcedure", "異常終了 : " & Err.Description, "Err_gnp040")
End Function

Function afCreateWIsanCheckTaishoDenpyo(ByVal vCreateDateTime As String, ByVal vAspitID As String)
'*******************************************************************************
'* 関数名    : Function afCreateWIsanCheckTaishoDenpyo
'* 処理概要  : [W_違算チェック_対象伝票]を作成
'* 引数      : vCreateDateTime  : 作成日時
'*           : vAspitID         : AspitID
'* 戻り値    : True:正常 False:異常
'* 更新履歴  : 2019/06/21 Ver 19.6.21 No.18_015 軽減税率対応(s-57) - ②受発注：入力機能 by 松尾み
'*******************************************************************************
    Dim xSql As String
    Dim xIdx As Long
    
    afCreateWIsanCheckTaishoDenpyo = False
    
    xSql = ""
    xSql = xSql & " INSERT INTO [W_違算チェック_対象伝票] ( "
    xSql = xSql & "     [作成日時] "
    xSql = xSql & "   , [AspitID] "
    xSql = xSql & "   , [企業CD] "
    xSql = xSql & "   , [企業伝票番号] "
    xSql = xSql & " ) "
    xSql = xSql & " VALUES( "
    xSql = xSql & "     '" & vCreateDateTime & "'"
    xSql = xSql & "   , '" & vAspitID & "'"
    xSql = xSql & "   , " & apKigyoCd
    xSql = xSql & "   , " & apDenpyoNo
    xSql = xSql & " ) "

    If cAdoExecSql(xSql, False) = False Then
        ' 異常発生
        dbErrDescription = Replace(dbErrDescription, "'", "")
        Call csPutLog("afCreateWIsanCheckTaishoDenpyo", "[W_違算チェック_対象伝票] 作成時エラー : " & dbErrDescription & " : " & xSql, "Err_gnp040")
        GoTo Error_Handler
    End If

    afCreateWIsanCheckTaishoDenpyo = True
    Exit Function

Error_Handler:
    Call asErrorSet(dbErrDescription & "(" & agstrFileOld & ")")
    Call csPutLog("afCreateWIsanCheckTaishoDenpyo", "異常終了", "Err_gnp040")
End Function

Function afExecutePWIsanCheckMultiDenpyo(ByVal vCreateDateTime As String, ByVal vAspitID As String) As Boolean
'*******************************************************************************
'* 関数名    : Function afExecutePWIsanCheckMultiDenpyo
'* 処理概要  : ﾌﾟﾛｼｰｼﾞｬ[PW_違算チェック_複数伝票]を起動
'* 引数      : vCreateDateTime  : 作成日時
'*           : vAspitID         : AspitID
'* 戻り値    : True:正常 False:異常
'* 更新履歴  : 2019/06/21 Ver 19.6.21 No.18_015 軽減税率対応(s-57) - ②受発注：入力機能 by 松尾み
'*******************************************************************************
Dim xObjCommand As Variant 'ｺﾏﾝﾄﾞ
Dim xErrCd      As Integer 'ｴﾗｰCD

On Error GoTo Error_Handler

    afExecutePWIsanCheckMultiDenpyo = False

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
        .CommandText = "PW_違算チェック_複数伝票"
        'ﾊﾟﾗﾒｰﾀ設定
        .Parameters.Append .CreateParameter("Return_Value", adInteger, 4)                   '結果戻り値
        .Parameters.Append .CreateParameter("varAspitId", adVarChar, adParamInput, 60, vAspitID)     'AspitID
        .Parameters.Append .CreateParameter("varCreateDateTime", adVarChar, adParamInput, 26, vCreateDateTime)  '作成日時
        
        '実行
        .Execute
    End With
        
    'ｴﾗｰｺｰﾄﾞｾｯﾄ
    xErrCd = xObjCommand.Parameters("Return_Value").Value

    'ｴﾗｰﾁｪｯｸ
    If xErrCd <> 0 Then
        Call csPutLog("afExecutePWIsanCheckMultiDenpyo", "ﾌﾟﾛｼｰｼﾞｬ[PW_違算チェック_複数伝票]の起動に失敗しました【作成日時】:" & vCreateDateTime & "【AspitID】:" & vAspitID, "Err_gnp040")
        Exit Function
    End If

    afExecutePWIsanCheckMultiDenpyo = True
    
    Exit Function

Error_Handler:
    Call asErrorSet(dbErrDescription & "(" & agstrFileOld & ")")
    Call csPutLog("afExecutePWIsanCheckMultiDenpyo", "異常終了 : " & Err.Description, "Err_gnp040")
End Function
