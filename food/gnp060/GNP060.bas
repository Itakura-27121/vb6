Attribute VB_Name = "gnp060"
'************************************************************************
'   プログラム名 ：買掛締処理(GNP060)
'   更新履歴 ： 2003/05/06 rev 3.5.6 仕入金額をセットするように修正 by 山村
'*  更新履歴　: 2003/06/27 Ver 3.6.27 複数企業対応  by 藤田
'*            : Rev 19.6.12  No.18_015 軽減税率対応(s-57) - ④トーホー連携機能 by 松尾み
'*            : Rev 23.7.24  V2A9-488 トーホー様買掛システム（1次フェーズ）（s-1190） by 山下
'*            : Rev.23.12.12 V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 鈴木
'************************************************************************
Option Explicit
Option Base 0

Private agAryFileNm() As String             'ファイル名格納配列
Private agintFileCnt As Long                'ファイル数

Private agAryErrMsg() As String             'エラーメッセージ用配列
Private aglngErrIdx As Long                 'エラーメッセージ件数

Private agCtrlData() As String              'M_ｺﾝﾄﾛｰﾙデータ
Private agKigyoData() As String             'M_企業データ
Private agShiireData() As String            'M_企業仕入先データ

Private agIdx As Long                       'カウンタ
Private agIniApriceComcd As String          'APRICE:CD(INI)
Private agIniApricePath As String           'APRICE:PATH(INI)
Private agIniApriceMail As String           'APRICE:MAIL(INI)
Private agstrStartTime As String            '起動時間
Private agstrEndTime As String              '終了時間
Private agRecvPath As String                '買掛締データパス名(受信用)
Private agBackPath As String                '買掛締データパス名(バックアップ用)
Private aglngDataCnt As Long                'データ入力件数
Private aglngErrCnt As Long                 '発生エラー件数
Private aglngDenCnt As Long                 '入力伝票件数
Private aglngUpdCnt As Long                 '更新伝票件数
Private aglngSyoriCnt As Long               '処理件数
Private aglngShiireCnt As Long              '企業仕入先件数

Private agstrFileNm As String               'ファイル名
Private agstrFilePath As String             'ファイルのパス
Private agFreefile As Integer               'ファイル番号
Private agstrDataStrAry() As String         'データ格納配列
Private agintFmtErr As Boolean              'フォーマットエラー

Private apSKigyoCd As Variant               '仕入先企業CD
Private apKaikakeYMD As Variant             '買掛締年月日
Private Declare Function GetCurrentProcessId Lib "kernel32" () As Long 'ﾌﾟﾛｾｽID

Private agLogFlg                    As String   'ﾛｸﾞ出力判断ﾌﾗｸﾞ

Sub Main()
'************************************************************************
'*  関数名　　: Sub Main()
'*  版数　　　: 001
'*  機能概要　: 買掛締処理
'*  引数　　  : なし
'*  戻り値　  : なし
'*  備考　　  :
'*  更新履歴  : 2002/11/18 Ver 001 版数を001とする  by 不老
'*            : Rev 19.6.12 No.18_015 軽減税率対応(s-57) - ④トーホー連携機能 by 松尾み
'*            : Rev 23.7.24 M_FTP企業管理_新の企業を追加取得 by 山下
'************************************************************************
Dim xIdx As Long
Dim xIdx2 As Long
Dim xRet As Boolean
Dim xRow As Integer         'ﾚｺｰﾄﾞ件数
Dim xTemp() As String         'データ格納配列
Dim xResult As Integer      '検索結果
Dim apstrStartTime As String
Dim apstrEndTime As String
Dim apstrTempFolda As String            'ﾌｫﾙﾀﾞﾁｪｯｸ用
Dim apstrTempSiiresaki As Currency      'ﾌｫﾙﾀﾞﾁｪｯｸ用

    '初期化
    Erase agstrLogData
    Erase agstrError
    
    'ログ出力フラグ取得
    agLogFlg = Trim(INIGetSettingString("LOG", "GNP060", CurDir & "\CONST.INI"))
    If agLogFlg = "" Then agLogFlg = "0"
    'APRICE:CD/PATH(INI)取得
'    agIniApriceComcd = Trim(INIGetSettingString("APRICE", "COMCD", CurDir & "\CONST.INI"))
'    agIniApriceComcd = Format(agIniApriceComcd, "00000000")
'    agIniApricePath = Trim(INIGetSettingString("APRICE", "PATH", CurDir & "\CONST.INI"))

    'ﾃﾞｰﾀﾍﾞｰｽ接続
    If Not (cfConnectDatabase) Then Exit Sub

    Call asErrorLog_text(0, "企業CD:" & agIniApriceComcd, "Err_Gnp060")

    'M_FTP企業管理、M_FTP企業管理_新情報取得
    dbSQL = "SELECT 企業CD,FTPﾊﾟｽ,ﾒｰﾙｱﾄﾞﾚｽ " & _
            "FROM M_FTP企業管理 " & _
            "UNION " & _
            "SELECT 企業CD,FTPﾊﾟｽ,ﾒｰﾙｱﾄﾞﾚｽ " & _
            "FROM M_FTP企業管理_新 "
    xResult = cDaoSel2Mem(dbSQL, xTemp())      'ﾃﾞｰﾀ取得（戻り値ｾｯﾄ）
    xRow = cGetArrayCount(xTemp)
        
    For xIdx2 = 0 To xRow - 1
    
        agIniApriceComcd = xTemp(0, xIdx2)      '企業CD
        agIniApricePath = xTemp(1, xIdx2)       'FTPパス
        agIniApriceMail = xTemp(2, xIdx2)       'メールアドレス
        '起動時間取得
        
        agstrStartTime = Format(Now, "yyyy/mm/dd hh:nn:ss")
        
        'M_ｺﾝﾄﾛｰﾙ情報取得
        dbSQL = "SELECT ﾃﾞｰﾀ受信ﾌｧｲﾙﾊﾟｽ, ASP担当ﾒｰﾙｱﾄﾞﾚｽ " & _
                "FROM M_ｺﾝﾄﾛｰﾙ WHERE ID = 1"
        If cDaoSel2Mem(dbSQL, agCtrlData()) <> SQL_SUCCESS Then
            agstrEndTime = Format(Now, "yyyy/mm/dd hh:nn:ss")
            dbErrDescription = "コントロールマスタが設定されていません"
            Call asErrorSet(dbErrDescription)
            Call csInsBatchLog("GNP060", agstrStartTime, agstrEndTime, CStr(dbErrDescription))
            Call asSetLogData(agstrStartTime, agstrEndTime)
            Call csLMailSet(agstrLogData())
            Call cfCloseDatabase
            Exit Sub
        End If
        cSetYenMark (agCtrlData(0, 0))
        agRecvPath = agCtrlData(0, 0) & agIniApricePath & "\"
        agBackPath = agRecvPath & "BACK\"
        
        'M_企業情報取得
        dbSQL = "SELECT  ASP担当窓口ﾒｰﾙｱﾄﾞﾚｽ, 企業略称 " & _
                "FROM M_企業 WHERE 企業CD = " & CLng(agIniApriceComcd)
        If cDaoSel2Mem(dbSQL, agKigyoData()) <> SQL_SUCCESS Then
            agstrEndTime = Format(Now, "yyyy/mm/dd hh:nn:ss")
            dbErrDescription = "企業マスタが設定されていません"
            Call asErrorSet(dbErrDescription)
            Call csInsBatchLog("GNP060", agstrStartTime, agstrEndTime, CStr(dbErrDescription))
            Call asSetLogData(agstrStartTime, agstrEndTime)
            Call csLMailSet(agstrLogData())
            Call cfCloseDatabase
            Exit Sub
        End If
            
        'ファイル名取得
        If afFilesToArray(agRecvPath, False, False, agAryFileNm()) = False Then
            agstrEndTime = Format(Now, "yyyy/mm/dd hh:nn:ss")
            dbErrDescription = "フォルダ「" & agRecvPath & "」が存在しません"
            Call asErrorSet(dbErrDescription)
            Call csInsBatchLog("GNP060", agstrStartTime, agstrEndTime, CStr(dbErrDescription))
            Call asSetLogData(agstrStartTime, agstrEndTime)
            Call csLMailSet(agstrLogData())
            Call cfCloseDatabase
            Exit Sub
        End If
            
        '買掛締処理(フォルダに存在するファイル数分)
        If agintFileCnt > 0 Then
            For xIdx = 0 To UBound(agAryFileNm(), 1)
                
                '買掛締データファイル(ftpkaikake***.dat)データ取得
                If afGetDat(xIdx) = True Then
                
                    'チェック・登録処理
                    Call afChkAndIns
                    
                    '終了処理
                    Call apEndTreatment
                
                    '買掛締データ名称変更・移動
                    If Dir(agBackPath, vbDirectory) = "" Then
                        MkDir agBackPath
                    End If
                    If afBackDat(agAryFileNm(xIdx)) = False Then
                        agstrEndTime = Format(Now, "yyyy/mm/dd hh:nn:ss")
                        dbErrDescription = agAryFileNm(xIdx) & "のバックアップに失敗しました"
                        Call asErrorSet(dbErrDescription)
                        Call csInsBatchLog("GNP060", agstrStartTime, agstrEndTime, CStr(dbErrDescription))
                        Call asSetLogData(agstrStartTime, agstrEndTime)
                        Call csLMailSet(agstrLogData())
                        Call cfCloseDatabase
                        Exit Sub
                    End If
                End If
            Next xIdx
        End If
    Next
    
    '終了ログ出力
    agstrEndTime = Format(Now, "yyyy/mm/dd hh:nn:ss")
    Call csInsBatchLog("GNP060", agstrStartTime, agstrEndTime, "正常終了")
    Call asSetLogData(agstrStartTime, agstrEndTime)
    Call csLMailSet(agstrLogData())
    
    'データベース接続解除
    Call cfCloseDatabase
    
    Exit Sub

Main_End:
    
    '終了ログ出力
    If dbErrDescription = "" Then
        dbErrDescription = Err.Description
        Call asErrorSet(dbErrDescription)
    End If
    agstrEndTime = Format(Now, "yyyy/mm/dd hh:nn:ss")
    Call csInsBatchLog("GNP060", agstrStartTime, agstrEndTime, CStr(dbErrDescription))
    Call asSetLogData(agstrStartTime, agstrEndTime)
    Call csLMailSet(agstrLogData())
    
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
'*  更新履歴　: 2002/11/18 Ver 001 版数を001とする  by 不老
'**************************************************************************************************
  
Dim apstrTempFile As String     'File名
Dim lngAttr As Long             'オプションフラグ
Dim apstrTempDir As String      'フォルダのパス
Dim FSO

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
      'ファイル名が存在し、かつ頭6文字が"ftpkaikake"か"FTPKAIKAKE"のファイルを検索
      If (apstrTempFile <> "" And Left(apstrTempFile, 10) = "ftpkaikake") Or (apstrTempFile <> "" And Left(apstrTempFile, 10) = "FTPKAIKAKE") Then
        ' 配列を拡張し、ファイル名を配列にセット
        ReDim Preserve astrIn(agintFileCnt)
        astrIn(agintFileCnt) = apstrTempFile
        agintFileCnt = agintFileCnt + 1
      End If
      '次のファイルを検索
      apstrTempFile = Dir
    Loop
    
    afFilesToArray = True
    
End Function

Private Function afGetDat(apintIdx As Long) As Boolean
'************************************************************************
'*  関数名　　: Private Function afGetDat() As Boolean
'*  版数　　　: 001
'*  機能概要　: 買掛締データファイル(ftpkaikake***.dat)データ取得
'*  引数　　　: apintIdx:配列添え字
'*  戻り値　　: True:成功        false:失敗
'*  備考　　　:
'*  更新履歴　: 2002/11/18 Ver 001 版数を001とする  by 不老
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
    aglngErrIdx = 0
    
    'ファイルのオープン
    agstrFileNm = agAryFileNm(apintIdx)
    agstrFilePath = agRecvPath & agstrFileNm
    
    'ＦＴＰ送信済みチェック
    If Not (reName(agstrFilePath)) Then
        Call asErrorLog_text(0, "買掛締:" & Format(Now, "yyyy/mm/dd hh:nn:ss") & "(" & agstrFilePath & ")", "ftpchk")
        Exit Function
    End If
    
    'ファイルオープン
    agFreefile = FreeFile
    Open agstrFilePath For Input As agFreefile
    
    'ファイルの終端までループを繰り返す
    Do While Not EOF(agFreefile)
        ReDim Preserve agstrDataStrAry(aglngDataCnt)
        Input #agFreefile, agstrDataStrAry(aglngDataCnt)
        If Left(agstrDataStrAry(aglngDataCnt), 3) = "C01" Then
            aglngDenCnt = aglngDenCnt + 1 '入力伝票件数
        End If
        aglngDataCnt = aglngDataCnt + 1
    Loop
    aglngDataCnt = aglngDataCnt - 2 'データ入力件数
    
    'ファイルクローズ
    Close agFreefile
    
    afGetDat = True
    
    Exit Function

Err_Handler:

    dbErrNumber = Err.Number
    dbErrDescription = Err.Description
    On Error GoTo 0
    Call asErrorSet(dbErrDescription & "(" & agstrFileNm & ")")

End Function

Private Function afChkAndIns() As Boolean
'************************************************************************
'*  関数名　　: Private Function afChkAndIns() As Boolean
'*  版数　　　: 001
'*  機能概要　: チェック・登録処理
'*  引数　　　: なし
'*  戻り値　　: True:成功        false:失敗
'*  備考　　　:
'*  更新履歴　: 2002/11/18 Ver 001 版数を001とする  by 不老
'************************************************************************
Dim apintIdx As Integer         'ｶｳﾝﾀ
Dim xFlg As Boolean             'ﾌﾗｸﾞ
Dim aplngCnt As Long

On Error Resume Next

    '初期化
    afChkAndIns = False
    aplngCnt = cGetArrayCount2(agstrDataStrAry)
    agintFmtErr = True
    aglngSyoriCnt = 0
    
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
    
    '買掛チェック
    For apintIdx = 1 To aplngCnt - 2
        
        'データ入力件数
        aglngSyoriCnt = aglngSyoriCnt + 1
        
        'レコード区分・データ種別チェック
        If Left(agstrDataStrAry(apintIdx), 3) = "C01" Then
            
            '買掛締データチェック
            xFlg = afChkDat(apintIdx)
            If xFlg = True Then
                'データ登録
                xFlg = afInsData
                If xFlg = False Then
                    Call apSetErrForArray(aglngSyoriCnt & FmtErr4)
                    aglngErrCnt = aglngErrCnt + 1
                    Exit Function
                End If
            Else
                aglngErrCnt = aglngErrCnt + 1
            End If
        Else
            
            'エラーメッセージを配列に格納後,次のファイルへ
            Call apSetErrForArray(aglngSyoriCnt & FmtErr2)
            agintFmtErr = False
            aglngErrCnt = aglngErrCnt + 1
            Exit Function
        End If
    Next
    
    afChkAndIns = True
    
End Function

Private Function FtpChkHF(apintIdx As Integer) As Boolean
'************************************************************************
'*  関数名　　: FtpChkHF(apintIdx As Integer) As Boolean
'*  版数　　　: 001
'*  機能概要　: ヘッダーファイルチェック
'*  引数　　　: apintIdx:配列添え字
'*  戻り値　　: True:エラーなし        false:エラー有り
'*  備考　　　:
'*  更新履歴　: 2002/11/18 Ver 001 版数を001とする  by 不老
'************************************************************************
Dim wDate As String

On Error GoTo ErrorHandler
    
    '初期値
    FtpChkHF = False

    'レコード区分／データ種別
    If Left(agstrDataStrAry(apintIdx), 3) <> "F00" Then
        Call apSetErrForArray("ヘッダーファイルフォーマットエラー")
        Exit Function
    End If

    'データ処理日付
    If IsNumeric(Mid(agstrDataStrAry(apintIdx), 4, 8)) = False Then
        Call apSetErrForArray("ヘッダーファイル 『データ処理日付』数値エラー")
        Exit Function
    Else
        If CCur(Mid(agstrDataStrAry(apintIdx), 4, 8)) <> 0 Then
            wDate = Mid(agstrDataStrAry(apintIdx), 4, 4) & "/" & Mid(agstrDataStrAry(apintIdx), 8, 2) & "/" & Mid(agstrDataStrAry(apintIdx), 10, 2)
            If IsDate(wDate) = False Then
                Call apSetErrForArray("ヘッダーファイル 『データ処理日付』フォーマットエラー")
                Exit Function
            End If
        End If
    End If
    
    'データ処理時間
    If IsNumeric(Mid(agstrDataStrAry(apintIdx), 12, 6)) = False Then
        Call apSetErrForArray("ヘッダーファイル 『データ処理時間』数値エラー")
        Exit Function
    Else
        If IsTime(CStr(Mid(agstrDataStrAry(apintIdx), 12, 6))) = False Then
            Call apSetErrForArray("ヘッダーファイル 『データ処理時間』フォーマットエラー")
            Exit Function
        End If
    End If
    
    '企業CD
    If IsNumeric(Mid(agstrDataStrAry(apintIdx), 18, 8)) = False Then
        Call apSetErrForArray("ヘッダーファイル 『企業コード』" & FieldErr2)
        Exit Function
    Else
        If CCur(Mid(agstrDataStrAry(apintIdx), 18, 8)) <= 0 Then
            Call apSetErrForArray("ヘッダーファイル 『企業コード』" & FieldErr3)
            Exit Function
        End If
    End If
'    If Mid(agstrDataStrAry(apintIdx), 18, 8) <> agIniApriceComcd Then
'        Call apSetErrForArray("ヘッダーファイル 『企業コード』" & FieldErr2)
'        Exit Function
'    End If
    
    'レコード件数
    If IsNumeric(Mid(agstrDataStrAry(apintIdx), 26, 6)) = False Then
        Call apSetErrForArray("ヘッダーファイル 『レコード件数』数値エラー")
        Exit Function
    End If
    
    FtpChkHF = True
    Exit Function

ErrorHandler:
    
    Call apSetErrForArray("ヘッダーファイル チェックエラー")

End Function

Private Function FtpChkEF(apintIdx As Integer) As Boolean
'************************************************************************
'*  関数名　　: FtpChkEF(apintIdx As Integer) As Boolean
'*  版数　　　: 001
'*  機能概要　: フッターファイルチェック
'*  引数　　　: apintIdx:配列添え字
'*  戻り値　　: True:エラーなし        false:エラー有り
'*  備考　　　:
'*  更新履歴　: 2002/11/18 Ver 001 版数を001とする  by 不老
'************************************************************************
Dim wDate As String

On Error GoTo ErrorHandler

    '初期値
    FtpChkEF = False
    
    'レコード区分／データ種別
    If Left(agstrDataStrAry(apintIdx), 3) <> "E00" Then
        Call apSetErrForArray("フッターファイルフォーマットエラー")
        Exit Function
    End If

    'データ処理日付
    If IsNumeric(Mid(agstrDataStrAry(apintIdx), 4, 8)) = False Then
        Call apSetErrForArray("フッターファイル 『データ処理日付』数値エラー")
        Exit Function
    Else
        If CCur(Mid(agstrDataStrAry(apintIdx), 4, 8)) <> 0 Then
            wDate = Mid(agstrDataStrAry(apintIdx), 4, 4) & "/" & Mid(agstrDataStrAry(apintIdx), 8, 2) & "/" & Mid(agstrDataStrAry(apintIdx), 10, 2)
            If IsDate(wDate) = False Then
                Call apSetErrForArray("フッターファイル 『データ処理日付』フォーマットエラー")
                Exit Function
            End If
        End If
    End If
    
    'データ時間
    If IsNumeric(Mid(agstrDataStrAry(apintIdx), 12, 6)) = False Then
        Call apSetErrForArray("フッターファイル 『データ処理時間』数値エラー")
        Exit Function
    Else
        If IsTime(CStr(Mid(agstrDataStrAry(apintIdx), 12, 6))) = False Then
            Call apSetErrForArray("フッターファイル 『データ処理時間』フォーマットエラー")
            Exit Function
        End If
    End If
    
    '企業CD
    If IsNumeric(Mid(agstrDataStrAry(apintIdx), 18, 8)) = False Then
        Call apSetErrForArray("フッターファイル 『企業コード』数値エラー")
        Exit Function
    Else
        If CCur(Mid(agstrDataStrAry(apintIdx), 18, 8)) <= 0 Then
            Call apSetErrForArray("フッターファイル 『企業コード』対象範囲エラー")
            Exit Function
        End If
    End If
'    If Mid(agstrDataStrAry(apintIdx), 18, 8) <> agIniApriceComcd Then
'        Call apSetErrForArray("フッターファイル 『企業コード』" & FieldErr5)
'        Exit Function
'    End If
    
    'レコード件数
    If IsNumeric(Mid(agstrDataStrAry(apintIdx), 26, 6)) = False Then
        Call apSetErrForArray("フッターファイル 『レコード件数』数値エラー")
        Exit Function
    Else
        If CCur(Mid(agstrDataStrAry(apintIdx), 26, 6)) <> apintIdx - 1 Then
            Call apSetErrForArray("フッターファイル レコード件数が入力件数と異なります(入力データ：" & CCur(Mid(agstrDataStrAry(apintIdx), 26, 6)) & "件,実レコード件数：" & apintIdx - 1 & "件)")
            Exit Function
        End If
    End If

    FtpChkEF = True
    Exit Function

ErrorHandler:
    
    Call apSetErrForArray("フッターファイル チェックエラー")

End Function

Private Function afChkDat(apintIdx As Integer) As Boolean
'********************************************************************************
'*  関数名　　: Private Function afChkDat(apintIdx As Long) As Boolean
'*  版数　　　: 001
'*  機能概要　: 買掛締データチェック
'*  引数　　　: apintIdx:配列添え字
'*  戻り値　　: True:成功        false:失敗
'*  備考　　　:
'*  更新履歴  : 2002/11/18   Ver 001 版数を001とする  by 不老
'*            : Rev 19.6.12  No.18_015 軽減税率対応(s-57) - ④トーホー連携機能 by 松尾み
'*            : Rev.23.12.12 V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 鈴木
'********************************************************************************
Dim xRet As Integer
Dim xTbl() As String
Dim xYMD As String
Dim xIdx As Long
Dim xShiireCd As Long
Dim xKaikakeYMD As String

On Error GoTo ErrorHandler

    afChkDat = False    '戻り値初期化
    
    agIniApriceComcd = Mid(agstrDataStrAry(apintIdx), 4, 8)     '企業CD
    apKaikakeYMD = Mid(agstrDataStrAry(apintIdx), 12, 6)        '買掛年月
    
    'M_企業仕入先情報取得
    dbSQL = ""
    dbSQL = dbSQL & "SELECT 仕入先CD, 締日, 0, 0"
    dbSQL = dbSQL & "     , CASE WHEN 消費税計算区分 = 0 AND EXISTS (SELECT * FROM M_FTP企業管理_新 WHERE M_FTP企業管理_新.企業CD = M_企業仕入先.企業CD)"
    dbSQL = dbSQL & "            THEN 9" '新連携企業かつ、0：企業請求単位 の場合は 9：帳合仕入先請求単位 に置き換える 
    dbSQL = dbSQL & "            ELSE 消費税計算区分"
    dbSQL = dbSQL & "        END AS 消費税計算区分"
    dbSQL = dbSQL & "  FROM M_企業仕入先"
    dbSQL = dbSQL & " WHERE 企業CD = " & CLng(agIniApriceComcd)
    If cDaoSel2Mem(dbSQL, agShiireData()) <> SQL_SUCCESS Then
        agstrEndTime = Format(Now, "yyyy/mm/dd hh:nn:ss")
        dbErrDescription = "企業仕入先マスタが設定されていません"
        Call asErrorSet(dbErrDescription)
        Call csInsBatchLog("GNP060", agstrStartTime, agstrEndTime, CStr(dbErrDescription))
        Call asSetLogData(agstrStartTime, agstrEndTime)
        Call csLMailSet(agstrLogData())
        Exit Function
    End If
    
    aglngShiireCnt = cGetArrayCount(agShiireData)
        
    '買掛年月数値チェック
    If IsNumeric(apKaikakeYMD) = False Then
        Call apSetErrForArray("買掛年月(" & apKaikakeYMD & ")『買掛年月』" & FieldErr2)
        Exit Function
    Else
        apKaikakeYMD = CCur(apKaikakeYMD)
        If apKaikakeYMD <= 0 Then
            Call apSetErrForArray("買掛年月(" & apKaikakeYMD & ")『買掛年月』" & FieldErr3)
            Exit Function
        Else
            If IsDate(Mid(apKaikakeYMD, 1, 4) & "/" & Mid(apKaikakeYMD, 5, 2) & "/01") = False Then
                Call apSetErrForArray("買掛年月(" & apKaikakeYMD & ")『買掛年月』" & FieldErr5)
                Exit Function
            End If
        End If
    End If
    
    'S_買掛締F妥当性チェック(企業仕入先配列(2,*)設定 0:正常、1:エラー)
    For xIdx = 0 To aglngShiireCnt - 1
        xShiireCd = agShiireData(0, xIdx)
        xKaikakeYMD = Mid(apKaikakeYMD, 1, 4) & "/" & Mid(apKaikakeYMD, 5, 2) & "/" & Format(agShiireData(1, xIdx), "00")
        dbSQL = "SELECT 買掛締年月日 " & _
                "FROM S_買掛締F " & _
                "WHERE 企業CD = " & agIniApriceComcd & _
                " AND 仕入先CD = " & xShiireCd & _
                " AND 買掛締年月日 >= '" & xKaikakeYMD & "'"
        xRet = cDaoSel2Mem(dbSQL, xTbl())
        Select Case xRet
            Case SQL_SUCCESS
                Call apSetErrForArray("仕入先CD(" & agShiireData(0, xIdx) & "),買掛年月(" & apKaikakeYMD & ")は締済です")
                aglngErrCnt = aglngErrCnt + 1
                agShiireData(3, xIdx) = 1
            Case SQL_DATA_NONE
                xYMD = Format(Now(), "yyyy/mm/dd")
                If xYMD < xKaikakeYMD Then
                    Call apSetErrForArray("仕入先CD(" & agShiireData(0, xIdx) & "),買掛年月(" & apKaikakeYMD & ")は未来日です")
                    aglngErrCnt = aglngErrCnt + 1
                    agShiireData(3, xIdx) = 1
                Else
                    agShiireData(2, xIdx) = xKaikakeYMD
                    agShiireData(3, xIdx) = 0
                End If
            Case SQL_NG
                Call asErrorSet(dbErrDescription & "(" & agstrFileNm & ")")
                aglngErrCnt = aglngErrCnt + 1
                agShiireData(3, xIdx) = 1
                Exit Function
        End Select
    Next xIdx
            
    afChkDat = True
    Exit Function

ErrorHandler:
    
    Call apSetErrForArray("買掛締 チェックエラー")
    
End Function

Private Function afInsData() As Boolean
'********************************************************************************
'*  関数名　　: Private Function afInsData() As Boolean
'*  版数　　　: 001
'*  機能概要　: データ追加
'*  引数　　　:
'*  戻り値　　:
'*  備考　　　:
'*  更新履歴　: 2002/11/18 Ver 001 版数を001とする  by 不老
'*            : Rev 19.6.12 No.18_015 軽減税率対応(s-57) - ④トーホー連携機能 by 松尾み
'********************************************************************************
Dim apintIdx As Integer
Dim xCnt As Long
Dim xIdx As Long
Dim xUpdCnt As Long
Dim xTempFromDay As String
Dim xKaikakeYM  As String     '締年月
Dim xAspitID As String          'AspitID

On Error GoTo Error_Handler

    '初期化
    afInsData = False
    xUpdCnt = aglngUpdCnt
    xKaikakeYM = Mid(apKaikakeYMD, 1, 4) & "/" & Mid(apKaikakeYMD, 5, 2)
    
    'トランザクション開始
    adoConn.BeginTrans
        
    For xIdx = 0 To aglngShiireCnt - 1
        If agShiireData(3, xIdx) = 0 Then
        
        '**** LOG ****
        Call csPutLog("afInsData", "買掛締処理　【企業】" & agIniApriceComcd & "【仕入先】" & agShiireData(0, xIdx) & "【締年月】" & xKaikakeYM, "gnp060", CInt(agLogFlg))
        'PC名_プロセスID_スレッドID_企業CD_仕入先CD
        xAspitID = cGetPcName() + "_" + CStr(GetCurrentProcessId) + "_" + CStr(App.ThreadID) + "_" + agIniApriceComcd + "_" + agShiireData(0, xIdx)
        
        'ストアド処理実行
        With adoCmd
            'ｺﾈｸﾄ
            .ActiveConnection = adoConn
            'ｺﾏﾝﾄﾞﾀｲﾌﾟをｽﾄｱﾄﾞに設定
            .CommandType = adCmdStoredProc
            'ｽﾄｱﾄﾞ名設定
            .CommandText = "PK_買掛締F作成"
            .CommandTimeout = 120
            'ﾊﾟﾗﾒｰﾀ設定
            .Parameters.Append .CreateParameter("ShimeKbn", 3, 1, , 0)                                              '締区分 0:本締（固定）
            .Parameters.Append .CreateParameter("KigyoCd", 3, 1, , agIniApriceComcd)                                '企業CD
            .Parameters.Append .CreateParameter("vcrShimeYM", 200, 1, 7, xKaikakeYM)                              '締年月
            .Parameters.Append .CreateParameter("vcrShimeD", 200, 1, 2, Format(agShiireData(1, xIdx), "00"))        '締日
            .Parameters.Append .CreateParameter("ShiiresakiCode", 3, 1, , agShiireData(0, xIdx))                    '仕入先CD
            .Parameters.Append .CreateParameter("TaxKeisanKubun", 3, 1, , agShiireData(4, xIdx))                    '消費税計算区分
            .Parameters.Append .CreateParameter("UserID", 200, 1, 8, "GNP060")                                      'ﾕｰｻﾞｰID
            .Parameters.Append .CreateParameter("AspitID", 200, 1, 60, xAspitID)                                    'AspitID
            .Parameters.Append .CreateParameter("intRetFlg", 3, 4)                                                  '戻り値
            .Parameters.Append .CreateParameter("intErrorNo", 3, 4)                                                 'エラーCD
            '実行
            .Execute
            
            'エラーチェック
            If Err.Number <> 0 Or adoCmd.Parameters("intErrorNo").Value <> 0 Then
               GoTo Error_Handler
            End If
           
            Set adoCmd = Nothing
        End With
        
        aglngUpdCnt = aglngUpdCnt + 1   '更新件数カウント
        
        End If
    Next xIdx
    
    'コミット
    adoConn.CommitTrans
    
    '戻り値設定
    afInsData = True
    
Exit Function

Error_Handler:
    Call csPutLog("PK_買掛締F作成", Err.Description & "　【企業】" & agIniApriceComcd & " 【仕入先】" & agShiireData(0, xIdx) & " 【締年月】" & xKaikakeYM & " 【AspitID】" & xAspitID, "Err_gnp060")
    'エラー
    If Err.Number = 0 Then
        dbErrNumber = adoCmd.Parameters("intErrorNo").Value
        dbErrDescription = "処理が失敗しました"
    Else
        dbErrNumber = Err.Number
        dbErrDescription = Replace(Err.Description, "'", "")
    End If
    
    'ロールバック
    adoConn.RollbackTrans
    
    On Error GoTo 0
    Call asErrorSet(dbErrDescription & "(" & agstrFileNm & ")")
    aglngUpdCnt = xUpdCnt

End Function

Private Sub apEndTreatment()
'********************************************************************************
'*  関数名　　: Private Sub apEndTreatment()
'*  版数　　　: 001
'*  機能概要　: 終了処理を行う(L_メールFに更新.ﾌｧｲﾙのｸﾛｰｽﾞ.ﾌｧｲﾙの削除)
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2002/11/18 Ver 001 版数を001とする  by 不老
'********************************************************************************
'Dim xAddress As String      'メールアドレス
Dim xIdx3 As Long           'ｶｳﾝﾀｰ
Dim xMsgStrErr As String    'エラーメッセージ
Dim xSqlHina As String      'sql雛型
Dim xSql As String
Dim apintLoopCnt As Long    'ﾙｰﾌﾟｶｳﾝﾄ

    xSqlHina = "Insert Into L_ﾒｰﾙF (ﾒｰﾙｱﾄﾞﾚｽ,ﾌｧｲﾙ名,企業名,営業所名,行番号,ﾒｯｾｰｼﾞ,ProgramID) " & _
               "Values ('" & agIniApriceMail & "','" & agstrFileNm & "','" & agKigyoData(1, 0) & "','',"
   
    adoConn.BeginTrans
    
    'エラーなしの場合
    If aglngErrCnt = 0 Then
        xSql = xSqlHina & "0,'～買掛締処理(FTP)_結果報告～','GNP060')"
        adoConn.Execute (xSql)
        
        For xIdx3 = 0 To 1
            Select Case xIdx3
                Case 0
                    xMsgStrErr = "正常終了"
                Case 1
                    xIdx3 = 99998
                    xMsgStrErr = "データ入力件数=" & aglngDataCnt & "件 更新件数=" & aglngUpdCnt & "件"
            End Select
            xSql = xSqlHina & xIdx3 + 1 & ",'" & xMsgStrErr & "','GNP060')"
            adoConn.Execute (xSql)
        Next
    
    Else
        xSql = xSqlHina & "0,'～買掛締処理(FTP)_異常終了～','GNP060')"
        adoConn.Execute (xSql)
        xMsgStrErr = FieldErr1
        xSql = xSqlHina & "1,'" & xMsgStrErr & "','GNP060')"
        adoConn.Execute (xSql)
        
        apintLoopCnt = aglngErrIdx - 1
        
        'エラーメッセージ配列数分L_メールに吐き出す
        For xIdx3 = 0 To apintLoopCnt
            
            xMsgStrErr = agAryErrMsg(1, xIdx3)
            xSql = xSqlHina & xIdx3 + 2 & ",'" & xMsgStrErr & "','GNP060')"
            adoConn.Execute (xSql)
        Next
   
        xMsgStrErr = FmtErr3
        xSql = xSqlHina & apintLoopCnt + 3 & ",'" & xMsgStrErr & "','GNP060')"
        adoConn.Execute (xSql)
        
        xMsgStrErr = "データ入力件数=" & aglngDataCnt & "件 発生エラー件数=" & aglngErrCnt & "件 更新件数=" & aglngUpdCnt & "件"
        xSql = xSqlHina & "99999,'" & xMsgStrErr & "','GNP060')"
        adoConn.Execute (xSql)
        
    End If
    
    adoConn.CommitTrans

End Sub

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
            agstrLogData(0, apIdx) = "GNP060"   'ﾌﾟﾛｸﾞﾗﾑID
            agstrLogData(1, apIdx) = apstrMail  'ﾒｰﾙｱﾄﾞﾚｽ
            agstrLogData(2, apIdx) = ""         'ﾌｧｲﾙ名
            agstrLogData(3, apIdx) = apIdx      '行番号
            agstrLogData(4, apIdx) = ""         '企業名
            agstrLogData(5, apIdx) = ""         '営業所名
            
            'ﾒｯｾｰｼﾞ
            Select Case apIdx
            Case 0
                agstrLogData(6, apIdx) = "～買掛締処理(AP)_異常終了～"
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
            agstrLogData(0, apIdx) = "GNP060"   'ﾌﾟﾛｸﾞﾗﾑID
            agstrLogData(1, apIdx) = apstrMail  'ﾒｰﾙｱﾄﾞﾚｽ
            agstrLogData(2, apIdx) = ""         'ﾌｧｲﾙ名
            agstrLogData(3, apIdx) = apIdx      '行番号
            agstrLogData(4, apIdx) = ""         '企業名
            agstrLogData(5, apIdx) = ""         '営業所名
            'ﾒｯｾｰｼﾞ
            Select Case apIdx
            Case 0
                agstrLogData(6, apIdx) = "～買掛締処理(AP)_結果報告～"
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
Dim aplngIdx As Long
    aplngIdx = cGetArrayCount2(agstrError)
    ReDim Preserve agstrError(aplngIdx)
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
'*  更新履歴　: 2002/11/18 Ver 001 版数を001とする  by 不老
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

