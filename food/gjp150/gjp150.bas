Attribute VB_Name = "gjp150"
Option Explicit
Option Base 0

'************************************************************************
'*  処理名　　: 店舗仕分データ更新
'*  版数　　　: 001
'*  処理概要　: 関西CDC etc.(トーホー)青果業者向け仕分帳票用データ作成
'*  備考　　　:
'*  更新履歴　: 2004/04/29 Ver 001 版数を001とする  by 山村
'*  更新履歴　: 2005/08/01 Rev 5.8.1 H_ﾄｰﾎｰ発注書のkey変更による修正  by 山村
'*  更新履歴　: 2008/12/25 Rev 8.12.25 タイムアウト値の変更  by 山村
'*  更新履歴　: 2009/04/10 Rev 9.4.10 発注単価,発注単位,発注金額追加対応 by 大庭
'*  更新履歴　: 2009/11/16 Rev 9.11.16 Key重複対応 by 山村
'*  更新履歴　: 2010/07/12 Rev 10.7.12 新発注締対応(引数の""をはずす) by M.Iiduka
'*  更新履歴  : 2015/05/20 Rev 15.05.20  PermissionDenied発生時の対応(保守) by 樋野
'*  更新履歴  : Rev 24.02.14 V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） マルチスレッド対応 by 廣瀬
'************************************************************************

'◇◇◇◇◇　変数宣言　◇◇◇◇◇
Private agstrStartTime As String    '起動時間
Private agstrEndTime As String      '更新終了時間
Private agComCd As String           '処理対象企業CD
Private agComNm As String           '処理対象企業名称
Private agComPath As String         '処理対象企業ﾊﾟｽ
Private agComMail As String         '処理対象企業ﾒｰﾙｱﾄﾞﾚｽ
Private agAspitMail As String       'ASPITﾒｰﾙｱﾄﾞﾚｽ

Private agFileNm() As String        '処理対象ﾌｧｲﾙ
Private agDatSyosai() As String     'DATﾌｧｲﾙ詳細
Private agDataCnt As Integer        'DAT行数
Private agDataUpdCnt As Integer     'DAT更新行数
Private agDatInsData() As String    'DAT処理対象行
Private agstrUserMail() As String   'ﾕｰｻﾞ宛ﾒｰﾙ
Private agstrUserErr() As String    'ﾕｰｻﾞ宛ｴﾗｰ
Private agstrErrGyosya() As String  '未更新対象業者
Private agErrorFlg As Boolean       '更新対象ﾌﾗｸﾞ(ﾌｧｲﾙ単位)

'API
Private Declare Sub Sleep Lib "Kernel32" (ByVal DWMILLISECONDS As Long)

Private Const CON_PGID As String = "GJP150"
Private agLogFlg As String          'ﾛｸﾞ吐出しﾌﾗｸﾞ(INIより取得)

Private Sub Main()
'************************************************************************
'* メイン処理
'************************************************************************
Dim xSql As String      'SQL
Dim xTemp() As String   'Temp
Dim xCnt As Integer
Dim xIdx As Integer

    On Error Resume Next
    
    '起動時間取得
    agstrStartTime = Format(Now, "yyyy/mm/dd hh:nn:ss")
    
    agLogFlg = Trim(INIGetSettingString("LOG", "GJP150", CurDir & "\CONST.INI"))
    
    If agLogFlg = "" Then agLogFlg = "0"

    'ﾃﾞｰﾀﾍﾞｰｽ接続
    If Not (cfConnectDatabase) Then
        Call csPutLog("cfConnectDatabase", "ﾃﾞｰﾀﾍﾞｰｽの接続に失敗しました", "Err_gjp150", 1)
        Exit Sub
    End If
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("Main", "処理開始", "gjp150", CInt(agLogFlg))
    
    'L_メール用配列クリア
    Erase agstrLogData
    Erase agstrError
    Erase agstrUserMail
    Erase agstrUserErr
    
    agComCd = Command()     '企業CD取得
    agComCd = Replace(agComCd, """", "")
    
'    agComCd = "12691203"     'テスト企業CD取得
    
    
    'M_FTP企業管理情報取得
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("Main", "企業管理情報取得", "gjp150", CInt(agLogFlg))
    
    xSql = "SELECT FTPﾊﾟｽ, M_FTP企業管理.ﾒｰﾙｱﾄﾞﾚｽ,M_企業.企業略称 FROM M_FTP企業管理 LEFT JOIN M_企業"
    xSql = xSql & " ON M_FTP企業管理.企業CD = M_企業.企業CD WHERE M_FTP企業管理.企業CD = " & agComCd
    If cDaoSel2Mem(xSql, xTemp()) <> SQL_SUCCESS Then
        If dbErrDescription = "" Then
            dbErrDescription = "企業管理情報が取得できませんでした"
        End If
        GoTo Error_Proc
    End If
    agComPath = xTemp(0, 0)
    agComMail = xTemp(1, 0)
    agComNm = xTemp(2, 0)
    
    'M_ｺﾝﾄﾛｰﾙ情報取得
    xSql = "SELECT ﾃﾞｰﾀ受信ﾌｧｲﾙﾊﾟｽ, ASP担当ﾒｰﾙｱﾄﾞﾚｽ FROM M_ｺﾝﾄﾛｰﾙ WHERE ID=1"
    If cDaoSel2Mem(xSql, xTemp()) <> SQL_SUCCESS Then
        Call asErrorSet(dbErrDescription, "Main-ｺﾝﾄﾛｰﾙ")
        GoTo Error_Proc
    End If
    
    If Right(xTemp(0, 0), 1) <> "\" Then
        agComPath = xTemp(0, 0) & "\" & agComPath
    Else
        agComPath = xTemp(0, 0) & agComPath
    End If
    agAspitMail = xTemp(1, 0)
    
    If Not (afFilesToArray) Then GoTo Error_Proc
    
    xCnt = cGetArrayCount2(agFileNm)
    For xIdx = 0 To xCnt - 1
        agErrorFlg = False
        'ﾌｧｲﾙ単位での処理
        Call afDatToArray(agComPath & agFileNm(xIdx))
        If agErrorFlg = False Then
            adoConn.BeginTrans
            adoConn.CommandTimeout = 120
            If Not (afInsWDb(agDatInsData())) Then GoTo Error_Proc       'WH_店舗仕分F
            If Not (afInsDb()) Then GoTo Error_Proc                      'H_ﾄｰﾎｰ発注書F
            If Not (afInsDb_Tenpo()) Then GoTo Error_Proc                'H_店舗仕分F
            adoConn.CommitTrans
        End If
        'ファイルRENAME
        'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
        Call csPutLog("Main", "DATﾌｧｲﾙﾘﾈｰﾑ(" & agFileNm(xIdx) & ")", "gjp150", CInt(agLogFlg))

        If Dir(agComPath & "BACK\", vbDirectory) = "" Then 'バックアップフォルダがなければ作成
            Call cMakeAllDir(agComPath & "BACK\")
        End If
        Name agComPath & agFileNm(xIdx) As agComPath & "BACK\" & Format(Now, "yyyymmddhhnnss") & agFileNm(xIdx)
        Call asMailToUser(agDataCnt)
        Call csLMailSet(agstrUserMail())
        Erase agstrUserMail
        Erase agstrUserErr
    Next
    
    '終了ログ出力
    agstrEndTime = Format(Now, "yyyy/mm/dd hh:nn:ss")
    Call csInsBatchLog(CON_PGID, agstrStartTime, agstrEndTime, "正常終了")
    Call asSetLogData(agstrStartTime, agstrEndTime)
    Call csLMailSet(agstrLogData())
    
    'データベース切断
    Call cfCloseDatabase
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("Main", "処理終了", "gjp150", CInt(agLogFlg))
    
Exit Sub
    
Error_Proc:

    '異常時処理
    adoConn.RollbackTrans
    agstrEndTime = Format(Now, "yyyy/mm/dd hh:nn:ss")
    Call asErrorSet(dbErrDescription, "Main")
    Call csInsBatchLog(CON_PGID, agstrStartTime, agstrEndTime, CStr(dbErrDescription))
    Call asSetLogData(agstrStartTime, agstrEndTime)
    Call csLMailSet(agstrLogData())
    Call cfCloseDatabase
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("Main", "処理終了", "gjp150", CInt(agLogFlg))

End Sub

Private Function afFilesToArray() As Boolean
'******************************************************************o********************************
'*  関数名　　: afFilesToArray
'*  版数　　　: 001
'*  機能概要　: 与えられた配列に指定されたディレクトリのファイルのリストを格納
'*  引数　　　:
'*  戻り値　　: True :正常, False :異常
'*  備考　　　:
'*  更新履歴　: 2004/04/29 Ver 001 版数を001とする  by 山村
'**************************************************************************************************
Dim xTempFile As String     'File名
Dim xCnt As Integer         'ｶｳﾝﾀ
Dim FSO                     'ﾌｧｲﾙｼｽﾃﾑｵﾌﾞｼﾞｪｸﾄ
  
On Error GoTo Error_Proc

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afFilesToArray", "対象DAT名→ﾒﾓﾘ", "gjp150", CInt(agLogFlg))

    'FileSystemObjectの作成
    Set FSO = CreateObject("Scripting.FileSystemObject")
    
    afFilesToArray = False      '戻り値初期化
        
    '末尾の\マークを確認、なければ追加する
    If Right(agComPath, 1) <> "\" Then
        agComPath = agComPath & "\"
    End If
    
    'フォルダ存在チェック
    If Not FSO.FolderExists(agComPath) Then
        FSO.CreateFolder (agComPath) 'ディレクトリの作成
    End If
    
    'パスで指定したフォルダの中の最初のファイル名を取得
    xTempFile = Dir(agComPath)
    xCnt = 0
    
    '個々のファイルを処理する
    Do Until xTempFile = ""
        If Left(xTempFile, 10) = "ftpshiwake" Or Left(xTempFile, 10) = "FTPSHIWAKE" Then
            '配列を拡張し、ファイル名を配列にセット
            ReDim Preserve agFileNm(xCnt)
            agFileNm(xCnt) = xTempFile
            xCnt = xCnt + 1
        End If
        '次のファイルを検索
        xTempFile = Dir
    Loop
    
    afFilesToArray = True       '戻り値設定
    
Exit Function

Error_Proc:
    dbErrDescription = Replace(Err.Description, "'", "")
    Call asErrorSet(dbErrDescription, "afFilesToArray")
    On Error GoTo 0
End Function

Private Function afDatToArray(ByRef pFileNm As String) As Boolean
'************************************************************************
'*  関数名　　: afDatToArray
'*  版数　　　: 001
'*  機能概要　: DATファイル⇒配列
'*  引数　　　: pFileNm:対象ﾌｧｲﾙ名(ﾌﾙﾊﾟｽ)
'*  戻り値　　: True:成功        false:失敗
'*  備考　　　:
'*  更新履歴　: 2004/04/29 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xIdx As Integer          'ｶｳﾝﾀ
Dim xFreeFileNo As Integer   'ﾌﾘｰﾌｧｲﾙﾅﾝﾊﾞｰ

On Error GoTo Error_Proc
       
    afDatToArray = False
    
    'FTP送信済みﾁｪｯｸ
    Do Until (reName(pFileNm))
        Call csPutLog("asOpenFile", "店舗仕分更新", "ftpchk", CInt(agLogFlg))
        DoEvents
        Sleep 10000
    Loop
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afDatToArray", "DAT(" & pFileNm & ")→ﾒﾓﾘ", "gjp150", CInt(agLogFlg))
    
    xFreeFileNo = FreeFile
    Close #xFreeFileNo
    agDataCnt = -2
    Open pFileNm For Input As #xFreeFileNo      'シーケンシャル入力モードで開く
    Do While Not EOF(1)                         'ファイルの終端までループを繰り返す
        ReDim Preserve agDatSyosai(agDataCnt + 2)
        Line Input #xFreeFileNo, agDatSyosai(agDataCnt + 2)   'データを変数に代入
        agDataCnt = agDataCnt + 1
    Loop
    
    Close #xFreeFileNo
    
    If agDataCnt < 0 Then
        Call apSetErrForUser("フォーマットエラー")
        agErrorFlg = True
        Exit Function
    End If
    
    'ﾍｯﾀﾞｰﾁｪｯｸ
    If Not (FtpChkHF) Then
        agErrorFlg = True
        Exit Function
    End If
    'ﾌｯﾀﾞｰﾁｪｯｸ
    If Not (FtpChkEF(agDataCnt + 1)) Then
        agErrorFlg = True
        Exit Function
    End If
    
    '明細ﾁｪｯｸ
    Call FtpChkMF
    
    afDatToArray = True
    
Exit Function

Error_Proc:
    dbErrDescription = Replace(Err.Description, "'", "")
    Call asErrorSet(dbErrDescription, "afDatToArray")
    On Error GoTo 0
End Function
Private Function FtpChkHF() As Boolean
'************************************************************************
'*  関数名　　: FtpChkHF
'*  版数　　　: 001
'*  機能概要　: ヘッダーファイルチェック
'*  引数　　　: なし
'*  戻り値　　: True:エラーなし        false:エラー有り
'*  備考　　　:
'*  更新履歴　: 2004/04/30 Ver 001 版数を001とする  by 山村
'************************************************************************
    
    FtpChkHF = True

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("FtpChkHF", "ﾌｧｲﾙﾍｯﾀﾞｰﾁｪｯｸ", "gjp150", CInt(agLogFlg))

'   レコード区分 データ種別
    If Left(agDatSyosai(0), 1) <> "F" Or Mid(agDatSyosai(0), 2, 2) <> "00" Then
        Call apSetErrForUser("ヘッダーファイルフォーマットエラー")
        FtpChkHF = False
        Exit Function
    End If

'   企業CD
    If IsNumeric(Mid(agDatSyosai(0), 18, 8)) = False Then
        Call apSetErrForUser("ヘッダーファイル 『企業コード』が数値ではありません")
        FtpChkHF = False
    Else
        If CLng(Mid(agDatSyosai(0), 18, 8)) <> CLng(agComCd) Then
            Call apSetErrForUser("ヘッダーファイル 『企業コード』が正しくありません")
            FtpChkHF = False
        End If
    End If
    
    FtpChkHF = True

End Function

Private Function FtpChkEF(ByRef pIdx As Integer) As Boolean
'************************************************************************
'*  関数名　　: FtpChkEF
'*  版数　　　: 001
'*  機能概要　: フッダーファイルチェック
'*  引数　　　: なし
'*  戻り値　　: True:エラーなし        false:エラー有り
'*  備考　　　:
'*  更新履歴　: 2004/04/30 Ver 001 版数を001とする  by 山村
'************************************************************************

    FtpChkEF = True
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("FtpChkEF", "ﾌｧｲﾙﾌｯﾀｰﾁｪｯｸ", "gjp150", CInt(agLogFlg))
    
'   レコード区分 データ種別
    If Left(agDatSyosai(pIdx), 1) <> "E" Or Mid(agDatSyosai(pIdx), 2, 2) <> "00" Then
        Call apSetErrForUser("フッターファイルフォーマットエラー")
        FtpChkEF = False
        Exit Function
    End If

'   企業CD
    If IsNumeric(Mid(agDatSyosai(pIdx), 18, 8)) = False Then
        Call apSetErrForUser("フッターファイル 『企業コード』数値エラー")
        FtpChkEF = False
    Else
        If CLng(Mid(agDatSyosai(pIdx), 18, 8)) <> CLng(agComCd) Then
            Call apSetErrForUser("フッターファイル 『企業コード』が正しくありません")
            FtpChkEF = False
        End If
    End If
   
'   データ件数
    If IsNumeric(Mid(agDatSyosai(pIdx), 26, 6)) = False Then
        Call apSetErrForUser("フッターファイル 『レコード件数』数値エラー")
        FtpChkEF = False
    Else
        If CCur(Mid(agDatSyosai(pIdx), 26, 6)) <> pIdx - 1 Then
            Call apSetErrForUser("フッターファイル レコード件数が入力件数と異なります(入力データ：" & CCur(Mid(agDatSyosai(pIdx), 26, 6)) & "件,実レコード件数：" & pIdx - 1 & "件)")
            FtpChkEF = False
        End If
    End If

End Function

Private Sub FtpChkMF()
'************************************************************************
'*  関数名　　: FtpChkMF
'*  版数　　　: 001
'*  機能概要　: 明細ファイルチェック
'*  引数　　　: なし
'*  戻り値　　:
'*  備考　　　:
'*  更新履歴　: 2004/04/30 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xIdx As Integer
Dim xCol As Integer
Dim xCnt As Integer
Dim xTemp As Variant
Dim xErrIdx As Integer

    xCnt = 0
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("FtpChkMF", "明細ﾃﾞｰﾀﾁｪｯｸ", "gjp150", CInt(agLogFlg))
    
    For xIdx = 1 To UBound(agDatSyosai) - 1
        'レコード区分 データ種別
        If Left(agDatSyosai(xIdx), 1) <> "H" Or Mid(agDatSyosai(xIdx), 2, 2) <> "01" Then
            Call apSetErrForUser("(" & xIdx & "行目) 明細ファイルフォーマットエラー")
            agErrorFlg = True
        End If

        '企業CD
        If IsNumeric(Mid(agDatSyosai(xIdx), 4, 8)) = False Then
            Call apSetErrForUser("(" & xIdx & "行目) 『企業コード』数値エラー")
            agErrorFlg = True
        Else
            If CLng(Mid(agDatSyosai(xIdx), 4, 8)) <> CLng(agComCd) Then
                Call apSetErrForUser("(" & xIdx & "行目) 『企業コード』が正しくありません")
                agErrorFlg = True
            End If
        End If
        
        '仕入先CD
        If IsNumeric(Mid(agDatSyosai(xIdx), 16, 8)) = False Then
            Call apSetErrForUser("(" & xIdx & "行目) 『仕入先コード』数値エラー")
            agErrorFlg = True
        Else
            xTemp = -1
            Call cDaoGetData("M_企業選択", "仕入先CD", "企業CD=" & agComCd & " AND 仕入先CD=" & Mid(agDatSyosai(xIdx), 16, 8), xTemp)
            If CLng(Mid(agDatSyosai(xIdx), 16, 8)) <> CLng(xTemp) Then
                Call apSetErrForUser("(" & xIdx & "行目) 『仕入先コード(" & CLng(Mid(agDatSyosai(xIdx), 16, 8)) & ")』が正しくありません")
                Call asErrorGyosyaSet(CLng(Mid(agDatSyosai(xIdx), 16, 8)))
            End If
        End If
        
        '店舗CD
        If IsNumeric(Mid(agDatSyosai(xIdx), 12, 4)) = False Then
            Call apSetErrForUser("(" & xIdx & "行目) 『店舗コード』数値エラー")
            agErrorFlg = True
        Else
            xTemp = -1
            Call cDaoGetData("M_店舗", "店舗CD", "企業CD=" & agComCd & " AND 店舗CD=" & Mid(agDatSyosai(xIdx), 12, 4), xTemp)
            If CLng(Mid(agDatSyosai(xIdx), 12, 4)) <> CLng(xTemp) Then
                Call apSetErrForUser("(" & xIdx & "行目) 『店舗コード(" & CLng(Mid(agDatSyosai(xIdx), 12, 4)) & ")』がマスタに存在しません")
                If agErrorFlg = False Then
                    Call asErrorGyosyaSet(CLng(Mid(agDatSyosai(xIdx), 18, 8)))
                End If
            End If
        End If
        
       
        If agErrorFlg = False Then
            '発注日
            If IsDate(Mid(agDatSyosai(xIdx), 24, 4) & "/" & Mid(agDatSyosai(xIdx), 28, 2) & "/" & Mid(agDatSyosai(xIdx), 30, 2)) = False Then
                Call apSetErrForUser("(" & xIdx & "行目) 仕入先コード(" & CLng(Mid(agDatSyosai(xIdx), 16, 8)) & ") 店舗コード(" & CLng(Mid(agDatSyosai(xIdx), 12, 4)) & ") 食材コード(" & Trim(Mid(agDatSyosai(xIdx), 40, 13)) & ")  『発注日』日付エラー")
                Call asErrorGyosyaSet(CLng(Mid(agDatSyosai(xIdx), 16, 8)))
            End If
            
            '納品日
            If IsDate(Mid(agDatSyosai(xIdx), 32, 4) & "/" & Mid(agDatSyosai(xIdx), 36, 2) & "/" & Mid(agDatSyosai(xIdx), 38, 2)) = False Then
                Call apSetErrForUser("(" & xIdx & "行目) 仕入先コード(" & CLng(Mid(agDatSyosai(xIdx), 16, 8)) & ") 店舗コード(" & CLng(Mid(agDatSyosai(xIdx), 12, 4)) & ") 食材コード(" & Trim(Mid(agDatSyosai(xIdx), 40, 13)) & ")  『発注日』日付エラー")
                Call asErrorGyosyaSet(CLng(Mid(agDatSyosai(xIdx), 16, 8)))
            End If
            
            '発注単価
            If IsNumeric(afMidByte(agDatSyosai(xIdx), 173, 9)) = False Then
                Call apSetErrForUser("(" & xIdx & "行目) 『発注単価』数値エラー")
                agErrorFlg = True
            End If
           
            '発注金額
            If IsNumeric(afMidByte(agDatSyosai(xIdx), 190, 10)) = False Then
                Call apSetErrForUser("(" & xIdx & "行目) 『発注金額』数値エラー")
                agErrorFlg = True
            End If

        End If
        
        If agErrorFlg = False Then
            For xErrIdx = cGetArrayCount2(agstrErrGyosya) - 1 To 0 Step -1
                If CLng(agstrErrGyosya(xErrIdx)) = CLng(Mid(agDatSyosai(xIdx), 16, 8)) Then
                    Exit For
                End If
            Next
            If xErrIdx < 0 Then
                ReDim Preserve agDatInsData(xCnt)
                agDatInsData(xCnt) = agDatSyosai(xIdx)
                xCnt = xCnt + 1
            End If
        End If
    Next

End Sub

Private Function afInsDb() As Boolean
'************************************************************************
'*  関数名　　: afInsDb
'*  版数　　　: 001
'*  機能概要　: H_ﾄｰﾎｰ発注書F登録
'*  引数　　　: pDat():対象ﾃﾞｰﾀ
'*  戻り値　　: True:成功 false:失敗
'*  備考　　　:
'*  更新履歴　: 2004/04/29 Ver 001 版数を001とする  by 山村
'*  更新履歴　: 2004/12/02 Ver 002 Wﾃｰﾌﾞﾙより作成   by Moto
'*  更新履歴  : Rev 24.02.14 V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） マルチスレッド対応 by 廣瀬
'************************************************************************
Dim xSql                As String   'SQL
Dim xRow                As Integer
Dim xIntRow             As Integer
Dim xCol                As Integer
Dim xTemp               As Variant
Dim xLoop               As Integer
Dim xTCnt               As Integer
Dim agArrTemp()         As String
Dim agArrData()         As String
Dim xFlg                As Integer
Dim xLoopCnt            As Integer
Dim xSysTime            As String   '更新日付

Dim xHKigyoCd           As Long     '発注企業CD
Dim xTenpoCd            As Long     '店舗CD
Dim xEigyoCd            As Long     '営業所CD
Dim xLineNo             As Integer  '行番号
Dim xJKigyoCd           As Long     '受注企業CD
Dim xHacchuDay          As String   '発注日
Dim xNouhinDay          As String   '納品日
Dim xSyokuzaiCd         As String   '企業食材CD
Dim xSyokuzaiNm         As String   '企業食材名称
Dim xHattyuSuKei        As String   '発注数量合計
Dim xShiwakeTenpoCd(10) As String   '仕分店舗CD
Dim xShiwakeTenpoNm(10) As String   '仕分店舗名称
Dim xShiwakeTenpoSu(10) As String   '仕分店舗発注数
Dim xShiwakeTenpoTanka  As String   '仕分店舗発注単価
Dim xShiwakeTenpoTani   As String   '仕分店舗発注単位
Dim xShiwakeTenpoKingaku(10) As String   '仕分店舗発注金額
Dim xHattyuKingakuKei   As String
    
On Error GoTo Err_Proc

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afInsDb", "H_ﾄｰﾎｰ発注書F登録", "gjp150", CInt(agLogFlg))

    afInsDb = False
    agDataUpdCnt = 0
    
    xSysTime = Format(Now, "yyyy/mm/dd hh:nn:ss")
    
    xSql = " SELECT 企業CD,店舗CD,仕入先CD,営業所CD,納品日,企業食材CD" & _
           " FROM WH_店舗仕分F" & _
           " WHERE 企業CD = " & agComCd & _
           " GROUP BY 企業CD,店舗CD,仕入先CD,営業所CD,納品日,企業食材CD" & _
           " ORDER BY 企業CD,店舗CD,仕入先CD,営業所CD,納品日,企業食材CD"
           
    Select Case cDaoSel2Mem(xSql, agArrTemp())
    Case SQL_SUCCESS
        xLoop = dbRecCnt
    Case SQL_DATA_NONE
        xLoop = 0
    Case SQL_NG
        GoTo Err_Proc
    End Select
    
'◇◇◇◇◇ 04/12/02 DEL By:Moto S ◇◇◇◇◇
'    adoConn.BeginTrans
'◇◇◇◇◇ 04/12/02 DEL By:Moto E ◇◇◇◇◇
    
    For xRow = 0 To xLoop - 1
        xLineNo = 0
        xLoopCnt = 0
        xSql = " SELECT 企業CD,店舗CD,仕入先CD,営業所CD,発注日,納品日,企業食材CD,企業食材名称," & _
               " 仕分店舗CD,仕分店舗名カナ,仕分店舗名,発注数量,発注単価,発注単位,発注金額" & _
               " FROM WH_店舗仕分F" & _
               " WHERE 企業CD='" & agArrTemp(0, xRow) & "'" & _
               " AND 店舗CD='" & agArrTemp(1, xRow) & "'" & _
               " AND 仕入先CD='" & agArrTemp(2, xRow) & "'" & _
               " AND 営業所CD='" & agArrTemp(3, xRow) & "'" & _
               " AND 納品日='" & agArrTemp(4, xRow) & "'" & _
               " AND 企業食材CD='" & agArrTemp(5, xRow) & "'" & _
               " ORDER BY 企業CD,店舗CD,仕入先CD,営業所CD,納品日,企業食材CD,仕分店舗CD"
               
        If cDaoSel2Mem(xSql, agArrData()) <> SQL_SUCCESS Then
            GoTo Err_Proc
        End If
        
        xTCnt = dbRecCnt
        
        For xIntRow = 0 To xTCnt - 1
            '配列⇒変数ﾃﾞｰﾀｾｯﾄ
            xHattyuSuKei = 0
            xHattyuKingakuKei = 0
            xHKigyoCd = agArrData(0, xIntRow)           '発注企業CD
            xTenpoCd = agArrData(1, xIntRow)            '店舗CD
            xJKigyoCd = agArrData(2, xIntRow)           '受注企業CD
            xLineNo = xLineNo + 1
            If asErrorGyosyaChk(CLng(xJKigyoCd)) Then
                xEigyoCd = agArrData(3, xIntRow)        '営業所
                xHacchuDay = agArrData(4, xIntRow)      '発注日
                xNouhinDay = agArrData(5, xIntRow)      '納品日
                xSyokuzaiCd = agArrData(6, xIntRow)     '企業食材CD
                xSyokuzaiNm = agArrData(7, xIntRow)     '企業食材名称
                xShiwakeTenpoTanka = agArrData(12, xIntRow)   '仕分店舗発注単価
                xShiwakeTenpoTani = agArrData(13, xIntRow)    '仕分店舗発注単位
                For xCol = 0 To 10
                    If xTCnt <= xCol + xIntRow Then
                        xShiwakeTenpoCd(xCol) = "" '仕分店舗CD
                        xShiwakeTenpoNm(xCol) = ""  '仕分店舗名称
                        xShiwakeTenpoSu(xCol) = "" '仕分店舗発注数
                        xShiwakeTenpoKingaku(xCol) = 0 '仕分店舗発注金額
                    Else
                        xShiwakeTenpoCd(xCol) = agArrData(8, xCol + xIntRow) '仕分店舗CD
                        xShiwakeTenpoNm(xCol) = agArrData(9, xCol + xIntRow)  '仕分店舗名称
                        xShiwakeTenpoSu(xCol) = agArrData(11, xCol + xIntRow) '仕分店舗発注数
                        xShiwakeTenpoKingaku(xCol) = agArrData(14, xCol + xIntRow) '仕分店舗発注金額
                        xHattyuSuKei = xHattyuSuKei + CDbl(agArrData(11, xCol + xIntRow))
                        If IsNumeric(agArrData(14, xCol + xIntRow)) = True Then
                            xHattyuKingakuKei = xHattyuKingakuKei + CDbl(agArrData(14, xCol + xIntRow))
                        End If
                        xLoopCnt = xLoopCnt + 1
                    End If
                Next
                
                xIntRow = xLoopCnt - 1
                
                'ﾃﾞｰﾀ削除
                xSql = " DELETE FROM H_ﾄｰﾎｰ発注書F"
                xSql = xSql & " WHERE 企業CD=" & xHKigyoCd & " AND 店舗CD=" & xTenpoCd
                xSql = xSql & " AND 納品日='" & xNouhinDay & "' AND 企業食材CD='" & xSyokuzaiCd & "' AND 行数=" & xLineNo
                xSql = xSql & " AND 仕入先CD=" & xJKigyoCd
                adoConn.Execute xSql

                'ﾃﾞｰﾀ登録
                xSql = " INSERT INTO H_ﾄｰﾎｰ発注書F ("
                xSql = xSql & " 企業CD,店舗CD,行数,仕入先CD,営業所CD,発注日,納品日,企業食材CD,企業食材名称,発注単価,発注単位"
                For xCol = 1 To 11
                    xSql = xSql & ",仕分店舗CD" & xCol & ",仕分店舗名" & xCol & ",発注数量" & xCol & ",発注金額" & xCol
                Next
                xSql = xSql & ",発注数量計,発注金額計,ﾕｰｻﾞID,更新日付) VALUES ("
                xSql = xSql & xHKigyoCd & "," & xTenpoCd & "," & xLineNo & "," & xJKigyoCd & "," & xEigyoCd
                xSql = xSql & ",'" & xHacchuDay & "','" & xNouhinDay & "','" & xSyokuzaiCd & "','" & xSyokuzaiNm & "'"
                xSql = xSql & ",'" & xShiwakeTenpoTanka & "','" & xShiwakeTenpoTani & "'"
                For xCol = 0 To 10
                    xSql = xSql & ",'" & xShiwakeTenpoCd(xCol) & "','" & xShiwakeTenpoNm(xCol) & "','" & xShiwakeTenpoSu(xCol) & "'"
                    xSql = xSql & ",'" & xShiwakeTenpoKingaku(xCol) & "'"
                Next
                xSql = xSql & "," & xHattyuSuKei & "," & xHattyuKingakuKei & ",'','" & xSysTime & "')"
                adoConn.Execute xSql
                agDataUpdCnt = agDataUpdCnt + 1
            End If
            
        Next
        
    Next

    '発注数量合計セット
    xSql = " UPDATE H_ﾄｰﾎｰ発注書F SET 発注数量計=発注数量合計,発注金額計=発注金額合計,ﾕｰｻﾞID='gjp150'"
    xSql = xSql & " FROM H_ﾄｰﾎｰ発注書F INNER JOIN"
    xSql = xSql & " (SELECT 企業CD,店舗CD,仕入先CD,営業所CD,納品日,企業食材CD,SUM(発注数量計) AS 発注数量合計"
    xSql = xSql & "  ,SUM(発注金額計) AS 発注金額合計"
    xSql = xSql & "  FROM H_ﾄｰﾎｰ発注書F WHERE 企業CD=" & xHKigyoCd & " AND 更新日付 ='" & xSysTime & "' AND ﾕｰｻﾞID=''"
    xSql = xSql & "  GROUP BY 企業CD,店舗CD,仕入先CD,営業所CD,納品日,企業食材CD) AS WK_合計"
    xSql = xSql & " ON  H_ﾄｰﾎｰ発注書F.企業CD=WK_合計.企業CD"
    xSql = xSql & " AND H_ﾄｰﾎｰ発注書F.店舗CD=WK_合計.店舗CD"
    xSql = xSql & " AND H_ﾄｰﾎｰ発注書F.仕入先CD=WK_合計.仕入先CD"
    xSql = xSql & " AND H_ﾄｰﾎｰ発注書F.営業所CD=WK_合計.営業所CD"
    xSql = xSql & " AND H_ﾄｰﾎｰ発注書F.納品日=WK_合計.納品日"
    xSql = xSql & " AND H_ﾄｰﾎｰ発注書F.企業食材CD=WK_合計.企業食材CD"

    adoConn.Execute xSql
    
'◇◇◇◇◇ 04/12/02 DEL By:Moto S ◇◇◇◇◇
'    adoConn.CommitTrans
'◇◇◇◇◇ 04/12/02 DEL By:Moto E ◇◇◇◇◇
        
    afInsDb = True
    
Exit Function

Err_Proc:
'◇◇◇◇◇ 04/12/02 DEL By:Moto S ◇◇◇◇◇
'    adoConn.RollbackTrans
'◇◇◇◇◇ 04/12/02 DEL By:Moto E ◇◇◇◇◇
    dbErrDescription = Replace(Err.Description, "'", "")
    Call asErrorSet(dbErrDescription & " SQL:" & xSql, "afInsDb")
    On Error GoTo 0
    
End Function
''Private Function afInsDb_up(ByRef pDat() As String) As Boolean
'''************************************************************************
'''*  関数名　　: afInsDb
'''*  版数　　　: 001
'''*  機能概要　: DB登録
'''*  引数　　　: pDat():対象ﾃﾞｰﾀ
'''*  戻り値　　: True:成功 false:失敗
'''*  備考　　　:
'''*  更新履歴　: 2004/04/29 Ver 001 版数を001とする  by 山村
'''************************************************************************
''Dim xSql As String                  'SQL
''Dim xRow As Integer
''Dim xCol As Integer
''Dim xTemp As Variant
''Dim xLoop As Integer
''
''Dim xSysTime As String              '更新日付
''
''Dim xHKigyoCd As Long               '発注企業CD
''Dim xTenpoCd As Long                '店舗CD
''Dim xEigyoCd As Long                '営業所CD
''Dim xLineNo As Integer              '行番号
''Dim xJKigyoCd As Long               '受注企業CD
''Dim xHacchuDay As String            '発注日
''Dim xNouhinDay As String            '納品日
''Dim xSyokuzaiCd As String           '企業食材CD
''Dim xSyokuzaiNm As String           '企業食材名称
''Dim xHattyuSuKei As String          '発注数量合計
''Dim xShiwakeTenpoCd(10) As String   '仕分店舗CD
''Dim xShiwakeTenpoNm(10) As String   '仕分店舗名称
''Dim xShiwakeTenpoSu(10) As String   '仕分店舗発注数
''
''On Error GoTo Err_Proc
''
''    afInsDb = False
''    agDataUpdCnt = 0
''
''    xSysTime = Format(Now, "yyyy/mm/dd hh:nn:ss")
''
''    xLoop = cGetArrayCount2(pDat) - 1
''
''    adoConn.BeginTrans
''
''    For xRow = 0 To xLoop
''        '配列⇒変数ﾃﾞｰﾀｾｯﾄ
''        xHKigyoCd = Mid(pDat(xRow), 4, 8)             '発注企業CD
''        xTenpoCd = Mid(pDat(xRow), 12, 4)             '店舗CD
''        xLineNo = Mid(pDat(xRow), 16, 2)              '行番号
''        xJKigyoCd = Mid(pDat(xRow), 18, 8)            '受注企業CD
''        If asErrorGyosyaChk(CLng(xJKigyoCd)) Then
''            xHacchuDay = Mid(pDat(xRow), 26, 4) & "/" & Mid(pDat(xRow), 30, 2) & "/" & Mid(pDat(xRow), 32, 2)   '発注日
''            xNouhinDay = Mid(pDat(xRow), 34, 4) & "/" & Mid(pDat(xRow), 38, 2) & "/" & Mid(pDat(xRow), 40, 2)   '納品日
''            xSyokuzaiCd = Mid(pDat(xRow), 42, 13)         '企業食材CD
''            xSyokuzaiNm = Mid(pDat(xRow), 55, 40)         '企業食材名称
''            xHattyuSuKei = Mid(pDat(xRow), 95, 7)         '発注数量合計
''            For xCol = 0 To 10
''                xShiwakeTenpoCd(xCol) = Mid(pDat(xRow), 102 + xCol * 23, 8) '仕分店舗CD
''                xShiwakeTenpoNm(xCol) = Mid(pDat(xRow), 110 + xCol * 23, 8) '仕分店舗名称
''                xShiwakeTenpoSu(xCol) = Mid(pDat(xRow), 118 + xCol * 23, 7) '仕分店舗発注数
''            Next
''            xTemp = 0
''            Call cDaoGetData("M_仕入先営業所設定", "営業所CD", "企業CD=" & xHKigyoCd & " AND 店舗CD=" & xTenpoCd & " AND 仕入先CD=" & xJKigyoCd, xTemp)
''            xEigyoCd = CLng(xTemp)
''            'ﾃﾞｰﾀ削除
''            xSql = " DELETE FROM H_ﾄｰﾎｰ発注書F WHERE 企業CD=" & xHKigyoCd & " AND 店舗CD=" & xTenpoCd
''            xSql = xSql & " AND 納品日='" & xNouhinDay & "' AND 企業食材CD='" & xSyokuzaiCd & "' AND 行数=" & xLineNo
''            adoConn.Execute xSql
''
''            'ﾃﾞｰﾀ登録
''            xSql = " INSERT INTO H_ﾄｰﾎｰ発注書F ("
''            xSql = xSql & " 企業CD,店舗CD,行数,仕入先CD,営業所CD,発注日,納品日,企業食材CD,企業食材名称"
''            For xCol = 1 To 11
''                xSql = xSql & ",仕分店舗CD" & xCol & ",仕分店舗名" & xCol & ",発注数量" & xCol
''            Next
''            xSql = xSql & ",発注数量計,ﾕｰｻﾞID,更新日付) VALUES ("
''            xSql = xSql & xHKigyoCd & "," & xTenpoCd & "," & xLineNo & "," & xJKigyoCd & "," & xEigyoCd
''            xSql = xSql & ",'" & xHacchuDay & "','" & xNouhinDay & "','" & xSyokuzaiCd & "','" & xSyokuzaiNm & "'"
''            For xCol = 0 To 10
''                xSql = xSql & ",'" & xShiwakeTenpoCd(xCol) & "','" & xShiwakeTenpoNm(xCol) & "','" & xShiwakeTenpoSu(xCol) & "'"
''            Next
''            xSql = xSql & "," & xHattyuSuKei & ",'','" & xSysTime & "')"
''            adoConn.Execute xSql
''            agDataUpdCnt = agDataUpdCnt + 1
''        End If
''    Next
''
''    xSql = " UPDATE H_ﾄｰﾎｰ発注書F SET 発注数量計=発注数量合計,ﾕｰｻﾞID='gjp150'"
''    xSql = xSql & " FROM H_ﾄｰﾎｰ発注書F INNER JOIN"
''    xSql = xSql & " (SELECT 企業CD,店舗CD,仕入先CD,営業所CD,納品日,企業食材CD,SUM(発注数量計) AS 発注数量合計"
''    xSql = xSql & "  FROM H_ﾄｰﾎｰ発注書F WHERE 企業CD=" & xHKigyoCd & " AND 更新日付 ='" & xSysTime & "' AND ﾕｰｻﾞID=''"
''    xSql = xSql & "  GROUP BY 企業CD,店舗CD,仕入先CD,営業所CD,納品日,企業食材CD) AS WK_合計"
''    xSql = xSql & " ON  H_ﾄｰﾎｰ発注書F.企業CD=WK_合計.企業CD"
''    xSql = xSql & " AND H_ﾄｰﾎｰ発注書F.店舗CD=WK_合計.店舗CD"
''    xSql = xSql & " AND H_ﾄｰﾎｰ発注書F.仕入先CD=WK_合計.仕入先CD"
''    xSql = xSql & " AND H_ﾄｰﾎｰ発注書F.営業所CD=WK_合計.営業所CD"
''    xSql = xSql & " AND H_ﾄｰﾎｰ発注書F.納品日=WK_合計.納品日"
''    xSql = xSql & " AND H_ﾄｰﾎｰ発注書F.企業食材CD=WK_合計.企業食材CD"
''
''    adoConn.Execute xSql
''
''    adoConn.CommitTrans
''
''    afInsDb = True
''
''Exit Function
''
''Err_Proc:
''    adoConn.RollbackTrans
''    dbErrDescription = Replace(Err.Description, "'", "")
''    Call asErrorSet(dbErrDescription, "afInsDb")
''    On Error GoTo 0
''
''End Function
Private Sub asErrorGyosyaSet(ByRef pGyosya As Long)
'********************************************************************************
'*  関数名　　: asErrorGyosyaSet
'*  版数　　　: 001
'*  機能概要　: ｴﾗｰ業者ｾｯﾄ
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2004/04/29 Ver 001 版数を001とする  by 山村
'********************************************************************************
Dim xCnt As Long
Dim xIdx As Integer

    xCnt = cGetArrayCount2(agstrErrGyosya)
    For xIdx = 0 To xCnt - 1
        If CLng(agstrErrGyosya(xIdx)) = pGyosya Then Exit Sub
    Next
    ReDim Preserve agstrErrGyosya(xCnt)
    agstrErrGyosya(xCnt) = pGyosya
    
End Sub
Private Function asErrorGyosyaChk(ByRef pGyosya As Long) As Boolean
'********************************************************************************
'*  関数名　　: asErrorGyosyaChk
'*  版数　　　: 001
'*  機能概要　: ｴﾗｰ業者ﾁｪｯｸ
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2004/04/29 Ver 001 版数を001とする  by 山村
'********************************************************************************
Dim xCnt As Long
Dim xIdx As Integer

    asErrorGyosyaChk = False
    
    xCnt = cGetArrayCount2(agstrErrGyosya)
    For xIdx = 0 To xCnt - 1
        If CLng(agstrErrGyosya(xIdx)) = pGyosya Then Exit Function
    Next
    
    asErrorGyosyaChk = True
    
End Function

Private Sub asErrorSet(pMsg As Variant, pFnc As String)
'********************************************************************************
'*  関数名　　: asErrorSet
'*  版数　　　: 001
'*  機能概要　: ｴﾗｰﾒｯｾｰｼﾞｾｯﾄ
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2004/04/29 Ver 001 版数を001とする  by 山村
'********************************************************************************
Dim xCnt As Long

    xCnt = cGetArrayCount2(agstrError)
    ReDim Preserve agstrError(xCnt)
    agstrError(xCnt) = Replace(pMsg, "'", "")
    
'◇◇◇◇◇ 04/11/29 ADD By:Moto S ◇◇◇◇◇
'    Call asErrorLog_text(150, Replace(pMsg, "'", ""), "err_gjp150")
    Call csPutLog(Replace(pMsg, "'", ""), pFnc, "Err_gjp150", 1)
'◇◇◇◇◇ 04/11/29 ADD By:Moto E ◇◇◇◇◇
    
End Sub

Private Sub apSetErrForUser(pMsg As Variant)
'********************************************************************************
'*  関数名　　: apSetErrForUser
'*  版数　　　: 001
'*  機能概要　: エラーメッセージ配列にエラーメッセージを格納
'*  引数　　　: pMsg : エラーメッセージ
'*  戻り値　　: なし
'*  備考　　　: 'ユーザ宛ﾒｯｾｰｼﾞ格納用
'*  更新履歴　: 2004/04/29 Ver 001 版数を001とする  by 山村
'********************************************************************************
Dim xCnt As Integer

    xCnt = cGetArrayCount2(agstrUserErr)
    ReDim Preserve agstrUserErr(xCnt)
    agstrUserErr(xCnt) = Replace(pMsg, "'", "")
    
End Sub

Sub asSetLogData(apstrST As String, apstrET As String)
'************************************************************************
'*  関数名　　: asSetLogData()
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ作成
'*  引数　　　:
'*  戻り値　　:
'*  備考　　　:
'*  更新履歴　: 2004/04/29 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xIdx As Long
Dim xCnt As Long
    
    xCnt = cGetArrayCount2(agstrError)
    
    If xCnt <> 0 Then
        ReDim Preserve agstrLogData(6, xCnt + 4)
        For xIdx = 0 To UBound(agstrLogData, 2)
            agstrLogData(0, xIdx) = CON_PGID             'ﾌﾟﾛｸﾞﾗﾑID
            agstrLogData(1, xIdx) = agAspitMail    'ﾒｰﾙｱﾄﾞﾚｽ
            agstrLogData(2, xIdx) = ""                  'ﾌｧｲﾙ名
            agstrLogData(3, xIdx) = xIdx                '行番号
            agstrLogData(4, xIdx) = ""                  '企業名
            agstrLogData(5, xIdx) = ""                  '営業所名
            
            'ﾒｯｾｰｼﾞ
            Select Case xIdx
            Case 0
                agstrLogData(6, xIdx) = "～店舗仕分データ更新(FTP)_異常終了～"   'subject
            Case 1
                agstrLogData(6, xIdx) = "データ更新処理で以下のエラーが発生しました"
            Case xCnt + 2
                agstrLogData(6, xIdx) = "処理開始時間：" & apstrST
            Case xCnt + 3
                agstrLogData(6, xIdx) = "処理終了時間：" & apstrET
            Case xCnt + 4
                agstrLogData(6, xIdx) = "データ更新処理は､上記エラーの為失敗しました"
                agstrLogData(3, xIdx) = 99999           '行番号
            Case Else
                agstrLogData(6, xIdx) = agstrError(xIdx - 2)
            End Select
        Next
    Else
        ReDim Preserve agstrLogData(6, 3)
        For xIdx = 0 To UBound(agstrLogData, 2)
            agstrLogData(0, xIdx) = CON_PGID             'ﾌﾟﾛｸﾞﾗﾑID
            agstrLogData(1, xIdx) = agAspitMail    'ﾒｰﾙｱﾄﾞﾚｽ
            agstrLogData(2, xIdx) = ""                  'ﾌｧｲﾙ名
            agstrLogData(3, xIdx) = xIdx                '行番号
            agstrLogData(4, xIdx) = ""                  '企業名
            agstrLogData(5, xIdx) = ""                  '営業所名
            'ﾒｯｾｰｼﾞ
            Select Case xIdx
            Case 0
                agstrLogData(6, xIdx) = "～店舗仕分データ更新(FTP)_結果報告～"   'subject
            Case 1
                agstrLogData(6, xIdx) = "正常終了"
            Case 2
                agstrLogData(6, xIdx) = "処理開始時間：" & apstrST
            Case 3
                agstrLogData(6, xIdx) = "処理終了時間：" & apstrET
                agstrLogData(3, xIdx) = 99999           '行番号
            End Select
        Next
    End If
    
End Sub


Sub asMailToUser(ByRef pDataCnt As Integer)
'************************************************************************
'*  関数名　　: asMailToUser()
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ作成
'*  引数　　　:
'*  戻り値　　:
'*  備考　　　:
'*  更新履歴　: 2004/04/29 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xIdx As Long
Dim xCnt As Long
    
    xCnt = cGetArrayCount2(agstrUserErr)
    
    If xCnt <> 0 Then
        ReDim Preserve agstrUserMail(6, xCnt + 1)
        For xIdx = 0 To UBound(agstrUserMail, 2)
            agstrUserMail(0, xIdx) = CON_PGID            'ﾌﾟﾛｸﾞﾗﾑID
            agstrUserMail(1, xIdx) = agComMail           'ﾒｰﾙｱﾄﾞﾚｽ
            agstrUserMail(2, xIdx) = ""                  'ﾌｧｲﾙ名
            agstrUserMail(3, xIdx) = xIdx                '行番号
            agstrUserMail(4, xIdx) = agComNm             '企業名
            agstrUserMail(5, xIdx) = ""                  '営業所名
            
            'ﾒｯｾｰｼﾞ
            Select Case xIdx
            Case 0
                agstrUserMail(6, xIdx) = "～店舗仕分データ更新(FTP)_異常終了～"   'subject
            Case xCnt + 1
                agstrUserMail(6, xIdx) = "データ入力件数=" & pDataCnt & "件 発生エラー件数=" & xCnt & "件 更新件数=" & agDataUpdCnt & "件"
                agstrUserMail(3, xIdx) = 99999           '行番号
            Case Else
                agstrUserMail(6, xIdx) = agstrUserErr(xIdx - 1)
            End Select
        Next
    Else
        ReDim Preserve agstrUserMail(6, 1)
        For xIdx = 0 To UBound(agstrUserMail, 2)
            agstrUserMail(0, xIdx) = CON_PGID            'ﾌﾟﾛｸﾞﾗﾑID
            agstrUserMail(1, xIdx) = agComMail           'ﾒｰﾙｱﾄﾞﾚｽ
            agstrUserMail(2, xIdx) = ""                  'ﾌｧｲﾙ名
            agstrUserMail(3, xIdx) = xIdx                '行番号
            agstrUserMail(4, xIdx) = agComNm             '企業名
            agstrUserMail(5, xIdx) = ""                  '営業所名
            'ﾒｯｾｰｼﾞ
            Select Case xIdx
            Case 0
                agstrUserMail(6, xIdx) = "～店舗仕分データ更新(FTP)_結果報告～"   'subject
            Case 1
                agstrUserMail(3, xIdx) = 99999           '行番号
                agstrUserMail(6, xIdx) = "データ入力件数=" & pDataCnt & "件 更新件数=" & agDataUpdCnt & "件"
            End Select
        Next
    End If
    
End Sub

Private Function afInsDb_Tenpo() As Boolean
'************************************************************************
'*  関数名　　: afInsDb_Tenpo
'*  版数　　　: 001
'*  機能概要　: DB登録(店舗仕分Ｆ)
'*  引数　　　: pDat():対象ﾃﾞｰﾀ
'*  戻り値　　: True:成功 false:失敗
'*  備考　　　:
'*  更新履歴　: 2004/11/30 Ver 001 版数を001とする  by:Moto
'*  更新履歴  : Rev 24.02.14 V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） マルチスレッド対応 by 廣瀬
'************************************************************************
Dim xSql            As String   'SQL
Dim xRow            As Integer
Dim xCol            As Integer
Dim xTemp           As Variant
Dim xLoop           As Integer
Dim agArrTemp()     As String
Dim agArrData()     As String

Dim xSysTime        As String   '更新日付

Dim xHKigyoCd       As Long     '発注企業CD
Dim xTenpoCd        As Long     '店舗CD
Dim xEigyoCd        As Long     '営業所CD
Dim xLineNo         As Integer  '行番号
Dim xJKigyoCd       As Long     '受注企業CD
Dim xHacchuDay      As String   '発注日
Dim xNouhinDay      As String   '納品日
Dim xSyokuzaiCd     As String   '企業食材CD
Dim xSyokuzaiNm     As String   '企業食材名称
Dim xHattyuSuKei    As String   '発注数量合計
Dim xShiwakeTenpoCd As String   '仕分店舗CD
Dim xShiwakeTenpoNm As String   '仕分店舗名称
Dim xShiwakeTenpoKn As String   '仕分店舗名称カナ
Dim xShiwakeTenpoSu As String   '仕分店舗発注数

Dim xShiwakeTenpoTanka As String    '仕分店舗発注単価
Dim xShiwakeTenpoTani As String     '仕分店舗発注単位
Dim xShiwakeTenpoKingaku As String  '仕分店舗発注金額
    
On Error GoTo Err_Proc

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afInsDb_Tenpo", "H_店舗仕分Ｆ登録", "gjp150", CInt(agLogFlg))

    afInsDb_Tenpo = False
    agDataUpdCnt = 0
    
    xSysTime = Format(Now, "yyyy/mm/dd hh:nn:ss")
    
    xSql = " SELECT 企業CD,店舗CD,仕入先CD,営業所CD,発注日,納品日," & _
           " 仕分店舗CD,仕分店舗名カナ,仕分店舗名," & _
           " 企業食材CD,企業食材名称,発注数量,発注単価,発注単位,発注金額" & _
           " FROM WH_店舗仕分F" & _
           " WHERE 企業CD = " & agComCd & _
           " ORDER BY 企業CD,店舗CD,仕入先CD,営業所CD,納品日,仕分店舗CD,企業食材CD"
           
'    If cDaoSel2Mem(xSql, agArrData()) <> SQL_SUCCESS Then
'        GoTo Err_Proc
'    End If
'
'    xLoop = dbRecCnt
        
    Select Case cDaoSel2Mem(xSql, agArrData())
    Case SQL_SUCCESS
        xLoop = dbRecCnt
    Case SQL_DATA_NONE
        xLoop = 0
    Case SQL_NG
        GoTo Err_Proc
    End Select
    
'◇◇◇◇◇ 04/12/02 DEL By:Moto S ◇◇◇◇◇
'    adoConn.BeginTrans
'◇◇◇◇◇ 04/12/02 DEL By:Moto E ◇◇◇◇◇
    
    For xRow = 0 To xLoop - 1
        '配列⇒変数ﾃﾞｰﾀｾｯﾄ
        xHKigyoCd = agArrData(0, xRow)      '発注企業CD
        xTenpoCd = agArrData(1, xRow)       '店舗CD
        xJKigyoCd = agArrData(2, xRow)      '受注企業CD
        xEigyoCd = agArrData(3, xRow)       '営業所CD
        xHacchuDay = agArrData(4, xRow)     '発注日
        xNouhinDay = agArrData(5, xRow)     '納品日
        xShiwakeTenpoCd = agArrData(6, xRow) '仕分店舗CD
        xShiwakeTenpoKn = agArrData(7, xRow) '仕分店舗名称カナ
        xShiwakeTenpoNm = agArrData(8, xRow) '仕分店舗名称
        xSyokuzaiCd = agArrData(9, xRow)     '企業食材CD
        xSyokuzaiNm = agArrData(10, xRow)    '企業食材名称
        xShiwakeTenpoSu = agArrData(11, xRow)       '仕分店舗発注数
        xShiwakeTenpoTanka = agArrData(12, xRow)    '仕分店舗発注単価
        xShiwakeTenpoTani = agArrData(13, xRow)     '仕分店舗発注単位
        xShiwakeTenpoKingaku = agArrData(14, xRow)  '仕分店舗発注金額
            
'レスポンス改善 2005/11/02 yamamura --s
        'データ削除
        xSql = " DELETE FROM H_店舗仕分F WHERE 企業CD=" & xHKigyoCd & " AND 店舗CD=" & xTenpoCd
'        xSql = xSql & " AND 納品日='" & xNouhinDay & "' AND 企業食材CD='" & xSyokuzaiCd & "' AND 仕分店舗CD=" & xShiwakeTenpoCd
        xSql = xSql & " AND 納品日='" & xNouhinDay & "' AND 企業食材CD='" & xSyokuzaiCd & "' AND 仕分店舗CD='" & xShiwakeTenpoCd & "'"
        adoConn.Execute xSql
        
'レスポンス改善 2005/11/02 yamamura --e


        'ﾃﾞｰﾀ登録
        xSql = " INSERT INTO H_店舗仕分F ("
        xSql = xSql & " 企業CD,店舗CD,仕入先CD,営業所CD,発注日,納品日,企業食材CD,企業食材名称"
        xSql = xSql & ",仕分店舗CD,仕分店舗名カナ,仕分店舗名,発注数量,発注単価,発注単位,発注金額,ﾕｰｻﾞID,更新日付) VALUES ("
        xSql = xSql & xHKigyoCd & "," & xTenpoCd & "," & xJKigyoCd & "," & xEigyoCd
        xSql = xSql & ",'" & xHacchuDay & "','" & xNouhinDay & "','" & xSyokuzaiCd & "','" & xSyokuzaiNm & "'"
        xSql = xSql & ",'" & xShiwakeTenpoCd & "','" & xShiwakeTenpoKn & "','" & xShiwakeTenpoNm & "','" & xShiwakeTenpoSu & "'"
        xSql = xSql & ",'" & xShiwakeTenpoTanka & "','" & xShiwakeTenpoTani & "','" & xShiwakeTenpoKingaku & "'"
        xSql = xSql & ",'gjp150','" & xSysTime & "')"
        adoConn.Execute xSql
        agDataUpdCnt = agDataUpdCnt + 1
    Next
    
'◇◇◇◇◇ 04/12/02 DEL By:Moto S ◇◇◇◇◇
'    adoConn.CommitTrans
'◇◇◇◇◇ 04/12/02 DEL By:Moto E ◇◇◇◇◇
        
    afInsDb_Tenpo = True
    
Exit Function

Err_Proc:
'◇◇◇◇◇ 04/12/02 DEL By:Moto S ◇◇◇◇◇
'    adoConn.RollbackTrans
'◇◇◇◇◇ 04/12/02 DEL By:Moto E ◇◇◇◇◇
    dbErrDescription = Replace(Err.Description, "'", "")
    Call asErrorSet(dbErrDescription & " SQL:" & xSql, "afInsDb_Tenpo")
    On Error GoTo 0
    
End Function

Private Function afInsWDb(ByRef pDat() As String) As Boolean
'************************************************************************
'*  関数名　　: afInsWDb
'*  版数　　　: 001
'*  機能概要　: WH_店舗仕分Fへ登録
'*  引数　　　: pDat():対象ﾃﾞｰﾀ
'*  戻り値　　: True:成功 false:失敗
'*  備考　　　:
'*  更新履歴　: 2004/04/29 Ver 001 版数を001とする  by 山村
'*  更新履歴　: 2004/12/01 Ver 002 Wテーブルへ一時保存  by Moto
'*  更新履歴  : Rev 24.02.14 V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） マルチスレッド対応 by 廣瀬
'************************************************************************
Dim xSql As String                  'SQL
Dim xRow As Integer
Dim xTemp As Variant
Dim xLoop As Integer

Dim xSysTime As String              '更新日付

Dim xHKigyoCd As Long               '発注企業CD
Dim xTenpoCd As Long                '店舗CD
Dim xEigyoCd As Long                '営業所CD
Dim xJKigyoCd As Long               '受注企業CD
Dim xHacchuDay As String            '発注日
Dim xNouhinDay As String            '納品日
Dim xSyokuzaiCd As String           '企業食材CD
Dim xSyokuzaiNm As String           '企業食材名称
Dim xShiwakeTenpoCd As String       '仕分店舗CD
Dim xShiwakeTenpoKn As String       '仕分店舗名称カナ
Dim xShiwakeTenpoNm As String       '仕分店舗名称
Dim xShiwakeTenpoSu As String       '仕分店舗発注数
    
Dim xShiwakeTenpoTanka As String    '仕分店舗発注単価
Dim xShiwakeTenpoTani As String     '仕分店舗発注単位
Dim xShiwakeTenpoKingaku As String  '仕分店舗発注金額

Dim xDelCnt As Integer              'WK削除件数
    
On Error GoTo Err_Proc

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afInsWDb", "ﾒﾓﾘ→TEMPﾃｰﾌﾞﾙ(WH_店舗仕分F)", "gjp150", CInt(agLogFlg))
    
    afInsWDb = False
    agDataUpdCnt = 0
    
    xSysTime = Format(Now, "yyyy/mm/dd hh:nn:ss")
    
    xLoop = cGetArrayCount2(pDat) - 1
    
'◇◇◇◇◇ 04/12/02 DEL By:Moto S ◇◇◇◇◇
'    adoConn.BeginTrans
'◇◇◇◇◇ 04/12/02 DEL By:Moto E ◇◇◇◇◇
    
    'WH_店舗仕分Fﾃﾞｰﾀ削除
    xSql = " DELETE FROM WH_店舗仕分F WHERE 企業CD = " & agComCd
    adoConn.Execute xSql
    
    For xRow = 0 To xLoop
        '配列⇒変数ﾃﾞｰﾀｾｯﾄ
        xHKigyoCd = Mid(pDat(xRow), 4, 8)             '発注企業CD
        xTenpoCd = Mid(pDat(xRow), 12, 4)             '店舗CD
        xJKigyoCd = Mid(pDat(xRow), 16, 8)            '受注企業CD
        If asErrorGyosyaChk(CLng(xJKigyoCd)) Then
            xHacchuDay = Mid(pDat(xRow), 24, 4) & "/" & Mid(pDat(xRow), 28, 2) & "/" & Mid(pDat(xRow), 30, 2)   '発注日
            xNouhinDay = Mid(pDat(xRow), 32, 4) & "/" & Mid(pDat(xRow), 36, 2) & "/" & Mid(pDat(xRow), 38, 2)   '納品日
            xSyokuzaiCd = Mid(pDat(xRow), 40, 13)               '企業食材CD
            'xSyokuzaiNm = Mid(pDat(xRow), 53, 40)               '企業食材名称
            xSyokuzaiNm = afMidByte(pDat(xRow), 53, 40)               '企業食材名称
            'xShiwakeTenpoSu = Mid(pDat(xRow), 93, 7)            '仕分店舗発注数
            xShiwakeTenpoSu = afMidByte(pDat(xRow), 93, 7)            '仕分店舗発注数
            'xShiwakeTenpoCd = Mid(pDat(xRow), 100, 8)           '仕分店舗CD
            xShiwakeTenpoCd = afMidByte(pDat(xRow), 100, 8)           '仕分店舗CD
            'xShiwakeTenpoKn = Mid(pDat(xRow), 108, 15)          '仕分店舗名称カナ
            xShiwakeTenpoKn = afMidByte(pDat(xRow), 108, 15)          '仕分店舗名称カナ
''            xShiwakeTenpoNm = Mid(pDat(xRow), 123, 50)
            xShiwakeTenpoNm = afMidByte(pDat(xRow), 123, 50)          '仕分店舗名称
            xShiwakeTenpoNm = Trim(xShiwakeTenpoNm)
            xShiwakeTenpoTanka = afMidByte(pDat(xRow), 173, 9)        '仕分店舗発注単価
            xShiwakeTenpoTanka = afMidByte(xShiwakeTenpoTanka, 1, 7) & "." & afMidByte(xShiwakeTenpoTanka, 8, 2)
            xShiwakeTenpoTani = afMidByte(pDat(xRow), 182, 8)         '仕分店舗発注単位
            xShiwakeTenpoKingaku = afMidByte(pDat(xRow), 190, 10)     '仕分店舗発注金額
            
''            xShiwakeTenpoSu = Mid(pDat(xRow), 159 - LenB(StrConv(xShiwakeTenpoNm, vbFromUnicode)) + 50, 7)       '仕分店舗発注数
            xTemp = 0
            Call cDaoGetData("M_仕入先営業所設定", "営業所CD", "企業CD=" & xHKigyoCd & " AND 店舗CD=" & xTenpoCd & " AND 仕入先CD=" & xJKigyoCd, xTemp)
            xEigyoCd = CLng(xTemp)
            
'◇◇◇◇◇ 【注意】 重複ﾁｪｯｸ追加 ◇◇◇◇◇
            'WH_店舗仕分Fﾃﾞｰﾀ削除
            xDelCnt = 0
            xSql = " DELETE FROM WH_店舗仕分F"
            xSql = xSql & " WHERE 企業CD=" & xHKigyoCd & " AND 店舗CD=" & xTenpoCd
            xSql = xSql & " AND 納品日='" & xNouhinDay & "' AND 企業食材CD='" & xSyokuzaiCd & "' AND 仕分店舗CD=" & xShiwakeTenpoCd
            adoConn.Execute xSql, xDelCnt
            If xDelCnt > 0 Then
            'Key重複データの場合、エラーとしてメール送信
                Call apSetErrForUser("重複エラー　店舗CD：" & xTenpoCd & "　納品日：" & xNouhinDay & "　企業食材コード：" & xSyokuzaiCd & "　仕分店舗コード：" & xShiwakeTenpoCd)
            End If
'◇◇◇◇◇ 【注意】 重複ﾁｪｯｸ追加 ◇◇◇◇◇
            
            'ﾃﾞｰﾀ登録
            xSql = " INSERT INTO WH_店舗仕分F ("
            xSql = xSql & " 企業CD,店舗CD,仕入先CD,営業所CD,発注日,納品日,企業食材CD,企業食材名称"
            xSql = xSql & ",仕分店舗CD,仕分店舗名カナ,仕分店舗名,発注数量,発注単価,発注単位,発注金額,ﾕｰｻﾞID,更新日付) VALUES ("
            xSql = xSql & xHKigyoCd & "," & xTenpoCd & "," & xJKigyoCd & "," & xEigyoCd
            xSql = xSql & ",'" & xHacchuDay & "','" & xNouhinDay & "','" & xSyokuzaiCd & "','" & xSyokuzaiNm & "'"
            xSql = xSql & ",'" & xShiwakeTenpoCd & "','" & xShiwakeTenpoKn & "','" & xShiwakeTenpoNm & "'"
            xSql = xSql & ",'" & xShiwakeTenpoSu & "','" & xShiwakeTenpoTanka & "','" & xShiwakeTenpoTani & "'"
            xSql = xSql & ",'" & xShiwakeTenpoKingaku & "','gjp150','" & xSysTime & "')"
            adoConn.Execute xSql
            agDataUpdCnt = agDataUpdCnt + 1
        End If
    Next
    
'◇◇◇◇◇ 04/12/02 DEL By:Moto S ◇◇◇◇◇
'    adoConn.CommitTrans
'◇◇◇◇◇ 04/12/02 DEL By:Moto E ◇◇◇◇◇
        
    afInsWDb = True
    
Exit Function

Err_Proc:
'◇◇◇◇◇ 04/12/02 DEL By:Moto S ◇◇◇◇◇
'    adoConn.RollbackTrans
'◇◇◇◇◇ 04/12/02 DEL By:Moto E ◇◇◇◇◇
    dbErrDescription = Replace(Err.Description, "'", "")
    Call asErrorSet(dbErrDescription & " SQL:" & xSql, "afInsWDb")
    On Error GoTo 0
    
End Function

Public Function afMidByte(ByVal vString As String, ByVal vStart As Long, ByVal vByteCount As Variant) As String
'************************************************************************
'*  関数名　　: afMidByte
'*  版数　　　: 001
'*  機能概要　: mid関数のバイト版
'*  引数　　　: vString    : 対象文字列
'*      　　　: vStart     : 切り取り開始位置
'*      　　　: vByteCount : 切り取りﾊﾞｲﾄ数
'*  戻り値　　: True:成功 false:失敗
'*  備考　　　:
'*  更新履歴　: 2009/04/10 rev 9.4.10 新規作成 by大庭
'************************************************************************

        afMidByte = StrConv(MidB(StrConv(vString, vbFromUnicode), vStart, vByteCount), vbUnicode)

End Function
