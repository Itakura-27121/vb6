Attribute VB_Name = "gnp080"
Option Explicit
'************************************************************************
'*  処理名　　: ＡＰ処理自動実行
'*  版数　　　: 001
'*  処理概要　: APファイルを検索し、存在した場合各PGを実行する。
'*  　　　　　:
'*  　　　　　: 食材データ(apsyokuzai*.*)が存在した場合
'*  　　　　　:  --> 食材マスタ更新(GNP010) → 食材未承認データ抽出(GNP020)
'*  　　　　　:
'*  　　　　　: 検品データ(apkenpin*.*)が存在した場合
'*  　　　　　:  --> 検品データ更新(GNP040) → 出荷確定データ抽出(GNP070) → アンマッチデータ抽出(GNP050)
'*  　　　　　:
'*  　　　　　: 発注データ(aphacyu*.*)が存在した場合
'*  　　　　　:  --> 発注データ更新(GNP030) → 店舗仕分データ更新(GJP150)
'*  備考　　　:
'*  更新履歴　: 2003/01/27 Ver 001 版数を001とする  by 不老
'*  更新履歴　: 2003/06/26 Ver 3.6.27 複数企業対応  by 藤田
'*  更新履歴　: 2004/01/16 Ver 4.1.16 発注データ更新時のｽﾃｰﾀｽ管理追加 By 山村
'*  更新履歴　: 2005/01/06 Ver 5.1.6 ﾛｸﾞの吐出部修正，INIによりﾛｸﾞの吐出し制御 By 山村
'*  更新履歴　: 2009/11/05 Ver 9.11.5 ﾓｰﾄﾞ対応(検品の処理遅れ等により発注の遅れを防ぐ) By 山村
'*  更新履歴　: 2015/05/19 Ver 15.5.19 PermissionDenied発生時の対応(保守) by 樋野
'*            : 2020/01/12 Ver 20.1.12 フォルダ有無判定の修正 by 鈴木
'*            : Rev 20.3.2 No.100 日配品発注データ障害対応(s-1049) L_ﾊﾞｯﾁ管理F登録追加 by tamura
'*            : Rev 23.8.8 V2A9-488 トーホー様買掛システム（1次フェーズ）（s-1190）by 山下
'************************************************************************

Const cPGID As String = "gnp080"   'ﾌﾟﾛｸﾞﾗﾑID

Private agIniInterval As Long       '検索インターバル
Private agIniStart As Long          '検索開始時間
Private agIniEnd As Long            '検索終了時間
Private agFtpPath As String         '受信パス
Private agStrKcd As String          '受信パス(企業CD)
Private agMsg As String             'メッセージ
Private agLogFlg As String          'ﾛｸﾞ出力ﾌﾗｸﾞ
Private agFtpNewFlag As String      'M_FTP企業管理,M_FTP企業管理_新の切り替えフラグ
Private apMode As Integer           'ﾓｰﾄﾞ(0:全件、1:発注系、2:マスタ系、3:検品系)
Private apstrStartTime As String    '起動時間
Private apstrEndTime As String      '終了時間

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

'************************************************************************
'* メイン
'************************************************************************
Private Sub Main()

Dim xSql As String          'SQL文
Dim xRow As Integer         'ﾚｺｰﾄﾞ件数
Dim xRowOld As Integer      'M_FTP企業管理のレコード数
Dim xIdx As Integer         'ｶｳﾝﾀ
Dim xResult As Integer      '検索結果
Dim xKigyoInfo() As String  '企業情報
Dim xTbl() As String
Dim xNow As Long
Dim xRet As Boolean
Dim xProgramIdMode As String    'L_ﾊﾞｯﾁ管理F登録用プログラムID (gnp080_引数(引数なしは0))

    apstrStartTime = Format(Now, "yyyy/mm/dd hh:nn:ss") '起動時間取得

    agLogFlg = Trim(INIGetSettingString("LOG", "GNP080", CurDir & "\CONST.INI"))
    If agLogFlg = "" Then agLogFlg = "0"
    
    'ｺﾏﾝﾄﾞ引数取得 2009/11/05 山村
    If Command = "" Then
        apMode = 0
    Else
        apMode = CInt(Command)
    End If
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("Main", "処理開始", "gnp080", CInt(agLogFlg))
    Call csPutLog("Main", "処理MODE:" & apMode, "gnp080", CInt(agLogFlg))
    
    '二重起動チェック　→ﾓｰﾄﾞ対応の為不要
'    If Not cAppDupChk() Then
'        Call csPutLog("cAppDupChk", "2重起動ｴﾗｰ", "Err_gnp080")
'        agMsg = Format(Now(), "yyyy/mm/dd hh:nn:ss") & "　二重起動エラー"
'        Call asTextOut("E", agMsg)
'        End
'    End If
    
    'INIファイル情報取得
    If Not afGetIni() Then
        'ｴﾗｰになりえないはず・・・。
'        agMsg = Format(Now(), "yyyy/mm/dd hh:nn:ss") & " INIファイル情報取得エラー"
'        Call asTextOut("E", agMsg)
        End
    End If
    
    'データベース接続処理
    If Not cfConnectDatabase() Then
        Call csPutLog("cfConnectDatabase", "ﾃﾞｰﾀﾍﾞｰｽ接続ｴﾗｰ", "Err_gnp080")
'        Call asErrorLog_gnp080("cfConnectDatabase", "DB接続ｴﾗｰ")
'        agMsg = Format(Now(), "yyyy/mm/dd hh:nn:ss") & " データベース接続エラー"
'        Call asTextOut("E", agMsg)
        End
    End If
    
    'M_ｺﾝﾄﾛｰﾙ情報取得
    dbSQL = "SELECT  ﾃﾞｰﾀ受信ﾌｧｲﾙﾊﾟｽ " & "FROM M_ｺﾝﾄﾛｰﾙ WHERE ID = 1"
    If cDaoSel2Mem(dbSQL, xTbl()) <> SQL_SUCCESS Then
'        agMsg = Format(Now(), "yyyy/mm/dd hh:nn:ss") & " M_ｺﾝﾄﾛｰﾙ 取得エラー"
'        Call asTextOut("E", agMsg)
        If dbErrDescription = "" Then
            dbErrDescription = "M_ｺﾝﾄﾛｰﾙ 取得ｴﾗｰ"
        End If
'        Call asErrorLog_gnp080("Main", dbErrDescription)
        Call csPutLog("Main", dbErrDescription & " 【SQL】" & xSql, "Err_gnp080")
        End
    End If

    cSetYenMark (xTbl(0, 0))        '"\"がない場合は"\"をつける
    
    'API構造体設定
    agudtProcessAtt.nLength = Len(agudtProcessAtt)
    agudtThreadAtt.nLength = Len(agudtThreadAtt)
    agudtStartupInfo.cb = Len(agudtStartupInfo)
    
'    '無限ループ→廃止
'    Do While True
    
        '終了時間判定
'        xNow = CLng(Format(Now(), "hhnnss"))
'        If xNow >= agIniEnd Then
'            Exit Do
'        End If
        
        xSql = "SELECT 企業CD,FTPﾊﾟｽ,ﾒｰﾙｱﾄﾞﾚｽ FROM M_FTP企業管理 "
        xResult = cDaoSel2Mem(xSql, xKigyoInfo())      'ﾃﾞｰﾀ取得（戻り値ｾｯﾄ）
        Select Case xResult
        Case SQL_SUCCESS
            'M_FTP企業管理のレコード数取得
            xRowOld = cGetArrayCount(xKigyoInfo)
            
            xSql = "SELECT 企業CD,FTPﾊﾟｽ,ﾒｰﾙｱﾄﾞﾚｽ FROM M_FTP企業管理_新 "
            xResult = cDaoSel2Mem(xSql, xKigyoInfo(), , , True)      'ﾃﾞｰﾀ取得（戻り値ｾｯﾄ）
            Select Case xResult
            Case SQL_SUCCESS
                'M_FTP企業管理とM_FTP企業管理_新のレコード数取得
                xRow = cGetArrayCount(xKigyoInfo)
            
                For xIdx = 0 To xRow - 1
                    agStrKcd = " " & xKigyoInfo(0, xIdx)
                    agFtpPath = xTbl(0, 0) & xKigyoInfo(1, xIdx) & "\"
                    If xRowOld <= 0 Then
                        agFtpNewFlag = 1
                    End If
                    'ファイル検索処理
                    xRet = afSearch
                    xRowOld = xRowOld - 1
                Next
            Case SQL_DATA_NONE
            Case SQL_NG
                If dbErrDescription = "" Then
                    dbErrDescription = "M_FTP企業管理_新 取得ｴﾗｰ"
                End If
'               Call asErrorLog_gnp080("Main", dbErrDescription)
                Call csPutLog("Main", dbErrDescription & " 【SQL】" & xSql, "Err_gnp080")
            End Select
        Case SQL_DATA_NONE
        Case SQL_NG
            If dbErrDescription = "" Then
                dbErrDescription = "M_FTP企業管理 取得ｴﾗｰ"
            End If
'            Call asErrorLog_gnp080("Main", dbErrDescription)
            Call csPutLog("Main", dbErrDescription & " 【SQL】" & xSql, "Err_gnp080")
        End Select
        
        '検索インターバル
'        DoEvents
'        Sleep agIniInterval
    
'    Loop
    
    'L_ﾊﾞｯﾁ管理F 登録用プログラムID 設定 (例： gnp080_1)
    xProgramIdMode = "gnp080_" & apMode
    '終了時間取得
    apstrEndTime = Format(Now, "yyyy/mm/dd hh:nn:ss")
    'エラー監視用L_ログ登録
    Call csInsBatchLog(xProgramIdMode, apstrStartTime, apstrEndTime, "")
    
    'データベース切断
    Call cfCloseDatabase
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("Main", "処理終了", "gnp080", CInt(agLogFlg))
        
End Sub

'************************************************************************
'* ファイル検索処理
'************************************************************************
Private Function afSearch() As Boolean

Dim xRet As Boolean
Dim xStaTime As String
Dim xEndTime As String
Dim xSql As String
Dim xFreefile As Integer
Dim xDatLineData As String
Dim xFileNm As String
Dim xTime As String
Dim xIdx As Integer
Dim xTitleName As String
Dim xTemp() As String
Dim xFilePath As String
Dim xSyokuzaiFg As String      '食材フラグ
Dim xKenpinFg As String        '検品フラグ
Dim xHacyuFg As String         '発注フラグ
Dim i As Long       'ｶｳﾝﾀ


On Error Resume Next

    afSearch = False
    Dim xTempAttr As Integer
    xTempAttr = GetAttr(agFtpPath)
    'フォルダ有無※無い場合、ログ出力
    'アーカイブ属性がついている場合は48となる（16+32）この場合もフォルダ有り判定とする
    If Not (xTempAttr = vbDirectory Or xTempAttr = 48) Then
        Call csPutLog("afSearch", " フォルダが存在しません(" & xTempAttr & "):" & agFtpPath, "Err_gnp080")
        afSearch = True '次ループは続行
        Exit Function
    End If

    xFileNm = Dir(agFtpPath)
    
    xSyokuzaiFg = 0
    xKenpinFg = 0
    xHacyuFg = 0
    Do Until xFileNm = ""
        If xFileNm <> "" Then
            xFilePath = agFtpPath & xFileNm
            If (apMode = 0 Or apMode = 2) And (LCase(Left(xFileNm, 11)) = "ftpsyokuzai") And (xSyokuzaiFg = 0) Then
                 If Not (reName(xFilePath)) Then
                    Call csPutLog("afSearch", "食材ﾃﾞｰﾀ処理未実行：ﾌｧｲﾙ名=" & xFilePath, "gnp080", CInt(agLogFlg))
                    xSyokuzaiFg = 1
                 End If
            End If
            If (apMode = 0 Or apMode = 3) And (LCase(Left(xFileNm, 9)) = "ftpkenpin") And (xKenpinFg = 0) Then
                 If Not (reName(xFilePath)) Then
                    Call csPutLog("afSearch", "検品ﾃﾞｰﾀ処理未実行：ﾌｧｲﾙ名=" & xFilePath, "gnp080", CInt(agLogFlg))
                    xKenpinFg = 1
                 End If
            End If
            If (apMode = 0 Or apMode = 1) And (LCase(Left(xFileNm, 8)) = "ftphacyu") And (xHacyuFg = 0) Then
                 If Not (reName(xFilePath)) Then
                    Call csPutLog("afSearch", "発注ﾃﾞｰﾀ処理未実行：ﾌｧｲﾙ名=" & xFilePath, "gnp080", CInt(agLogFlg))
                    xHacyuFg = 1
                 End If
            End If
        End If
        xFileNm = Dir
    Loop

    If apMode = 0 Or apMode = 2 Then
        If xSyokuzaiFg = 0 Then
            '食材データが存在した場合
            ' --> 食材マスタ更新(GNP010) → 食材未承認データ抽出(GNP020)
            If Dir(agFtpPath & "ftpsyokuzai*.*") <> "" Or Dir(agFtpPath & "FTPSYOKUZAI*.*") <> "" Then
        '        Call asTextOut("S", "食材更新 S:" & Format(Now(), "yyyy/mm/dd hh:nn:ss"))
                'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
                Call csPutLog("afSearch", "食材更新(gnp010)起動:企業【" & agStrKcd & "】", "gnp080", CInt(agLogFlg))
                xRet = afExec("GNP010.exe", agStrKcd)
                If agFtpNewFlag = "" And agFtpNewFlag <> "1" Then
                    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
                     Call csPutLog("afSearch", "食材未承認ﾃﾞｰﾀ抽出(gnp020)起動:企業【" & agStrKcd & "】", "gnp080", CInt(agLogFlg))
                     xRet = afExec("GNP020.exe", agStrKcd)
        '            Call asTextOut("E", "E:" & Format(Now(), "yyyy/mm/dd hh:nn:ss"))
                End If
            End If
        End If
    End If
    
    If apMode = 0 Or apMode = 3 Then
        If xKenpinFg = 0 Then
            '検品データが存在した場合
            ' --> 検品データ更新(GNP040) → 出荷確定データ抽出(GNP070) → アンマッチデータ抽出(GNP050)
            If Dir(agFtpPath & "ftpkenpin*.*") <> "" Or Dir(agFtpPath & "FTPKENPIN*.*") <> "" Then
        '        Call asTextOut("S", "出荷更新 S:" & Format(Now(), "yyyy/mm/dd hh:nn:ss"))
                'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
                Call csPutLog("afSearch", "検品ﾃﾞｰﾀ更新(gnp040)起動:企業【" & agStrKcd & "】", "gnp080", CInt(agLogFlg))
                xRet = afExec("GNP040.exe", agStrKcd)
                'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
                Call csPutLog("afSearch", "出荷確定ﾃﾞｰﾀ抽出(gnp070)起動:企業【" & agStrKcd & "】", "gnp080", CInt(agLogFlg))
                xRet = afExec("GNP070.exe", agStrKcd)
                'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
                Call csPutLog("afSearch", "ｱﾝﾏｯﾁﾃﾞｰﾀ抽出(gnp050)起動:企業【" & agStrKcd & "】", "gnp080", CInt(agLogFlg))
                xRet = afExec("GNP050.exe", agStrKcd)
        '        Call asTextOut("E", "E:" & Format(Now(), "yyyy/mm/dd hh:nn:ss"))
            End If
        End If
    End If

    If apMode = 0 Or apMode = 1 Then
        If xHacyuFg = 0 Then
        '発注データが存在した場合
            ' --> 発注データ更新(GNP030) → 店舗仕分データ更新(GJP150)
            If Dir(agFtpPath & "ftphacyu*.*") <> "" Or Dir(agFtpPath & "FTPHACYU*.*") <> "" Then
                
                xStaTime = Format(Now(), "yyyy/mm/dd hh:nn:ss")
        '発注データ更新のプログラムにてチェック（ファイルでのチェック）するように変更
        '        xSql = " SELECT 終了時間 FROM H_発注締監視F WHERE 開始時間 >'" & Format(DateAdd("n", -30, xStaTime), "yyyy/mm/dd hh:nn:ss") & "'" & _
        '               " AND (終了時間 Is NULL or 終了時間 ='')"
        '        Select Case cDaoSel2Mem(xSql, xTemp())
        '        Case SQL_SUCCESS
        '            afSearch = True
        ''            Call asErrorLog_gnp080("afSearch", "発注締処理中のため待機", 1)
        '            Call csPutLog("afSearch", "発注締処理中のため待機" & xSql, "Ftp_gnp080")
        ''            Call asTextOut("E", "発注更新 通常発注締起動中のため待機 " & xStaTime)
        '            Exit Function
        '        End Select
                
                xFileNm = agFtpPath & Dir(agFtpPath & "ftphacyu*.*")
                        
                'ファイルオープン
                xFreefile = FreeFile
                Open xFileNm For Input As xFreefile
                
                '対象発注締時間を取得
                Input #xFreefile, xDatLineData
                xTime = Mid(xDatLineData, 34, 2) & ":" & Mid(xDatLineData, 36, 2)
                
                Close xFreefile
            
                '発注締監視用
                xSql = "INSERT INTO H_FTP発注締監視F (企業CD,発注締時間,開始時間) VALUES (" & agStrKcd & ",'" & xTime & "','" & xStaTime & "')"
                adoConn.Execute xSql
                
                If Err <> 0 Then
                    Call csPutLog("afSearch", Err.Description & " 【SQL】" & xSql, "Err_gnp080")
                    On Error GoTo 0
                End If
                
        '        Call asTextOut("S", "発注更新 S:" & xStaTime)
                'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
                Call csPutLog("afSearch", "発注ﾃﾞｰﾀ更新(gnp030)起動:企業【" & agStrKcd & "】", "gnp080", CInt(agLogFlg))
                xRet = afExec("GNP030.exe", agStrKcd)
                If agFtpNewFlag = "" And agFtpNewFlag <> "1" Then
                    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
                    Call csPutLog("afSearch", "店舗仕分ﾃﾞｰﾀ更新(gjp150)起動:企業【" & agStrKcd & "】", "gnp080", CInt(agLogFlg))
                    xRet = afExec("GJP150.exe", agStrKcd)
                End If
                xEndTime = Format(Now(), "yyyy/mm/dd hh:nn:ss")
                        
                '発注締監視用
                xSql = "UPDATE H_FTP発注締監視F SET 終了時間='" & xEndTime & "'" & _
                       ",伝票枚数=WK_伝票.伝票枚数" & _
                       ",発行行数=WK_伝票.発注行数" & _
                       ",経過時間=" & DateDiff("s", xStaTime, xEndTime) & _
                       " FROM (SELECT IsNull(SUM(発注行数),0) AS 発注行数,IsNull(SUM(伝票枚数),0) AS 伝票枚数 FROM D_発注締め " & _
                       "       WHERE 企業CD=" & agStrKcd & " AND 更新日付 BETWEEN '" & xStaTime & "' AND '" & xEndTime & "') WK_伝票" & _
                       " WHERE 企業CD=" & agStrKcd & " AND 開始時間 = '" & xStaTime & "' AND 発注締時間='" & xTime & "'"
                adoConn.Execute xSql
                
                If Err <> 0 Then
                    Call csPutLog("afSearch", Err.Description & " 【SQL】" & xSql, "Err_gnp080")
                    On Error GoTo 0
                End If
        '        Call asTextOut("E", "E:" & xEndTime)
            End If
        End If
    End If
    
    afSearch = True

End Function

'************************************************************************
'* プログラム実行(同期)処理(EXE_NM:実行するファイル名)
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
        Call csPutLog("afExec", xMsg, "Err_gnp080")
        Exit Function
    End If
    
    afExec = True
    
End Function

'************************************************************************
'* ＩＮＩファイル情報取得処理
'************************************************************************
Private Function afGetIni()

'Dim xStr As String
'
'    afGetIni = False
'    agMsg = Format(Now(), "yyyy/mm/dd hh:nn:ss")

'ｲﾝﾀｰﾊﾞﾙ,開始時間，終了時間の廃止(Windowsのタスクで制御)
'    xStr = Trim(INIGetSettingString("APRICE", "INTERVAL", CurDir & "\CONST.INI"))
'    If IsNumeric(xStr) = True Then
'        agIniInterval = CLng(xStr)
'    Else
'        Exit Function
'    End If
'    xStr = Replace(Trim(INIGetSettingString("APRICE", "STARTTIME", CurDir & "\CONST.INI")), ":", "")
'    If IsNumeric(xStr) = True Then
'        agIniStart = CLng(xStr)
'    Else
'        Exit Function
'    End If
'    xStr = Replace(Trim(INIGetSettingString("APRICE", "ENDTIME", CurDir & "\CONST.INI")), ":", "")
'    If IsNumeric(xStr) = True Then
'        agIniEnd = CLng(xStr)
'    Else
'        Exit Function
'    End If
'    agFtpPath = Trim(INIGetSettingString("APRICE", "PATH", CurDir & "\CONST.INI"))
    
    afGetIni = True

End Function



