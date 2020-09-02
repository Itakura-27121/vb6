Attribute VB_Name = "gmpi60"
'************************************************************************
'*  プログラム名： マスタ配信指示（ASP:GMFI60より起動）
'*  引数        ： 第1引数 :ｾｯｼｮﾝID
'*              ： 第2引数 :作成日時
'*  更新履歴    ： 2012/11/15 Rev 12.11.15 新規作成 by 酒匂
'*              ： 2020/09/02 Rev 20.9.3  No.183 AirTriq Javaバージョンアップ対応（サーバー）（s-1076） javaをフルパス指定に変更 by 鈴木
'************************************************************************
Option Explicit
Option Base 0


' ------------ユーザ定義型宣言------------
' DCA(DreamCabinetAccessor)情報保持
Private Type DCAInfo
    ExePath As String       ' DreamCabinetAccessor.jar までの絶対パス
    ProxyServer As String   ' プロクシアドレス
    ProxyPort As String     ' プロクシポート番号
    ProxyUserName As String ' プロクシユーザID
    ProxyPassword As String ' プロクシパスワード
    UserID As String        ' ログインID
    PassWord As String      ' パスワード
    LogHistory As Integer   ' DCA出力ログファイル履歴保存数
End Type

' AirTriq接続情報保持
Private Type AirTriqInfo
    KigyoCd As Long             ' 企業CD
    TenpoCd As Long             ' 店舗CD
    FileName As String          ' 処理対象ファイル名
    URL As String               ' AirTriq URL
    AirTriqDir As String        ' AirTriq側処理対象ﾃﾞｨﾚｸﾄﾘ絶対ﾊﾟｽ
    AspitDir As String          ' ASPIT側処理対象ﾃﾞｨﾚｸﾄﾘ絶対ﾊﾟｽ
    UserID As String            ' ログインID
    PassWord As String          ' パスワード
    LastHaisinTime As String    ' 配信ﾃﾞｰﾀ作成時間
End Type

' ------------グローバル変数宣言------------
Private agLogFlg As String          'ﾛｸﾞ吐出しﾌﾗｸﾞ(INIより取得)
Private agtDCAInfo As DCAInfo       'DCA情報ユーザ定義型
Private agstrDCATime As String


Private Const DCA_LOGFILE_NAME As String = "DreamCabinetAccessor"
Private Const DCA_LOGFILE_SIZE As Long = 1048576   ' 1MB = 1024B * 1024B


Private aglngSessionID As Long                  'SESSIONID
Private agstrSakuseiYMD As String               '作成日時


' ----------------API宣言-------------------
'「待ち」を入れるためのAPI
Private Declare Sub Sleep Lib "kernel32" (ByVal DWMILLISECONDS As Long)

'新しいプロセスとそのプライマリスレッドを作成するAPI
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

'指定されたプロセスの終了状態を取得するAPI
Declare Function GetExitCodeProcess Lib "kernel32" _
   (ByVal hProcess As Long, _
    lpExitCode As Long) As Long
Public Const STATUS_PENDING = &H103&
Public Const STILL_ACTIVE = STATUS_PENDING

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
    dwProcessId As Long
    dwThreadId  As Long
End Type



Private Sub Main()
'************************************************************************
'* 関数名　　: Main()
'* 版数　　　: 001
'* 機能概要　:
'* 引数　　　:
'* 戻り値　　:
'* 備考　　　:
'* 更新履歴　: 2012/11/15 Rev 12.11.15 新規作成 by 酒匂
'************************************************************************
    Dim agRetryCnt As Integer
    Dim xArgv As String
    Dim xSyoriMode As String
    Dim xGroupType As String
    Dim xTemp() As String
    Dim xKigyoInfo() As String
    Dim xLogMsg As String
    Dim xIdx As Long
    Dim xStatus As Integer
    
    Dim tAirTriqInfo() As AirTriqInfo

    On Error GoTo ErrorHandler
    
    'エラーリトライカウンタに初期値を設定
    agRetryCnt = 0
    ' 処理ログファイル出力を行うかをINIファイルから取得
    agLogFlg = Trim(INIGetSettingString("LOG", "gmpi60", CurDir & "\CONST.INI"))
    If agLogFlg = "" Then agLogFlg = "0"
        
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("Main", "処理開始", "gmpi60", CInt(agLogFlg))
    
    'ﾃﾞｰﾀﾍﾞｰｽ接続
    If Not (cfConnectDatabase) Then
        Call csPutLog("cfConnectDatabase", "ﾃﾞｰﾀﾍﾞｰｽ接続ｴﾗｰ", "Err_gmpi60")
        Exit Sub
    End If
    
    ' コマンドライン引数を取得
    xArgv = Command()
    aglngSessionID = CLng(Trim(Mid(xArgv, 1, 20)))       'ｾｯｼｮﾝID
    agstrSakuseiYMD = CStr(Trim(Mid(xArgv, 21, 19)))     '作成日時
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("Main", "コマンドライン SESSIONID:" & aglngSessionID & " 作成日時:" & agstrSakuseiYMD, "gmpi60", CInt(agLogFlg))
    
    '---W_処理状況初期挿入---
    xStatus = 5
    If afUpdateStatus(xStatus) = False Then
        Exit Sub
    End If
    
     ' AirTriq接続情報をINIファイルから取得
    If afGetIniData() = False Then
        Exit Sub
    End If
              
    ' マスタ配信対象データを取得
    If afGetTaisyoData(tAirTriqInfo) = False Then
        Exit Sub
    End If
    
    ' 取得した店舗毎に処理実行
    For xIdx = 0 To UBound(tAirTriqInfo)
    
        'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
        Call csPutLog("Main", "処理対象企業【" & tAirTriqInfo(xIdx).KigyoCd & "】 店舗【" & tAirTriqInfo(xIdx).TenpoCd & "】", "gmpi60", CInt(agLogFlg))
    
        '①マスタ配信実行
        If afMasterHaishin(tAirTriqInfo(xIdx)) = False Then
            Exit Sub
        End If
           
        '---W_処理状況 処理率更新---
        xStatus = xStatus + Round(45 / (UBound(tAirTriqInfo) + 1))
        If afUpdateStatus(xStatus) = False Then
            Exit Sub
        End If
        
        '②AirTriqにてファイルアップロード
        If afFileUpload(tAirTriqInfo(xIdx)) = False Then
            Exit Sub
        End If
    
         '---W_処理状況 処理率更新---
        xStatus = xStatus + Round(45 / (UBound(tAirTriqInfo) + 1))
        If afUpdateStatus(xStatus) = False Then
            Exit Sub
        End If
        
    Next

    '---W_処理状況 処理率更新---
    xStatus = 100
    If afUpdateStatus(xStatus) = False Then
        Exit Sub
    End If

    'データベース切断
    Call cfCloseDatabase
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("Main", "処理終了", "gmpi60", CInt(agLogFlg))
    
    Exit Sub
    
    
ErrorHandler:

    '---W_処理状況 処理率更新(ｴﾗｰ時：999)---
    Call afUpdateStatus(999)
    
    If dbErrDescription = "" Then
        dbErrDescription = Replace(Err.Description, "'", "")
    End If
    'データベース切断
    Call cfCloseDatabase
    'ﾛｸﾞ出力 (基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("Main", "異常終了", "gmpi60", CInt(agLogFlg))
    
End Sub


Private Function afGetIniData()
'************************************************************************
'* 関数名　　: asGetIniData()
'* 版数　　　: 001
'* 機能概要　: INIファイルからDCA接続関連情報を取得
'* 引数　　　: なし
'* 戻り値　　: true 成功  false 失敗
'* 備考　　　:
'* 更新履歴　: 2012/11/15 Rev 12.11.15 新規作成 by 酒匂
'************************************************************************
    Dim xTemp() As String
    Dim xExePath As String
    Dim xSql As String
    
    On Error GoTo ErrorHandler
    
    afGetIniData = False
       
    With agtDCAInfo
        .ExePath = Trim(INIGetSettingString("AIRTRIQ", "EXEPATH", CurDir & "\CONST.INI"))
        If .ExePath = "" Then
            ' 実行ディレクトリパス名が設定されていない場合はカレントディレクトリを使用
            .ExePath = CurDir
        End If
        .ProxyServer = Trim(INIGetSettingString("AIRTRIQ", "PROXYSERVER", CurDir & "\CONST.INI"))
        .ProxyPort = Trim(INIGetSettingString("AIRTRIQ", "PROXYPORT", CurDir & "\CONST.INI"))
        .ProxyUserName = Trim(INIGetSettingString("AIRTRIQ", "PROXYUSERNAME", CurDir & "\CONST.INI"))
        .ProxyPassword = Trim(INIGetSettingString("AIRTRIQ", "PROXYPASSWORD", CurDir & "\CONST.INI"))
'' ﾕｰｻﾞIDとﾊﾟｽﾜｰﾄﾞはINIファイルの設定は使用しません
        If CStr(Trim(INIGetSettingString("AIRTRIQ", "USERID", CurDir & "\CONST.INI"))) = "" Then
            .UserID = "ftp01131030"
        Else
            .UserID = Trim(INIGetSettingString("AIRTRIQ", "USERID", CurDir & "\CONST.INI"))
        End If
        If CStr(Trim(INIGetSettingString("AIRTRIQ", "PASSWORD", CurDir & "\CONST.INI"))) = "" Then
            .PassWord = "ascoh00"
        Else
            .PassWord = Trim(INIGetSettingString("AIRTRIQ", "PASSWORD", CurDir & "\CONST.INI"))
        End If
''        .UserID = Trim(INIGetSettingString("AIRTRIQ", "USERID", CurDir & "\CONST.INI"))
''        .PassWord = Trim(INIGetSettingString("AIRTRIQ", "PASSWORD", CurDir & "\CONST.INI"))
        If CStr(Trim(INIGetSettingString("AIRTRIQ", "LOGHISTORY", CurDir & "\CONST.INI"))) = "" Then
            ' ログ履歴数の設定がされていない場合は3世代管理
            .LogHistory = 3
        Else
            .LogHistory = CLng(Trim(INIGetSettingString("AIRTRIQ", "LOGHISTORY", CurDir & "\CONST.INI")))
        End If
    End With
    
    afGetIniData = True
    Exit Function
    
ErrorHandler:
    '処理率更新（ｴﾗｰ時：999）
    If afUpdateStatus(999) = False Then
        Exit Function
    End If
    
    Call csPutLog("afGetIniData", "異常発生: エラー(" & Err.Number & ":" & Err.Description & ")", "Err_gmpi60")
End Function



Private Function afGetTaisyoData(ByRef tAirTriqInfo() As AirTriqInfo) As Boolean
'************************************************************************
'* 関数名　　: afGetTaisyoData()
'* 版数　　　: 001
'* 機能概要　: マスタ配信対象データを取得
'* 引数　　　: tAirTriqInfo: 情報を受け取るAirTriq情報ユーザ定義型配列
'* 戻り値　　: True:正常, False:異常
'* 備考　　　:
'* 更新履歴　: 2012/11/15 Rev 12.11.15 新規作成 by 酒匂
'************************************************************************
    Dim xSql As String
    Dim xTemp() As String
    Dim xCount As Long
    Dim xIdx As Long
    Dim xAspitDir As String

    On Error GoTo ErrorHandler
    afGetTaisyoData = False
    
   'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afGetTaisyoData", "マスタ配信対象データを取得", "gmpi60", CInt(agLogFlg))
        
    xSql = "SELECT  WM_ﾏｽﾀ配信指示.企業CD"
    xSql = xSql & ",WM_ﾏｽﾀ配信指示.店舗CD "
    xSql = xSql & ",Z_AirTriq管理.処理ﾌｧｲﾙ名 "
    xSql = xSql & ",Z_AirTriq管理.URL"
    xSql = xSql & ",Z_AirTriq管理対象.AirTriqﾃﾞｨﾚｸﾄﾘﾊﾟｽ "
    xSql = xSql & ",Z_AirTriq管理対象.Aspitﾃﾞｨﾚｸﾄﾘﾊﾟｽ "
    xSql = xSql & ",Z_AirTriq管理対象.ﾕｰｻﾞID"
    xSql = xSql & ",Z_AirTriq管理対象.ﾊﾟｽﾜｰﾄﾞ "
    xSql = xSql & ",M_宅配ｼｽﾃﾑ管理.配信ﾃﾞｰﾀ作成時間 "
    xSql = xSql & " FROM WM_ﾏｽﾀ配信指示"
    xSql = xSql & " INNER JOIN M_宅配ｼｽﾃﾑ管理"
    xSql = xSql & "   ON  WM_ﾏｽﾀ配信指示.企業CD=M_宅配ｼｽﾃﾑ管理.企業CD"
    xSql = xSql & "   AND WM_ﾏｽﾀ配信指示.店舗CD=M_宅配ｼｽﾃﾑ管理.店舗CD"
    xSql = xSql & " INNER JOIN Z_AirTriq管理対象 "
    xSql = xSql & "   ON  M_宅配ｼｽﾃﾑ管理.出力ﾊﾟｽ = Z_AirTriq管理対象.Aspitﾃﾞｨﾚｸﾄﾘﾊﾟｽ "
    xSql = xSql & " INNER JOIN Z_AirTriq管理 "
    xSql = xSql & "   ON  Z_AirTriq管理対象.処理ｸﾞﾙｰﾌﾟ = Z_AirTriq管理.処理ｸﾞﾙｰﾌﾟ "
    xSql = xSql & " WHERE WM_ﾏｽﾀ配信指示.SESSIONID = '" & aglngSessionID & "'"
    xSql = xSql & "   AND WM_ﾏｽﾀ配信指示.作成日時='" & agstrSakuseiYMD & "'"
    xSql = xSql & " ORDER BY WM_ﾏｽﾀ配信指示.企業CD,WM_ﾏｽﾀ配信指示.店舗CD "
        
    Select Case cDaoSel2Mem(xSql, xTemp)
        Case SQL_SUCCESS
            ' AirTriq情報保持ユーザ定義型配列を処理対象件数分作成
            xCount = UBound(xTemp, 2)
            Erase tAirTriqInfo
            ReDim tAirTriqInfo(xCount)
                        
            ' AirTriq情報保持配列に取得した情報を設定
            For xIdx = 0 To xCount
                With tAirTriqInfo(xIdx)
                    .KigyoCd = xTemp(0, xIdx)
                    .TenpoCd = xTemp(1, xIdx)
                    '.FileName = xTemp(2, xIdx)
                    .FileName = "Master.cab"
                    .URL = xTemp(3, xIdx)
                    .AirTriqDir = xTemp(4, xIdx)
                    '.AspitDir = xTemp(5, xIdx)
                    .AspitDir = CurDir
                    .UserID = xTemp(6, xIdx)
                    .PassWord = xTemp(7, xIdx)
                    .LastHaisinTime = xTemp(8, xIdx)
                End With
            Next xIdx
                    
            
        Case SQL_DATA_NONE
            ' 処理対象が見つからなかったので処理終了
            Call csPutLog("afGetTaisyoData", "管理テーブルに対象データがありませんでした", "Err_gmpi60")
            
            '---W_処理状況 処理率更新（対象データ無し時：998）---
            If afUpdateStatus(998) = False Then
                Exit Function
            End If
            Exit Function
        Case Else
            ' エラー
            '---W_処理状況 処理率更新（ｴﾗｰ時：999）---
            If afUpdateStatus(999) = False Then
                Exit Function
            End If
            Call csPutLog("afGetTaisyoData", dbErrDescription & " 【SQL】" & xSql, "Err_gmpi60")
            Exit Function
    End Select
        
    afGetTaisyoData = True
    Exit Function
    
ErrorHandler:
    '---W_処理状況 処理率更新（ｴﾗｰ時：999）---
    If afUpdateStatus(999) = False Then
        Exit Function
    End If

    Call csPutLog("afGetTaisyoData", "異常発生: エラー(" & Err.Number & ":" & Err.Description & ")", "Err_gmpi60")
End Function


Private Function afMasterHaishin(ByRef tAirTriqInfo As AirTriqInfo) As Boolean
'************************************************************************
'* 関数名　　: afMasterHaishin()
'* 版数　　　: 001
'* 機能概要　: マスタ配信実行
'* 引数　　　: tAirTriqInfo: 情報ユーザ定義型配列
'* 戻り値　　: True:正常, False:異常
'* 備考　　　:
'* 更新履歴　: 2012/11/15 Rev 12.11.15 新規作成 by 酒匂
'************************************************************************

Dim xlngExitCd As Long
Dim xlngRet As Long
Dim xSql As String
Dim xTemp() As String
    Dim wRet        As Long     'リターンコード

Dim xCommandLine As String

    On Error GoTo ErrorHandler
    afMasterHaishin = False
    
       
    'API構造体設定
    agudtProcessAtt.nLength = Len(agudtProcessAtt)
    agudtThreadAtt.nLength = Len(agudtThreadAtt)
    agudtStartupInfo.cb = Len(agudtStartupInfo)
    
    'コマンドライン引数を指定
    xCommandLine = "T" & Right("0000000" & tAirTriqInfo.KigyoCd, 8) & Right("000" & tAirTriqInfo.TenpoCd, 4)
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afMasterHaishin", "gmpe70実行【引数】" & xCommandLine, "gmpi60", CInt(agLogFlg))
      
    'プロセス作成
    xlngRet = CreateProcess(vbNullString, _
                            "gmpe70.exe " & xCommandLine, _
                            agudtProcessAtt, agudtThreadAtt, False, 0, ByVal vbNullString, _
                            vbNullString, agudtStartupInfo, agudtProcessInfo)
    
    If xlngRet = False Then
    'プロセス作成失敗
        Call csPutLog("afMasterHaishin", "異常発生: エラー(ﾌﾟﾛｾｽ作成ｴﾗｰ:gmpe70 " & Err.Description & ")", "Err_gmpi60")
        
        '---W_処理状況 処理率更新（ｴﾗｰ時：999）---
        If afUpdateStatus(999) = False Then
            Exit Function
        End If
        
        Exit Function
        
    End If
    
    'プロセス終了までループ
    Do
        xlngRet = GetExitCodeProcess(agudtProcessInfo.hProcess, xlngExitCd)
        DoEvents
        Sleep 1000 'CPU負荷軽減の為1秒待機
    Loop While xlngExitCd = STILL_ACTIVE
    
    'プロセス終了→配信ﾃﾞｰﾀ作成時間が更新されているかをチェック
    xSql = "SELECT M_宅配ｼｽﾃﾑ管理.配信ﾃﾞｰﾀ作成時間 "
    xSql = xSql & " FROM M_宅配ｼｽﾃﾑ管理"
    xSql = xSql & " WHERE 企業CD = " & tAirTriqInfo.KigyoCd
    xSql = xSql & "   AND 店舗CD=" & tAirTriqInfo.TenpoCd
        
    Select Case cDaoSel2Mem(xSql, xTemp)
        Case SQL_SUCCESS
            If tAirTriqInfo.LastHaisinTime >= xTemp(0, 0) Then
            '配信ﾃﾞｰﾀ作成時間が更新されていない場合→エラー
                '---W_処理状況 処理率更新（ｴﾗｰ時：999）---
                If afUpdateStatus(999) = False Then
                    Exit Function
                End If
                Call csPutLog("afMasterHaishin", "異常発生: エラー(gmpe70にてマスタ配信処理が行われませんでした)", "Err_gmpi60")
                Exit Function
            End If
        
        Case SQL_NG
            '---W_処理状況 処理率更新（ｴﾗｰ時：999）---
            If afUpdateStatus(999) = False Then
                Exit Function
            End If
            Call csPutLog("afMasterHaishin", dbErrDescription & " 【SQL】" & xSql, "Err_gmpi60")
            Exit Function
    End Select
        
    
    afMasterHaishin = True
    Exit Function
    
ErrorHandler:

    '---W_処理状況 処理率更新（ｴﾗｰ時：999）---
    If afUpdateStatus(999) = False Then
        Exit Function
    End If
    
    Call csPutLog("afMasterHaishin", "異常発生: エラー(" & Err.Number & ":" & Err.Description & ")", "Err_gmpi60")
    
End Function



Private Function afFileUpload(ByRef tAirTriqInfo As AirTriqInfo) As Boolean
'********************************************************************************
'*  関数名　　: afFileUpload
'*  版数　　　: 001
'*  機能概要　: AirTriqへファイルをアップロード
'*  引数　　　: tAirTriqInfo: AirTriq情報保持ユーザ定義型配列
'*  戻り値　　: True:正常, False:異常
'*  備考　　　:
'*  更新履歴　: 2012/11/15 Rev 12.11.15 新規作成 by 酒匂
'********************************************************************************
    Dim xBatchCommand As String
    Dim xReturnMessage() As String
    Dim xIdx As Long
    Dim xErrMsg As String
    Dim xFile() As String
    
    On Error GoTo ErrorHandler
    afFileUpload = False
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afFileUpload", "ファイルアップロード開始（ファイル名:" & tAirTriqInfo.FileName & ", アップロード元パス:" & tAirTriqInfo.AspitDir & "）", "gmpi60", CInt(agLogFlg))
    
    ' DCAログファイル管理処理
    If afDCALogFileControl = False Then
        Exit Function
    End If
    
    ' 実行コマンドを作成
    xBatchCommand = afCreateCommand("upload", tAirTriqInfo)
    If xBatchCommand = "" Then
        Call csPutLog("afFileUpload", "異常終了：AirTriq実行コマンド作成エラー", "Err_gmpi60")
        '---W_処理状況 処理率更新（ｴﾗｰ時：999）---
        If afUpdateStatus(999) = False Then
            Exit Function
        End If
        Exit Function
    End If

    ' DCAをバッチ実行
    If afRunBatch(xBatchCommand) = False Then
        Exit Function
    End If

    ' 実行結果文字列を解析してアップロード処理状態を取得
    If afParseExeMessage(xReturnMessage()) = False Then
        Exit Function
    End If

    For xIdx = 0 To UBound(xReturnMessage)
        Select Case CStr(xReturnMessage(xIdx))
            Case "202"
                ' アップロード元ディレクトリにファイルが何も無かった
                Call csPutLog("afFileUpload", "結果:指定されたフォルダにはファイルがありませんでした。", "gmpi60", CInt(agLogFlg))
            Case "203"
                ' アップロード対象のファイルが見つからなかった
                Call csPutLog("afFileUpload", "結果:指定されたアップロード対象のファイルはありませんでした。(" & tAirTriqInfo.AspitDir & "\" & tAirTriqInfo.FileName & ")", "gmpi60", CInt(agLogFlg))
            Case "000"
                ' 通信障害エラー
                xErrMsg = "通信障害が発生しました。ネットワークの接続、設定などを確認してください。エラー(" & xReturnMessage(xIdx) & ")"
                Call csPutLog("afFileUpload", xErrMsg, "Err_gmpi60")
                GoTo ErrorHandler
            Case ""
                ' アップロード成功
                Call csPutLog("afFileUpload", "結果:アップロード成功(" & tAirTriqInfo.AspitDir & "\" & tAirTriqInfo.FileName & ")", "gmpi60", CInt(agLogFlg))
                ' アップロード済のファイルを削除
                If Dir(tAirTriqInfo.AspitDir & "\" & tAirTriqInfo.FileName) <> "" Then
                    Kill (tAirTriqInfo.AspitDir & "\" & tAirTriqInfo.FileName)
                End If
            Case Else
                ' その他エラー
                xErrMsg = "アップロード中にエラーが発生しました。エラー(" & xReturnMessage(xIdx) & ")"
                Call csPutLog("afFileUpload", xErrMsg, "Err_gmpi60")
                GoTo ErrorHandler
        End Select
    Next xIdx

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afFileUpload", "ファイルアップロード終了", "gmpi60", CInt(agLogFlg))
    
    afFileUpload = True
    Exit Function

ErrorHandler:

    '---W_処理状況 処理率更新（ｴﾗｰ時：999）---
    If afUpdateStatus(999) = False Then
        Exit Function
    End If

    Call csPutLog("afFileUpload", "異常終了：ファイルアップロード", "Err_gmpi60")
End Function


Private Function afDCALogFileControl()
'************************************************************************
'* 関数名　　: afDCALogFileControl()
'* 版数　　　: 001
'* 機能概要　: DCAが出力するログファイルに対して処理を行う
'* 引数　　　: 無し
'* 戻り値　　: True:正常, False:異常
'* 備考　　　: INIファイルの設定に従って履歴(バックアップ)を作成
'*           : バックアップはログファイルサイズが1MBを超えた場合に作成
'* 更新履歴　: 2012/11/15 Rev 12.11.15 新規作成 by 酒匂
'************************************************************************
    Dim xLogDir As String
    Dim xBackupDir As String
    Dim xTemp As String
    Dim xBackupFile() As String
    Dim xCount As Long
    Dim xIdx As Long
    Dim xErrMsg As String
    
    On Error GoTo ErrorHandler
    afDCALogFileControl = False
    
    ' ログファイルの絶対パス名を取得
    xLogDir = agtDCAInfo.ExePath
    
    If agtDCAInfo.LogHistory <> "0" Then
        ' DCAログファイルのバックアップ先ディレクトリの絶対パスを取得
         xBackupDir = Trim(INIGetSettingString("ERRORLOG", "PATH", CurDir & "\CONST.INI")) & "\ErrLog"

        If Dir(xLogDir & "\" & DCA_LOGFILE_NAME & ".log") <> "" Then
            ' DCAログファイルのサイズが1MBを超えている場合はバックアップ作成
            If FileLen(xLogDir & "\" & DCA_LOGFILE_NAME & ".log") > DCA_LOGFILE_SIZE Then
                ' バックアップディレクトリにあるバックアップログファイルの数を調べる
                xTemp = Dir(xBackupDir & "\" & DCA_LOGFILE_NAME & "*.log")
                Do While xTemp <> ""
                    ReDim Preserve xBackupFile(xCount)
                    ' ファイル名を格納
                    xBackupFile(xCount) = xTemp
                    ' ファイル数カウンタをインクリメント
                    xCount = xCount + 1
                    ' 次のファイルを探す
                    xTemp = Dir()
                Loop
                
                ' INIファイルの履歴保存数を超えているバックアップは古いものから削除
                If xCount >= agtDCAInfo.LogHistory Then
                    For xIdx = 0 To xCount - agtDCAInfo.LogHistory
                        Kill (xBackupDir & "\" & xBackupFile(xIdx))
                    Next xIdx
                End If
                
                ' 最新のログファイルをバックアップディレクトリに移動
                Name xLogDir & "\" & DCA_LOGFILE_NAME & ".log" As xBackupDir & "\" & DCA_LOGFILE_NAME & Format(Now, "yyyymmddhhnn") & ".log"
            End If
        End If
    Else
        ' ログファイル保存数0の場合は一切のログを保存しない
        If Dir(xLogDir & "\" & DCA_LOGFILE_NAME & ".log") <> "" Then
            Kill (xLogDir & "\" & DCA_LOGFILE_NAME & ".log")
        End If
    End If
    
    afDCALogFileControl = True
    Exit Function

ErrorHandler:

    '---W_処理状況 処理率更新（ｴﾗｰ時：999）---
    If afUpdateStatus(999) = False Then
        Exit Function
    End If
    
    Call csPutLog("afDCALogFileControl", "異常発生: エラー(" & Err.Number & ":" & Err.Description & ")", "Err_gmpi60")
End Function



Private Function afCreateCommand(ByVal xMode As String, ByRef tAirTriqInfo As AirTriqInfo) As String
'********************************************************************************
'*  関数名　　: afCreateCommand
'*  版数　　　: 001
'*  機能概要　: AirTriq接続用バッチコマンド文字列を作成
'*  引数　　　: xMode: "list": AirTriqの指定ディレクトリからファイル一覧を取得
'*            :      : "download": AirTriqの指定ディレクトリから指定ファイルをダウンロード
'*            :      : "upload": AirTriqの指定ディレクトリへ指定ファイルをアップロード
'*            :      : "delete": AirTriqの指定ディレクトリから指定ファイルを削除
'*            : tAirTriqInfo: AirTriq接続情報保持ユーザ定義型
'*  戻り値　　: <> "": 実行コマンド文字列, = "": 異常
'*  備考　　　:
'* 更新履歴 　: 2012/11/15 Rev 12.11.15 新規作成 by 酒匂
'*            : 2020/09/02 Rev 20.9.3  No.183 AirTriq Javaバージョンアップ対応（サーバー）（s-1076） javaをフルパス指定に変更 by 鈴木
'********************************************************************************
    Dim xStr As String

    On Error GoTo ErrorHandler
    afCreateCommand = ""
    
    ' DreamCabinetAccessor.log解析時の同一秒回避の為スリープを行う
    Sleep (1000)
    
    xStr = "(set classpath=) "
    xStr = xStr & " & (" & Left(agtDCAInfo.ExePath, 1) & ":) "
    xStr = xStr & " & (cd " & agtDCAInfo.ExePath & ") "
    'xStr = xStr & " & (java "
    'xStr = xStr & " & (""C:\Program Files (x86)\Java\jre7\bin\java.exe"" "
    xStr = xStr & " & (""C:\Program Files\Java\jre1.8.0_202\bin\java.exe"" "
    If agtDCAInfo.ProxyServer <> "" Then
        ' プロクシサーバの指定があるならば
        xStr = xStr & " -Dhttps.proxyHost=" & agtDCAInfo.ProxyServer
    End If
    If agtDCAInfo.ProxyPort <> "" Then
        ' プロクシポートの指定があるならば
        xStr = xStr & " -Dhttps.proxyPort=" & agtDCAInfo.ProxyPort
    End If
    If agtDCAInfo.ProxyUserName <> "" Then
        'プロクシユーザIDの指定があるならば
        xStr = xStr & " -Dhttps.proxyUserName=" & agtDCAInfo.ProxyUserName
    End If
    If agtDCAInfo.ProxyPassword <> "" Then
        'プロクシパスワードの指定があるならば
        xStr = xStr & " -Dhttps.proxyPassword=" & agtDCAInfo.ProxyPassword
    End If
    xStr = xStr & " -jar DreamCabinetAccessor.jar -F " & xMode
    ' 接続ユーザIDとパスワードを指定
    xStr = xStr & " -U " & tAirTriqInfo.UserID & " -P " & tAirTriqInfo.PassWord
    ' 接続先URLの絶対パスを指定
    xStr = xStr & " -p " & tAirTriqInfo.URL
    ' 接続先ディレクトリの接続先URLからの相対パスを指定
    xStr = xStr & " -f " & tAirTriqInfo.AirTriqDir
        
    Select Case xMode
        Case "download"
            If Trim(CStr(tAirTriqInfo.FileName)) <> "" Then
                xStr = xStr & " -D """ & tAirTriqInfo.FileName & """ "
            End If
            If tAirTriqInfo.AspitDir <> "" Then
                ' ダウンロード先ディレクトリが指定されているならば
                xStr = xStr & " -d """ & tAirTriqInfo.AspitDir & """"
            End If
        Case "upload"
            If Trim(CStr(tAirTriqInfo.FileName)) <> "" Then
                xStr = xStr & " -D """ & tAirTriqInfo.FileName & """ "
            End If
            If tAirTriqInfo.AspitDir <> "" Then
                ' アップロード元ディレクトリが指定されているならば
                xStr = xStr & " -d """ & tAirTriqInfo.AspitDir & """"
            End If
        Case "delete"
            If Trim(CStr(tAirTriqInfo.FileName)) <> "" Then
                xStr = xStr & " -D """ & tAirTriqInfo.FileName & """ "
            End If
    End Select
        
    xStr = xStr & " > Dca.log) "
    
    Call csPutLog("afCreateCommand", "実行コマンド:" & xStr, "gmpi60", CInt(agLogFlg))
    
    afCreateCommand = xStr
    Exit Function
ErrorHandler:
    afCreateCommand = ""
End Function


Private Function afRunBatch(ByVal BatchCommand As String) As Boolean
'********************************************************************************
'*  関数名　　: afRunBatch
'*  版数　　　: 001
'*  機能概要　: バッチファイルを実行
'*  引数　　　: BatchCommand: 実行対象バッチコマンド文字列
'*  戻り値　　: True:正常, False:異常
'*  備考　　　: 現状、バッチファイルからのエラーコードを取得できないため
'*            : バッチ内でのエラーを直接返すことはできません
'* 更新履歴 　: 2012/11/15 Rev 12.11.15 新規作成 by 酒匂
'********************************************************************************
    Dim WSH, wExec, sCmd As String, Result As String
   
    On Error GoTo ErrorHandler

    sCmd = BatchCommand
    afRunBatch = False
    
    ' DCA実行開始日時を取得
    agstrDCATime = Format(Now, "yyyy/mm/dd hh:nn:ss")
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afRunBatch", "コマンド開始", "gmpi60", CInt(agLogFlg))
    
    Set WSH = CreateObject("WScript.Shell")
    
    WSH.Run "%ComSpec% /c " & sCmd, , True
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afRunBatch", "コマンド終了", "gmpi60", CInt(agLogFlg))

    Set wExec = Nothing
    Set WSH = Nothing
    
    afRunBatch = True
    Exit Function
    
ErrorHandler:

    '---W_処理状況 処理率更新（ｴﾗｰ時：999）---
    If afUpdateStatus(999) = False Then
        Exit Function
    End If
    
    Call csPutLog("afRunBatch", "異常終了(" & Err.Description & ")：コマンド実行 [" & sCmd & "]", "Err_gmpi60")
End Function



Private Function afParseExeMessage(ByRef pErr() As String) As Boolean
'********************************************************************************
'*  関数名　　: afParseExeMessage
'*  版数　　　: 001
'*  機能概要　: DCA実行時の標準出力文字列を解析し、処理が正常か異常かを返す
'*  引数　　　: pErr: 発生エラーコード受取バッファ
'*  戻り値　　: True:正常, False:異常
'*  備考　　　:
'*  更新履歴  : 2012/11/15 Rev 12.11.15 新規作成 by 酒匂
'********************************************************************************
    Dim FSO
    Dim xFreefile As Long
    Dim xLine As String
    Dim xRet As Long
    Dim xErr As Long
    Dim xErrLine As String
    Dim xSysDate
    Dim xIdx As Long

    On Error GoTo ErrorHandler
    afParseExeMessage = False

    xIdx = 0
    ReDim pErr(xIdx)

    ' カレント時刻を取得
    xSysDate = agstrDCATime

    ' ファイルシステムオブジェクトの取得
    Set FSO = CreateObject("Scripting.FileSystemObject")

    xFreefile = FreeFile

    ' DCA実行モジュールのディレクトリ上にあるDCA.logをシーケンシャル入力モードで開く
    Open agtDCAInfo.ExePath & "\Dca.log" For Input As xFreefile
    If Not (EOF(xFreefile)) Then
        Line Input #xFreefile, xLine
        If xLine <> "Now Connecting ..." Then
            ' 1行目に接続中メッセージが来ていない
            Close xFreefile
            Set FSO = Nothing
            Exit Function
        Else
            Close xFreefile
            ' DreamCabinetAccessor.logからエラーコードを取得
            xFreefile = FreeFile
            Open agtDCAInfo.ExePath & "\" & DCA_LOGFILE_NAME & ".log" For Input As xFreefile
            Do Until EOF(xFreefile)
                xLine = ""
                Line Input #xFreefile, xLine

                If IsDate(Left(xLine, 19)) Then
                    If Left(xLine, 19) >= xSysDate Then
                        ' 処理に成功しているか失敗しているかを判定
                        xErr = InStr(xLine, "DreamCabinetAccessorException:")
                        If xErr <> 0 Then
                            ' 処理失敗
                            ReDim Preserve pErr(xIdx)
                            pErr(xIdx) = Mid(xLine, xErr + 31, 3)
                            xIdx = xIdx + 1
                        Else
                            xErr = InStr(xLine, " - complete")
                            If xErr <> 0 Then
                                ' 処理成功
                                ReDim Preserve pErr(xIdx)
                                pErr(xIdx) = ""
                                xIdx = xIdx + 1
                            End If
                        End If
                    End If
                End If
            Loop
        End If
    Else
        'ファイルオープンエラー
        Close xFreefile
        Set FSO = Nothing
        Exit Function
    End If

    Close xFreefile
    Set FSO = Nothing
    afParseExeMessage = True
    Exit Function
ErrorHandler:

    '---W_処理状況 処理率更新（ｴﾗｰ時：999）---
    If afUpdateStatus(999) = False Then
        Exit Function
    End If
    
    Call csPutLog("afParseExeMessage", "異常発生: エラー(" & Err.Number & ":" & Err.Description & ")", "Err_gmpi60")
End Function


Function afUpdateStatus(ByVal vStatus As Integer)
'************************************************************************
'*  関数名　　: Function afUpdateStatus()
'*  版数　　　: 001
'*  機能概要　: W_処理状況更新
'*  引数　　　: vStatus　：処理率
'*  戻り値　　: True:成功, False:失敗
'*  備考　　　:
'*  更新履歴　: 2012/11/15 Rev 12.11.15 新規作成 by 酒匂
'************************************************************************
Dim xSql As String

 
    afUpdateStatus = False
      
    If vStatus = 5 Then
    '■初期INSERT
        xSql = " DELETE FROM W_処理状況 "
        xSql = xSql & " WHERE SESSIONID = '" & aglngSessionID & "'"
        xSql = xSql & "   AND 作成日時  = '" & agstrSakuseiYMD & "'"
    
        If cAdoExecSql(xSql, False) = False Then
            Call csPutLog("afUpdateStatus", dbErrDescription & " 【SQL】" & xSql, "Err_gmpi60")
            Exit Function
        End If
        
        xSql = " INSERT INTO W_処理状況 "
        xSql = xSql & " ([SESSIONID],[作成日時],[処理率]) "
        xSql = xSql & " VALUES ( "
        xSql = xSql & aglngSessionID
        xSql = xSql & ",'" & agstrSakuseiYMD & "'"
        xSql = xSql & "," & vStatus
        xSql = xSql & ")"
        
        If cAdoExecSql(xSql, False) = False Then
            Call csPutLog("afUpdateStatus", dbErrDescription & " 【SQL】" & xSql, "Err_gmpi60")
            Exit Function
        End If
        
    Else
    '■ｽﾃｰﾀｽUPDATE
        xSql = " UPDATE W_処理状況 SET "
        xSql = xSql & " 処理率 = " & vStatus
        xSql = xSql & " WHERE SESSIONID=" & aglngSessionID
        xSql = xSql & " AND 作成日時='" & agstrSakuseiYMD & "'"
        
        If cAdoExecSql(xSql, False) = False Then
            Call csPutLog("afUpdateStatus", dbErrDescription & " 【SQL】" & xSql, "Err_gmpi60")
            Exit Function
        End If
        
    End If
            
    afUpdateStatus = True
    
End Function






