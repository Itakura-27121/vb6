Attribute VB_Name = "common"
'************************************************************************
'   プログラム名 ：共通関数
'************************************************************************
Option Explicit
Option Base 0

Private Declare Function GetPrivateProfileString _
  Lib "kernel32" _
  Alias "GetPrivateProfileStringA" _
  (ByVal strSection As String, _
   ByVal strKeyName As String, _
   ByVal strDefault As String, _
   ByVal strReturned As String, _
   ByVal lngSize As Long, _
   ByVal strFileName As String) _
As Long

Private Declare Function GetComputerName Lib "kernel32" _
Alias "GetComputerNameA" (ByVal lpBuffer As String, nSize As Long) As Long

'***    INIファイルより取得した情報を格納   ***
Public gIniLongFileName As String

Public Declare Function WritePrivateProfileString Lib "kernel32" Alias "WritePrivateProfileStringA" (ByVal lpApplicationName As String, ByVal lpKeyName As Any, ByVal lpString As Any, ByVal lpFileName As String) As Long
Declare Sub ExitProcess Lib "kernel32" (ByVal uExitCode As Long)
Public Declare Function OpenProcess Lib "kernel32" (ByVal DWDESIREDACCESS As Long, BYVALBINHERITHANDLE As Long, ByVal DWPROCESSID As Long) As Long
Private Declare Sub Sleep Lib "kernel32" (ByVal DWMILLISECONDS As Long)
Public Declare Function GetExitCodeProcess Lib "kernel32" (ByVal hProcess As Long, lpExitCode As Long) As Long  ' 指定されたプロセスの終了状態を取得する関数の宣言

Public Const STILL_ACTIVE = &H103&
Public Const NO_ERROR = 0
Public Const FILE_ATTRIBUTE_ARCHIVE = &H20

Public Const PROCESS_QUERY_INFORMATION = &H400&

Public bFlgHattyuuMsg As Boolean '発注警告ﾒｯｾｰｼﾞ出力ﾌﾗｸﾞ(TRUE:出力する,FALSE:出力しない)

Public Function cAppDupChk() As Boolean
'************************************************************************
'*  関数名　　: Public Function cAppDupChk() As Boolean
'*  版数　　　: 001
'*  機能概要　: ＡＰ二重起動ﾁｪｯｸ
'*  引数　　　: 無し
'*  戻り値　　: True 二重起動でない　,False 二重起動
'*  備考　　　: 二重起動の場合、ＡＰを終了させること
'*  更新履歴　: 1999/06/14 Ver 001 版数を001とする  by 田代
'************************************************************************
    Dim xTitleName As String
    cAppDupChk = True
    
    If App.PrevInstance Then
        xTitleName = App.Title
        App.Title = App.Title & " "
        AppActivate xTitleName
        cAppDupChk = False
    End If
    
End Function

Public Function cfConnectDatabase()
'************************************************************************
'*  関数名　　: cfConnectDatabase()
'*  版数　　　: 001
'*  機能概要　: データベースに接続
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2001/02/22 Ver 001 版数を001とする  by 山村
'************************************************************************
    Dim ServerNM    As String   'SERVER
    Dim UserID      As String   'ユーザーＩＤ
    Dim PassWord    As String   'パスワード
    Dim DataBase    As String   'DBName

    On Error Resume Next
    

    'ユーザーID
    ServerNM = Trim(INIGetSettingString("SQLSERVER", "SERVER", CurDir & "\CONST.INI"))
    'ユーザーID
    UserID = Trim(INIGetSettingString("SQLSERVER", "USERID", CurDir & "\CONST.INI"))
    'パスワード
    PassWord = Trim(INIGetSettingString("SQLSERVER", "PASSWORD", CurDir & "\CONST.INI"))
    'DBName
    DataBase = Trim(INIGetSettingString("SQLSERVER", "DATABASE", CurDir & "\CONST.INI"))
    
    adoConn.ConnectionString = "PROVIDER=SQLOLEDB;SERVER=" & ServerNM & ";UID=" & _
                            UserID & ";PWD=" & PassWord & ";DATABASE=" & DataBase & ";OPTION=3"
    adoConn.Open
    
    If Err = 0 Then
        '成功
        cfConnectDatabase = True
    Else
        '失敗
        cfConnectDatabase = False
'       Call ExitProcess(100)
    End If
    
End Function

Public Function cfConnectDatabaseWithRetry(vRetryLimit As Integer, vWaitSeconds As Integer)
    '************************************************************************
    '*  関数名　　: cfConnectDatabaseWithRetry()
    '*  機能概要　: データベースに接続（リトライ機能付き）
    '*  引数　　　: vRetryLimit  - リトライ限度回数
    '*      　　　: vWaitSeconds - リトライ待機秒数
    '*  戻り値　　: True 成功, False 失敗
    '*  備考　　　:
    '*  更新履歴　: Rev 24.5.15  V2A9-1009 発注締異常終了時のリトライ処理追加の件 by 鈴木隆士
    '************************************************************************
    Dim xExeName As String
    xExeName = App.EXEName
    Dim xRetryCount As Integer
    xRetryCount = 0

    On Error Resume Next

Connect:

    If cfConnectDatabase() Then
        If xRetryCount = 0 Then
            Call csPutLog("cfConnectDatabaseWithRetry", "DB接続成功", xExeName)
        Else
            Call csPutLog("cfConnectDatabaseWithRetry", "DB接続成功（リトライ）", xExeName)
        End If
        cfConnectDatabaseWithRetry = True
    Else
        ' DB接続失敗時、リトライ限度回数までリトライを行う
        xRetryCount = xRetryCount + 1
        If xRetryCount > vRetryLimit Then
            Call csPutLog("cfConnectDatabaseWithRetry", "DB接続失敗 リトライ限度回数に達しているため処理中断", xExeName)
            cfConnectDatabaseWithRetry = False
        Else
            Call csPutLog("cfConnectDatabaseWithRetry", "DB接続失敗 " & xRetryCount & "回目のリトライを実施（限度回数：" & vRetryLimit & "回）", xExeName)
            ' 設定秒数リトライを待機する
            Sleep vWaitSeconds * 1000
            GoTo Connect
        End If
    End If

End Function

Public Function INIGetSettingString(strSection As String, _
                                    strKeyName As String, _
                                    strFile As String) As String
'************************************************************************
'*  関数名　　: Public Function INIGetSettingString() As String
'*  版数　　　: 001
'*  機能概要　: 指定されたINIファイルからString型の値を返す
'*  引数　　　: strSection -  参照するセクション
'*  　　　　　: strKeyName -  見つけるキーの名前
'*  　　　　　: strFile-  参照するINIファイルのパスと名前
'*  戻り値　　: String値
'*  備考　　　:
'*  更新履歴　: 2001/04/10 Ver 001 版数を001とする  by 山口
'************************************************************************
  
  Dim strBuffer As String * 256
  Dim intSize As Integer
  Dim strDefault As String

  On Error GoTo PROC_ERR
  
  intSize = GetPrivateProfileString(strSection, strKeyName, strDefault, strBuffer, 256, strFile)

  INIGetSettingString = Left$(strBuffer, intSize)

PROC_EXIT:
  Exit Function
  
PROC_ERR:
'  MsgBox "Error: " & Err.Number & ". " & Err.Description, , _
    "INIGetSettingString"
  Resume PROC_EXIT
  
End Function
Public Function cfCloseDatabase()
'************************************************************************
'*  関数名　　: cfCloseDatabase()
'*  版数　　　: 001
'*  機能概要　: データベースの接続解除
'*  引数　　　: 無し
'*  戻り値　　:
'*  備考　　　:
'*  更新履歴　: 2001/02/21 Ver 001 版数を001とする  by 山村
'************************************************************************
On Error Resume Next

    Set adoCmd = Nothing
    adoConn.Close
    Set adoConn = Nothing
    
End Function

Public Function cDaoSel2Mem(pSQL As String, pRecBuf() As String, Optional pMaxRec As Long = 0, Optional _
                            pMsgBox As Boolean = False, Optional pTuikaFlg As Boolean = False) As Integer
'************************************************************************
'*  関数名　　: Public Function cDaoSel2Mem() As Integer
'*  版数　　　: 004
'*  機能概要　: 指定のSQLを発行し、その検索結果をString型2次元配列に格納
'*  引数　　　: pSQL As String(IN) SQL文 ,
'*  　　　　　: pRecBuf() As String(OUT) 抽出ﾃﾞｰﾀ(ﾌｨｰﾙﾄﾞ,ﾚｺｰﾄﾞ),
'*  　　　　　: Optional pMaxRec As Long = 0(IN) 最大ﾚｺｰﾄﾞ件数
'*  　　　　　: Optional pMsgBox As Boolean(IN) MsgBox区分
'*  　　　　　: Optional pTuikaFlg As Boolean = False(IN) ﾃﾞｰﾀを追加格納するか
'*  　　　　　:                     (True:追加格納する,False:0行目から格納する)
'*  戻り値　　: SQL_SUCCESS : 成功 ,SQL_DATA_NONE : ﾃﾞｰﾀ無し ,
'*  　　　　　: SQL_NG : 異常終了
'*  備考　　　: すでにﾃﾞｰﾀが格納されている配列(pRecBuf())の後に追加格納する
'*  　　　　　: ことも可能。(ただし、列数が等しいものに限る)
'*  更新履歴　: 1999/06/14 Ver 001 版数を001とする  by 田代
'*  　　　　　: 1999/08/10 Ver 002 cLogFlashへpMsgBoxを渡す by 田代
'*  　　　　　: 2000/07/03 Ver 003 すでにﾃﾞｰﾀが格納されている配列(pRecBuf())の
'*  　　　　　:                    後に追加格納できるよう修正    中島
'*  　　　　　: 2000/07/13 Ver 004 ﾃﾞｰﾀを配列に追加格納するか、または配列を
'*  　　　　　:                    初期化した後0行目から格納するか指定
'*  　　　　　:                    できるよう修正  中島
'*  　　　　　: 2000/08/18 Ver 003 ﾚｽﾎﾟﾝｽ改善 by 田代
'*  　　　　　: 2001/03/01 Ver 006 SQLServer用に変更 by 志藤
'*  　　　　　: 2009/09/04 Ver 007 CursorType修正 adOpenKeyset→adOpenForwardOnly by 山村
'************************************************************************
    Dim xRs As New Recordset
    Dim xIdx1 As Long        'ループカウンタ
    Dim xIdx2 As Long        'ループカウンタ
    Dim xColCnt As Long
    Dim xRowbuf As Variant
    Dim xWork As Variant    'ワーク
     
    '***    ｴﾗｰ処理ﾙｰﾁﾝ(ErrorHandler)を有効にする  ***
    On Error GoTo ErrorHandler
    
    cDaoSel2Mem = SQL_SUCCESS                 '戻り値初期化
    
    'ﾃﾞｰﾀを追加格納しない場合は配列を初期化する
    If pTuikaFlg = False Then
        Erase pRecBuf()
    End If
    
    xRs.ActiveConnection = adoConn
    xRs.Source = pSQL
'    xRs.CursorType = adOpenKeyset
    xRs.CursorType = adOpenForwardOnly
    xRs.LockType = adLockReadOnly
    xRs.Open
    
    If xRs.EOF = True Then
        cDaoSel2Mem = SQL_DATA_NONE        '戻り値セット
        xRs.Close
        Set xRs = Nothing
        
        Exit Function                       '０件の時処理を抜ける
    End If
    
    xColCnt = xRs.Fields.Count              '列数設定
    xIdx1 = cGetArrayCount(pRecBuf())      '行数設定
    
    Do While (Not xRs.EOF)
        ReDim Preserve pRecBuf(xColCnt - 1, xIdx1)
        For xIdx2 = 0 To xColCnt - 1 Step 1
            xWork = xRs.Fields(xIdx2)
            If IsNull(xWork) Then
               pRecBuf(xIdx2, xIdx1) = ""
            Else
               pRecBuf(xIdx2, xIdx1) = CStr(xWork)
            End If
        Next xIdx2
        xIdx1 = xIdx1 + 1
        '読込件数制限
        xRs.MoveNext
        If (pMaxRec > 0) And (xIdx1 >= pMaxRec) Then Exit Do
    Loop
    dbRecCnt = xIdx1
    xRs.Close
    Set xRs = Nothing
    Exit Function
    
'*------------------*
'*   異常終了処理    *
'*------------------*
ErrorHandler:
    cDaoSel2Mem = SQL_NG
    dbErrNumber = Err.Number
    dbErrDescription = Err.Description
    On Error GoTo 0
End Function

Public Function cAdoExecSql(pSQL As String, Optional pMsgBox As Boolean = True) As Boolean
'************************************************************************
'*  関数名　　: Public Function cAdoExecSql() As Boolean
'*  版数　　　: 003
'*  機能概要　: SQL実行処理
'*  引数　　　: pSQL As String(IN) SQL文
'*  　　　　　: Optional pMsgBox As Boolean = True(IN) MsgBox区分
'*  戻り値　　: True : 成功 ,False : 異常終了
'*  備考　　　:
'*  更新履歴　: 2001/07/18 Ver 001 版数を001とする  by 志藤
'************************************************************************
Dim cmd As ADODB.Command

    On Error GoTo ErrorHandler
    
    Set cmd = New ADODB.Command
    cmd.ActiveConnection = adoConn
    cmd.CommandText = pSQL
'' add-sta 2006/10/26 by abe タイムアウトを起こしているので対策として
    cmd.CommandTimeout = 60
'' add-end
    cmd.Execute
    
    cAdoExecSql = True
    Exit Function
ErrorHandler:
    cAdoExecSql = False
    dbErrNumber = Err.Number
    dbErrDescription = Err.Description
    If pMsgBox = True Then
        MsgBox "DB SQL Execute Error! " & dbErrDescription
    End If
    On Error GoTo 0
End Function

Public Function cAdoExecSql_TimeoutExtend(pSQL As String, pTimeout As Long) As Boolean
'************************************************************************
'*  関数名　　: Public Function cAdoExecSql_withTimeout() As Boolean
'*  版数　　　: 001
'*  機能概要　: SQL実行処理(タイムアウト秒数指定可能)
'*  引数　　　: pSQL As String(IN) SQL文
'*  　　　　　: pTimeout As Long タイムアウト秒数
'*  戻り値　　: True : 成功 ,False : 異常終了
'*  備考　　　:
'*  更新履歴　: 2018/03/20 No.18_010 日別実働時間作成処理の改善(s-840) by 末永
'************************************************************************
Dim cmd As ADODB.Command

    On Error GoTo ErrorHandler
    
    Set cmd = New ADODB.Command
    cmd.ActiveConnection = adoConn
    cmd.CommandText = pSQL

    cmd.CommandTimeout = pTimeout

    cmd.Execute
    
    cAdoExecSql_TimeoutExtend = True
    Exit Function
ErrorHandler:
    cAdoExecSql_TimeoutExtend = False
    dbErrNumber = Err.Number
    dbErrDescription = Err.Description

    On Error GoTo 0
End Function


Public Function cInsertErrorInfo(ByVal vErrNumber As Long, _
                                 ByVal vErrDescription As String, _
                                 ByVal vErrSource As String, _
                                 ByVal vPlaceName As String, _
                                 Optional ByVal vComCD As Long = 0, _
                                 Optional ByVal vLogonID As String = "", _
                                 Optional ByVal vComType As Integer = 0, _
                                 Optional ByVal vAdmin_LogonID As String = "", _
                                 Optional ByVal vClientIP As String = "", _
                                 Optional ByVal vSessionID As String = "", _
                                 Optional ByVal vPROCID As String = "", _
                                 Optional ByVal vWK_ComType As Integer = 0, _
                                 Optional ByVal vWK_ComCD As Long = 0, _
                                 Optional ByVal vWK_BrcCD As Integer = 0) As Boolean
'************************************************************************
'*  関数名      : Public Function cInsertErrorInfo() As Boolean
'*  機能概要    : エラー情報登録処理
'*  引数        : ByVal vErrNumber      : エラーコード
'*              : ByVal vErrDescription : エラー詳細
'*              : ByVal vErrSource      : エラーソース
'*              : ByVal vPlaceName      : 発生個所
'*              : ByVal vComCD          : ログオン企業CD（省略時：0）
'*              : ByVal vLogonID        : ログオンユーザID（省略時：""）
'*              : ByVal vComType        : ログオン利用者区分（省略時：0）
'*              : ByVal vAdmin_LogonID  : 管理者ユーザID（省略時：""）
'*              : ByVal vClientIP       : クライアントIP（省略時：""）
'*              : ByVal vSessionID      : SESSIONID（省略時：""）
'*              : ByVal vPROCID         : プログラムID（省略時：""）
'*              : ByVal vWK_ComType     : 利用者区分（省略時：0）
'*              : ByVal vWK_ComCD       : 企業CD（省略時：0）
'*              : ByVal vWK_BrcCD       : 店舗CD（省略時：0）
'*  戻り値      : True : 成功 ,False : 異常終了
'*  備考        :
'*  更新履歴    : Rev 15.8.27  No.15_050 エラー検知、操作ログ取得 新規作成 by 吉村
'************************************************************************
    Dim ServerNM    As String   'SERVER
    Dim UserID      As String   'ユーザーＩＤ
    Dim PassWord    As String   'パスワード
    Dim DataBase    As String   'DBName
    Dim xadoConn As New ADODB.Connection
    Dim xadoCmd As New ADODB.Command
    Dim xSql
    
    On Error GoTo ErrorHandler
    
    xSql = ""
    xSql = xSql & "INSERT INTO [L_エラー情報F] "
    xSql = xSql & "([発生日時]"
    xSql = xSql & ",[エラー区分]"
    xSql = xSql & ",[エラーコード]"
    xSql = xSql & ",[エラー詳細]"
    xSql = xSql & ",[エラーソース]"
    xSql = xSql & ",[発生個所]"
    xSql = xSql & ",[サーバー名]"
    xSql = xSql & ",[ログオン企業CD]"
    xSql = xSql & ",[ログオンユーザID]"
    xSql = xSql & ",[ログオン利用者区分]"
    xSql = xSql & ",[管理者ユーザID]"
    xSql = xSql & ",[クライアントIP]"
    xSql = xSql & ",[SESSIONID]"
    xSql = xSql & ",[プログラムID]"
    xSql = xSql & ",[利用者区分]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ") VALUES "
    xSql = xSql & "(" & cWrapString(Format(Now, "yyyy/mm/dd hh:nn:ss"), 19)
    xSql = xSql & ",3"
    xSql = xSql & "," & CStr(vErrNumber) & ""
    xSql = xSql & "," & cWrapString(vErrDescription, 200)
    xSql = xSql & "," & cWrapString(vErrSource, 100)
    xSql = xSql & "," & cWrapString(vPlaceName, 100)
    xSql = xSql & "," & cWrapString(cGetPcName(), 20)
    xSql = xSql & "," & vComCD
    xSql = xSql & "," & cWrapString(vLogonID, 8)
    xSql = xSql & "," & vComType
    xSql = xSql & "," & cWrapString(vAdmin_LogonID, 8)
    xSql = xSql & "," & cWrapString(vClientIP, 20)
    xSql = xSql & "," & cWrapString(vSessionID, 20)
    xSql = xSql & "," & cWrapString(vPROCID, 8)
    xSql = xSql & "," & vWK_ComType
    xSql = xSql & "," & vWK_ComCD
    xSql = xSql & "," & vWK_BrcCD
    xSql = xSql & ")"
    
    'ユーザーID
    ServerNM = Trim(INIGetSettingString("SQLSERVER", "SERVER", CurDir & "\CONST.INI"))
    'ユーザーID
    UserID = Trim(INIGetSettingString("SQLSERVER", "USERID", CurDir & "\CONST.INI"))
    'パスワード
    PassWord = Trim(INIGetSettingString("SQLSERVER", "PASSWORD", CurDir & "\CONST.INI"))
    'DBName
    DataBase = Trim(INIGetSettingString("SQLSERVER", "DATABASE", CurDir & "\CONST.INI"))
    Set xadoConn = New ADODB.Connection
    xadoConn.ConnectionString = "PROVIDER=SQLOLEDB;SERVER=" & ServerNM & ";UID=" & _
                            UserID & ";PWD=" & PassWord & ";DATABASE=" & DataBase & ";OPTION=3"
    xadoConn.Open
    Set xadoCmd = New ADODB.Command
    xadoCmd.ActiveConnection = xadoConn
    xadoCmd.CommandText = xSql
    xadoCmd.CommandTimeout = 60
    xadoCmd.Execute
    cInsertErrorInfo = True
    Exit Function
ErrorHandler:
    cInsertErrorInfo = False
    On Error GoTo 0
End Function

Function cWrapString(ByVal vStr, ByVal vLength) As String
'************************************************************************
'*  関数名      : Public Function cWrapString() As String
'*  機能概要    : 文字列の加工処理
'*  引数        : ByVal vStr    : 元文字列
'*              : ByVal vLength : 長さ
'*  戻り値      : 加工後文字列
'*  備考        :
'*  更新履歴    : Rev 15.8.27  No.15_050 エラー検知、操作ログ取得 新規作成 by 吉村
'************************************************************************
    cWrapString = "'" & Left(Replace(vStr, "'", "’"), vLength) & "'"
End Function

Function cGetPcName() As String
'************************************************************************
'*  関数名      : Public Function cGetPcName() As Boolean
'*  機能概要    : コンピュータ名取得処理
'*  引数        : なし
'*  戻り値      : コンピュータ名
'*  備考        :
'*  更新履歴    : Rev 15.8.27  No.15_050 エラー検知、操作ログ取得 新規作成 by 吉村
'************************************************************************
    Dim buf As String * 256
    Dim size As Long
    Dim r As Long
    size = 256
    r = GetComputerName(buf, size)
    cGetPcName = Left$(buf, size)
End Function

Public Function cEMsg(pMessage As String)
'************************************************************************
'*  関数名　　: Public Function cEMsg()
'*  版数　　　: 001
'*  機能概要　: ｴﾗｰﾒｯｾｰｼﾞﾎﾞｯｸｽ出力
'*  引数　　　: pMessage As String(IN) 出力ﾒｯｾｰｼﾞ
'*  戻り値　　: VbOk(Okﾎﾞﾀﾝ)
'*  備考　　　:
'*  更新履歴　: 1999/06/14 Ver 001 版数を001とする  by 田代
'************************************************************************
    Dim DType As Integer
    
    DType = vbOKOnly + vbExclamation
    Beep
    cEMsg = MsgBox(pMessage, DType, "エラー")
    
End Function

Public Function cGMsg(pMessage As String)
'************************************************************************
'*  関数名　　: Public Function cGMsg()
'*  版数　　　: 001
'*  機能概要　: ｶﾞｲﾄﾞﾒｯｾｰｼﾞﾎﾞｯｸｽ出力
'*  引数　　　: pMessage As String(IN) 出力ﾒｯｾｰｼﾞ
'*  戻り値　　: VbOk(Okﾎﾞﾀﾝ)
'*  備考　　　:
'*  更新履歴　: 1999/06/14 Ver 001 版数を001とする  by 田代
'************************************************************************
    Dim DType As Integer
    
    DType = vbOKOnly + vbInformation
    Beep
    cGMsg = MsgBox(pMessage, DType, "ガイド")
    
End Function
Public Function cGetArrayCount(pRecBuf() As String) As Long
'************************************************************************
'*  関数名　　: Public Function cGetArrayCount() As Long
'*  版数　　　: 001
'*  機能概要　: cDaoSel2Memにおいて、配列(pRecBuf())に格納したい行(2次元目の
'*  　　　　　: 添字)を求める
'*  引数　　　: pRecBuf() As String(IN)
'*  戻り値　　: 格納開始行(2次元目添字)
'*  備考　　　:
'*  更新履歴　: 2000/06/29 Ver 001 中島
'************************************************************************
    '要素数が0の配列はｴﾗｰﾄﾗｯﾌﾟさせる
    On Error GoTo ErrorHandler
    '戻り値 = 配列の2次元目MAX値+1 を設定
    cGetArrayCount = UBound(pRecBuf, 2) + 1
    Exit Function
    
ErrorHandler:
    '配列にﾃﾞｰﾀがひとつも存在しないとき、戻り値 = 0を設定
    cGetArrayCount = 0
End Function

Public Function cGetArrayCount2(pRecBuf() As String) As Long
'************************************************************************
'*  関数名　　: Public Function cGetArrayCount() As Long
'*  版数　　　: 001
'*  機能概要　: cDaoSel2Memにおいて、配列(pRecBuf())に格納したい行(2次元目の
'*  　　　　　: 添字)を求める
'*  引数　　　: pRecBuf() As String(IN)
'*  戻り値　　: 格納開始行(1次元目添字)
'*  備考　　　:
'*  更新履歴　: 2000/06/29 Ver 001 中島
'************************************************************************
    '要素数が0の配列はｴﾗｰﾄﾗｯﾌﾟさせる
    On Error GoTo ErrorHandler
    '戻り値 = 配列の2次元目MAX値+1 を設定
    cGetArrayCount2 = UBound(pRecBuf) + 1
    Exit Function
    
ErrorHandler:
    '配列にﾃﾞｰﾀがひとつも存在しないとき、戻り値 = 0を設定
    cGetArrayCount2 = 0
End Function

Public Function cSetTime() As String
'************************************************************************
'*  関数名　　: Public Function cSetTime() As String
'*  版数　　　: 001
'*  機能概要　: ｼｽﾃﾑ日付のﾌｫｰﾏｯﾄ編集
'*  引数　　　: 無し
'*  戻り値　　: ｼｽﾃﾑ日付 (YYYY/MM/DD HH:MM:SS)
'*  備考　　　: ﾌｫｰﾑ右上のlblTimeに表示
'*  更新履歴　: 1999/06/14 Ver 001 版数を001とする  by 田代
'************************************************************************
    cSetTime = Format(Date, "YYYY/MM/DD") & " " & Format(Time, "HH:MM:SS")
    
End Function

Public Function cDaoGetData(pTBLName As String, pItemName As String, Optional pWhereCnd As String = "", Optional pValue As Variant, Optional pMsgBox As Boolean = False) As Boolean
'************************************************************************
'*  関数名　　: Public Function cDaoGetData() As Boolean
'*  版数　　　: 003
'*  機能概要　: ﾚｺｰﾄﾞ存在ﾁｪｯｸ処理、及び単項目取得
'*  引数　　　: pTBLName As String(IN) ﾃｰﾌﾞﾙ名,
'*  　　　　　: pItemName As String(IN) ﾌｨｰﾙﾄﾞ名,
'*  　　　　　: Optional pWhereCnd As String = ""(IN) 条件,
'*  　　　　　: Optional pValue As Variant(OUT) 取得値
'*  　　　　　: Optional pMsgBox As Boolean = True(IN) MsgBox区分
'*  戻り値　　: True : 存在する　,False : 存在しない or 異常終了
'*  備考　　　:
'*  更新履歴　: 1999/06/14 Ver 001 版数を001とする  by 田代
'*  　　　　　: 1999/08/04 Ver 002 引数pMsgBoxを追加し、
'*  　　　　　:            MsgBoxを出すか出さないか設定できるよう変更 by 田代
'*  　　　　　: 1999/08/10 Ver 003 cLogFlashへpMsgBoxを渡す by 田代
'*  　　　　　: 2001/03/05 Ver 004 SQLServer用に変更 by 志藤
'************************************************************************
    Dim xRs As New Recordset
    Dim xSql As String
    
    On Error GoTo ErrorHandler
    
    xSql = "select " & pItemName & " from " & pTBLName
    If pWhereCnd <> "" Then
        xSql = xSql & " where " & pWhereCnd
    End If
    
    cDaoGetData = True
    
    xRs.ActiveConnection = adoConn
    xRs.Source = xSql
    xRs.CursorType = adOpenForwardOnly
    xRs.LockType = adLockReadOnly
    xRs.Open
    
    If xRs.EOF = True Then
        cDaoGetData = False
        xRs.Close
        Set xRs = Nothing
        Exit Function                       '０件の時処理を抜ける
    End If
    
    If Not IsMissing(pValue) Then
        pValue = IIf(IsNull(xRs.Fields(0)), "", xRs.Fields(0))
    End If
    
    xRs.Close
    Set xRs = Nothing
    Exit Function
ErrorHandler:
    cDaoGetData = False
    dbErrNumber = Err.Number
    dbErrDescription = Err.Description
    If pMsgBox = True Then
        MsgBox "DB SQL Execute Error! " & dbErrDescription
    End If
    On Error GoTo 0
End Function

Public Function Round2(xNum As Currency, xKeta As Integer) As Currency
'************************************************************************
'*  関数名　　: Public Function Round2() As Currency
'*  版数　　　: 001
'*  機能概要　: 四捨五入をします
'*  引数　　　: xNum 四捨五入したい数字
'*  引数　　　: xKeta:四捨五入桁(例：小数点第一位=1,1の位=0,10の位=-1)
'*  戻り値　　: 計算結果数値
'*  備考　　　:
'*  更新履歴　: 2001/03/21 Ver 001 版数を001とする  by 志藤
'************************************************************************
    Dim xTemp As Currency
    
    xTemp = 10 ^ Abs(xKeta)
    If xKeta > 0 Then                                 '少数部か整数部かの判断
'少数部での四捨五入処理
       Round2 = Format(xNum * xTemp, "0") / xTemp
    Else
'整数部での四捨五入処理
       Round2 = Format(xNum / xTemp, "0") * xTemp
    End If
End Function

Public Function RoundUp(xNum As Currency, xKeta As Integer) As Currency
'************************************************************************
'*  関数名　　: Public Function RoundUp() As Currency
'*  版数　　　: 001
'*  機能概要　: 切り上げをします
'*  引数　　　: xNum 切り上げしたい数字
'*  引数　　　: xKeta:切り上げ桁(例：小数点第一位=1,1の位=0,10の位=-1)
'*  戻り値　　: 計算結果数値
'*  備考　　　:
'*  更新履歴　: 2001/03/21 Ver 001 版数を001とする  by 志藤
'************************************************************************
    Dim xTemp As Currency
    Dim xNum2 As Currency
    
    xTemp = 10 ^ Abs(xKeta)
    If xNum < 0 Then
        xNum2 = Abs(xNum)
    Else
        xNum2 = xNum
    End If
    If xKeta > 0 Then
'少数部での切り上げ処理
       xNum2 = Format(xNum2 * xTemp + 0.4999, "0") / xTemp
    Else
'整数部での切り上げ処理
       xNum2 = Format(xNum2 / xTemp + 0.4999, "0") * xTemp
    End If
    If xNum < 0 Then
        RoundUp = xNum2 * -1
    Else
        RoundUp = xNum2
    End If
End Function

Public Function RoundDown(xNum As Currency, xKeta As Integer) As Currency
'************************************************************************
'*  関数名　　: Public Function RoundDown() As Currency
'*  版数　　　: 001
'*  機能概要　: 切り捨てをします
'*  引数　　　: xNum 切り捨てしたい数字
'*  引数　　　: xKeta:切り捨て桁(例：小数点第一位=1,1の位=0,10の位=-1)
'*  戻り値　　: 計算結果数値
'*  備考　　　:
'*  更新履歴　: 2001/03/21 Ver 001 版数を001とする  by 志藤
'************************************************************************
    Dim xTemp As Currency
    Dim xNum2 As Currency
    
    If xNum = 0 Then
        RoundDown = 0
        Exit Function
    End If
    
    xTemp = 10 ^ Abs(xKeta)
    If xNum < 0 Then
        xNum2 = Abs(xNum)
    Else
        xNum2 = xNum
    End If
    If xKeta > 0 Then                                 '少数部か整数部かの判断
'少数部での切り捨て処理
       xNum2 = Format(xNum2 * xTemp - 0.5, "0") / xTemp
    Else
'整数部での切り捨て処理
       xNum2 = Format(xNum2 / xTemp - 0.5, "0") * xTemp
    End If
    If xNum < 0 Then
        RoundDown = xNum2 * -1
    Else
        RoundDown = xNum2
    End If
End Function

Public Function StrCount(xStr As String) As Integer
'************************************************************************
'*  関数名　　: Public Function StrCount() As Integer
'*  版数　　　: 001
'*  機能概要　: 文字列の文字数をカウント(両端のスペースは除く)
'*  引数　　　: xStr As String : 対象文字列
'*  戻り値　　: 文字数
'*  備考　　　:
'*  更新履歴　: 2001/05/16 Ver 001 版数を001とする  by 志藤
'************************************************************************
Dim i As Integer
Dim xResult As Integer
    
    If IsNull(xStr) Then
        StrCount = 0
        Exit Function
    End If
    
    xResult = 0
    xStr = Trim(xStr)
    For i = 1 To Len(xStr)
        If Asc(Mid(xStr, i, 1)) >= 0 And Asc(Mid(xStr, i, 1)) <= &HFF Then
        '半角文字
            xResult = xResult + 1
        Else
        '全角文字
            xResult = xResult + 2
        End If
    Next
    StrCount = xResult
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

Public Function StringChk(xStr As String) As Boolean
'************************************************************************
'*  関数名　　: Public Function StringChk() As Boolean
'*  版数　　　: 001
'*  機能概要　: 文字列チェック
'*  引数　　　: xStr As String : 対象文字列
'*  戻り値　　: 文字数
'*  備考　　　: SQL構文違反文字と全角文字は禁止
'*  更新履歴　: 2001/05/16 Ver 001 版数を001とする  by 志藤
'************************************************************************
Dim i As Integer
    
    If IsNull(xStr) Then
        StringChk = False
        Exit Function
    End If
    
    xStr = Trim(xStr)
    For i = 1 To Len(xStr)
        'SQL対応チェック(39=' 34=")
        If Mid(xStr, i, 1) = Chr(39) Or Mid(xStr, i, 1) = Chr(34) Then
            StringChk = False
            Exit Function
        End If
        
        If Asc(Mid(xStr, i, 1)) >= 0 And Asc(Mid(xStr, i, 1)) <= &HFF Then
        '半角文字

        Else
        '全角文字
            StringChk = False
            Exit Function
        End If
    Next
    StringChk = True
End Function

Sub csInsLog(apSyoriKbn As Integer, apstrSQL As String, aplngRecCnt As Long, apstrStatus As Currency, apstrMsg As String, _
             apstrLogId As String, apstrProcId As String, Optional apbolDbCon As Boolean = False)
'*******************************************************************************************************************
'*  関数名　　: csInsLog()
'*  版数　　　: 001
'*  機能概要　: ログを書き込む
'*  引数　　　: apSyoriKbn  処理区分(IN)  0=参照,1=登録・更新・削除
'*  　　　　　: apstrSQL    実行SQL文(IN)
'*      　　　: aplngRecCnt 実行レコード数(IN)
'*      　　　: apstrStatus 実行結果(ERR.NUMBER)
'*      　　　: apstrMSG    実行結果(ERR.DESCRIPTION)
'*      　　　: apstrLogId  ﾛｸﾞｲﾝID(IN)
'*      　　　: apstrProcId ﾌﾟﾛｸﾞﾗﾑID(IN)
'*      　　　: apbolDbCon  True=データベース接続解除あり, False=なし(IN)
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2001/06/01 Ver 001 版数を001とする  by 山村
'*******************************************************************************************************************
Dim apstrLogSQL
Dim apstrNowTime

    On Error Resume Next
    
    '2000BYTEで切り捨て
    apstrSQL = LeftB(apstrSQL, 2000)
    apstrNowTime = Format(Now, "yyyy/mm/dd hh:nn:ss")
    
    If (apbolDbCon) Then
        'ﾃﾞｰﾀﾍﾞｰｽ接続
        If Not (cfConnectDatabase) Then Exit Sub
    End If
    
    apstrMsg = Replace(apstrMsg, "'", Chr(34))
    apstrSQL = Replace(apstrSQL, "'", Chr(34))
    
    apstrLogSQL = "Insert into L_ﾛｸﾞ(ﾕｰｻﾞID,処理ID,処理区分,処理ｽﾃｰﾀｽ,処理MSG,処理SQL,処理件数,処理日時) "
    apstrLogSQL = apstrLogSQL & "values ('" _
                            & apstrLogId & "', '" _
                            & apstrProcId & "'," _
                            & apSyoriKbn & "," _
                            & apstrStatus & ",'" _
                            & apstrMsg & "','" _
                            & apstrSQL & "'," _
                            & aplngRecCnt & ",'" _
                            & apstrNowTime & "')"
    
    adoConn.Execute (apstrLogSQL)
    
    If (apbolDbCon) Then
        'ﾃﾞｰﾀﾍﾞｰｽ接続解除
        Call cfCloseDatabase
    End If

End Sub

Sub csInsBatchLog(apstrprogId As String, apstrSTime As String, apstrETime As String, apstrMsg As String, Optional apbolDbCon As Boolean = False)
'*******************************************************************************************************************
'*  関数名　　: csInsBatchLog()
'*  版数　　　: 001
'*  機能概要　: ログを書き込む(ﾊﾞｯﾁ管理F)
'*  引数　　　: apstrprogId     ﾌﾟﾛｸﾞﾗﾑID(IN)
'*  　　　　　: apstrSTime      実行開始時間(IN)
'*      　　　: apstrETime      実行終了時間(IN)
'*      　　　: apstrMsg        実行結果(IN)
'*      　　　: apbolDbCon      True=データベース接続解除あり, False=なし(IN)
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2001/06/19 Ver 001 版数を001とする  by 山村
'*******************************************************************************************************************
Dim apstrLogSQL

    On Error Resume Next
    
    If (apbolDbCon) Then
        'ﾃﾞｰﾀﾍﾞｰｽ接続
        If Not (cfConnectDatabase) Then Exit Sub
    End If
    
    apstrLogSQL = "Insert into L_ﾊﾞｯﾁ管理F(ProgramID,StartTime,EndTime,処理ｽﾃｰﾀｽ) "
    apstrLogSQL = apstrLogSQL & "values ('" _
                            & apstrprogId & "','" _
                            & apstrSTime & "','" _
                            & apstrETime & "','" _
                            & apstrMsg & "')"
    
    adoConn.Execute (apstrLogSQL)
    
    Call csInsMailLog(apstrprogId, apstrMsg, 1, "", "", False)
    
    If (apbolDbCon) Then
        'ﾃﾞｰﾀﾍﾞｰｽ接続解除
        Call cfCloseDatabase
    End If

End Sub

Sub csLMailSet(aparyLog() As String, Optional apbolDbCon As Boolean = False)
'*******************************************************************************************************************
'*  関数名　　: csLMailSet()
'*  版数　　　: 001
'*  機能概要　: 配列からﾒｰﾙFに書き込む(L_ﾒｰﾙF)
'*  引数　　　: aparyLog        データ入力用配列
'*              ProgramID,ﾒｰﾙｱﾄﾞﾚｽ,ﾌｧｲﾙ名,行番号,企業名,営業所名,ﾒｯｾｰｼﾞ
'*      　　　: apbolDbCon      True=データベース接続解除あり, False=なし(IN)
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2001/06/19 Ver 001 版数を001とする  by 山村
'*******************************************************************************************************************
Dim apintIdx As Integer
Dim apDBConn As Boolean

On Error GoTo Error_Proc:

    If apbolDbCon = True Then
        'ﾃﾞｰﾀﾍﾞｰｽ接続
        If Not (cfConnectDatabase()) Then
            Exit Sub
        End If
    End If

    adoConn.BeginTrans
    
    apintIdx = 0
    Do Until apintIdx > UBound(aparyLog, 2)
        Call csInsMailLog(aparyLog(0, apintIdx), aparyLog(6, apintIdx), aparyLog(1, apintIdx), CLng(aparyLog(3, apintIdx)), aparyLog(2, apintIdx), aparyLog(4, apintIdx), aparyLog(5, apintIdx), False)
        apintIdx = apintIdx + 1
    Loop
        
    adoConn.CommitTrans
        
    If apbolDbCon = True Then
        'ﾃﾞｰﾀﾍﾞｰｽ接続解除
        Call cfCloseDatabase
    End If
Exit Sub

Error_Proc:
    adoConn.RollbackTrans
        
End Sub

Sub csInsMailLog(apstrprogId As String, apstrMsg As String, apstrMail As String, Optional apintLine As Long = 1, Optional apstrFileNm As String = "", _
                 Optional apstrKigyo As String = "", Optional apstrTenpo As String = "", Optional apbolDbCon As Boolean = False)
'*******************************************************************************************************************
'*  関数名　　: csInsMailLog()
'*  版数　　　: 001
'*  機能概要　: ﾒｰﾙFに書き込む(L_ﾒｰﾙF)
'*  引数　　　: apstrprogId     ﾌﾟﾛｸﾞﾗﾑID(IN)
'*      　　　: apstrMsg        実行結果(IN)
'*      　　　: apstrKigyo      企業名、仕入先名(IN)
'*      　　　: apstrTenpo      店舗名、営業所名(IN)
'*      　　　: apbolDbCon      True=データベース接続解除あり, False=なし(IN)
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2001/06/19 Ver 001 版数を001とする  by 山村
'*******************************************************************************************************************
Dim apstrLogSQL

    On Error Resume Next
       
    If (apbolDbCon) Then
        'ﾃﾞｰﾀﾍﾞｰｽ接続
        If Not (cfConnectDatabase) Then Exit Sub
    End If
       
    apstrLogSQL = "Insert into L_ﾒｰﾙF(ﾒｰﾙｱﾄﾞﾚｽ,ProgramID,ﾌｧｲﾙ名,行番号,企業名,営業所名,ﾒｯｾｰｼﾞ) "
    apstrLogSQL = apstrLogSQL & "values ('" _
                            & apstrMail & "', '" _
                            & apstrprogId & "','" _
                            & apstrFileNm & "'," _
                            & apintLine & ",'" _
                            & apstrKigyo & "','" _
                            & apstrTenpo & "','" _
                            & apstrMsg & "')"
    
    adoConn.Execute (apstrLogSQL)
    
    If (apbolDbCon) Then
        'ﾃﾞｰﾀﾍﾞｰｽ接続解除
        Call cfCloseDatabase
    End If
End Sub

'************************************************************************
'*  関数名　　: Public Function cMakeAllDir() As Boolean
'*  版数　　　: 001
'*  機能概要　: 指定されたフルパスの親フォルダから、存在チェックを行い、
'*  　　　　　: フォルダがなければ全て作成する。
'*  引数　　　: pPath   As String (IN)
'*  戻り値　　: True : 正常 , False : pPath のエラー
'*  備考　　　:
'*  更新履歴　: 1999/08/20 Ver 001 版数を001とする  by 内橋
'*  　　　　　: 2000/06/21 cCommon.basからcComFile.basへ関数を移動 by Kamiya
'************************************************************************
Public Function cMakeAllDir(pPath As String) As Boolean

    Dim wkDir1 As String
    Dim wkDir2 As String
    Dim wkLen As Long

On Error GoTo ErrorHandler

    wkDir1 = ""
    wkDir2 = ""
    wkLen = 1

    '一番右に"\"がない時は付ける
    Call cSetYenMark(pPath)

    Do
        wkDir1 = Mid(pPath, wkLen)
        wkDir2 = wkDir2 & Left(wkDir1, InStr(wkDir1, "\"))
        wkLen = Len(wkDir2) + 1
        If Dir(wkDir2, vbDirectory) = "" Then
            Call MkDir(wkDir2)
        End If
    Loop Until wkLen > Len(pPath)

    cMakeAllDir = True

On Error GoTo 0

    Exit Function

ErrorHandler:

    cMakeAllDir = False

On Error GoTo 0

    Exit Function

End Function

'************************************************************************
'*  関数名　　: Public Sub cSetYenMark()
'*  版数　　　: 001
'*  機能概要　: パス名の一番右に"\"がなければ付けて返却する
'*  引数　　　: pPath   As String (IN/OUT)
'*  戻り値　　: なし
'*  備考　　　: ""の時又は、一番右が"\"の時は何もせず終了
'*  更新履歴　: 1999/08/20 Ver 001 版数を001とする  by 内橋
'*  　　　　　: 2000/06/21 cCommon.basからcComFile.basへ関数を移動 by Kamiya
'************************************************************************
Public Sub cSetYenMark(pPath As String)

    '値無しエラー
    If pPath = "" Then Exit Sub

    '"\"のチェック
    If Right(pPath, 1) <> "\" Then
        pPath = pPath & "\"
    End If

End Sub


Public Function cXMsg(pMessage As String, Optional pCaption As String = "")
'************************************************************************
'*  関数名　　: Public Function cXMsg()
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞﾎﾞｯｸｽ出力(ｷｬﾌﾟｼｮﾝの指定)
'*  引数　　　: pMessage As String(IN) 出力ﾒｯｾｰｼﾞ,
'*  　　　　　: pCaption As String = "" ﾒｯｾｰｼﾞﾎﾞｯｸｽのｷｬﾌﾟｼｮﾝ
'*  戻り値　　: VbOk(Okﾎﾞﾀﾝ)
'*  備考　　　:
'*  更新履歴　: 1999/06/14 Ver 001 版数を001とする  by 田代
'************************************************************************
    Dim DType As Integer
    
    DType = vbOKOnly + vbCritical
    Beep
    cXMsg = MsgBox(pMessage, DType, pCaption)
    
End Function

Public Function cWaitAPEnd(APPath As String, Optional pHide As Boolean = False, Optional pHideForm As Form) As Boolean
'************************************************************************
'*  関数名　　: Public Function cWaitAPEnd()
'*  版数　　　: 003
'*  機能概要　: ﾒﾆｭｰよりｱﾌﾟﾘｹｰｼｮﾝを起動
'*  引数　　　: APPath As String(IN) ｱﾌﾟﾘｹｰｼｮﾝﾊﾟｽ,
'*  　　　　　: Optional pHide As Boolean = False(IN)　ﾒﾆｭｰﾌｫｰﾑを非表示にするか
'*  　　　　　:  (True:非表示にする False:非表示にしない),
'*  　　　　　: Optional pHideForm As Form(IN)　対象ﾒﾆｭｰﾌｫｰﾑ
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　:
'************************************************************************
    Dim lngProcessId              As Long     '' プロセスＩＤ
    Dim lngProcessHandle          As Long     '' プロセスオブジェクトのハンドル
    Dim lngProcessExitCode        As Long     '' プロセスの状態
    Dim lngWin32apiResultCode     As Long     '' プロセスの終了コード

On Error GoTo ErrorHandler

    cWaitAPEnd = False
    
    If pHide = True Then
        pHideForm.Hide
    End If
    
    lngProcessId = Shell(APPath, vbNormalFocus)
    
  'プロセスオブジェクトのハンドルを取得
  lngProcessHandle = OpenProcess(PROCESS_QUERY_INFORMATION, False, lngProcessId)

  '新しいプロセスを作成できたとき
  If lngProcessHandle <> 0 Then
      
      bFlgHattyuuMsg = False '発注警告ﾒｯｾｰｼﾞ出力しないに設定
      
      'ポーリング
      Do
        Sleep 10
        'オペレーティングシステムに制御を渡す
        DoEvents
        'プロセスが終了していない間はプロセスの終了状態を取得
        lngWin32apiResultCode = GetExitCodeProcess(lngProcessHandle, lngProcessExitCode)

      Loop While lngProcessExitCode = STILL_ACTIVE
      
'      gPreSetTime = Format(Time, "HHMM") '前回時刻の再設定
      bFlgHattyuuMsg = True '発注警告ﾒｯｾｰｼﾞ出力するに設定

    End If
    If pHide = True Then
        pHideForm.Show
    End If
    cWaitAPEnd = True
    Exit Function
ErrorHandler:
    If pHide = True Then
        pHideForm.Show
    End If
End Function
Public Function cfConnectDatabase2(xType)
'************************************************************************
'*  関数名　　: cfConnectDatabase2()
'*  版数　　　: 001
'*  機能概要　: 起動元別データベース接続
'*  引数　　　: xType:起動元（本番:1,デモ:2,テスト:3）
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2001/12/27 Ver 001 版数を001とする  by 宮城
'************************************************************************
    Dim ServerNM    As String   'SERVER
    Dim UserID      As String   'ユーザーＩＤ
    Dim PassWord    As String   'パスワード
    Dim DataBase    As String   'DBName
    Dim IniName     As String   'INIファイル使用グループ名
    
    On Error Resume Next
    Select Case xType
    Case 1
        IniName = "SQLSERVER"
    Case 2
        IniName = "SQLSERVER_DEMO"
    Case 3
        IniName = "SQLSERVER_TEST"
    End Select

    'ユーザーID
    ServerNM = Trim(INIGetSettingString(IniName, "SERVER", CurDir & "\CONST.INI"))
    'ユーザーID
    UserID = Trim(INIGetSettingString(IniName, "USERID", CurDir & "\CONST.INI"))
    'パスワード
    PassWord = Trim(INIGetSettingString(IniName, "PASSWORD", CurDir & "\CONST.INI"))
    'DBName
    DataBase = Trim(INIGetSettingString(IniName, "DATABASE", CurDir & "\CONST.INI"))
    
    adoConn.ConnectionString = "PROVIDER=SQLOLEDB;SERVER=" & ServerNM & ";UID=" & _
                            UserID & ";PWD=" & PassWord & ";DATABASE=" & DataBase
    adoConn.Open
    
    If Err = 0 Then
        '成功
        cfConnectDatabase2 = True
    Else
        '失敗
        cfConnectDatabase2 = False
'       Call ExitProcess(100)
    End If
    
End Function

Public Sub asErrorLog_text(apIdx As Integer, apMsg As String, apLogNm As String)
'************************************************************************
'*  関数名　　: asErrorLog_text
'*  版数　　　: 001
'*  機能概要　: ログの吐きだし(Text)
'*  引数　　　: apIdx:行 , apMsg:ﾒｯｾｰｼﾞ, apLogNm:ログファイル名
'*  戻り値　　:
'*  備考　　　:
'*  更新履歴　: 2002/01/07 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apErrorFileName As String
Dim xFreefile As Integer
Dim xFilelength As Long
Dim xMsg As String

    xMsg = apIdx & ":" & apMsg & Chr(13) & Chr(10)
'ﾛｸﾞ出力用
    xFreefile = FreeFile
    apErrorFileName = CurDir & "\" & apLogNm & ".Txt"
    Open apErrorFileName For Binary Access Write As xFreefile
    xFilelength = LOF(xFreefile)
    Put xFreefile, xFilelength + 1, xMsg
    Close xFreefile
End Sub

Public Sub csGetGetudoDate(xDate As String, xShime As Integer, xFlg As Integer, _
                           ByRef xStartDay As String, ByRef xEndDay As String)
'************************************************************************
'*  関数名　　: Public Sub csGetGetudoDate()
'*  版数　　　: 001
'*  機能概要　: 月度開始日、終了日を返す
'*  引数　　　: xDate:入力月度, xShime:締日, xFlg:月度ﾌﾗｸﾞ
'*  戻り値　　: xStartDay:月度開始日, xEndDay:月度終了日
'*  備考　　　:
'*  更新履歴　: 2001/07/18 Ver 001 版数を001とする  by 山村
'************************************************************************

    If CInt(xShime) = 99 Then
        xStartDay = Format(xDate, "yyyy/mm/01")
        xEndDay = Format(DateAdd("d", -1, Format(DateAdd("m", 1, xDate), "yyyy/mm/01")), "yyyy/mm/dd")
    Else
        If xFlg = 0 Then
            xStartDay = Format(DateAdd("d", 1, Format(xDate, "yyyy/mm") & "/" & Format(xShime, "00")), "yyyy/mm/dd")
            xEndDay = Format(DateAdd("m", 1, xDate), "yyyy/mm") & "/" & Format(xShime, "00")
        Else
            xStartDay = Format(DateAdd("d", 1, Format(DateAdd("m", -1, xDate), "yyyy/mm") & "/" & Format(xShime, "00")), "yyyy/mm/dd")
            xEndDay = Format(xDate, "yyyy/mm") & "/" & Format(xShime, "00")
        End If
    End If
        
End Sub

Public Sub csGetGetudo(xDate As String, xShime As Integer, xFlg As Integer, ByRef xMonth As String)
'************************************************************************
'*  関数名　　: Public Sub csGetGetudo()
'*  版数　　　: 001
'*  機能概要　: 月度を返す
'*  引数　　　: xDate:入力日付, xShime:締日
'*  戻り値　　: xMonth:月度
'*  備考　　　:
'*  更新履歴　: 2001/07/18 Ver 001 版数を001とする  by 山村
'************************************************************************
    
    If CInt(xFlg) = 0 Then
        If CInt(Format(xDate, "d")) > CInt(xShime) Or CInt(xShime) = 99 Then
            xMonth = Format(xDate, "yyyy/mm")
        Else
            xMonth = Format(DateAdd("m", -1, xDate), "yyyy/mm")
        End If
    Else
        If CInt(Format(xDate, "d")) <= CInt(xShime) Then
            xMonth = Format(xDate, "yyyy/mm")
        Else
            xMonth = Format(DateAdd("m", 1, xDate), "yyyy/mm")
        End If
    End If
        
End Sub

Function cfGetNendoGetudo(apstrTaishoYMD As String, apstrKessanM As Integer, apstrKessanD As Integer, apintNendoFlg As Integer, apintGetudoFlg As Integer _
                        , apstrNendo As String, apstrGetudo As String)
'************************************************************************
'*  関数名　　: function cfNewGetNendo(apstrTaishoYMD, apstrKessanM, apstrKessanD, apintNendoFlg, apintGetudo)
'*  版数　　　: 001
'*  機能概要　: 年度と月度を取得する
'*  引数　　　: apstrTaishoM：対象年月日(yyyy/mm/dd)、apstrKessanM：決算月(m)
'*             、apstrKessanD：決算日(d)、apstrNendoFlg：年度ﾌﾗｸﾞ、apstrGetudoFlg：月度ﾌﾗｸﾞ
'*  戻り値　　: apstrNendo:年度(yyyy)、apstrGetudo:月度(yyyy/mm)
'*  備考　　　:
'*  更新履歴　: 2002/04/05 Ver 001 版数を001とする  by 宮城
'************************************************************************
Dim apstrKessanYMD As String
Dim apstrKessanGetudo As String
    
    '対象日の月度を求める
    Call csGetGetudo(apstrTaishoYMD, apstrKessanD, apintGetudoFlg, apstrGetudo)
    '決算年月日(仮)作成
    If CInt(apstrKessanD) = 99 Then
        apstrKessanYMD = Format(DateAdd("d", -1, DateAdd("m", 1, Format(apstrTaishoYMD, "yyyy") & "/" & Format(apstrKessanM & "/01", "mm/dd"))), "yyyy/mm/dd")
    Else
        apstrKessanYMD = Format(apstrTaishoYMD, "yyyy") & "/" & Format(apstrKessanM & "/" & apstrKessanD, "mm/dd")
    End If
    If apstrTaishoYMD > apstrKessanYMD Then
        apstrKessanYMD = Format(DateAdd("yyyy", 1, apstrKessanYMD), "yyyy/mm/dd")
    End If
    '決算日の月度を求める
    Call csGetGetudo(apstrKessanYMD, apstrKessanD, apintGetudoFlg, apstrKessanGetudo)
    
'    If (DatePart("m", apstrGetudo) > DatePart("m", apstrKessanGetudo)) Or DatePart("m", apstrKessanGetudo) = 12 Then
'        apstrNendo = DatePart("yyyy", DateAdd("yyyy", apintNendoFlg, apstrTaishoYMD))
'    Else
'        apstrNendo = DatePart("yyyy", DateAdd("yyyy", -1, DateAdd("yyyy", apintNendoFlg, apstrTaishoYMD)))
'    End If
    If CInt(apstrKessanM) = 12 And CInt(apstrKessanD) = 99 Then
        apstrNendo = DatePart("yyyy", apstrKessanYMD)
    Else
        apstrNendo = DatePart("yyyy", DateAdd("yyyy", apintNendoFlg - 1, apstrKessanYMD))
    End If
    
End Function


Public Function reName(xFileNm As String) As Boolean
'************************************************************************
'*  関数名　　: reName
'*  版数　　　: 001
'*  機能概要　: FTPデータ送信済みチェック
'*  引数　　　: xFileNm:ファイル(ﾌﾙﾊﾟｽ)
'*  戻り値　　: True:済み        false:送信中
'*  備考　　　:
'*  更新履歴　: 2001/04/12 Ver 001 初版登録 by 山村
'*            : Rev 15.05.15  PermissionDenied発生時の対応(保守) by 樋野
'************************************************************************
On Error GoTo Err_Proc

Dim agFreeFileNo As Integer

    reName = False
    
    Name xFileNm As xFileNm
    
    agFreeFileNo = FreeFile
    Open xFileNm For Input As agFreeFileNo
    Close agFreeFileNo
    
    reName = True
    
Exit Function

Err_Proc:
    dbErrNumber = Err.Number
    If dbErrNumber = "70" Then  'Permission Denied Error 発生
        Call csPutLog("common:rename", "PermissionDenied-Error", "ftpchk")
    End If
    
    On Error GoTo 0
    
End Function

Public Function reSetCsv(pStrLine As String) As String
'************************************************************************
'*  関数名　　: reSetCsv
'*  版数　　　: 001
'*  機能概要　: 『"』にはさまれている不要な『,』を削除
'*  引数　　　: pStrLine:csv の1行
'*  戻り値　　: 『"』にはさまれている不要な『,』を削除のデータ
'*  備考　　　:
'*  更新履歴　: 2004/06/15 Ver 001 初版登録 by 山村
'************************************************************************
Dim xIdx As Integer
Dim xFlg As Boolean
Dim xTmp As String

    xTmp = ""
    xFlg = False
    
    For xIdx = 1 To Len(pStrLine)
        If Mid(pStrLine, xIdx, 1) = Chr(34) Then
            If xFlg Then
                xFlg = False
            Else
                xFlg = True
            End If
        Else
            If (xFlg And Mid(pStrLine, xIdx, 1) <> ",") Or Not (xFlg) Then
                xTmp = xTmp & Mid(pStrLine, xIdx, 1)
            End If
        End If
    Next
    
    reSetCsv = xTmp
    
End Function

Public Function cfKanaWide(strSrcStr As String) As String
'************************************************************************
'*  関数名　　: cfKanaWide()
'*  版数　　　: 001
'*  機能概要　: 半角かなを全角かなに変換して返す
'*  引数　　　: 対象文字
'*  戻り値　　: 変換後文字
'*  備考　　　:
'*  更新履歴　: 2004/12/10 Ver 001 版数を001とする  by 山村
'************************************************************************

    Dim lngIndex As Long
    Dim strWTemp As String

    '変換後文字列のクリア！
    strWTemp = ""
    '検索開始位置を設定。
    lngIndex = 1

    Do Until lngIndex > Len(strSrcStr)
        '変換対象文字列から半角カナを検索。
        If Asc(Mid(strSrcStr, lngIndex, 1)) >= 166 And _
                               Asc(Mid(strSrcStr, lngIndex, 1)) <= 223 Then
            '最後の文字の対応。
            If lngIndex >= Len(strSrcStr) Then
                strWTemp = strWTemp & StrConv(Mid(strSrcStr, lngIndex, 1), vbWide)
            Else
            '変換対象文字が半角カナで、しかも濁点（ﾞ,ﾟ）付きかの判定
                If Asc(Mid(strSrcStr, lngIndex + 1, 1)) = 222 Or _
                                       Asc(Mid(strSrcStr, lngIndex + 1, 1)) = 223 Then
                    '変換及び格納
                    strWTemp = strWTemp & StrConv(Mid(strSrcStr, lngIndex, 2), vbWide)
                    lngIndex = lngIndex + 1
                Else
                    '変換及び格納
                    strWTemp = strWTemp & StrConv(Mid(strSrcStr, lngIndex, 1), vbWide)
                End If
            End If
        Else
            '半角カナ以外の文字はそのまま保管
            strWTemp = strWTemp & Mid(strSrcStr, lngIndex, 1)
        End If
        lngIndex = lngIndex + 1
    Loop

    '変換文字列を戻す。
    cfKanaWide = strWTemp

End Function

Public Sub csPutLog(ByVal pFunc As String, ByVal pMsg As String, ByVal pLogNm As String, Optional ByVal pFlg As Integer = 1)
'************************************************************************
'*  関数名　　: csPutLog
'*  版数　　　: 001
'*  機能概要　: ログの吐きだし(Text)
'*  引数　　　: pFunc:関数名 , pMsg:ｴﾗｰﾒｯｾｰｼﾞ, pLogNm:LOGﾌｧｲﾙ名称(拡張子不要), pFlg:Log吐出しﾌﾗｸﾞ (1:吐出)
'*  戻り値　　:
'*  備考　　　: ﾛｸﾞの吐出し(pFlgにより吐出し制御)
'*  更新履歴　: 2005/01/05 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xFileName As String
Dim xFreefile As Integer
Dim xFilelength As Long
Dim xMsg As String
Dim xFunc As String * 20
Dim xSysDate As String

    On Error GoTo Err_Proc
    
    If pFlg <> 1 Then Exit Sub  'ﾛｸﾞ吐出しﾌﾗｸﾞ(INI)が1以外はﾛｸﾞ吐出しをしない
    
    xFunc = pFunc
    xMsg = ""
    If gLogPutPath = "" Then
    'ｴﾗｰﾛｸﾞﾊﾟｽ
        gLogPutPath = Trim(INIGetSettingString("ERRORLOG", "PATH", CurDir & "\CONST.INI"))
    End If

    xSysDate = Format(Now, "yyyy/mm/dd hh:nn:ss")
    If pMsg = "処理開始" Then
        Call csLogFileControl(pLogNm & ".log")
        xMsg = Chr(13) & Chr(10)
    End If
    xMsg = xMsg & "ｽﾚｯﾄﾞID：" & App.ThreadID & "　発生時間：" & xSysDate & "　処理関数：" & xFunc & "処理内容：" & pMsg & Chr(13) & Chr(10)
    
    If gLogPutPath <> "" Then
        'ﾛｸﾞ出力
        xFreefile = FreeFile
        xFileName = gLogPutPath & "\ErrLog\" & pLogNm & ".log"
        Open xFileName For Binary Access Write As xFreefile
        xFilelength = LOF(xFreefile)
        Put xFreefile, xFilelength + 1, xMsg
        Close xFreefile
    End If
    
Exit Sub

Err_Proc:
    On Error GoTo 0 'ｴﾗｰを初期化
End Sub


Public Sub csLogFileControl(ByVal pLogFileNm As String)
'************************************************************************
'* 関数名　　: csLogFileControl()
'* 版数　　　: 001
'* 機能概要　: ログファイルに対して処理を行う
'* 引数　　　: 無し
'* 戻り値　　: True:正常, False:異常
'* 備考　　　: バックアップはログファイルサイズがLOGFILE_MAXSIZEを超えた場合に作成
'* 更新履歴　: 2006/12/25 Rev 001 新規作成 by 山村
'************************************************************************
Dim xLogDir As String
Dim xBackupDir As String
    
    On Error GoTo Err_Proc
   
    'ログファイルの絶対パス名を取得
    xLogDir = gLogPutPath & "\ErrLog\"
    
    'ログファイルのバックアップ先ディレクトリの絶対パスを取得
    xBackupDir = gLogPutPath & "\ErrLog\bkup"
    'ﾌｫﾙﾀﾞ存在ﾁｪｯｸ無ければ生成
    Call cMakeAllDir(xBackupDir)
    
    If Dir(xLogDir & "\" & pLogFileNm) <> "" Then
        'ログファイルのサイズが1MBを超えている場合はバックアップ作成
        If FileLen(xLogDir & "\" & pLogFileNm) > LOGFILE_MAXSIZE Then
            ' 最新のログファイルをバックアップディレクトリに移動
            Name xLogDir & "\" & pLogFileNm As xBackupDir & "\" & Left(pLogFileNm, Len(pLogFileNm) - 4) & "_" & Format(Now, "yyyymmddhhnn") & ".log"
        End If
    End If

Exit Sub

Err_Proc:
    On Error GoTo 0 'ｴﾗｰを初期化
    
End Sub

Public Sub csPutActionLog(ByVal vFileNm As String, ByVal vShoriKbn As String, ByVal vSql As String, ByVal vProgID As String, ByVal vUserType As String, ByVal vUserCd As Long)
'************************************************************************
'*  関数名　　: csPutActionLog
'*  版数　　　: 001
'*  機能概要　: アクションログの吐きだし(Text)
'*  引数　　　: vFileNm   :出力ﾌｧｲﾙ名
'*  　　　　　: vShoriKbn :処理区分("登録"or"更新"or"削除")
'*  　　　　　: vSql      :発行SQL
'*  　　　　　: vProgID   :ﾌﾟﾛｸﾞﾗﾑID
'*  　　　　　: vUserType :利用者区分("K":企業 or "S":仕入先 or "M":ﾒｰｶｰ)
'*  　　　　　: vUserCd   :利用者CD(企業の場合、企業CD  仕入先の場合、仕入先CD etc..)
'*  戻り値　　:
'*  備考　　　: ﾃｰﾌﾞﾙを登録・更新・削除時に使用
'*  更新履歴　: 2011/04/20 Ver 001 版数を001とする  by 神田
'************************************************************************
Dim xFileName As String
Dim xFreefile As Integer
Dim xFilelength As Long
Dim xFilePath As String
Dim xMsg As String
Dim xFunc As String * 20
Dim xSysDate As String

    On Error GoTo Err_Proc

    xMsg = ""
    
    If gActionLogPutPath = "" Then
    'ﾛｸﾞﾊﾟｽ
        gActionLogPutPath = Trim(INIGetSettingString("ACTIONLOG", "PATH", CurDir & "\CONST.INI"))
        If gActionLogPutPath = "" Then
            'ｱｸｼｮﾝﾛｸﾞﾊﾟｽが存在しない場合は、ｴﾗｰﾛｸﾞﾊﾟｽをｾｯﾄ
            gActionLogPutPath = Trim(INIGetSettingString("ERRORLOG", "PATH", CurDir & "\CONST.INI"))
        End If
    End If

    'ﾊﾞｯｸｱｯﾌﾟ処理
    Call csActionLogFileControl(vFileNm & ".log", vUserType, vUserCd)

    xSysDate = Format(Now, "yyyy/mm/dd hh:nn:ss")
    xMsg = xMsg & "ﾌﾟﾛｸﾞﾗﾑID:" & vProgID & "　発生時間：" & xSysDate & "　処理区分：" & vShoriKbn & "　SQL：" & vSql
    xMsg = xMsg & Chr(13) & Chr(10)
    
    If gActionLogPutPath <> "" Then
        xFilePath = gActionLogPutPath & "\" & vUserType & vUserCd
        'ﾌｫﾙﾀﾞ存在ﾁｪｯｸ無ければ生成
        Call cMakeAllDir(xFilePath)
        'ﾛｸﾞ出力
        xFreefile = FreeFile
        xFileName = xFilePath & "\" & vFileNm & ".log"
        Open xFileName For Binary Access Write As xFreefile
        xFilelength = LOF(xFreefile)
        Put xFreefile, xFilelength + 1, xMsg
        Close xFreefile
    End If
    
Exit Sub

Err_Proc:
    On Error GoTo 0 'ｴﾗｰを初期化
End Sub

Public Sub csActionLogFileControl(ByVal vLogFileNm As String, ByVal vUserType As String, ByVal vUserCd As Long)
'************************************************************************
'* 関数名　　: csLogFileControl()
'* 版数　　　: 001
'* 機能概要　: アクションログファイルに対してバックアップ処理を行う
'* 引数　　　: 無し
'* 戻り値　　: 無し
'* 備考　　　: バックアップはログファイルサイズがLOGFILE_MAXSIZEを超えた場合に作成
'* 更新履歴　: 2011/04/20 Rev 001 新規作成 by 神田
'************************************************************************
Dim xLogDir As String
Dim xBackupDir As String
    
    On Error GoTo Err_Proc
   
    'ログファイルの絶対パス名を取得
    xLogDir = gActionLogPutPath & "\" & vUserType & vUserCd & "\"
    
    'ログファイルのバックアップ先ディレクトリの絶対パスを取得
    xBackupDir = xLogDir & "bkup"
    'ﾌｫﾙﾀﾞ存在ﾁｪｯｸ無ければ生成
    Call cMakeAllDir(xBackupDir)
    
    If Dir(xLogDir & "\" & vLogFileNm) <> "" Then
        'ログファイルのサイズが1MBを超えている場合はバックアップ作成
        If FileLen(xLogDir & "\" & vLogFileNm) > LOGFILE_MAXSIZE Then
            ' 最新のログファイルをバックアップディレクトリに移動
            Name xLogDir & "\" & vLogFileNm As xBackupDir & "\" & Left(vLogFileNm, Len(vLogFileNm) - 4) & "_" & Format(Now, "yyyymmddhhnn") & ".log"
        End If
    End If

Exit Sub

Err_Proc:
    On Error GoTo 0 'ｴﾗｰを初期化
    
End Sub

Public Function cfDecimalChk(ByVal pNum As Currency, ByVal pKeta As Integer) As Boolean
'************************************************************************
'*  関数名　　: cfDecimalChk
'*  版数　　　: 001
'*  機能概要　: 小数点以下の桁ﾁｪｯｸ
'*  引数　　　: pNum:ﾁｪｯｸする数値 , pKeta:ﾁｪｯｸする桁(許可桁数)
'*  戻り値　　: True：OK,　False：NG
'*  備考　　　: ﾛｸﾞの吐出し(pFlgにより吐出し制御)
'*  更新履歴　: 2006/01/11 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xChkNumber As Currency

    
    xChkNumber = pNum * 10 ^ pKeta
    
    If xChkNumber <> Int(xChkNumber) Then
        cfDecimalChk = False
    Else
        cfDecimalChk = True
    End If
    
End Function

Function cfGetKijunbi(ByVal vlngKigyoCd As Long, ByRef rstrDateF As String)
'************************************************************************
'*  関数名　　  : cfGetKijunbi()
'*  版数　　　  : 001
'*  機能概要　  : 検索条件の企業データ取得
'*  引数　　　  : vlngKigyoCd  ：ログイン企業CD
'*      　　　  : rstrDateF    ：(OUT)閉店店舗基準日
'*  戻り値　　  : SQL_NG:処理エラー SQL_DATA_NONE:マスタデータ無し SQL_SUCCESS:処理成功
'*  備考　　　  :
'*  更新履歴　　: 2010/03/10 Rev 10.3.4 新規登録 by 鈴木
'************************************************************************
    Dim xSql        As String
    Dim xTempTbl()  As String
    Dim xstrTempDay As String
    Dim xstrMonth   As String
    Dim xstrDateF   As String
    Dim xstrDateT   As String
    
    cfGetKijunbi = SQL_NG

    '本日月度の最終日取得(決算日より求める)
    xSql = " SELECT 決算日,月度ﾌﾗｸﾞ FROM M_企業 WHERE 企業CD=" & vlngKigyoCd
    Select Case cDaoSel2Mem(xSql, xTempTbl())
        Case SQL_NG
            Exit Function
        Case SQL_DATA_NONE
            cfGetKijunbi = SQL_DATA_NONE
            Exit Function
    End Select
    
    xstrTempDay = Format(Now(), "yyyy/mm/dd")
    
    '月度取得
    Call csGetGetudo(xstrTempDay, CInt(xTempTbl(0, 0)), CInt(xTempTbl(1, 0)), xstrMonth)
    '月度開始日取得
    Call csGetGetudoDate(xstrMonth, CInt(xTempTbl(0, 0)), CInt(xTempTbl(1, 0)), xstrDateF, xstrDateT)
    
    rstrDateF = xstrDateF
    
    cfGetKijunbi = SQL_SUCCESS
End Function

Public Function cfFuncChkDate(ByVal pDate As String) As Boolean
'************************************************************************
'*  関数名　　: cfFuncChkDate
'*  版数　　　: 001
'*  機能概要　: 日付の妥当チェック
'*  引数　　　: pDate:ﾁｪｯｸする日付
'*  戻り値　　: True：OK,　False：NG
'*  備考　　　:
'*  更新履歴　: 2013/02/07 Revision 13.2.7 新規登録 by 渡邉
'************************************************************************
Dim xLngYear As Long
    
    '1900/1/1～2999/12/31内でなければ日付不正としてエラー
    xLngYear = CLng(Left(pDate, 4))

    If xLngYear < 1900 Then
        cfFuncChkDate = False
        Exit Function
    End If

    If xLngYear > 2999 Then
        cfFuncChkDate = False
        Exit Function
    End If
    
    cfFuncChkDate = True
    
End Function

