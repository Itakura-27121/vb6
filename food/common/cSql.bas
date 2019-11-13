Attribute VB_Name = "cSql"
Option Explicit
Option Base 0
'cExecSqlWithLog実行時、SQL文を保存しておくための変数
Private xSqlTbl_WithLog()       As String   '配列
Private xCntSqlTbl_WithLog      As Long     '件数

'xSqlTbl_WithLog()用添え字
Private Const WITHLOG_EXEC_TIME% = 0        'SQL実行時間
Private Const WITHLOG_CNT_IN_SECOND% = 1    'ログを時系列で並べるためのカウント
Private Const WITHLOG_EXEC_SQL% = 2         'SQL文
'－－－－－－－－－－－－－－－－－－－－－－－－－－－－－

Public Function cCheckSQL(pStr As String) As String
'************************************************************************
'*  関数名　　: Public Function cCheckSQL() As String
'*  版数　　　: 001
'*  機能概要　: SQL 発行時にSQL文に"'"と"|","[",Tabコードなどの混在によるSQLエラー回避
'*  引数　　　: pStr As String(IN)
'*  　　　　　:
'*  戻り値　　: "'","|","[",Tabコードを除いたもの
'*  備考　　　: LostFocus時等に使用
'*  更新履歴　: 2000/06/30 Ver 001 版数を001とする  神谷
'************************************************************************

    cCheckSQL = Trim(Replace(Replace(Replace(Replace(pStr, "'", ""), "|", ""), "[", ""), vbTab, ""))

End Function

Public Sub cSafeSQL(xKey As Integer)
'************************************************************************
'*  関数名　　: Public Sub cSafeSQL()
'*  版数　　　: 001
'*  機能概要　: "'","|","["の入力を不可にする
'*  引数　　　: xKey As Integer(IN)
'*  戻り値　　:
'*  備考　　　: KeyPressイベントで使用
'*  更新履歴　: 2000/06/30 Ver 001 版数を001とする  神谷
'************************************************************************
    If xKey = Asc("'") Or xKey = Asc("|") Or xKey = Asc("[") Then
        xKey = 0
    End If
End Sub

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
                            UserID & ";PWD=" & PassWord & ";DATABASE=" & DataBase
    adoConn.Open
    
    If Err = 0 Then
        '成功
        cfConnectDatabase = True
    Else
        '失敗
        cfConnectDatabase = False
    End If
    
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
    Set adoCmd = Nothing
    adoConn.Close
    Set adoConn = Nothing
End Function

Public Function cfAdoSel2Mem(pSQL As String, pRecBuf() As String, Optional pMaxRec As Long = 0, Optional _
                            pMsgBox As Boolean = True, Optional pTuikaFlg As Boolean = False) As Integer
'************************************************************************
'*  関数名　　: Public Function cfAdoSel2Mem() As Integer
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
'************************************************************************
    Dim xRs As New Recordset
    Dim xIdx1 As Long        'ループカウンタ
    Dim xIdx2 As Long        'ループカウンタ
    Dim xColCnt As Long
    Dim xRowbuf As Variant
    Dim xWork As Variant    'ワーク
    
    '***    ｴﾗｰ処理ﾙｰﾁﾝ(ErrorHandler)を有効にする  ***
    On Error GoTo ErrorHandler
    
    cfAdoSel2Mem = SQL_SUCCESS                 '戻り値初期化
    
    'ﾃﾞｰﾀを追加格納しない場合は配列を初期化する
    If pTuikaFlg = False Then
        Erase pRecBuf()
    End If
    
    xRs.ActiveConnection = adoConn
    xRs.Source = pSQL
    xRs.CursorType = adOpenKeyset
    xRs.LockType = adLockReadOnly
    xRs.Open
    
    If xRs.EOF = True Then
        cfAdoSel2Mem = SQL_DATA_NONE        '戻り値セット
        xRs.Close
        Set xRs = Nothing
        Exit Function                       '０件の時処理を抜ける
    End If
    
    xColCnt = xRs.Fields.Count              '列数設定
    xIdx1 = cfGetArrayCount(pRecBuf())      '行数設定
    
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
    cfAdoSel2Mem = SQL_NG
    dbErrNumber = Err.Number
    dbErrDescription = Err.Description
    On Error GoTo 0
End Function

Public Function cfAdoSetTbl(pSQL As String, pRecBuf() As String, Optional pMaxRec As Long = 0, Optional pMsgBox As Boolean = True) As Integer
'************************************************************************
'*  関数名　　: Public Function cfAdoSetTbl() As Integer
'*  版数　　　: 001
'*  機能概要　: 検索系SQLを発行し、その検索結果を1次元配列に出力する(行、列)共に出力可
'*  引数　　　: pSQL As String(IN) SQL文 ,
'*  　　　　　: pRecBuf() As String(OUT) 抽出ﾃﾞｰﾀ(ﾌｨｰﾙﾄﾞ,ﾚｺｰﾄﾞ),
'*  　　　　　: Optional pMaxRec As Long = 0(IN) 最大ﾚｺｰﾄﾞ件数
'*  　　　　　: Optional pMsgBox As Boolean(IN) MsgBox区分
'*  戻り値　　: SQL_SUCCESS : 成功 ,SQL_DATA_NONE : ﾃﾞｰﾀ無し ,
'*  　　　　　: SQL_NG : 異常終了
'*  備考　　　:
'*  更新履歴　: 2000/06/26 Ver 001 新規作成  by 大谷
'************************************************************************
    Dim xRs As New Recordset
    Dim xIdx As Long    'ループカウンタ
    Dim xColCnt As Long

    '***    エラー処理ルーチン(ErrorHandler)を有効にする  ***
    On Error GoTo ErrorHandler
    
    cfAdoSetTbl = SQL_SUCCESS                '戻り値初期化
    
    
    xRs.ActiveConnection = adoConn
    xRs.Source = pSQL
    xRs.CursorType = adOpenKeyset
    xRs.LockType = adLockReadOnly
    xRs.Open
    
 
    If xRs.EOF = True Then
        cfAdoSetTbl = SQL_DATA_NONE          '戻り値セット
        xRs.Close: Set xRs = Nothing
        Exit Function                       '０件の時処理を抜ける
    End If

    xColCnt = xRs.Fields.Count
    If xColCnt = 1 Then
        '項目数が一つの時は、行数分読み込む
        Do While (Not xRs.EOF)
            ReDim Preserve pRecBuf(xIdx)
            If IsNull(xRs.Fields(0)) Then
               pRecBuf(xIdx) = ""
            Else
               pRecBuf(xIdx) = xRs.Fields(0)
            End If
            xIdx = xIdx + 1
            '読込件数制限
            xRs.MoveNext
            If (pMaxRec > 0) And (xIdx >= pMaxRec) Then Exit Do
        Loop
    Else
        '項目数が複数個の場合は、項目数分読み込む
        '読込件数制限
        If (pMaxRec > 0) And (xColCnt >= pMaxRec) Then
            xColCnt = pMaxRec
        End If
        xColCnt = xColCnt - 1
        ReDim Preserve pRecBuf(xColCnt)
        For xIdx = 0 To xColCnt Step 1
            If IsNull(xRs.Fields(xIdx)) Then
               pRecBuf(xIdx) = ""
            Else
               pRecBuf(xIdx) = xRs.Fields(xIdx)
            End If
        Next xIdx
    End If
    
    dbRecCnt = xIdx
    xRs.Close: Set xRs = Nothing
    
    Exit Function
    
'*------------------*
'*   異常終了処理   *
'*------------------*
ErrorHandler:
    cfAdoSetTbl = SQL_NG
    dbErrNumber = Err.Number
    dbErrDescription = Err.Description
    On Error GoTo 0
End Function

Public Function cfAdoSel2File(pSQL As String, pFileSubName As String, pOutFileName As String, Optional pTab As Boolean = True, Optional pMaxRec As Long = 0, Optional pMsgBox As Boolean = True) As Integer
'************************************************************************
'*  関数名　　: Public Function cfAdoSel2File() As Integer
'*  版数　　　: 003
'*  機能概要　: 検索系SQLを発行し、その検索結果を指定ﾌｧｲﾙに出力する
'*  引数　　　: pSQL As String(IN) SQL文 ,pFileSubName As String(IN) ｻﾌﾞﾌｧｲﾙ名,
'*  　　　　　: pOutFileName As String(OUT) 出力ﾌｧｲﾙ名,
'*  　　　　　: Optional pTab As Boolean = True(IN) ? 生かされていない,
'*  　　　　　: Optional pMaxRec As Long = 0(IN) 最大ﾚｺｰﾄﾞ件数
'*  戻り値　　: SQL_SUCCESS : 成功 ,SQL_DATA_NONE : ﾃﾞｰﾀ無し ,
'*  　　　　　: SQL_NG : 異常終了
'*  備考　　　:
'*  更新履歴　: 1999/06/14 Ver 001 版数を001とする  by 田代
'*  　　　　　: 1999/08/10 Ver 002 cLogFlashへpMsgBoxを渡す by 田代
'*  　　　　　: 1999/08/13 Ver 003 一部あった #1を #FreeFileNo に修正
'************************************************************************
    Dim xRs As New Recordset
    Dim xIdx1 As Integer        'ループカウンタ
    Dim xIdx2 As Integer        'ループカウンタ
    Dim xColCnt As Long
    Dim xRowbuf As Variant
    Dim xRecBuf As String          '１レコード読み込みワーク
    Dim xFreeFileNo As Integer
    
    '***    ｴﾗｰ処理ﾙｰﾁﾝ(ErrorHandler)を有効にする  ***
    On Error GoTo ErrorHandler
    
    cfAdoSel2File = SQL_SUCCESS                 '戻り値初期化
    
    xRs.ActiveConnection = adoConn
    xRs.Source = pSQL
    xRs.CursorType = adOpenKeyset
    xRs.LockType = adLockReadOnly
    xRs.Open
    
    If xRs.EOF = True Then
        cfAdoSel2File = SQL_DATA_NONE         '戻り値セット
        Exit Function                       '０件の時処理を抜ける
    End If

    '***    出力ファイルのオープン  ***
    pOutFileName = gTempDir & "\" & gCompName & gExecName & pFileSubName
    xFreeFileNo = FreeFile
    Open pOutFileName For Output As #xFreeFileNo

    xColCnt = xRs.Fields.Count
    xIdx1 = 0
    Do While (Not xRs.EOF)
        xRecBuf = ""
        For xIdx2 = 0 To xColCnt - 1 Step 1
            If (xIdx2 = 0) Then
                xRecBuf = xRecBuf & xRs.Fields(xIdx2)   'ﾃﾞｰﾀｾｯﾄ
            Else
                xRecBuf = xRecBuf & Chr(9) & xRs.Fields(xIdx2)   'ﾃﾞｰﾀｾｯﾄ
            End If
        Next xIdx2
        Print #xFreeFileNo, xRecBuf           'ファイルへの出力
        xIdx1 = xIdx1 + 1
        '読込件数制限
        xRs.MoveNext
        If (pMaxRec > 0) And (xIdx1 >= pMaxRec) Then Exit Do
    Loop
    
    dbRecCnt = xIdx1
    xRs.Close
    
    '** 出力ファイルのクローズ
    Close #xFreeFileNo
    
    Exit Function
    
'*------------------*
'*   異常終了処理    *
'*------------------*
ErrorHandler:
    cfAdoSel2File = SQL_NG
    dbErrNumber = Err.Number
    dbErrDescription = Err.Description
    
    On Error GoTo 0

End Function

Public Function cfAdoGetData(pTBLName As String, pItemName As String, Optional pWhereCnd As String = "", Optional pValue As Variant, Optional pMsgBox As Boolean = True) As Boolean
'************************************************************************
'*  関数名　　: Public Function cfAdoGetData() As Boolean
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
    
    cfAdoGetData = True
    
    xRs.ActiveConnection = adoConn
    xRs.Source = xSql
    xRs.CursorType = adOpenForwardOnly
    xRs.LockType = adLockReadOnly
    xRs.Open
    
    If xRs.EOF = True Then
        cfAdoGetData = False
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
    cfAdoGetData = False
    dbErrNumber = Err.Number
    dbErrDescription = Err.Description
    If pMsgBox = True Then
        MsgBox "DB SQL Execute Error! " & dbErrDescription
    End If
    On Error GoTo 0
End Function

Public Function cfAdoExecSql(pSQL As String, Optional pMsgBox As Boolean = True) As Boolean
'************************************************************************
'*  関数名　　: Public Function cfAdoExecSql() As Boolean
'*  版数　　　: 003
'*  機能概要　: SQL実行処理
'*  引数　　　: pSQL As String(IN) SQL文
'*  　　　　　: Optional pMsgBox As Boolean = True(IN) MsgBox区分
'*  戻り値　　: True : 成功 ,False : 異常終了
'*  備考　　　: ODBC時に不具合 cQueryDef_ExecSql参照
'*  更新履歴　: 1999/06/14 Ver 001 版数を001とする  by 田代
'*  　　　　　: 1999/08/04 Ver 002 引数pMsgBoxを追加し、
'*  　　　　　:            MsgBoxを出すか出さないか設定できるよう変更 by 田代
'*  　　　　　: 1999/08/10 Ver 003 cLogFlashへpMsgBoxを渡す by 田代
'*  　　　　　: 2000/03/25 Ver 004 cQueryDef_ExecSqlへpMsgBoxを渡す by 神谷
'************************************************************************

    On Error GoTo ErrorHandler
        
    adoConn.Execute pSQL

    cfAdoExecSql = True
    Exit Function
ErrorHandler:
    cfAdoExecSql = False
    dbErrNumber = Err.Number
    dbErrDescription = Err.Description
    
    If pMsgBox = True Then
        MsgBox "DB SQL Execute Error! " & dbErrDescription
    End If
    
    On Error GoTo 0
End Function

Public Function cfAdoBeginTrans() As Boolean
'************************************************************************
'*  関数名　　: Public Function cfAdoBeginTrans() As Boolean
'*  版数　　　: 001
'*  機能概要　: ﾄﾗﾝｻﾞｸｼｮﾝ処理を行う
'*  引数　　　: 無し
'*  戻り値　　: True : 成功 ,False : 異常終了
'*  備考　　　: ﾄﾗﾝｻﾞｸｼｮﾝのﾈｽﾄはしない
'*  更新履歴　: 1999/06/14 Ver 001 版数を001とする  by 田代
'************************************************************************
    On Error GoTo ErrorHandler
    If Not dbTransSw Then
        cfAdoBeginTrans = True
        Exit Function
    End If
    
    If (Not dbTrans) Then
        adoConn.BeginTrans      'トランザクション開始
    End If
    dbTrans = True
    
    cfAdoBeginTrans = True
    Exit Function

'*------------------*
'*   異常終了処理    *
'*------------------*
ErrorHandler:
    cfAdoBeginTrans = False
    dbErrNumber = Err.Number
    dbErrDescription = Err.Description
    On Error GoTo 0
End Function

Public Function cfAdoCommit() As Boolean
'************************************************************************
'*  関数名　　: Public Function cfAdoCommit() As Boolean
'*  版数　　　: 001
'*  機能概要　: ｺﾐｯﾄ処理を行う
'*  引数　　　: 無し
'*  戻り値　　: True : 成功 ,False : 異常終了
'*  備考　　　:
'*  更新履歴　: 1999/06/14 Ver 001 版数を001とする  by 田代
'************************************************************************
    On Error GoTo ErrorHandler
    If Not dbTransSw Then
        cfAdoCommit = True
        Exit Function
    End If
    
    adoConn.CommitTrans      'コミット発行
    dbTrans = False
    
    cfAdoCommit = True
    Exit Function
    
'*------------------*
'*   異常終了処理    *
'*------------------*
ErrorHandler:
    cfAdoCommit = False
    dbErrNumber = Err.Number
    dbErrDescription = Err.Description
    On Error GoTo 0
End Function

Public Function cfAdoRollback() As Boolean
'************************************************************************
'*  関数名　　: Public Function cfAdoRollback() As Boolean
'*  版数　　　: 001
'*  機能概要　: ﾛｰﾙﾊﾞｯｸ処理を行う
'*  引数　　　: 無し
'*  戻り値　　: True : 成功 ,False : 異常終了
'*  備考　　　:
'*  更新履歴　: 1999/06/14 Ver 001 版数を001とする  by 田代
'************************************************************************
    On Error GoTo ErrorHandler
    If Not dbTransSw Then
        cfAdoRollback = True
        Exit Function
    End If
    
    If (dbTrans) Then
        adoConn.Rollback      'ロールバック発行
    End If
    dbTrans = False
    
    cfAdoRollback = True
    Exit Function
     
'*------------------*
'*   異常終了処理    *
'*------------------*
ErrorHandler:
    cfAdoRollback = False
    dbErrNumber = Err.Number
    dbErrDescription = Err.Description
    On Error GoTo 0
End Function

