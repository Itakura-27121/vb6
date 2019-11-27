Attribute VB_Name = "cBinary"
'************************************************************************
'*  ファイル名　  : cImage.bas
'*  版数　　　　　: 1.0.0
'*  機能概要　　　: バイナリデータの操作
'*  備考　　　　　: バイナリデータ操作関数群
'*  更新履歴　　　: 2008/11/18 新規作成  by 安倍
'************************************************************************
Option Explicit

Public Function cfCreateBinaryDBFromFile(ByVal pFilePath As String _
                , ByVal pTable As String, ByVal pField As String, ByVal pWhere As String _
                , Optional ByVal pMode As Boolean = False) As Boolean
'************************************************************************
'*  関数名　　: function cfCreateBinaryDBFromFile()
'*  機能概要　: 指定ファイルをバイナリ形式にしてDBへ登録
'*  引数　　　: pFilePath :読取対象ファイル絶対パス名
'*  　　　　　: pTable    :登録先テーブル名
'*            : pField    :登録先フィールド名
'*            : pWhere    :登録条件文
'*            : pMode     :True:DB接続を実施  False:DB接続を行わない
'*  戻り値　　: True:正常 False:異常
'*  更新履歴　: 2008/11/18 新規作成  by 安倍
'************************************************************************
    Dim xSql As String
    Dim xRs As ADODB.Recordset
    Dim xStream As ADODB.Stream
    
    cfCreateBinaryDBFromFile = False
    On Error GoTo ErrorHandler
    
    If pMode Then
        If Not cfConnectDatabase Then
            Exit Function
        End If
    End If
    
    Set xRs = New ADODB.Recordset
    
    xSql = "select " & pField & " from " & pTable
    If pWhere <> "" Then
        xSql = xSql & " where " & pWhere
    End If
    xRs.Open xSql, adoConn, adOpenKeyset, adLockOptimistic
    
    Set xStream = New ADODB.Stream
    
    xStream.Type = adTypeBinary
    xStream.Open
    
    xStream.LoadFromFile pFilePath
    
    xRs.Fields(pField).Value = xStream.Read
    
    xRs.Update
    
    xStream.Close
    xRs.Close
    
    Set xRs = Nothing
    Set xStream = Nothing
    
    If pMode Then
        Call cfCloseDatabase
    End If
    
    cfCreateBinaryDBFromFile = True
    Exit Function
    
ErrorHandler:
    dbErrDescription = Err.Description
    If pMode Then
        Call cfCloseDatabase
    End If
    
    On Error GoTo 0
End Function

Public Function cfCreateFileFromBinaryDB(ByVal pFilePath As String _
                    , ByVal pTable As String, ByVal pField As String, ByVal pWhere As String _
                    , Optional ByVal pWrite As Boolean = False, Optional ByVal pMode As Boolean = False) As Boolean
'************************************************************************
'*  関数名　　: function cfCreateFileFromBinaryDB()
'*  機能概要　: DBに登録されているバイナリデータからファイルを作成
'*  引数　　　: pFilePath :作成ファイル絶対パス名
'*  　　　　　: pTable    :登録元テーブル名
'*            : pField    :登録元フィールド名
'*            : pWhere    :登録条件文
'*            : pWrite    :True:上書モード, False:既存ファイルがある場合は作成しない
'*            : pMode     :True:DB接続を実施  False:DB接続を行わない
'*  戻り値　　: True:正常 False:異常
'*  更新履歴　: 2008/11/18 新規作成  by 安倍
'************************************************************************
    Dim xSql As String
    Dim xRs As ADODB.Recordset
    Dim xStream As ADODB.Stream

    cfCreateFileFromBinaryDB = False
    On Error GoTo ErrorHandler
    
    If pMode Then
        If Not cfConnectDatabase Then
            Exit Function
        End If
    End If
    
    Set xRs = New ADODB.Recordset
    
    xSql = "select " & pField & " from " & pTable
    xSql = xSql & " where " & pWhere
    xRs.Open xSql, adoConn, adOpenKeyset, adLockOptimistic
    
    Set xStream = New ADODB.Stream
    
    xStream.Type = adTypeBinary
    xStream.Open
    
    xStream.Write xRs.Fields(pField).Value
    If pWrite Then
        '強制上書
        xStream.SaveToFile pFilePath, adSaveCreateOverWrite
    Else
        xStream.SaveToFile pFilePath, adSaveCreateNotExist
    End If
    
    xStream.Close
    xRs.Close
    
    Set xStream = Nothing
    Set xRs = Nothing
    
    If pMode Then
        Call cfCloseDatabase
    End If
    
    cfCreateFileFromBinaryDB = True
    Exit Function
    
ErrorHandler:

    dbErrDescription = Err.Description
    If pMode Then
        Call cfCloseDatabase
    End If
    
    On Error GoTo 0
End Function

