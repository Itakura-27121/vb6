Attribute VB_Name = "cFtp"
Option Base 0
Option Explicit
'******************************************************************************
' ファイル概要：FTP操作関数群
' 備考        ：BASP21によるFTP関数をラップした関数群を提供します
' 作成日      ：2008/09/16 Rev8.9.16 安倍 新規作成
'******************************************************************************

'** グローバル変数定義
Private objFTP As Object                ' FTPオブジェクト保持変数
Private apMessageArray() As String      ' FTP応答メッセージ配列
Private apLogFlg As Long                ' ログ出力フラグ(1：出力、2：呼出元PGログも出力、以外：出力しない)
Private apProgramId As String           ' 呼出元プログラムID保持バッファ
Private apPgLogFlg As Long              ' 呼出元PGログ出力フラグ(1:出力、1以外:出力しない)


'** 定数・列挙型定義
Private Const D_FTPLOG_FILENAME As String = "APFTP"     ' FTP専用ログファイル名

' ファイル送受信モード
Public Enum E_FTPMODE
    ASCII_MODE = 0                      ' ASCIIモード
    BINARY_MODE                         ' バイナリモード
    ASCII_MODE_APPEND                   ' ASCIIモード(追記型)
    BINARY_MODE_APPEND                  ' バイナリモード(追記型)
End Enum


'** 関数定義

Public Function cfConnectFtp(ByVal pIPAddress As String, ByVal pUserName As String, _
                    ByVal pPassword As String, Optional ByVal pProgramId As String = "") As Boolean
'******************************************************************************
' 関数名：Function cfConnectFtp()
' 引数　：pIPAddress : 接続先FTPサーバIPアドレス (xxx.xxx.xxx.xxx:xxxx)
' 　　　：pUserName  : 接続ユーザID
' 　　　：pPassword  : 接続パスワード文字列
' 　　　：pProgramId : 呼出元プログラムID
' 戻り値：True：成功、False：異常
' 備考　：指定されたFTPサーバへの接続を行います。
' 　　　：通常21番ポートへ接続されますが、ポート指定がある場合は任意に指定してください
' 　　　：引数に呼出元プログラムIDを指定すると呼出元のPGのログにFTPアクセスのログを出力します。
' 更新日：2008/09/16 Rev8.9.16 安倍 新規作成
'******************************************************************************
    Dim xResult As Long
    Dim xMessage As String
    Dim xLogFlg As String
    
    On Error GoTo ErrorHandler
    cfConnectFtp = False
    
    ' FTP応答メッセージ配列をクリア
    Erase apMessageArray
    
    ' INIファイルを参照してFTPアクセスログの出力可不可を取得
    xLogFlg = Trim(INIGetSettingString("FTPLOG", D_FTPLOG_FILENAME, CurDir & "\CONST.INI"))
    If xLogFlg = "" Or IsNumeric(xLogFlg) = False Then
        apLogFlg = 0
    Else
        apLogFlg = CInt(xLogFlg)
    End If
    
    ' 呼出元PGへのログ出力可不可を取得
    apProgramId = pProgramId
    If Trim(apProgramId) <> "" Then
        xLogFlg = Trim(INIGetSettingString("FTPLOG", apProgramId, CurDir & "\CONST.INI"))
        If xLogFlg = "" Or IsNumeric(xLogFlg) = False Then
            apPgLogFlg = 0
        Else
            apPgLogFlg = CInt(xLogFlg)
        End If
    End If
    
    If cfIsConnectFtp = False Then
        ' BASP21 FTPオブジェクトを作成
        Set objFTP = CreateObject("BASP21.FTP")
        ' 指定された情報でFTPサーバへ接続を行う
        xResult = objFTP.Connect(pIPAddress, pUserName, pPassword)
        ' 応答テキストを取得
        xMessage = fGetMessageFtp
        
        Select Case xResult
            Case 0
                ' FTPサーバへの接続成功
                Call sPutLog("cfConnectFtp", "接続成功：" & xMessage & "(" & xResult & ")")
                cfConnectFtp = True
            Case Else
                ' ステータスコード「0」以外はなんらかのエラー
                Call sPutLog("cfConnectFtp", "接続失敗：" & xMessage & "(" & xResult & ")")
        End Select
    Else
        ' 既にFTPサーバへ接続中
        Call sPutLog("cfConnectFtp", "既接続中")
        cfConnectFtp = True
    End If
        
    Exit Function
    
ErrorHandler:
    ' 何らかのイレギュラー発生
    Call sPutLog("cfConnectFtp", "異常発生：" & xMessage & "(" & xResult & ")：" & Err.Description)
    On Error GoTo 0
End Function

Public Function cfCloseFtp() As Boolean
'******************************************************************************
' 関数名：Function cfCloseFtp()
' 引数　：無し
' 戻り値：True：成功、False：異常
' 備考　：FTPサーバへの接続を切断します
' 更新日：2008/09/16 Rev8.9.16 安倍 新規作成
'******************************************************************************
    Dim xResult As Long
    Dim xMessage As String
    
    cfCloseFtp = False
    On Error GoTo ErrorHandler
    
    If cfIsConnectFtp = True Then
        ' FTPサーバとの接続を切断
        xResult = objFTP.Close()
        ' 応答テキストを取得
        xMessage = fGetMessageFtp
        Call sPutLog("cfCloseFtp", "切断成功：" & xMessage & "(" & xResult & ")")
    End If
    
    Set objFTP = Nothing
    cfCloseFtp = True
    Exit Function
    
ErrorHandler:
    ' 何らかのイレギュラー発生
    Call sPutLog("cfCloseFtp", "異常発生：" & xMessage & "(" & xResult & ")：" & Err.Description)
    On Error GoTo 0
End Function

Public Function cfIsConnectFtp() As Boolean
'******************************************************************************
' 関数名：Function cfIsConnectFtp()
' 引数　：無し
' 戻り値：True：FTPサーバへ接続中、False：FTPサーバへ接続されていない
' 備考　：FTPサーバへの接続状態を返します
' 更新日：2008/09/16 Rev8.9.16 安倍 新規作成
'******************************************************************************
    If objFTP Is Nothing Then
        cfIsConnectFtp = False
    Else
        cfIsConnectFtp = True
    End If
    Exit Function
End Function

Public Function cfGetCurrentMessageFtp() As String
'******************************************************************************
' 関数名：Function cfGetCurrentMessageFtp()
' 引数　：無し
' 戻り値：FTP応答メッセージ文字列
' 備考　：最新のFTP応答メッセージを取得します
' 更新日：2008/09/17 Rev8.9.16 安倍 新規作成
'******************************************************************************
    cfGetCurrentMessageFtp = ""
    On Error GoTo ErrorHandler
    
    If cfIsConnectFtp Then
        ' 改行が含まれる場合があるので改行文字は置き換えます
        cfGetCurrentMessageFtp = Replace(objFTP.GetReply(), vbCrLf, "　")
    End If
    
    Exit Function

ErrorHandler:
    ' 何らかのイレギュラー発生
    Call sPutLog("cfGetCurrentMessageFtp", "異常発生：" & Err.Description)
    On Error GoTo 0
End Function

Private Function fGetMessageFtp() As String
'******************************************************************************
' 関数名：Function fGetMessageFtp()
' 引数　：無し
' 戻り値：FTPコマンドの応答メッセージ文字列
' 備考　：FTP応答メッセージ文字列を取得して戻り値として返す。
' 　　　：また、メッセージ格納配列に応答メッセージを格納する
' 更新日：2008/09/16 Rev8.9.16 安倍 新規作成
'******************************************************************************
    Dim xIndex As Long
    
    fGetMessageFtp = ""
    On Error GoTo ErrorHandler
    
    If cfIsConnectFtp Then
        ' 改行が含まれる場合があるので改行文字は置き換えます
        fGetMessageFtp = Replace(objFTP.GetReply(), vbCrLf, "　")
        
        ' FTP応答メッセージ配列にメッセージを格納
        xIndex = cGetArrayCount2(apMessageArray)
        ReDim Preserve apMessageArray(xIndex)
        apMessageArray(xIndex) = fGetMessageFtp
    End If
    
    Exit Function
    
ErrorHandler:
    ' 何らかのイレギュラー発生
    Call sPutLog("fGetMessageFtp", "異常発生：" & Err.Description & "：" & fGetMessageFtp)
    fGetMessageFtp = ""
    On Error GoTo 0
End Function

Public Function cfGetMessageArrayFtp(ByRef pMessageArray() As String) As Long
'******************************************************************************
' 関数名：Function cfGetMessageArrayFtp()
' 引数　：pMessageArray() ：メッセージ文字列配列受取バッファ
' 戻り値：メッセージ文字列配列の要素数
' 備考　：取得され格納されていたFTP応答メッセージ配列を返します
' 更新日：2008/09/17 Rev8.9.16 安倍 新規作成
'******************************************************************************
    cfGetMessageArrayFtp = 0
    On Error GoTo ErrorHandler
    
    Erase pMessageArray
    ' 配列コピーで受け取りバッファにメッセージ配列をセット
    pMessageArray = apMessageArray
    ' 格納数を返す(実際の格納数は要素数より一つ少ない)
    cfGetMessageArrayFtp = CLng(UBound(apMessageArray)) - 1
    
ErrorHandler:
    ' 何らかのイレギュラー発生
    Call sPutLog("cfGetMessageArrayFtp", "異常発生：" & Err.Description)
    On Error GoTo 0
End Function

Public Function cfPutFileFtp(ByVal pLocal As String, ByVal pRemote As String, _
                    Optional ByVal pMode As Integer = E_FTPMODE.ASCII_MODE) As Long
'******************************************************************************
' 関数名：Function cfPutFileFtp()
' 引数　：pLocal  ：送信元ファイルパス名
' 　　　：pRemote ：送信先フォルダパス名
' 　　　：pMode   ：送信モード
' 戻り値：>0：送信成功 =0：送信ファイル無し <0：異常発生
' 備考　：指定ファイルをFTPサーバの指定場所にPUT
' 更新日：2008/09/16 Rev8.9.16 安倍 新規作成
'******************************************************************************
    Dim xResult As Long
    Dim xMessage As String
    
    cfPutFileFtp = -1
    On Error GoTo ErrorHandler
    
    Call sPutLog("cfPutFileFtp", "ファイル送信開始：" & pLocal & " → " & pRemote)
    
    If cfIsConnectFtp Then
        xResult = objFTP.PutFile(pLocal, pRemote, pMode)
        xMessage = fGetMessageFtp()
        Select Case xResult
            Case 0
                ' 該当ファイルが無かった
                Call sPutLog("cfPutFileFtp", "送信ファイルがありません：" & xMessage & "(" & xResult & ")")
                cfPutFileFtp = 0
            Case Is > 0
                ' 送信成功
                Call sPutLog("cfPutFileFtp", "送信成功：" & xMessage & "(" & xResult & ")")
                cfPutFileFtp = xResult
            Case Else
                ' エラー
                Call sPutLog("cfPutFileFtp", "送信失敗：" & xMessage & "(" & xResult & ")")
        End Select
    Else
        Call sPutLog("cfPutFileFtp", "FTPサーバに接続されていません")
    End If
    
    Exit Function
    
ErrorHandler:
    Call sPutLog("cfPutFileFtp", "異常発生：" & xMessage & "(" & xResult & ")：" & Err.Description)
    On Error GoTo 0
End Function

Public Function cfGetFileFtp(ByVal pRemote As String, ByVal pLocal As String, _
                    Optional ByVal pMode As Integer = E_FTPMODE.ASCII_MODE) As Boolean
'******************************************************************************
' 関数名：Function cfPutFileFtp()
' 引数　：pRemote ：受信元ファイルパス名
' 　　　：pLocal  ：受信先フォルダパス名
' 　　　：pMode   ：受信モード
' 戻り値：True：成功、False：異常
' 備考　：FTPサーバ上の指定ファイルを指定場所にGETする
' 更新日：2008/09/17 Rev8.9.16 安倍 新規作成
'******************************************************************************
    Dim xResult As Long
    Dim xMessage As String
    
    cfGetFileFtp = False
    On Error GoTo ErrorHandler
    
    Call sPutLog("cfGetFileFtp", "ファイル受信開始：" & pRemote & " → " & pLocal)
    
    If cfIsConnectFtp Then
        xResult = objFTP.GetFile(pRemote, pLocal, pMode)
        xMessage = fGetMessageFtp()
        Select Case xResult
            Case 0
                ' 該当ファイルが無かった
                Call sPutLog("cfGetFileFtp", "受信ファイルがありません：" & xMessage & "(" & xResult & ")")
                cfGetFileFtp = True
            Case Is > 0
                ' 送信成功
                Call sPutLog("cfGetFileFtp", "受信成功：" & xMessage & "(" & xResult & ")")
                cfGetFileFtp = True
            Case Else
                ' エラー
                Call sPutLog("cfGetFileFtp", "受信失敗：" & xMessage & "(" & xResult & ")")
        End Select
    Else
        Call sPutLog("cfGetFileFtp", "FTPサーバに接続されていません")
    End If

    Exit Function
    
ErrorHandler:
    Call sPutLog("cfGetFileFtp", "異常発生：" & xMessage & "(" & xResult & ")：" & Err.Description)
    On Error GoTo 0
End Function

Public Function cfRenameFileFtp(ByVal pSrcName As String, ByVal pDestName As String) As Boolean
'******************************************************************************
' 関数名：Function cfRenameFileFtp()
' 引数　：pSrcName ：変更前ファイル名
' 　　　：pDestName：変更後ファイル名
' 戻り値：True：成功、False：異常
' 備考　：FTPサーバ上の指定ファイルのファイル名をリネームする
' 更新日：2008/09/18 Rev8.9.16 安倍 新規作成
'******************************************************************************
    Dim xResult As Long
    Dim xMessage As String
    
    cfRenameFileFtp = False
    On Error GoTo ErrorHandler
    
    Call sPutLog("cfRenameFileFtp", "リネーム開始：" & pSrcName & " → " & pDestName)
    
    If cfIsConnectFtp Then
        xResult = objFTP.RenameFile(pSrcName, pDestName)
        xMessage = fGetMessageFtp()
        Select Case xResult
            Case 2
                Call sPutLog("cfRenameFileFtp", "リネーム成功：" & xMessage & "(" & xResult & ")")
                cfRenameFileFtp = True
            Case Else
                Call sPutLog("cfRenameFileFtp", "リネーム失敗：" & xMessage & "(" & xResult & ")")
        End Select
    Else
        Call sPutLog("cfRenameFileFtp", "FTPサーバに接続されていません")
    End If
    
    Exit Function
    
ErrorHandler:
    Call sPutLog("cfRenameFileFtp", "異常発生：" & xMessage & "(" & xResult & ")：" & Err.Description)
    On Error GoTo 0
End Function

Public Function cfIsExistFile(ByVal pFile As String) As Boolean
'******************************************************************************
' 関数名：Function cfIsExistFile()
' 引数　：pFile   ：対象ファイル名
' 戻り値：True：指定ファイルが存在する、False：指定ファイルが見つからないor異常
' 備考　：FTPサーバ上の指定ファイルの存在チェック
' 更新日：2008/09/18 Rev8.9.16 安倍 新規作成
'******************************************************************************
    Dim xResult As Long
    Dim xMessage As String
    Dim xFile() As Variant
    
    cfIsExistFile = False
    On Error GoTo ErrorHandler
    
    If cfIsConnectFtp Then
        xFile = objFTP.GetDir(pFile)
        If IsArray(xFile) Then
            xMessage = fGetMessageFtp()
            cfIsExistFile = True
            Call sPutLog("cfIsExistFile", "指定ファイルが見つかりました：" & xMessage & "(" & xResult & ")")
        Else
            xMessage = fGetMessageFtp()
            Call sPutLog("cfIsExistFile", "指定ファイルが見つかりませんでした：" & xMessage & "(" & xResult & ")")
        End If
    Else
        Call sPutLog("cfIsExistFile", "FTPサーバに接続されていません")
    End If
    
    Exit Function

ErrorHandler:
    Call sPutLog("cfIsExistFile", "異常発生：" & xMessage & "(" & xResult & ")：" & Err.Description)
    On Error GoTo 0
End Function

Public Function cfGetFileSizeFtp(ByVal pFile As String) As Long
'******************************************************************************
' 関数名：Function cfGetFileSizeFtp()
' 引数　：pFile   ：サイズ取得対象ファイル名
' 戻り値：>=0 : 指定ファイルのサイズ(byte)、 <0：異常
' 備考　：FTPサーバ上の指定ファイルのファイルサイズを取得する
' 更新日：2008/09/18 Rev8.9.16 安倍 新規作成
'******************************************************************************
    Dim xResult As Long
    Dim xMessage As String
    Dim xArray() As String
    
    cfGetFileSizeFtp = -1
    On Error GoTo ErrorHandler
    
    Call sPutLog("cfGetFileSizeFtp", "ファイルサイズ取得：" & pFile)
    
    If cfIsConnectFtp Then
        ' 指定ファイルの存在チェック
        If cfIsExistFile(pFile) Then
            xResult = objFTP.Command("SIZE " & pFile)
            xMessage = fGetMessageFtp()
            
            Select Case xResult
                Case 2
                    ' 取得メッセージからファイルサイズを取得
                    xArray = Split(xMessage, " ")
                    cfGetFileSizeFtp = CLng(xArray(1))

                    Call sPutLog("cfGetFileSizeFtp", "サイズ取得成功：" & xMessage & "(" & xResult & ")")
                Case Else
                    Call sPutLog("cfGetFileSizeFtp", "サイズ取得失敗：" & xMessage & "(" & xResult & ")")
            End Select
            
        End If
    Else
        Call sPutLog("cfGetFileSizeFtp", "FTPサーバに接続されていません")
    End If
    
    Exit Function

ErrorHandler:
    Call sPutLog("cfGetFileSizeFtp", "異常発生：" & xMessage & "(" & xResult & ")：" & Err.Description)
    On Error GoTo 0
End Function


Private Sub sPutLog(ByVal pFuncName As String, ByVal pMessage As String)
'******************************************************************************
' 関数名：Sub sPutLog()
' 引数　：pFuncName：関数名
' 　　　：pMessage ：出力メッセージ
' 戻り値：無し
' 備考　：ログ出力を実施
' 更新日：2008/09/16 Rev8.9.16 安倍 新規作成
'******************************************************************************
    ' FTP関数専用ログにログ出力を実施
    Call csPutLog(pFuncName, pMessage, D_FTPLOG_FILENAME, CInt(apLogFlg))
    
    ' 呼出元PGが指定されている場合は呼出元PGのログファイルにもログを出力
    If Trim(apProgramId) <> "" Then
        Call csPutLog(pFuncName, pMessage, apProgramId, CInt(apPgLogFlg))
    End If
    Exit Sub
End Sub


Public Function cfDeleteFileFtp(ByVal pFile As String) As Boolean
'******************************************************************************
' 関数名：Function cfDeleteFileFtp()
' 引数　：pFile   ：削除ファイル名
' 戻り値：True：削除成功、False：異常
' 備考　：FTPサーバ上の指定ファイルを削除
' 更新日：2008/09/18 Rev8.9.16 安倍 新規作成
'******************************************************************************
    Dim xResult As Long
    Dim xMessage As String

    cfDeleteFileFtp = False
    On Error GoTo ErrorHandler

    Call sPutLog("cfDeleteFileFtp", "ファイル削除：" & pFile)

    If cfIsConnectFtp Then
        ' 指定ファイルの存在チェック
        If cfIsExistFile(pFile) Then
            ' 指定ファイルの削除を実施
            xResult = objFTP.DeleteFile(pFile)
            xMessage = fGetMessageFtp()

            Select Case xResult
                Case Is > 0
                    Call sPutLog("cfDeleteFileFtp", "削除成功：" & xMessage & "(" & xResult & ")")
                    cfDeleteFileFtp = True
                Case Else
                    Call sPutLog("cfDeleteFileFtp", "削除失敗：" & xMessage & "(" & xResult & ")")
            End Select
        Else
            Call sPutLog("cfDeleteFileFtp", "対象ファイルがありません")
            cfDeleteFileFtp = True
        End If
    Else
        Call sPutLog("cfDeleteFileFtp", "FTPサーバに接続されていません")
    End If

    Exit Function

ErrorHandler:
    Call sPutLog("cfDeleteFileFtp", "異常発生：" & xMessage & "(" & xResult & ")：" & Err.Description)
    On Error GoTo 0
End Function


Public Function cfGetFileListFtp(ByVal pDir As String, ByRef pFileList As Variant, Optional pType As Integer = 0) As Boolean
'******************************************************************************
' 関数名：Function cfGetFileListFtp()
' 引数　：pDir     ：ﾃﾞｨﾚｸﾄﾘ
' 引数　：pFileList：戻り値
' 引数　：pType    ：ファイル一覧の種類
' 戻り値：True：削除成功、False：異常
' 備考　：FTPサーバ上の指定フォルダに存在するファイルリストを配列で返す
' 更新日：2008/09/18 Rev8.9.16 大庭 新規作成
' 更新日：2009/06/12 Rev9.6.12 大庭 pType（ファイル一覧の種類）に対応
'******************************************************************************

    cfGetFileListFtp = False
    On Error GoTo ErrorHandler

    Call sPutLog("cfGetFileListFtp", "ファイル一覧取得：" & pDir)
  
    If cfIsConnectFtp Then
        pFileList = objFTP.GetDir(pDir, pType)
        cfGetFileListFtp = True
    Else
        Call sPutLog("cfGetFileListFtp", "FTPサーバに接続されていません")
    End If

    Exit Function

ErrorHandler:
    Call sPutLog("cfGetFileListFtp", "異常発生：" & Err.Description)
    On Error GoTo 0
End Function


