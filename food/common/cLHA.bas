Attribute VB_Name = "cLHA"
Option Explicit
Option Base 0
'設定データ置換用DLL
Private Declare Function Unlha Lib "UNLHA32.DLL" _
    (ByVal Callhwnd As Long, ByVal LHACommand As String, ByVal RetBuff As String, ByVal RetBuffSize As Long) As Long

'POS設定ﾃﾞｰﾀ ﾃﾞｰﾀ追加、更新処理処理
Public Function cLha_Overwrite(ByVal pLzhFilepath As String, _
                            ByVal pReplaceFilepath As String, _
                            ByVal pGmn_hwnd As Long, _
                            Optional ByRef pRet As String = "", _
                            Optional ByVal pNoDelFlg As Boolean = False) As Boolean
On Error GoTo ErrorHandler

    Dim wFunc As String
    Dim wRet As String * 255
    Dim wSendStr    As String
    Dim wFileNM     As String

    wFunc = "cLha_Overwrite"

    cLha_Overwrite = False
    
    
    '2001/02/21 Update Kamiya -i0オプション追加(大文字小文字を区別せずに削除)
    '                       　一旦削除して更新するのはLZHﾌｧｲﾙの中で大文字小文字を区別するため(例えば.DATと.datは別物)
    '削除処理
    If Not pNoDelFlg Then
        wRet = ""
        wFileNM = Mid$(pReplaceFilepath, InStrRev(pReplaceFilepath, "\") + 1)
        wSendStr = "d -n -f -i0 -gm1 " & _
                  Trim$(pLzhFilepath) & " " & _
                  Trim$(wFileNM)
        If Dir(pLzhFilepath) <> "" Then
            If Unlha(pGmn_hwnd, Trim$(wSendStr), wRet, 255) <> 0 Then   'UnLHA実行
''                Call cLogFlash(G_LOG_ABORT, wFunc & "-1 : UnLHA実行エラー(削除処理)", False)
                                Call csPutLog("cLha_Overwrite", "UnLHA実行エラー(削除処理)", "Err_" & agPosExeID)
                cLha_Overwrite = False
                Exit Function
            End If
        End If
    End If

    '更新処理
    wRet = ""
    wSendStr = "a -n -f -gm1 " & _
              Trim$(pLzhFilepath) & " " & _
              Trim$(pReplaceFilepath)
    
    If Unlha(pGmn_hwnd, Trim$(wSendStr), wRet, 255) <> 0 Then           'UnLHA実行
''        Call cLogFlash(G_LOG_ABORT, wFunc & "-2 : UnLHA実行エラー(更新処理)", False)
                Call csPutLog("cLha_Overwrite", "UnLHA実行エラー(更新処理)", "Err_" & agPosExeID)
        cLha_Overwrite = False
        Exit Function
    End If

    pRet = Replace(Replace(wRet, vbCrLf, vbNullString), vbNullChar, vbNullString) '2001/02/17 Add Kamiya 実行結果を引数に戻す
    
    cLha_Overwrite = True
    
    Exit Function

ErrorHandler:
''    Call cLogFlash(G_LOG_ABORT, wFunc & "-0 : 関数内にてエラー    " & Err.Number & ":" & Err.Description, False)
        Call csPutLog("cLha_Overwrite", Err.Number & ":" & Err.Description, "Err_" & agPosExeID)
On Error GoTo 0
End Function

'LZHﾌｧｲﾙより削除
Public Function cLzhFromDelete(ByVal pLzhFilepath As String, _
                            ByVal pDelFilepath As String, _
                            ByVal pGmn_hwnd As Long) As Boolean
    Dim wFunc As String
    Dim wRet As String * 255
    Dim wSendStr As String
    cLzhFromDelete = False
On Error GoTo ErrorHandler

    wFunc = "cLzhFromDelete"
    wSendStr = ""
    wRet = ""

    '削除処理
    wSendStr = "d -n -f -gm1 " & _
              Trim$(pLzhFilepath) & " " & _
              Trim$(pDelFilepath)
    
    If Unlha(pGmn_hwnd, Trim$(wSendStr), wRet, 255) <> 0 Then   'UnLHA実行
''        Call cLogFlash(G_LOG_ABORT, wFunc & "-1 : UnLHA実行エラー", False)
                Call csPutLog("cLzhFromDelete", "UnLHA実行エラー", "Err_" & agPosExeID)
        cLzhFromDelete = False
        Exit Function
    End If

    cLzhFromDelete = True
    Exit Function

ErrorHandler:
''    Call cLogFlash(G_LOG_ABORT, wFunc & "-0 : 関数内にてエラー    " & Err.Number & ":" & Err.Description, False)
        Call csPutLog("cLzhFromDelete", Err.Number & ":" & Err.Description, "Err_" & agPosExeID)
On Error GoTo 0
End Function
'指定したﾌｧｲﾙをLZHから抜き出す。
Public Function cThawingFile(ByVal pLzhFilepath As String, _
                             ByVal pReplaceFilepath1 As String, _
                             ByVal pReplaceFilepath2 As String, _
                             ByVal pGmn_hwnd As Long) As Boolean
On Error GoTo ErrorHandler

    Dim wFunc As String
    Dim wRet As String * 255
    Dim wSendStr As String
    Dim wPOFilePath1  As String
    Dim wPOFilePath2  As String
    Dim wPOFileNM1  As String
    Dim wPOFileNM2  As String
    
    wFunc = "cThawingFile"
    cThawingFile = False
    wSendStr = ""
    wRet = ""
    wPOFileNM1 = ""
    wPOFileNM2 = ""
    
    wPOFileNM1 = sDevideFilePath(pReplaceFilepath1)
    If wPOFileNM1 <> "" Then
        wPOFilePath1 = Left(pReplaceFilepath1, Len(pReplaceFilepath1) - Len(wPOFileNM1))
    End If
    wPOFileNM2 = sDevideFilePath(pReplaceFilepath2)
    If wPOFileNM2 <> "" Then
        wPOFilePath2 = Left(pReplaceFilepath2, Len(pReplaceFilepath2) - Len(wPOFileNM2))
    End If
    '2001/02/03 Update Kamiya 上書き確認を表示させない(-jy → -jyo)
    wSendStr = "e -n -f -gm1 " & _
              Trim$(pLzhFilepath) & " " & _
              Trim$(wPOFilePath1) & " " & _
              Trim$(wPOFileNM1) & " " & _
              Trim$(wPOFilePath2) & " " & _
              Trim$(wPOFileNM2) & " -jyo "

    If Unlha(pGmn_hwnd, Trim$(wSendStr), wRet, 255) <> 0 Then   'UnLHA実行
''        Call cLogFlash(G_LOG_ABORT, wFunc & "-1 : UnLHA実行エラー", False)
                Call csPutLog("cThawingFile", "UnLHA実行エラー", "Err_" & agPosExeID)
        cThawingFile = False
        Exit Function
    End If
    cThawingFile = True

    Exit Function

ErrorHandler:
''    Call cLogFlash(G_LOG_ABORT, wFunc & "-0 : 関数内にてエラー    " & Err.Number & ":" & Err.Description, False)
        Call csPutLog("cThawingFile", Err.Number & ":" & Err.Description, "Err_" & agPosExeID)
On Error GoTo 0

End Function

'**************************************************************************
'*関数名　：cThawingAll
'*版数　　：1.0
'*機能概要：LZHファイル内の全ファイルを指定フォルダに解凍する
'*引数　　：pLzhFilepath - LZHファイルのパス
'*          pDestinationFilePath - 解凍先パス
'*          pGmn_hwnd - 画面ハンドル（画面有り時のみ指定）
'*戻り値　：Boolean - True:正常 False:異常
'*備考　　：
'*更新履歴：2005/04/19 kibe
'**************************************************************************
Public Function cThawingAll(ByVal pLzhFilepath As String, _
                             ByVal pDestinarionFilepath As String, _
                             Optional ByVal pGmn_hwnd As Long) As Boolean
On Error GoTo ErrorHandler

    Dim wFunc As String
    Dim wRet As String * 255
    Dim wSendStr As String
    Dim wPOFilePath  As String
    Dim wPOFileNM  As String
    Dim wRetCd As Long
    
    wFunc = "cThawingAll"
    cThawingAll = False
    wSendStr = ""
    wRet = ""
    wPOFileNM = ""
    
    wPOFileNM = sDevideFilePath(pLzhFilepath)

    wSendStr = "e -n -f -gm1 " & _
              Trim$(pLzhFilepath) & " " & _
              Trim$(pDestinarionFilepath) & " -jyo"

    wRetCd = Unlha(0, Trim$(wSendStr), wRet, 255) 'UnLHA実行
    If wRetCd <> 0 Then
        cThawingAll = False
''        Call cLogFlash(G_LOG_ABORT, wFunc & "-1 : UnLHA実行エラー", False)
                Call csPutLog("cThawingAll", "UnLHA実行エラー", "Err_" & agPosExeID)
    Else
        cThawingAll = True
    End If

''    MsgBox ("解凍完了。ファイルを入れ替えてください！")

    Exit Function

ErrorHandler:
''    Call cLogFlash(G_LOG_ABORT, wFunc & "-0 : 関数内にてエラー    " & Err.Number & ":" & Err.Description, False)
        Call csPutLog("cThawingAll", Err.Number & ":" & Err.Description, "Err_" & agPosExeID)
On Error GoTo 0

End Function

Private Function sDevideFilePath(ByVal pFilePath As String) As String
    
    Dim wlngFNameSize As String
    Dim wstrTmp As String
    Dim wi  As Long

    wlngFNameSize = ""
    wstrTmp = ""
    wi = 0
    sDevideFilePath = ""
    
    ''引数のﾌｧｲﾙ名･ﾊﾟｽ名のｻｲｽﾞを得る
    wlngFNameSize = Len(pFilePath)
    ''ここでﾌｧｲﾙ名･ﾊﾟｽ名のｻｲｽﾞの分だけﾙｰﾌﾟして、
    ''拡張子の場所の目印となるﾋﾟﾘｵﾄﾞを後ろから探す
    For wi = 1 To wlngFNameSize
        wstrTmp = Right(pFilePath, wi)
        wstrTmp = Left(wstrTmp, 1)
        '''加工した文字が、果たしてﾋﾟﾘｵﾄﾞかどうか識別
        If wstrTmp = "\" Then
            '''ﾋﾟﾘｵﾄﾞの場所が得られた場合
            ''''ﾋﾞﾘｵﾄﾞの次の文字が
            wi = wi - 1
            ''''拡張子である
            sDevideFilePath = Right(pFilePath, wi)
            Exit For
        End If
    Next wi

End Function

Public Function cfTecSt70File(ByVal pDir As String, ByVal pFile As String) As Boolean
'************************************************************************
'*  関数名　　: cfTecSt70File()
'*  機能概要　: TXTﾌｧｲﾙ（バイナリ）をlzhに分解する
'*  引数　　　: pDir : 処理対象フォルダ名
'*            : pFile: 処理対象ファイル名
'*  戻り値　　: 正常：True 異常：False
'*  備考　　　:
'*  更新履歴　: 2006/07/18 Rev 6.7.18 新規作成 by 山村
'************************************************************************
Dim xIdx As Integer

Dim xOutFile As String
Dim xbuf As String

Dim xFreefile1 As Integer
Dim xFreefile2 As Integer

Dim xj1 As Long
Dim xj2 As Long
Dim xj3 As Long
Dim xip As Integer

Dim xMm As Byte

On Error GoTo Err_Proc

    cfTecSt70File = False
    
    xFreefile1 = FreeFile
    Open pDir & pFile For Binary Access Read As #xFreefile1
    
    xip = 1
    '-------------------------------------------------------
    '　ﾌｧｲﾙ分離処理
    '-------------------------------------------------------
    Do While Not EOF(xFreefile1)
        '分離ﾌｧｲﾙ名
        xOutFile = pDir & Left(pFile, 27) & "FW" & Trim(Str(xip)) & ".lzh"
        xFreefile2 = FreeFile
        Open xOutFile For Binary Access Write As #xFreefile2
        xbuf = ""
        'ﾃｷｽﾄﾍｯﾀﾞｰの抽出処理
        For xj1 = 1 To 128
            Get #xFreefile1, , xMm
            If xj1 > 35 And xj1 < 48 Then xbuf = xbuf & Chr(xMm)
        Next xj1
    
        'ﾃｷｽﾄﾍｯﾀﾞｰより、以降のlzhﾌｧｲﾙ長のｾｯﾄ（j2へ）
        xj2 = Val(xbuf) - 128
       
        'lzhﾌｧｲﾙの抽出処理
        For xj3 = 1 To xj2
            Get #xFreefile1, , xMm
            Put #xFreefile2, , xMm
        Next xj3
    
        '続きのﾌｧｲﾙ名のセット
        Close #xFreefile2
        xip = xip + 1
    Loop
    
    '無駄ファイルの削除
    Kill xOutFile
    
    Close #xFreefile1
    
    cfTecSt70File = True

Exit Function

Err_Proc:

End Function

