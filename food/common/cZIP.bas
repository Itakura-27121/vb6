Attribute VB_Name = "cZIP"
Option Explicit
Option Base 0

Public Declare Function UnZip Lib "unzip32" _
   (ByVal hwnd As Long, ByVal szCmdLine As String, _
    ByVal szOutput As String, ByVal dwSize As Long) As Long

Public Function cThawZip(ByVal pZipFilePath As String, _
                         ByVal pDestinarionFilePath As String, _
                         Optional ByVal pGmn_hwnd As Long) As Boolean
'************************************************************************
'*  関数名      : Function cThawZip()
'*  機能概要    : ZIPファイルを指定のフォルダに解凍する
'*  引数        : ByVal pZipFilePath           : ZIPファイルのパス(IN)
'*  　　        : ByVal pDestinarionFilePath   : 解凍先パス(IN)
'*  　　        : ByVal pGmn_hwnd              : 画面ハンドル（画面有り時のみ指定）(IN)
'*  備考        :
'*  更新履歴    : Rev 16.3.25  No.16_002 日本ｼｽﾃﾑﾌﾟﾛｼﾞｪｸﾄPOS対応 新規作成 by 江崎
'************************************************************************

    Dim xRet As String * 255            '実行結果ログ
    Dim xSendStr As String              'UnZipに渡すコマンド
    Dim xRetCd As Long                  '戻り値

    On Error GoTo ErrorHandler
    
    cThawZip = False
    
    '【-x】 書庫のファイルを解凍
    '【--i】解凍状況の表示ダイアログを出さない
    '【-o】 すでにファイルが存在しても、ユーザーに問い合わせることなく上書きする
    '【-q】 出来るだけ余計な情報は表示しない
    xSendStr = "-x --i -o -q " & _
               Trim$(pZipFilePath) & " " & _
               Trim$(pDestinarionFilePath)
    
    '-------------------
    ' UnZip実行
    '-------------------
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("cThawZip", "Zip解凍【" & pZipFilePath & "】", agPosExeID, CInt(agLogFlg))
    xRetCd = UnZip(0, Trim$(xSendStr), xRet, 255)
    
    '-------------------
    ' 戻り値確認
    '-------------------
    If xRetCd <> 0 Then
        GoTo ErrorHandler
    End If
    
    'MsgBox ("解凍完了。ファイルを入れ替えてください！")
    
    cThawZip = True
    
    Exit Function

ErrorHandler:
    Call csPutLog("cThawZip", Err.Number & ":" & Err.Description, "Err_" & agPosExeID)
End Function
