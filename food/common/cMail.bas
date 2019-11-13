Attribute VB_Name = "cMail"
Option Base 0

'BASP21用関数(BASP21.DLL,Bsmtp.dll ﾚｼﾞｽﾄﾘ登録必要(ｲﾝｽﾄｰﾗあり) system32配下へｺﾋﾟｰ)
Public Declare Function SendMail Lib "bsmtp" (szServer As String, szTo As String, szFrom As String, szSubject As String, szBody As String, szFile As String) As String
'DZSMTPDLL関数(DZSMTP.DLL ﾚｼﾞｽﾄﾘ登録不要)
Public Declare Function DZLoadWinsock Lib "DZSMTP.dll" (ByVal err As Long) As Long
Public Declare Function DZUnloadWinsock Lib "DZSMTP.dll" () As Long
Public Declare Function DZSmtpConnect Lib "DZSMTP.dll" (ByVal sServerHost As String, ByVal sLocalHost As String) As Long
Public Declare Function DZSmtpDisConnect Lib "DZSMTP.dll" (ByVal shnd As Long) As Long
Public Declare Function DZSmtpSendMail Lib "DZSMTP.dll" (ByVal lSock As Long, ByVal sFrom As String, ByVal sTo As String, ByVal sCc As String, _
                                                         ByVal sBcc As String, ByVal sSubject As String, ByVal sBody As String, ByVal sAttach As String) As Long
Public Declare Function DZGetError Lib "DZSMTP.dll" (sMSG As Any) As Long

Public csMailSVNm   As String   'ﾒｰﾙｻｰﾊﾞｰ名
Public csDomainNm   As String   'ﾄﾞﾒｲﾝ名
Public csFromMail   As String   'ﾒｰﾙ送信者
Public csSyomeiNm   As String   '署名ﾌｧｲﾙ名
Public csDllFlg     As String   'ﾒｰﾙ送信DLL (1:BASP21,ELSE:DZSMTP)

Public Sub csGetIniMail()
'************************************************************************
'* 関数名　　: csGetIniMail()
'* 版数　　　: 001
'* 機能概要　: ﾒｰﾙ送信情報をINIから取得
'* 引数      :
'* 戻り値　　:
'* 備考　　　:
'* 更新履歴　: 2007/01/04 Ver 001 版数を001とする  by 山村
'************************************************************************

'INIﾌｧｲﾙ情報取得
    'ﾒｰﾙｻｰﾊﾞｰ名
    csMailSVNm = Trim(INIGetSettingString("MAILSERVER", "SERVER", CurDir & "\CONST.INI"))
    'ﾄﾞﾒｲﾝ名
    csDomainNm = Trim(INIGetSettingString("MAILSERVER", "DOMAIN", CurDir & "\CONST.INI"))
    'ﾒｰﾙ送信者
    csFromMail = Trim(INIGetSettingString("MAILSERVER", "FROMMAIL", CurDir & "\CONST.INI"))
    If ZenCnt(csFromMail) > 0 Or Trim(csFromMail) = "" Then Exit Sub  '送信者は全角、空白は不可
    '署名ﾌｧｲﾙ名取得
    csSyomeiNm = Trim(INIGetSettingString("SYOMEI", "SYOMEI", CurDir & "\CONST.INI"))
    'ﾒｰﾙ送信DLL
    csDllFlg = Trim(INIGetSettingString("MAILSERVER", "DLLMODE", CurDir & "\CONST.INI"))

End Sub


Public Function cfBASPSendMail(ByVal szTo As String, ByVal szSubject As String, ByVal szBody As String, ByVal szHed As String, _
                           Optional ByVal szToCc As String = "", Optional ByVal szToBcc As String = "", Optional ByVal szFile As String = "") As String
'************************************************************************
'* 関数名　　: cfBASPSendMail()
'* 版数　　　: 001
'* 機能概要　: BASP21を使用したﾒｰﾙ送信
'* 引数      : szTo 宛先 複数指定時はタブ(vbTab)で区切る
'* 　　　　　: szTocc CC指定 複数指定時はタブ(vbTab)で区切る
'* 　　　　　: szToBcc BCC指定 複数指定時はタブ(vbTab)で区切る
'* 　　　　　: szSubject 件名
'* 　　　　　: szBody 本文 改行はvbCrLfで区切る
'* 　　　　　: szFile 添付ﾌｧｲﾙ 複数指定時はタブ(vbTab)で区切る
'* 戻り値　　: 送信結果 正常時:""
'* 備考　　　:
'* 更新履歴　: 2007/01/04 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xRet As String
    
    On Error Resume Next
    
    If szHed <> "" Then
        szBody = szHed & " 御中" & vbCrLf & vbCrLf & szBody
    End If
    szBody = szBody & cfMsgBottom    '署名付与
    If szToCc <> "" Then    'CC設定
        szTo = szTo & vbTab & "CC" & vbTab & szToCc
    End If
    If szToBcc <> "" Then   'BCC設定
        szTo = szTo & vbTab & "BCC" & vbTab & szToBcc
    End If
    
    'SendMail(ｻｰﾊﾞｰ名,宛先[ccを指定するには宛先 & vbTab & "CC" & vbTabで区切り指定(bcc時も同様に"BCC")],本文
    '宛先,CC,BCC,添付ﾌｧｲﾙなど複数指定時はvbTabで区切る,本文改行はvbCrLfで区切る
    xRet = SendMail(csMailSVNm, szTo, csFromMail, szSubject, szBody, szFile)
    
    cfBASPSendMail = ret

End Function

Public Function cfDZSMTPSendMail(ByVal szTo As String, ByVal szSubject As String, ByVal szBody As String, ByVal szHed As String, _
                           Optional ByVal szToCc As String = "", Optional ByVal szToBcc As String = "", Optional ByVal szFile As String = "") As String
'************************************************************************
'* 関数名　　: cfDZSMTPSendMail()
'* 版数　　　: 001
'* 機能概要　: DZSMTPを使用したﾒｰﾙ送信
'* 引数      : szTo 宛先 複数指定時はカンマ(",")で区切る
'* 　　　　　: szTocc CC指定 複数指定時はカンマ(",")で区切る
'* 　　　　　: szToBcc BCC指定 複数指定時はカンマ(",")で区切る
'* 　　　　　: szSubject 件名
'* 　　　　　: szBody 本文 改行はvbCrLfで区切る
'* 　　　　　: szFile 添付ﾌｧｲﾙ 複数指定時はカンマ(",")で区切る
'* 戻り値　　: 送信結果 正常時:""
'* 備考　　　:
'* 更新履歴　: 2001/06/22 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim vRet        As Variant  '実行結果
Dim lSocket     As Long     '実行結果(SMTPｻｰﾊﾞｰ接続)
Dim iIdx        As Integer  'ｶｳﾝﾀ
Dim xErrMsg     As String   'エラーメッセージ
Dim lErr        As Long
Dim ich         As Integer
    
On Error GoTo Error_Handler
       
    'Winsockの生成及び初期化
    vRet = DZLoadWinsock(1)  '固定
    If vRet = -1 Then
        xErrMsg = err.Description & "(Winsockの生成失敗)"
        GoTo Error_Handler
        Exit Function
    End If
    'SMTPｻｰﾊﾞｰ接続
    'DZSmtpConnect(SMTPｻｰﾊﾞｰ名,自ﾄﾞﾒｲﾝ名)
    lSocket = DZSmtpConnect(csMailSVNm, csDomainNm)
    If lSocket = -1 Then
        xErrMsg = err.Description & "(SMTPｻｰﾊﾞｰ接続失敗)"
        GoTo Error_Handler
        Exit Function
    End If
    
    If szHed <> "" Then
        szBody = szHed & " 御中" & vbCrLf & vbCrLf & szBody
    End If
    szBody = szBody & cfMsgBottom    '署名付与
        
    'DZSmtpSendMail(ソケットハンドル,From,To,Cc,Bcc,Subject,本文,添付ファイルパス)
    vRet = DZSmtpSendMail(lSocket, csFromMail, szTo, szToCc, szToBcc, szSubject, szBody, szFile)
    If vRet = -1 Then
    'エラー
        xErrMsg = String(255, 0)
        lErr = DZGetError(ByVal xErrMsg)

        ich = InStr(1, xErrMsg, vbNullChar, vbBinaryCompare)
        If ich Then
          xErrMsg = Left$(xErrMsg, ich - 1)
        Else
          xErrMsg = xErrMsg
        End If
        'SMTPｻｰﾊﾞｰ接続解除
        vRet = DZSmtpDisConnect(lSocket)    '固定
        'Winsockの廃棄
        Call DZUnloadWinsock                '固定
        GoTo Error_Handler
    End If
    
    'SMTPｻｰﾊﾞｰ接続解除
    vRet = DZSmtpDisConnect(lSocket)    '固定
    'Winsockの廃棄
    Call DZUnloadWinsock                '固定

    
    cfDZSMTPSendMail = xErrMsg
    
Exit Function

Error_Handler:
'×××××××××××
'×　　異常時処理　　×
'×××××××××××
    If xErrMsg = "" Then
        xErrMsg = err.Description
    End If
    cfDZSMTPSendMail = xErrMsg
    On Error GoTo 0
    
End Function

Public Function cfGetBCC(ByVal pSubject As String, ByVal pMailHed As String) As String
'************************************************************************
'* 関数名　　: cfMsgBottom()
'* 版数　　　: 001
'* 機能概要　: 署名ｾｯﾄ
'* 引数　　　:
'* 戻り値　　: 署名
'* 備考　　　:
'* 更新履歴　: 2007/01/12 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xIdx As Long            'ｶｳﾝﾀ
Dim xBcc As String          'BCC
Dim xSql As String          'SQL
Dim xWhere As String        '検索条件
Dim xMailData() As String   'ﾒｰﾙ送信

Dim xLineData As String         'ﾒｯｾｰｼﾞ(署名ﾌｧｲﾙ1行ﾃﾞｰﾀ)
Dim xMsg As String              'ﾒｯｾｰｼﾞ
Dim xFreeNo As Integer          'ﾌﾘｰﾌｧｲﾙﾅﾝﾊﾞｰ

    On Error GoTo Err_Handler
    
    xWhere = "送信区分=0"
    For xIdx = 1 To Len(pSubject) - 1
        If Mid(pSubject, xIdx, 2) = "異常" Then
            If pMailHed = "" Then
                xWhere = xWhere & " or 送信区分=2"
            End If
            xWhere = xWhere & " or 送信区分=1"
            Exit For
        End If
    Next
    
    xSql = "SELECT ﾒｰﾙｱﾄﾞﾚｽ FROM Z_送信ﾒｰﾙ WHERE " & xWhere
    Select Case cDaoSel2Mem(xSql, xMailData)
    Case SQL_SUCCESS
        For xIdx = 0 To UBound(xMailData, 2)
            If xIdx > 0 Then
                If csDllFlg = "1" Then  'BASP21使用
                    xBcc = xBcc & vbTab
                Else
                    xBcc = xBcc & ","
                End If
            End If
            xBcc = xBcc & xMailData(0, xIdx)
        Next
    Case SQL_DATA_NONE
        xBcc = ""
    Case SQL_NG
        GoTo Err_Handler
    End Select
    
    cfGetBCC = xBcc
    
    Exit Function

Err_Handler:
    'ｴﾗｰ時処理
    cfGetBCC = "Err"
    On Error GoTo 0
       
End Function


Public Function cfMsgBottom() As String
'************************************************************************
'* 関数名　　: cfMsgBottom()
'* 版数　　　: 001
'* 機能概要　: 署名ｾｯﾄ
'* 引数　　　:
'* 戻り値　　: 署名
'* 備考　　　:
'* 更新履歴　: 2007/01/04 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xIdx As Long                'ｶｳﾝﾀ
Dim xLineData As String         'ﾒｯｾｰｼﾞ(署名ﾌｧｲﾙ1行ﾃﾞｰﾀ)
Dim xMsg As String              'ﾒｯｾｰｼﾞ
Dim xFreeNo As Integer          'ﾌﾘｰﾌｧｲﾙﾅﾝﾊﾞｰ

    On Error GoTo Err_Handler
    
    xMsg = ""   '初期化
    
    xFreeNo = FreeFile
    
    Close #xFreeNo    'ｸﾛｰｽﾞ
    apIdx = 0   '初期化
    'ｼｰｹﾝｼｬﾙ入力ﾓｰﾄﾞで開く
    Open csSyomeiNm For Input As #xFreeNo
    Do While Not EOF(1)     'ﾌｧｲﾙの終端までﾙｰﾌﾟを繰り返す
        Input #xFreeNo, xLineData            'ﾃﾞｰﾀを変数に代入
        xMsg = xMsg & vbCrLf & xLineData    'ﾒｯｾｰｼﾞｾｯﾄ
        xIdx = xIdx + 1
    Loop
    Close #xFreeNo
    
    cfMsgBottom = vbCrLf & xMsg          '戻り値ｾｯﾄ
    
    Exit Function

Err_Handler:
    'ｴﾗｰ時処理
    cfMsgBottom = vbCrLf & "ご利用ありがとうございました" & vbCrLf & "株式会社ＡＳＰＩＴ"
    On Error GoTo 0
       
End Function

