Attribute VB_Name = "ghf090"
Option Base 0
'*******************************************
'* プログラム名: メール送信プログラム
'* 機能        : メール自動送信
'* 備考　　　  :
'* 更新履歴　  : 2001/06/22 Ver 001 版数を001とする  by 山村
'*         　  : Rev 13.5.7 件名変更 by 田坂
'*         　  : Rev 19.7.9 No.18_015 軽減税率対応(s-57) jyutyu_2.csvの送信に対応 by 鈴木
'*         　  : Rev 24.5.16 V2A9-1009 発注締異常終了時のリトライ処理追加の件 by 鈴木隆士
'*******************************************

'SMTPDLL関数
Public Declare Function DZLoadWinsock Lib "DZSMTP.dll" (ByVal err As Long) As Long
Public Declare Function DZUnloadWinsock Lib "DZSMTP.dll" () As Long
Public Declare Function DZSmtpConnect Lib "DZSMTP.dll" (ByVal sServerHost As String, ByVal sLocalHost As String) As Long
Public Declare Function DZSmtpDisConnect Lib "DZSMTP.dll" (ByVal shnd As Long) As Long
Public Declare Function DZSmtpSendMail Lib "DZSMTP.dll" (ByVal lSock As Long, ByVal sFrom As String, ByVal sTo As String, ByVal sCc As String, _
                                                         ByVal sBcc As String, ByVal sSubject As String, ByVal sBody As String, ByVal sAttach As String) As Long
Public Declare Function DZGetError Lib "DZSMTP.dll" (sMSG As Any) As Long

Private sMailSVNm       As String   'ﾒｰﾙｻｰﾊﾞｰ名
Private sDomainNm       As String   'ﾄﾞﾒｲﾝ名
Private sFromMail       As String   'ﾒｰﾙ送信者
Private sFilePath       As String   'ﾌｧｲﾙﾊﾟｽ
Private apstrSyomeiNm   As String   '署名
Private sBodyFile       As String   'ﾒｰﾙ本文ﾌｧｲﾙ
Private sAddless        As String   '送付先ﾒｰﾙｱﾄﾞﾚｽ
Private sCc             As String   'CC(ﾒｰﾙ宛先)
Private sBcc            As String   'BCC(ﾒｰﾙ宛先)
Private sAspitBcc       As String   'BCC(ﾒｰﾙ宛先)



Type NOTIFYICONDATA
    cbSize As Long
    hwnd As Long
    uID As Long
    uFlags As Long
    uCallbackMessage As Long
    hIcon As Long
   szTip As String * 64
End Type

Public Const NIM_ADD = &H0
Public Const NIM_MODIFY = &H1
Public Const NIM_DELETE = &H2

Public Const NIF_MESSAGE = &H1
Public Const NIF_ICON = &H2
Public Const NIF_TIP = &H4

Public Const WM_MOUSEMOVE = &H200
Public Const WM_LBUTTONDBLCLK = &H203
Public Const WM_LBUTTONDOWN = &H201

Declare Function Shell_NotifyIcon& Lib "shell32.dll" Alias "Shell_NotifyIconA" (ByVal dwMessage&, lpData As NOTIFYICONDATA)

Public pNotifyIconData As NOTIFYICONDATA

'ﾒｲﾝ処理
Public Sub Main()
Dim sTemp As String
Dim agLogFlg As String 'ﾛｸﾞ吐出しﾌﾗｸﾞ(INIより取得)
Dim xRetryLimit As Integer
Dim xRetryWaitSecond As Integer

Call csPutLog("cfConnectDatabaseWithRetry", "DB接続成功", xExeName)

    ' INIﾌｧｲﾙ情報取得
    xRetryLimit = Trim(INIGetSettingString("OPEN_DB_CONNECTION_CONFIG", "RETRY_LIMIT", CurDir & "\GHF090.INI"))
    
    If xRetryLimit < 0 Then
        xRetryLimit = 3
    End If
        
    xRetryWaitSecond = Trim(INIGetSettingString("OPEN_DB_CONNECTION_CONFIG", "RETRY_WAIT_SECOND", CurDir & "\GHF090.INI"))
    
    If xRetryWaitSecond <= 0 Then
        xRetryWaitSecond = 1
    End If
    
    agLogFlg = Trim(INIGetSettingString("LOG", "GHF090", CurDir & "\CONST.INI"))
    If agLogFlg = "" Then agLogFlg = "0"
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("Main", "処理開始", "ghf090", CInt(agLogFlg))
        
    'ﾃﾞｰﾀﾍﾞｰｽ接続
    If Not (cfConnectDatabaseWithRetry(xRetryLimit, xRetryWaitSecond)) Then Exit Sub
    
On Error GoTo Error_Proc
    
    'ﾃﾞｰﾀﾊﾟｽ取得
    If Not (cDaoGetData("M_ｺﾝﾄﾛｰﾙ", "FAX送信ﾌｫﾙﾀﾞ", "ID=1", sFilePath, False)) Then
        'ﾃﾞｰﾀﾍﾞｰｽ接続解除
        Call cfCloseDatabase
        Exit Sub
    End If
    
    'ﾒｰﾙ送信ﾃﾞｰﾀ作成
    Call asGetRecord
    
    'ﾃﾞｰﾀﾍﾞｰｽ接続解除
    Call cfCloseDatabase
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("Main", "処理終了", "ghf090", CInt(agLogFlg))
    
Exit Sub

'異常時処理
Error_Proc:

    'ﾃﾞｰﾀﾍﾞｰｽ接続解除
    Call cfCloseDatabase
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("Main", "異常終了", "ghf090", CInt(agLogFlg))

End Sub

Sub asGetRecord()
'************************************************************************
'* 関数名　　: asGetRecord()
'* 機能概要　: ﾒｰﾙ送信ﾃﾞｰﾀ作成
'* 引数　　　:
'* 備考　　　:
'* 更新履歴　: 2001/06/22 Ver 001 版数を001とする  by 山村
'************************************************************************
     
'INIﾌｧｲﾙ情報取得
    'ﾒｰﾙｻｰﾊﾞｰ名
    sMailSVNm = Trim(INIGetSettingString("MAILSERVER", "SERVER", CurDir & "\CONST.INI"))
    'ﾄﾞﾒｲﾝ名
    sDomainNm = Trim(INIGetSettingString("MAILSERVER", "DOMAIN", CurDir & "\CONST.INI"))
    'ﾒｰﾙ送信者
    sFromMail = Trim(INIGetSettingString("MAILSERVER", "FROMMAIL", CurDir & "\CONST.INI"))
    If ZenCnt(sFromMail) > 0 Or Trim(sFromMail) = "" Then Exit Sub  '送信者は全角、空白は不可
    '署名ﾌｧｲﾙ名取得
    apstrSyomeiNm = Trim(INIGetSettingString("SYOMEI", "SYOMEI", CurDir & "\CONST.INI"))
    '本文ﾌｧｲﾙ名取得
    sBodyFile = Trim(INIGetSettingString("FAX", "BODYFILE", CurDir & "\CONST.INI"))
    '送信先ﾒｰﾙｱﾄﾞﾚｽ
    sAddless = Trim(INIGetSettingString("FAX", "TOMAIL", CurDir & "\CONST.INI"))
    sCc = Trim(INIGetSettingString("FAX", "CC", CurDir & "\CONST.INI"))
    sBcc = Trim(INIGetSettingString("FAX", "BCC", CurDir & "\CONST.INI"))
    sAspitBcc = Trim(INIGetSettingString("FAX", "ASPITBCC", CurDir & "\CONST.INI"))
    
    
    If Not (afSendMail()) Then GoTo Error_Trip
    
Exit Sub

Error_Trip:
'×××××××××××
'×　　異常時処理　　×
'×××××××××××
   
    On Error GoTo 0
    
End Sub

Private Function afSendMail() As Boolean
'************************************************************************
'* 関数名　　: asGetRecord()
'* 機能概要　: ﾒｰﾙ送信
'* 引数　　　: aplngIdx:ﾒｰﾙ送信ﾃﾞｰﾀ添え字
'* 戻り値　　: True:成功 False:失敗
'* 備考　　　:
'* 更新履歴　: 2001/06/22 Ver 001 版数を001とする  by 山村
'*         　: Rev 13.5.7 件名変更 by 田坂
'************************************************************************
Dim vRet        As Variant  '実行結果
Dim lSocket     As Long     '実行結果(SMTPｻｰﾊﾞｰ接続)
Dim sSubject    As String   '件名
Dim sBody       As String   'ﾒｯｾｰｼﾞ(本文)
Dim sAttach     As String   '添付ﾌｧｲﾙ
Dim iPgIDCnt    As Integer  '添付ﾌｧｲﾙ有PGｶｳﾝﾄ
Dim xIdx        As Integer  'ｶｳﾝﾀ
Dim sMSG        As String   'MSG
Dim xSize       As Currency
    
On Error GoTo Error_Handler

    afSendMail = False    '戻り値初期化
    
    'Winsockの生成及び初期化
    vRet = DZLoadWinsock(1)  '固定
    If vRet = -1 Then
      Exit Function
    End If
    'SMTPｻｰﾊﾞｰ接続
    'DZSmtpConnect(SMTPｻｰﾊﾞｰ名,自ﾄﾞﾒｲﾝ名)
    lSocket = DZSmtpConnect(sMailSVNm, sDomainNm)
    If lSocket = -1 Then
      Exit Function
    End If
    
    'ﾒｰﾙ送信情報ｾｯﾄ

    sSubject = "ASPIT1"   '件名
    If Right(sFilePath, 1) = "\" Then
        sAttach = sFilePath & "jyutyu_2.csv"
    Else
        sAttach = sFilePath & "\jyutyu_2.csv"
    End If
    
    xSize = afGetFile(sAttach)
    If xSize = 0 Then
        sAttach = ""
        Exit Function
    End If
    sBody = afMsgBody & Chr(10) & "ファイルサイズ：" & Format(xSize / 1024, "#,0.00") & "k バイト" & Chr(10) & Chr(10) & afMsgBottom
     
    'DZSmtpSendMail(ソケットハンドル,From,To,Cc,Bcc,Subject,本文,添付ファイルパス)
    vRet = DZSmtpSendMail(lSocket, sFromMail, sAddless, sCc, sBcc, sSubject, sBody, sAttach)
    If vRet = -1 Then
    'エラー
        sSubject = "～ＦＡＸメール送信_異常終了～"
        sMSG = String(255, 0)
        Dim lErr As Long
        lErr = DZGetError(ByVal sMSG)
        sMSG = StFromSz(sMSG)               'ｴﾗｰﾒｯｾｰｼﾞ
        'SMTPｻｰﾊﾞｰ接続解除
        vRet = DZSmtpDisConnect(lSocket)    '固定
        'SMTPｻｰﾊﾞｰ接続
        'Winsockの生成及び初期化
        vRet = DZLoadWinsock(1)  '固定
        If vRet = -1 Then
          Exit Function
        End If
        'DZSmtpConnect(SMTPｻｰﾊﾞｰ名,自ﾄﾞﾒｲﾝ名)
        lSocket = DZSmtpConnect(sMailSVNm, sDomainNm)
        If lSocket = -1 Then
          Exit Function
        End If
    
        sBody = sMSG & Chr(10) & "ASPセンターに連絡してください" & Chr(10) & Chr(10) & afMsgBottom
        sAttach = ""
        vRet = DZSmtpSendMail(lSocket, sFromMail, sAddless, sCc, sBcc, sSubject, sBody, sAttach)
        
        If vRet = -1 Then
            Exit Function
        End If
        
        If Not (cDaoGetData("M_ｺﾝﾄﾛｰﾙ", "ASP担当ﾒｰﾙｱﾄﾞﾚｽ", "ID=1", sAddless, False)) Then
            'ﾃﾞｰﾀﾍﾞｰｽ接続解除
            Exit Function
        End If

        'SMTPｻｰﾊﾞｰ接続解除
        vRet = DZSmtpDisConnect(lSocket)    '固定
        'SMTPｻｰﾊﾞｰ接続
        'Winsockの生成及び初期化
        vRet = DZLoadWinsock(1)  '固定
        If vRet = -1 Then
          Exit Function
        End If
        'DZSmtpConnect(SMTPｻｰﾊﾞｰ名,自ﾄﾞﾒｲﾝ名)
        lSocket = DZSmtpConnect(sMailSVNm, sDomainNm)
        If lSocket = -1 Then
          Exit Function
        End If
        sBody = sMSG & Chr(10)
        vRet = DZSmtpSendMail(lSocket, sFromMail, sAddless, "", sAspitBcc, sSubject, sBody, sAttach)
        
        If vRet = -1 Then
            Exit Function
        End If

    Else
        If sAttach <> "" Then
            If Right(sFilePath, 1) = "\" Then
                Name sAttach As sFilePath & Format(Now, "yyyymmddhhnnss") & "jyutyu_2.csv"
            Else
                Name sAttach As sFilePath & "\" & Format(Now, "yyyymmddhhnnss") & "jyutyu_2.csv"
            End If
        End If
    End If
    
    'SMTPｻｰﾊﾞｰ接続解除
    vRet = DZSmtpDisConnect(lSocket)    '固定
    'Winsockの廃棄
    Call DZUnloadWinsock                '固定

    
    afSendMail = True
Exit Function

Error_Handler:
'×××××××××××
'×　　異常時処理　　×
'×××××××××××
    On Error GoTo 0
    
End Function

Function afGetFile(pFile As String) As Currency
Dim xSize As Currency

On Error Resume Next

    xSize = FileLen(pFile)
    If err = 53 Then
        xSize = 0
    End If
    
    afGetFile = xSize

End Function

Function afMsgBody() As String
'************************************************************************
'* 関数名　　: afMsgBody()
'* 機能概要　: 本文ｾｯﾄ
'* 引数　　　: 無し
'* 戻り値　　: 本文
'* 備考　　　:
'* 更新履歴　: 2001/06/22 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apIdx As Long               'ｶｳﾝﾀ
Dim sTempMsg As String          'ﾒｯｾｰｼﾞ
Dim sMSG As String              'ﾒｯｾｰｼﾞ

    On Error GoTo Err_Handler
    
    sMSG = ""   '初期化
    
    Close #1    'ｸﾛｰｽﾞ
    apIdx = 0   '初期化
    Open sBodyFile For Input As #1          'ｼｰｹﾝｼｬﾙ入力ﾓｰﾄﾞで開く
    Do While Not EOF(1)                     'ﾌｧｲﾙの終端までﾙｰﾌﾟを繰り返す
        Input #1, sTempMsg                  'ﾃﾞｰﾀを変数に代入
        sMSG = sMSG & Chr(10) & sTempMsg    'ﾒｯｾｰｼﾞｾｯﾄ
        apIdx = apIdx + 1
    Loop
    Close #1
    
    afMsgBody = Chr(10) & sMSG          '戻り値ｾｯﾄ
    
    Exit Function

Err_Handler:
    'ｴﾗｰ時処理
    On Error GoTo 0
    afMsgBody = "株式会社ＡＳＰＩＴより　ＦＡＸデータ送信" & Chr(10)
End Function

Function afMsgBottom() As String
'************************************************************************
'* 関数名　　: afMsgBottom()
'* 機能概要　: 署名ｾｯﾄ
'* 引数　　　: 無し
'* 戻り値　　: 署名
'* 備考　　　:
'* 更新履歴　: 2001/06/22 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apIdx As Long               'ｶｳﾝﾀ
Dim sTempMsg As String          'ﾒｯｾｰｼﾞ
Dim sMSG As String              'ﾒｯｾｰｼﾞ

    On Error GoTo Err_Handler
    
    sMSG = ""   '初期化
    
    Close #1    'ｸﾛｰｽﾞ
    apIdx = 0   '初期化
    Open apstrSyomeiNm For Input As #1      'ｼｰｹﾝｼｬﾙ入力ﾓｰﾄﾞで開く
    Do While Not EOF(1)                     'ﾌｧｲﾙの終端までﾙｰﾌﾟを繰り返す
        Input #1, sTempMsg                  'ﾃﾞｰﾀを変数に代入
        sMSG = sMSG & Chr(10) & sTempMsg    'ﾒｯｾｰｼﾞｾｯﾄ
        apIdx = apIdx + 1
    Loop
    Close #1
    
    afMsgBottom = Chr(10) & sMSG          '戻り値ｾｯﾄ
    
    Exit Function

Err_Handler:
    'ｴﾗｰ時処理
    On Error GoTo 0
    afMsgBottom = Chr(10) & Chr(10) & "ご利用ありがとうございました" & Chr(10) & "株式会社ＡＳＰＩＴ"
       
End Function


Private Function StFromSz(szTmp As String) As String
'************************************************************************
'* 関数名　　: afMsgBottom()
'* 機能概要　: ｴﾗｰﾒｯｾｰｼﾞｾｯﾄ
'* 引数　　　: szTmp
'* 戻り値　　: ｴﾗｰﾒｯｾｰｼﾞ
'* 備考　　　:
'* 更新履歴　: 2001/06/22 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim ich As Integer
  ich = InStr(1, szTmp, vbNullChar, vbBinaryCompare)
  If ich Then
    StFromSz = Left$(szTmp, ich - 1)
  Else
    StFromSz = szTmp
  End If

End Function

