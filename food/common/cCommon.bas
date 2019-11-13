Attribute VB_Name = "cCommon"
'************************************************************************
'   プログラム名 ：共通関数
'************************************************************************
Option Explicit
Option Base 0

'***    INIファイルより取得した情報を格納   ***
Public gIniLongFileName As String

Private Declare Function GetPrivateProfileString _
  Lib "Kernel32" _
  Alias "GetPrivateProfileStringA" _
  (ByVal strSection As String, _
   ByVal strKeyName As String, _
   ByVal strDefault As String, _
   ByVal strReturned As String, _
   ByVal lngSize As Long, _
   ByVal strFileName As String) _
As Long

Public Declare Function WritePrivateProfileString Lib "Kernel32" Alias "WritePrivateProfileStringA" (ByVal lpApplicationName As String, ByVal lpKeyName As Any, ByVal lpString As Any, ByVal lpFileName As String) As Long
Declare Sub ExitProcess Lib "Kernel32" (ByVal uExitCode As Long)
Public Declare Function OpenProcess Lib "Kernel32" (ByVal DWDESIREDACCESS As Long, BYVALBINHERITHANDLE As Long, ByVal DWPROCESSID As Long) As Long
Private Declare Sub Sleep Lib "Kernel32" (ByVal DWMILLISECONDS As Long)
Public Declare Function GetExitCodeProcess Lib "Kernel32" (ByVal hProcess As Long, lpExitCode As Long) As Long  ' 指定されたプロセスの終了状態を取得する関数の宣言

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
'       AppActivate xTitleName
        cAppDupChk = False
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
  MsgBox "Error: " & Err.Number & ". " & Err.Description, , _
    "INIGetSettingString"
  Resume PROC_EXIT
  
End Function

Public Function cWriteIniValue(pSection As String, pKey As String, pData As String, _
                               pIniFileName As String) As Boolean
'************************************************************************
'*  関数名　　: Public Function cWriteIniValue() As Boolean
'*  版数　　　: 001
'*  機能概要　: INIﾌｧｲﾙの情報設定
'*  引数　　　: pSection        As String(IN)   ｾｸｼｮﾝ名,
'*  　　　　　: pKey            As String(IN)   ｷｰ名,
'*  　　　　　: pData           As String(IN)   設定値,
'*  　　　　　: pIniFileName    As String(IN)   INIﾌｧｲﾙ名(ﾌﾙﾊﾟｽ),
'*  戻り値　　: True(正常), False(異常)
'*  備考　　　:
'*  更新履歴　: 2000/09/12 Ver 001 版数を001とする  by 服部
'************************************************************************

    'ＩＮＩファイル書込ＡＰＩ
    cWriteIniValue = WritePrivateProfileString(pSection, pKey, pData, pIniFileName)

End Function

Public Function cGetIniValue(pName As String, pKey As String, Optional pDefault As String = " ") As String
'************************************************************************
'*  関数名　　: Public Function cGetIniValue() As String
'*  版数　　　: 005
'*  機能概要　: INIﾌｧｲﾙの情報取得
'*  引数　　　: pName As String(IN) ｾｸｼｮﾝ名　, pKey As String(IN) ｴﾝﾄﾘ名,
'*　　　　　　: Optional pDefault As String = " "(IN)
'*　　　　　　:  ｴﾝﾄﾘが見つからなかったとき返されるﾃﾞﾌｫﾙﾄ値
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 1999/06/14 Ver 001 版数を001とする  by 田代
'*  　　　　　: 1999/07/22 Ver 002 NULL制御
'*  　　　　　: 1999/07/31 Ver 003 取得文字数の制限を64から256に変更
'*  　　　　　: 2000/06/21 Ver 004 全角が2文字とカウントされるため、余計なごみを削除
'*  　　　　　: 2000/08/11 Ver 005 replace(left(xBuff, xStrLen), vbNullChar, "")→cLeftEx(xBuff, xStrLen)を使用
'************************************************************************
    Dim xBuff As String * 256
    Dim xStrLen As Long
 '   xStrLen = GetPrivateProfileString(pName, pKey, pDefault, xBuff, 256, gIniLongFileName)
    
    xStrLen = GetPrivateProfileString(pName, pKey, pDefault, xBuff, 256, CurDir & "\CONST.INI")

    If xStrLen <> 0 Then
        cGetIniValue = cLeftEx(xBuff, xStrLen)
    Else
        cGetIniValue = ""
    End If

End Function

Public Function cLenEx(pString As String) As Long
'************************************************************************
'*  関数名　　: Public Function cLenEx()
'*  版数　　　: 001
'*  機能概要　: 全角文字を2文字として文字数を取得
'*  引数　　　: pString As String(IN) 文字列
'*  戻り値　　: 文字数
'*  備考　　　:
'*  更新履歴　: 2000/07/30 Ver 001 新規作成 by 神谷
'************************************************************************
    'Unicodeからｼｽﾃﾑ既定の文字ｺｰﾄﾞに変換し、文字数を取得
    cLenEx = LenB(StrConv(pString, vbFromUnicode))

End Function

Public Function cLeftEx(pString As String, pLength As Long) As String
'************************************************************************
'*  関数名　　: Public Function cLeftEx()
'*  版数　　　: 001
'*  機能概要　: 全角文字を2文字として左から指定文字数分取得
'*  引数　　　: pString As String(IN)   文字列,
'*  　　　　　: pLength As Long(IN)     取得文字
'*  戻り値　　: 取得文字数分の文字列
'*  備考　　　:
'*  更新履歴　: 2000/07/30 Ver 001 新規作成 by 神谷
'************************************************************************
    'Unicodeからｼｽﾃﾑ既定の文字ｺｰﾄﾞに変換し、指定文字数分取得してUnicodeに戻す
    cLeftEx = StrConv(pString, vbFromUnicode)
    If LenB(cLeftEx) > pLength Then
        cLeftEx = StrConv(LeftB(cLeftEx, pLength + 1), vbUnicode)
        cLeftEx = Left$(cLeftEx, Len(cLeftEx) - 1)
    Else
        cLeftEx = pString
    End If

End Function

Public Function cRightEx(pString As String, pLength As Long) As String
'************************************************************************
'*  関数名　　: Public Function cRightEx()
'*  版数　　　: 001
'*  機能概要　: 全角文字を2文字として右から指定文字数分取得
'*  引数　　　: pString As String(IN)   文字列,
'*  　　　　　: pLength As Long(IN)     取得文字
'*  戻り値　　: 取得文字数分の文字列
'*  備考　　　:
'*  更新履歴　: 2000/07/30 Ver 001 新規作成 by 神谷
'************************************************************************
    'Unicodeからｼｽﾃﾑ既定の文字ｺｰﾄﾞに変換し、指定文字数分取得してUnicodeに戻す
    cRightEx = StrConv(pString, vbFromUnicode)
    If LenB(cRightEx) > pLength Then
        cRightEx = StrConv(RightB(cRightEx, pLength + 1), vbUnicode)
        cRightEx = Right$(cRightEx, Len(cRightEx) - 1)
    Else
        cRightEx = pString
    End If

End Function

Public Function cMidEx(pString As String, pStart As Long, pLength As Long) As String
'************************************************************************
'*  関数名　　: Public Function cMidEx()
'*  版数　　　: 001
'*  機能概要　: 全角文字を2文字として指定された位置から指定文字数分取得
'*  引数　　　: pString As String(IN)   文字列,
'*  　　　　　: pStart As Long(IN)      取得文字,
'*  　　　　　: pLength As Long(IN)     取得文字
'*  戻り値　　: 取得文字数分の文字列
'*  備考　　　:
'*  更新履歴　: 2000/08/04 Ver 001 新規作成 by 神谷
'************************************************************************
    Dim wStr As String
    
    'Unicodeからｼｽﾃﾑ既定の文字ｺｰﾄﾞに変換し、指定文字数分取得してUnicodeに戻す
    wStr = StrConv(pString, vbFromUnicode)
    If LenB(wStr) < pStart Then
        cMidEx = ""
    ElseIf pStart <> 1 Then
        wStr = StrConv(MidB(wStr, pStart - 1), vbUnicode)
        cMidEx = Right$(wStr, Len(wStr) - 1)
    Else
        cMidEx = pString
    End If
    
    wStr = StrConv(cMidEx, vbFromUnicode)
    If LenB(wStr) > pLength Then
        wStr = StrConv(LeftB(wStr, pLength + 1), vbUnicode)
        cMidEx = Left$(wStr, Len(wStr) - 1)
    End If
    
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

Public Function cQMsg(pMessage As String, Optional pDefault As Boolean = True) As Boolean
'************************************************************************
'*  関数名　　: Public Function cQMsg() As Boolean
'*  版数　　　: 001
'*  機能概要　: 確認ﾒｯｾｰｼﾞﾎﾞｯｸｽ出力
'*  引数　　　: pMessage As String(IN) 出力ﾒｯｾｰｼﾞ
'*  　　　　　: Optional pDefault As Boolean = True (IN) Defaltをどちらにするか？
'*  戻り値　　: True : はい , False : いいえ
'*  備考　　　:
'*  更新履歴　: 1999/06/14 Ver 001 版数を001とする  by 田代
'*  　　　　　: 2000/06/20 Ver 002 Defaultボタンを選べるよう改訂
'************************************************************************
    Dim DType As Integer

    DType = vbYesNo + vbQuestion + IIf(pDefault, vbDefaultButton1, vbDefaultButton2)
    
    Beep
    
    If (MsgBox(pMessage, DType, "確認") = vbYes) Then
        cQMsg = True
    Else
        cQMsg = False
    End If
    
End Function

Public Function cfGetArrayCount(pRecBuf() As String) As Long
'************************************************************************
'*  関数名　　: Public Function cfGetArrayCount() As Long
'*  版数　　　: 001
'*  機能概要　: cfAdoSel2Memにおいて、配列(pRecBuf())に格納したい行(2次元目の
'*  　　　　　: 添字)を求める
'*  引数　　　: pRecBuf() As String(IN)
'*  戻り値　　: 格納開始行(2次元目添字)
'*  備考　　　:
'*  更新履歴　: 2000/06/29 Ver 001 中島
'************************************************************************
    '要素数が0の配列はｴﾗｰﾄﾗｯﾌﾟさせる
    On Error GoTo ErrorHandler
    '戻り値 = 配列の2次元目MAX値+1 を設定
    cfGetArrayCount = UBound(pRecBuf, 2) + 1
    Exit Function
    
ErrorHandler:
    '配列にﾃﾞｰﾀがひとつも存在しないとき、戻り値 = 0を設定
    cfGetArrayCount = 0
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
    cSetTime = Format(Date, "YYYY\/MM\/DD") & " " & Format(Time, "HH:MM:SS")
    
End Function

Public Function cfRound2(xNum As Currency, xKeta As Integer) As Currency
'************************************************************************
'*  関数名　　: Public Function cfRound2() As Currency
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
       cfRound2 = Format(xNum * xTemp, "0") / xTemp
    Else
'整数部での四捨五入処理
       cfRound2 = Format(xNum / xTemp, "0") * xTemp
    End If
End Function

Public Function cfRoundUp(xNum As Currency, xKeta As Integer) As Currency
'************************************************************************
'*  関数名　　: Public Function cfRoundUp() As Currency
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
        cfRoundUp = xNum2 * -1
    Else
        cfRoundUp = xNum2
    End If
End Function

Public Function cfRoundDown(xNum As Currency, xKeta As Integer) As Currency
'************************************************************************
'*  関数名　　: Public Function cfRoundDown() As Currency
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
        cfRoundDown = xNum2 * -1
    Else
        cfRoundDown = xNum2
    End If
End Function

Public Function cfStrCount(xStr As String) As Integer
'************************************************************************
'*  関数名　　: Public Function cfStrCount() As Integer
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
        cfStrCount = 0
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
    cfStrCount = xResult
End Function
Public Function cfZenCnt(xStr As String) As Integer
'************************************************************************
'*  関数名　　: Public Function cfZenCnt() As Integer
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
        cfZenCnt = 0
        Exit Function
    End If
    
    xResult = 0
    For i = 1 To Len(xStr)
        If Asc(Mid(xStr, i, 1)) >= 0 And Asc(Mid(xStr, i, 1)) <= &HFF Then
        '半角文字
'            xResult = xResult + 1
        Else
        '全角文字
            xResult = xResult + 1
        End If
    Next
    cfZenCnt = xResult
End Function

Public Function cfStringChk(xStr As String) As Boolean
'************************************************************************
'*  関数名　　: Public Function cfStringChk() As Boolean
'*  版数　　　: 001
'*  機能概要　: 文字列チェック
'*  引数　　　: xStr As String : 対象文字列
'*  戻り値　　: 文字数
'*  備考　　　: SQL構文違反文字と全角文字は禁止
'*  更新履歴　: 2001/05/16 Ver 001 版数を001とする  by 志藤
'************************************************************************
Dim i As Integer
    
    If IsNull(xStr) Then
        cfStringChk = False
        Exit Function
    End If
    
    xStr = Trim(xStr)
    For i = 1 To Len(xStr)
        'SQL対応チェック(39=' 34=")
        If Mid(xStr, i, 1) = Chr(39) Or Mid(xStr, i, 1) = Chr(34) Then
            cfStringChk = False
            Exit Function
        End If
        
        If Asc(Mid(xStr, i, 1)) >= 0 And Asc(Mid(xStr, i, 1)) <= &HFF Then
        '半角文字

        Else
        '全角文字
            cfStringChk = False
            Exit Function
        End If
    Next
    cfStringChk = True
End Function

Public Sub csReturnSet(asCtlNm As Control, asKeyCode As Integer)
'************************************************************************
'*  関数名　　: Public Sub csReturnSet(asCtlNm As Control, asKeyCode As Integer)
'*  版数　　　: 001
'*  機能概要　: ｴﾝﾀｰｷｰ押下時のｾｯﾄﾌｫｰｶｽ
'*  引数　　　: asCtlNm As Control   : 対象コントロール
'*      　　　: asKeyCode As Integer : キーコード
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2001/06/13 Ver 001 版数を001とする  by 大谷
'************************************************************************
    
    If (asKeyCode = vbKeyReturn) Or (asKeyCode = vbKeySeparator) Then
        asCtlNm.SetFocus
    End If
    
End Sub


Public Sub csMajorKeyPress(pKeyAscii As Integer)
'************************************************************************
'*  関数名　　: Public Sub cMajorKeyPress()
'*  版数　　　: 001
'*  機能概要　: ビープ音制御
'*  引数　　　: pKeyAscii As Integer(IO) ｷｰｱｽｷｰ
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 1999/06/14 Ver 001 版数を001とする  by 田代
'************************************************************************
    Select Case pKeyAscii
    Case vbKeyReturn
        pKeyAscii = 0
    End Select
End Sub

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
        xStartDay = Format(xDate, "yyyy\/mm\/01")
        xEndDay = Format(DateAdd("d", -1, Format(DateAdd("m", 1, xDate), "yyyy\/mm\/01")), "yyyy\/mm\/dd")
    Else
        If xFlg = 0 Then
            xStartDay = Format(DateAdd("d", 1, Format(xDate, "yyyy\/mm") & "/" & Format(xShime, "00")), "yyyy\/mm\/dd")
            xEndDay = Format(DateAdd("m", 1, xDate), "yyyy\/mm") & "/" & Format(xShime, "00")
        Else
            xStartDay = Format(DateAdd("d", 1, Format(DateAdd("m", -1, xDate), "yyyy\/mm") & "/" & Format(xShime, "00")), "yyyy\/mm\/dd")
            xEndDay = Format(xDate, "yyyy\/mm") & "/" & Format(xShime, "00")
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
            xMonth = Format(xDate, "yyyy\/mm")
        Else
            xMonth = Format(DateAdd("m", -1, xDate), "yyyy\/mm")
        End If
    Else
        If CInt(Format(xDate, "d")) <= CInt(xShime) Then
            xMonth = Format(xDate, "yyyy\/mm")
        Else
            xMonth = Format(DateAdd("m", 1, xDate), "yyyy\/mm")
        End If
    End If
        
End Sub

Public Sub csNendo(xMonth As String, xKessan As Integer, xFlg As Integer, ByRef xNendo As Long)
'************************************************************************
'*  関数名　　: Public Sub csGetGetudo()
'*  版数　　　: 001
'*  機能概要　: 年度を返す
'*  引数　　　: xMonth:入力月度(yyyy/mm), xKessan:決算月
'*  戻り値　　: xNendo:年度
'*  備考　　　:
'*  更新履歴　: 2001/10/24 Ver 001 版数を001とする  by 山村
'************************************************************************
    If xKessan = 12 Then
        xNendo = CLng(Format(xMonth, "yyyy"))
    Else
        xNendo = CLng(Format(DateAdd("yyyy", xFlg, xMonth), "yyyy"))
        If CInt(Format(xMonth, "m")) <= CInt(xKessan) Then
            xNendo = xNendo - 1
        End If
    End If
    
End Sub

Public Sub csGetTodayDate(xNow As String, xKirikae As String, ByRef xToday As String)
'************************************************************************
'*  関数名　　: Public Sub csGetTodayDate()
'*  版数　　　: 001
'*  機能概要　: 本日度の日付を返す
'*  引数　　　: xNow:入力日付(yyyy/mm/dd hh:nn:ss), xKirikae:切替時間(nn:ss)
'*  戻り値　　: xToday:本日度(yyyy/mm/dd)
'*  備考　　　:
'*  更新履歴　: 2001/07/18 Ver 001 版数を001とする  by 山村
'************************************************************************
    '切替時間比較
    If Format(xNow, "hh:nn") >= xKirikae Then
        xToday = Format(xNow, "yyyy\/mm\/dd")
    Else
        xToday = Format(DateAdd("d", -1, xNow), "yyyy\/mm\/dd")
    End If
End Sub

Public Function cfGetWeekCd(xDate As String, xWeekFirst As Integer, xWeekDay As String, _
                            xKessan As String, xYFlg As Integer, xMFlg As Integer) As Currency
'************************************************************************
'*  関数名　　: cfGetWeekCd()
'*  版数　　　: 001
'*  機能概要　: 週CDを返す
'*  引数　　　: xDate:対象日付(yyyy/mm/dd)
'*  引数　　　: xWeekFist:週初曜日, xWeedDay:週初日(mm/dd)
'*  引数　　　: xKessan:決算月&決算日(mm/dd), xYFlg:年度ﾌﾗｸﾞ, xMFlg:月度ﾌﾗｸﾞ
'*  戻り値　　: 週CD(yyyy99)
'*  備考　　　:
'*  更新履歴　: 2001/10/24 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xFirstDay As String
Dim xEndDay As String
Dim xTempDay As String
Dim xTempWeekDay As String
Dim xYoubi As Integer
Dim xIdx As Integer
Dim xCnt As Integer
Dim xMonth As String
Dim xNendo As Long
Dim xSpan As Integer

    xTempWeekDay = DateAdd("yyyy", 1, Format(xDate, "yyyy") & "/" & xWeekDay)
    xYoubi = CInt(Format(xTempWeekDay, "w"))                        '週初日の曜日を取得
    xCnt = IIf(xYoubi - xWeekFirst < 0, xYoubi - xWeekFirst + 7, xYoubi - xWeekFirst)
    xTempDay = Format(DateAdd("d", -xCnt, xTempWeekDay), "yyyy\/mm\/dd")

    If xTempDay > xDate Then
        xTempWeekDay = Format(xDate, "yyyy") & "/" & xWeekDay
        xYoubi = CInt(Format(xTempWeekDay, "w"))                        '週初日の曜日を取得
        xCnt = IIf(xYoubi - xWeekFirst < 0, xYoubi - xWeekFirst + 7, xYoubi - xWeekFirst)
        xTempDay = Format(DateAdd("d", -xCnt, xTempWeekDay), "yyyy\/mm\/dd")
        
        If xTempDay <= xDate Then
            xFirstDay = xTempDay
        Else
            xTempWeekDay = DateAdd("yyyy", -1, Format(xDate, "yyyy") & "/" & xWeekDay)
            xYoubi = CInt(Format(xTempWeekDay, "w"))                        '週初日の曜日を取得
            xCnt = IIf(xYoubi - xWeekFirst < 0, xYoubi - xWeekFirst + 7, xYoubi - xWeekFirst)
            xFirstDay = Format(DateAdd("d", -xCnt, xTempWeekDay), "yyyy\/mm\/dd")
        End If
    Else
        xFirstDay = xTempDay
    End If
    
    Call csGetGetudo(xTempWeekDay, CInt(Right(xKessan, 2)), xMFlg, xMonth)   '月度取得
    Call csNendo(xMonth, CInt(Left(xKessan, 2)), xYFlg, xNendo)             '年度取得
       
    xSpan = DateDiff("w", xFirstDay, xDate) + 1        '日付の間隔を取得

    cfGetWeekCd = CCur(CStr(xNendo) & CStr(Format(xSpan, "00")))
End Function

Public Function cDeleteAllFolderFile(xPath As String) As Boolean
'************************************************************************
'*  関数名　　: Public Function cDeleteAllFolderFile() As Boolean
'*  版数　　　: 001
'*  機能概要　: 指定パス以下のフォルダ及びファイルを全て削除
'*  引数　　　: xPath As String:削除対象パス
'*  戻り値　　: True:成功, False:失敗
'*  備考　　　:
'*  更新履歴　: 2001/11/15 Ver 001 版数を001とする  by 志藤
'************************************************************************
Dim xPathFolder As String
Dim xFolderTbl() As String
Dim xEndFlg  As String
Dim xDummy As String
Dim xChkFlg As Boolean
Dim xCnt As Integer
Dim i As Integer

    cDeleteAllFolderFile = False
   xCnt = -1
    
    If Right(xPath, 1) <> "\" Then
        xPath = xPath & "\"
    End If
    
    xPathFolder = Dir(xPath, vbDirectory)
    Do While xPathFolder <> ""
        If xPathFolder <> "." And xPathFolder <> ".." Then
            If (GetAttr(xPath & xPathFolder) And vbDirectory) = vbDirectory Then
                'すでに登録されているパスは対象外とする(Dir関数再利用のためのダミー処理を行っているため確認が必要)
                xChkFlg = False
                For i = 0 To xCnt
                    If xPath & xPathFolder = xFolderTbl(i) Then
                        xChkFlg = True
                    End If
                Next
                If xChkFlg = False Then
                    If Dir(xPath & xPathFolder & "\*") <> "" Then
                        Kill xPath & xPathFolder & "\*"
                    End If
                    Call cDeleteAllFolderFile(xPath & xPathFolder & "\")
                    xDummy = Dir(xPath, vbDirectory)       'Dir関数再利用のためのダミー処理
                    xCnt = xCnt + 1
                    ReDim Preserve xFolderTbl(xCnt)
                    xFolderTbl(xCnt) = xPath & xPathFolder
                End If
            End If
        End If
        xPathFolder = Dir
    Loop
    If xCnt <> -1 Then
        For i = 0 To xCnt
            RmDir xFolderTbl(i)
        Next
    End If
    
    cDeleteAllFolderFile = True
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
    xSysDate = Format(Now, "yyyy\/mm\/dd hh:nn:ss")
    If pMsg = "処理開始" Then
        xMsg = Chr(13) & Chr(10)
    End If
    xMsg = xMsg & "発生時間：" & xSysDate & "　処理関数：" & xFunc & "処理内容：" & pMsg & Chr(13) & Chr(10)
    
    If gLogPutPath = "" Then
    'ｴﾗｰﾛｸﾞﾊﾟｽ
        gLogPutPath = Trim(INIGetSettingString("ERRORLOG", "PATH", CurDir & "\CONST.INI"))
    End If

    If gLogPutPath <> "" Then
        'ﾛｸﾞ出力
        xFreefile = FreeFile
        xFileName = gLogPutPath & pLogNm & ".txt"
        Open xFileName For Binary Access Write As xFreefile
        xFilelength = LOF(xFreefile)
        Put xFreefile, xFilelength + 1, xMsg
        Close xFreefile
    End If
    
Exit Sub

Err_Proc:
    On Error GoTo 0 'ｴﾗｰを初期化
End Sub

Public Sub csPutErrLog(ByVal pFunc As String, ByVal pMsg As String)
'************************************************************************
'*  関数名　　: csPutLog
'*  版数　　　: 001
'*  機能概要　: ｴﾗｰﾛｸﾞ出力(log)
'*  引数　　　: pFunc:関数名 , pMsg:ｴﾗｰﾒｯｾｰｼﾞ, pLogNm:LOGﾌｧｲﾙ名称(拡張子不要), pFlg:Log吐出しﾌﾗｸﾞ (1:吐出)
'*  戻り値　　:
'*  備考　　　: ﾛｸﾞの吐出し(pFlgにより吐出し制御)
'*  更新履歴　: 2006/11/20 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xFileName As String
Dim xFreefile As Integer
Dim xFilelength As Long
Dim xMsg As String
Dim xFunc As String * 20
Dim xSysDate As String

    On Error GoTo Err_Proc
        
    xFunc = pFunc
    xMsg = ""
    xSysDate = Format(Now, "yyyy\/mm\/dd hh:nn:ss")
    If pMsg = "処理開始" Then
        Call csLogFileControl("LocaErrLog.log")
        xMsg = Chr(13) & Chr(10)
    End If
    xMsg = xMsg & "PROG:" & App.EXEName & " 発生時間：" & xSysDate & "　処理関数：" & xFunc & "処理内容：" & pMsg & Chr(13) & Chr(10)
    
    'ﾛｸﾞ出力
    xFreefile = FreeFile
    xFileName = CurDir & "\LocaErrLog.log"
    Open xFileName For Binary Access Write As xFreefile
    xFilelength = LOF(xFreefile)
    Put xFreefile, xFilelength + 1, xMsg
    Close xFreefile
    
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
    xLogDir = CurDir & "\ErrLog\"
    
    'ﾌｫﾙﾀﾞ存在ﾁｪｯｸ無ければ生成
    If Dir(xLogDir, vbDirectory) = "" Then
        Call MkDir(xLogDir)
    End If
    
    If Dir(CurDir & "\" & pLogFileNm) <> "" Then
        'ログファイルのサイズが1MBを超えている場合はバックアップ作成
        If FileLen(CurDir & "\" & pLogFileNm) > 1024 Then
            ' 最新のログファイルをバックアップディレクトリに移動
            Name CurDir & "\" & pLogFileNm As xLogDir & "\" & Format(Now, "yyyymmddhhnn") & ".log"
        End If
    End If
    Call csExecDeleteFiles(xLogDir, 14)

Exit Sub

Err_Proc:
    On Error GoTo 0 'ｴﾗｰを初期化
    
End Sub

Private Sub csExecDeleteFiles(ByVal pTargetPath As String, ByVal pDay As Long)
'************************************************************************
'*  関数名      : Sub asExecDeleteFiles()
'*  版数        : 001
'*  機能概要    : 削除対象パス毎の削除処理
'*  引数        : pTargetPath:削除対象パス
'*              : pDay:ファイル保持日数
'*  戻り値      : なし
'*  備考        :
'*  更新履歴    : 2006/10/19 Ver 6.10.19 新規作成 by T.Yoshimura
'************************************************************************
Dim xFileName       As String
Dim xTimestamp      As Date
Dim xIdx            As Integer
Dim xFolder         As Variant
Dim xFiles          As Variant
Dim xFile           As Variant
Dim xFilePath       As String
Dim xFso            As Variant  'ファイルシステムオブジェクト
    
Const FILEATTR_READONLY = 1
Const FILEATTR_HIDDEN = 2
Const FILEATTR_DIRECTORY = 16
    
    'フォルダ取得
    Set xFso = CreateObject("Scripting.FileSystemObject")
    Set xFolder = xFso.GetFolder(pTargetPath)
    
    'ファイル取得
    Set xFiles = xFolder.Files
    For Each xFile In xFiles
        If xFile.Attributes And FILEATTR_DIRECTORY Then
            'ディレクトリは対象外
        Else
            xFileName = xFile.Name
            '保持日数チェック
            xTimestamp = xFile.DateLastModified
            If DateDiff("d", xTimestamp, Now) >= pDay Then
                '保持期限切れファイルを削除
                If xFile.Attributes And FILEATTR_READONLY Then
                    '読み取り専用属性解除
                    xFile.Attributes = xFile.Attributes - FILEATTR_READONLY
                End If
                If xFile.Attributes And FILEATTR_HIDDEN Then
                    '隠しファイル解除
                    xFile.Attributes = xFile.Attributes - FILEATTR_HIDDEN
                End If
                On Error Resume Next
                xFilePath = xFile.Path
                xFile.Delete True
                On Error GoTo 0
            End If
        End If
    Next
    
End Sub

