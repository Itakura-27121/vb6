Attribute VB_Name = "modGA"
Public Function cfTimeCalculate(xFromTime As String, xToTime As String, _
                             Optional xFlg As Integer = 24) As Currency
'************************************************************************
'*  関数名　　: cfTimeCalculate()
'*  版数　　　: 001
'*  機能概要　: 時間の計算
'*  引数　　　: xFromTime：開始時間(99:99 or yyyy/mm/dd hh:nn:ss)
'*           : xToTime：終了時間(99:99 or yyyy/mm/dd hh:nn:ss)
'*           : xFlg：開始=終了の場合時間を24or0とするか(初期値24)
'*  戻り値　　: 時間
'*  備考　　　:
'*  更新履歴　: 2001/08/30 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xTempTime As Currency

    If Trim(xFromTime) = "" Or Trim(xToTime) = "" Then
        cfTimeCalculate = 0
        Exit Function
    End If
    
    xTempTime = DateDiff("n", xFromTime, xToTime)
    If xToTime <= xFromTime And Len(xFromTime) = 5 And xFlg = 24 Then
        xTempTime = 1440 + xTempTime
    End If
    cfTimeCalculate = xTempTime / 60

End Function

Public Function cfRoundTime(apstrTime As String, apstrRnd As Integer, apintFlg As Integer, _
                             Optional xStart As String = "", Optional xKirikae As String = "") As String
'************************************************************************
'*  関数名　　: Public Sub csRoundTime()
'*  版数　　　: 001
'*  機能概要　: 時間丸め
'*  引数　　　: apstrTime:丸める時間(hh:mm), apstrRnd:丸め単位,
'*           : apintFlg:丸め方向 (0:切上, 1:切捨), xStart:開始時間, xKirikae:切替時間
'*  戻り値　　: 丸めた時間(hh:mm)
'*  備考　　　: xStartは未使用(2001/07/18現在)
'*  更新履歴　: 2001/07/18 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xHour As Integer
Dim xMin As Integer
Dim xIdx As Integer
Dim xCounter As Integer
Dim xTemp As String
Dim xStartTemp As Integer

    '入力無の場合は丸めない
    If apstrTime = "" Then
        cfRoundTime = ""
        Exit Function
    End If
     
    xTemp = Format(apstrTime, "hh:nn")

    xHour = CInt(Format(apstrTime, "hh"))
    xMin = CInt(Format(apstrTime, "nn"))

    '丸め
    For xIdx = 0 To (60 / apstrRnd) - 1
        If xMin > xIdx * apstrRnd And xMin < xIdx * apstrRnd + apstrRnd Then
            If apintFlg = 0 Then
                xMin = xIdx * apstrRnd + apstrRnd
            Else
                xMin = xIdx * apstrRnd
            End If
            Exit For
        End If
    Next
    If xMin >= 60 Then
        xMin = 0
        xHour = xHour + 1
        If xHour >= 24 Then
            xHour = xHour - 24
        End If
    End If
    
    cfRoundTime = Format(xHour, "00") & ":" & Format(xMin, "00")    '戻り値セット
End Function

Public Sub cfSetTimeTbl(xFromTime As String, xToTime As String, _
                        xTimeTbl() As Integer, xMode As Integer, Optional xRow As Integer = 0, _
                        Optional xDakokuFrom As String = "", Optional xDakokuTo As String = "")
'************************************************************************
'*  関数名　　: Public Sub cfSetTimeTbl()
'*  版数　　　: 001
'*  機能概要　: ﾀｲﾑﾃｰﾌﾞﾙ作成
'*  引数　　　: 時間帯A xFromTime～xToTime,xTimeTbl:ﾀｲﾑﾃｰﾌﾞﾙ,xMode:時間帯ﾓｰﾄﾞ
'*  戻り値　　:
'*  備考　　　:
'*  更新履歴　: 2001/07/23 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xIdx As Integer
Dim xIdx2 As Integer
Dim xTimeSpn As Integer
Dim xTempTime As String

    'ﾀｲﾑﾃｰﾌﾞﾙｸﾘｱ(xMode=99)
    If xMode = 99 Then
        For xIdx = 0 To UBound(xTimeTbl, 1)
            For xIdx2 = 0 To UBound(xTimeTbl, 2)
                xTimeTbl(xIdx, xIdx2) = 0
            Next
        Next
        Exit Sub
    End If
       
    If xDakokuFrom <> "" And xDakokuTo <> "" Then
        If xFromTime >= xToTime And DateDiff("d", xDakokuFrom, xDakokuTo) = 0 Then Exit Sub
    End If
    If Trim(xFromTime) = "" Then Exit Sub
    If xMode >= 0 And (Trim(xFromTime) = "" Or Trim(xToTime) = "") Then Exit Sub
    xTimeSpn = 60 / ((UBound(xTimeTbl, 1) + 1) / 24)
    xTempTime = "00:00"
    For xIdx = 0 To UBound(xTimeTbl, 1)
        '開始時刻・終了時刻大小判定
        If xFromTime < xToTime Then
            If xTempTime >= Format(xFromTime, "hh:nn") And xTempTime < Format(xToTime, "hh:nn") Then
                xTimeTbl(xIdx, xRow) = Abs(xMode)
            End If
        Else
            If xTempTime >= Format(xFromTime, "hh:nn") Or xTempTime < Format(xToTime, "hh:nn") Then
                xTimeTbl(xIdx, xRow) = Abs(xMode)
            End If
        End If
        xTempTime = Format(DateAdd("n", xTimeSpn, xTempTime), "hh:nn")
    Next
    
End Sub

Public Function cfGetJikan(xMode As Integer, xaryTimeTbl() As Integer, _
                           Optional xTankaMode As Integer = 0, _
                           Optional xFromTime As String = "", Optional xToTime As String = "") As Currency
'************************************************************************
'*  関数名　　: Private Function cfGetJikan()
'*  版数　　　: 001
'*  機能概要　: 時間帯別時間取得
'*  引数　　　: xMode(1:出勤,2:休憩1etc), xaryTable():ﾀｲﾑﾃｰﾌﾞﾙ,
'*  引数　　　: xTankaMode(1:単価1時間etc), xFromTime～xToTime:期間
'*  戻り値　　:
'*  備考　　　: xMode,xTankaModeは自定義
'*  更新履歴　: 2001/07/23 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xTimeSpn As Integer
Dim xIdx As Integer
Dim xFromIdx As Integer
Dim xToIdx As Integer
Dim xTempTime As Integer

    xTimeSpn = 60 / ((UBound(xaryTimeTbl, 1) + 1) / 24)
    xTempTime = 0
    If xFromTime = "" Then
        xFromIdx = 0
    End If
    If xFromTime = "" Then
        xToIdx = UBound(xaryTimeTbl, 1)
    End If
      
    For xIdx = xFromIdx To xToIdx
        If xMode = CON_OUEN Then
            If xaryTimeTbl(xIdx, CON_REST1) = 0 And xaryTimeTbl(xIdx, CON_REST2) = 0 And xaryTimeTbl(xIdx, CON_REST3) = 0 _
               And (xTankaMode = xaryTimeTbl(xIdx, CON_TANKA) Or xTankaMode = 0) Then
                xTempTime = xTempTime + xaryTimeTbl(xIdx, xMode)
            End If
        Else
            xTempTime = xTempTime + xaryTimeTbl(xIdx, xMode)
        End If
    Next
    cfGetJikan = xTempTime * xTimeSpn / 60
    
End Function


