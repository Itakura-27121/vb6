Attribute VB_Name = "cTime"
Option Explicit
Option Base 0

'************************************************************************
'   プログラム名 ：共通関数（時間関連)
'************************************************************************
Public agstrTimeTable() As String   'TEST用

Public agintUpFlg  As Integer               '単価UP適用区分
Public agintTokutei As Integer              '特定単価適用
Public agcurNikkyu As Currency              ' 日給

Private Const CON_TANKA As Integer = 0
Private Const CON_KINMU As Integer = 1
Private Const CON_REST1 As Integer = 2
Private Const CON_REST2 As Integer = 3
Private Const CON_REST3 As Integer = 4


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

Public Function cfRoundTime(apstrTime As String, apstrRnd As Integer, apintFlg As Integer, Optional ByVal pMsg As Boolean = True) As String
'************************************************************************
'*  関数名　　: Public Sub csRoundTime()
'*  版数　　　: 001
'*  機能概要　: 時間丸め
'*  引数　　　: apstrTime:丸める時間(hh:mm), apstrRnd:丸め単位,
'*           : apintFlg:丸め方向 (0:切上, 1:切捨)
'*  戻り値　　: 丸めた時間(hh:mm)
'*  備考　　　:
'*  更新履歴　: 2001/07/18 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xHour As Integer
Dim xMin As Integer
Dim xIdx As Integer
Dim xCounter As Integer
Dim xTemp As String
Dim xStartTemp As Integer

    apstrTime = Trim(apstrTime)
    If Left(apstrTime, 1) = ":" Then
        apstrTime = "0" & apstrTime
    End If
    If Right(apstrTime, 1) = ":" Then
        apstrTime = apstrTime & "0"
    End If
    
    xIdx = InStr(1, apstrTime, ":")
    If xIdx <> 0 Then
        apstrTime = Left(apstrTime, xIdx - 1) & ":" & Right(apstrTime, Len(apstrTime) - xIdx)
    Else
        Select Case Len(apstrTime)
        Case 0
        '入力無の場合は丸めない
            cfRoundTime = ""
            Exit Function
        Case 1, 2
            apstrTime = apstrTime & ":00"
        Case 3
            apstrTime = "0" & Left(apstrTime, 1) & ":" & Right(apstrTime, 2)
        Case 4
            apstrTime = Left(apstrTime, 2) & ":" & Right(apstrTime, 2)
        Case 5
            cfRoundTime = ""
            If pMsg Then
                cEMsg ("正しい時間を入力してください")
            End If
            Exit Function
        End Select
    End If
    
    On Error GoTo Err_Proc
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
EXIT_FUNCTION:
    Exit Function
    
Err_Proc:
    If pMsg Then
        cEMsg ("正しい時間を入力してください")
    Else
    End If
    cfRoundTime = ""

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
'        For xIdx = 0 To UBound(xTimeTbl, 1)
'            For xIdx2 = 0 To UBound(xTimeTbl, 2)
'                xTimeTbl(xIdx, xIdx2) = 0
'            Next
'        Next
        Erase xTimeTbl
        Exit Sub
    End If
       
    If xDakokuFrom <> "" And xDakokuTo <> "" Then
        If xRow = 1 And xFromTime >= xToTime And DateDiff("d", xDakokuFrom, xDakokuTo) = 0 Then Exit Sub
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
        If xMode = CON_KINMU Then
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

Public Sub csSetTbl_Tbl(xSetData() As String, xTimeTbl() As Long, xRow As Integer, xFlg As Integer)
'************************************************************************
'*  関数名　　: csSetTbl_Tbl()
'*  版数　　　: 001
'*  機能概要　: ﾀｲﾑﾃｰﾌﾞﾙ作成
'*  引数　　　: xSetData:ﾀｲﾑﾃｰﾌﾞﾙにｾｯﾄするﾃﾞｰﾀ (1列目:ﾀｲﾑﾃｰﾌﾞﾙの列, 2列目:ﾃﾞｰﾀ)
'*           : xTimeTbl:ﾀｲﾑﾃｰﾌﾞﾙ, xRow ｾｯﾄする行, xFlg:分析時間単位(0:60分 1:30分 2:15分)
'*  戻り値　　:
'*  備考　　　:
'*  更新履歴　: 2002/01/09 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xIdx As Integer     'ﾙｰﾌﾟｶｳﾝﾀ
Dim xIdx2 As Integer    'ﾙｰﾌﾟｶｳﾝﾀ
Dim xLoop As Integer    'ﾙｰﾌﾟ回数
   
    xLoop = 4 - xFlg * 2    'ﾙｰﾌﾟ回数のｾｯﾄ
    
    For xIdx = 0 To UBound(xSetData, 2)
        xIdx2 = 1
        Do Until xIdx2 > xLoop
            'ﾀｲﾑﾃｰﾌﾞﾙｾｯﾄ
            xTimeTbl(CInt(xSetData(0, xIdx)) + xIdx2 - 1, xRow) = xSetData(1, xIdx)
            xIdx2 = xIdx2 + 1
        Loop
    Next
    
End Sub

Public Sub csSetTbl_Tbl2(xSetData() As String, xTimeTbl() As Currency, xRow As Integer, xFlg As Integer)
'************************************************************************
'*  関数名　　: csSetTbl_Tbl2()
'*  版数　　　: 001
'*  機能概要　: ﾀｲﾑﾃｰﾌﾞﾙ作成
'*  引数　　　: xSetData:ﾀｲﾑﾃｰﾌﾞﾙにｾｯﾄするﾃﾞｰﾀ (1列目:ﾀｲﾑﾃｰﾌﾞﾙの列, 2列目:ﾃﾞｰﾀ)
'*           : xTimeTbl:ﾀｲﾑﾃｰﾌﾞﾙ, xRow ｾｯﾄする行, xFlg:分析時間単位(0:60分 1:30分 2:15分)
'*  戻り値　　:
'*  備考　　　: タイムテーブル配列をLong型からCurrency型に変更したバージョン
'*            : 小数桁の金額に対応
'*  更新履歴　: 2007/03/02 Rev7.3.2 版数を001とする  by 安倍
'************************************************************************
Dim xIdx As Integer     'ﾙｰﾌﾟｶｳﾝﾀ
Dim xIdx2 As Integer    'ﾙｰﾌﾟｶｳﾝﾀ
Dim xLoop As Integer    'ﾙｰﾌﾟ回数
   
    xLoop = 4 - xFlg * 2    'ﾙｰﾌﾟ回数のｾｯﾄ
    
    For xIdx = 0 To UBound(xSetData, 2)
        xIdx2 = 1
        Do Until xIdx2 > xLoop
            'ﾀｲﾑﾃｰﾌﾞﾙｾｯﾄ
            xTimeTbl(CInt(xSetData(0, xIdx)) + xIdx2 - 1, xRow) = xSetData(1, xIdx)
            xIdx2 = xIdx2 + 1
        Loop
    Next
    
End Sub

Public Sub csSetData_Tbl(xColFrom As Integer, xColTo As Integer, xData As String, _
                         xTimeTbl() As Long, xRow As Integer, xFlg As Integer)
'************************************************************************
'*  関数名　　: csSetData_Tbl()
'*  版数　　　: 001
'*  機能概要　: ﾀｲﾑﾃｰﾌﾞﾙ作成
'*  引数　　　: xColFrom:ﾀｲﾑﾃｰﾌﾞﾙにｾｯﾄする開始列 xColTo:ﾀｲﾑﾃｰﾌﾞﾙにｾｯﾄする終了列
'*           : xData:ｾｯﾄするﾃﾞｰﾀ
'*           : xTimeTbl:ﾀｲﾑﾃｰﾌﾞﾙ, xRow ｾｯﾄする行, xFlg:分析時間単位(0:60分 1:30分 2:15分)
'*  戻り値　　:
'*  備考　　　:
'*  更新履歴　: 2002/01/09 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xIdx As Integer     'ﾙｰﾌﾟｶｳﾝﾀ
Dim xIdx2 As Integer    'ﾙｰﾌﾟｶｳﾝﾀ
Dim xLoop As Integer    'ﾙｰﾌﾟ回数
   
    xLoop = 4 - xFlg * 2    'ﾙｰﾌﾟ回数のｾｯﾄ
    
    If xColFrom >= xColTo Then
        For xIdx = 0 To xColTo - 1
            xIdx2 = 1
            Do Until xIdx2 > xLoop
                'ﾀｲﾑﾃｰﾌﾞﾙｾｯﾄ
                xTimeTbl(xIdx, xRow) = xData
                xIdx2 = xIdx2 + 1
            Loop
        Next
        For xIdx = xColFrom To 95
            xIdx2 = 1
            Do Until xIdx2 > xLoop
                'ﾀｲﾑﾃｰﾌﾞﾙｾｯﾄ
                xTimeTbl(xIdx, xRow) = xData
                xIdx2 = xIdx2 + 1
            Loop
        Next
    Else
        For xIdx = xColFrom To xColTo - 1
            xIdx2 = 1
            Do Until xIdx2 > xLoop
                'ﾀｲﾑﾃｰﾌﾞﾙｾｯﾄ
                xTimeTbl(xIdx, xRow) = xData
                xIdx2 = xIdx2 + 1
            Loop
        Next
    End If
End Sub

Public Sub csSetData_Tbl2(xColFrom As Integer, xColTo As Integer, xData As String, _
                         xTimeTbl() As Currency, xRow As Integer, xFlg As Integer)
'************************************************************************
'*  関数名　　: csSetData_Tbl2()
'*  版数　　　: 001
'*  機能概要　: ﾀｲﾑﾃｰﾌﾞﾙ作成
'*  引数　　　: xColFrom:ﾀｲﾑﾃｰﾌﾞﾙにｾｯﾄする開始列 xColTo:ﾀｲﾑﾃｰﾌﾞﾙにｾｯﾄする終了列
'*           : xData:ｾｯﾄするﾃﾞｰﾀ
'*           : xTimeTbl:ﾀｲﾑﾃｰﾌﾞﾙ, xRow ｾｯﾄする行, xFlg:分析時間単位(0:60分 1:30分 2:15分)
'*  戻り値　　:
'*  備考　　　: タイムテーブル配列をLong型からCurrency型に変更したバージョン
'*            : 小数桁の金額に対応
'*  更新履歴　: 2007/03/02 Rev7.3.2  版数を001とする  by 安倍
'************************************************************************
Dim xIdx As Integer     'ﾙｰﾌﾟｶｳﾝﾀ
Dim xIdx2 As Integer    'ﾙｰﾌﾟｶｳﾝﾀ
Dim xLoop As Integer    'ﾙｰﾌﾟ回数
   
    xLoop = 4 - xFlg * 2    'ﾙｰﾌﾟ回数のｾｯﾄ
    
    If xColFrom >= xColTo Then
        For xIdx = 0 To xColTo - 1
            xIdx2 = 1
            Do Until xIdx2 > xLoop
                'ﾀｲﾑﾃｰﾌﾞﾙｾｯﾄ
                xTimeTbl(xIdx, xRow) = xData
                xIdx2 = xIdx2 + 1
            Loop
        Next
        For xIdx = xColFrom To 95
            xIdx2 = 1
            Do Until xIdx2 > xLoop
                'ﾀｲﾑﾃｰﾌﾞﾙｾｯﾄ
                xTimeTbl(xIdx, xRow) = xData
                xIdx2 = xIdx2 + 1
            Loop
        Next
    Else
        For xIdx = xColFrom To xColTo - 1
            xIdx2 = 1
            Do Until xIdx2 > xLoop
                'ﾀｲﾑﾃｰﾌﾞﾙｾｯﾄ
                xTimeTbl(xIdx, xRow) = xData
                xIdx2 = xIdx2 + 1
            Loop
        Next
    End If
End Sub

'+++ 人件費取得用 土谷 Strat +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function cfGet_Jinkenhi(aparyTime() As String, aparyTanka() As Currency, aparyUp() As Variant, Marume As Integer, KinHasu As Integer _
                            , ByRef Jinkenhi As Currency, ByRef Zangyo As Currency, ByRef WorkTime() As Currency, ByRef RestTime() As Currency, aparyBaseUp() As Currency) As Integer
'************************************************************************
'*  関数名　　: cfGet_Jinkenhi()
'*  版数　　　: 001
'*  機能概要　: 人件費取得
'*  引数　　　: aparyTime(7):(0,1)出退時間と(2～7)休憩時間,KinHasu:端数処理
'*            : aparyTanka:(0)(新)基本単価,(1)(新)単価1,(2)(新)単価2,(3)(新)単価1,(4)(新)単価4,(5)基本勤務時間X
'*            : aparyUp(15):(1,4,7,10)単価1～4UP開始時間,(2,5,8,11)単価1～4UP設定,(3,6,9,12)単価1～4UP設定区分
'*            :             ,(0)適用区分,(12)残業UP設定,(13)残業UP設定区分,(14)特殊日付From,(15)特殊日付To
'*            : Jinkenhi:人件費,Zangyo:残業,WorkTime:勤務時間
'*  戻り値　　:
'*  備考　　　:
'*  更新履歴　: 2005/03/14 Ver 001 版数を001とする  by 土谷
'************************************************************************

Dim apstrtan(3) As String           '単価時間
'Dim RestTime(4) As Currency
Dim StartTime As String
Dim EndTime As String
Dim wIndex As Integer               '時間帯を調べる
Dim i As Integer                    'Index
Dim j As Integer                    'Index
Dim idx As Integer
Dim TankaIdx(3) As Integer
Dim Jitudo As Currency              '実働時間

    '***    ｴﾗｰ処理ﾙｰﾁﾝ(ErrorHandler)を有効にする  ***
    
    On Error GoTo ErrorHandler
    
    cfGet_Jinkenhi = SQL_NG
    
    apstrtan(0) = aparyUp(1)            '単価1開始時間
    apstrtan(1) = aparyUp(4)            '単価2開始時間
    apstrtan(2) = aparyUp(7)            '単価3開始時間
    apstrtan(3) = aparyUp(10)           '単価4開始時間

    
    '単価開始時間の早い順を取得する
    idx = 0
    For i = 3 To 0 Step -1
        For j = 3 To 0 Step -1
            If i <> j And ((apstrtan(i) > apstrtan(j) And apstrtan(j) <> "") Or (Trim(apstrtan(i)) = "" And Trim(apstrtan(j)) <> "") Or (Trim(apstrtan(i)) = "" And Trim(apstrtan(j)) = "" And i > j)) Then
                idx = idx + 1
            End If
        Next j
        TankaIdx(idx) = i
        idx = 0
    Next i

    Erase WorkTime()
    Erase RestTime()
    
    '勤務時間の取得
    If Trim(apstrtan(TankaIdx(0))) = "" Then          '単価1開始時間のデータがなければ単価は基本単価
        If aparyTime(0) <= aparyTime(1) Then
            WorkTime(TankaIdx(0)) = WorkTime(TankaIdx(0)) _
                        + ((CCur(CDate(CStr(Date) & " " & aparyTime(1)) - CDate(CStr(Date) & " " & aparyTime(0))) * 1440) \ 60) _
                        + ((CCur((CDate(CStr(Date) & " " & aparyTime(1)) - CDate(CStr(Date) & " " & aparyTime(0))) * 1440) Mod 60) / 60)
        Else    '日をまたいだ時
            WorkTime(TankaIdx(0)) = WorkTime(TankaIdx(0)) _
                        + ((CCur(CDate(CStr(Date) & " " & aparyTime(1)) - CDate(CStr(DateAdd("d", -1, Date)) & " " & aparyTime(0))) * 1440) \ 60) _
                        + ((CCur((CDate(CStr(Date) & " " & aparyTime(1)) - CDate(CStr(DateAdd("d", -1, Date)) & " " & aparyTime(0))) * 1440) Mod 60) / 60)
        End If
        '四捨五入
        If WorkTime(TankaIdx(0)) <> 0 Then
            WorkTime(TankaIdx(0)) = fRound2(WorkTime(TankaIdx(0)), 4)
        End If
    Else
        If Trim(apstrtan(TankaIdx(1))) = "" Then      '単価2開始時間のデータがなければ単価は単価1
            If aparyTime(0) <= aparyTime(1) Then
                WorkTime(TankaIdx(1)) = WorkTime(TankaIdx(1)) _
                            + ((CCur(CDate(CStr(Date) & " " & aparyTime(1)) - CDate(CStr(Date) & " " & aparyTime(0))) * 1440) \ 60) _
                            + ((CCur((CDate(CStr(Date) & " " & aparyTime(1)) - CDate(CStr(Date) & " " & aparyTime(0))) * 1440) Mod 60) / 60)
            Else    '日をまたいだ時
                WorkTime(TankaIdx(1)) = WorkTime(TankaIdx(1)) _
                            + ((CCur(CDate(CStr(Date) & " " & aparyTime(1)) - CDate(CStr(DateAdd("d", -1, Date)) & " " & aparyTime(0))) * 1440) \ 60) _
                            + ((CCur((CDate(CStr(Date) & " " & aparyTime(1)) - CDate(CStr(DateAdd("d", -1, Date)) & " " & aparyTime(0))) * 1440) Mod 60) / 60)
            End If
            '四捨五入
            If WorkTime(TankaIdx(1)) <> 0 Then
                WorkTime(TankaIdx(1)) = fRound2(WorkTime(TankaIdx(1)), 4)
            End If
        Else
            
            StartTime = aparyTime(0)
            EndTime = ""
            Do Until aparyTime(1) = EndTime
                If fGetKinmuH(TankaIdx, apstrtan, StartTime, aparyTime(1), EndTime, wIndex) = True Then
                    If StartTime <= EndTime Then
                        WorkTime(wIndex + 1) = WorkTime(wIndex + 1) _
                                         + ((CCur(CDate(CStr(Date) & " " & EndTime) - CDate(CStr(Date) & " " & StartTime)) * 1440) \ 60) _
                                         + ((CCur((CDate(CStr(Date) & " " & EndTime) - CDate(CStr(Date) & " " & StartTime)) * 1440) Mod 60) / 60)
                    Else    '日をまたいだ時
                        WorkTime(wIndex + 1) = WorkTime(wIndex + 1) _
                                         + ((CCur(CDate(CStr(Date) & " " & EndTime) - CDate(CStr(DateAdd("d", -1, Date)) & " " & StartTime)) * 1440) \ 60) _
                                         + ((CCur((CDate(CStr(Date) & " " & EndTime) - CDate(CStr(DateAdd("d", -1, Date)) & " " & StartTime)) * 1440) Mod 60) / 60)
                    End If
                    StartTime = EndTime
                    '四捨五入
                    If WorkTime(wIndex + 1) <> 0 Then
                        WorkTime(wIndex + 1) = fRound2(WorkTime(wIndex + 1), 4)
                    End If
                Else
                    cfGet_Jinkenhi = SQL_NG
                    Exit Function
                End If
            Loop
        End If
    End If
    
    '休憩時間の取得
    i = 2
    j = 3
    Do Until Trim(aparyTime(i)) = "" Or Trim(aparyTime(i + 1)) = ""
        If Trim(apstrtan(TankaIdx(0))) = "" Then          '単価1開始時間のデータがなければ単価は基本単価
            If aparyTime(i) <= aparyTime(j) Then
                RestTime(0) = RestTime(0) _
                            + ((CCur(CDate(CStr(Date) & " " & aparyTime(j)) - CDate(CStr(Date) & " " & aparyTime(i))) * 1440) \ 60) _
                            + ((CCur((CDate(CStr(Date) & " " & aparyTime(j)) - CDate(CStr(Date) & " " & aparyTime(i))) * 1440) Mod 60) / 60)
            Else    '日をまたいだ時
                RestTime(0) = RestTime(0) _
                            + ((CCur(CDate(CStr(Date) & " " & aparyTime(j)) - CDate(CStr(DateAdd("d", -1, Date)) & " " & aparyTime(i))) * 1440) \ 60) _
                            + ((CCur((CDate(CStr(Date) & " " & aparyTime(j)) - CDate(CStr(DateAdd("d", -1, Date)) & " " & aparyTime(i))) * 1440) Mod 60) / 60)
            End If
            '四捨五入
            If RestTime(0) <> 0 Then
                RestTime(0) = fRound2(RestTime(0), 4)
            End If
        Else
            If Trim(apstrtan(TankaIdx(1))) = "" Then      '単価2開始時間のデータがなければ単価は単価1
                If aparyTime(i) <= aparyTime(j) Then
                    RestTime(1) = RestTime(1) _
                                + ((CCur(CDate(CStr(Date) & " " & aparyTime(j)) - CDate(CStr(Date) & " " & aparyTime(i))) * 1440) \ 60) _
                                + ((CCur((CDate(CStr(Date) & " " & aparyTime(j)) - CDate(CStr(Date) & " " & aparyTime(i))) * 1440) Mod 60) / 60)
                Else    '日をまたいだ時
                    RestTime(1) = RestTime(1) _
                                + ((CCur(CDate(CStr(Date) & " " & aparyTime(j)) - CDate(CStr(DateAdd("d", -1, Date)) & " " & aparyTime(i))) * 1440) \ 60) _
                                + ((CCur((CDate(CStr(Date) & " " & aparyTime(j)) - CDate(CStr(DateAdd("d", -1, Date)) & " " & aparyTime(i))) * 1440) Mod 60) / 60)
                End If
                '四捨五入
                If RestTime(1) Then
                    RestTime(1) = fRound2(RestTime(1), 4)
                End If
            Else
                
                StartTime = aparyTime(i)
                EndTime = ""
                Do Until aparyTime(j) = EndTime
                    If fGetKinmuH(TankaIdx, apstrtan, StartTime, aparyTime(j), EndTime, wIndex) = True Then
                        If StartTime <= EndTime Then
                            RestTime(wIndex + 1) = RestTime(wIndex + 1) _
                                             + ((CCur(CDate(CStr(Date) & " " & EndTime) - CDate(CStr(Date) & " " & StartTime)) * 1440) \ 60) _
                                             + ((CCur((CDate(CStr(Date) & " " & EndTime) - CDate(CStr(Date) & " " & StartTime)) * 1440) Mod 60) / 60)
                        Else    '日をまたいだ時
                            RestTime(wIndex + 1) = RestTime(wIndex + 1) _
                                             + ((CCur(CDate(CStr(Date) & " " & EndTime) - CDate(CStr(DateAdd("d", -1, Date)) & " " & StartTime)) * 1440) \ 60) _
                                             + ((CCur((CDate(CStr(Date) & " " & EndTime) - CDate(CStr(DateAdd("d", -1, Date)) & " " & StartTime)) * 1440) Mod 60) / 60)
                        End If
                        StartTime = EndTime
                        '四捨五入
                        If RestTime(wIndex + 1) Then
                            RestTime(wIndex + 1) = fRound2(RestTime(wIndex + 1), 4)
                        End If
                    Else
                        cfGet_Jinkenhi = SQL_NG
                        Exit Function
                    End If
                Loop
            End If
        End If
        i = i + 2
        j = j + 2
        If i > 6 Then
            Exit Do
        End If
    Loop
    
    '2007.2 追加設定スタート
    '単価UP用フラグ：1単価UP適用
    Dim UpFlg As Integer
    
    UpFlg = 0
    Select Case agintUpFlg
    Case 1
       UpFlg = 1
    Case 0
       If agintTokutei = 1 Then
            UpFlg = 1
       End If
    End Select
    '2007.2 追加設定終了
       
    '人件費の取得
    Jinkenhi = 0
    For i = 1 To 4
        '単価時間の設定
        If Trim(apstrtan(TankaIdx(i - 1))) = "" Then
            If i = 1 Then
                Jinkenhi = aparyTanka(0) * (WorkTime(0) - RestTime(0))
            End If
            Exit For
        Else
            '単価の設定
            '2007.2 追加設定スタート
'            If aparyTanka(i) <> 0 Then
            If aparyTanka(1) <> 0 Or aparyTanka(2) <> 0 Or aparyTanka(3) <> 0 Or aparyTanka(4) <> 0 Then
               If UpFlg = 1 Then
                    If aparyBaseUp(1) = 0 Then
                        aparyTanka(i) = aparyTanka(i) + aparyBaseUp(0)
                    Else
                       If aparyBaseUp(0) <> 0 Then
                            aparyTanka(i) = aparyTanka(i) * (1 + aparyBaseUp(0))
                       End If
                    End If
                End If
                '2007.2 追加設定終了
                
                Jinkenhi = Jinkenhi + aparyTanka(i) * (WorkTime(i) - RestTime(i))
            Else
                'UP率の設定
                If aparyTanka(0) <> 0 Then          '単価の設定が行われている
                    If aparyUp(3 + (i - 1) * 3) = 0 Then
                        Jinkenhi = Jinkenhi + (aparyTanka(0) + IIf(Trim(aparyUp(2 + (i - 1) * 3)) = "", 0, aparyUp(2 + (i - 1) * 3))) * (WorkTime(i) - RestTime(i))
                    Else
                        Jinkenhi = Jinkenhi + (aparyTanka(0) * (IIf(Trim(aparyUp(2 + (i - 1) * 3)) = "", 0, aparyUp(2 + (i - 1) * 3)) + 1)) * (WorkTime(i) - RestTime(i))
                    End If
                End If
            End If
        End If
    Next i
    
    '残業
    Zangyo = 0
    Jitudo = 0
    Jitudo = WorkTime(0) + WorkTime(1) + WorkTime(2) + WorkTime(3) + WorkTime(4) _
              - (RestTime(0) + RestTime(1) + RestTime(2) + RestTime(3) + RestTime(4))
    If Jitudo > aparyTanka(5) Then
        Zangyo = Jitudo - aparyTanka(5)
        If aparyUp(14) = 0 Then
            If aparyTanka(0) <> 0 Then
                Jinkenhi = Jinkenhi + (aparyUp(13) * Zangyo)
            End If
        Else
            Jinkenhi = Jinkenhi + ((aparyTanka(0) * aparyUp(13)) * Zangyo)
        End If
    ElseIf Jitudo < 0 Then
        Jinkenhi = 0
        Zangyo = 0
    End If

    '2007/02 日給対応
    If Jitudo = 0 Then
        agcurNikkyu = 0
    End If
    
    '金額端数処理
    If Marume = 0 Then
        If KinHasu = 0 And Jinkenhi <> 0 Then         '切上
            Jinkenhi = fRoundUp(Jinkenhi, 0)
        ElseIf KinHasu = 1 And Jinkenhi <> 0 Then     '切捨
            Jinkenhi = fRoundDown(Jinkenhi, 0)
        ElseIf KinHasu = 2 And Jinkenhi <> 0 Then     '四捨五入
            Jinkenhi = fRound2(Jinkenhi, 0)
        End If
    End If
    
    cfGet_Jinkenhi = SQL_SUCCESS
    Exit Function
    
'*------------------*
'*   異常終了処理   *
'*------------------*
ErrorHandler:
    cfGet_Jinkenhi = SQL_NG
    On Error GoTo 0

End Function

Public Function fGetKinmuH(idx() As Integer, apstrtan() As String, FrTime As String, ToTime As String, ByRef EndTime As String, ByRef wIndex As Integer) As Boolean
'************************************************************************
'*  関数名　　: Private Function fGetKinmuH
'*  版数　　　: 001
'*  機能概要　: 単価毎の勤務時間を取得する
'*  引数　　　: 単価時間の順序,開始時間,退社時間,終了時間
'*  戻り値　　: True:成功,False:失敗
'*  備考　　　:
'*  更新履歴　: 2005/03/09 Ver 001 版数を001とする  by 土谷
'************************************************************************

    '***    ｴﾗｰ処理ﾙｰﾁﾝ(ErrorHandler)を有効にする  ***
    
    On Error GoTo ErrorHandler
    
    fGetKinmuH = False
    
    '※単価時間Xは単価1～4開始時間を時間が早い順に並び替えたもの
    
    '開始時間が単価時間1よりも早い
    If FrTime < apstrtan(idx(0)) Then
        If Trim(apstrtan(idx(2))) = "" Then
            wIndex = idx(1)
        ElseIf Trim(apstrtan(idx(3))) = "" Then
            wIndex = idx(2)
        Else
            wIndex = idx(3)
        End If
        '終了時間を比較
        If FrTime <= ToTime And ToTime < apstrtan(idx(0)) Then
            EndTime = ToTime
        Else
            EndTime = apstrtan(idx(0))
        End If
        fGetKinmuH = True
        Exit Function
    End If
    
    '開始時間が単価時間1と単価時間2の間
    If apstrtan(idx(0)) <= FrTime And FrTime < apstrtan(idx(1)) Then
        wIndex = idx(0)
        '終了時間を比較
        If apstrtan(idx(0)) <= FrTime And FrTime <= ToTime And ToTime < apstrtan(idx(1)) Then
            EndTime = ToTime
        Else
            EndTime = apstrtan(idx(1))
        End If
        fGetKinmuH = True
        Exit Function
    End If
    
    '開始時間が単価時間2と単価時間3の間
    If Trim(apstrtan(idx(2))) = "" Or (apstrtan(idx(1)) <= FrTime And FrTime < apstrtan(idx(2))) Then
        wIndex = idx(1)
        '終了時間を比較
        If (apstrtan(idx(1)) <= FrTime And FrTime <= ToTime And ToTime < apstrtan(idx(2))) Or _
           (Trim(apstrtan(idx(2))) = "" And (FrTime <= ToTime Or (ToTime < FrTime And ToTime < apstrtan(idx(0))))) Then
            EndTime = ToTime
        Else
            If Trim(apstrtan(idx(2))) = "" Then
                EndTime = apstrtan(idx(0))
            Else
                EndTime = apstrtan(idx(2))
            End If
        End If
        fGetKinmuH = True
        Exit Function
    End If
    
    '開始時間が単価時間3と単価時間4の間
    If Trim(apstrtan(idx(3))) = "" Or (apstrtan(idx(2)) <= FrTime And FrTime < apstrtan(idx(3))) Then
        wIndex = idx(2)
        '終了時間を比較
        If (apstrtan(idx(2)) <= FrTime And FrTime <= ToTime And ToTime < apstrtan(idx(3))) Or _
           (Trim(apstrtan(idx(3))) = "" And (FrTime <= ToTime Or (ToTime < FrTime And ToTime < apstrtan(idx(0))))) Then
            EndTime = ToTime
        Else
            If Trim(apstrtan(idx(3))) = "" Then
                EndTime = apstrtan(idx(0))
            Else
                EndTime = apstrtan(idx(3))
            End If
        End If
        fGetKinmuH = True
        Exit Function
    End If
    
    '開始時間が単価時間4よりも遅い
    If apstrtan(idx(3)) <= FrTime Then
        wIndex = idx(3)
'        If ToTime < apstrtan(idx(0)) Or apstrtan(idx(3)) <= ToTime Then
        If ToTime < apstrtan(idx(0)) Or FrTime <= ToTime Then
            EndTime = ToTime
        Else
            EndTime = apstrtan(idx(0))
        End If
            fGetKinmuH = True
            Exit Function
    End If
    
    fGetKinmuH = False
'*------------------*
'*   異常終了処理   *
'*------------------*
ErrorHandler:
    fGetKinmuH = False
    On Error GoTo 0
End Function

Public Function fGetTankaJikan(KigyoCd As Currency, TenpoCD As Long, KnmNo As Integer, ByRef aparyUp() As Variant, ByRef KihonUp() As Currency, Optional LoopFlg As Integer = 0) As Integer
'************************************************************************
'*  関数名　　: Private Function fGetTankaJikan()
'*  版数　　　: 001
'*  機能概要　: データ取得
'*  引数　　　: KigyoCD:企業コード,TenpoCD:店舗コード,KnmNo:0～6:日～土,7:祭日
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/07/18 Ver 001 版数を001とする  by 土谷
'************************************************************************
Dim xSql As String
Dim xRs As ADODB.Recordset
Dim xIdx1 As Long           'ループカウンタ
Dim xIdx2 As Long           'ループカウンタ
Dim xColCnt As Long
Dim WKbn As Integer         '適用区分を格納

    '***    ｴﾗｰ処理ﾙｰﾁﾝ(ErrorHandler)を有効にする  ***
    
    On Error GoTo ErrorHandler
    
    xSql = " SELECT 適用区分" & _
           ",単価1開始時間,単価1UP設定,単価1UP設定区分" & _
           ",単価2開始時間,単価2UP設定,単価2UP設定区分" & _
           ",単価3開始時間,単価3UP設定,単価3UP設定区分" & _
           ",単価4開始時間,単価4UP設定,単価4UP設定区分" & _
           ",残業UP設定,残業UP設定区分,特殊日付FROM,特殊日付TO" & _
           ",深夜区分1,深夜区分2,深夜区分3,深夜区分4" & _
           ",基本単価UP設定,基本単価UP設定区分"

'-----　2007.2　追加設定スタート
    xSql = xSql & ",特定単価UP区分 "
'-----　2007.2　追加設定終了

    xSql = xSql & " FROM M_単価時間設定" & _
          " WHERE 企業CD = " & KigyoCd
           
    If LoopFlg = 0 Then     '店舗CD
        xSql = xSql & " AND 業態CD = (SELECT 業態CD FROM WM_店舗 WHERE 企業CD = " & KigyoCd & " AND 店舗CD = " & TenpoCD & ")"
        xSql = xSql & " AND 店舗CD = " & TenpoCD
    ElseIf LoopFlg = 1 Then '業態CD
        xSql = xSql & " AND 業態CD = (SELECT 業態CD FROM WM_店舗 WHERE 企業CD = " & KigyoCd & " AND 店舗CD = " & TenpoCD & ")"
        xSql = xSql & " AND 店舗CD = 0"
    ElseIf LoopFlg = 2 Then '企業CD
        xSql = xSql & " AND 業態CD = 0"
        xSql = xSql & " AND 店舗CD = 0"
    End If
    
    xSql = xSql & " ORDER BY 適用区分"
    
    Set xRs = New ADODB.Recordset
    
'    Erase aparyUp()
    xRs.ActiveConnection = adoConn
    xRs.Source = xSql
    xRs.CursorType = adOpenKeyset
    xRs.LockType = adLockReadOnly
    xRs.Open
    
    If xRs.EOF = True Then
        If LoopFlg = 2 Then
            fGetTankaJikan = SQL_DATA_NONE        '戻り値セット
            xRs.Close
            Set xRs = Nothing
            Exit Function                       '０件の時処理を抜ける
        Else
            Select Case fGetTankaJikan(KigyoCd, TenpoCD, KnmNo, aparyUp, KihonUp, LoopFlg + 1)
                Case SQL_SUCCESS
                    fGetTankaJikan = SQL_SUCCESS      '戻り値セット
                    xRs.Close
                    Set xRs = Nothing
                    Exit Function                       '０件の時処理を抜ける
                Case SQL_NG
                    fGetTankaJikan = SQL_NG       '戻り値セット
                    xRs.Close
                    Set xRs = Nothing
                    Exit Function                       '０件の時処理を抜ける
                Case SQL_DATA_NONE
                    fGetTankaJikan = SQL_DATA_NONE       '戻り値セット
                    xRs.Close
                    Set xRs = Nothing
                    Exit Function                       '０件の時処理を抜ける
            End Select
        End If
    End If
    
    xColCnt = xRs.Fields.Count              '列数設定

'    ReDim aparyUp(xColCnt - 1)
    
    Dim SyuKbn As Integer
    Select Case KnmNo
        Case 1, 2, 3, 4, 5      '平日
            SyuKbn = 0
        Case 6                  '土曜
            SyuKbn = 1
        Case 0, 7               '日祝
            SyuKbn = 2
    End Select

    fGetTankaJikan = SQL_DATA_NONE
    
    '----------------------------------------'
    '-- 土日のﾃﾞｰﾀがなければ平日を取得する --'
    '----------------------------------------'
    
    Do While (Not xRs.EOF)
        Select Case xRs.Fields(0)
            Case 0
                ReDim aparyUp(xColCnt - 1)
                For xIdx2 = 0 To xColCnt - 1
                    Select Case xIdx2
                        Case 21, 22
                            If IsNull(xRs.Fields(xIdx2)) Or xRs.Fields(xIdx2) = 0 Then
                                KihonUp(xIdx2 - 21) = 0
                            Else
                                KihonUp(xIdx2 - 21) = xRs.Fields(xIdx2)
                            End If
                        Case 1, 4, 7, 10, 15, 16     'VARCHAR
                            If IsNull(xRs.Fields(xIdx2)) Then
                                aparyUp(xIdx2) = ""
                            Else
                                aparyUp(xIdx2) = xRs.Fields(xIdx2)
                            End If
                        Case Else                   'NUMERIC
                            If IsNull(xRs.Fields(xIdx2)) Or xRs.Fields(xIdx2) = 0 Then
                                aparyUp(xIdx2) = 0
                            Else
                                aparyUp(xIdx2) = xRs.Fields(xIdx2)
                            End If
                    End Select
                Next xIdx2
                
                fGetTankaJikan = SQL_SUCCESS

            Case SyuKbn
                ReDim aparyUp(xColCnt - 1)
                For xIdx2 = 0 To xColCnt - 1
                    Select Case xIdx2
                        Case 21, 22
                            If IsNull(xRs.Fields(xIdx2)) Or xRs.Fields(xIdx2) = 0 Then
                                KihonUp(xIdx2 - 21) = 0
                            Else
                                KihonUp(xIdx2 - 21) = xRs.Fields(xIdx2)
                            End If
                        Case 1, 4, 7, 10, 15, 16     'VARCHAR
                            If IsNull(xRs.Fields(xIdx2)) Then
                                aparyUp(xIdx2) = ""
                            Else
                                aparyUp(xIdx2) = xRs.Fields(xIdx2)
                            End If
                        Case Else                   'NUMERIC
                            If IsNull(xRs.Fields(xIdx2)) Or xRs.Fields(xIdx2) = 0 Then
                                aparyUp(xIdx2) = 0
                            Else
                                aparyUp(xIdx2) = xRs.Fields(xIdx2)
                            End If
                    End Select
                Next xIdx2
                
                fGetTankaJikan = SQL_SUCCESS

            Case 3, 4, 5
            '特殊日付内かどうかのチェックを行う
                If xRs.Fields(15) <= xRs.Fields(16) Then
                    If xRs.Fields(15) <= CStr(Format(Date, "mm/dd")) And xRs.Fields(16) >= CStr(Format(Date, "mm/dd")) Then
                        ReDim aparyUp(xColCnt - 1)
                        For xIdx2 = 0 To xColCnt - 1
                            Select Case xIdx2
                                Case 21, 22
                                    If IsNull(xRs.Fields(xIdx2)) Or xRs.Fields(xIdx2) = 0 Then
                                        KihonUp(xIdx2 - 21) = 0
                                    Else
                                        KihonUp(xIdx2 - 21) = xRs.Fields(xIdx2)
                                    End If
                                Case 1, 4, 7, 10, 15, 16     'VARCHAR
                                    If IsNull(xRs.Fields(xIdx2)) Then
                                        aparyUp(xIdx2) = ""
                                    Else
                                        aparyUp(xIdx2) = xRs.Fields(xIdx2)
                                    End If
                                Case Else                   'NUMERIC
                                    If IsNull(xRs.Fields(xIdx2)) Or xRs.Fields(xIdx2) = 0 Then
                                        aparyUp(xIdx2) = 0
                                    Else
                                        aparyUp(xIdx2) = xRs.Fields(xIdx2)
                                    End If
                            End Select
                        Next xIdx2
                        fGetTankaJikan = SQL_SUCCESS
                    End If
                Else    '年越し
                    If (xRs.Fields(15) <= CStr(Format(Date, "mm/dd")) And CStr(Format(Date, "mm/dd")) <= "12/31") Or _
                        (xRs.Fields(16) > CStr(Format(Date, "mm/dd")) And "01/01" <= CStr(Format(Date, "mm/dd"))) Then
                        For xIdx2 = 0 To xColCnt - 1
                            Select Case xIdx2
                                Case 1, 4, 7, 10, 15, 16     'VARCHAR
                                    If IsNull(xRs.Fields(xIdx2)) Then
                                        aparyUp(xIdx2) = ""
                                    Else
                                        aparyUp(xIdx2) = xRs.Fields(xIdx2)
                                    End If
                                Case Else                   'NUMERIC
                                    If IsNull(xRs.Fields(xIdx2)) Or xRs.Fields(xIdx2) = 0 Then
                                        aparyUp(xIdx2) = 0
                                    Else
                                        aparyUp(xIdx2) = xRs.Fields(xIdx2)
                                    End If
                            End Select
                        Next xIdx2
                        fGetTankaJikan = SQL_SUCCESS
                    End If
                End If
                

        End Select
        xRs.MoveNext
    Loop
    
    '2007.2 追加設定
    agintTokutei = CInt(aparyUp(23))
    
    dbRecCnt = xIdx1
    xRs.Close
    Set xRs = Nothing
    Exit Function

'*------------------*
'*   異常終了処理   *
'*------------------*
ErrorHandler:
    fGetTankaJikan = SQL_NG
    dbErrNumber = Err.Number
    dbErrDescription = Err.Description
    On Error GoTo 0

End Function

Public Function afGetSyainM_S(strToday As String, KigyoCd As Currency, TenCd As Long, SyaCd As Long, KnmNo As Integer, ByRef aparyTanka() As Currency) As Integer
'************************************************************************
'*  関数名　　: Private Function afGetSyainM_S()
'*  版数　　　: 001
'*  機能概要　: 人件費取得用の社員Mデータ取得(SQLServer用)
'*  引数　　　: strToday:日付,KigyoCd:企業CD,TenCd:店舗CD,SyaCd:社員CD,KnmNo:0～6(日～土),7(祝祭日)
'*  戻り値　　: SQL_SUCCESS : 成功 ,SQL_DATA_NONE : ﾃﾞｰﾀ無し ,
'*  　　　　　: SQL_NG : 異常終了
'*  備考　　　:
'*  更新履歴　: 2005/03/22 Ver 001 版数を001とする  by 土谷
'************************************************************************
Dim xSql As String
Dim xDateFrom As String
Dim xDateTo As String
Dim xAryTemp() As String    'Temp配列

Dim xRs As ADODB.Recordset
Dim xIdx1 As Long           'ループカウンタ
Dim xIdx2 As Long           'ループカウンタ
Dim xColCnt As Integer
Dim xWork As String
    
    '***    ｴﾗｰ処理ﾙｰﾁﾝ(ErrorHandler)を有効にする  ***
    
    On Error GoTo ErrorHandler

    afGetSyainM_S = SQL_SUCCESS                 '戻り値初期化
    
    xDateFrom = Format(DateAdd("d", -7, strToday), "yyyy\/mm\/dd")
    xDateTo = Format(DateAdd("d", 7, strToday), "yyyy\/mm\/dd")
    
'    xSql = "SELECT IIF(新単価開始日 > '" & strToday & "' or 新単価開始日 IS NULL or TRIM(新単価開始日) = '',基本単価,新基本単価) " & _
'           ",IIF(新単価開始日 > '" & strToday & "' or 新単価開始日 IS NULL or TRIM(新単価開始日) = '',単価1,新単価1) " & _
'           ",IIF(新単価開始日 > '" & strToday & "' or 新単価開始日 IS NULL or TRIM(新単価開始日) = '',単価2,新単価2) " & _
'           ",IIF(新単価開始日 > '" & strToday & "' or 新単価開始日 IS NULL or TRIM(新単価開始日) = '',単価3,新単価3) " & _
'           ",IIF(新単価開始日 > '" & strToday & "' or 新単価開始日 IS NULL or TRIM(新単価開始日) = '',単価4,新単価4) "
    xSql = "SELECT CASE WHEN 新単価開始日 > '" & strToday & "' or 新単価開始日 IS NULL or RTRIM(新単価開始日) = '' THEN 基本単価 ELSE 新基本単価 END " & _
           ",CASE WHEN 新単価開始日 > '" & strToday & "' or 新単価開始日 IS NULL or RTRIM(新単価開始日) = '' THEN 単価1 ELSE 新単価1 END " & _
           ",CASE WHEN 新単価開始日 > '" & strToday & "' or 新単価開始日 IS NULL or RTRIM(新単価開始日) = '' THEN 単価2 ELSE 新単価2 END " & _
           ",CASE WHEN 新単価開始日 > '" & strToday & "' or 新単価開始日 IS NULL or RTRIM(新単価開始日) = '' THEN 単価3 ELSE 新単価3 END " & _
           ",CASE WHEN 新単価開始日 > '" & strToday & "' or 新単価開始日 IS NULL or RTRIM(新単価開始日) = '' THEN 単価4 ELSE 新単価4 END "

    xSql = xSql & _
           ",基本勤務時間" & KnmNo
           
    xSql = xSql & _
           " FROM M_社員 " & _
           "WHERE M_社員.企業CD = " & KigyoCd & " " & _
           "AND 入社年月日 <= '" & xDateTo & "' " & _
           "AND (退社年月日 >= '" & xDateFrom & "' OR 退社年月日 IS NULL OR 退社年月日='') " & _
           "AND (((新店舗開始日 > '" & xDateFrom & "' AND M_社員.店舗CD = " & TenCd & ") " & _
           "OR (新店舗開始日 <= '" & xDateTo & "' AND 新店舗CD = " & TenCd & ")) OR 応援区分=1) " & _
           "AND 社員CD = " & SyaCd & " "

'    Select Case cAdoSel2Mem(xSql, xAryTemp)
'        Case SQL_NG
'            afGetSyainM_S = SQL_NG                '戻り値セット
'            Exit Function
'        Case SQL_DATA_NONE
'            afGetSyainM_S = SQL_DATA_NONE         '戻り値セット
'            Exit Function
'    End Select
'
'    ReDim aparyTanka(UBound(xAryTemp, 1))
'
'    For i = 0 To UBound(xAryTemp, 1)
'        aparyTanka(i) = xAryTemp(i, 0)
'    Next i
    
    Set xRs = New ADODB.Recordset

    xRs.ActiveConnection = adoConn
    xRs.Source = xSql
    xRs.CursorType = adOpenKeyset
    xRs.LockType = adLockReadOnly
    xRs.Open

    If xRs.EOF = True Then
        afGetSyainM_S = SQL_DATA_NONE        '戻り値セット
        xRs.Close
        Set xRs = Nothing
        Exit Function                       '０件の時処理を抜ける
    End If

    xColCnt = xRs.Fields.Count              '列数設定
'    xIdx1 = cGetArrayCount(pRecBuf())      '行数設定

    ReDim aparyTanka(xColCnt - 1)

    Do While (Not xRs.EOF)
        For xIdx1 = 0 To xColCnt - 1 Step 1
            xWork = xRs.Fields(xIdx1)
            If IsNull(xWork) Or xWork = 0 Then
               aparyTanka(xIdx1) = 0
            Else
               aparyTanka(xIdx1) = CCur(xWork)
            End If
        Next xIdx1
        '読込件数制限
        xRs.MoveNext
'        If (pMaxRec > 0) And (xIdx1 >= pMaxRec) Then Exit Do
    Loop
'    dbRecCnt = xIdx1
    xRs.Close
    Set xRs = Nothing
    Exit Function
    
'*------------------*
'*   異常終了処理   *
'*------------------*
ErrorHandler:
    xRs.Close
    Set xRs = Nothing
    afGetSyainM_S = SQL_NG
    
    dbErrNumber = Err.Number
    dbErrDescription = Err.Description
    On Error GoTo 0
End Function

Public Function fRound2(xNum As Currency, xKeta As Integer) As Currency
'************************************************************************
'*  関数名　　: Public Function fRound2() As Currency
'*  版数　　　: 001
'*  機能概要　: 四捨五入をします
'*  引数　　　: xNum 四捨五入したい数字
'*  引数　　　: xKeta:四捨五入桁(例：小数点第一位=1,1の位=0,10の位=-1)
'*  戻り値　　: 計算結果数値
'*  備考　　　: cCommonの関数を名前を変えて使用
'*  更新履歴　: 2005/03/23 Ver 001 版数を001とする  by 土谷
'************************************************************************
    Dim xTemp As Currency
    
    xTemp = 10 ^ Abs(xKeta)
    If xKeta > 0 Then                                 '少数部か整数部かの判断
'少数部での四捨五入処理
       fRound2 = Format(xNum * xTemp, "0") / xTemp
    Else
'整数部での四捨五入処理
       fRound2 = Format(xNum / xTemp, "0") * xTemp
    End If
End Function

Public Function fRoundUp(xNum As Currency, xKeta As Integer) As Currency
'************************************************************************
'*  関数名　　: Public Function fRoundUp() As Currency
'*  版数　　　: 001
'*  機能概要　: 切り上げをします
'*  引数　　　: xNum 切り上げしたい数字
'*  引数　　　: xKeta:切り上げ桁(例：小数点第一位=1,1の位=0,10の位=-1)
'*  戻り値　　: 計算結果数値
'*  備考　　　: cCommonの関数を名前を変えて使用
'*  更新履歴　: 2005/03/23 Ver 001 版数を001とする  by 土谷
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
        fRoundUp = xNum2 * -1
    Else
        fRoundUp = xNum2
    End If
End Function

Public Function fRoundDown(xNum As Currency, xKeta As Integer) As Currency
'************************************************************************
'*  関数名　　: Public Function fRoundDown() As Currency
'*  版数　　　: 001
'*  機能概要　: 切り捨てをします
'*  引数　　　: xNum 切り捨てしたい数字
'*  引数　　　: xKeta:切り捨て桁(例：小数点第一位=1,1の位=0,10の位=-1)
'*  戻り値　　: 計算結果数値
'*  備考　　　: cCommonの関数を名前を変えて使用
'*  更新履歴　: 2005/03/23 Ver 001 版数を001とする  by 土谷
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
        fRoundDown = xNum2 * -1
    Else
        fRoundDown = xNum2
    End If
End Function

'+++ 人件費取得用 土谷 End +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++

Public Function cfGetZangyo(strFr As String, strTo As String, strRstS1 As String, strRstE1 As String, strRstS2 As String, strRstE2 As String _
                            , strRstS3 As String, strRstE3 As String, strStart As String, strEnd As String, KihonKinmu As Currency _
                            , intOenFlg As Integer _
                            , strTankaTime() As String) As Currency
'************************************************************************
'*  関数名　　: Public Function cfGetZangyo() As Currency
'*  版数　　　: 001
'*  機能概要　: 単価時間毎の残業時間を取得
'*  引数　　　: strFr:単価開始時間,strTo:単価終了時間,strRstS1～3:休憩1～3開始時間,strRstE1～3:休憩1～3終了時間
'*  引数　　　: strStart:労働開始時間,strEnd:労働終了時間,KihonKinmu:基本勤務時間
'*      　　　: intOenFlg
'*      　　　: ･･･1:応援時間の残業時間取得,0:単価時間帯の残業時間取得
'*      　　　: strTankaTime(0～3)
'*            : ･･･0:単価1開始時間,1:単価2開始時間
'*            :    2:単価3開始時間,3:単価4開始時間
'*  戻り値　　: 残業時間(エラー時は0を返す)
'*  備考　　　:
'*  更新履歴　: 2005/03/24 Ver 001 版数を001とする  by 土谷
'************************************************************************

Dim dateFr As Date          '単価開始時間
Dim dateTo As Date          '単価終了時間
Dim dateRst(5) As Date      '休憩開始、終了時間(1～3)
Dim dateStart As Date       '労働開始時間
Dim dateEnd As Date         '労働終了時間

Dim i As Integer            'ループカウンタ
Dim RestTime As Currency    '休憩時間
Dim WorkTime As Currency    '実働時間
Dim wWorkTime As Currency   '単価開始時間より前の異なる単価時間の実働時間
Dim WorkTime2 As Currency   '単価時間が２つに分かれている時の早いほうの実働時間を格納
'■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■
Dim MinIdx As Integer       '単価時間１～４の最小時間が設定されたｲﾝﾃﾞｯｸｽを取得
Dim LoopIdx As Integer      'ループカウンタ
Dim LoopIdx2        'ループカウンタ2
Dim wTankaTime(3) As String '単価時間帯(0～3)
Dim wDateStart As String    '日付切替時間(出勤時間の単価時間帯)
Dim wRstSta(2) As String    '休憩開始時間(0～2)
Dim wRstEnd(2) As String    '休憩終了時間(0～2)
Dim dateFr2 As Date         '単価開始時間
Dim dateTo2 As Date         '単価終了時間
'■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■


'===Ex==============================================================================
'
'        St(18:00)   |                      |         En(09:00)
'   -----+-----------|----------------------|---------+--------
'        |  ①       |          ②          |      ① |
'       WorkTime2    |      wWorkTime       |    WorkTime(Worktime2を含む)
'
'　上図のように日またぎになっている状態で単価時間が２つに分かれる時
'単価1の早いほうの実働時間をWorkTime2に、単価1以外の実働時間をwWorkTimeに
'単価1の実働時間をWorkTimeに格納する。
'
'===================================================================================

    '***    ｴﾗｰ処理ﾙｰﾁﾝ(ErrorHandler)を有効にする  ***
    
    On Error GoTo ErrorHandler

    cfGetZangyo = 0
    
'--対になっているデータの存在チェック--
    If (Trim(strFr) <> "" And Trim(strTo) = "") Or (Trim(strFr) = "" And Trim(strTo) <> "") Or (Trim(strFr) = "" And Trim(strTo) = "") Then Exit Function
    If (Trim(strRstS1) <> "" And Trim(strRstE1) = "") Or (Trim(strRstS1) = "" And Trim(strRstE1) <> "") Then Exit Function
    If (Trim(strRstS2) <> "" And Trim(strRstE2) = "") Or (Trim(strRstS2) = "" And Trim(strRstE2) <> "") Then Exit Function
    If (Trim(strRstS3) <> "" And Trim(strRstE3) = "") Or (Trim(strRstS3) = "" And Trim(strRstE3) <> "") Then Exit Function
    If (Trim(strStart) <> "" And Trim(strEnd) = "") Or (Trim(strStart) = "" And Trim(strEnd) <> "") Or (Trim(strStart) = "" And Trim(strEnd) = "") Then Exit Function
    
'--Date型へ変換--
    '■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■
    '出勤時間の単価時間帯を取得
    '■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■
    
    '---単価時間１～４の最小時間が設定されたｲﾝﾃﾞｯｸｽを取得
    MinIdx = 0
    For i = 1 To 3
        '単価時間設定が有り、且つ、前単価時間>単価時間
        If strTankaTime(i) <> "" And strTankaTime(i - 1) > strTankaTime(i) Then
            MinIdx = i
            Exit For
        End If
    Next i
    
    '---単価時間１～４を昇順に並び替える
    LoopIdx = MinIdx
    LoopIdx2 = 0
    For i = 0 To 3
        If strTankaTime(LoopIdx) <> "" Then
            wTankaTime(LoopIdx2) = strTankaTime(LoopIdx)
            LoopIdx2 = LoopIdx2 + 1
        End If
        'ｶｳﾝﾀUp
        If LoopIdx = 3 Then
            LoopIdx = 0
        Else
            LoopIdx = LoopIdx + 1
        End If
    Next
    
    '---出勤時間の単価時間帯を取得
    For i = 0 To 2
        If wTankaTime(i) <= strStart And strStart < wTankaTime(i + 1) Then
            wDateStart = wTankaTime(i)
            Exit For
        End If
    Next i
    If wDateStart = "" Then
        wDateStart = wTankaTime(LoopIdx2 - 1)
    End If
    
    '■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■
    '引数(時間 ex) 09:00)をDate型に変換
    '■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■
    
    '------------------------------------------------------------------------------
    '(出勤時間)
    dateStart = CDate(DatePart("yyyy", Now) & "/" & DatePart("m", Now) & "/" & DatePart("d", Now) & " " & strStart)
    If wDateStart <= strStart And strStart < "24:00" Then
    Else
        '日付を跨ぐ場合+1日
        dateStart = DateAdd("d", 1, dateStart)
    End If
    
    '(退勤時間)
    dateEnd = CDate(DatePart("yyyy", dateStart) & "/" & DatePart("m", dateStart) & "/" & DatePart("d", dateStart) & " " & strEnd)
    If strStart <= strEnd Then
    Else
        '日付を跨ぐ場合+1日
        dateEnd = DateAdd("d", 1, dateEnd)
    End If
    
    '------------------------------------------------------------------------------
    '休憩
    wRstSta(0) = strRstS1
    wRstEnd(0) = strRstE1
    wRstSta(1) = strRstS2
    wRstEnd(1) = strRstE2
    wRstSta(2) = strRstS3
    wRstEnd(2) = strRstE3
    
    For i = 0 To 2
        
        If wRstSta(i) <> "" Then
            '(休憩開始時間)
            dateRst(2 * i) = CDate(DatePart("yyyy", dateStart) & "/" & DatePart("m", dateStart) & "/" & DatePart("d", dateStart) & " " & wRstSta(i))
            If strStart <= wRstSta(i) And wRstSta(i) < "24:00" Then
            Else
                '日付を跨ぐ場合+1日
                dateRst(2 * i) = DateAdd("d", 1, dateRst(2 * i))
            End If
            
            '(休憩終了時間)
            dateRst(2 * i + 1) = CDate(DatePart("yyyy", dateRst(2 * i)) & "/" & DatePart("m", dateRst(2 * i)) & "/" & DatePart("d", dateRst(2 * i)) & " " & wRstEnd(i))
            If wRstSta(i) <= wRstEnd(i) Then
            Else
                '日付を跨ぐ場合+1日
                dateRst(2 * i + 1) = DateAdd("d", 1, dateRst(2 * i + 1))
            End If
        End If
        
    Next i
    
    '------------------------------------------------------------------------------
    '単価時間帯の残業時間を取得する場合
    If intOenFlg = 0 Then
        
        '(単価開始時間)
        dateFr = CDate(DatePart("yyyy", Now) & "/" & DatePart("m", Now) & "/" & DatePart("d", Now) & " " & strFr)
        If wDateStart <= strFr And strFr < "24:00" Then
        Else
            '日付を跨ぐ場合+1日
            dateFr = DateAdd("d", 1, dateFr)
        End If
        
        '(単価終了時間)
        dateTo = CDate(DatePart("yyyy", dateFr) & "/" & DatePart("m", dateFr) & "/" & DatePart("d", dateFr) & " " & strTo)
        If strFr <= strTo Then
        Else
            '日付を跨ぐ場合+1日
            dateTo = DateAdd("d", 1, dateTo)
        End If
    
    '1:応援時間の残業時間取得
    Else
        
        '(応援開始時間)
        dateFr = CDate(DatePart("yyyy", dateStart) & "/" & DatePart("m", dateStart) & "/" & DatePart("d", dateStart) & " " & strFr)
        If strStart <= strFr And strFr < "24:00" Then
        Else
            '日付を跨ぐ場合+1日
            dateFr = DateAdd("d", 1, dateFr)
        End If
        
        '(応援終了時間)
        dateTo = CDate(DatePart("yyyy", dateFr) & "/" & DatePart("m", dateFr) & "/" & DatePart("d", dateFr) & " " & strTo)
        If strFr <= strTo Then
        Else
            '日付を跨ぐ場合+1日
            dateTo = DateAdd("d", 1, dateTo)
        End If
        
    End If
    
    '日跨ぎ用
    dateFr2 = DateAdd("d", 1, dateFr)
    dateTo2 = DateAdd("d", 1, dateTo)
    '------------------------------------------------------------------------------
    
    '■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■
    
'--残業時間取得--
    '単価時間が勤務時間外
'    If Format(dateStart, "yyyymmdd") = Format(dateEnd, "yyyymmdd") And ((dateFr < dateStart And dateTo <= dateStart) Or (dateEnd <= dateFr And dateEnd < dateTo)) Or _
'       Format(dateStart, "yyyymmdd") < Format(dateEnd, "yyyymmdd") And ((dateFr < dateStart And dateTo <= dateStart) And (dateEnd <= dateFr2 And dateEnd < dateTo2)) Then
    If (dateFr < dateStart And dateTo <= dateStart) Or (dateEnd <= dateFr And dateEnd < dateTo) Or _
       Format(dateStart, "yyyymmdd") < Format(dateEnd, "yyyymmdd") And ((dateFr < dateStart And dateTo <= dateStart) And (dateEnd <= dateFr2 And dateEnd < dateTo2)) Then
        Exit Function
    End If

    wWorkTime = 0
    WorkTime = 0
    WorkTime2 = 0
    
'--単価の時間帯が２つに分かれている(上図参照)
'    If Format(dateStart, "yyyymmdd") < Format(dateEnd, "yyyymmdd") And _
'       dateFr <= dateStart And dateStart <= dateTo And _
'       dateFr2 <= dateEnd And dateEnd <= dateTo2 Then
    If dateFr <= dateStart And dateStart <= dateTo And _
       dateFr2 <= dateEnd And dateEnd <= dateTo2 Then
       
        '休憩時間取得
        RestTime = 0
        For i = 0 To 2
            RestTime = RestTime + cfGetRestTime(dateStart, dateTo, dateRst(i * 2), dateRst((i * 2) + 1))
        Next i
        '実働時間取得
        WorkTime = WorkTime + ((CCur(dateTo - dateStart) * 24 * 60) \ 60) + (((CCur(dateTo - dateStart) * 24 * 60) Mod 60) / 60) - RestTime
        WorkTime2 = WorkTime

        '休憩時間取得
        RestTime = 0
        For i = 0 To 2
            RestTime = RestTime + cfGetRestTime(dateTo, dateFr2, dateRst(i * 2), dateRst((i * 2) + 1))
        Next i
        '実働時間取得
        wWorkTime = wWorkTime + ((CCur(dateFr2 - dateTo) * 24 * 60) \ 60) + (((CCur(dateFr2 - dateTo) * 24 * 60) Mod 60) / 60) - RestTime

        '休憩時間取得
        RestTime = 0
        For i = 0 To 2
            RestTime = RestTime + cfGetRestTime(dateFr2, dateEnd, dateRst(i * 2), dateRst((i * 2) + 1))
        Next i
        '実働時間取得
        WorkTime = WorkTime + ((CCur(dateEnd - dateFr2) * 24 * 60) \ 60) + (((CCur(dateEnd - dateFr2) * 24 * 60) Mod 60) / 60) - RestTime

    Else
'--単価時間が労働開始時間を含む
        If dateFr <= dateStart And dateStart < dateTo Then
            If dateTo <= dateEnd Then
            
                '休憩時間取得
                RestTime = 0
                For i = 0 To 2
                    RestTime = RestTime + cfGetRestTime(dateStart, dateTo, dateRst(i * 2), dateRst((i * 2) + 1))
                Next i
                '実働時間取得
                WorkTime = WorkTime + ((CCur(dateTo - dateStart) * 24 * 60) \ 60) + (((CCur(dateTo - dateStart) * 24 * 60) Mod 60) / 60) - RestTime
                
            Else
            
                '休憩時間取得
                RestTime = 0
                For i = 0 To 2
                    RestTime = RestTime + cfGetRestTime(dateStart, dateEnd, dateRst(i * 2), dateRst((i * 2) + 1))
                Next i
                '実働時間取得
                WorkTime = WorkTime + ((CCur(dateEnd - dateStart) * 24 * 60) \ 60) + (((CCur(dateEnd - dateStart) * 24 * 60) Mod 60) / 60) - RestTime
                
            End If
        Else
        
            '休憩時間取得
            RestTime = 0
            For i = 0 To 2
                RestTime = RestTime + cfGetRestTime(dateStart, dateFr, dateRst(i * 2), dateRst((i * 2) + 1))
            Next i
            '実働時間取得
            wWorkTime = wWorkTime + ((CCur(dateFr - dateStart) * 24 * 60) \ 60) + (((CCur(dateFr - dateStart) * 24 * 60) Mod 60) / 60) - RestTime
        
'--単価時間が労働終了時間を含む
            If dateEnd < dateTo Then
            
                '休憩時間取得
                RestTime = 0
                For i = 0 To 2
                    RestTime = RestTime + cfGetRestTime(dateFr, dateEnd, dateRst(i * 2), dateRst((i * 2) + 1))
                Next i
                '実働時間取得
                WorkTime = WorkTime + ((CCur(dateEnd - dateFr) * 24 * 60) \ 60) + (((CCur(dateEnd - dateFr) * 24 * 60) Mod 60) / 60) - RestTime
                
            Else
            
                '休憩時間取得
                RestTime = 0
                For i = 0 To 2
                    RestTime = RestTime + cfGetRestTime(dateFr, dateTo, dateRst(i * 2), dateRst((i * 2) + 1))
                Next i
                '実働時間取得
                WorkTime = WorkTime + ((CCur(dateTo - dateFr) * 24 * 60) \ 60) + (((CCur(dateTo - dateFr) * 24 * 60) Mod 60) / 60) - RestTime
    
            End If
        End If
    
    End If



    '//////////////////////////////////////////////////////////////////////////////

    '実働時間と基本勤務時間の比較
    If KihonKinmu < WorkTime + wWorkTime Then
        If dateFr <= dateStart And dateStart <= dateTo And _
           dateFr2 <= dateEnd And dateEnd <= dateTo2 Then     '単価の時間帯が２つに分かれている
'    If Format(dateStart, "yyyymmdd") < Format(dateEnd, "yyyymmdd") And _
'       dateFr <= dateStart And dateStart <= dateTo And _
'       dateFr2 <= dateEnd And dateEnd <= dateTo2 Then     '単価の時間帯が２つに分かれている
            If KihonKinmu < WorkTime2 Then
                cfGetZangyo = WorkTime - KihonKinmu
            ElseIf WorkTime2 <= KihonKinmu And KihonKinmu <= WorkTime2 + wWorkTime Then
                cfGetZangyo = WorkTime - WorkTime2
            ElseIf WorkTime2 + wWorkTime < KihonKinmu And KihonKinmu <= wWorkTime + WorkTime Then
                cfGetZangyo = WorkTime + wWorkTime - KihonKinmu
            End If
        Else
            If wWorkTime >= KihonKinmu Then
                cfGetZangyo = WorkTime
            ElseIf KihonKinmu <= wWorkTime + WorkTime Then
                cfGetZangyo = WorkTime + wWorkTime - KihonKinmu
            End If
        End If
    End If

    Exit Function

'*------------------*
'*   異常終了処理   *
'*------------------*
ErrorHandler:
    cfGetZangyo = 0
    
    On Error GoTo 0
End Function

Public Function cfGetRestTime(dateFr As Date, dateTo As Date, dateRstS As Date, dateRstE As Date) As Currency
'************************************************************************
'*  関数名　　: Public Function cfGetRestTime() As Currency
'*  版数　　　: 001
'*  機能概要　: 単価毎の休憩時間を取得
'*  引数　　　: strFr:単価開始時間,strTo:単価終了時間,strRst:休憩開始時間,strRstE:休憩終了時間
'*  戻り値　　: 休憩時間(エラー時は0を返す)
'*  備考　　　:
'*  更新履歴　: 2005/03/24 Ver 001 版数を001とする  by 土谷
'************************************************************************

    '***    ｴﾗｰ処理ﾙｰﾁﾝ(ErrorHandler)を有効にする  ***
    
    On Error GoTo ErrorHandler

    cfGetRestTime = 0

    If dateFr <= dateRstS And dateRstE <= dateTo Then                       '休憩時間が単価時間の範囲内
        '休憩終了時間 - 休憩開始時間
        cfGetRestTime = ((CCur(dateRstE - dateRstS) * 1440) \ 60) + (((CCur(dateRstE - dateRstS) * 1440) Mod 60) / 60)
    ElseIf dateRstS < dateFr And dateFr < dateRstE And dateRstE <= dateTo Then '休憩時間が単価開始時間を含む
        '休憩終了時間 - 単価開始時間
        cfGetRestTime = ((CCur(dateRstE - dateFr) * 1440) \ 60) + (((CCur(dateRstE - dateFr) * 1440) Mod 60) / 60)
    ElseIf dateRstS < dateTo And dateTo < dateRstE And dateFr <= dateRstS Then '休憩時間が単価終了時間を含む
        '単価終了時間 - 休憩開始時間
        cfGetRestTime = ((CCur(dateTo - dateRstS) * 1440) \ 60) + (((CCur(dateTo - dateRstS) * 1440) Mod 60) / 60)
    ElseIf dateRstS < dateFr And dateTo < dateRstE Then
        '単価終了時間 - 単価開始時間
        cfGetRestTime = ((CCur(dateTo - dateFr) * 1440) \ 60) + (((CCur(dateTo - dateFr) * 1440) Mod 60) / 60)
    End If
    
    Exit Function
'*------------------*
'*   異常終了処理   *
'*------------------*
ErrorHandler:
    cfGetRestTime = 0
    
    On Error GoTo 0
End Function

Public Function cfChkDakokuTime(ByVal pDakouSyukkin As String, ByVal pSyukkin As String, _
                                ByVal pDakouTaikin As String, ByVal pTaikin As String, _
                                ByVal pDakouRestS1 As String, ByVal pRestS1 As String, _
                                ByVal pDakouRestE1 As String, ByVal pRestE1 As String, _
                                ByVal pDakouRestS2 As String, ByVal pRestS2 As String, _
                                ByVal pDakouRestE2 As String, ByVal pRestE2 As String, _
                                ByVal pDakouRestS3 As String, ByVal pRestS3 As String, _
                                ByVal pDakouRestE3 As String, ByVal pRestE3 As String, _
                                ByVal pRnd As Integer, ByVal pFlg1 As Integer, ByVal pFlg2 As Integer, _
                                ByVal pRestRnd As Integer, ByVal pRestFlg1 As Integer, ByVal pRestFlg2 As Integer, _
                                ByRef pSyuseiFlg As Integer, ByRef pDakokuFlg As Integer) As Boolean
'************************************************************************
'*  関数名　　: Public Function cfChkDakokuTime() As boolean
'*  版数　　　: 001
'*  機能概要　: 打刻とのデータ乖離チェック
'*  引数　　　: apstrTime:丸める時間(hh:mm), apstrRnd:丸め単位,
'*            : apintFlg:丸め方向 (0:切上, 1:切捨)
'*  戻り値　　: True:打刻通り false:打刻データの修正
'*  備考　　　:
'*  更新履歴　: 2010/11/19 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xResult As Integer

'***    ｴﾗｰ処理ﾙｰﾁﾝ(ErrorHandler)を有効にする  ***
On Error GoTo ErrorHandler

    cfChkDakokuTime = False

    '出勤ﾁｪｯｸ
    xResult = cfCompareTime(pDakouSyukkin, pSyukkin, pRnd, pFlg1)
    Select Case xResult
    Case 0
    Case 1
        pSyuseiFlg = 1
    Case 2
        pDakokuFlg = 1
    Case Else
        Exit Function
    End Select
    If pSyuseiFlg = 1 And pDakokuFlg = 1 Then
        cfChkDakokuTime = True
        Exit Function
    End If
    
    '退勤ﾁｪｯｸ
    xResult = cfCompareTime(pDakouTaikin, pTaikin, pRnd, pFlg2)
    Select Case xResult
    Case 0
    Case 1
        pSyuseiFlg = 1
    Case 2
        pDakokuFlg = 1
    Case Else
        Exit Function
    End Select
    If pSyuseiFlg = 1 And pDakokuFlg = 1 Then
        cfChkDakokuTime = True
        Exit Function
    End If
    
    '休憩開始1ﾁｪｯｸ
    xResult = cfCompareTime(pDakouRestS1, pRestS1, pRestRnd, pRestFlg1)
    Select Case xResult
    Case 0
    Case 1
        pSyuseiFlg = 1
    Case 2
        pDakokuFlg = 1
    Case Else
        Exit Function
    End Select
    If pSyuseiFlg = 1 And pDakokuFlg = 1 Then
        cfChkDakokuTime = True
        Exit Function
    End If
    
    '休憩終了1ﾁｪｯｸ
    xResult = cfCompareTime(pDakouRestE1, pRestE1, pRestRnd, pRestFlg2)
    Select Case xResult
    Case 0
    Case 1
        pSyuseiFlg = 1
    Case 2
        pDakokuFlg = 1
    Case Else
        Exit Function
    End Select
    If pSyuseiFlg = 1 And pDakokuFlg = 1 Then
        cfChkDakokuTime = True
        Exit Function
    End If
    
    '休憩開始2ﾁｪｯｸ
    xResult = cfCompareTime(pDakouRestS2, pRestS3, pRestRnd, pRestFlg1)
    Select Case xResult
    Case 0
    Case 1
        pSyuseiFlg = 1
    Case 2
        pDakokuFlg = 1
    Case Else
        Exit Function
    End Select
    If pSyuseiFlg = 1 And pDakokuFlg = 1 Then
        cfChkDakokuTime = True
        Exit Function
    End If
    
    '休憩終了2ﾁｪｯｸ
    xResult = cfCompareTime(pDakouRestE2, pRestE2, pRestRnd, pRestFlg2)
    Select Case xResult
    Case 0
    Case 1
        pSyuseiFlg = 1
    Case 2
        pDakokuFlg = 1
    Case Else
        Exit Function
    End Select
    If pSyuseiFlg = 1 And pDakokuFlg = 1 Then
        cfChkDakokuTime = True
        Exit Function
    End If
    
    '休憩開始3ﾁｪｯｸ
    xResult = cfCompareTime(pDakouRestS2, pRestS3, pRestRnd, pRestFlg1)
    Select Case xResult
    Case 0
    Case 1
        pSyuseiFlg = 1
    Case 2
        pDakokuFlg = 1
    Case Else
        Exit Function
    End Select
    If pSyuseiFlg = 1 And pDakokuFlg = 1 Then
        cfChkDakokuTime = True
        Exit Function
    End If
    
    '休憩終了3ﾁｪｯｸ
    xResult = cfCompareTime(pDakouRestE3, pRestE3, pRestRnd, pRestFlg2)
    Select Case xResult
    Case 0
    Case 1
        pSyuseiFlg = 1
    Case 2
        pDakokuFlg = 1
    Case Else
        Exit Function
    End Select
    If pSyuseiFlg = 1 And pDakokuFlg = 1 Then
        cfChkDakokuTime = True
        Exit Function
    End If
    
    cfChkDakokuTime = True
    
    Exit Function
'*------------------*
'*   異常終了処理   *
'*------------------*
ErrorHandler:
    
    On Error GoTo 0
End Function

Public Function cfCompareTime(ByVal pDakokuTime As String, ByVal pTime As String, _
                              ByVal pRnd As Integer, ByVal pFlg As Integer _
                             ) As Integer
'************************************************************************
'*  関数名　　: Public Function cfChkDakokuTime() As boolean
'*  版数　　　: 001
'*  機能概要　: 打刻とのデータ乖離チェック
'*  引数　　　: pDakouTime:まるめ対象時間(hh:mm), pTime:丸める比較時間(hh:mm),
'*            : pRnd:丸め単位,pFlg:丸め方向 (0:切上, 1:切捨)
'*  戻り値　　: 0:打刻通り 1:打刻データの修正 99:エラー
'*  備考　　　:
'*  更新履歴　: 2010/11/19 Ver 001 版数を001とする  by 山村
'************************************************************************

Dim xCompTime As String '丸め後の時間

'***    ｴﾗｰ処理ﾙｰﾁﾝ(ErrorHandler)を有効にする  ***
On Error GoTo ErrorHandler

    cfCompareTime = 99

     '入力ﾁｪｯｸ(打刻なし、勤務データなし)
    If pDakokuTime = "" And pTime = "" Then
        cfCompareTime = 0
        Exit Function
    End If
   
    '入力ﾁｪｯｸ(打刻なし、勤務データ有)
    If pDakokuTime = "" And pTime <> "" Then
        cfCompareTime = 2
        Exit Function
    End If
    
    '入力ﾁｪｯｸ(打刻有、勤務データなし)
    If pDakokuTime <> "" And pTime = "" Then
        cfCompareTime = 1
        Exit Function
    End If
    
    '入力ﾁｪｯｸ(打刻有、勤務データ有)
    If pDakokuTime <> "" And pTime <> "" Then
        xCompTime = cfRoundTime(pDakokuTime, pRnd, pFlg, False)
        If xCompTime = pTime Then
            cfCompareTime = 0
        Else
            cfCompareTime = 1
        End If
        Exit Function
    End If
    
    Exit Function
'*------------------*
'*   異常終了処理   *
'*------------------*
ErrorHandler:
    
    On Error GoTo 0
End Function


'◆□◆□◆□◆□◆□◆□◆□◆□◆□◆□◆□◆□　テスト用　◆□◆□◆□◆□◆□◆□◆□◆□◆□◆□◆□◆□◆□◆□


Public Sub asDispTimeTbl(xTemp() As Integer)
Dim xIdx As Long
Dim xIdx2 As Long
    
    ReDim Preserve agstrTimeTable(UBound(xTemp, 1), UBound(xTemp, 2))
    
    For xIdx = 0 To UBound(xTemp, 2)
        For xIdx2 = 0 To UBound(xTemp, 1)
            agstrTimeTable(xIdx2, xIdx) = CStr(xTemp(xIdx2, xIdx))
        Next
    Next

'    frmTimeTbl.Show (vbModal)
End Sub

Public Sub asDispTimeTblLng(xTemp() As Long)
Dim xIdx As Long
Dim xIdx2 As Long
    
    ReDim Preserve agstrTimeTable(UBound(xTemp, 1), UBound(xTemp, 2))
    
    For xIdx = 0 To UBound(xTemp, 2)
        For xIdx2 = 0 To UBound(xTemp, 1)
            agstrTimeTable(xIdx2, xIdx) = CStr(xTemp(xIdx2, xIdx))
        Next
    Next

'    frmTimeTbl2.Show (vbModal)
End Sub


