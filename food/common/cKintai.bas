Attribute VB_Name = "cKintai"
Option Explicit
Option Base 0
'************************************************************************
'* プログラム名 : 共通関数（勤怠関連)
'* 更新履歴     : Rev 7.2.16 初版 山村
'*              : Rev 11.2.7 休憩の開始と終了が同時刻の場合のバグ修正 by 土井
'*    　        : Rev 11.5.16 単価時間設定:UP金額の場合、正しい単価が適用されていないバグ修正 by M.Iiduka
'*    　        : Rev 12.9.11 例外データ判断処理追加 by M.鈴木
'*              : Rev 17.7.24【保守対応】退勤まるめの設定が反映されるよう修正(help-886) by 末永
'*              : Rev 18.3.20 No.18_010 日別実働時間作成処理の改善対応(s-840) by 末永
'************************************************************************

Public Const PUB_SYA_BASETAN As Integer = 0     '基本単価
Public Const PUB_SYA_TANKA1 As Integer = 1      '単価1
Public Const PUB_SYA_TANKA2 As Integer = 2      '単価2
Public Const PUB_SYA_TANKA3 As Integer = 3      '単価3
Public Const PUB_SYA_TANKA4 As Integer = 4      '単価4
Public Const PUB_SYA_KINMU As Integer = 5       '基本勤務時間
Public Const PUB_SYA_KINMUSTA As Integer = 6    '基本開始時間
Public Const PUB_SYA_KINMUEND As Integer = 7    '基本終了時間
Public Const PUB_SYA_NIKKYU As Integer = 8      '日給
Public Const PUB_SYA_TEKIYO As Integer = 9      '単価適用区分
Public Const PUB_SYA_KYUKBN As Integer = 10     '給与区分
Public Const PUB_SYA_SYAKBN As Integer = 11     '社員区分
Public Const PUB_SYA_KANRI As Integer = 12      '出退勤管理区分
Public Const PUB_SYA_LAST As Integer = 12       '最終列

Public Const PUB_TAN_TANSTA1 As Integer = 0     '単価1開始時間
Public Const PUB_TAN_TANSTA2 As Integer = 1     '単価2開始時間
Public Const PUB_TAN_TANSTA3 As Integer = 2     '単価3開始時間
Public Const PUB_TAN_TANSTA4 As Integer = 3     '単価4開始時間
Public Const PUB_TAN_SINYA1 As Integer = 4      '深夜区分1
Public Const PUB_TAN_SINYA2 As Integer = 5      '深夜区分2
Public Const PUB_TAN_SINYA3 As Integer = 6      '深夜区分3
Public Const PUB_TAN_SINYA4 As Integer = 7      '深夜区分4
Public Const PUB_TAN_BASEUP As Integer = 8      '基本単価UP設定
Public Const PUB_TAN_TAN1UP As Integer = 9      '単価1UP設定
Public Const PUB_TAN_TAN2UP As Integer = 10     '単価2UP設定
Public Const PUB_TAN_TAN3UP As Integer = 11     '単価3UP設定
Public Const PUB_TAN_TAN4UP As Integer = 12     '単価4UP設定
Public Const PUB_TAN_ZANUP As Integer = 13      '残業UP設定
Public Const PUB_TAN_BASEUPKBN As Integer = 14  '基本単価UP設定区分
Public Const PUB_TAN_TAN1UPKBN As Integer = 15  '単価1UP設定区分
Public Const PUB_TAN_TAN2UPKBN As Integer = 16  '単価2UP設定区分
Public Const PUB_TAN_TAN3UPKBN As Integer = 17  '単価3UP設定区分
Public Const PUB_TAN_TAN4UPKBN As Integer = 18  '単価4UP設定区分
Public Const PUB_TAN_ZANUPKBN As Integer = 19   '残業UP設定区分
Public Const PUB_TAN_DATEFROM As Integer = 20   '特殊日付FROM
Public Const PUB_TAN_DATETO As Integer = 21     '特殊日付TO
Public Const PUB_TAN_TOKUTANUP As Integer = 22  '特定単価UP区分
Public Const PUB_TAN_TEKIYO As Integer = 23     '適用区分
Public Const PUB_TAN_DATE As Integer = 24       '日付
Public Const PUB_TAN_KIGYO As Integer = 25      '企業
Public Const PUB_TAN_TENPO As Integer = 26      '店舗
Public Const PUB_TAN_LAST As Integer = 26       '最終列

Public Const PUB_KIHON_GATUDO_FLG As Integer = 0
Public Const PUB_KIHON_SHIMEBI As Integer = 1
Public Const PUB_KIHON_GATUDO_FLG_PA As Integer = 2
Public Const PUB_KIHON_SHIMEBI_PA As Integer = 3
Public Const PUB_KIHON_KINGAKU_HASU As Integer = 4
Public Const PUB_KIHON_ZINKENHI_MARUME As Integer = 5
Public Const PUB_KIHON_ZINKENHI_TEKIYO As Integer = 6
Public Const PUB_KIHON_SHUKKIN As Integer = 7
Public Const PUB_KIHON_REST As Integer = 8
Public Const PUB_KIHON_TAIKIN As Integer = 9

Public Function cfGetTankaJikan(ByVal pKigyo As Currency, ByVal pTenpo As Long, ByVal pDate As String, ByVal pSyukuKbn As String, ByRef rTankaTime() As String)
'************************************************************************
'*  関数名　　: cfGetTankaJikan()
'*  版数　　　: 001
'*  機能概要　: 特定日付の単価設定を返す
'*  引数　　　: pKigyo:企業CD, pTenpo:店舗CD, pDate:日付
'*  戻り値　　: rTankaTime(配列):時間設定
'*  備考　　　:
'*  更新履歴　: 2007/02/13 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xSql As String              'SQL
Dim xCnt As Integer             'Temp
Dim xSettei() As String         '単価時間設定参照組織
Dim xTankaTime() As String      '単価時間設定格納(全適用区分)
Dim xIdx As Integer             'INDEX
Dim xCol As Integer             'INDEX
Dim xTemp As Variant

    cfGetTankaJikan = SQL_NG
    
    'SELECT(企業設定)
    xSql = "SELECT TOP 1 2 設定区分,企業CD,業態CD,店舗CD FROM M_単価時間設定"
    xSql = xSql & " WHERE 企業CD=" & pKigyo & " AND 業態CD=0 AND 店舗CD=0"
    xSql = xSql & " GROUP BY 企業CD,業態CD,店舗CD"
    'UNION(業態設定)
    xSql = xSql & " UNION SELECT TOP 1 1 設定区分,企業CD,業態CD,店舗CD FROM M_単価時間設定"
    xSql = xSql & " WHERE 企業CD=" & pKigyo & " AND 業態CD IN (SELECT 業態CD FROM M_店舗 WHERE 企業CD=" & pKigyo & " AND 店舗CD=" & pTenpo & ") AND 店舗CD=0"
    xSql = xSql & " GROUP BY 企業CD,業態CD,店舗CD"
    'UNION(店舗設定)
    xSql = xSql & " UNION SELECT TOP 1 0 設定区分,企業CD,業態CD,店舗CD FROM M_単価時間設定"
    xSql = xSql & " WHERE 企業CD=" & pKigyo & " AND 店舗CD=" & pTenpo
    xSql = xSql & " GROUP BY 企業CD,業態CD,店舗CD"
    'ORDER BY
    xSql = xSql & " ORDER BY 1"
    
    '単価時間設定のﾃﾞｰﾀﾁｪｯｸ(2:企業設定のみ,1:業態設定有,0:店舗設定有)
    Select Case cDaoSel2Mem(xSql, xSettei)
    Case SQL_SUCCESS
        '単価時間設定取得(SELECT)
        xSql = " SELECT"
        xSql = xSql & " 単価1開始時間"
        xSql = xSql & ",単価2開始時間"
        xSql = xSql & ",単価3開始時間"
        xSql = xSql & ",単価4開始時間"
        xSql = xSql & ",深夜区分1"
        xSql = xSql & ",深夜区分2"
        xSql = xSql & ",深夜区分3"
        xSql = xSql & ",深夜区分4"
        xSql = xSql & ",基本単価UP設定"
        xSql = xSql & ",単価1UP設定"
        xSql = xSql & ",単価2UP設定"
        xSql = xSql & ",単価3UP設定"
        xSql = xSql & ",単価4UP設定"
        xSql = xSql & ",残業UP設定"
        xSql = xSql & ",基本単価UP設定区分"
        xSql = xSql & ",単価1UP設定区分"
        xSql = xSql & ",単価2UP設定区分"
        xSql = xSql & ",単価3UP設定区分"
        xSql = xSql & ",単価4UP設定区分"
        xSql = xSql & ",残業UP設定区分"
        xSql = xSql & ",特殊日付FROM"
        xSql = xSql & ",特殊日付TO"
        xSql = xSql & ",特定単価UP区分"
        xSql = xSql & ",適用区分"
        'FROM
        xSql = xSql & " FROM M_単価時間設定"
        'WHERE
        xSql = xSql & " WHERE 企業CD=" & xSettei(1, 0)
        xSql = xSql & " AND 業態CD=" & xSettei(2, 0)
        xSql = xSql & " AND 店舗CD=" & xSettei(3, 0)
        'ORDER
        xSql = xSql & " ORDER BY 適用区分 DESC"
    Case SQL_NG
        Exit Function
    Case SQL_DATA_NONE
        'ﾃﾞｰﾀ無時はM_勤怠基本より取得(SELECT)
        xSql = " SELECT"
        xSql = xSql & " 単価1開始時間"
        xSql = xSql & ",単価2開始時間"
        xSql = xSql & ",単価3開始時間"
        xSql = xSql & ",単価4開始時間"
        xSql = xSql & ",深夜区分1"
        xSql = xSql & ",深夜区分2"
        xSql = xSql & ",深夜区分3"
        xSql = xSql & ",深夜区分4"
        xSql = xSql & ",0 基本単価UP設定"
        xSql = xSql & ",0 単価1UP設定"
        xSql = xSql & ",0 単価2UP設定"
        xSql = xSql & ",0 単価3UP設定"
        xSql = xSql & ",0 単価4UP設定"
        xSql = xSql & ",0 残業UP設定"
        xSql = xSql & ",0 基本単価UP設定区分"
        xSql = xSql & ",0 単価1UP設定区分"
        xSql = xSql & ",0 単価2UP設定区分"
        xSql = xSql & ",0 単価3UP設定区分"
        xSql = xSql & ",0 単価4UP設定区分"
        xSql = xSql & ",0 残業UP設定区分"
        xSql = xSql & ",'' 特殊日付FROM"
        xSql = xSql & ",'' 特殊日付TO"
        xSql = xSql & ",0 特定単価UP区分"
        xSql = xSql & ",0 適用区分"
        'FROM
        xSql = xSql & " FROM M_勤怠基本"
        'WHERE
        xSql = xSql & " WHERE 企業CD=" & pKigyo
    End Select

    Select Case cDaoSel2Mem(xSql, xTankaTime)
    Case SQL_SUCCESS
        For xIdx = 0 To UBound(xTankaTime, 2)
            Select Case CInt(xTankaTime(PUB_TAN_TEKIYO, xIdx))  '適用区分ﾁｪｯｸ
            Case 3, 4, 5 'SP1～SP3
                If xTankaTime(PUB_TAN_DATEFROM, xIdx) <= xTankaTime(PUB_TAN_DATETO, xIdx) Then
                'FROM<TO
                    If xTankaTime(PUB_TAN_DATEFROM, xIdx) <= Right(pDate, 5) And xTankaTime(PUB_TAN_DATETO, xIdx) >= Right(pDate, 5) Then Exit For 'SP対象期間
                Else
                'FROM>TO
                    If xTankaTime(PUB_TAN_DATEFROM, xIdx) <= Right(pDate, 5) Then Exit For 'SP対象期間
                    If xTankaTime(PUB_TAN_DATETO, xIdx) >= Right(pDate, 5) Then Exit For 'SP対象期間
                End If
            Case 2
                '祝日ﾁｪｯｸ
                Select Case pSyukuKbn
                Case "1"
                    If Weekday(pDate) <> 1 Then
                        If cDaoGetData("M_祝祭日", "年月日", "年月日='" & pDate & "'", xTemp) = True Then
                             Exit For
                        End If
                    Else
                        Exit For    '日曜日
                    End If
                Case ""
                '祝日ではない
                    If Weekday(pDate) = 1 Then
                        Exit For    '日曜日
                    End If
                Case Else
                '祝日
                    Exit For
                End Select
            Case 1
                '土曜日ﾁｪｯｸ
                If Weekday(pDate) = 7 Then Exit For '土曜日
            Case Else
                Exit For
            End Select
        Next
        xCnt = cGetArrayCount(rTankaTime)
        ReDim Preserve rTankaTime(PUB_TAN_LAST, xCnt)
        For xCol = 0 To PUB_TAN_TEKIYO
            rTankaTime(xCol, xCnt) = xTankaTime(xCol, xIdx)
        Next
        rTankaTime(PUB_TAN_DATE, xCnt) = pDate
        rTankaTime(PUB_TAN_KIGYO, xCnt) = pKigyo
        rTankaTime(PUB_TAN_TENPO, xCnt) = pTenpo
    Case SQL_NG
        Exit Function
    Case SQL_DATA_NONE
        cfGetTankaJikan = SQL_DATA_NONE
        Exit Function
    End Select
    
    cfGetTankaJikan = SQL_SUCCESS

End Function

Public Function cfGetKintaiKihon(ByVal pKigyo As Currency, ByVal pTenpo As Long, ByRef rKintaiKihon() As String)
'************************************************************************
'*  関数名　　: cfGetKintaiKihon()
'*  版数　　　: 001
'*  機能概要　: 店舗単位で勤怠基本マスタ取得（FC設定を見るか否か判断）
'*  引数　　　: pKigyo:企業CD, pTenpo:店舗CD,
'*  戻り値　　: rKintaiKihon(配列):勤怠基本(店舗ごとに)
'*  備考　　　:
'*  更新履歴　: 2012/01/09 Rev 12.1.9 新規作成 by M.Iiduka
'*            : Rev 17.7.24【保守対応】退勤まるめの設定が反映されるよう修正(help-886) by 末永
'************************************************************************
Dim xSql As String              'SQL
Dim xTankaFCFlag As Integer     'FC設定を加味する必要があるかどうか
Dim xWork() As String           '格納

    cfGetKintaiKihon = SQL_NG
    
    '--------------------------------------------------
    ' FC設定加味の必要性を判断 ⇒ FC店舗設定がたっている店舗が無ければ加味する必要なし
    '--------------------------------------------------
    xTankaFCFlag = 0
    xSql = ""
    xSql = xSql & "SELECT TOP 1 M_店舗.FCｵｰﾅｰ企業CD"
    xSql = xSql & "  FROM M_店舗"
    xSql = xSql & " INNER JOIN"
    xSql = xSql & "       M_企業修正"
    xSql = xSql & "    ON M_店舗.FCｵｰﾅｰ企業CD = M_企業修正.企業CD"
    xSql = xSql & "   AND M_企業修正.FC店舗設定 = 1"
    xSql = xSql & " WHERE M_店舗.企業CD = " & pKigyo
    If CStr(pTenpo) <> "" Then
        xSql = xSql & "   AND M_店舗.店舗CD = " & pTenpo
    End If
    'SQL実行
    Select Case cDaoSel2Mem(xSql, xWork)
        Case SQL_NG
            Exit Function
        Case SQL_SUCCESS
            xTankaFCFlag = 1
    End Select
    
    '■勤怠基本マスタデータ取得
    xSql = "SELECT"
    xSql = xSql & " 月度ﾌﾗｸﾞ"
    xSql = xSql & ",締日"
    xSql = xSql & ",月度ﾌﾗｸﾞPA"
    xSql = xSql & ",締日PA"
    xSql = xSql & ",金額計算端数"
    xSql = xSql & ",人件費まるめ区分"
    xSql = xSql & ",人件費適用区分"
    xSql = xSql & ",出勤時間"
    xSql = xSql & ",休憩時間"
    xSql = xSql & ",退勤時間"
    xSql = xSql & " FROM M_勤怠基本"
    If xTankaFCFlag = 1 Then
        'オーナー企業の勤怠基本データ保持
        xSql = xSql & " WHERE 企業CD = " & CLng(xWork(0, 0))
    Else
        '自企業の勤怠基本データ保持
        xSql = xSql & " WHERE 企業CD = " & pKigyo
    End If
    'SQL実行
    Select Case cDaoSel2Mem(xSql, rKintaiKihon)
        Case SQL_NG
            Exit Function
    End Select
    
    cfGetKintaiKihon = SQL_SUCCESS
    
End Function

Public Function cfGetTankaJikanNew(ByVal pKigyo As Currency, ByVal pTenpo As Long, ByVal pDate As String, ByRef rTankaTime() As String)
'************************************************************************
'*  関数名　　: cfGetTankaJikanNew()
'*  版数　　　: 001
'*  機能概要　: 特定日付の単価設定を返す(新勤怠シフト対応版)
'*  引数　　　: pKigyo:企業CD, pTenpo:店舗CD, pDate:日付
'*  戻り値　　: rTankaTime(配列):時間設定
'*  備考　　　:
'*  更新履歴　: 2012/01/09 Rev 12.1.9 新規作成 by M.Iiduka
'************************************************************************
Dim xSql As String              'SQL
Dim xCnt As Integer             'Temp
Dim xCreateDate As String       '作成日時
Dim xTankaRirekiFlag As Integer '履歴を加味する必要があるかどうか
Dim xTankaFCFlag As Integer     'FC設定を加味する必要があるかどうか
Dim xSettei() As String         '単価時間設定参照組織
Dim xTankaTime() As String      '単価時間設定格納(全適用区分)
Dim xWork() As String           '格納
Dim xIdx As Integer             'INDEX
Dim xCol As Integer             'INDEX
Dim xTemp As Variant

    cfGetTankaJikanNew = SQL_NG
    
    xCreateDate = Format(Now, "yyyy/mm/dd hh:nn:ss")
    
    '--------------------------------------------------
    ' 履歴加味の必要性を判断 ⇒ 履歴管理対象が無ければ加味する必要なし
    '--------------------------------------------------
    xTankaRirekiFlag = 0
    xSql = ""
    xSql = xSql & "SELECT TOP 1 M_店舗.企業CD"
    xSql = xSql & "  FROM M_店舗"
    xSql = xSql & " INNER JOIN"
    xSql = xSql & "       M_企業修正"
    xSql = xSql & "    ON M_店舗.企業CD = M_企業修正.企業CD"
    xSql = xSql & "  LEFT JOIN"
    xSql = xSql & "       M_企業修正 M_企業修正FC"
    xSql = xSql & "    ON M_店舗.FCｵｰﾅｰ企業CD = M_企業修正FC.企業CD"
    xSql = xSql & "   AND M_企業修正FC.FC店舗設定 = 1"
    xSql = xSql & " WHERE M_店舗.企業CD = " & pKigyo
    xSql = xSql & "   AND IsNull(M_企業修正FC.単価時間適用日付使用ﾌﾗｸﾞ, M_企業修正.単価時間適用日付使用ﾌﾗｸﾞ) = 1"
    If CStr(pTenpo) <> "" Then
        xSql = xSql & "   AND M_店舗.店舗CD = " & pTenpo
    End If
    'SQL実行
    Select Case cDaoSel2Mem(xSql, xWork)
        Case SQL_NG
            Exit Function
        Case SQL_SUCCESS
            xTankaRirekiFlag = 1
    End Select
    
    '--------------------------------------------------
    ' FC設定加味の必要性を判断 ⇒ FC店舗設定がたっている店舗が無ければ加味する必要なし
    '--------------------------------------------------
    xTankaFCFlag = 0
    xSql = ""
    xSql = xSql & "SELECT TOP 1 M_店舗.FCｵｰﾅｰ企業CD"
    xSql = xSql & "  FROM M_店舗"
    xSql = xSql & " INNER JOIN"
    xSql = xSql & "       M_企業修正"
    xSql = xSql & "    ON M_店舗.FCｵｰﾅｰ企業CD = M_企業修正.企業CD"
    xSql = xSql & "   AND M_企業修正.FC店舗設定 = 1"
    xSql = xSql & " WHERE M_店舗.企業CD = " & pKigyo
    If CStr(pTenpo) <> "" Then
        xSql = xSql & "   AND M_店舗.店舗CD = " & pTenpo
    End If
    'SQL実行
    Select Case cDaoSel2Mem(xSql, xWork)
        Case SQL_NG
            Exit Function
        Case SQL_SUCCESS
            xTankaFCFlag = 1
    End Select
    
    '--------------------------------------------------
    ' ワーク削除
    '--------------------------------------------------
    'WM_単価時間設定
    xSql = ""
    xSql = xSql & "DELETE "
    xSql = xSql & "  FROM WM_単価時間設定"
    xSql = xSql & " WHERE SESSIONID =  'gbp070'"
    xSql = xSql & "   AND 作成日時 = '" & xCreateDate & "'"
    'SQL実行
    If Not (cAdoExecSql(xSql, False)) Then 'SQL実行
        Exit Function
    End If
    'WM_単価時間設定SUB
    xSql = ""
    xSql = xSql & "DELETE "
    xSql = xSql & "  FROM WM_単価時間設定SUB"
    xSql = xSql & " WHERE SESSIONID =  'gbp070'"
    xSql = xSql & "   AND 作成日時 = '" & xCreateDate & "'"
    'SQL実行
    If Not (cAdoExecSql(xSql, False)) Then 'SQL実行
        Exit Function
    End If
    
    '--------------------------------------------------
    ' WM_単価時間設定SUBにワークデータ登録
    '   履歴考慮・日付考慮（土日、祝祭日、SP） ※設定のみ取得
    '--------------------------------------------------
    xSql = ""
    xSql = xSql & "INSERT INTO WM_単価時間設定SUB"
    xSql = xSql & "     ( SESSIONID"
    xSql = xSql & "     , 作成日時"
    xSql = xSql & "     , 企業CD"
    xSql = xSql & "     , 業態CD"
    xSql = xSql & "     , 店舗CD"
    xSql = xSql & "     , 年月日"
    xSql = xSql & "     , 適用区分"
    xSql = xSql & "     , 単価1開始時間, 単価1UP設定, 単価1UP設定区分, 深夜区分1"
    xSql = xSql & "     , 単価2開始時間, 単価2UP設定, 単価2UP設定区分, 深夜区分2"
    xSql = xSql & "     , 単価3開始時間, 単価3UP設定, 単価3UP設定区分, 深夜区分3"
    xSql = xSql & "     , 単価4開始時間, 単価4UP設定, 単価4UP設定区分, 深夜区分4"
    xSql = xSql & "     , 残業UP設定"
    xSql = xSql & "     , 残業UP設定区分"
    xSql = xSql & "     , 基本単価UP設定"
    xSql = xSql & "     , 基本単価UP設定区分"
    xSql = xSql & "     , 特定単価UP区分"
    xSql = xSql & ") "
    xSql = xSql & "SELECT 'gbp070'"
    xSql = xSql & "     ,'" & xCreateDate & "'"
    xSql = xSql & "     , WK_単価時間2.企業CD"
    xSql = xSql & "     , WK_単価時間2.業態CD"
    xSql = xSql & "     , WK_単価時間2.店舗CD"
    xSql = xSql & "     , WK_単価時間2.年月日"
    xSql = xSql & "     , WK_単価時間2.適用区分"
    xSql = xSql & "     , 単価1開始時間, 単価1UP設定, 単価1UP設定区分, 深夜区分1"
    xSql = xSql & "     , 単価2開始時間, 単価2UP設定, 単価2UP設定区分, 深夜区分2"
    xSql = xSql & "     , 単価3開始時間, 単価3UP設定, 単価3UP設定区分, 深夜区分3"
    xSql = xSql & "     , 単価4開始時間, 単価4UP設定, 単価4UP設定区分, 深夜区分4"
    xSql = xSql & "     , 残業UP設定"
    xSql = xSql & "     , 残業UP設定区分"
    xSql = xSql & "     , 基本単価UP設定"
    xSql = xSql & "     , 基本単価UP設定区分"
    xSql = xSql & "     , 特定単価UP区分"
    xSql = xSql & "  FROM (SELECT 企業CD"
    xSql = xSql & "             , 業態CD"
    xSql = xSql & "             , 店舗CD"
    xSql = xSql & "             , 年月日"
    xSql = xSql & "             , MIN(優先順) 優先順"
    xSql = xSql & "          FROM (SELECT (CASE WHEN (    (CASE WHEN LEN(LEFT(WK_単価時間設定.年月日,5) + ISNULL(特殊日付FROM,'')) = 5"
    xSql = xSql & "                                             THEN '0000/00/00'"
    xSql = xSql & "                                             ELSE LEFT(WK_単価時間設定.年月日,5) + 特殊日付FROM"
    xSql = xSql & "                                         END ) <= WK_単価時間設定.年月日"
    xSql = xSql & "                                   AND (CASE WHEN LEN(LEFT(WK_単価時間設定.年月日,5) + ISNULL(特殊日付TO,''))=5"
    xSql = xSql & "                                             THEN '0000/00/00'"
    xSql = xSql & "                                             ELSE (CASE WHEN 特殊日付FROM > 特殊日付TO"
    xSql = xSql & "                                                        THEN CONVERT(VARCHAR,LEFT(WK_単価時間設定.年月日,4) + 1) + '/' + 特殊日付TO"
    xSql = xSql & "                                                        ELSE LEFT(WK_単価時間設定.年月日,5) + 特殊日付TO"
    xSql = xSql & "                                                    END )"
    xSql = xSql & "                                         END ) >= WK_単価時間設定.年月日"
    xSql = xSql & "                                  )"
    xSql = xSql & "                             THEN 1 "
    xSql = xSql & "                             ELSE (CASE WHEN M_祝祭日.年月日 IS NOT NULL AND 適用区分 = 2"
    xSql = xSql & "                                        THEN 2"
    xSql = xSql & "                                        ELSE (CASE WHEN M_祝祭日.年月日 IS NOT NULL AND 適用区分 = 1"
    xSql = xSql & "                                                   THEN 9 "
    xSql = xSql & "                                                   ELSE (CASE WHEN M_祝祭日.年月日 IS NOT NULL AND 適用区分 = 0"
    xSql = xSql & "                                                              THEN 3 "
    xSql = xSql & "                                                              ELSE (CASE WHEN DATEPART(w, WK_単価時間設定.年月日)=1 AND 適用区分 = 2"
    xSql = xSql & "                                                                         THEN 2"
    xSql = xSql & "                                                                         ELSE (CASE WHEN DATEPART(w, WK_単価時間設定.年月日)=1 AND 適用区分<>2 AND 適用区分<>0"
    xSql = xSql & "                                                                                    THEN 9 "
    xSql = xSql & "                                                                                    ELSE (CASE WHEN DATEPART(w, WK_単価時間設定.年月日)=7 AND 適用区分=1"
    xSql = xSql & "                                                                                               THEN 2 "
    xSql = xSql & "                                                                                               ELSE (CASE WHEN DATEPART(w, WK_単価時間設定.年月日)=7 AND 適用区分<>1 AND 適用区分<>0"
    xSql = xSql & "                                                                                                          THEN 9 "
    xSql = xSql & "                                                                                                          ELSE (CASE WHEN 適用区分=0"
    xSql = xSql & "                                                                                                                     THEN 3"
    xSql = xSql & "                                                                                                                     ELSE 9"
    xSql = xSql & "                                                                                                                 END )"
    xSql = xSql & "                                                                                                      END )"
    xSql = xSql & "                                                                                           END )"
    xSql = xSql & "                                                                                END )"
    xSql = xSql & "                                                                     END )"
    xSql = xSql & "                                                          END )"
    xSql = xSql & "                                               END )"
    xSql = xSql & "                                    END )"
    xSql = xSql & "                         END ) AS 優先順"
    xSql = xSql & "                     , 企業CD"
    xSql = xSql & "                     , 業態CD"
    xSql = xSql & "                     , 店舗CD"
    xSql = xSql & "                     , WK_単価時間設定.年月日"
    xSql = xSql & "                     , 適用区分"
    xSql = xSql & "                  FROM (SELECT M_単価時間設定.企業CD"
    xSql = xSql & "                             , M_単価時間設定.業態CD"
    xSql = xSql & "                             , M_単価時間設定.店舗CD"
    xSql = xSql & "                             , M_単価時間設定.適用区分"
    xSql = xSql & "                             , M_単価時間設定.特殊日付FROM"
    xSql = xSql & "                             , M_単価時間設定.特殊日付TO"
    xSql = xSql & "                             , Z_年月日.年月日"
    xSql = xSql & "                          FROM (SELECT 年月日 FROM Z_年月日 WHERE 年月日 = '" & pDate & "') Z_年月日"
    xSql = xSql & "                             , M_単価時間設定"
    xSql = xSql & "                         WHERE 企業CD = " & pKigyo
    If CStr(pTenpo) <> "" Then
        xSql = xSql & "                           AND 店舗CD IN (" & pTenpo & ", 0)"
    End If
    If xTankaRirekiFlag = 1 Then
        xSql = xSql & "                           AND Not Exists (SELECT 'X'"
        xSql = xSql & "                                             FROM M_単価時間設定_履歴"
        xSql = xSql & "                                            WHERE M_単価時間設定_履歴.企業CD = M_単価時間設定.企業CD"
        xSql = xSql & "                                              AND Z_年月日.年月日 >= M_単価時間設定_履歴.適用開始日付"
        xSql = xSql & "                                              AND Z_年月日.年月日 <= M_単価時間設定_履歴.適用終了日付"
        xSql = xSql & "                                          )"
        xSql = xSql & "                         UNION ALL"
        xSql = xSql & "                        SELECT M_単価時間設定_履歴.企業CD"
        xSql = xSql & "                             , M_単価時間設定_履歴.業態CD"
        xSql = xSql & "                             , M_単価時間設定_履歴.店舗CD"
        xSql = xSql & "                             , M_単価時間設定_履歴.適用区分"
        xSql = xSql & "                             , M_単価時間設定_履歴.特殊日付FROM"
        xSql = xSql & "                             , M_単価時間設定_履歴.特殊日付TO"
        xSql = xSql & "                             , Z_年月日.年月日"
        xSql = xSql & "                          FROM (SELECT 年月日 FROM Z_年月日 WHERE 年月日 = '" & pDate & "') Z_年月日"
        xSql = xSql & "                             , M_単価時間設定_履歴"
        xSql = xSql & "                         WHERE 企業CD = " & pKigyo
        If CStr(pTenpo) <> "" Then
            xSql = xSql & "                           AND 店舗CD IN (" & pTenpo & ", 0)"
        End If
        xSql = xSql & "                           AND Z_年月日.年月日 >= M_単価時間設定_履歴.適用開始日付"
        xSql = xSql & "                           AND Z_年月日.年月日 <= M_単価時間設定_履歴.適用終了日付"
    End If
    xSql = xSql & "                         GROUP BY"
    xSql = xSql & "                               企業CD"
    xSql = xSql & "                             , 業態CD"
    xSql = xSql & "                             , 店舗CD"
    xSql = xSql & "                             , 適用区分"
    xSql = xSql & "                             , 特殊日付FROM"
    xSql = xSql & "                             , 特殊日付TO"
    xSql = xSql & "                             , 年月日"
    xSql = xSql & "                        ) WK_単価時間設定"
    xSql = xSql & "                   LEFT JOIN"
    xSql = xSql & "                        M_祝祭日"
    xSql = xSql & "                     ON M_祝祭日.年月日 = WK_単価時間設定.年月日"
    xSql = xSql & "                  WHERE (CASE WHEN LEN(LEFT(WK_単価時間設定.年月日, 5) + ISNULL(特殊日付FROM, '')) = 5"
    xSql = xSql & "                              THEN '0000/00/00'"
    xSql = xSql & "                              ELSE LEFT(WK_単価時間設定.年月日,5) + 特殊日付FROM"
    xSql = xSql & "                          END ) <= WK_単価時間設定.年月日"
    xSql = xSql & "                    AND (CASE WHEN LEN(LEFT(WK_単価時間設定.年月日,5) + ISNULL(特殊日付TO,'')) = 5"
    xSql = xSql & "                              THEN '9999/99/99'"
    xSql = xSql & "                              ELSE (CASE WHEN 特殊日付FROM > 特殊日付TO"
    xSql = xSql & "                                         THEN CONVERT(VARCHAR,LEFT(WK_単価時間設定.年月日,4) + 1) + '/' + 特殊日付TO"
    xSql = xSql & "                                         ELSE LEFT(WK_単価時間設定.年月日, 5) + 特殊日付TO"
    xSql = xSql & "                                     END )"
    xSql = xSql & "                          END ) >= WK_単価時間設定.年月日"
    xSql = xSql & "               ) WK_単価時間 "
    xSql = xSql & "         GROUP BY"
    xSql = xSql & "               企業CD"
    xSql = xSql & "             , 業態CD"
    xSql = xSql & "             , 店舗CD"
    xSql = xSql & "             , 年月日"
    xSql = xSql & "       ) WK_単価時間1"
    xSql = xSql & " INNER JOIN"
    xSql = xSql & "       (SELECT (CASE WHEN (    (CASE WHEN LEN(LEFT(WK_単価時間設定.年月日,5) + ISNULL(特殊日付FROM,''))=5"
    xSql = xSql & "                                     THEN '0000/00/00'"
    xSql = xSql & "                                     ELSE LEFT(WK_単価時間設定.年月日,5) + 特殊日付FROM"
    xSql = xSql & "                                 END ) <= WK_単価時間設定.年月日"
    xSql = xSql & "                           AND (CASE WHEN LEN(LEFT(WK_単価時間設定.年月日,5) + ISNULL(特殊日付TO,''))=5"
    xSql = xSql & "                                     THEN '0000/00/00'"
    xSql = xSql & "                                     ELSE (CASE WHEN 特殊日付FROM > 特殊日付TO"
    xSql = xSql & "                                                THEN CONVERT(VARCHAR,LEFT(WK_単価時間設定.年月日,4) + 1) + '/' + 特殊日付TO"
    xSql = xSql & "                                                ELSE LEFT(WK_単価時間設定.年月日,5) + 特殊日付TO"
    xSql = xSql & "                                            END )"
    xSql = xSql & "                                 END ) >= WK_単価時間設定.年月日"
    xSql = xSql & "                          )"
    xSql = xSql & "                     THEN 1"
    xSql = xSql & "                     ELSE (CASE WHEN M_祝祭日.年月日 IS NOT NULL AND 適用区分=2"
    xSql = xSql & "                                THEN 2"
    xSql = xSql & "                                ELSE (CASE WHEN M_祝祭日.年月日 IS NOT NULL AND 適用区分=1"
    xSql = xSql & "                                           THEN 9 "
    xSql = xSql & "                                           ELSE (CASE WHEN M_祝祭日.年月日 IS NOT NULL AND 適用区分=0"
    xSql = xSql & "                                                      THEN 3 "
    xSql = xSql & "                                                      ELSE (CASE WHEN DATEPART(w, WK_単価時間設定.年月日)=1 AND 適用区分=2"
    xSql = xSql & "                                                                 THEN 2 "
    xSql = xSql & "                                                                 ELSE (CASE WHEN DATEPART(w, WK_単価時間設定.年月日)=1 AND 適用区分<>2 AND 適用区分<>0"
    xSql = xSql & "                                                                            THEN 9 "
    xSql = xSql & "                                                                            ELSE (CASE WHEN DATEPART(w, WK_単価時間設定.年月日)=7 AND 適用区分=1"
    xSql = xSql & "                                                                                       THEN 2 "
    xSql = xSql & "                                                                                       ELSE (CASE WHEN DATEPART(w, WK_単価時間設定.年月日)=7 AND 適用区分<>1 AND 適用区分<>0"
    xSql = xSql & "                                                                                                  THEN 9 "
    xSql = xSql & "                                                                                                  ELSE (CASE WHEN 適用区分=0"
    xSql = xSql & "                                                                                                             THEN 3"
    xSql = xSql & "                                                                                                             ELSE 9"
    xSql = xSql & "                                                                                                         END )"
    xSql = xSql & "                                                                                              END )"
    xSql = xSql & "                                                                                   END )"
    xSql = xSql & "                                                                        END )"
    xSql = xSql & "                                                             END )"
    xSql = xSql & "                                                  END )"
    xSql = xSql & "                                       END )"
    xSql = xSql & "                                 END )"
    xSql = xSql & "                 END ) AS 優先順"
    xSql = xSql & "             , 企業CD"
    xSql = xSql & "             , 業態CD"
    xSql = xSql & "             , 店舗CD"
    xSql = xSql & "             , 適用区分"
    xSql = xSql & "             , 単価1開始時間, 単価1UP設定, 単価1UP設定区分, 深夜区分1"
    xSql = xSql & "             , 単価2開始時間, 単価2UP設定, 単価2UP設定区分, 深夜区分2"
    xSql = xSql & "             , 単価3開始時間, 単価3UP設定, 単価3UP設定区分, 深夜区分3"
    xSql = xSql & "             , 単価4開始時間, 単価4UP設定, 単価4UP設定区分, 深夜区分4"
    xSql = xSql & "             , 残業UP設定"
    xSql = xSql & "             , 残業UP設定区分"
    xSql = xSql & "             , 基本単価UP設定"
    xSql = xSql & "             , 基本単価UP設定区分"
    xSql = xSql & "             , 特定単価UP区分"
    xSql = xSql & "             , WK_単価時間設定.年月日"
    xSql = xSql & "          FROM (SELECT 企業CD"
    xSql = xSql & "                     , 業態CD"
    xSql = xSql & "                     , 店舗CD"
    xSql = xSql & "                     , 適用区分"
    xSql = xSql & "                     , 特殊日付FROM"
    xSql = xSql & "                     , 特殊日付TO"
    xSql = xSql & "                     , 単価1開始時間, 単価1UP設定, 単価1UP設定区分, 深夜区分1"
    xSql = xSql & "                     , 単価2開始時間, 単価2UP設定, 単価2UP設定区分, 深夜区分2"
    xSql = xSql & "                     , 単価3開始時間, 単価3UP設定, 単価3UP設定区分, 深夜区分3"
    xSql = xSql & "                     , 単価4開始時間, 単価4UP設定, 単価4UP設定区分, 深夜区分4"
    xSql = xSql & "                     , 残業UP設定"
    xSql = xSql & "                     , 残業UP設定区分"
    xSql = xSql & "                     , 基本単価UP設定"
    xSql = xSql & "                     , 基本単価UP設定区分"
    xSql = xSql & "                     , 特定単価UP区分"
    xSql = xSql & "                     , Z_年月日.年月日"
    xSql = xSql & "                  FROM (SELECT 年月日 FROM Z_年月日 WHERE 年月日 = '" & pDate & "') Z_年月日"
    xSql = xSql & "                     , M_単価時間設定"
    xSql = xSql & "                 WHERE 企業CD = " & pKigyo
    If CStr(pTenpo) <> "" Then
        xSql = xSql & "                   AND 店舗CD IN (" & pTenpo & ", 0)"
    End If
    If xTankaRirekiFlag = 1 Then
        xSql = xSql & "                   AND Not Exists (SELECT 'X'"
        xSql = xSql & "                                     FROM M_単価時間設定_履歴"
        xSql = xSql & "                                    WHERE M_単価時間設定_履歴.企業CD = M_単価時間設定.企業CD"
        xSql = xSql & "                                      AND Z_年月日.年月日 >= M_単価時間設定_履歴.適用開始日付"
        xSql = xSql & "                                      AND Z_年月日.年月日 <= M_単価時間設定_履歴.適用終了日付"
        xSql = xSql & "                                  )"
        xSql = xSql & "                 UNION "
        xSql = xSql & "                SELECT 企業CD"
        xSql = xSql & "                     , 業態CD"
        xSql = xSql & "                     , 店舗CD"
        xSql = xSql & "                     , 適用区分"
        xSql = xSql & "                     , 特殊日付FROM"
        xSql = xSql & "                     , 特殊日付TO"
        xSql = xSql & "                     , 単価1開始時間, 単価1UP設定, 単価1UP設定区分, 深夜区分1"
        xSql = xSql & "                     , 単価2開始時間, 単価2UP設定, 単価2UP設定区分, 深夜区分2"
        xSql = xSql & "                     , 単価3開始時間, 単価3UP設定, 単価3UP設定区分, 深夜区分3"
        xSql = xSql & "                     , 単価4開始時間, 単価4UP設定, 単価4UP設定区分, 深夜区分4"
        xSql = xSql & "                     , 残業UP設定"
        xSql = xSql & "                     , 残業UP設定区分"
        xSql = xSql & "                     , 基本単価UP設定"
        xSql = xSql & "                     , 基本単価UP設定区分"
        xSql = xSql & "                     , 特定単価UP区分"
        xSql = xSql & "                     , Z_年月日.年月日"
        xSql = xSql & "                  FROM (SELECT 年月日 FROM Z_年月日 WHERE 年月日 = '" & pDate & "') Z_年月日"
        xSql = xSql & "                     , M_単価時間設定_履歴"
        xSql = xSql & "                 WHERE 企業CD = " & pKigyo
        If CStr(pTenpo) <> "" Then
            xSql = xSql & "                   AND 店舗CD IN (" & pTenpo & ", 0)"
        End If
        xSql = xSql & "                   AND Z_年月日.年月日 >= M_単価時間設定_履歴.適用開始日付"
        xSql = xSql & "                   AND Z_年月日.年月日 <= M_単価時間設定_履歴.適用終了日付"
    End If
    xSql = xSql & "                 GROUP BY"
    xSql = xSql & "                       企業CD"
    xSql = xSql & "                     , 業態CD"
    xSql = xSql & "                     , 店舗CD"
    xSql = xSql & "                     , 適用区分"
    xSql = xSql & "                     , 特殊日付FROM"
    xSql = xSql & "                     , 特殊日付TO"
    xSql = xSql & "                     , 単価1開始時間, 単価1UP設定, 単価1UP設定区分, 深夜区分1"
    xSql = xSql & "                     , 単価2開始時間, 単価2UP設定, 単価2UP設定区分, 深夜区分2"
    xSql = xSql & "                     , 単価3開始時間, 単価3UP設定, 単価3UP設定区分, 深夜区分3"
    xSql = xSql & "                     , 単価4開始時間, 単価4UP設定, 単価4UP設定区分, 深夜区分4"
    xSql = xSql & "                     , 残業UP設定"
    xSql = xSql & "                     , 残業UP設定区分"
    xSql = xSql & "                     , 基本単価UP設定"
    xSql = xSql & "                     , 基本単価UP設定区分"
    xSql = xSql & "                     , 特定単価UP区分"
    xSql = xSql & "                     , 年月日"
    xSql = xSql & "               ) WK_単価時間設定"
    xSql = xSql & "           LEFT JOIN"
    xSql = xSql & "                M_祝祭日"
    xSql = xSql & "             ON M_祝祭日.年月日 = WK_単価時間設定.年月日"
    xSql = xSql & "          WHERE (CASE WHEN LEN(LEFT(WK_単価時間設定.年月日,5) + ISNULL(特殊日付FROM,''))=5"
    xSql = xSql & "                      THEN '0000/00/00'"
    xSql = xSql & "                      ELSE LEFT(WK_単価時間設定.年月日,5) + 特殊日付FROM"
    xSql = xSql & "                  END ) <= WK_単価時間設定.年月日 "
    xSql = xSql & "            AND (CASE WHEN LEN(LEFT(WK_単価時間設定.年月日,5) + ISNULL(特殊日付TO,''))=5"
    xSql = xSql & "                      THEN '9999/99/99'"
    xSql = xSql & "                      ELSE (CASE WHEN 特殊日付FROM>特殊日付TO"
    xSql = xSql & "                                 THEN CONVERT(VARCHAR,LEFT(WK_単価時間設定.年月日,4) + 1) + '/' + 特殊日付TO"
    xSql = xSql & "                                 ELSE LEFT(WK_単価時間設定.年月日,5) + 特殊日付TO"
    xSql = xSql & "                             END )"
    xSql = xSql & "                  END ) >= WK_単価時間設定.年月日"
    xSql = xSql & "       ) WK_単価時間2 "
    xSql = xSql & "    ON WK_単価時間1.企業CD = WK_単価時間2.企業CD"
    xSql = xSql & "   AND WK_単価時間1.業態CD = WK_単価時間2.業態CD"
    xSql = xSql & "   AND WK_単価時間1.店舗CD = WK_単価時間2.店舗CD"
    xSql = xSql & "   AND WK_単価時間1.年月日 = WK_単価時間2.年月日"
    xSql = xSql & "   AND WK_単価時間1.優先順 = WK_単価時間2.優先順"
    
    'SQL実行
    If Not (cAdoExecSql(xSql, False)) Then 'SQL実行
        Exit Function
    End If

    '--------------------------------------------------
    ' WM_単価時間設定にワークデータ登録
    '   店舗ごとに取得、FC設定考慮【店舗⇒FC⇒業態⇒企業】
    '--------------------------------------------------
    xSql = ""
    xSql = xSql & "INSERT INTO WM_単価時間設定"
    xSql = xSql & "     ( SESSIONID"
    xSql = xSql & "     , 作成日時"
    xSql = xSql & "     , 年月日"
    xSql = xSql & "     , 企業CD"
    xSql = xSql & "     , 業態CD"
    xSql = xSql & "     , 店舗CD"
    xSql = xSql & "     , 適用区分"
    xSql = xSql & "     , 単価1開始時間, 単価1UP設定, 単価1UP設定区分, 深夜区分1"
    xSql = xSql & "     , 単価2開始時間, 単価2UP設定, 単価2UP設定区分, 深夜区分2"
    xSql = xSql & "     , 単価3開始時間, 単価3UP設定, 単価3UP設定区分, 深夜区分3"
    xSql = xSql & "     , 単価4開始時間, 単価4UP設定, 単価4UP設定区分, 深夜区分4"
    xSql = xSql & "     , 残業UP設定"
    xSql = xSql & "     , 残業UP設定区分"
    xSql = xSql & "     , 基本単価UP設定"
    xSql = xSql & "     , 基本単価UP設定区分"
    xSql = xSql & "     , 特定単価UP区分"
    xSql = xSql & ") "
    xSql = xSql & "SELECT 'gbp070'"
    xSql = xSql & "     , '" & xCreateDate & "'"
    xSql = xSql & "     , WM_単価時間設定_判断.年月日"
    xSql = xSql & "     , WM_単価時間設定_判断.企業CD"
    xSql = xSql & "     , WM_単価時間設定_判断.業態CD"
    xSql = xSql & "     , WM_単価時間設定_判断.店舗CD"
    If xTankaFCFlag = 1 Then
        xSql = xSql & "     , IsNull(WM_単価時間設定1.適用区分          , IsNull(WM_単価時間設定FC.適用区分          , IsNull(WM_単価時間設定2.適用区分          , WM_単価時間設定3.適用区分          ))) AS 適用区分"
        xSql = xSql & "     , IsNull(WM_単価時間設定1.単価1開始時間     , IsNull(WM_単価時間設定FC.単価1開始時間     , IsNull(WM_単価時間設定2.単価1開始時間     , WM_単価時間設定3.単価1開始時間     ))) AS 単価1開始時間"
        xSql = xSql & "     , IsNull(WM_単価時間設定1.単価1UP設定       , IsNull(WM_単価時間設定FC.単価1UP設定       , IsNull(WM_単価時間設定2.単価1UP設定       , WM_単価時間設定3.単価1UP設定       ))) AS 単価1UP設定"
        xSql = xSql & "     , IsNull(WM_単価時間設定1.単価1UP設定区分   , IsNull(WM_単価時間設定FC.単価1UP設定区分   , IsNull(WM_単価時間設定2.単価1UP設定区分   , WM_単価時間設定3.単価1UP設定区分   ))) AS 単価1UP設定区分"
        xSql = xSql & "     , IsNull(WM_単価時間設定1.深夜区分1         , IsNull(WM_単価時間設定FC.深夜区分1         , IsNull(WM_単価時間設定2.深夜区分1         , WM_単価時間設定3.深夜区分1         ))) AS 深夜区分1"
        xSql = xSql & "     , IsNull(WM_単価時間設定1.単価2開始時間     , IsNull(WM_単価時間設定FC.単価2開始時間     , IsNull(WM_単価時間設定2.単価2開始時間     , WM_単価時間設定3.単価2開始時間     ))) AS 単価2開始時間"
        xSql = xSql & "     , IsNull(WM_単価時間設定1.単価2UP設定       , IsNull(WM_単価時間設定FC.単価2UP設定       , IsNull(WM_単価時間設定2.単価2UP設定       , WM_単価時間設定3.単価2UP設定       ))) AS 単価2UP設定"
        xSql = xSql & "     , IsNull(WM_単価時間設定1.単価2UP設定区分   , IsNull(WM_単価時間設定FC.単価2UP設定区分   , IsNull(WM_単価時間設定2.単価2UP設定区分   , WM_単価時間設定3.単価2UP設定区分   ))) AS 単価2UP設定区分"
        xSql = xSql & "     , IsNull(WM_単価時間設定1.深夜区分2         , IsNull(WM_単価時間設定FC.深夜区分2         , IsNull(WM_単価時間設定2.深夜区分2         , WM_単価時間設定3.深夜区分2         ))) AS 深夜区分2"
        xSql = xSql & "     , IsNull(WM_単価時間設定1.単価3開始時間     , IsNull(WM_単価時間設定FC.単価3開始時間     , IsNull(WM_単価時間設定2.単価3開始時間     , WM_単価時間設定3.単価3開始時間     ))) AS 単価3開始時間"
        xSql = xSql & "     , IsNull(WM_単価時間設定1.単価3UP設定       , IsNull(WM_単価時間設定FC.単価3UP設定       , IsNull(WM_単価時間設定2.単価3UP設定       , WM_単価時間設定3.単価3UP設定       ))) AS 単価3UP設定"
        xSql = xSql & "     , IsNull(WM_単価時間設定1.単価3UP設定区分   , IsNull(WM_単価時間設定FC.単価3UP設定区分   , IsNull(WM_単価時間設定2.単価3UP設定区分   , WM_単価時間設定3.単価3UP設定区分   ))) AS 単価3UP設定区分"
        xSql = xSql & "     , IsNull(WM_単価時間設定1.深夜区分3         , IsNull(WM_単価時間設定FC.深夜区分3         , IsNull(WM_単価時間設定2.深夜区分3         , WM_単価時間設定3.深夜区分3         ))) AS 深夜区分3"
        xSql = xSql & "     , IsNull(WM_単価時間設定1.単価4開始時間     , IsNull(WM_単価時間設定FC.単価4開始時間     , IsNull(WM_単価時間設定2.単価4開始時間     , WM_単価時間設定3.単価4開始時間     ))) AS 単価4開始時間"
        xSql = xSql & "     , IsNull(WM_単価時間設定1.単価4UP設定       , IsNull(WM_単価時間設定FC.単価4UP設定       , IsNull(WM_単価時間設定2.単価4UP設定       , WM_単価時間設定3.単価4UP設定       ))) AS 単価4UP設定"
        xSql = xSql & "     , IsNull(WM_単価時間設定1.単価4UP設定区分   , IsNull(WM_単価時間設定FC.単価4UP設定区分   , IsNull(WM_単価時間設定2.単価4UP設定区分   , WM_単価時間設定3.単価4UP設定区分   ))) AS 単価4UP設定区分"
        xSql = xSql & "     , IsNull(WM_単価時間設定1.深夜区分4         , IsNull(WM_単価時間設定FC.深夜区分4         , IsNull(WM_単価時間設定2.深夜区分4         , WM_単価時間設定3.深夜区分4         ))) AS 深夜区分4"
        xSql = xSql & "     , IsNull(WM_単価時間設定1.残業UP設定        , IsNull(WM_単価時間設定FC.残業UP設定        , IsNull(WM_単価時間設定2.残業UP設定        , WM_単価時間設定3.残業UP設定        ))) AS 残業UP設定"
        xSql = xSql & "     , IsNull(WM_単価時間設定1.残業UP設定区分    , IsNull(WM_単価時間設定FC.残業UP設定区分    , IsNull(WM_単価時間設定2.残業UP設定区分    , WM_単価時間設定3.残業UP設定区分    ))) AS 残業UP設定区分"
        xSql = xSql & "     , IsNull(WM_単価時間設定1.基本単価UP設定    , IsNull(WM_単価時間設定FC.基本単価UP設定    , IsNull(WM_単価時間設定2.基本単価UP設定    , WM_単価時間設定3.基本単価UP設定    ))) AS 基本単価UP設定"
        xSql = xSql & "     , IsNull(WM_単価時間設定1.基本単価UP設定区分, IsNull(WM_単価時間設定FC.基本単価UP設定区分, IsNull(WM_単価時間設定2.基本単価UP設定区分, WM_単価時間設定3.基本単価UP設定区分))) AS 基本単価UP設定区分"
        xSql = xSql & "     , IsNull(WM_単価時間設定1.特定単価UP区分    , IsNull(WM_単価時間設定FC.特定単価UP区分    , IsNull(WM_単価時間設定2.特定単価UP区分    , WM_単価時間設定3.特定単価UP区分    ))) AS 特定単価UP区分"
    Else
        xSql = xSql & "     , IsNull(WM_単価時間設定1.適用区分          , IsNull(WM_単価時間設定2.適用区分          , WM_単価時間設定3.適用区分          )) AS 適用区分"
        xSql = xSql & "     , IsNull(WM_単価時間設定1.単価1開始時間     , IsNull(WM_単価時間設定2.単価1開始時間     , WM_単価時間設定3.単価1開始時間     )) AS 単価1開始時間"
        xSql = xSql & "     , IsNull(WM_単価時間設定1.単価1UP設定       , IsNull(WM_単価時間設定2.単価1UP設定       , WM_単価時間設定3.単価1UP設定       )) AS 単価1UP設定"
        xSql = xSql & "     , IsNull(WM_単価時間設定1.単価1UP設定区分   , IsNull(WM_単価時間設定2.単価1UP設定区分   , WM_単価時間設定3.単価1UP設定区分   )) AS 単価1UP設定区分"
        xSql = xSql & "     , IsNull(WM_単価時間設定1.深夜区分1         , IsNull(WM_単価時間設定2.深夜区分1         , WM_単価時間設定3.深夜区分1         )) AS 深夜区分1"
        xSql = xSql & "     , IsNull(WM_単価時間設定1.単価2開始時間     , IsNull(WM_単価時間設定2.単価2開始時間     , WM_単価時間設定3.単価2開始時間     )) AS 単価2開始時間"
        xSql = xSql & "     , IsNull(WM_単価時間設定1.単価2UP設定       , IsNull(WM_単価時間設定2.単価2UP設定       , WM_単価時間設定3.単価2UP設定       )) AS 単価2UP設定"
        xSql = xSql & "     , IsNull(WM_単価時間設定1.単価2UP設定区分   , IsNull(WM_単価時間設定2.単価2UP設定区分   , WM_単価時間設定3.単価2UP設定区分   )) AS 単価2UP設定区分"
        xSql = xSql & "     , IsNull(WM_単価時間設定1.深夜区分2         , IsNull(WM_単価時間設定2.深夜区分2         , WM_単価時間設定3.深夜区分2         )) AS 深夜区分2"
        xSql = xSql & "     , IsNull(WM_単価時間設定1.単価3開始時間     , IsNull(WM_単価時間設定2.単価3開始時間     , WM_単価時間設定3.単価3開始時間     )) AS 単価3開始時間"
        xSql = xSql & "     , IsNull(WM_単価時間設定1.単価3UP設定       , IsNull(WM_単価時間設定2.単価3UP設定       , WM_単価時間設定3.単価3UP設定       )) AS 単価3UP設定"
        xSql = xSql & "     , IsNull(WM_単価時間設定1.単価3UP設定区分   , IsNull(WM_単価時間設定2.単価3UP設定区分   , WM_単価時間設定3.単価3UP設定区分   )) AS 単価3UP設定区分"
        xSql = xSql & "     , IsNull(WM_単価時間設定1.深夜区分3         , IsNull(WM_単価時間設定2.深夜区分3         , WM_単価時間設定3.深夜区分3         )) AS 深夜区分3"
        xSql = xSql & "     , IsNull(WM_単価時間設定1.単価4開始時間     , IsNull(WM_単価時間設定2.単価4開始時間     , WM_単価時間設定3.単価4開始時間     )) AS 単価4開始時間"
        xSql = xSql & "     , IsNull(WM_単価時間設定1.単価4UP設定       , IsNull(WM_単価時間設定2.単価4UP設定       , WM_単価時間設定3.単価4UP設定       )) AS 単価4UP設定"
        xSql = xSql & "     , IsNull(WM_単価時間設定1.単価4UP設定区分   , IsNull(WM_単価時間設定2.単価4UP設定区分   , WM_単価時間設定3.単価4UP設定区分   )) AS 単価4UP設定区分"
        xSql = xSql & "     , IsNull(WM_単価時間設定1.深夜区分4         , IsNull(WM_単価時間設定2.深夜区分4         , WM_単価時間設定3.深夜区分4         )) AS 深夜区分4"
        xSql = xSql & "     , IsNull(WM_単価時間設定1.残業UP設定        , IsNull(WM_単価時間設定2.残業UP設定        , WM_単価時間設定3.残業UP設定        )) AS 残業UP設定"
        xSql = xSql & "     , IsNull(WM_単価時間設定1.残業UP設定区分    , IsNull(WM_単価時間設定2.残業UP設定区分    , WM_単価時間設定3.残業UP設定区分    )) AS 残業UP設定区分"
        xSql = xSql & "     , IsNull(WM_単価時間設定1.基本単価UP設定    , IsNull(WM_単価時間設定2.基本単価UP設定    , WM_単価時間設定3.基本単価UP設定    )) AS 基本単価UP設定"
        xSql = xSql & "     , IsNull(WM_単価時間設定1.基本単価UP設定区分, IsNull(WM_単価時間設定2.基本単価UP設定区分, WM_単価時間設定3.基本単価UP設定区分)) AS 基本単価UP設定区分"
        xSql = xSql & "     , IsNull(WM_単価時間設定1.特定単価UP区分    , IsNull(WM_単価時間設定2.特定単価UP区分    , WM_単価時間設定3.特定単価UP区分    )) AS 特定単価UP区分"
    End If
    xSql = xSql & "  FROM (SELECT WM_FC店舗.企業CD"
    xSql = xSql & "             , WM_FC店舗.業態CD"
    xSql = xSql & "             , WM_FC店舗.店舗CD"
    xSql = xSql & "             , WM_FC店舗.FC企業CD"
    xSql = xSql & "             , WM_FC店舗.年月日"
    xSql = xSql & "             , CASE WHEN WM_単価時間設定_店舗.企業CD IS NOT NULL"
    xSql = xSql & "                    THEN 1"
    xSql = xSql & "                    ELSE CASE WHEN WM_単価時間設定_業態.企業CD IS NOT NULL"
    xSql = xSql & "                              THEN 2"
    xSql = xSql & "                              ELSE 3"
    xSql = xSql & "                          END"
    xSql = xSql & "                END AS 判断ﾌﾗｸﾞ "
    xSql = xSql & "          FROM (SELECT M_店舗.企業CD"
    xSql = xSql & "                     , M_店舗.業態CD"
    xSql = xSql & "                     , M_店舗.店舗CD"
    xSql = xSql & "                     , IsNull(M_企業修正.企業CD, 0) AS FC企業CD"
    xSql = xSql & "                     , Z_年月日.年月日"
    xSql = xSql & "                  FROM (SELECT 年月日 FROM Z_年月日 WHERE 年月日 = '" & pDate & "') Z_年月日"
    xSql = xSql & "                     , M_店舗"
    xSql = xSql & "                  LEFT JOIN"
    xSql = xSql & "                       M_企業修正"
    xSql = xSql & "                    ON M_店舗.FCｵｰﾅｰ企業CD = M_企業修正.企業CD"
    xSql = xSql & "                   AND M_企業修正.FC店舗設定 = 1"
    xSql = xSql & "                 WHERE M_店舗.企業CD = " & pKigyo
    If CStr(pTenpo) <> "" Then
        xSql = xSql & "                   AND M_店舗.店舗CD IN (" & pTenpo & ")"
    End If
    xSql = xSql & "               ) WM_FC店舗 "
    xSql = xSql & "          LEFT JOIN"
    xSql = xSql & "               (SELECT 企業CD, 業態CD, 店舗CD, 年月日"
    xSql = xSql & "                  FROM WM_単価時間設定SUB"
    xSql = xSql & "                 WHERE SESSIONID = 'gbp070'"
    xSql = xSql & "                   AND 作成日時  = '" & xCreateDate & "'"
    xSql = xSql & "                   AND 業態CD    = 0"
    xSql = xSql & "                   AND 店舗CD    = 0"
    xSql = xSql & "                 GROUP BY"
    xSql = xSql & "                       企業CD, 業態CD, 店舗CD, 年月日"
    xSql = xSql & "               ) WM_単価時間設定_企業 "
    xSql = xSql & "            ON WM_FC店舗.企業CD = WM_単価時間設定_企業.企業CD "
    xSql = xSql & "           AND WM_FC店舗.年月日 = WM_単価時間設定_企業.年月日 "
    xSql = xSql & "          LEFT JOIN"
    xSql = xSql & "               (SELECT 企業CD, 業態CD, 店舗CD, 年月日"
    xSql = xSql & "                  FROM WM_単価時間設定SUB"
    xSql = xSql & "                 WHERE SESSIONID = 'gbp070'"
    xSql = xSql & "                   AND 作成日時  = '" & xCreateDate & "'"
    xSql = xSql & "                   AND 業態CD   <> 0"
    xSql = xSql & "                   AND 店舗CD    = 0"
    xSql = xSql & "                 GROUP BY"
    xSql = xSql & "                       企業CD, 業態CD, 店舗CD, 年月日"
    xSql = xSql & "               ) WM_単価時間設定_業態 "
    xSql = xSql & "            ON WM_FC店舗.企業CD = WM_単価時間設定_業態.企業CD "
    xSql = xSql & "           AND WM_FC店舗.業態CD = WM_単価時間設定_業態.業態CD "
    xSql = xSql & "           AND WM_FC店舗.年月日 = WM_単価時間設定_業態.年月日 "
    xSql = xSql & "          LEFT JOIN"
    xSql = xSql & "               (SELECT 企業CD, 業態CD, 店舗CD, 年月日"
    xSql = xSql & "                  FROM WM_単価時間設定SUB"
    xSql = xSql & "                 WHERE SESSIONID = 'gbp070'"
    xSql = xSql & "                   AND 作成日時  = '" & xCreateDate & "'"
    xSql = xSql & "                   AND 店舗CD   <> 0"
    xSql = xSql & "                 GROUP BY"
    xSql = xSql & "                       企業CD, 業態CD, 店舗CD, 年月日"
    xSql = xSql & "               ) WM_単価時間設定_店舗 "
    xSql = xSql & "            ON WM_FC店舗.企業CD = WM_単価時間設定_店舗.企業CD "
    xSql = xSql & "           AND WM_FC店舗.店舗CD = WM_単価時間設定_店舗.店舗CD "
    xSql = xSql & "           AND WM_FC店舗.年月日 = WM_単価時間設定_店舗.年月日 "
    xSql = xSql & "       ) WM_単価時間設定_判断 "
    xSql = xSql & "  LEFT JOIN"
    xSql = xSql & "       WM_単価時間設定SUB AS WM_単価時間設定1 "
    xSql = xSql & "    ON WM_単価時間設定_判断.判断ﾌﾗｸﾞ = 1 "
    xSql = xSql & "   AND WM_単価時間設定1.SESSIONID    = 'gbp070'"
    xSql = xSql & "   AND WM_単価時間設定1.作成日時     = '" & xCreateDate & "'"
    xSql = xSql & "   AND WM_単価時間設定_判断.企業CD   = WM_単価時間設定1.企業CD"
    xSql = xSql & "   AND WM_単価時間設定_判断.店舗CD   = WM_単価時間設定1.店舗CD"
    xSql = xSql & "   AND WM_単価時間設定_判断.年月日   = WM_単価時間設定1.年月日"
    xSql = xSql & "  LEFT JOIN"
    xSql = xSql & "       WM_単価時間設定SUB AS WM_単価時間設定2 "
    xSql = xSql & "    ON WM_単価時間設定_判断.判断ﾌﾗｸﾞ = 2 "
    xSql = xSql & "   AND WM_単価時間設定2.SESSIONID    = 'gbp070'"
    xSql = xSql & "   AND WM_単価時間設定2.作成日時     = '" & xCreateDate & "'"
    xSql = xSql & "   AND WM_単価時間設定_判断.企業CD   = WM_単価時間設定2.企業CD"
    xSql = xSql & "   AND WM_単価時間設定_判断.業態CD   = WM_単価時間設定2.業態CD"
    xSql = xSql & "   AND WM_単価時間設定_判断.年月日   = WM_単価時間設定2.年月日"
    xSql = xSql & "   AND WM_単価時間設定2.業態CD      <> 0 "
    xSql = xSql & "   AND WM_単価時間設定2.店舗CD       = 0 "
    xSql = xSql & "  LEFT JOIN"
    xSql = xSql & "       WM_単価時間設定SUB AS WM_単価時間設定3 "
    xSql = xSql & "    ON WM_単価時間設定_判断.判断ﾌﾗｸﾞ = 3 "
    xSql = xSql & "   AND WM_単価時間設定3.SESSIONID    = 'gbp070'"
    xSql = xSql & "   AND WM_単価時間設定3.作成日時     = '" & xCreateDate & "'"
    xSql = xSql & "   AND WM_単価時間設定_判断.企業CD   = WM_単価時間設定3.企業CD"
    xSql = xSql & "   AND WM_単価時間設定_判断.年月日   = WM_単価時間設定3.年月日"
    xSql = xSql & "   AND WM_単価時間設定3.業態CD       = 0 "
    xSql = xSql & "   AND WM_単価時間設定3.店舗CD       = 0 "
    If xTankaFCFlag = 1 Then
        'FC企業の設定を取得（履歴考慮・日付考慮（土日、祝祭日、SP））
        xSql = xSql & " LEFT JOIN "
        xSql = xSql & "      (SELECT WK_単価時間2.企業CD"
        xSql = xSql & "            , WK_単価時間2.業態CD"
        xSql = xSql & "            , WK_単価時間2.店舗CD"
        xSql = xSql & "            , WK_単価時間2.年月日"
        xSql = xSql & "            , WK_単価時間2.適用区分"
        xSql = xSql & "            , 単価1開始時間, 単価1UP設定, 単価1UP設定区分, 深夜区分1"
        xSql = xSql & "            , 単価2開始時間, 単価2UP設定, 単価2UP設定区分, 深夜区分2"
        xSql = xSql & "            , 単価3開始時間, 単価3UP設定, 単価3UP設定区分, 深夜区分3"
        xSql = xSql & "            , 単価4開始時間, 単価4UP設定, 単価4UP設定区分, 深夜区分4"
        xSql = xSql & "            , 残業UP設定"
        xSql = xSql & "            , 残業UP設定区分"
        xSql = xSql & "            , 基本単価UP設定"
        xSql = xSql & "            , 基本単価UP設定区分"
        xSql = xSql & "            , 特定単価UP区分"
        xSql = xSql & "         FROM (SELECT 企業CD"
        xSql = xSql & "                    , 業態CD"
        xSql = xSql & "                    , 店舗CD"
        xSql = xSql & "                    , 年月日"
        xSql = xSql & "                    , MIN(優先順) 優先順"
        xSql = xSql & "                 FROM (SELECT CASE WHEN (    (CASE WHEN LEN(LEFT(WK_単価時間設定.年月日,5) + ISNULL(特殊日付FROM,''))=5"
        xSql = xSql & "                                                   THEN '0000/00/00'"
        xSql = xSql & "                                                   ELSE LEFT(WK_単価時間設定.年月日,5) + 特殊日付FROM"
        xSql = xSql & "                                               END ) <= WK_単価時間設定.年月日"
        xSql = xSql & "                                         AND (CASE WHEN LEN(LEFT(WK_単価時間設定.年月日,5) + ISNULL(特殊日付TO,''))=5"
        xSql = xSql & "                                                   THEN '0000/00/00'"
        xSql = xSql & "                                                   ELSE (CASE WHEN 特殊日付FROM > 特殊日付TO"
        xSql = xSql & "                                                              THEN CONVERT(VARCHAR,LEFT(WK_単価時間設定.年月日,4) + 1) + '/' + 特殊日付TO"
        xSql = xSql & "                                                              ELSE LEFT(WK_単価時間設定.年月日,5) + 特殊日付TO"
        xSql = xSql & "                                                          END )"
        xSql = xSql & "                                               END ) >= WK_単価時間設定.年月日"
        xSql = xSql & "                                        )"
        xSql = xSql & "                                   THEN 1"
        xSql = xSql & "                                   ELSE (CASE WHEN M_祝祭日.年月日 IS NOT NULL AND 適用区分=2"
        xSql = xSql & "                                              THEN 2 "
        xSql = xSql & "                                              ELSE (CASE WHEN M_祝祭日.年月日 IS NOT NULL AND 適用区分=1"
        xSql = xSql & "                                                         THEN 9 "
        xSql = xSql & "                                                         ELSE (CASE WHEN M_祝祭日.年月日 IS NOT NULL AND 適用区分=0"
        xSql = xSql & "                                                                    THEN 3 "
        xSql = xSql & "                                                                    ELSE (CASE WHEN DATEPART(w, WK_単価時間設定.年月日)=1 AND 適用区分=2"
        xSql = xSql & "                                                                               THEN 2 "
        xSql = xSql & "                                                                               ELSE (CASE WHEN DATEPART(w, WK_単価時間設定.年月日)=1 AND 適用区分<>2 AND 適用区分<>0"
        xSql = xSql & "                                                                                          THEN 9 "
        xSql = xSql & "                                                                                          ELSE (CASE WHEN DATEPART(w, WK_単価時間設定.年月日)=7 AND 適用区分=1"
        xSql = xSql & "                                                                                                     THEN 2 "
        xSql = xSql & "                                                                                                     ELSE (CASE WHEN DATEPART(w, WK_単価時間設定.年月日)=7 AND 適用区分<>1 AND 適用区分<>0"
        xSql = xSql & "                                                                                                                THEN 9 "
        xSql = xSql & "                                                                                                                ELSE (CASE WHEN 適用区分=0"
        xSql = xSql & "                                                                                                                           THEN 3"
        xSql = xSql & "                                                                                                                           ELSE 9"
        xSql = xSql & "                                                                                                                       END )"
        xSql = xSql & "                                                                                                            END )"
        xSql = xSql & "                                                                                                 END )"
        xSql = xSql & "                                                                                      END )"
        xSql = xSql & "                                                                           END )"
        xSql = xSql & "                                                                END )"
        xSql = xSql & "                                                     END )"
        xSql = xSql & "                                          END )"
        xSql = xSql & "                               END AS 優先順 "
        xSql = xSql & "                            , 企業CD"
        xSql = xSql & "                            , 業態CD"
        xSql = xSql & "                            , 店舗CD"
        xSql = xSql & "                            , WK_単価時間設定.年月日"
        xSql = xSql & "                         FROM (SELECT 企業CD"
        xSql = xSql & "                                    , 業態CD"
        xSql = xSql & "                                    , 店舗CD"
        xSql = xSql & "                                    , 適用区分"
        xSql = xSql & "                                    , 特殊日付FROM"
        xSql = xSql & "                                    , 特殊日付TO"
        xSql = xSql & "                                    , Z_年月日.年月日"
        xSql = xSql & "                                 FROM (SELECT 年月日 FROM Z_年月日 WHERE 年月日 = '" & pDate & "') Z_年月日"
        xSql = xSql & "                                    , M_単価時間設定"
        xSql = xSql & "                                WHERE 店舗CD = 0"
        xSql = xSql & "                                  AND 業態CD = 0 "
        If xTankaRirekiFlag = 1 Then
            xSql = xSql & "                                  AND Not Exists (SELECT 'X'"
            xSql = xSql & "                                                    FROM M_単価時間設定_履歴"
            xSql = xSql & "                                                   WHERE M_単価時間設定_履歴.企業CD = M_単価時間設定.企業CD"
            xSql = xSql & "                                                     AND Z_年月日.年月日 >= M_単価時間設定_履歴.適用開始日付"
            xSql = xSql & "                                                     AND Z_年月日.年月日 <= M_単価時間設定_履歴.適用終了日付"
            xSql = xSql & "                                                 )"
            xSql = xSql & "                                UNION "
            xSql = xSql & "                               SELECT 企業CD"
            xSql = xSql & "                                    , 業態CD"
            xSql = xSql & "                                    , 店舗CD"
            xSql = xSql & "                                    , 適用区分"
            xSql = xSql & "                                    , 特殊日付FROM"
            xSql = xSql & "                                    , 特殊日付TO"
            xSql = xSql & "                                    , Z_年月日.年月日"
            xSql = xSql & "                                 FROM (SELECT 年月日 FROM Z_年月日 WHERE 年月日 = '" & pDate & "') Z_年月日"
            xSql = xSql & "                                    , M_単価時間設定_履歴"
            xSql = xSql & "                                WHERE 店舗CD = 0"
            xSql = xSql & "                                  AND 業態CD = 0"
            xSql = xSql & "                                  AND Z_年月日.年月日 >= M_単価時間設定_履歴.適用開始日付"
            xSql = xSql & "                                  AND Z_年月日.年月日 <= M_単価時間設定_履歴.適用終了日付"
        End If
        xSql = xSql & "                                GROUP BY"
        xSql = xSql & "                                      企業CD"
        xSql = xSql & "                                    , 業態CD"
        xSql = xSql & "                                    , 店舗CD"
        xSql = xSql & "                                    , 適用区分"
        xSql = xSql & "                                    , 特殊日付FROM"
        xSql = xSql & "                                    , 特殊日付TO"
        xSql = xSql & "                                    , 年月日"
        xSql = xSql & "                              ) WK_単価時間設定"
        xSql = xSql & "                         LEFT JOIN"
        xSql = xSql & "                              M_祝祭日"
        xSql = xSql & "                           ON M_祝祭日.年月日 = WK_単価時間設定.年月日"
        xSql = xSql & "                        WHERE (CASE WHEN LEN(LEFT(WK_単価時間設定.年月日,5) + ISNULL(特殊日付FROM,''))=5"
        xSql = xSql & "                                    THEN '0000/00/00'"
        xSql = xSql & "                                    ELSE LEFT(WK_単価時間設定.年月日,5) + 特殊日付FROM"
        xSql = xSql & "                                END ) <= WK_単価時間設定.年月日"
        xSql = xSql & "                          AND (CASE WHEN LEN(LEFT(WK_単価時間設定.年月日,5) + ISNULL(特殊日付TO,''))=5"
        xSql = xSql & "                                    THEN '9999/99/99'"
        xSql = xSql & "                                    ELSE (CASE WHEN 特殊日付FROM > 特殊日付TO"
        xSql = xSql & "                                               THEN CONVERT(VARCHAR,LEFT(WK_単価時間設定.年月日,4) + 1) + '/' + 特殊日付TO"
        xSql = xSql & "                                               ELSE LEFT(WK_単価時間設定.年月日,5) + 特殊日付TO"
        xSql = xSql & "                                           END )"
        xSql = xSql & "                                END ) >= WK_単価時間設定.年月日"
        xSql = xSql & "                      ) WK_単価時間 "
        xSql = xSql & "                GROUP BY"
        xSql = xSql & "                      企業CD"
        xSql = xSql & "                    , 業態CD"
        xSql = xSql & "                    , 店舗CD"
        xSql = xSql & "                    , 年月日"
        xSql = xSql & "              ) WK_単価時間1 "
        xSql = xSql & "        INNER JOIN"
        xSql = xSql & "              (SELECT CASE WHEN (    (CASE WHEN LEN(LEFT(WK_単価時間設定.年月日,5) + ISNULL(特殊日付FROM,''))=5"
        xSql = xSql & "                                           THEN '0000/00/00'"
        xSql = xSql & "                                           ELSE LEFT(WK_単価時間設定.年月日,5) + 特殊日付FROM"
        xSql = xSql & "                                       END ) <= WK_単価時間設定.年月日 "
        xSql = xSql & "                                 AND (CASE WHEN LEN(LEFT(WK_単価時間設定.年月日,5) + ISNULL(特殊日付TO,''))=5"
        xSql = xSql & "                                           THEN '0000/00/00'"
        xSql = xSql & "                                           ELSE (CASE WHEN 特殊日付FROM > 特殊日付TO"
        xSql = xSql & "                                                      THEN CONVERT(VARCHAR,LEFT(WK_単価時間設定.年月日,4) + 1) + '/' + 特殊日付TO"
        xSql = xSql & "                                                      ELSE LEFT(WK_単価時間設定.年月日,5) + 特殊日付TO"
        xSql = xSql & "                                                  END )"
        xSql = xSql & "                                       END ) >= WK_単価時間設定.年月日"
        xSql = xSql & "                                ) "
        xSql = xSql & "                           THEN 1 "
        xSql = xSql & "                           ELSE (CASE WHEN M_祝祭日.年月日 IS NOT NULL AND 適用区分=2"
        xSql = xSql & "                                      THEN 2 "
        xSql = xSql & "                                      ELSE (CASE WHEN M_祝祭日.年月日 IS NOT NULL AND 適用区分=1"
        xSql = xSql & "                                                 THEN 9 "
        xSql = xSql & "                                                 ELSE (CASE WHEN M_祝祭日.年月日 IS NOT NULL AND 適用区分=0"
        xSql = xSql & "                                                            THEN 3 "
        xSql = xSql & "                                                            ELSE (CASE WHEN DATEPART(w, WK_単価時間設定.年月日)=1 AND 適用区分=2"
        xSql = xSql & "                                                                       THEN 2 "
        xSql = xSql & "                                                                       ELSE (CASE WHEN DATEPART(w, WK_単価時間設定.年月日)=1 AND 適用区分<>2 AND 適用区分<>0"
        xSql = xSql & "                                                                                  THEN 9 "
        xSql = xSql & "                                                                                  ELSE (CASE WHEN DATEPART(w, WK_単価時間設定.年月日)=7 AND 適用区分=1"
        xSql = xSql & "                                                                                             THEN 2 "
        xSql = xSql & "                                                                                             ELSE (CASE WHEN DATEPART(w, WK_単価時間設定.年月日)=7 AND 適用区分<>1 AND 適用区分<>0"
        xSql = xSql & "                                                                                                        THEN 9 "
        xSql = xSql & "                                                                                                        ELSE (CASE WHEN 適用区分=0"
        xSql = xSql & "                                                                                                                   THEN 3"
        xSql = xSql & "                                                                                                                   ELSE 9"
        xSql = xSql & "                                                                                                               END )"
        xSql = xSql & "                                                                                                    END )"
        xSql = xSql & "                                                                                         END )"
        xSql = xSql & "                                                                              END )"
        xSql = xSql & "                                                                   END )"
        xSql = xSql & "                                                        END )"
        xSql = xSql & "                                             END )"
        xSql = xSql & "                                  END )"
        xSql = xSql & "                            END 優先順"
        xSql = xSql & "                    , 企業CD"
        xSql = xSql & "                    , 業態CD"
        xSql = xSql & "                    , 店舗CD"
        xSql = xSql & "                    , WK_単価時間設定.年月日"
        xSql = xSql & "                    , 適用区分"
        xSql = xSql & "                    , 単価1開始時間, 単価1UP設定, 単価1UP設定区分, 深夜区分1"
        xSql = xSql & "                    , 単価2開始時間, 単価2UP設定, 単価2UP設定区分, 深夜区分2"
        xSql = xSql & "                    , 単価3開始時間, 単価3UP設定, 単価3UP設定区分, 深夜区分3"
        xSql = xSql & "                    , 単価4開始時間, 単価4UP設定, 単価4UP設定区分, 深夜区分4"
        xSql = xSql & "                    , 残業UP設定"
        xSql = xSql & "                    , 残業UP設定区分"
        xSql = xSql & "                    , 基本単価UP設定"
        xSql = xSql & "                    , 基本単価UP設定区分"
        xSql = xSql & "                    , 特定単価UP区分"
        xSql = xSql & "                 FROM (SELECT 企業CD"
        xSql = xSql & "                            , 業態CD"
        xSql = xSql & "                            , 店舗CD"
        xSql = xSql & "                            , 適用区分"
        xSql = xSql & "                            , 特殊日付FROM"
        xSql = xSql & "                            , 特殊日付TO "
        xSql = xSql & "                            , 単価1開始時間, 単価1UP設定, 単価1UP設定区分, 深夜区分1"
        xSql = xSql & "                            , 単価2開始時間, 単価2UP設定, 単価2UP設定区分, 深夜区分2"
        xSql = xSql & "                            , 単価3開始時間, 単価3UP設定, 単価3UP設定区分, 深夜区分3"
        xSql = xSql & "                            , 単価4開始時間, 単価4UP設定, 単価4UP設定区分, 深夜区分4"
        xSql = xSql & "                            , 残業UP設定"
        xSql = xSql & "                            , 残業UP設定区分"
        xSql = xSql & "                            , 基本単価UP設定"
        xSql = xSql & "                            , 基本単価UP設定区分"
        xSql = xSql & "                            , 特定単価UP区分"
        xSql = xSql & "                            , Z_年月日.年月日"
        xSql = xSql & "                         FROM (SELECT 年月日 FROM Z_年月日 WHERE 年月日 = '" & pDate & "') Z_年月日"
        xSql = xSql & "                            , M_単価時間設定"
        xSql = xSql & "                        WHERE 店舗CD = 0"
        xSql = xSql & "                          AND 業態CD = 0"
        If xTankaRirekiFlag = 1 Then
            xSql = xSql & "                          AND Not Exists (SELECT 'X'"
            xSql = xSql & "                                            FROM M_単価時間設定_履歴"
            xSql = xSql & "                                           WHERE M_単価時間設定_履歴.企業CD = M_単価時間設定.企業CD"
            xSql = xSql & "                                             AND Z_年月日.年月日 >= M_単価時間設定_履歴.適用開始日付"
            xSql = xSql & "                                             AND Z_年月日.年月日 <= M_単価時間設定_履歴.適用終了日付"
            xSql = xSql & "                                         )"
            xSql = xSql & "                        UNION "
            xSql = xSql & "                       SELECT 企業CD"
            xSql = xSql & "                            , 業態CD"
            xSql = xSql & "                            , 店舗CD"
            xSql = xSql & "                            , 適用区分"
            xSql = xSql & "                            , 特殊日付FROM"
            xSql = xSql & "                            , 特殊日付TO "
            xSql = xSql & "                            , 単価1開始時間,単価1UP設定,単価1UP設定区分,深夜区分1 "
            xSql = xSql & "                            , 単価2開始時間,単価2UP設定,単価2UP設定区分,深夜区分2 "
            xSql = xSql & "                            , 単価3開始時間,単価3UP設定,単価3UP設定区分,深夜区分3 "
            xSql = xSql & "                            , 単価4開始時間,単価4UP設定,単価4UP設定区分,深夜区分4 "
            xSql = xSql & "                            , 残業UP設定"
            xSql = xSql & "                            , 残業UP設定区分"
            xSql = xSql & "                            , 基本単価UP設定"
            xSql = xSql & "                            , 基本単価UP設定区分"
            xSql = xSql & "                            , 特定単価UP区分"
            xSql = xSql & "                            , Z_年月日.年月日"
            xSql = xSql & "                         FROM (SELECT 年月日 FROM Z_年月日 WHERE 年月日 = '" & pDate & "') Z_年月日"
            xSql = xSql & "                            , M_単価時間設定_履歴"
            xSql = xSql & "                        WHERE 店舗CD = 0"
            xSql = xSql & "                          AND 業態CD = 0"
            xSql = xSql & "                          AND Z_年月日.年月日 >= M_単価時間設定_履歴.適用開始日付"
            xSql = xSql & "                          AND Z_年月日.年月日 <= M_単価時間設定_履歴.適用終了日付"
        End If
        xSql = xSql & "                        GROUP BY"
        xSql = xSql & "                              企業CD"
        xSql = xSql & "                            , 業態CD"
        xSql = xSql & "                            , 店舗CD"
        xSql = xSql & "                            , 適用区分"
        xSql = xSql & "                            , 特殊日付FROM"
        xSql = xSql & "                            , 特殊日付TO"
        xSql = xSql & "                            , 単価1開始時間, 単価1UP設定, 単価1UP設定区分, 深夜区分1"
        xSql = xSql & "                            , 単価2開始時間, 単価2UP設定, 単価2UP設定区分, 深夜区分2"
        xSql = xSql & "                            , 単価3開始時間, 単価3UP設定, 単価3UP設定区分, 深夜区分3"
        xSql = xSql & "                            , 単価4開始時間, 単価4UP設定, 単価4UP設定区分, 深夜区分4"
        xSql = xSql & "                            , 残業UP設定"
        xSql = xSql & "                            , 残業UP設定区分"
        xSql = xSql & "                            , 基本単価UP設定"
        xSql = xSql & "                            , 基本単価UP設定区分"
        xSql = xSql & "                            , 特定単価UP区分"
        xSql = xSql & "                            , 年月日"
        xSql = xSql & "                      ) WK_単価時間設定"
        xSql = xSql & "                 LEFT JOIN"
        xSql = xSql & "                      M_祝祭日"
        xSql = xSql & "                   ON M_祝祭日.年月日 = WK_単価時間設定.年月日"
        xSql = xSql & "                WHERE (CASE WHEN LEN(LEFT(WK_単価時間設定.年月日,5) + ISNULL(特殊日付FROM,''))=5"
        xSql = xSql & "                            THEN '0000/00/00'"
        xSql = xSql & "                            ELSE LEFT(WK_単価時間設定.年月日,5) + 特殊日付FROM"
        xSql = xSql & "                        END ) <= WK_単価時間設定.年月日"
        xSql = xSql & "                  AND (CASE WHEN LEN(LEFT(WK_単価時間設定.年月日,5) + ISNULL(特殊日付TO,''))=5"
        xSql = xSql & "                            THEN '9999/99/99'"
        xSql = xSql & "                            ELSE (CASE WHEN 特殊日付FROM > 特殊日付TO"
        xSql = xSql & "                                       THEN CONVERT(VARCHAR,LEFT(WK_単価時間設定.年月日,4) + 1) + '/' + 特殊日付TO"
        xSql = xSql & "                                       ELSE LEFT(WK_単価時間設定.年月日,5) + 特殊日付TO"
        xSql = xSql & "                                   END )"
        xSql = xSql & "                        END ) >= WK_単価時間設定.年月日"
        xSql = xSql & "              ) WK_単価時間2"
        xSql = xSql & "           ON WK_単価時間1.企業CD = WK_単価時間2.企業CD "
        xSql = xSql & "          AND WK_単価時間1.業態CD = WK_単価時間2.業態CD "
        xSql = xSql & "          AND WK_単価時間1.店舗CD = WK_単価時間2.店舗CD "
        xSql = xSql & "          AND WK_単価時間1.年月日 = WK_単価時間2.年月日 "
        xSql = xSql & "          AND WK_単価時間1.優先順 = WK_単価時間2.優先順 "
        xSql = xSql & "       ) AS WM_単価時間設定FC "
        xSql = xSql & "    ON WM_単価時間設定_判断.FC企業CD = WM_単価時間設定FC.企業CD"
        xSql = xSql & "   AND WM_単価時間設定_判断.年月日   = WM_単価時間設定FC.年月日"
        xSql = xSql & "   AND WM_単価時間設定FC.業態CD      = 0 "
        xSql = xSql & "   AND WM_単価時間設定FC.店舗CD      = 0 "
    End If
    
    'SQL実行
    If Not (cAdoExecSql(xSql, False)) Then 'SQL実行
        Exit Function
    End If
    
    '単価時間設定取得(SELECT)
    xSql = " SELECT"
    xSql = xSql & " 単価1開始時間"
    xSql = xSql & ",単価2開始時間"
    xSql = xSql & ",単価3開始時間"
    xSql = xSql & ",単価4開始時間"
    xSql = xSql & ",深夜区分1"
    xSql = xSql & ",深夜区分2"
    xSql = xSql & ",深夜区分3"
    xSql = xSql & ",深夜区分4"
    xSql = xSql & ",基本単価UP設定"
    xSql = xSql & ",単価1UP設定"
    xSql = xSql & ",単価2UP設定"
    xSql = xSql & ",単価3UP設定"
    xSql = xSql & ",単価4UP設定"
    xSql = xSql & ",残業UP設定"
    xSql = xSql & ",基本単価UP設定区分"
    xSql = xSql & ",単価1UP設定区分"
    xSql = xSql & ",単価2UP設定区分"
    xSql = xSql & ",単価3UP設定区分"
    xSql = xSql & ",単価4UP設定区分"
    xSql = xSql & ",残業UP設定区分"
    xSql = xSql & ",''"
    xSql = xSql & ",''"
    xSql = xSql & ",特定単価UP区分"
    xSql = xSql & ",適用区分"
    xSql = xSql & ",年月日"
    xSql = xSql & ",企業CD"
    xSql = xSql & ",店舗CD"
    'FROM
    xSql = xSql & " FROM WM_単価時間設定"
    'WHERE
    xSql = xSql & " WHERE SESSIONID =  'gbp070'"
    xSql = xSql & "   AND 作成日時 = '" & xCreateDate & "'"
    xSql = xSql & "   AND 適用区分 IS NOT NULL "

    'SQL実行
    Select Case cDaoSel2Mem(xSql, rTankaTime)
        Case SQL_NG
            Exit Function
        Case SQL_DATA_NONE
            'ﾃﾞｰﾀ無時はM_勤怠基本より取得(SELECT)　旧勤怠
            xSql = " SELECT"
            xSql = xSql & " 単価1開始時間"
            xSql = xSql & ",単価2開始時間"
            xSql = xSql & ",単価3開始時間"
            xSql = xSql & ",単価4開始時間"
            xSql = xSql & ",深夜区分1"
            xSql = xSql & ",深夜区分2"
            xSql = xSql & ",深夜区分3"
            xSql = xSql & ",深夜区分4"
            xSql = xSql & ",0 基本単価UP設定"
            xSql = xSql & ",0 単価1UP設定"
            xSql = xSql & ",0 単価2UP設定"
            xSql = xSql & ",0 単価3UP設定"
            xSql = xSql & ",0 単価4UP設定"
            xSql = xSql & ",0 残業UP設定"
            xSql = xSql & ",0 基本単価UP設定区分"
            xSql = xSql & ",0 単価1UP設定区分"
            xSql = xSql & ",0 単価2UP設定区分"
            xSql = xSql & ",0 単価3UP設定区分"
            xSql = xSql & ",0 単価4UP設定区分"
            xSql = xSql & ",0 残業UP設定区分"
            xSql = xSql & ",'' 特殊日付FROM"
            xSql = xSql & ",'' 特殊日付TO"
            xSql = xSql & ",0 特定単価UP区分"
            xSql = xSql & ",0 適用区分"
            'FROM
            xSql = xSql & " FROM M_勤怠基本"
            'WHERE
            xSql = xSql & " WHERE 企業CD=" & pKigyo
            
            Select Case cDaoSel2Mem(xSql, xTankaTime)
            Case SQL_SUCCESS
                For xIdx = 0 To UBound(xTankaTime, 2)
                    Select Case CInt(xTankaTime(PUB_TAN_TEKIYO, xIdx))  '適用区分ﾁｪｯｸ
                    Case 3, 4, 5 'SP1～SP3
                        If xTankaTime(PUB_TAN_DATEFROM, xIdx) <= xTankaTime(PUB_TAN_DATETO, xIdx) Then
                        'FROM<TO
                            If xTankaTime(PUB_TAN_DATEFROM, xIdx) <= Right(pDate, 5) And xTankaTime(PUB_TAN_DATETO, xIdx) >= Right(pDate, 5) Then Exit For 'SP対象期間
                        Else
                        'FROM>TO
                            If xTankaTime(PUB_TAN_DATEFROM, xIdx) <= Right(pDate, 5) Then Exit For 'SP対象期間
                            If xTankaTime(PUB_TAN_DATETO, xIdx) >= Right(pDate, 5) Then Exit For 'SP対象期間
                        End If
                    Case 2
                        '祝日ﾁｪｯｸ
                        If Weekday(pDate) <> 1 Then
                            If cDaoGetData("M_祝祭日", "年月日", "年月日='" & pDate & "'", xTemp) = True Then
                                 Exit For
                            End If
                        Else
                            Exit For    '日曜日
                        End If
                    Case 1
                        '土曜日ﾁｪｯｸ
                        If Weekday(pDate) = 7 Then Exit For '土曜日
                    Case Else
                        Exit For
                    End Select
                Next
                xCnt = cGetArrayCount(rTankaTime)
                ReDim Preserve rTankaTime(PUB_TAN_LAST, xCnt)
                For xCol = 0 To PUB_TAN_TEKIYO
                    rTankaTime(xCol, xCnt) = xTankaTime(xCol, xIdx)
                Next
                rTankaTime(PUB_TAN_DATE, xCnt) = pDate
                rTankaTime(PUB_TAN_KIGYO, xCnt) = pKigyo
                rTankaTime(PUB_TAN_TENPO, xCnt) = pTenpo
            Case SQL_NG
                Exit Function
            Case SQL_DATA_NONE
                cfGetTankaJikanNew = SQL_DATA_NONE
                Exit Function
            End Select
    End Select
    
    cfGetTankaJikanNew = SQL_SUCCESS

End Function

Public Function cfGetTankaJikanNew_WithProgramID(ByVal pKigyo As Currency, ByVal pTenpo As Long, ByVal pDate As String, ByVal pProgramID As String, ByRef rTankaTime() As String)
'************************************************************************
'*  関数名　　: cfGetTankaJikanNew_WithProgramID()
'*  版数　　　: 001
'*  機能概要　: 特定日付の単価設定を返す(新勤怠シフト対応版)
'*  引数　　　: pKigyo:企業CD, pTenpo:店舗CD, pDate:日付, pProgramID:ﾌﾟﾛｸﾞﾗﾑID
'*  戻り値　　: rTankaTime(配列):時間設定
'*  備考　　　:
'*            : Rev 18.3.20 No.18_010 日別実働時間作成処理の改善対応(s-840) by 末永
'************************************************************************
Dim xSql As String              'SQL
Dim xCnt As Integer             'Temp
Dim xCreateDate As String       '作成日時
Dim xTankaRirekiFlag As Integer '履歴を加味する必要があるかどうか
Dim xTankaFCFlag As Integer     'FC設定を加味する必要があるかどうか
Dim xSettei() As String         '単価時間設定参照組織
Dim xTankaTime() As String      '単価時間設定格納(全適用区分)
Dim xWork() As String           '格納
Dim xIdx As Integer             'INDEX
Dim xCol As Integer             'INDEX
Dim xTemp As Variant

    cfGetTankaJikanNew_WithProgramID = SQL_NG
    
    xCreateDate = Format(Now, "yyyy/mm/dd hh:nn:ss")
    
    '--------------------------------------------------
    ' 履歴加味の必要性を判断 ⇒ 履歴管理対象が無ければ加味する必要なし
    '--------------------------------------------------
    xTankaRirekiFlag = 0
    xSql = ""
    xSql = xSql & "SELECT TOP 1 M_店舗.企業CD"
    xSql = xSql & "  FROM M_店舗 WITH(NOLOCK)"
    xSql = xSql & " INNER JOIN"
    xSql = xSql & "       M_企業修正 WITH(NOLOCK)"
    xSql = xSql & "    ON M_店舗.企業CD = M_企業修正.企業CD"
    xSql = xSql & "  LEFT JOIN"
    xSql = xSql & "       M_企業修正 M_企業修正FC WITH(NOLOCK)"
    xSql = xSql & "    ON M_店舗.FCｵｰﾅｰ企業CD = M_企業修正FC.企業CD"
    xSql = xSql & "   AND M_企業修正FC.FC店舗設定 = 1"
    xSql = xSql & " WHERE M_店舗.企業CD = " & pKigyo
    xSql = xSql & "   AND IsNull(M_企業修正FC.単価時間適用日付使用ﾌﾗｸﾞ, M_企業修正.単価時間適用日付使用ﾌﾗｸﾞ) = 1"
    If CStr(pTenpo) <> "" Then
        xSql = xSql & "   AND M_店舗.店舗CD = " & pTenpo
    End If
    'SQL実行
    Select Case cDaoSel2Mem(xSql, xWork)
        Case SQL_NG
            Exit Function
        Case SQL_SUCCESS
            xTankaRirekiFlag = 1
    End Select
    
    '--------------------------------------------------
    ' FC設定加味の必要性を判断 ⇒ FC店舗設定がたっている店舗が無ければ加味する必要なし
    '--------------------------------------------------
    xTankaFCFlag = 0
    xSql = ""
    xSql = xSql & "SELECT TOP 1 M_店舗.FCｵｰﾅｰ企業CD"
    xSql = xSql & "  FROM M_店舗 WITH(NOLOCK)"
    xSql = xSql & " INNER JOIN"
    xSql = xSql & "       M_企業修正 WITH(NOLOCK)"
    xSql = xSql & "    ON M_店舗.FCｵｰﾅｰ企業CD = M_企業修正.企業CD"
    xSql = xSql & "   AND M_企業修正.FC店舗設定 = 1"
    xSql = xSql & " WHERE M_店舗.企業CD = " & pKigyo
    If CStr(pTenpo) <> "" Then
        xSql = xSql & "   AND M_店舗.店舗CD = " & pTenpo
    End If
    'SQL実行
    Select Case cDaoSel2Mem(xSql, xWork)
        Case SQL_NG
            Exit Function
        Case SQL_SUCCESS
            xTankaFCFlag = 1
    End Select
    
    '--------------------------------------------------
    ' ワーク削除
    '--------------------------------------------------
    'WM_単価時間設定
    xSql = ""
    xSql = xSql & "DELETE "
    xSql = xSql & "  FROM WM_単価時間設定"
    xSql = xSql & " WHERE SESSIONID = '" & pProgramID & "'"
    xSql = xSql & "   AND 作成日時 = '" & xCreateDate & "'"
    
    'SQL実行
    If Not (cAdoExecSql(xSql, False)) Then 'SQL実行
        Exit Function
    End If
    'WM_単価時間設定SUB
    xSql = ""
    xSql = xSql & "DELETE "
    xSql = xSql & "  FROM WM_単価時間設定SUB"
    xSql = xSql & " WHERE SESSIONID = '" & pProgramID & "'"
    xSql = xSql & "   AND 作成日時 = '" & xCreateDate & "'"
    'SQL実行
    If Not (cAdoExecSql(xSql, False)) Then 'SQL実行
        Exit Function
    End If
    
    '--------------------------------------------------
    ' WM_単価時間設定SUBにワークデータ登録
    '   履歴考慮・日付考慮（土日、祝祭日、SP） ※設定のみ取得
    '--------------------------------------------------
    xSql = ""
    xSql = xSql & "INSERT INTO WM_単価時間設定SUB"
    xSql = xSql & "     ( SESSIONID"
    xSql = xSql & "     , 作成日時"
    xSql = xSql & "     , 企業CD"
    xSql = xSql & "     , 業態CD"
    xSql = xSql & "     , 店舗CD"
    xSql = xSql & "     , 年月日"
    xSql = xSql & "     , 適用区分"
    xSql = xSql & "     , 単価1開始時間, 単価1UP設定, 単価1UP設定区分, 深夜区分1"
    xSql = xSql & "     , 単価2開始時間, 単価2UP設定, 単価2UP設定区分, 深夜区分2"
    xSql = xSql & "     , 単価3開始時間, 単価3UP設定, 単価3UP設定区分, 深夜区分3"
    xSql = xSql & "     , 単価4開始時間, 単価4UP設定, 単価4UP設定区分, 深夜区分4"
    xSql = xSql & "     , 残業UP設定"
    xSql = xSql & "     , 残業UP設定区分"
    xSql = xSql & "     , 基本単価UP設定"
    xSql = xSql & "     , 基本単価UP設定区分"
    xSql = xSql & "     , 特定単価UP区分"
    xSql = xSql & ") "
    xSql = xSql & "SELECT '" & pProgramID & "'"
    xSql = xSql & "     ,'" & xCreateDate & "'"
    xSql = xSql & "     , WK_単価時間2.企業CD"
    xSql = xSql & "     , WK_単価時間2.業態CD"
    xSql = xSql & "     , WK_単価時間2.店舗CD"
    xSql = xSql & "     , WK_単価時間2.年月日"
    xSql = xSql & "     , WK_単価時間2.適用区分"
    xSql = xSql & "     , 単価1開始時間, 単価1UP設定, 単価1UP設定区分, 深夜区分1"
    xSql = xSql & "     , 単価2開始時間, 単価2UP設定, 単価2UP設定区分, 深夜区分2"
    xSql = xSql & "     , 単価3開始時間, 単価3UP設定, 単価3UP設定区分, 深夜区分3"
    xSql = xSql & "     , 単価4開始時間, 単価4UP設定, 単価4UP設定区分, 深夜区分4"
    xSql = xSql & "     , 残業UP設定"
    xSql = xSql & "     , 残業UP設定区分"
    xSql = xSql & "     , 基本単価UP設定"
    xSql = xSql & "     , 基本単価UP設定区分"
    xSql = xSql & "     , 特定単価UP区分"
    xSql = xSql & "  FROM (SELECT 企業CD"
    xSql = xSql & "             , 業態CD"
    xSql = xSql & "             , 店舗CD"
    xSql = xSql & "             , 年月日"
    xSql = xSql & "             , MIN(優先順) 優先順"
    xSql = xSql & "          FROM (SELECT (CASE WHEN (    (CASE WHEN LEN(LEFT(WK_単価時間設定.年月日,5) + ISNULL(特殊日付FROM,'')) = 5"
    xSql = xSql & "                                             THEN '0000/00/00'"
    xSql = xSql & "                                             ELSE LEFT(WK_単価時間設定.年月日,5) + 特殊日付FROM"
    xSql = xSql & "                                         END ) <= WK_単価時間設定.年月日"
    xSql = xSql & "                                   AND (CASE WHEN LEN(LEFT(WK_単価時間設定.年月日,5) + ISNULL(特殊日付TO,''))=5"
    xSql = xSql & "                                             THEN '0000/00/00'"
    xSql = xSql & "                                             ELSE (CASE WHEN 特殊日付FROM > 特殊日付TO"
    xSql = xSql & "                                                        THEN CONVERT(VARCHAR,LEFT(WK_単価時間設定.年月日,4) + 1) + '/' + 特殊日付TO"
    xSql = xSql & "                                                        ELSE LEFT(WK_単価時間設定.年月日,5) + 特殊日付TO"
    xSql = xSql & "                                                    END )"
    xSql = xSql & "                                         END ) >= WK_単価時間設定.年月日"
    xSql = xSql & "                                  )"
    xSql = xSql & "                             THEN 1 "
    xSql = xSql & "                             ELSE (CASE WHEN M_祝祭日.年月日 IS NOT NULL AND 適用区分 = 2"
    xSql = xSql & "                                        THEN 2"
    xSql = xSql & "                                        ELSE (CASE WHEN M_祝祭日.年月日 IS NOT NULL AND 適用区分 = 1"
    xSql = xSql & "                                                   THEN 9 "
    xSql = xSql & "                                                   ELSE (CASE WHEN M_祝祭日.年月日 IS NOT NULL AND 適用区分 = 0"
    xSql = xSql & "                                                              THEN 3 "
    xSql = xSql & "                                                              ELSE (CASE WHEN DATEPART(w, WK_単価時間設定.年月日)=1 AND 適用区分 = 2"
    xSql = xSql & "                                                                         THEN 2"
    xSql = xSql & "                                                                         ELSE (CASE WHEN DATEPART(w, WK_単価時間設定.年月日)=1 AND 適用区分<>2 AND 適用区分<>0"
    xSql = xSql & "                                                                                    THEN 9 "
    xSql = xSql & "                                                                                    ELSE (CASE WHEN DATEPART(w, WK_単価時間設定.年月日)=7 AND 適用区分=1"
    xSql = xSql & "                                                                                               THEN 2 "
    xSql = xSql & "                                                                                               ELSE (CASE WHEN DATEPART(w, WK_単価時間設定.年月日)=7 AND 適用区分<>1 AND 適用区分<>0"
    xSql = xSql & "                                                                                                          THEN 9 "
    xSql = xSql & "                                                                                                          ELSE (CASE WHEN 適用区分=0"
    xSql = xSql & "                                                                                                                     THEN 3"
    xSql = xSql & "                                                                                                                     ELSE 9"
    xSql = xSql & "                                                                                                                 END )"
    xSql = xSql & "                                                                                                      END )"
    xSql = xSql & "                                                                                           END )"
    xSql = xSql & "                                                                                END )"
    xSql = xSql & "                                                                     END )"
    xSql = xSql & "                                                          END )"
    xSql = xSql & "                                               END )"
    xSql = xSql & "                                    END )"
    xSql = xSql & "                         END ) AS 優先順"
    xSql = xSql & "                     , 企業CD"
    xSql = xSql & "                     , 業態CD"
    xSql = xSql & "                     , 店舗CD"
    xSql = xSql & "                     , WK_単価時間設定.年月日"
    xSql = xSql & "                     , 適用区分"
    xSql = xSql & "                  FROM (SELECT M_単価時間設定.企業CD"
    xSql = xSql & "                             , M_単価時間設定.業態CD"
    xSql = xSql & "                             , M_単価時間設定.店舗CD"
    xSql = xSql & "                             , M_単価時間設定.適用区分"
    xSql = xSql & "                             , M_単価時間設定.特殊日付FROM"
    xSql = xSql & "                             , M_単価時間設定.特殊日付TO"
    xSql = xSql & "                             , Z_年月日.年月日"
    xSql = xSql & "                          FROM (SELECT 年月日 FROM Z_年月日 WITH(NOLOCK) WHERE 年月日 = '" & pDate & "') Z_年月日"
    xSql = xSql & "                             , M_単価時間設定 WITH(NOLOCK)"
    xSql = xSql & "                         WHERE 企業CD = " & pKigyo
    If CStr(pTenpo) <> "" Then
        xSql = xSql & "                           AND 店舗CD IN (" & pTenpo & ", 0)"
    End If
    If xTankaRirekiFlag = 1 Then
        xSql = xSql & "                           AND Not Exists (SELECT 'X'"
        xSql = xSql & "                                             FROM M_単価時間設定_履歴 WITH(NOLOCK)"
        xSql = xSql & "                                            WHERE M_単価時間設定_履歴.企業CD = M_単価時間設定.企業CD"
        xSql = xSql & "                                              AND Z_年月日.年月日 >= M_単価時間設定_履歴.適用開始日付"
        xSql = xSql & "                                              AND Z_年月日.年月日 <= M_単価時間設定_履歴.適用終了日付"
        xSql = xSql & "                                          )"
        xSql = xSql & "                         UNION ALL"
        xSql = xSql & "                        SELECT M_単価時間設定_履歴.企業CD"
        xSql = xSql & "                             , M_単価時間設定_履歴.業態CD"
        xSql = xSql & "                             , M_単価時間設定_履歴.店舗CD"
        xSql = xSql & "                             , M_単価時間設定_履歴.適用区分"
        xSql = xSql & "                             , M_単価時間設定_履歴.特殊日付FROM"
        xSql = xSql & "                             , M_単価時間設定_履歴.特殊日付TO"
        xSql = xSql & "                             , Z_年月日.年月日"
        xSql = xSql & "                          FROM (SELECT 年月日 FROM Z_年月日 WITH(NOLOCK) WHERE 年月日 = '" & pDate & "') Z_年月日"
        xSql = xSql & "                             , M_単価時間設定_履歴 WITH(NOLOCK)"
        xSql = xSql & "                         WHERE 企業CD = " & pKigyo
        If CStr(pTenpo) <> "" Then
            xSql = xSql & "                           AND 店舗CD IN (" & pTenpo & ", 0)"
        End If
        xSql = xSql & "                           AND Z_年月日.年月日 >= M_単価時間設定_履歴.適用開始日付"
        xSql = xSql & "                           AND Z_年月日.年月日 <= M_単価時間設定_履歴.適用終了日付"
    End If
    xSql = xSql & "                         GROUP BY"
    xSql = xSql & "                               企業CD"
    xSql = xSql & "                             , 業態CD"
    xSql = xSql & "                             , 店舗CD"
    xSql = xSql & "                             , 適用区分"
    xSql = xSql & "                             , 特殊日付FROM"
    xSql = xSql & "                             , 特殊日付TO"
    xSql = xSql & "                             , 年月日"
    xSql = xSql & "                        ) WK_単価時間設定"
    xSql = xSql & "                   LEFT JOIN"
    xSql = xSql & "                        M_祝祭日 WITH(NOLOCK)"
    xSql = xSql & "                     ON M_祝祭日.年月日 = WK_単価時間設定.年月日"
    xSql = xSql & "                  WHERE (CASE WHEN LEN(LEFT(WK_単価時間設定.年月日, 5) + ISNULL(特殊日付FROM, '')) = 5"
    xSql = xSql & "                              THEN '0000/00/00'"
    xSql = xSql & "                              ELSE LEFT(WK_単価時間設定.年月日,5) + 特殊日付FROM"
    xSql = xSql & "                          END ) <= WK_単価時間設定.年月日"
    xSql = xSql & "                    AND (CASE WHEN LEN(LEFT(WK_単価時間設定.年月日,5) + ISNULL(特殊日付TO,'')) = 5"
    xSql = xSql & "                              THEN '9999/99/99'"
    xSql = xSql & "                              ELSE (CASE WHEN 特殊日付FROM > 特殊日付TO"
    xSql = xSql & "                                         THEN CONVERT(VARCHAR,LEFT(WK_単価時間設定.年月日,4) + 1) + '/' + 特殊日付TO"
    xSql = xSql & "                                         ELSE LEFT(WK_単価時間設定.年月日, 5) + 特殊日付TO"
    xSql = xSql & "                                     END )"
    xSql = xSql & "                          END ) >= WK_単価時間設定.年月日"
    xSql = xSql & "               ) WK_単価時間 "
    xSql = xSql & "         GROUP BY"
    xSql = xSql & "               企業CD"
    xSql = xSql & "             , 業態CD"
    xSql = xSql & "             , 店舗CD"
    xSql = xSql & "             , 年月日"
    xSql = xSql & "       ) WK_単価時間1"
    xSql = xSql & " INNER JOIN"
    xSql = xSql & "       (SELECT (CASE WHEN (    (CASE WHEN LEN(LEFT(WK_単価時間設定.年月日,5) + ISNULL(特殊日付FROM,''))=5"
    xSql = xSql & "                                     THEN '0000/00/00'"
    xSql = xSql & "                                     ELSE LEFT(WK_単価時間設定.年月日,5) + 特殊日付FROM"
    xSql = xSql & "                                 END ) <= WK_単価時間設定.年月日"
    xSql = xSql & "                           AND (CASE WHEN LEN(LEFT(WK_単価時間設定.年月日,5) + ISNULL(特殊日付TO,''))=5"
    xSql = xSql & "                                     THEN '0000/00/00'"
    xSql = xSql & "                                     ELSE (CASE WHEN 特殊日付FROM > 特殊日付TO"
    xSql = xSql & "                                                THEN CONVERT(VARCHAR,LEFT(WK_単価時間設定.年月日,4) + 1) + '/' + 特殊日付TO"
    xSql = xSql & "                                                ELSE LEFT(WK_単価時間設定.年月日,5) + 特殊日付TO"
    xSql = xSql & "                                            END )"
    xSql = xSql & "                                 END ) >= WK_単価時間設定.年月日"
    xSql = xSql & "                          )"
    xSql = xSql & "                     THEN 1"
    xSql = xSql & "                     ELSE (CASE WHEN M_祝祭日.年月日 IS NOT NULL AND 適用区分=2"
    xSql = xSql & "                                THEN 2"
    xSql = xSql & "                                ELSE (CASE WHEN M_祝祭日.年月日 IS NOT NULL AND 適用区分=1"
    xSql = xSql & "                                           THEN 9 "
    xSql = xSql & "                                           ELSE (CASE WHEN M_祝祭日.年月日 IS NOT NULL AND 適用区分=0"
    xSql = xSql & "                                                      THEN 3 "
    xSql = xSql & "                                                      ELSE (CASE WHEN DATEPART(w, WK_単価時間設定.年月日)=1 AND 適用区分=2"
    xSql = xSql & "                                                                 THEN 2 "
    xSql = xSql & "                                                                 ELSE (CASE WHEN DATEPART(w, WK_単価時間設定.年月日)=1 AND 適用区分<>2 AND 適用区分<>0"
    xSql = xSql & "                                                                            THEN 9 "
    xSql = xSql & "                                                                            ELSE (CASE WHEN DATEPART(w, WK_単価時間設定.年月日)=7 AND 適用区分=1"
    xSql = xSql & "                                                                                       THEN 2 "
    xSql = xSql & "                                                                                       ELSE (CASE WHEN DATEPART(w, WK_単価時間設定.年月日)=7 AND 適用区分<>1 AND 適用区分<>0"
    xSql = xSql & "                                                                                                  THEN 9 "
    xSql = xSql & "                                                                                                  ELSE (CASE WHEN 適用区分=0"
    xSql = xSql & "                                                                                                             THEN 3"
    xSql = xSql & "                                                                                                             ELSE 9"
    xSql = xSql & "                                                                                                         END )"
    xSql = xSql & "                                                                                              END )"
    xSql = xSql & "                                                                                   END )"
    xSql = xSql & "                                                                        END )"
    xSql = xSql & "                                                             END )"
    xSql = xSql & "                                                  END )"
    xSql = xSql & "                                       END )"
    xSql = xSql & "                                 END )"
    xSql = xSql & "                 END ) AS 優先順"
    xSql = xSql & "             , 企業CD"
    xSql = xSql & "             , 業態CD"
    xSql = xSql & "             , 店舗CD"
    xSql = xSql & "             , 適用区分"
    xSql = xSql & "             , 単価1開始時間, 単価1UP設定, 単価1UP設定区分, 深夜区分1"
    xSql = xSql & "             , 単価2開始時間, 単価2UP設定, 単価2UP設定区分, 深夜区分2"
    xSql = xSql & "             , 単価3開始時間, 単価3UP設定, 単価3UP設定区分, 深夜区分3"
    xSql = xSql & "             , 単価4開始時間, 単価4UP設定, 単価4UP設定区分, 深夜区分4"
    xSql = xSql & "             , 残業UP設定"
    xSql = xSql & "             , 残業UP設定区分"
    xSql = xSql & "             , 基本単価UP設定"
    xSql = xSql & "             , 基本単価UP設定区分"
    xSql = xSql & "             , 特定単価UP区分"
    xSql = xSql & "             , WK_単価時間設定.年月日"
    xSql = xSql & "          FROM (SELECT 企業CD"
    xSql = xSql & "                     , 業態CD"
    xSql = xSql & "                     , 店舗CD"
    xSql = xSql & "                     , 適用区分"
    xSql = xSql & "                     , 特殊日付FROM"
    xSql = xSql & "                     , 特殊日付TO"
    xSql = xSql & "                     , 単価1開始時間, 単価1UP設定, 単価1UP設定区分, 深夜区分1"
    xSql = xSql & "                     , 単価2開始時間, 単価2UP設定, 単価2UP設定区分, 深夜区分2"
    xSql = xSql & "                     , 単価3開始時間, 単価3UP設定, 単価3UP設定区分, 深夜区分3"
    xSql = xSql & "                     , 単価4開始時間, 単価4UP設定, 単価4UP設定区分, 深夜区分4"
    xSql = xSql & "                     , 残業UP設定"
    xSql = xSql & "                     , 残業UP設定区分"
    xSql = xSql & "                     , 基本単価UP設定"
    xSql = xSql & "                     , 基本単価UP設定区分"
    xSql = xSql & "                     , 特定単価UP区分"
    xSql = xSql & "                     , Z_年月日.年月日"
    xSql = xSql & "                  FROM (SELECT 年月日 FROM Z_年月日 WITH(NOLOCK) WHERE 年月日 = '" & pDate & "') Z_年月日"
    xSql = xSql & "                     , M_単価時間設定 WITH(NOLOCK)"
    xSql = xSql & "                 WHERE 企業CD = " & pKigyo
    If CStr(pTenpo) <> "" Then
        xSql = xSql & "                   AND 店舗CD IN (" & pTenpo & ", 0)"
    End If
    If xTankaRirekiFlag = 1 Then
        xSql = xSql & "                   AND Not Exists (SELECT 'X'"
        xSql = xSql & "                                     FROM M_単価時間設定_履歴 WITH(NOLOCK)"
        xSql = xSql & "                                    WHERE M_単価時間設定_履歴.企業CD = M_単価時間設定.企業CD"
        xSql = xSql & "                                      AND Z_年月日.年月日 >= M_単価時間設定_履歴.適用開始日付"
        xSql = xSql & "                                      AND Z_年月日.年月日 <= M_単価時間設定_履歴.適用終了日付"
        xSql = xSql & "                                  )"
        xSql = xSql & "                 UNION "
        xSql = xSql & "                SELECT 企業CD"
        xSql = xSql & "                     , 業態CD"
        xSql = xSql & "                     , 店舗CD"
        xSql = xSql & "                     , 適用区分"
        xSql = xSql & "                     , 特殊日付FROM"
        xSql = xSql & "                     , 特殊日付TO"
        xSql = xSql & "                     , 単価1開始時間, 単価1UP設定, 単価1UP設定区分, 深夜区分1"
        xSql = xSql & "                     , 単価2開始時間, 単価2UP設定, 単価2UP設定区分, 深夜区分2"
        xSql = xSql & "                     , 単価3開始時間, 単価3UP設定, 単価3UP設定区分, 深夜区分3"
        xSql = xSql & "                     , 単価4開始時間, 単価4UP設定, 単価4UP設定区分, 深夜区分4"
        xSql = xSql & "                     , 残業UP設定"
        xSql = xSql & "                     , 残業UP設定区分"
        xSql = xSql & "                     , 基本単価UP設定"
        xSql = xSql & "                     , 基本単価UP設定区分"
        xSql = xSql & "                     , 特定単価UP区分"
        xSql = xSql & "                     , Z_年月日.年月日"
        xSql = xSql & "                  FROM (SELECT 年月日 FROM Z_年月日 WITH(NOLOCK) WHERE 年月日 = '" & pDate & "') Z_年月日"
        xSql = xSql & "                     , M_単価時間設定_履歴 WITH(NOLOCK)"
        xSql = xSql & "                 WHERE 企業CD = " & pKigyo
        If CStr(pTenpo) <> "" Then
            xSql = xSql & "                   AND 店舗CD IN (" & pTenpo & ", 0)"
        End If
        xSql = xSql & "                   AND Z_年月日.年月日 >= M_単価時間設定_履歴.適用開始日付"
        xSql = xSql & "                   AND Z_年月日.年月日 <= M_単価時間設定_履歴.適用終了日付"
    End If
    xSql = xSql & "                 GROUP BY"
    xSql = xSql & "                       企業CD"
    xSql = xSql & "                     , 業態CD"
    xSql = xSql & "                     , 店舗CD"
    xSql = xSql & "                     , 適用区分"
    xSql = xSql & "                     , 特殊日付FROM"
    xSql = xSql & "                     , 特殊日付TO"
    xSql = xSql & "                     , 単価1開始時間, 単価1UP設定, 単価1UP設定区分, 深夜区分1"
    xSql = xSql & "                     , 単価2開始時間, 単価2UP設定, 単価2UP設定区分, 深夜区分2"
    xSql = xSql & "                     , 単価3開始時間, 単価3UP設定, 単価3UP設定区分, 深夜区分3"
    xSql = xSql & "                     , 単価4開始時間, 単価4UP設定, 単価4UP設定区分, 深夜区分4"
    xSql = xSql & "                     , 残業UP設定"
    xSql = xSql & "                     , 残業UP設定区分"
    xSql = xSql & "                     , 基本単価UP設定"
    xSql = xSql & "                     , 基本単価UP設定区分"
    xSql = xSql & "                     , 特定単価UP区分"
    xSql = xSql & "                     , 年月日"
    xSql = xSql & "               ) WK_単価時間設定"
    xSql = xSql & "           LEFT JOIN"
    xSql = xSql & "                M_祝祭日 WITH(NOLOCK)"
    xSql = xSql & "             ON M_祝祭日.年月日 = WK_単価時間設定.年月日"
    xSql = xSql & "          WHERE (CASE WHEN LEN(LEFT(WK_単価時間設定.年月日,5) + ISNULL(特殊日付FROM,''))=5"
    xSql = xSql & "                      THEN '0000/00/00'"
    xSql = xSql & "                      ELSE LEFT(WK_単価時間設定.年月日,5) + 特殊日付FROM"
    xSql = xSql & "                  END ) <= WK_単価時間設定.年月日 "
    xSql = xSql & "            AND (CASE WHEN LEN(LEFT(WK_単価時間設定.年月日,5) + ISNULL(特殊日付TO,''))=5"
    xSql = xSql & "                      THEN '9999/99/99'"
    xSql = xSql & "                      ELSE (CASE WHEN 特殊日付FROM>特殊日付TO"
    xSql = xSql & "                                 THEN CONVERT(VARCHAR,LEFT(WK_単価時間設定.年月日,4) + 1) + '/' + 特殊日付TO"
    xSql = xSql & "                                 ELSE LEFT(WK_単価時間設定.年月日,5) + 特殊日付TO"
    xSql = xSql & "                             END )"
    xSql = xSql & "                  END ) >= WK_単価時間設定.年月日"
    xSql = xSql & "       ) WK_単価時間2 "
    xSql = xSql & "    ON WK_単価時間1.企業CD = WK_単価時間2.企業CD"
    xSql = xSql & "   AND WK_単価時間1.業態CD = WK_単価時間2.業態CD"
    xSql = xSql & "   AND WK_単価時間1.店舗CD = WK_単価時間2.店舗CD"
    xSql = xSql & "   AND WK_単価時間1.年月日 = WK_単価時間2.年月日"
    xSql = xSql & "   AND WK_単価時間1.優先順 = WK_単価時間2.優先順"
    
    'SQL実行
    If Not (cAdoExecSql(xSql, False)) Then 'SQL実行
        Exit Function
    End If

    '--------------------------------------------------
    ' WM_単価時間設定にワークデータ登録
    '   店舗ごとに取得、FC設定考慮【店舗⇒FC⇒業態⇒企業】
    '--------------------------------------------------
    xSql = ""
    xSql = xSql & "INSERT INTO WM_単価時間設定"
    xSql = xSql & "     ( SESSIONID"
    xSql = xSql & "     , 作成日時"
    xSql = xSql & "     , 年月日"
    xSql = xSql & "     , 企業CD"
    xSql = xSql & "     , 業態CD"
    xSql = xSql & "     , 店舗CD"
    xSql = xSql & "     , 適用区分"
    xSql = xSql & "     , 単価1開始時間, 単価1UP設定, 単価1UP設定区分, 深夜区分1"
    xSql = xSql & "     , 単価2開始時間, 単価2UP設定, 単価2UP設定区分, 深夜区分2"
    xSql = xSql & "     , 単価3開始時間, 単価3UP設定, 単価3UP設定区分, 深夜区分3"
    xSql = xSql & "     , 単価4開始時間, 単価4UP設定, 単価4UP設定区分, 深夜区分4"
    xSql = xSql & "     , 残業UP設定"
    xSql = xSql & "     , 残業UP設定区分"
    xSql = xSql & "     , 基本単価UP設定"
    xSql = xSql & "     , 基本単価UP設定区分"
    xSql = xSql & "     , 特定単価UP区分"
    xSql = xSql & ") "
    xSql = xSql & "SELECT '" & pProgramID & "'"
    xSql = xSql & "     , '" & xCreateDate & "'"
    xSql = xSql & "     , WM_単価時間設定_判断.年月日"
    xSql = xSql & "     , WM_単価時間設定_判断.企業CD"
    xSql = xSql & "     , WM_単価時間設定_判断.業態CD"
    xSql = xSql & "     , WM_単価時間設定_判断.店舗CD"
    If xTankaFCFlag = 1 Then
        xSql = xSql & "     , IsNull(WM_単価時間設定1.適用区分          , IsNull(WM_単価時間設定FC.適用区分          , IsNull(WM_単価時間設定2.適用区分          , WM_単価時間設定3.適用区分          ))) AS 適用区分"
        xSql = xSql & "     , IsNull(WM_単価時間設定1.単価1開始時間     , IsNull(WM_単価時間設定FC.単価1開始時間     , IsNull(WM_単価時間設定2.単価1開始時間     , WM_単価時間設定3.単価1開始時間     ))) AS 単価1開始時間"
        xSql = xSql & "     , IsNull(WM_単価時間設定1.単価1UP設定       , IsNull(WM_単価時間設定FC.単価1UP設定       , IsNull(WM_単価時間設定2.単価1UP設定       , WM_単価時間設定3.単価1UP設定       ))) AS 単価1UP設定"
        xSql = xSql & "     , IsNull(WM_単価時間設定1.単価1UP設定区分   , IsNull(WM_単価時間設定FC.単価1UP設定区分   , IsNull(WM_単価時間設定2.単価1UP設定区分   , WM_単価時間設定3.単価1UP設定区分   ))) AS 単価1UP設定区分"
        xSql = xSql & "     , IsNull(WM_単価時間設定1.深夜区分1         , IsNull(WM_単価時間設定FC.深夜区分1         , IsNull(WM_単価時間設定2.深夜区分1         , WM_単価時間設定3.深夜区分1         ))) AS 深夜区分1"
        xSql = xSql & "     , IsNull(WM_単価時間設定1.単価2開始時間     , IsNull(WM_単価時間設定FC.単価2開始時間     , IsNull(WM_単価時間設定2.単価2開始時間     , WM_単価時間設定3.単価2開始時間     ))) AS 単価2開始時間"
        xSql = xSql & "     , IsNull(WM_単価時間設定1.単価2UP設定       , IsNull(WM_単価時間設定FC.単価2UP設定       , IsNull(WM_単価時間設定2.単価2UP設定       , WM_単価時間設定3.単価2UP設定       ))) AS 単価2UP設定"
        xSql = xSql & "     , IsNull(WM_単価時間設定1.単価2UP設定区分   , IsNull(WM_単価時間設定FC.単価2UP設定区分   , IsNull(WM_単価時間設定2.単価2UP設定区分   , WM_単価時間設定3.単価2UP設定区分   ))) AS 単価2UP設定区分"
        xSql = xSql & "     , IsNull(WM_単価時間設定1.深夜区分2         , IsNull(WM_単価時間設定FC.深夜区分2         , IsNull(WM_単価時間設定2.深夜区分2         , WM_単価時間設定3.深夜区分2         ))) AS 深夜区分2"
        xSql = xSql & "     , IsNull(WM_単価時間設定1.単価3開始時間     , IsNull(WM_単価時間設定FC.単価3開始時間     , IsNull(WM_単価時間設定2.単価3開始時間     , WM_単価時間設定3.単価3開始時間     ))) AS 単価3開始時間"
        xSql = xSql & "     , IsNull(WM_単価時間設定1.単価3UP設定       , IsNull(WM_単価時間設定FC.単価3UP設定       , IsNull(WM_単価時間設定2.単価3UP設定       , WM_単価時間設定3.単価3UP設定       ))) AS 単価3UP設定"
        xSql = xSql & "     , IsNull(WM_単価時間設定1.単価3UP設定区分   , IsNull(WM_単価時間設定FC.単価3UP設定区分   , IsNull(WM_単価時間設定2.単価3UP設定区分   , WM_単価時間設定3.単価3UP設定区分   ))) AS 単価3UP設定区分"
        xSql = xSql & "     , IsNull(WM_単価時間設定1.深夜区分3         , IsNull(WM_単価時間設定FC.深夜区分3         , IsNull(WM_単価時間設定2.深夜区分3         , WM_単価時間設定3.深夜区分3         ))) AS 深夜区分3"
        xSql = xSql & "     , IsNull(WM_単価時間設定1.単価4開始時間     , IsNull(WM_単価時間設定FC.単価4開始時間     , IsNull(WM_単価時間設定2.単価4開始時間     , WM_単価時間設定3.単価4開始時間     ))) AS 単価4開始時間"
        xSql = xSql & "     , IsNull(WM_単価時間設定1.単価4UP設定       , IsNull(WM_単価時間設定FC.単価4UP設定       , IsNull(WM_単価時間設定2.単価4UP設定       , WM_単価時間設定3.単価4UP設定       ))) AS 単価4UP設定"
        xSql = xSql & "     , IsNull(WM_単価時間設定1.単価4UP設定区分   , IsNull(WM_単価時間設定FC.単価4UP設定区分   , IsNull(WM_単価時間設定2.単価4UP設定区分   , WM_単価時間設定3.単価4UP設定区分   ))) AS 単価4UP設定区分"
        xSql = xSql & "     , IsNull(WM_単価時間設定1.深夜区分4         , IsNull(WM_単価時間設定FC.深夜区分4         , IsNull(WM_単価時間設定2.深夜区分4         , WM_単価時間設定3.深夜区分4         ))) AS 深夜区分4"
        xSql = xSql & "     , IsNull(WM_単価時間設定1.残業UP設定        , IsNull(WM_単価時間設定FC.残業UP設定        , IsNull(WM_単価時間設定2.残業UP設定        , WM_単価時間設定3.残業UP設定        ))) AS 残業UP設定"
        xSql = xSql & "     , IsNull(WM_単価時間設定1.残業UP設定区分    , IsNull(WM_単価時間設定FC.残業UP設定区分    , IsNull(WM_単価時間設定2.残業UP設定区分    , WM_単価時間設定3.残業UP設定区分    ))) AS 残業UP設定区分"
        xSql = xSql & "     , IsNull(WM_単価時間設定1.基本単価UP設定    , IsNull(WM_単価時間設定FC.基本単価UP設定    , IsNull(WM_単価時間設定2.基本単価UP設定    , WM_単価時間設定3.基本単価UP設定    ))) AS 基本単価UP設定"
        xSql = xSql & "     , IsNull(WM_単価時間設定1.基本単価UP設定区分, IsNull(WM_単価時間設定FC.基本単価UP設定区分, IsNull(WM_単価時間設定2.基本単価UP設定区分, WM_単価時間設定3.基本単価UP設定区分))) AS 基本単価UP設定区分"
        xSql = xSql & "     , IsNull(WM_単価時間設定1.特定単価UP区分    , IsNull(WM_単価時間設定FC.特定単価UP区分    , IsNull(WM_単価時間設定2.特定単価UP区分    , WM_単価時間設定3.特定単価UP区分    ))) AS 特定単価UP区分"
    Else
        xSql = xSql & "     , IsNull(WM_単価時間設定1.適用区分          , IsNull(WM_単価時間設定2.適用区分          , WM_単価時間設定3.適用区分          )) AS 適用区分"
        xSql = xSql & "     , IsNull(WM_単価時間設定1.単価1開始時間     , IsNull(WM_単価時間設定2.単価1開始時間     , WM_単価時間設定3.単価1開始時間     )) AS 単価1開始時間"
        xSql = xSql & "     , IsNull(WM_単価時間設定1.単価1UP設定       , IsNull(WM_単価時間設定2.単価1UP設定       , WM_単価時間設定3.単価1UP設定       )) AS 単価1UP設定"
        xSql = xSql & "     , IsNull(WM_単価時間設定1.単価1UP設定区分   , IsNull(WM_単価時間設定2.単価1UP設定区分   , WM_単価時間設定3.単価1UP設定区分   )) AS 単価1UP設定区分"
        xSql = xSql & "     , IsNull(WM_単価時間設定1.深夜区分1         , IsNull(WM_単価時間設定2.深夜区分1         , WM_単価時間設定3.深夜区分1         )) AS 深夜区分1"
        xSql = xSql & "     , IsNull(WM_単価時間設定1.単価2開始時間     , IsNull(WM_単価時間設定2.単価2開始時間     , WM_単価時間設定3.単価2開始時間     )) AS 単価2開始時間"
        xSql = xSql & "     , IsNull(WM_単価時間設定1.単価2UP設定       , IsNull(WM_単価時間設定2.単価2UP設定       , WM_単価時間設定3.単価2UP設定       )) AS 単価2UP設定"
        xSql = xSql & "     , IsNull(WM_単価時間設定1.単価2UP設定区分   , IsNull(WM_単価時間設定2.単価2UP設定区分   , WM_単価時間設定3.単価2UP設定区分   )) AS 単価2UP設定区分"
        xSql = xSql & "     , IsNull(WM_単価時間設定1.深夜区分2         , IsNull(WM_単価時間設定2.深夜区分2         , WM_単価時間設定3.深夜区分2         )) AS 深夜区分2"
        xSql = xSql & "     , IsNull(WM_単価時間設定1.単価3開始時間     , IsNull(WM_単価時間設定2.単価3開始時間     , WM_単価時間設定3.単価3開始時間     )) AS 単価3開始時間"
        xSql = xSql & "     , IsNull(WM_単価時間設定1.単価3UP設定       , IsNull(WM_単価時間設定2.単価3UP設定       , WM_単価時間設定3.単価3UP設定       )) AS 単価3UP設定"
        xSql = xSql & "     , IsNull(WM_単価時間設定1.単価3UP設定区分   , IsNull(WM_単価時間設定2.単価3UP設定区分   , WM_単価時間設定3.単価3UP設定区分   )) AS 単価3UP設定区分"
        xSql = xSql & "     , IsNull(WM_単価時間設定1.深夜区分3         , IsNull(WM_単価時間設定2.深夜区分3         , WM_単価時間設定3.深夜区分3         )) AS 深夜区分3"
        xSql = xSql & "     , IsNull(WM_単価時間設定1.単価4開始時間     , IsNull(WM_単価時間設定2.単価4開始時間     , WM_単価時間設定3.単価4開始時間     )) AS 単価4開始時間"
        xSql = xSql & "     , IsNull(WM_単価時間設定1.単価4UP設定       , IsNull(WM_単価時間設定2.単価4UP設定       , WM_単価時間設定3.単価4UP設定       )) AS 単価4UP設定"
        xSql = xSql & "     , IsNull(WM_単価時間設定1.単価4UP設定区分   , IsNull(WM_単価時間設定2.単価4UP設定区分   , WM_単価時間設定3.単価4UP設定区分   )) AS 単価4UP設定区分"
        xSql = xSql & "     , IsNull(WM_単価時間設定1.深夜区分4         , IsNull(WM_単価時間設定2.深夜区分4         , WM_単価時間設定3.深夜区分4         )) AS 深夜区分4"
        xSql = xSql & "     , IsNull(WM_単価時間設定1.残業UP設定        , IsNull(WM_単価時間設定2.残業UP設定        , WM_単価時間設定3.残業UP設定        )) AS 残業UP設定"
        xSql = xSql & "     , IsNull(WM_単価時間設定1.残業UP設定区分    , IsNull(WM_単価時間設定2.残業UP設定区分    , WM_単価時間設定3.残業UP設定区分    )) AS 残業UP設定区分"
        xSql = xSql & "     , IsNull(WM_単価時間設定1.基本単価UP設定    , IsNull(WM_単価時間設定2.基本単価UP設定    , WM_単価時間設定3.基本単価UP設定    )) AS 基本単価UP設定"
        xSql = xSql & "     , IsNull(WM_単価時間設定1.基本単価UP設定区分, IsNull(WM_単価時間設定2.基本単価UP設定区分, WM_単価時間設定3.基本単価UP設定区分)) AS 基本単価UP設定区分"
        xSql = xSql & "     , IsNull(WM_単価時間設定1.特定単価UP区分    , IsNull(WM_単価時間設定2.特定単価UP区分    , WM_単価時間設定3.特定単価UP区分    )) AS 特定単価UP区分"
    End If
    xSql = xSql & "  FROM (SELECT WM_FC店舗.企業CD"
    xSql = xSql & "             , WM_FC店舗.業態CD"
    xSql = xSql & "             , WM_FC店舗.店舗CD"
    xSql = xSql & "             , WM_FC店舗.FC企業CD"
    xSql = xSql & "             , WM_FC店舗.年月日"
    xSql = xSql & "             , CASE WHEN WM_単価時間設定_店舗.企業CD IS NOT NULL"
    xSql = xSql & "                    THEN 1"
    xSql = xSql & "                    ELSE CASE WHEN WM_単価時間設定_業態.企業CD IS NOT NULL"
    xSql = xSql & "                              THEN 2"
    xSql = xSql & "                              ELSE 3"
    xSql = xSql & "                          END"
    xSql = xSql & "                END AS 判断ﾌﾗｸﾞ "
    xSql = xSql & "          FROM (SELECT M_店舗.企業CD"
    xSql = xSql & "                     , M_店舗.業態CD"
    xSql = xSql & "                     , M_店舗.店舗CD"
    xSql = xSql & "                     , IsNull(M_企業修正.企業CD, 0) AS FC企業CD"
    xSql = xSql & "                     , Z_年月日.年月日"
    xSql = xSql & "                  FROM (SELECT 年月日 FROM Z_年月日 WITH(NOLOCK) WHERE 年月日 = '" & pDate & "') Z_年月日"
    xSql = xSql & "                     , M_店舗 WITH(NOLOCK)"
    xSql = xSql & "                  LEFT JOIN"
    xSql = xSql & "                       M_企業修正 WITH(NOLOCK)"
    xSql = xSql & "                    ON M_店舗.FCｵｰﾅｰ企業CD = M_企業修正.企業CD"
    xSql = xSql & "                   AND M_企業修正.FC店舗設定 = 1"
    xSql = xSql & "                 WHERE M_店舗.企業CD = " & pKigyo
    If CStr(pTenpo) <> "" Then
        xSql = xSql & "                   AND M_店舗.店舗CD IN (" & pTenpo & ")"
    End If
    xSql = xSql & "               ) WM_FC店舗 "
    xSql = xSql & "          LEFT JOIN"
    xSql = xSql & "               (SELECT 企業CD, 業態CD, 店舗CD, 年月日"
    xSql = xSql & "                  FROM WM_単価時間設定SUB WITH(NOLOCK) "
    xSql = xSql & "                 WHERE SESSIONID = '" & pProgramID & "'"
    xSql = xSql & "                   AND 作成日時  = '" & xCreateDate & "'"
    xSql = xSql & "                   AND 業態CD    = 0"
    xSql = xSql & "                   AND 店舗CD    = 0"
    xSql = xSql & "                 GROUP BY"
    xSql = xSql & "                       企業CD, 業態CD, 店舗CD, 年月日"
    xSql = xSql & "               ) WM_単価時間設定_企業 "
    xSql = xSql & "            ON WM_FC店舗.企業CD = WM_単価時間設定_企業.企業CD "
    xSql = xSql & "           AND WM_FC店舗.年月日 = WM_単価時間設定_企業.年月日 "
    xSql = xSql & "          LEFT JOIN"
    xSql = xSql & "               (SELECT 企業CD, 業態CD, 店舗CD, 年月日"
    xSql = xSql & "                  FROM WM_単価時間設定SUB WITH(NOLOCK) "
    xSql = xSql & "                 WHERE SESSIONID = '" & pProgramID & "'"
    xSql = xSql & "                   AND 作成日時  = '" & xCreateDate & "'"
    xSql = xSql & "                   AND 業態CD   <> 0"
    xSql = xSql & "                   AND 店舗CD    = 0"
    xSql = xSql & "                 GROUP BY"
    xSql = xSql & "                       企業CD, 業態CD, 店舗CD, 年月日"
    xSql = xSql & "               ) WM_単価時間設定_業態 "
    xSql = xSql & "            ON WM_FC店舗.企業CD = WM_単価時間設定_業態.企業CD "
    xSql = xSql & "           AND WM_FC店舗.業態CD = WM_単価時間設定_業態.業態CD "
    xSql = xSql & "           AND WM_FC店舗.年月日 = WM_単価時間設定_業態.年月日 "
    xSql = xSql & "          LEFT JOIN"
    xSql = xSql & "               (SELECT 企業CD, 業態CD, 店舗CD, 年月日"
    xSql = xSql & "                  FROM WM_単価時間設定SUB WITH(NOLOCK) "
    xSql = xSql & "                 WHERE SESSIONID = '" & pProgramID & "'"
    xSql = xSql & "                   AND 作成日時  = '" & xCreateDate & "'"
    xSql = xSql & "                   AND 店舗CD   <> 0"
    xSql = xSql & "                 GROUP BY"
    xSql = xSql & "                       企業CD, 業態CD, 店舗CD, 年月日"
    xSql = xSql & "               ) WM_単価時間設定_店舗 "
    xSql = xSql & "            ON WM_FC店舗.企業CD = WM_単価時間設定_店舗.企業CD "
    xSql = xSql & "           AND WM_FC店舗.店舗CD = WM_単価時間設定_店舗.店舗CD "
    xSql = xSql & "           AND WM_FC店舗.年月日 = WM_単価時間設定_店舗.年月日 "
    xSql = xSql & "       ) WM_単価時間設定_判断 "
    xSql = xSql & "  LEFT JOIN"
    xSql = xSql & "       WM_単価時間設定SUB AS WM_単価時間設定1 WITH(NOLOCK) "
    xSql = xSql & "    ON WM_単価時間設定_判断.判断ﾌﾗｸﾞ = 1 "
    xSql = xSql & "   AND WM_単価時間設定1.SESSIONID    = '" & pProgramID & "'"
    xSql = xSql & "   AND WM_単価時間設定1.作成日時     = '" & xCreateDate & "'"
    xSql = xSql & "   AND WM_単価時間設定_判断.企業CD   = WM_単価時間設定1.企業CD"
    xSql = xSql & "   AND WM_単価時間設定_判断.店舗CD   = WM_単価時間設定1.店舗CD"
    xSql = xSql & "   AND WM_単価時間設定_判断.年月日   = WM_単価時間設定1.年月日"
    xSql = xSql & "  LEFT JOIN"
    xSql = xSql & "       WM_単価時間設定SUB AS WM_単価時間設定2 WITH(NOLOCK) "
    xSql = xSql & "    ON WM_単価時間設定_判断.判断ﾌﾗｸﾞ = 2 "
    xSql = xSql & "   AND WM_単価時間設定2.SESSIONID    = '" & pProgramID & "'"
    xSql = xSql & "   AND WM_単価時間設定2.作成日時     = '" & xCreateDate & "'"
    xSql = xSql & "   AND WM_単価時間設定_判断.企業CD   = WM_単価時間設定2.企業CD"
    xSql = xSql & "   AND WM_単価時間設定_判断.業態CD   = WM_単価時間設定2.業態CD"
    xSql = xSql & "   AND WM_単価時間設定_判断.年月日   = WM_単価時間設定2.年月日"
    xSql = xSql & "   AND WM_単価時間設定2.業態CD      <> 0 "
    xSql = xSql & "   AND WM_単価時間設定2.店舗CD       = 0 "
    xSql = xSql & "  LEFT JOIN"
    xSql = xSql & "       WM_単価時間設定SUB AS WM_単価時間設定3 WITH(NOLOCK) "
    xSql = xSql & "    ON WM_単価時間設定_判断.判断ﾌﾗｸﾞ = 3 "
    xSql = xSql & "   AND WM_単価時間設定3.SESSIONID    = '" & pProgramID & "'"
    xSql = xSql & "   AND WM_単価時間設定3.作成日時     = '" & xCreateDate & "'"
    xSql = xSql & "   AND WM_単価時間設定_判断.企業CD   = WM_単価時間設定3.企業CD"
    xSql = xSql & "   AND WM_単価時間設定_判断.年月日   = WM_単価時間設定3.年月日"
    xSql = xSql & "   AND WM_単価時間設定3.業態CD       = 0 "
    xSql = xSql & "   AND WM_単価時間設定3.店舗CD       = 0 "
    If xTankaFCFlag = 1 Then
        'FC企業の設定を取得（履歴考慮・日付考慮（土日、祝祭日、SP））
        xSql = xSql & " LEFT JOIN "
        xSql = xSql & "      (SELECT WK_単価時間2.企業CD"
        xSql = xSql & "            , WK_単価時間2.業態CD"
        xSql = xSql & "            , WK_単価時間2.店舗CD"
        xSql = xSql & "            , WK_単価時間2.年月日"
        xSql = xSql & "            , WK_単価時間2.適用区分"
        xSql = xSql & "            , 単価1開始時間, 単価1UP設定, 単価1UP設定区分, 深夜区分1"
        xSql = xSql & "            , 単価2開始時間, 単価2UP設定, 単価2UP設定区分, 深夜区分2"
        xSql = xSql & "            , 単価3開始時間, 単価3UP設定, 単価3UP設定区分, 深夜区分3"
        xSql = xSql & "            , 単価4開始時間, 単価4UP設定, 単価4UP設定区分, 深夜区分4"
        xSql = xSql & "            , 残業UP設定"
        xSql = xSql & "            , 残業UP設定区分"
        xSql = xSql & "            , 基本単価UP設定"
        xSql = xSql & "            , 基本単価UP設定区分"
        xSql = xSql & "            , 特定単価UP区分"
        xSql = xSql & "         FROM (SELECT 企業CD"
        xSql = xSql & "                    , 業態CD"
        xSql = xSql & "                    , 店舗CD"
        xSql = xSql & "                    , 年月日"
        xSql = xSql & "                    , MIN(優先順) 優先順"
        xSql = xSql & "                 FROM (SELECT CASE WHEN (    (CASE WHEN LEN(LEFT(WK_単価時間設定.年月日,5) + ISNULL(特殊日付FROM,''))=5"
        xSql = xSql & "                                                   THEN '0000/00/00'"
        xSql = xSql & "                                                   ELSE LEFT(WK_単価時間設定.年月日,5) + 特殊日付FROM"
        xSql = xSql & "                                               END ) <= WK_単価時間設定.年月日"
        xSql = xSql & "                                         AND (CASE WHEN LEN(LEFT(WK_単価時間設定.年月日,5) + ISNULL(特殊日付TO,''))=5"
        xSql = xSql & "                                                   THEN '0000/00/00'"
        xSql = xSql & "                                                   ELSE (CASE WHEN 特殊日付FROM > 特殊日付TO"
        xSql = xSql & "                                                              THEN CONVERT(VARCHAR,LEFT(WK_単価時間設定.年月日,4) + 1) + '/' + 特殊日付TO"
        xSql = xSql & "                                                              ELSE LEFT(WK_単価時間設定.年月日,5) + 特殊日付TO"
        xSql = xSql & "                                                          END )"
        xSql = xSql & "                                               END ) >= WK_単価時間設定.年月日"
        xSql = xSql & "                                        )"
        xSql = xSql & "                                   THEN 1"
        xSql = xSql & "                                   ELSE (CASE WHEN M_祝祭日.年月日 IS NOT NULL AND 適用区分=2"
        xSql = xSql & "                                              THEN 2 "
        xSql = xSql & "                                              ELSE (CASE WHEN M_祝祭日.年月日 IS NOT NULL AND 適用区分=1"
        xSql = xSql & "                                                         THEN 9 "
        xSql = xSql & "                                                         ELSE (CASE WHEN M_祝祭日.年月日 IS NOT NULL AND 適用区分=0"
        xSql = xSql & "                                                                    THEN 3 "
        xSql = xSql & "                                                                    ELSE (CASE WHEN DATEPART(w, WK_単価時間設定.年月日)=1 AND 適用区分=2"
        xSql = xSql & "                                                                               THEN 2 "
        xSql = xSql & "                                                                               ELSE (CASE WHEN DATEPART(w, WK_単価時間設定.年月日)=1 AND 適用区分<>2 AND 適用区分<>0"
        xSql = xSql & "                                                                                          THEN 9 "
        xSql = xSql & "                                                                                          ELSE (CASE WHEN DATEPART(w, WK_単価時間設定.年月日)=7 AND 適用区分=1"
        xSql = xSql & "                                                                                                     THEN 2 "
        xSql = xSql & "                                                                                                     ELSE (CASE WHEN DATEPART(w, WK_単価時間設定.年月日)=7 AND 適用区分<>1 AND 適用区分<>0"
        xSql = xSql & "                                                                                                                THEN 9 "
        xSql = xSql & "                                                                                                                ELSE (CASE WHEN 適用区分=0"
        xSql = xSql & "                                                                                                                           THEN 3"
        xSql = xSql & "                                                                                                                           ELSE 9"
        xSql = xSql & "                                                                                                                       END )"
        xSql = xSql & "                                                                                                            END )"
        xSql = xSql & "                                                                                                 END )"
        xSql = xSql & "                                                                                      END )"
        xSql = xSql & "                                                                           END )"
        xSql = xSql & "                                                                END )"
        xSql = xSql & "                                                     END )"
        xSql = xSql & "                                          END )"
        xSql = xSql & "                               END AS 優先順 "
        xSql = xSql & "                            , 企業CD"
        xSql = xSql & "                            , 業態CD"
        xSql = xSql & "                            , 店舗CD"
        xSql = xSql & "                            , WK_単価時間設定.年月日"
        xSql = xSql & "                         FROM (SELECT 企業CD"
        xSql = xSql & "                                    , 業態CD"
        xSql = xSql & "                                    , 店舗CD"
        xSql = xSql & "                                    , 適用区分"
        xSql = xSql & "                                    , 特殊日付FROM"
        xSql = xSql & "                                    , 特殊日付TO"
        xSql = xSql & "                                    , Z_年月日.年月日"
        xSql = xSql & "                                 FROM (SELECT 年月日 FROM Z_年月日 WITH(NOLOCK) WHERE 年月日 = '" & pDate & "') Z_年月日"
        xSql = xSql & "                                    , M_単価時間設定 WITH(NOLOCK)"
        xSql = xSql & "                                WHERE 店舗CD = 0"
        xSql = xSql & "                                  AND 業態CD = 0 "
        If xTankaRirekiFlag = 1 Then
            xSql = xSql & "                                  AND Not Exists (SELECT 'X'"
            xSql = xSql & "                                                    FROM M_単価時間設定_履歴 WITH(NOLOCK)"
            xSql = xSql & "                                                   WHERE M_単価時間設定_履歴.企業CD = M_単価時間設定.企業CD"
            xSql = xSql & "                                                     AND Z_年月日.年月日 >= M_単価時間設定_履歴.適用開始日付"
            xSql = xSql & "                                                     AND Z_年月日.年月日 <= M_単価時間設定_履歴.適用終了日付"
            xSql = xSql & "                                                 )"
            xSql = xSql & "                                UNION "
            xSql = xSql & "                               SELECT 企業CD"
            xSql = xSql & "                                    , 業態CD"
            xSql = xSql & "                                    , 店舗CD"
            xSql = xSql & "                                    , 適用区分"
            xSql = xSql & "                                    , 特殊日付FROM"
            xSql = xSql & "                                    , 特殊日付TO"
            xSql = xSql & "                                    , Z_年月日.年月日"
            xSql = xSql & "                                 FROM (SELECT 年月日 FROM Z_年月日 WITH(NOLOCK) WHERE 年月日 = '" & pDate & "') Z_年月日"
            xSql = xSql & "                                    , M_単価時間設定_履歴 WITH(NOLOCK)"
            xSql = xSql & "                                WHERE 店舗CD = 0"
            xSql = xSql & "                                  AND 業態CD = 0"
            xSql = xSql & "                                  AND Z_年月日.年月日 >= M_単価時間設定_履歴.適用開始日付"
            xSql = xSql & "                                  AND Z_年月日.年月日 <= M_単価時間設定_履歴.適用終了日付"
        End If
        xSql = xSql & "                                GROUP BY"
        xSql = xSql & "                                      企業CD"
        xSql = xSql & "                                    , 業態CD"
        xSql = xSql & "                                    , 店舗CD"
        xSql = xSql & "                                    , 適用区分"
        xSql = xSql & "                                    , 特殊日付FROM"
        xSql = xSql & "                                    , 特殊日付TO"
        xSql = xSql & "                                    , 年月日"
        xSql = xSql & "                              ) WK_単価時間設定"
        xSql = xSql & "                         LEFT JOIN"
        xSql = xSql & "                              M_祝祭日 WITH(NOLOCK)"
        xSql = xSql & "                           ON M_祝祭日.年月日 = WK_単価時間設定.年月日"
        xSql = xSql & "                        WHERE (CASE WHEN LEN(LEFT(WK_単価時間設定.年月日,5) + ISNULL(特殊日付FROM,''))=5"
        xSql = xSql & "                                    THEN '0000/00/00'"
        xSql = xSql & "                                    ELSE LEFT(WK_単価時間設定.年月日,5) + 特殊日付FROM"
        xSql = xSql & "                                END ) <= WK_単価時間設定.年月日"
        xSql = xSql & "                          AND (CASE WHEN LEN(LEFT(WK_単価時間設定.年月日,5) + ISNULL(特殊日付TO,''))=5"
        xSql = xSql & "                                    THEN '9999/99/99'"
        xSql = xSql & "                                    ELSE (CASE WHEN 特殊日付FROM > 特殊日付TO"
        xSql = xSql & "                                               THEN CONVERT(VARCHAR,LEFT(WK_単価時間設定.年月日,4) + 1) + '/' + 特殊日付TO"
        xSql = xSql & "                                               ELSE LEFT(WK_単価時間設定.年月日,5) + 特殊日付TO"
        xSql = xSql & "                                           END )"
        xSql = xSql & "                                END ) >= WK_単価時間設定.年月日"
        xSql = xSql & "                      ) WK_単価時間 "
        xSql = xSql & "                GROUP BY"
        xSql = xSql & "                      企業CD"
        xSql = xSql & "                    , 業態CD"
        xSql = xSql & "                    , 店舗CD"
        xSql = xSql & "                    , 年月日"
        xSql = xSql & "              ) WK_単価時間1 "
        xSql = xSql & "        INNER JOIN"
        xSql = xSql & "              (SELECT CASE WHEN (    (CASE WHEN LEN(LEFT(WK_単価時間設定.年月日,5) + ISNULL(特殊日付FROM,''))=5"
        xSql = xSql & "                                           THEN '0000/00/00'"
        xSql = xSql & "                                           ELSE LEFT(WK_単価時間設定.年月日,5) + 特殊日付FROM"
        xSql = xSql & "                                       END ) <= WK_単価時間設定.年月日 "
        xSql = xSql & "                                 AND (CASE WHEN LEN(LEFT(WK_単価時間設定.年月日,5) + ISNULL(特殊日付TO,''))=5"
        xSql = xSql & "                                           THEN '0000/00/00'"
        xSql = xSql & "                                           ELSE (CASE WHEN 特殊日付FROM > 特殊日付TO"
        xSql = xSql & "                                                      THEN CONVERT(VARCHAR,LEFT(WK_単価時間設定.年月日,4) + 1) + '/' + 特殊日付TO"
        xSql = xSql & "                                                      ELSE LEFT(WK_単価時間設定.年月日,5) + 特殊日付TO"
        xSql = xSql & "                                                  END )"
        xSql = xSql & "                                       END ) >= WK_単価時間設定.年月日"
        xSql = xSql & "                                ) "
        xSql = xSql & "                           THEN 1 "
        xSql = xSql & "                           ELSE (CASE WHEN M_祝祭日.年月日 IS NOT NULL AND 適用区分=2"
        xSql = xSql & "                                      THEN 2 "
        xSql = xSql & "                                      ELSE (CASE WHEN M_祝祭日.年月日 IS NOT NULL AND 適用区分=1"
        xSql = xSql & "                                                 THEN 9 "
        xSql = xSql & "                                                 ELSE (CASE WHEN M_祝祭日.年月日 IS NOT NULL AND 適用区分=0"
        xSql = xSql & "                                                            THEN 3 "
        xSql = xSql & "                                                            ELSE (CASE WHEN DATEPART(w, WK_単価時間設定.年月日)=1 AND 適用区分=2"
        xSql = xSql & "                                                                       THEN 2 "
        xSql = xSql & "                                                                       ELSE (CASE WHEN DATEPART(w, WK_単価時間設定.年月日)=1 AND 適用区分<>2 AND 適用区分<>0"
        xSql = xSql & "                                                                                  THEN 9 "
        xSql = xSql & "                                                                                  ELSE (CASE WHEN DATEPART(w, WK_単価時間設定.年月日)=7 AND 適用区分=1"
        xSql = xSql & "                                                                                             THEN 2 "
        xSql = xSql & "                                                                                             ELSE (CASE WHEN DATEPART(w, WK_単価時間設定.年月日)=7 AND 適用区分<>1 AND 適用区分<>0"
        xSql = xSql & "                                                                                                        THEN 9 "
        xSql = xSql & "                                                                                                        ELSE (CASE WHEN 適用区分=0"
        xSql = xSql & "                                                                                                                   THEN 3"
        xSql = xSql & "                                                                                                                   ELSE 9"
        xSql = xSql & "                                                                                                               END )"
        xSql = xSql & "                                                                                                    END )"
        xSql = xSql & "                                                                                         END )"
        xSql = xSql & "                                                                              END )"
        xSql = xSql & "                                                                   END )"
        xSql = xSql & "                                                        END )"
        xSql = xSql & "                                             END )"
        xSql = xSql & "                                  END )"
        xSql = xSql & "                            END 優先順"
        xSql = xSql & "                    , 企業CD"
        xSql = xSql & "                    , 業態CD"
        xSql = xSql & "                    , 店舗CD"
        xSql = xSql & "                    , WK_単価時間設定.年月日"
        xSql = xSql & "                    , 適用区分"
        xSql = xSql & "                    , 単価1開始時間, 単価1UP設定, 単価1UP設定区分, 深夜区分1"
        xSql = xSql & "                    , 単価2開始時間, 単価2UP設定, 単価2UP設定区分, 深夜区分2"
        xSql = xSql & "                    , 単価3開始時間, 単価3UP設定, 単価3UP設定区分, 深夜区分3"
        xSql = xSql & "                    , 単価4開始時間, 単価4UP設定, 単価4UP設定区分, 深夜区分4"
        xSql = xSql & "                    , 残業UP設定"
        xSql = xSql & "                    , 残業UP設定区分"
        xSql = xSql & "                    , 基本単価UP設定"
        xSql = xSql & "                    , 基本単価UP設定区分"
        xSql = xSql & "                    , 特定単価UP区分"
        xSql = xSql & "                 FROM (SELECT 企業CD"
        xSql = xSql & "                            , 業態CD"
        xSql = xSql & "                            , 店舗CD"
        xSql = xSql & "                            , 適用区分"
        xSql = xSql & "                            , 特殊日付FROM"
        xSql = xSql & "                            , 特殊日付TO "
        xSql = xSql & "                            , 単価1開始時間, 単価1UP設定, 単価1UP設定区分, 深夜区分1"
        xSql = xSql & "                            , 単価2開始時間, 単価2UP設定, 単価2UP設定区分, 深夜区分2"
        xSql = xSql & "                            , 単価3開始時間, 単価3UP設定, 単価3UP設定区分, 深夜区分3"
        xSql = xSql & "                            , 単価4開始時間, 単価4UP設定, 単価4UP設定区分, 深夜区分4"
        xSql = xSql & "                            , 残業UP設定"
        xSql = xSql & "                            , 残業UP設定区分"
        xSql = xSql & "                            , 基本単価UP設定"
        xSql = xSql & "                            , 基本単価UP設定区分"
        xSql = xSql & "                            , 特定単価UP区分"
        xSql = xSql & "                            , Z_年月日.年月日"
        xSql = xSql & "                         FROM (SELECT 年月日 FROM Z_年月日 WITH(NOLOCK) WHERE 年月日 = '" & pDate & "') Z_年月日"
        xSql = xSql & "                            , M_単価時間設定 WITH(NOLOCK)"
        xSql = xSql & "                        WHERE 店舗CD = 0"
        xSql = xSql & "                          AND 業態CD = 0"
        If xTankaRirekiFlag = 1 Then
            xSql = xSql & "                          AND Not Exists (SELECT 'X'"
            xSql = xSql & "                                            FROM M_単価時間設定_履歴 WITH(NOLOCK)"
            xSql = xSql & "                                           WHERE M_単価時間設定_履歴.企業CD = M_単価時間設定.企業CD"
            xSql = xSql & "                                             AND Z_年月日.年月日 >= M_単価時間設定_履歴.適用開始日付"
            xSql = xSql & "                                             AND Z_年月日.年月日 <= M_単価時間設定_履歴.適用終了日付"
            xSql = xSql & "                                         )"
            xSql = xSql & "                        UNION "
            xSql = xSql & "                       SELECT 企業CD"
            xSql = xSql & "                            , 業態CD"
            xSql = xSql & "                            , 店舗CD"
            xSql = xSql & "                            , 適用区分"
            xSql = xSql & "                            , 特殊日付FROM"
            xSql = xSql & "                            , 特殊日付TO "
            xSql = xSql & "                            , 単価1開始時間,単価1UP設定,単価1UP設定区分,深夜区分1 "
            xSql = xSql & "                            , 単価2開始時間,単価2UP設定,単価2UP設定区分,深夜区分2 "
            xSql = xSql & "                            , 単価3開始時間,単価3UP設定,単価3UP設定区分,深夜区分3 "
            xSql = xSql & "                            , 単価4開始時間,単価4UP設定,単価4UP設定区分,深夜区分4 "
            xSql = xSql & "                            , 残業UP設定"
            xSql = xSql & "                            , 残業UP設定区分"
            xSql = xSql & "                            , 基本単価UP設定"
            xSql = xSql & "                            , 基本単価UP設定区分"
            xSql = xSql & "                            , 特定単価UP区分"
            xSql = xSql & "                            , Z_年月日.年月日"
            xSql = xSql & "                         FROM (SELECT 年月日 FROM Z_年月日 WITH(NOLOCK) WHERE 年月日 = '" & pDate & "') Z_年月日"
            xSql = xSql & "                            , M_単価時間設定_履歴 WITH(NOLOCK)"
            xSql = xSql & "                        WHERE 店舗CD = 0"
            xSql = xSql & "                          AND 業態CD = 0"
            xSql = xSql & "                          AND Z_年月日.年月日 >= M_単価時間設定_履歴.適用開始日付"
            xSql = xSql & "                          AND Z_年月日.年月日 <= M_単価時間設定_履歴.適用終了日付"
        End If
        xSql = xSql & "                        GROUP BY"
        xSql = xSql & "                              企業CD"
        xSql = xSql & "                            , 業態CD"
        xSql = xSql & "                            , 店舗CD"
        xSql = xSql & "                            , 適用区分"
        xSql = xSql & "                            , 特殊日付FROM"
        xSql = xSql & "                            , 特殊日付TO"
        xSql = xSql & "                            , 単価1開始時間, 単価1UP設定, 単価1UP設定区分, 深夜区分1"
        xSql = xSql & "                            , 単価2開始時間, 単価2UP設定, 単価2UP設定区分, 深夜区分2"
        xSql = xSql & "                            , 単価3開始時間, 単価3UP設定, 単価3UP設定区分, 深夜区分3"
        xSql = xSql & "                            , 単価4開始時間, 単価4UP設定, 単価4UP設定区分, 深夜区分4"
        xSql = xSql & "                            , 残業UP設定"
        xSql = xSql & "                            , 残業UP設定区分"
        xSql = xSql & "                            , 基本単価UP設定"
        xSql = xSql & "                            , 基本単価UP設定区分"
        xSql = xSql & "                            , 特定単価UP区分"
        xSql = xSql & "                            , 年月日"
        xSql = xSql & "                      ) WK_単価時間設定"
        xSql = xSql & "                 LEFT JOIN"
        xSql = xSql & "                      M_祝祭日 WITH(NOLOCK)"
        xSql = xSql & "                   ON M_祝祭日.年月日 = WK_単価時間設定.年月日"
        xSql = xSql & "                WHERE (CASE WHEN LEN(LEFT(WK_単価時間設定.年月日,5) + ISNULL(特殊日付FROM,''))=5"
        xSql = xSql & "                            THEN '0000/00/00'"
        xSql = xSql & "                            ELSE LEFT(WK_単価時間設定.年月日,5) + 特殊日付FROM"
        xSql = xSql & "                        END ) <= WK_単価時間設定.年月日"
        xSql = xSql & "                  AND (CASE WHEN LEN(LEFT(WK_単価時間設定.年月日,5) + ISNULL(特殊日付TO,''))=5"
        xSql = xSql & "                            THEN '9999/99/99'"
        xSql = xSql & "                            ELSE (CASE WHEN 特殊日付FROM > 特殊日付TO"
        xSql = xSql & "                                       THEN CONVERT(VARCHAR,LEFT(WK_単価時間設定.年月日,4) + 1) + '/' + 特殊日付TO"
        xSql = xSql & "                                       ELSE LEFT(WK_単価時間設定.年月日,5) + 特殊日付TO"
        xSql = xSql & "                                   END )"
        xSql = xSql & "                        END ) >= WK_単価時間設定.年月日"
        xSql = xSql & "              ) WK_単価時間2"
        xSql = xSql & "           ON WK_単価時間1.企業CD = WK_単価時間2.企業CD "
        xSql = xSql & "          AND WK_単価時間1.業態CD = WK_単価時間2.業態CD "
        xSql = xSql & "          AND WK_単価時間1.店舗CD = WK_単価時間2.店舗CD "
        xSql = xSql & "          AND WK_単価時間1.年月日 = WK_単価時間2.年月日 "
        xSql = xSql & "          AND WK_単価時間1.優先順 = WK_単価時間2.優先順 "
        xSql = xSql & "       ) AS WM_単価時間設定FC "
        xSql = xSql & "    ON WM_単価時間設定_判断.FC企業CD = WM_単価時間設定FC.企業CD"
        xSql = xSql & "   AND WM_単価時間設定_判断.年月日   = WM_単価時間設定FC.年月日"
        xSql = xSql & "   AND WM_単価時間設定FC.業態CD      = 0 "
        xSql = xSql & "   AND WM_単価時間設定FC.店舗CD      = 0 "
    End If
    
    'SQL実行
    If Not (cAdoExecSql(xSql, False)) Then 'SQL実行
        Exit Function
    End If
    
    '単価時間設定取得(SELECT)
    xSql = " SELECT"
    xSql = xSql & " 単価1開始時間"
    xSql = xSql & ",単価2開始時間"
    xSql = xSql & ",単価3開始時間"
    xSql = xSql & ",単価4開始時間"
    xSql = xSql & ",深夜区分1"
    xSql = xSql & ",深夜区分2"
    xSql = xSql & ",深夜区分3"
    xSql = xSql & ",深夜区分4"
    xSql = xSql & ",基本単価UP設定"
    xSql = xSql & ",単価1UP設定"
    xSql = xSql & ",単価2UP設定"
    xSql = xSql & ",単価3UP設定"
    xSql = xSql & ",単価4UP設定"
    xSql = xSql & ",残業UP設定"
    xSql = xSql & ",基本単価UP設定区分"
    xSql = xSql & ",単価1UP設定区分"
    xSql = xSql & ",単価2UP設定区分"
    xSql = xSql & ",単価3UP設定区分"
    xSql = xSql & ",単価4UP設定区分"
    xSql = xSql & ",残業UP設定区分"
    xSql = xSql & ",''"
    xSql = xSql & ",''"
    xSql = xSql & ",特定単価UP区分"
    xSql = xSql & ",適用区分"
    xSql = xSql & ",年月日"
    xSql = xSql & ",企業CD"
    xSql = xSql & ",店舗CD"
    'FROM
    xSql = xSql & " FROM WM_単価時間設定 WITH(NOLOCK)"
    'WHERE
    xSql = xSql & " WHERE SESSIONID =  '" & pProgramID & "'"
    xSql = xSql & "   AND 作成日時 = '" & xCreateDate & "'"
    xSql = xSql & "   AND 適用区分 IS NOT NULL "

    'SQL実行
    Select Case cDaoSel2Mem(xSql, rTankaTime)
        Case SQL_NG
            Exit Function
        Case SQL_DATA_NONE
            'ﾃﾞｰﾀ無時はM_勤怠基本より取得(SELECT)　旧勤怠
            xSql = " SELECT"
            xSql = xSql & " 単価1開始時間"
            xSql = xSql & ",単価2開始時間"
            xSql = xSql & ",単価3開始時間"
            xSql = xSql & ",単価4開始時間"
            xSql = xSql & ",深夜区分1"
            xSql = xSql & ",深夜区分2"
            xSql = xSql & ",深夜区分3"
            xSql = xSql & ",深夜区分4"
            xSql = xSql & ",0 基本単価UP設定"
            xSql = xSql & ",0 単価1UP設定"
            xSql = xSql & ",0 単価2UP設定"
            xSql = xSql & ",0 単価3UP設定"
            xSql = xSql & ",0 単価4UP設定"
            xSql = xSql & ",0 残業UP設定"
            xSql = xSql & ",0 基本単価UP設定区分"
            xSql = xSql & ",0 単価1UP設定区分"
            xSql = xSql & ",0 単価2UP設定区分"
            xSql = xSql & ",0 単価3UP設定区分"
            xSql = xSql & ",0 単価4UP設定区分"
            xSql = xSql & ",0 残業UP設定区分"
            xSql = xSql & ",'' 特殊日付FROM"
            xSql = xSql & ",'' 特殊日付TO"
            xSql = xSql & ",0 特定単価UP区分"
            xSql = xSql & ",0 適用区分"
            'FROM
            xSql = xSql & " FROM M_勤怠基本 WITH(NOLOCK)"
            'WHERE
            xSql = xSql & " WHERE 企業CD=" & pKigyo
            
            Select Case cDaoSel2Mem(xSql, xTankaTime)
            Case SQL_SUCCESS
                For xIdx = 0 To UBound(xTankaTime, 2)
                    Select Case CInt(xTankaTime(PUB_TAN_TEKIYO, xIdx))  '適用区分ﾁｪｯｸ
                    Case 3, 4, 5 'SP1～SP3
                        If xTankaTime(PUB_TAN_DATEFROM, xIdx) <= xTankaTime(PUB_TAN_DATETO, xIdx) Then
                        'FROM<TO
                            If xTankaTime(PUB_TAN_DATEFROM, xIdx) <= Right(pDate, 5) And xTankaTime(PUB_TAN_DATETO, xIdx) >= Right(pDate, 5) Then Exit For 'SP対象期間
                        Else
                        'FROM>TO
                            If xTankaTime(PUB_TAN_DATEFROM, xIdx) <= Right(pDate, 5) Then Exit For 'SP対象期間
                            If xTankaTime(PUB_TAN_DATETO, xIdx) >= Right(pDate, 5) Then Exit For 'SP対象期間
                        End If
                    Case 2
                        '祝日ﾁｪｯｸ
                        If Weekday(pDate) <> 1 Then
                            If cDaoGetData("M_祝祭日", "年月日", "年月日='" & pDate & "'", xTemp) = True Then
                                 Exit For
                            End If
                        Else
                            Exit For    '日曜日
                        End If
                    Case 1
                        '土曜日ﾁｪｯｸ
                        If Weekday(pDate) = 7 Then Exit For '土曜日
                    Case Else
                        Exit For
                    End Select
                Next
                xCnt = cGetArrayCount(rTankaTime)
                ReDim Preserve rTankaTime(PUB_TAN_LAST, xCnt)
                For xCol = 0 To PUB_TAN_TEKIYO
                    rTankaTime(xCol, xCnt) = xTankaTime(xCol, xIdx)
                Next
                rTankaTime(PUB_TAN_DATE, xCnt) = pDate
                rTankaTime(PUB_TAN_KIGYO, xCnt) = pKigyo
                rTankaTime(PUB_TAN_TENPO, xCnt) = pTenpo
            Case SQL_NG
                Exit Function
            Case SQL_DATA_NONE
                cfGetTankaJikanNew_WithProgramID = SQL_DATA_NONE
                Exit Function
            End Select
    End Select
    
    cfGetTankaJikanNew_WithProgramID = SQL_SUCCESS

End Function



Public Function cfGetSyainMData(ByVal pDate As String, ByVal pKigyo As Currency, ByVal pTenpo As Long, _
                                ByVal pSyain As Long, ByVal pKbn As Integer, ByRef rSyainData() As String) As Integer
'************************************************************************
'*  関数名　　: Private Function cfGetSyainMData()
'*  版数　　　: 001
'*  機能概要　: 人件費取得用の社員Mデータ取得(SQLServer用)
'*  引数　　　: pDate:日付,pKigyo:企業CD,pTenpo:店舗CD,pSyain:社員CD,pKbn:0～6(日～土),7(祝祭日)
'*  戻り値　　: SQL_SUCCESS : 成功 ,SQL_DATA_NONE : ﾃﾞｰﾀ無し ,
'*  　　　　　: SQL_NG : 異常終了
'*  備考　　　: afGetSyainM_Sの一部を変更して作成
'*  更新履歴　: 2007/02/16 Ver 002 取得項目追加  by 山村
'************************************************************************
Dim xSql As String
Dim xAryTemp() As String    'Temp配列

Dim xRs As ADODB.Recordset
Dim xIdx1 As Long           'ループカウンタ
Dim xIdx2 As Long           'ループカウンタ
Dim xColCnt As Integer
    
On Error GoTo ErrorHandler

    cfGetSyainMData = SQL_NG                 '戻り値初期化
    
    'SELECT
    xSql = "SELECT"
    xSql = xSql & " CASE WHEN 新単価開始日 > '" & pDate & "' THEN 基本単価 ELSE 新基本単価 END"
    xSql = xSql & ",CASE WHEN 新単価開始日 > '" & pDate & "' THEN 単価1 ELSE 新単価1 END"
    xSql = xSql & ",CASE WHEN 新単価開始日 > '" & pDate & "' THEN 単価2 ELSE 新単価2 END"
    xSql = xSql & ",CASE WHEN 新単価開始日 > '" & pDate & "' THEN 単価3 ELSE 新単価3 END"
    xSql = xSql & ",CASE WHEN 新単価開始日 > '" & pDate & "' THEN 単価4 ELSE 新単価4 END"
    xSql = xSql & ",基本勤務時間" & pKbn
    xSql = xSql & ",基本開始時間" & pKbn
    xSql = xSql & ",基本終了時間" & pKbn
    xSql = xSql & ",CASE WHEN 新単価開始日 > '" & pDate & "' THEN 日給 ELSE 新日給 END"
    xSql = xSql & ",CASE WHEN 新単価開始日 > '" & pDate & "' THEN 単価UP適用区分 ELSE 新単価UP適用区分 END"
    xSql = xSql & ",給与区分"
    xSql = xSql & ",社員区分"
    xSql = xSql & ",出退勤管理区分"
    'FROM
    xSql = xSql & " FROM M_社員"
    'WHERE
    xSql = xSql & " WHERE 企業CD = " & pKigyo
    xSql = xSql & " AND 社員CD = " & pSyain
    
    Set xRs = New ADODB.Recordset

    xRs.ActiveConnection = adoConn
    xRs.Source = xSql
    xRs.CursorType = adOpenKeyset
    xRs.LockType = adLockReadOnly
    xRs.Open

    If xRs.EOF = True Then
        cfGetSyainMData = SQL_DATA_NONE        '戻り値セット
        xRs.Close
        Set xRs = Nothing
        Exit Function                       '０件の時処理を抜ける
    End If

    xColCnt = xRs.Fields.Count              '列数設定

    ReDim rSyainData(xColCnt - 1)

    Do While (Not xRs.EOF)
        For xIdx1 = 0 To xColCnt - 1 Step 1
            rSyainData(xIdx1) = xRs.Fields(xIdx1)
        Next xIdx1
        xRs.MoveNext
    Loop
    xRs.Close
    Set xRs = Nothing
    
    cfGetSyainMData = SQL_SUCCESS

Exit Function
    
'*------------------*
'*   異常終了処理   *
'*------------------*
ErrorHandler:
    xRs.Close
    Set xRs = Nothing
    dbErrNumber = Err.Number
    dbErrDescription = Err.Description
    On Error GoTo 0
End Function

Public Function cfSetData(ByRef pTime() As String, ByRef rSyainData() As String, ByRef pTankaSettei() As Variant, _
                          ByVal pMarume As Integer, ByVal pKinHasu As Integer, ByRef rJinkenhi As Currency, ByRef rZangyo As Currency, _
                          ByRef rWorkTime() As Currency, ByRef rRestTime() As Currency) As Integer
'************************************************************************
'*  関数名　　: cfSetData()
'*  版数　　　: 001
'*  機能概要　: 各時間帯計算、人件費計算
'*  引数　　　: pTime(7):(0,1)出退時間と(2～7)休憩時間,pKinHasu:端数処理,pMarume:まるめ
'*            : rSyainData:(0)(新)基本単価,(1)(新)単価1,(2)(新)単価2,(3)(新)単価1,(4)(新)単価4,(5)基本勤務時間X
'*            : pTankaSettei(15):(1,4,7,10)単価1～4UP開始時間,(2,5,8,11)単価1～4UP設定,(3,6,9,12)単価1～4UP設定区分
'*            :             ,(0)適用区分,(13)残業UP設定,(14)残業UP設定区分,(15)特殊日付From,(16)特殊日付To
'*  戻り値　　: rJinkenhi:人件費,rZangyo:残業,rWorkTime:勤務時間
'*  備考　　　: cfGet_rJinkenhiの一部変更して作成
'*  更新履歴　: 2007/02/16 Ver 001 版数を001とする  by 山村
'*  更新履歴　: 2011/05/16 Rev 11.5.16 単価時間設定:UP金額の場合、正しい単価が適用されていないバグ修正 by M.Iiduka
'*  更新履歴　: 2011/09/11 Rev 11.9.11 単価：小数点以下がある場合、人件費・残業が計算されないバグ修正 by M.Iiduka
'************************************************************************

Dim apstrtan(3) As String           '単価時間
Dim StartTime As String
Dim EndTime As String
Dim wIndex As Integer               '時間帯を調べる
Dim i As Integer                    'Index
Dim j As Integer                    'Index
Dim idx As Integer
Dim TankaIdx(3) As Integer
Dim Jitudo As Currency              '実働時間
Dim xChkStaTime As String
Dim xChkEndTime As String
Dim xChkTime As String
Dim xSysDay As String

    '***    ｴﾗｰ処理ﾙｰﾁﾝ(ErrorHandler)を有効にする  ***
    
    On Error GoTo ErrorHandler
    
    cfSetData = SQL_NG
    
    apstrtan(0) = pTankaSettei(1)            '単価1開始時間
    apstrtan(1) = pTankaSettei(4)            '単価2開始時間
    apstrtan(2) = pTankaSettei(7)            '単価3開始時間
    apstrtan(3) = pTankaSettei(10)           '単価4開始時間

    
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

    Erase rWorkTime()
    Erase rRestTime()
    
    xSysDay = Format(Now, "yyyy/mm/dd")
    xChkStaTime = Format(xSysDay & " " & pTime(0), "yyyy/mm/dd hh:nn")
    
    'データチェック
    If pTime(0) <= pTime(1) Then
        xChkEndTime = Format(xSysDay & " " & pTime(1), "yyyy/mm/dd hh:nn")
    Else
        xChkEndTime = Format(Format(DateAdd("d", 1, xSysDay), "yyyy/mm/dd") & " " & pTime(1), "yyyy/mm/dd hh:nn")
    End If
    For i = 2 To 7
        If pTime(i) <> "" Then
            If pTime(0) <= pTime(i) Then
                xChkTime = Format(xSysDay & " " & pTime(i), "yyyy/mm/dd hh:nn")
            Else
                xChkTime = Format(Format(DateAdd("d", 1, xSysDay), "yyyy/mm/dd") & " " & pTime(i), "yyyy/mm/dd hh:nn")
            End If
            If xChkTime > xChkEndTime Then
                Exit Function
            End If
        End If
    Next
        
    '勤務時間の取得
    If Trim(apstrtan(TankaIdx(0))) = "" Then          '単価1開始時間のデータがなければ単価は基本単価
        If pTime(0) <= pTime(1) Then
            rWorkTime(TankaIdx(0)) = rWorkTime(TankaIdx(0)) _
                        + ((CCur(CDate(CStr(Date) & " " & pTime(1)) - CDate(CStr(Date) & " " & pTime(0))) * 1440) \ 60) _
                        + ((CCur((CDate(CStr(Date) & " " & pTime(1)) - CDate(CStr(Date) & " " & pTime(0))) * 1440) Mod 60) / 60)
        Else    '日をまたいだ時
            rWorkTime(TankaIdx(0)) = rWorkTime(TankaIdx(0)) _
                        + ((CCur(CDate(CStr(Date) & " " & pTime(1)) - CDate(CStr(DateAdd("d", -1, Date)) & " " & pTime(0))) * 1440) \ 60) _
                        + ((CCur((CDate(CStr(Date) & " " & pTime(1)) - CDate(CStr(DateAdd("d", -1, Date)) & " " & pTime(0))) * 1440) Mod 60) / 60)
        End If
        '四捨五入
        If rWorkTime(TankaIdx(0)) <> 0 Then
            rWorkTime(TankaIdx(0)) = fRound2(rWorkTime(TankaIdx(0)), 4)
        End If
    Else
        If Trim(apstrtan(TankaIdx(1))) = "" Then      '単価2開始時間のデータがなければ単価は単価1
            If pTime(0) <= pTime(1) Then
                rWorkTime(TankaIdx(1)) = rWorkTime(TankaIdx(1)) _
                            + ((CCur(CDate(CStr(Date) & " " & pTime(1)) - CDate(CStr(Date) & " " & pTime(0))) * 1440) \ 60) _
                            + ((CCur((CDate(CStr(Date) & " " & pTime(1)) - CDate(CStr(Date) & " " & pTime(0))) * 1440) Mod 60) / 60)
            Else    '日をまたいだ時
                rWorkTime(TankaIdx(1)) = rWorkTime(TankaIdx(1)) _
                            + ((CCur(CDate(CStr(Date) & " " & pTime(1)) - CDate(CStr(DateAdd("d", -1, Date)) & " " & pTime(0))) * 1440) \ 60) _
                            + ((CCur((CDate(CStr(Date) & " " & pTime(1)) - CDate(CStr(DateAdd("d", -1, Date)) & " " & pTime(0))) * 1440) Mod 60) / 60)
            End If
            '四捨五入
            If rWorkTime(TankaIdx(1)) <> 0 Then
                rWorkTime(TankaIdx(1)) = fRound2(rWorkTime(TankaIdx(1)), 4)
            End If
        Else
            
            StartTime = pTime(0)
            EndTime = ""
            Do Until pTime(1) = EndTime
                If fGetKinmuH(TankaIdx, apstrtan, StartTime, pTime(1), EndTime, wIndex) = True Then
                    If StartTime <= EndTime Then
                        rWorkTime(wIndex + 1) = rWorkTime(wIndex + 1) _
                                         + ((CCur(CDate(CStr(Date) & " " & EndTime) - CDate(CStr(Date) & " " & StartTime)) * 1440) \ 60) _
                                         + ((CCur((CDate(CStr(Date) & " " & EndTime) - CDate(CStr(Date) & " " & StartTime)) * 1440) Mod 60) / 60)
                    Else    '日をまたいだ時
                        rWorkTime(wIndex + 1) = rWorkTime(wIndex + 1) _
                                         + ((CCur(CDate(CStr(Date) & " " & EndTime) - CDate(CStr(DateAdd("d", -1, Date)) & " " & StartTime)) * 1440) \ 60) _
                                         + ((CCur((CDate(CStr(Date) & " " & EndTime) - CDate(CStr(DateAdd("d", -1, Date)) & " " & StartTime)) * 1440) Mod 60) / 60)
                    End If
                    StartTime = EndTime
                    '四捨五入
                    If rWorkTime(wIndex + 1) <> 0 Then
                        rWorkTime(wIndex + 1) = fRound2(rWorkTime(wIndex + 1), 4)
                    End If
                Else
                    cfSetData = SQL_NG
                    Exit Function
                End If
            Loop
        End If
    End If
    
    '休憩時間の取得
    i = 2
    j = 3
    Do Until Trim(pTime(i)) = "" Or Trim(pTime(i + 1)) = ""
        If Trim(apstrtan(TankaIdx(0))) = "" Then          '単価1開始時間のデータがなければ単価は基本単価
            If pTime(i) <= pTime(j) Then
                rRestTime(0) = rRestTime(0) _
                            + ((CCur(CDate(CStr(Date) & " " & pTime(j)) - CDate(CStr(Date) & " " & pTime(i))) * 1440) \ 60) _
                            + ((CCur((CDate(CStr(Date) & " " & pTime(j)) - CDate(CStr(Date) & " " & pTime(i))) * 1440) Mod 60) / 60)
            Else    '日をまたいだ時
                rRestTime(0) = rRestTime(0) _
                            + ((CCur(CDate(CStr(Date) & " " & pTime(j)) - CDate(CStr(DateAdd("d", -1, Date)) & " " & pTime(i))) * 1440) \ 60) _
                            + ((CCur((CDate(CStr(Date) & " " & pTime(j)) - CDate(CStr(DateAdd("d", -1, Date)) & " " & pTime(i))) * 1440) Mod 60) / 60)
            End If
            '四捨五入
            If rRestTime(0) <> 0 Then
                rRestTime(0) = fRound2(rRestTime(0), 4)
            End If
        Else
            If Trim(apstrtan(TankaIdx(1))) = "" Then      '単価2開始時間のデータがなければ単価は単価1
                If pTime(i) <= pTime(j) Then
                    rRestTime(1) = rRestTime(1) _
                                + ((CCur(CDate(CStr(Date) & " " & pTime(j)) - CDate(CStr(Date) & " " & pTime(i))) * 1440) \ 60) _
                                + ((CCur((CDate(CStr(Date) & " " & pTime(j)) - CDate(CStr(Date) & " " & pTime(i))) * 1440) Mod 60) / 60)
                Else    '日をまたいだ時
                    rRestTime(1) = rRestTime(1) _
                                + ((CCur(CDate(CStr(Date) & " " & pTime(j)) - CDate(CStr(DateAdd("d", -1, Date)) & " " & pTime(i))) * 1440) \ 60) _
                                + ((CCur((CDate(CStr(Date) & " " & pTime(j)) - CDate(CStr(DateAdd("d", -1, Date)) & " " & pTime(i))) * 1440) Mod 60) / 60)
                End If
                '四捨五入
                If rRestTime(1) Then
                    rRestTime(1) = fRound2(rRestTime(1), 4)
                End If
            Else
                
                StartTime = pTime(i)
                EndTime = ""
                Do Until pTime(j) = EndTime
                    If fGetKinmuH(TankaIdx, apstrtan, StartTime, pTime(j), EndTime, wIndex) = True Then
                        If StartTime <= EndTime Then
                            rRestTime(wIndex + 1) = rRestTime(wIndex + 1) _
                                             + ((CCur(CDate(CStr(Date) & " " & EndTime) - CDate(CStr(Date) & " " & StartTime)) * 1440) \ 60) _
                                             + ((CCur((CDate(CStr(Date) & " " & EndTime) - CDate(CStr(Date) & " " & StartTime)) * 1440) Mod 60) / 60)
                        Else    '日をまたいだ時
                            rRestTime(wIndex + 1) = rRestTime(wIndex + 1) _
                                             + ((CCur(CDate(CStr(Date) & " " & EndTime) - CDate(CStr(DateAdd("d", -1, Date)) & " " & StartTime)) * 1440) \ 60) _
                                             + ((CCur((CDate(CStr(Date) & " " & EndTime) - CDate(CStr(DateAdd("d", -1, Date)) & " " & StartTime)) * 1440) Mod 60) / 60)
                        End If
                        StartTime = EndTime
                        '四捨五入
                        If rRestTime(wIndex + 1) Then
                            rRestTime(wIndex + 1) = fRound2(rRestTime(wIndex + 1), 4)
                        End If
                    Else
                        cfSetData = SQL_NG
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
    
    '人件費の取得
    rJinkenhi = 0
    For i = 1 To 4
        '単価時間の設定
        If Trim(apstrtan(TankaIdx(i - 1))) = "" Then
            If i = 1 Then
                rJinkenhi = CCur(rSyainData(0)) * (rWorkTime(0) - rRestTime(0))
            End If
            Exit For
        Else
            '単価の設定
            If CCur(rSyainData(1)) + CCur(rSyainData(2)) + CCur(rSyainData(3)) + CCur(rSyainData(4)) <> 0 Then
                rJinkenhi = rJinkenhi + CCur(rSyainData(i)) * (rWorkTime(i) - rRestTime(i))
            Else
                'UP率の設定
                If CCur(rSyainData(0)) <> 0 Then          '単価の設定が行われている
                    If pTankaSettei(3 + (i - 1) * 3) = 0 Then
                        rJinkenhi = rJinkenhi + (CCur(rSyainData(0)) + CCur(IIf(Trim(pTankaSettei(2 + (i - 1) * 3)) = "", 0, pTankaSettei(2 + (i - 1) * 3)))) * (rWorkTime(i) - rRestTime(i))
                    Else
                        rJinkenhi = rJinkenhi + (CCur(rSyainData(0)) * CCur(IIf(Trim(pTankaSettei(2 + (i - 1) * 3)) = "", 0, pTankaSettei(2 + (i - 1) * 3)) + 1)) * (rWorkTime(i) - rRestTime(i))
                    End If
                End If
            End If
        End If
    Next i
    
    '残業
    rZangyo = 0
    Jitudo = 0
    Jitudo = rWorkTime(0) + rWorkTime(1) + rWorkTime(2) + rWorkTime(3) + rWorkTime(4) _
              - (rRestTime(0) + rRestTime(1) + rRestTime(2) + rRestTime(3) + rRestTime(4))
    If Jitudo > CCur(rSyainData(5)) Then
        rZangyo = Jitudo - CCur(rSyainData(5))
        If pTankaSettei(14) = 0 Then
            If CCur(rSyainData(0)) <> 0 Then
                rJinkenhi = rJinkenhi + (pTankaSettei(13) * rZangyo)
            End If
        Else
            rJinkenhi = rJinkenhi + ((CCur(rSyainData(0)) * pTankaSettei(13)) * rZangyo)
        End If
    ElseIf Jitudo < 0 Then
        rJinkenhi = 0
        rZangyo = 0
    End If

    '金額端数処理
    If pMarume = 0 Then
        If pKinHasu = 0 And rJinkenhi <> 0 Then         '切上
            rJinkenhi = fRoundUp(rJinkenhi, 0)
        ElseIf pKinHasu = 1 And rJinkenhi <> 0 Then     '切捨
            rJinkenhi = fRoundDown(rJinkenhi, 0)
        ElseIf pKinHasu = 2 And rJinkenhi <> 0 Then     '四捨五入
            rJinkenhi = fRound2(rJinkenhi, 0)
        End If
    End If
    
    cfSetData = SQL_SUCCESS
    Exit Function
    
'*------------------*
'*   異常終了処理   *
'*------------------*
ErrorHandler:
    cfSetData = SQL_NG
    On Error GoTo 0

End Function

Public Sub csGetTimeKeihi(ByVal pStaTime As String, ByVal pEndTime As String, _
                          ByVal pRestSta1 As String, ByVal pRestEnd1 As String, _
                          ByVal pRestSta2 As String, ByVal pRestEnd2 As String, _
                          ByVal pRestSta3 As String, ByVal pRestEnd3 As String, _
                          ByVal pKinmuSta As String, ByVal pKinmuEnd As String, _
                          ByVal pKikanSta As String, ByVal pKikanEnd As String, _
                          ByRef pTanka() As String, ByVal pBaseTime As Currency, _
                          ByRef rTime As Currency, ByRef rJinkenhi As Currency, _
                          ByRef rTimeTbl() As Currency, Optional ByVal pLine As Integer = -1, Optional ByVal pOuenFlg As Integer = 1)
'************************************************************************
'*  関数名　　: csGetTimeKeihi()
'*  版数　　　: 001
'*  機能概要　: 対象期間(pStaTime～pEndTime)の時間、人件費を返す
'*  引数　　　: pStaTime:計算開始時間, pEndTime:計算終了時間
'*            : pRestSta1:休憩1開始時間, pRestEnd1:休憩1終了時間
'*            : pRestSta2:休憩2開始時間, pRestEnd2:休憩2終了時間
'*            : pRestSta3:休憩3開始時間, pRestEnd3:休憩3終了時間
'*            : pKikanSta:基本勤務開始時間, pKikanEnd:基本勤務終了時間
'*            : pKinmuSta:出勤時間, pKinmuEnd:退勤時間
'*            : pTanka:単価(0:残業UP単価,1～4:単価1～4) UP済単価 行1:単価1～4時間帯(列0は"")
'*            : pBaseTime:基本勤務時間
'*            : pLine:強制設定行 (-1)の場合は無視, pOuenFlg(人件費,時間をマイナスしたい場合は-1)
'*  戻り値　　: rTime:時間,rJinkenhi:人件費
'*            : rTimeTbl():ﾀｲﾑﾃｰﾌﾞﾙ
'*            :   行0 単価時間帯
'*            :   行1 計算時間
'*            :   行2 勤務時間
'*            :   行3 残業時間
'*            :   行4 対象期間
'*            :   行5 人件費
'*  備考　　　: 配列内の人件費は誤差防止の為、単純に時間給を掛けているので、使用する場合は気をつけること
'*            : ※15分単位なら4で割る,10分単位なら6で割るetc
'*  更新履歴　: 2007/02/21 Ver 001 版数を001とする  by 山村
'*  更新履歴  : 2007/12/10 Rev 7.12.4 24時間労働時の残業計算のバグ修正(LOOPが１周足りない) by Iiduka
'*  更新履歴  : 2009/07/06 Rev 9.7.6 休憩時間帯も残業対象とされているバグ修正 by Iiduka
'*  更新履歴  : 2011/02/07 Rev 11.2.7 休憩の開始と終了が同時刻の場合のバグ修正 by 土井
'*  更新履歴  : 2011/09/10 Rev 11.9.9 残業判断バグ修正(計算開始時間からの残業時間を数えていた) by M.Iiduka
'************************************************************************
Dim xFromTime As String
Dim xToTime As String
Dim xTime As Integer
Dim xTempTimeTbl() As Integer
Dim xFlg As Integer
Dim xLoopCol As Integer
Dim xBunkatsu As Integer    '1時間を何分割しているか
Dim xLast As Integer


    xBunkatsu = (UBound(rTimeTbl, 1) + 1) / 24
    pBaseTime = pBaseTime * xBunkatsu
    If pStaTime = "" Or pStaTime = "" Then
    '計算対象期間が入っていない場合は処理を抜ける
        rTime = 0
        rJinkenhi = 0
        Exit Sub
    End If
    
    If pLine = -1 Then
        '単価時間帯の設定
        For xLoopCol = 0 To 3
            xFromTime = pTanka(xLoopCol + 1, 0)
            If xLoopCol + 2 > 3 Then
                xToTime = pTanka(1, 0)
            Else
                xToTime = pTanka(xLoopCol + 2, 0)
                If xToTime = "" Then
                    xToTime = pTanka(1, 0)
                    Call cfSetTimeTbl2(xFromTime, xToTime, rTimeTbl, xLoopCol + 1, 0)
                    Exit For
                End If
            End If
            Call cfSetTimeTbl2(xFromTime, xToTime, rTimeTbl, xLoopCol + 1, 0)
        Next
        '計算期間設定
        Call cfSetTimeTbl2(pStaTime, pEndTime, rTimeTbl, 1, 1)
        '対象期間設定
        Call cfSetTimeTbl2(pKikanSta, pKikanEnd, rTimeTbl, 1, 4)
        '出勤設定
        Call cfSetTimeTbl2(pKinmuSta, pKinmuEnd, rTimeTbl, 1, 2)
        'Rev 11.2.7 休憩の開始と終了が同時刻の場合も休憩設定処理の対象外とする
        'If pRestSta1 <> "" Then
        If pRestSta1 <> "" And (pRestSta1 <> pRestEnd1) Then
            '休憩1設定
            Call cfSetTimeTbl2(pRestSta1, pRestEnd1, rTimeTbl, 0, 2)
        End If
        'If pRestSta2 <> "" Then
        If pRestSta2 <> "" And (pRestSta2 <> pRestEnd2) Then
            '休憩2設定
            Call cfSetTimeTbl2(pRestSta2, pRestEnd2, rTimeTbl, 0, 2)
        End If
        'If pRestSta3 <> "" Then
        If pRestSta3 <> "" And (pRestSta3 <> pRestEnd3) Then
            '休憩3設定
            Call cfSetTimeTbl2(pRestSta3, pRestEnd3, rTimeTbl, 0, 2)
        End If
        '残業時間の設定
        xLoopCol = (DatePart("h", pKinmuSta) + DatePart("n", pKinmuSta) / 60) * xBunkatsu
        xLast = xLoopCol
        If xLast < 0 Then
            xLast = UBound(rTimeTbl, 1)
        End If
        Do
            If rTimeTbl(xLoopCol, 2) = 1 Then
                pBaseTime = pBaseTime - 1
                If pBaseTime < 0 Then
                    
                    rTimeTbl(xLoopCol, 3) = 1
                End If
            End If
            xLoopCol = xLoopCol + 1
            If xLoopCol > UBound(rTimeTbl, 1) Then
                xLoopCol = 0
            End If
            
        Loop Until xLoopCol = xLast
    Else
        For xLoopCol = 0 To UBound(rTimeTbl, 1)
            rTimeTbl(xLoopCol, 6) = 0
        Next
         '応援時間設定
        Call cfSetTimeTbl2(pStaTime, pEndTime, rTimeTbl, 1, pLine)
    End If
        
    '時間、人件費計算
    For xLoopCol = 0 To UBound(rTimeTbl, 1)
        If pLine = -1 Then
            xFlg = 1
        Else
            xFlg = rTimeTbl(xLoopCol, 6)
        End If
        '人件費
        
        rTimeTbl(xLoopCol, 5) = CCur(rTimeTbl(xLoopCol, 5)) + ((rTimeTbl(xLoopCol, 1) * rTimeTbl(xLoopCol, 2) * rTimeTbl(xLoopCol, 4) * CCur(pTanka(rTimeTbl(xLoopCol, 0), 1)) * xFlg) _
                                         + (rTimeTbl(xLoopCol, 1) * rTimeTbl(xLoopCol, 2) * rTimeTbl(xLoopCol, 4) * rTimeTbl(xLoopCol, 3) * pTanka(0, 1) * xFlg)) * pOuenFlg
        rJinkenhi = rJinkenhi + (rTimeTbl(xLoopCol, 1) * rTimeTbl(xLoopCol, 2) * rTimeTbl(xLoopCol, 4) * CCur(pTanka(rTimeTbl(xLoopCol, 0), 1)) * xFlg) _
                                         + (rTimeTbl(xLoopCol, 1) * rTimeTbl(xLoopCol, 2) * rTimeTbl(xLoopCol, 4) * rTimeTbl(xLoopCol, 3) * pTanka(0, 1) * xFlg)
        rTime = rTime + (rTimeTbl(xLoopCol, 1) * rTimeTbl(xLoopCol, 2) * rTimeTbl(xLoopCol, 4) * xFlg)
    Next
    
    rJinkenhi = rJinkenhi / xBunkatsu
    rTime = rTime / (UBound(rTimeTbl, 1) + 1) * 24
    
Exit Sub
    
'*------------------*
'*   異常終了処理   *
'*------------------*
ErrorHandler:
    On Error GoTo 0

End Sub

Public Sub csGetTimeKeihiNew(ByVal pStaTime As String, ByVal pEndTime As String, _
                          ByVal pRestSta1 As String, ByVal pRestEnd1 As String, _
                          ByVal pRestSta2 As String, ByVal pRestEnd2 As String, _
                          ByVal pRestSta3 As String, ByVal pRestEnd3 As String, _
                          ByVal pKinmuSta As String, ByVal pKinmuEnd As String, _
                          ByVal pKikanSta As String, ByVal pKikanEnd As String, _
                          ByRef pTanka() As String, ByVal pBaseTime As Currency, _
                          ByVal pGekkyuJinkenhi As Currency, ByVal pJitudo As Currency, _
                          ByRef rTime As Currency, ByRef rJinkenhi As Currency, _
                          ByRef rTimeTbl() As Currency, Optional ByVal pLine As Integer = -1, Optional ByVal pOuenFlg As Integer = 1)
'************************************************************************
'*  関数名　　: csGetTimeKeihiNew()
'*  版数　　　: 001
'*  機能概要　: 対象期間(pStaTime～pEndTime)の時間、人件費を返す(新勤怠シフト対応版)
'*          　: ※csGetTimeKeihi()を移行
'*  引数　　　: pStaTime:計算開始時間, pEndTime:計算終了時間
'*            : pRestSta1:休憩1開始時間, pRestEnd1:休憩1終了時間
'*            : pRestSta2:休憩2開始時間, pRestEnd2:休憩2終了時間
'*            : pRestSta3:休憩3開始時間, pRestEnd3:休憩3終了時間
'*            : pKikanSta:基本勤務開始時間, pKikanEnd:基本勤務終了時間
'*            : pKinmuSta:出勤時間, pKinmuEnd:退勤時間
'*            : pTanka:単価(0:残業UP単価,1～4:単価1～4) UP済単価 行1:単価1～4時間帯(列0は"")
'*            : pBaseTime:基本勤務時間
'*            : pGekkyuJinkenhi:月給人件費, pJitudo:実働時間(B_勤怠F.実労働時間)
'*            : pLine:強制設定行 (-1)の場合は無視, pOuenFlg(人件費,時間をマイナスしたい場合は-1)
'*  戻り値　　: rTime:時間,rJinkenhi:人件費
'*            : rTimeTbl():ﾀｲﾑﾃｰﾌﾞﾙ
'*            :   行0 単価時間帯
'*            :   行1 計算時間
'*            :   行2 勤務時間
'*            :   行3 残業時間
'*            :   行4 対象期間
'*            :   行5 人件費
'*  備考　　　: 配列内の人件費は誤差防止の為、単純に時間給を掛けているので、使用する場合は気をつけること
'*            : ※15分単位なら4で割る,10分単位なら6で割るetc
'*  更新履歴　: 2012/01/09 Rev 12.1.9 新規作成 by M.Iiduka
'************************************************************************
Dim xFromTime As String
Dim xToTime As String
Dim xTime As Integer
Dim xTempTimeTbl() As Integer
Dim xFlg As Integer
Dim xLoopCol As Integer
Dim xBunkatsu As Integer    '1時間を何分割しているか
Dim xLast As Integer


    xBunkatsu = (UBound(rTimeTbl, 1) + 1) / 24
    pBaseTime = pBaseTime * xBunkatsu
    If pStaTime = "" Or pStaTime = "" Then
    '計算対象期間が入っていない場合は処理を抜ける
        rTime = 0
        rJinkenhi = 0
        Exit Sub
    End If
    
    If pLine = -1 Then
        '単価時間帯の設定
        For xLoopCol = 0 To 3
            xFromTime = pTanka(xLoopCol + 1, 0)
            If xLoopCol + 2 > 3 Then
                xToTime = pTanka(1, 0)
            Else
                xToTime = pTanka(xLoopCol + 2, 0)
                If xToTime = "" Then
                    xToTime = pTanka(1, 0)
                    Call cfSetTimeTbl2(xFromTime, xToTime, rTimeTbl, xLoopCol + 1, 0)
                    Exit For
                End If
            End If
            Call cfSetTimeTbl2(xFromTime, xToTime, rTimeTbl, xLoopCol + 1, 0)
        Next
        '計算期間設定
        Call cfSetTimeTbl2(pStaTime, pEndTime, rTimeTbl, 1, 1)
        '対象期間設定
        'Call cfSetTimeTbl2(pKikanSta, pKikanEnd, rTimeTbl, 1, 4)
        Call cfSetTimeTbl2("00:00", "00:00", rTimeTbl, 1, 4) '基本勤務開始～終了の範囲制御ははずす Rev 12.1.9
        '出勤設定
        Call cfSetTimeTbl2(pKinmuSta, pKinmuEnd, rTimeTbl, 1, 2)
        'Rev 11.2.7 休憩の開始と終了が同時刻の場合も休憩設定処理の対象外とする
        'If pRestSta1 <> "" Then
        If pRestSta1 <> "" And (pRestSta1 <> pRestEnd1) Then
            '休憩1設定
            Call cfSetTimeTbl2(pRestSta1, pRestEnd1, rTimeTbl, 0, 2)
        End If
        'If pRestSta2 <> "" Then
        If pRestSta2 <> "" And (pRestSta2 <> pRestEnd2) Then
            '休憩2設定
            Call cfSetTimeTbl2(pRestSta2, pRestEnd2, rTimeTbl, 0, 2)
        End If
        'If pRestSta3 <> "" Then
        If pRestSta3 <> "" And (pRestSta3 <> pRestEnd3) Then
            '休憩3設定
            Call cfSetTimeTbl2(pRestSta3, pRestEnd3, rTimeTbl, 0, 2)
        End If
        '残業時間の設定
        xLoopCol = (DatePart("h", pKinmuSta) + DatePart("n", pKinmuSta) / 60) * xBunkatsu
        xLast = xLoopCol
        If xLast < 0 Then
            xLast = UBound(rTimeTbl, 1)
        End If
        Do
            If rTimeTbl(xLoopCol, 2) = 1 Then
                pBaseTime = pBaseTime - 1
                If pBaseTime < 0 Then
                    
                    rTimeTbl(xLoopCol, 3) = 1
                End If
            End If
            xLoopCol = xLoopCol + 1
            If xLoopCol > UBound(rTimeTbl, 1) Then
                xLoopCol = 0
            End If
            
        Loop Until xLoopCol = xLast
    Else
        For xLoopCol = 0 To UBound(rTimeTbl, 1)
            rTimeTbl(xLoopCol, 6) = 0
        Next
         '応援時間設定
        Call cfSetTimeTbl2(pStaTime, pEndTime, rTimeTbl, 1, pLine)
    End If
        
    '時間、人件費計算
    For xLoopCol = 0 To UBound(rTimeTbl, 1)
        If pLine = -1 Then
            xFlg = 1
        Else
            xFlg = rTimeTbl(xLoopCol, 6)
        End If
        '人件費
        rTimeTbl(xLoopCol, 5) = CCur(rTimeTbl(xLoopCol, 5)) + ((rTimeTbl(xLoopCol, 1) * rTimeTbl(xLoopCol, 2) * rTimeTbl(xLoopCol, 4) * CCur(pTanka(rTimeTbl(xLoopCol, 0), 1)) * xFlg) _
                                         + (rTimeTbl(xLoopCol, 1) * rTimeTbl(xLoopCol, 2) * rTimeTbl(xLoopCol, 4) * rTimeTbl(xLoopCol, 3) * pTanka(0, 1) * xFlg)) * pOuenFlg
        rJinkenhi = rJinkenhi + (rTimeTbl(xLoopCol, 1) * rTimeTbl(xLoopCol, 2) * rTimeTbl(xLoopCol, 4) * CCur(pTanka(rTimeTbl(xLoopCol, 0), 1)) * xFlg) _
                                         + (rTimeTbl(xLoopCol, 1) * rTimeTbl(xLoopCol, 2) * rTimeTbl(xLoopCol, 4) * rTimeTbl(xLoopCol, 3) * pTanka(0, 1) * xFlg)
        
        rTime = rTime + (rTimeTbl(xLoopCol, 1) * rTimeTbl(xLoopCol, 2) * rTimeTbl(xLoopCol, 4) * xFlg)
    Next
    
    
    rJinkenhi = rJinkenhi / xBunkatsu
    rTime = rTime / (UBound(rTimeTbl, 1) + 1) * 24
    
    '※月給があれば
    If pGekkyuJinkenhi > 0 And pJitudo > 0 Then
        For xLoopCol = 0 To UBound(rTimeTbl, 1)
            If pLine = -1 Then
                xFlg = 1
            Else
                xFlg = rTimeTbl(xLoopCol, 6)
            End If
            rTimeTbl(xLoopCol, 5) = CCur(rTimeTbl(xLoopCol, 5)) + (rTimeTbl(xLoopCol, 1) * rTimeTbl(xLoopCol, 2) * rTimeTbl(xLoopCol, 4) * pGekkyuJinkenhi / pJitudo * xFlg * pOuenFlg)
        Next
        rJinkenhi = pGekkyuJinkenhi / pJitudo * rTime
    End If

    
Exit Sub
    
'*------------------*
'*   異常終了処理   *
'*------------------*
ErrorHandler:
    On Error GoTo 0

End Sub

Public Sub cfSetTimeTbl2(xFromTime As String, xToTime As String, _
                        xTimeTbl() As Currency, xValue As Integer, Optional xRow As Integer = 0, _
                        Optional xMode As Integer = 0)
'************************************************************************
'*  関数名　　: Public Sub cfSetTimeTbl()
'*  版数　　　: 001
'*  機能概要　: ﾀｲﾑﾃｰﾌﾞﾙ作成
'*  引数　　　: xFromTime～xToTimeﾀｲﾑﾃｰﾌﾞﾙ設定期間 ,xTimeTbl:ﾀｲﾑﾃｰﾌﾞﾙ ,xValue:設定値
'*  引数　　　: xMode:ﾓｰﾄﾞ(0:値置換, 1:値加算) ,xRow:設定行
'*  戻り値　　:
'*  備考　　　:
'*  更新履歴　: 2007/02/23 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xIdx As Integer
Dim xTimeSpn As Integer
Dim xTempTime As String
    
    If Trim(xFromTime) = "" Then Exit Sub
    xTimeSpn = 60 / ((UBound(xTimeTbl, 1) + 1) / 24)
    xTempTime = "00:00"
    For xIdx = 0 To UBound(xTimeTbl, 1)
        '開始時刻・終了時刻大小判定
        If xFromTime < xToTime Then
            If xTempTime >= Format(xFromTime, "hh:nn") And xTempTime < Format(xToTime, "hh:nn") Then
                If xMode = 1 Then
                    xTimeTbl(xIdx, xRow) = xTimeTbl(xIdx, xRow) + xValue
                Else
                    xTimeTbl(xIdx, xRow) = xValue
                End If
            End If
        Else
            If xTempTime >= Format(xFromTime, "hh:nn") Or xTempTime < Format(xToTime, "hh:nn") Then
                If xMode = 1 Then
                    xTimeTbl(xIdx, xRow) = xTimeTbl(xIdx, xRow) + xValue
                Else
                    xTimeTbl(xIdx, xRow) = xValue
                End If
            End If
        End If
        xTempTime = Format(DateAdd("n", xTimeSpn, xTempTime), "hh:nn")
    Next
    
End Sub















Public Function cfIsNotReigaiData(ByVal pShukkinTime As String, ByVal pTaikinTime As String, _
                                    ByVal pRestSta1 As String, ByVal pRestEnd1 As String, _
                                    ByVal pRestSta2 As String, ByVal pRestEnd2 As String, _
                                    ByVal pRestSta3 As String, ByVal pRestEnd3 As String)
'************************************************************************
'*  関数名　　  : cfIsNotReigaiData()
'*  機能概要　  : 勤怠データが例外データかどうかを判断
'*  引数　　　  : pShukkinTime :出勤時間
'*              : pTaikinTime  :退勤時間
'*              : pRestSta1    :休憩1開始時間
'*              : pRestEnd1    :休憩1終了時間
'*              : pRestSta2    :休憩2開始時間
'*              : pRestEnd2    :休憩2終了時間
'*              : pRestSta3    :休憩3開始時間
'*              : pRestEnd3    :休憩3終了時間
'*  戻り値      : True:例外データではない、False:例外データ
'*  備考        :
'*  更新履歴    : Rev 12.9.11 新規作成 by 鈴木
'************************************************************************
    Dim xIdx
    
On Error GoTo ErrorHandler
    
    cfIsNotReigaiData = False
    
    '出勤時間、退勤時間が未入力の場合 ⇒ 例外データ
    If (pShukkinTime = "") Or (pTaikinTime = "") Then Exit Function
    
    '開始時間、終了時間のどちらかしか入力のない休憩が存在する場合 ⇒ 例外データ
    If (Len(pRestSta1 & pRestEnd1) = 5) Or (Len(pRestSta2 & pRestEnd2) = 5) Or (Len(pRestSta3 & pRestEnd3) = 5) Then Exit Function
    
    '休憩の入力順が正しくない場合 ⇒ 例外データ
    If (pRestSta1 = "" And pRestSta2 <> "") Or ((pRestSta1 = "" Or pRestSta2 = "") And pRestSta3 <> "") Then Exit Function
    
    '休憩が被っている場合 ⇒ 例外データ
    If pRestSta2 <> "" Then
        If cfCompareTime(pShukkinTime, pRestEnd1, pRestSta2) = -1 Then Exit Function
        If pRestSta3 <> "" Then
            If cfCompareTime(pShukkinTime, pRestEnd2, pRestSta3) = -1 Then Exit Function
        End If
    End If
    
    '休憩時間の妥当性チェック(勤務時間の範囲内か)
    If pShukkinTime <= pTaikinTime Then
        '勤務時間が日跨ぎではない場合
        '  休憩時間が日跨ぎの場合 ⇒ 例外データ
        '  休憩開始時間 < 出勤時間 または 退勤時間 < 休憩終了時間 の場合 ⇒ 例外データ
        If pRestSta1 <> "" Then
            If pRestEnd1 < pRestSta1 Then Exit Function
            If (pRestSta1 < pShukkinTime) Or (pTaikinTime < pRestEnd1) Then Exit Function
            If pRestSta2 <> "" Then
                If pRestEnd2 < pRestSta2 Then Exit Function
                If (pRestSta2 < pShukkinTime) Or (pTaikinTime < pRestEnd2) Then Exit Function
                If pRestSta3 <> "" Then
                    If pRestEnd3 < pRestSta3 Then Exit Function
                    If (pRestSta3 < pShukkinTime) Or (pTaikinTime < pRestEnd2) Then Exit Function
                End If
            End If
        End If
    Else
        '勤務時間が日跨ぎの場合
        '  休憩時間が日跨ぎの場合
        '    休憩開始時間 < 出勤時間 または 退勤時間 < 休憩終了時間 の場合 ⇒ 例外データ
        '  休憩時間が日跨ぎではない場合
        '    出勤時間 <= 休憩開始時間 <= 退勤時間 または 出勤時間 <= 休憩終了時間 <= 退勤時間 の場合 ⇒ 例外データ
        If pRestSta1 <> "" Then
            If pRestEnd1 < pRestSta1 Then
                If (pRestSta1 < pShukkinTime) Or (pTaikinTime < pRestEnd1) Then Exit Function
            Else
                If (pShukkinTime <= pRestSta1 And pRestSta1 <= pTaikinTime) Or (pShukkinTime <= pRestEnd1 And pRestEnd1 <= pTaikinTime) Then Exit Function
            End If
            If pRestSta2 <> "" Then
                If pRestEnd2 < pRestSta2 Then
                    If (pRestSta2 < pShukkinTime) Or (pTaikinTime < pRestEnd2) Then Exit Function
                Else
                    If (pShukkinTime <= pRestSta2 And pRestSta2 <= pTaikinTime) Or (pShukkinTime <= pRestEnd2 And pRestEnd2 <= pTaikinTime) Then Exit Function
                End If
                If pRestSta3 <> "" Then
                    If pRestEnd3 < pRestSta3 Then
                        If (pRestSta3 < pShukkinTime) Or (pTaikinTime < pRestEnd3) Then Exit Function
                    Else
                        If (pShukkinTime <= pRestSta3 And pRestSta3 <= pTaikinTime) Or (pShukkinTime <= pRestEnd3 And pRestEnd3 <= pTaikinTime) Then Exit Function
                    End If
                End If
            End If
        End If
    End If
    
    '例外データでは無い
    cfIsNotReigaiData = True
    
Exit Function
    
'*------------------*
'*   異常終了処理   *
'*------------------*
ErrorHandler:
    On Error GoTo 0

End Function


Function cfCompareTime(xDataChangeTime, xStartTime, xEndTime)
'************************************************************************
'*  関数名      : cfCompareTime
'*  機能概要    : 時間の大小比較
'*  引数        : xDataChangeTime : 日付切替時間(hh:mm)
'*              : xStartTime      : 開始時間(hh:mm)
'*              : xEndTime        : 終了時間(hh:mm)
'*  戻り値      : 1:開始時間のほうが早い、0:等しい、-1:終了時間のほうが早い
'*  備考        :
'*  更新履歴    : Rev 2011/12/15 新規作成 by 鈴木
'************************************************************************
    
On Error Resume Next
    
    cfCompareTime = 0
    
    If xStartTime <> xEndTime Then
        If xEndTime < xDataChangeTime And xDataChangeTime <= xStartTime Then
            '終了時間のみ日跨ぎが発生している場合 ⇒ 開始時間の方が早い
            cfCompareTime = 1
        ElseIf xStartTime < xDataChangeTime And xDataChangeTime <= xEndTime Then
            '開始時間のみ日跨ぎが発生している場合 ⇒ 終了時間の方が早い
            cfCompareTime = -1
        Else
            '上記以外の場合 ⇒ 時間を比較して判断
            If xStartTime < xEndTime Then
                cfCompareTime = 1
            Else
                cfCompareTime = -1
            End If
        End If
    End If
    
End Function


