VERSION 5.00
Begin VB.Form gmf510 
   Appearance      =   0  'ﾌﾗｯﾄ
   BackColor       =   &H80000005&
   Caption         =   "Form1"
   ClientHeight    =   600
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   855
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   ScaleHeight     =   600
   ScaleWidth      =   855
   StartUpPosition =   3  'Windows の既定値
   Visible         =   0   'False
End
Attribute VB_Name = "gmf510"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'*********************************************************
'*  プログラム名 : CSVﾀﾞｳﾝﾛｰﾄﾞ(gmf510)
'*  更新日付     : 2002/05/15 新規作成     Ver1.0.0   ミヤギ
'*               : 2004/11/09 処理ステータスの見直し  Rev 4.11.9 By 山村
'*               : 2005/12/12 WM_CSVﾀﾞｳﾝﾛｰﾄﾞテーブル項目「ID」追加対応 Rev 5.12.12 by 安倍
'*               : 2007/04/12 ﾍｯﾀﾞ情報出力対応,ﾛｸﾞ出力対応 Rev 7.4.12 by 山村
'*               : 2010/06/11 高速化,メモリ使用量抑制 Rev 10.6.11 by oisi
'*               : 2010/12/09 固定長ﾀﾞｳﾝﾛｰﾄﾞ対応　Rev 10.12.9 by 神田
'*               : 2011/01/06 最終行にカンマを付与するように修正　Rev 11.1.6 by 山村
'*               : 2011/02/28 空文字が１列目にある場合のバグ修正　Rev 11.2.28 by 山村
'*               : 2012/05/26 ﾒﾆｭｰCD型・桁数変更対応(固定長時のﾒﾆｭｰCD 8⇒14桁) by tamura
'*               : Rev 12.5.31 【案件No.369】[商奉行] 特別ﾗﾍﾞﾙ置換マスタ対応 by 吉村
'*               : Rev 12.6.27 ﾒﾆｭｰCD型・桁数変更対応(固定長時のﾒﾆｭｰCD 14⇒8桁 に戻す) by tamura
'*               : Rev 19.9.27 No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 白水
'*               : Rev 20.1.14  No.34 店舗価格、本部価格の表示の改修（s-1014） by 川村
'*********************************************************
Option Explicit
Option Base 0

Private agstrSQL As String
Private agDataTable() As String
Private agintIndex As Currency
Private xRs As New Recordset
Private agTemp As String
Private apAspitType As Integer
Private agErrMsg_ASPIT As String
Private agFileName As String
Private xPath As String
Private xWorkPath As String
Private agstrSelect As String
Private aglngKigyoCD As Long
Private agstrSessionID As String
Private agstrServerName As String
Private agintFlg As Integer
Private agstrSakuseiYMD As String
Private agstrSysDate As String
Private apintHedOutFlg As Integer       'ﾍｯﾀﾞ出力ﾌﾗｸﾞ
Private apintOutputType As Integer      '出力形式(0:CSV 1:固定長)

Private apstrShiireDateName As String   '仕入日名称

'定数（WM_CSVﾀﾞｳﾝﾛｰﾄﾞの項目参照用）
Private Const COL_KIGYO As Integer = 0      '企業CD
Private Const COL_USERTYPE As Integer = 1   '利用者区分
Private Const COL_SQL As Integer = 2        'SQL文
Private Const COL_FLG As Integer = 3        '処理ﾌﾗｸﾞ
Private Const COL_TBLNM As Integer = 4      'ﾃｰﾌﾞﾙ名称
Private Const COL_SELFIELD As Integer = 5   '選択項目
Private Const COL_ID As Integer = 6         'ID
Private Const COL_OUTPUT As Integer = 7     'ﾍｯﾀﾞ出力区分
Private Const COL_CRETIME As Integer = 8    '作成日時
Private Const COL_TYPEOUTPUT As Integer = 9 'ﾌｧｲﾙ出力形式

Public agLogFlg As String               'ﾛｸﾞ吐出しﾌﾗｸﾞ(INIより取得)
Public agBcpFlg As String               'BCP使用ﾌﾗｸﾞ(INIより取得)

'CAB圧縮API
Private Declare Function Cab Lib "cab32" (ByVal hwnd As Long, ByVal pszCmdLine As String, ByVal pszOutput As String, _
                ByVal dwSize As Long) As Long

Private Sub Form_Load()
    
    Call main
    Call cfCloseDatabase
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("Form_Load", "処理終了", "gmf510", CInt(agLogFlg))
    Unload Me
    
End Sub

Private Sub main()
'************************************************************************
'*  関数名    : main
'*  版数      : 002
'*  機能概要  : ﾒｲﾝ処理
'*  引数      : なし
'*  戻り値    : なし
'*  備考      :
'*  更新履歴  : 2002/05/15 Ver 001 版数を001とする  by 宮城
'*            : 2010/12/09 Rev 10.12.9 引数に出力形式(CSV or 固定長)を追加  by 神田
'*            : Rev 20.1.14  No.34 店舗価格、本部価格の表示の改修（s-1014） by 川村
'************************************************************************

Dim xHikisu As String
    
'    On Error Resume Next
    
    agLogFlg = Trim(INIGetSettingString("LOG", "gmf510", CurDir & "\CONST.INI"))
    If agLogFlg = "" Then agLogFlg = "0"
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("Main", "処理開始", "gmf510", CInt(agLogFlg))
    
    xHikisu = Command()
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("Main", "引数:" & xHikisu, "gmf510", CInt(agLogFlg))
    
    agstrSessionID = CCur(Left(xHikisu, 20))
    agstrSakuseiYMD = Mid(xHikisu, 21, 19)
    agstrServerName = Trim(Mid(xHikisu, 40, 20))
    apAspitType = Mid(xHikisu, 60, 1)
    agstrSysDate = agstrSakuseiYMD
    
    'BCP使用ﾌﾗｸﾞ取得
    agBcpFlg = Trim(INIGetSettingString("BCP", "BCP", CurDir & "\CONST.INI"))
    If agBcpFlg = "" Then agBcpFlg = "0"
    
     'ﾃﾞｰﾀﾍﾞｰｽ接続
    If Not (cfConnectDatabase2(apAspitType)) Then
        Call csPutLog("Main", "ﾃﾞｰﾀﾍﾞｰｽ接続ｴﾗｰ", "Err_gmf510")
        Unload Me
    End If
    
    adoConn.CommandTimeout = 120
    
    
    If Not afGetSQL Then Exit Sub
    If Not afGetData Then Exit Sub
    If Not afSetCsv Then Exit Sub
    If Not afMakeCabFile Then Exit Sub
    
    '処理終了ﾌﾗｸﾞを立てる
    Call afUpdWk(1)


End Sub

Private Function afGetSQL()
'************************************************************************
'*  関数名    : afGetSQL
'*  版数      : 001
'*  機能概要  : SQL取得
'*  引数      : なし
'*  戻り値    : なし
'*  備考      :
'*  更新履歴  : 2002/05/15 Ver 001 版数を001とする  by 宮城
'*  更新履歴  : 2001/12/27 Rev 10.12.27 ﾌｧｲﾙ出力形式を取得  by 神田
'*            : Rev 20.1.14  No.34 店舗価格、本部価格の表示の改修（s-1014） by 川村
'************************************************************************
        
    afGetSQL = False
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afGetSQL", "SQL取得", "gmf510", CInt(agLogFlg))
    
    agstrSQL = "select 企業CD,利用者区分,SQL文,処理ﾌﾗｸﾞ,ﾃｰﾌﾞﾙ名称,選択項目,ID,ﾍｯﾀﾞ出力区分,作成日時,ﾌｧｲﾙ出力形式"
    agstrSQL = agstrSQL & " from WM_CSVﾀﾞｳﾝﾛｰﾄﾞ"
    agstrSQL = agstrSQL & " where sessionid = '" & agstrSessionID & "'"
    agstrSQL = agstrSQL & " and 作成日時 = '" & agstrSakuseiYMD & "'"
    agstrSQL = agstrSQL & " and サーバー名 = '" & agstrServerName & "'"
    agstrSQL = agstrSQL & " order by [ID]"
    Select Case cDaoSel2Mem(agstrSQL, agDataTable())
    Case SQL_NG
        Call csPutLog("afGetSQL", "SQL実行エラー:" & dbErrDescription & ":" & agstrSQL, "Err_gmf510")
        Call afUpdWk(9)
        Exit Function
    Case SQL_DATA_NONE
        Call csPutLog("afGetSQL", "対象データ無し:" & agstrSQL, "Err_gmf510")
        Call afUpdWk(9)
        Exit Function
    End Select
    
    afGetSQL = True
    
Exit Function

'Error_Proc:
'    Call asErrorLog_text_Pri(1, "ERR:" & dbErrDescription & " SESSIONID:" & agstrSessionID & " 作成日時:" & agstrSakuseiYMD)
    
End Function

Private Function afGetData()
'************************************************************************
'*  関数名    : afGetData
'*  版数      : 001
'*  機能概要  : ﾃﾞｰﾀ取得
'*  引数      : なし
'*  戻り値    : なし
'*  備考      :
'*  更新履歴  : 2002/05/15 Ver 001 版数を001とする  by 宮城
'*            : 2010/12/27 Rev 10.12.27 ﾌｧｲﾙ出力形式を追加  by 神田
'*            : Rev 12.5.31 【案件No.369】[商奉行] 特別ﾗﾍﾞﾙ置換マスタ対応 by 吉村
'************************************************************************
    Dim xCnt
    
'    On Error GoTo Error_Proc
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afGetData", "出力ﾃﾞｰﾀ取得", "gmf510", CInt(agLogFlg))
    
    afGetData = False
    
    agstrSakuseiYMD = Format(agDataTable(COL_CRETIME, 0), "yyyymmddhhmmss")
    aglngKigyoCD = agDataTable(COL_KIGYO, 0)

    agstrSQL = ""
    For xCnt = 0 To UBound(agDataTable, 2)
        agstrSQL = agstrSQL & Replace(agDataTable(COL_SQL, xCnt), "$", "'")
    Next

    agFileName = agDataTable(COL_TBLNM, 0)
    agstrSelect = agDataTable(COL_SELFIELD, 0)
    apintHedOutFlg = CInt(agDataTable(COL_OUTPUT, 0))
    xPath = "c:\tempcab\"
    xWorkPath = "c:\tempcab\" & agstrSessionID & agstrSakuseiYMD & "\"
    
    'ﾌｧｲﾙ出力形式
    apintOutputType = agDataTable(COL_TYPEOUTPUT, 0)
    
    '仕入日名称
    If cDaoGetData("MNT_特別ﾗﾍﾞﾙ置換", "置換ﾗﾍﾞﾙ", "企業区分=3 AND 企業CD=" & CStr(aglngKigyoCD) & " AND 元ﾗﾍﾞﾙ='仕入日'", apstrShiireDateName, False) = False Then
        apstrShiireDateName = "仕入日"
    End If
    
'    Select Case cDaoSel2Mem(agstrSQL, agDataTable())
'    Case SQL_NG
''        agErrMsg_ASPIT = "対象データ情報の取得に失敗しました"
'        Call csPutLog("afGetData", dbErrDescription & "  【SQL】" & agstrSQL, "Err_gmf510")
'        Call afUpdWk(2)
'        GoTo Error_Proc
'    Case SQL_DATA_NONE
''        agErrMsg_ASPIT = "対象データ情報が存在しません"
'        'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
'        Call csPutLog("afGetData", "DL対象なし", "gmf510", CInt(agLogFlg))
'        Call afUpdWk(3)
'        GoTo Error_Proc
'    End Select
    
    afGetData = True
Exit Function

Error_Proc:
    Call csPutLog("afGetData", Err.Description, "Err_gmf510")
    
End Function

Private Sub afUpdWk(ByRef pSta As Integer)
'************************************************************************
'*  関数名    : afUpdWk
'*  版数      : 001
'*  機能概要  : ｽﾃｰﾀｽ更新
'*  引数      : なし
'*  戻り値    : なし
'*  備考      :
'*  更新履歴  : 2002/05/15 Ver 001 版数を001とする  by 宮城
'*            : Rev 20.1.14  No.34 店舗価格、本部価格の表示の改修（s-1014） by 川村
'************************************************************************
Dim xSql As String

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afUpdWk", "ｽﾃｰﾀｽ更新", "gmf510", CInt(agLogFlg))
    xSql = "UPDATE WM_CSVﾀﾞｳﾝﾛｰﾄﾞ "
    xSql = xSql & " SET 処理ﾌﾗｸﾞ = " & pSta
    xSql = xSql & " WHERE SESSIONID = '" & agstrSessionID & "'"
    xSql = xSql & " AND 作成日時 = '" & agstrSysDate & "'"
    xSql = xSql & " AND サーバー名 = '" & agstrServerName & "'"
    If Not (cAdoExecSql(xSql, False)) Then
        Call csPutLog("afUpdWk", dbErrDescription & "　【SQL】" & xSql, "Err_gmf510")
    End If
    
End Sub

Private Function afSetCsv()
'************************************************************************
'*  関数名    : afSetCsv
'*  版数      : 001
'*  機能概要  : CSV出力
'*  引数      : なし
'*  戻り値    : なし
'*  備考      :
'*  更新履歴  : 2002/05/15 Ver 001 版数を001とする  by 宮城
'*            : 2010/12/09 Rev 10.12.9 固定長ﾃﾞｰﾀ作成追加  by 神田
'*            : 2011/03/25 Rev 10.3.24 bcpは使わない  by 樋野
'*            : Rev 12.5.26 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'*            : Rev 12.5.31 【案件No.369】[商奉行] 特別ﾗﾍﾞﾙ置換マスタ対応 by 吉村
'*            : Rev 12.6.27 ﾒﾆｭｰCD型・桁数変更対応(固定長時のﾒﾆｭｰCD 14⇒8桁 に戻す) by tamura
'*            : Rev 19.9.27 No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 白水
'*            : Rev 20.1.14  No.34 店舗価格、本部価格の表示の改修（s-1014） by 川村
'************************************************************************
Dim xFreefile As Integer
Dim xCol As Long
Dim xRow As Long
Dim xGyostr As String
Dim xFilelength As Long
Dim xKomoku() As String
Dim xKomokuCnt As Integer
Dim xHed As String
Dim xKey As String
Dim xSubKey As String
Dim xIdx As Long

Dim shell, bcpcmd, cpycmd
Dim xRs As New Recordset
Dim xLine As String

'固定長 変数
Dim xKigyoCd As String   '企業CD
Dim xTenpoCd As String   '店舗CD
Dim xYoyaku As String    '予約日
Dim xBumonCd As String   'ﾒﾆｭｰ部門CD
Dim xMenuCd As String    'ﾒﾆｭｰCD
Dim xMenuNm As String    'ﾒﾆｭｰ名称
Dim xBaika As String     '売価
Dim xGenka As String     '原価
Dim xRitsu() As String   '原価率
Dim xIntRitsu As String  '原価率(整数部)
Dim xDecRitsu As String  '原価率(小数部)
Dim xLeadTime As String  '発注ﾘｰﾄﾞﾀｲﾑ
Dim xZeiKbn As String    '消費税区分
Dim xZeiritsuKbn As String '消費税率区分
Dim xBikou As String     '備考

    On Error GoTo Error_Proc
    
    afSetCsv = False
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afSetCsv", "CSV出力開始", "gmf510", CInt(agLogFlg))
    
    'パス存在確認AND作成
    If Dir(xWorkPath, vbDirectory) = "" Then
        If cMakeAllDir(xWorkPath) = False Then
        End If
    End If
    
    xKomoku = Split(agstrSelect, ",")
    xKomokuCnt = UBound(xKomoku, 1)

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afSetCsv", " - 選択項目数:" & xKomokuCnt, "gmf510", CInt(agLogFlg))
    
    
    'BCPの仕様によりSQLの長さが1023バイトを超える場合は従来の方法をとる
'    If agBcpFlg = "1" And LenB(agstrSQL) < 1023 Then   '20110324削除
     If LenB(agstrSQL) > 9999 Then                      '20110324追加
        'コピー先フリーファイルナンバー取得
        xFreefile = FreeFile
        'ヘッダファイルオープン
        Open xWorkPath & agFileName & "H.csv" For Output Access Write As xFreefile
        'ヘッダファイル作成
        Print #xFreefile, agstrSelect
        Close xFreefile

        'BCPにてデータ出力
        Set shell = CreateObject("WScript.Shell")

        'BCPコマンドを編集する
        bcpcmd = "bcp """ & agstrSQL & """ queryout """ & _
                    xWorkPath & agFileName & "D.csv""" & _
                    " -c -t " & """,""" & " -S aspitq2 -U sa -P sa"

        'コマンドを発行
        shell.run "cmd /C " & bcpcmd, 0, True

        'COPYコマンドでヘッダとデータを結合する
        cpycmd = "copy /B """ & xWorkPath & agFileName & "H.csv"" + """ & _
                    xWorkPath & agFileName & "D.csv"" """ & _
                    xWorkPath & agFileName & ".csv"""

        'コマンドを発行
        shell.run "cmd /C " & cpycmd, 0, True

        Set shell = Nothing

        '作業ファイル削除
        If Dir(xWorkPath & agFileName & "H.csv", vbNormal) <> "" Then
            Kill xWorkPath & agFileName & "H.csv"
        End If
        If Dir(xWorkPath & agFileName & "D.csv", vbNormal) <> "" Then
            Kill xWorkPath & agFileName & "D.csv"
        End If
    Else
'        'コピー先フリーファイルナンバー取得
'        xFreefile = FreeFile
'        'ファイルオープン
'        Open xWorkPath & agFileName & ".csv" For Binary Access Write As xFreefile
'        agstrSelect = agstrSelect & "," & Chr(13) & Chr(10)
'
'        'ファイルサイズ取得
'        xFilelength = LOF(xFreefile)
'        Put xFreefile, xFilelength + 1, agstrSelect
'
'
'        For xRow = 0 To UBound(agDataTable, 2)
'            xKey = ""
'            xHed = ""
'            For xCol = 0 To UBound(agDataTable)
'                If xCol <= xKomokuCnt Then
'                    If xCol = 0 Then
'                        xGyostr = agDataTable(xCol, xRow)
'                    Else
'                        xGyostr = xGyostr & "," & agDataTable(xCol, xRow)
'                    End If
'                Else
'                    If xKomokuCnt + 1 = xCol Then
'                        xKey = agDataTable(xCol, xRow)
'                    Else
'                        xHed = xHed & "," & agDataTable(xCol, xRow)
'                    End If
'                End If
'            Next
'            xGyostr = xGyostr & "," & Chr(13) & Chr(10)
'            If apintHedOutFlg = 1 Then
'            'ﾍｯﾀﾞ出力有
'                If xKey <> xSubKey And xHed <> "" Then
'                    xHed = Mid(xHed, 2) & "," & Chr(13) & Chr(10)
'                    'ファイルサイズ取得
'                    xFilelength = LOF(xFreefile)
'                    Put xFreefile, xFilelength + 1, xHed
'                End If
'                xSubKey = xKey
'            End If
'            'ファイルサイズ取得
'            xFilelength = LOF(xFreefile)
'            Put xFreefile, xFilelength + 1, xGyostr
'        Next
'        Close xFreefile
        
        'データ取得
        Select Case afDaoOpenRec(agstrSQL, xRs)
        Case SQL_NG
            Call csPutLog("afGetData", dbErrDescription & "　【SQL】" & agstrSQL, "Err_gmf510")
            Call afUpdWk(2)
            GoTo Error_Proc
        Case SQL_DATA_NONE
            'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
            Call csPutLog("afGetData", "DL対象なし", "gmf510", CInt(agLogFlg))
            Call afUpdWk(3)
            GoTo Error_Proc
        End Select
        
        'コピー先フリーファイルナンバー取得
        xFreefile = FreeFile
        
'chg sta Rev 10.12.9
        If apintOutputType <> 1 Then
    '*** CSV出力の場合 ***
            'ファイルオープン
            Open xWorkPath & agFileName & ".csv" For Output Access Write As xFreefile
            'ヘッダ書き込み
            If Right(agstrSelect, 1) <> "," Then
                Print #xFreefile, Replace(agstrSelect, "仕入日", apstrShiireDateName) & ","
            Else
                Print #xFreefile, Replace(agstrSelect, "仕入日", apstrShiireDateName)
            End If
            
            '書き込み開始
            Do Until xRs.EOF
                xLine = ""
                For xCol = 0 To xRs.Fields.Count - 1
'出力列の１列目が空文字の場合のバグ修正　by yamamura  2011/2/28
'                    If xLine = "" Then
                    If xCol = 0 Then
                        If IsNull(xRs(xCol)) Then
                        Else
                            xLine = xRs(xCol)
                        End If
                    Else
                        If IsNull(xRs(xCol)) Then
                            xLine = xLine & ","
                        Else
                            xLine = xLine & "," & xRs.Fields(xCol).Value
                        End If
                    End If
                Next xCol
                If Right(agstrSelect, 1) <> "," Then
                    xLine = xLine & ","
                End If
                '1行書き込み
                Print #xFreefile, xLine
    
                xRs.MoveNext
            Loop
        Else
    '*** 固定長出力の場合 ***
            'ファイルオープン
            Open xWorkPath & agFileName & ".csv" For Output Access Write As xFreefile
            'ヘッダが存在したらヘッダ書き込み
            If agstrSelect <> "" Then
                Print #xFreefile, agstrSelect
            End If
            
            '書き込み開始
            xIdx = 1
            '企業CD,店舗CD,備考は固定
            xKigyoCd = afSetKoteicho(aglngKigyoCD, 8, 0, 0) '企業CD
            xTenpoCd = afSetKoteicho(CStr(xRs(9)), 4, 0, 0) '店舗CD
            xBikou = afSetKoteicho(" ", 23, 1, 1)           '備考
            Do Until xRs.EOF
                xLine = ""
                '項目数が11であることのﾁｪｯｸ
                If xRs.Fields.Count = 11 Then
                    'xMenuCd = afSetKoteicho(CStr(xRs(2)), 14, 0, 0)
                    xMenuCd = afSetKoteicho(CStr(xRs(2)), 8, 0, 0)
                    If xIdx = CLng(xMenuCd) Then
                    '※ﾃｰﾌﾞﾙにﾃﾞｰﾀ有※
                        xYoyaku = afSetKoteicho(CStr(Replace(xRs(0), "/", "")), 8, 0, 0)
                        xBumonCd = afSetKoteicho(CStr(xRs(1)), 4, 0, 0)
                        xMenuNm = afSetKoteicho(CStr(xRs(3)), 50, 1, 1)
                        xBaika = afSetKoteicho(CStr(xRs(4)), 8, 0, 0)
                        xGenka = afSetKoteicho(CStr(xRs(5)), 8, 0, 0)
                        '原価率を整数と小数に分割
                        xRitsu = Split(CStr(xRs(6)), ".")
                        If UBound(xRitsu, 1) = -1 Then
                            xIntRitsu = "000"
                            xDecRitsu = "00"
                        ElseIf UBound(xRitsu, 1) = 0 Then
                            xIntRitsu = afSetKoteicho(CStr(xRitsu(0)), 3, 0, 0)
                            xDecRitsu = "00"
                        Else
                            xIntRitsu = afSetKoteicho(CStr(xRitsu(0)), 3, 0, 0)
                            xDecRitsu = afSetKoteicho(CStr(xRitsu(1)), 2, 0, 1)
                        End If
                        xLeadTime = afSetKoteicho(CStr(xRs(7)), 1, 0, 0)
                        xZeiKbn = afSetKoteicho(CStr(xRs(8)), 1, 0, 0)
                        xZeiritsuKbn = afSetKoteicho(CStr(xRs(9)), 1, 0, 0)
                        
                        xRs.MoveNext
                    Else
                    '※ﾃｰﾌﾞﾙにﾃﾞｰﾀ無→空ﾃﾞｰﾀ・空ﾒﾆｭｰCDを出力※
                        xYoyaku = afSetKoteicho("0", 8, 0, 0)
                        xBumonCd = afSetKoteicho("0", 4, 0, 0)
                        'xMenuCd = afSetKoteicho(CStr(xIdx), 14, 0, 0)
                        xMenuCd = afSetKoteicho(CStr(xIdx), 8, 0, 0)
                        xMenuNm = afSetKoteicho(" ", 50, 1, 1)
                        xBaika = afSetKoteicho("0", 8, 0, 0)
                        xGenka = afSetKoteicho("0", 8, 0, 0)
                        xIntRitsu = afSetKoteicho("0", 3, 0, 0)
                        xDecRitsu = afSetKoteicho("0", 2, 0, 1)
                        xLeadTime = afSetKoteicho("0", 1, 0, 0)
                        xZeiKbn = afSetKoteicho("0", 1, 0, 0)
                        xZeiritsuKbn = afSetKoteicho("0", 1, 0, 0)
                    End If
                    xLine = xKigyoCd & "," & xTenpoCd & "," & xYoyaku & "," & xBumonCd & "," & xMenuCd & "," & _
                            xMenuNm & "," & xBaika & "," & xGenka & "," & xIntRitsu & xDecRitsu & "," & _
                            xLeadTime & "," & xZeiKbn & "," & xZeiritsuKbn & "," & xBikou
                            
                    '1行書き込み
                    Print #xFreefile, xLine
                    xIdx = xIdx + 1
                End If
            Loop

        End If

'chg end Rev 10.12.9
        
        'クローズ
        Close xFreefile
        Call afDaoCloseRec(xRs)
        
    End If
    
    afSetCsv = True
    
Exit Function

Error_Proc:
    Call csPutLog("afSetCsv", Err.Description, "Err_gmf510")
    
    If agBcpFlg = "1" And LenB(agstrSQL) < 1023 Then
        '作業ファイル削除
        If Dir(xWorkPath & agFileName & "H.csv", vbNormal) <> "" Then Kill xWorkPath & agFileName & "H.csv"
        If Dir(xWorkPath & agFileName & "D.csv", vbNormal) <> "" Then Kill xWorkPath & agFileName & "D.csv"
    Else
        Call afDaoCloseRec(xRs)
    End If
    
End Function

Private Function afDaoOpenRec(pSQL As String, pRs As Recordset) As Integer
'************************************************************************
'*  関数名    : afDaoOpenRec
'*  版数      : 001
'*  機能概要  : レコードセットを開く
'*  引数      : なし
'*  戻り値    : なし
'*  備考      :
'*  更新日付  : 2010/06/11 Ver1 版数を001とする by oisi
'************************************************************************
    On Error Resume Next
    
    afDaoOpenRec = SQL_NG
    
    'レコードセット作成
    pRs.ActiveConnection = adoConn
    pRs.Source = pSQL
    pRs.CursorType = adOpenForwardOnly
    pRs.LockType = adLockReadOnly
    pRs.Open
    
    If Err <> 0 Then
        dbErrNumber = Err.Number
        dbErrDescription = Err.Description
        On Error GoTo 0
        Set pRs = Nothing
        Exit Function                       'エラーの時処理を抜ける
    End If
    
    If pRs.EOF = True Then
        afDaoOpenRec = SQL_DATA_NONE         '戻り値セット
        pRs.Close
        Set pRs = Nothing
        Exit Function                       '０件の時処理を抜ける
    End If
    
    afDaoOpenRec = SQL_SUCCESS
    
    Exit Function
    
'*------------------*
'*   異常終了処理   *
'*------------------*
ErrorHandler:
    dbErrNumber = Err.Number
    dbErrDescription = Err.Description
    On Error GoTo 0
End Function

Private Function afDaoCloseRec(pRs As Recordset) As Integer
'************************************************************************
'*  関数名    : afDaoCloseRec
'*  版数      : 001
'*  機能概要  : レコードセットを閉じる
'*  引数      : なし
'*  戻り値    : なし
'*  備考      :
'*  更新日付  : 2010/06/11 Ver1 版数を001とする by oisi
'************************************************************************
    On Error Resume Next
    
    afDaoCloseRec = SQL_NG
    
    pRs.Close
    Set pRs = Nothing
    
    afDaoCloseRec = SQL_SUCCESS
    
End Function

Private Function afMakeCabFile()
'************************************************************************
'*  関数名    : afMakeCabFile
'*  版数      : 001
'*  機能概要  : Cab化
'*  引数      : なし
'*  戻り値    : なし
'*  備考      :
'*  更新履歴  : 2002/05/15 Ver 001 版数を001とする  by 宮城
'************************************************************************

    afMakeCabFile = False
    
    On Error Resume Next
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afMakeCabFile", "Cab化", "gmf510", CInt(agLogFlg))

    'パスの存在チェック
    If Dir(xWorkPath & agFileName & ".csv") <> "" Then
        DoEvents
        'CABファイル削除
        If Dir(xWorkPath & agFileName & ".cab") <> "" Then
            Kill xWorkPath & agFileName & ".cab"
        End If
        'CAB圧縮
        If Cab(Me.hwnd, " -a -ml[:21] -i " & xWorkPath & agFileName & ".cab " & xWorkPath & " " & agFileName & ".csv", "", 0) = False Then
            agErrMsg_ASPIT = ""
        End If
        Kill xWorkPath & agFileName & ".csv"
    End If

    afMakeCabFile = True
    
End Function


Private Function afSetKoteicho(ByVal vText As String, ByVal vCount As Long, ByVal vType As Integer, ByVal vHoukou As Integer)
'************************************************************************
'*  関数名    : afRightB
'*  版数      : 001
'*  機能概要  : 対象文字列を固定長形式にｾｯﾄ
'*  引数      : vText:対象文字列
'*            : vCount:指定した桁数
'*            : vType:(0:ｾﾞﾛで埋める , 1:ｽﾍﾟｰｽで埋める)
'*            : vHoukou:(0:右寄せ , 1:左寄せ)
'*  戻り値    : afSetKoteicho:ｾｯﾄした文字列
'*  備考      :
'*  更新履歴  : 2010/12/09 Rev 10.12.9 新規作成  by 神田
'************************************************************************
Dim xText
Dim xAddText    '埋める文字列

    If LenB(StrConv(vText, vbFromUnicode)) > vCount Then
    '既に文字列が桁数をｵｰﾊﾞｰしている場合、指定桁数を取得
        If vHoukou = 0 Then
            '右寄せ
            afSetKoteicho = StrConv(RightB$(StrConv(vText, vbFromUnicode), vCount), vbUnicode)
        Else
            '左寄せ
            afSetKoteicho = StrConv(LeftB$(StrConv(vText, vbFromUnicode), vCount), vbUnicode)
        End If
    Else
        '埋める文字列の決定
        If vType = 0 Then
            xAddText = "0"
        Else
            xAddText = " "
        End If
        
        '指定桁数になるまでﾙｰﾌﾟ
        xText = vText
        Do Until LenB(StrConv(xText, vbFromUnicode)) = vCount
            If vHoukou = 0 Then
                '右寄せ
                xText = xAddText & xText
            Else
                '左寄せ
                xText = xText & xAddText
            End If
        Loop
        afSetKoteicho = xText
    End If
    
End Function

