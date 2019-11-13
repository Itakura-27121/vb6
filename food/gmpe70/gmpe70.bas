Attribute VB_Name = "gmpe70p"
'************************************************************************
'*  ファイル名　  : GMPE70
'*  版数　　　　　: 9.6.17
'*  機能概要　　　: 宅配マスタデータ配信
'*  備考　　　　　:
'*  更新履歴　　　: 2007/09/27 新規作成  by 大庭
'　　　　　　　　 : 2008/09/05 棚卸単位変換対応　by 大庭
'　　　　　　 　　: 2009/02/13 棚卸入力改善対応　by 北原
'　　　　　　　　 : 2009/06/17 ﾛｰｶﾙ在庫ｼｽﾃﾑ対応　by 大庭
'　　　　　　　　 : 2012/11/20 ASP起動対応　by 酒匂
'*                : Rev 19.6.19  No.18_055  宅配システム軽減税率対応(s-888) by 力久
'************************************************************************
Option Explicit

'「待ち」を入れるためのAPI
Private Declare Sub Sleep Lib "kernel32" (ByVal DWMILLISECONDS As Long)
'' CAB圧縮API
'Private Declare Function Cab Lib "cab32" (ByVal hwnd As Long, ByVal pszCmdLine As String, ByVal pszOutput As String, ByVal dwSize As Long) As Long

'変数宣言
Const PCON_PATH As String = "D:\TempCsv\"
Const PCON_PATH_ZAIKO As String = "D:\TempZCsv\"

Const PCON_CABNAME As String = "Master.cab"
Const PCON_CABNAME_ZAIKO As String = "ZMaster.cab"

Dim apstrTempCsvPath As String
Dim apstrCabName As String

Dim agLogFlg As String       'ﾛｸﾞ吐出しﾌﾗｸﾞ(INIより取得)
Dim apstrStartTime As String '処理開始時間
Dim apstrEndTime As String   '処理終了時間
Dim apstrUpdTime As String   '更新処理時間(処理店舗毎に取得)
Dim apintResult As Integer   '処理件数
Dim apstrCmdLine As String   'ｺﾏﾝﾄﾞﾗｲﾝ引数
Dim apintAllKbn As Integer   'ALLﾌﾗｸﾞ（ｺﾏﾝﾄﾞﾗｲﾝ引数より）
Dim apCabIdouFlag As String  '"" or "1"→CABをMドラに移動 / 0→移動しない

'M_宅配ｼｽﾃﾑ管理抽出用テーブル
Dim apTenpoTbl() As String
'index = 1次元
Const COL_KIGYOCD As Integer = 0
Const COL_TENPOCD As Integer = 1
Const COL_GYOTAICD As Integer = 2
Const COL_JIKAN As Integer = 3
Const COL_KBN As Integer = 4
Const COL_PATH As Integer = 5
Const COL_PATERNCD As Integer = 6
'index = 2次元
Dim apintIdx As Integer

'M_宅配ｼｽﾃﾑ出力ﾃｰﾌﾞﾙ抽出用テーブル
Dim apTblNmArray() As String
'index = 1次元
Const COLT_TBLNM = 1
Const COLT_FILENM = 2
Const COLT_KOUSHINKBN = 3
Const COLT_JKIGYO = 4
Const COLT_JTENPO = 5
Const COLT_JGYOTAI = 6
Const COLT_JHIZUKE = 7
Const COLT_JSONOTA = 8
Const COLT_MUJOKEN = 9

Dim apSystemFlg As String '(T:宅配ｼｽﾃﾑ　Z:ﾛｰｶﾙ在庫ｼｽﾃﾑ）

Private Sub Main()
'************************************************************************
'*  関数名　　: function Main()
'*  機能概要　: メイン処理
'*  引数　　　: なし
'*  戻り値　　: なし
'*  更新履歴　: 2007/09/27 新規作成  by 大庭
'　　　　　　 : 2009/06/17 ﾛｰｶﾙ在庫ｼｽﾃﾑ対応　by 大庭
'　　　　　　 : 2012/11/20 ASP起動対応　by 酒匂
'************************************************************************
Dim xSql As String
Dim xIdx As Integer
Dim xLogMsg As String

    '二重起動チェック
    If Not cAppDupChk() Then
        End
    End If
    
    '処理開始時間取得
    apstrStartTime = Format(Now, "yyyy/mm/dd hh:nn:ss")

    'INIﾌｧｲﾙよりﾛｸﾞ吐き出しﾌﾗｸﾞ取得
    agLogFlg = Trim(INIGetSettingString("LOG", "GMPE70", CurDir & "\CONST.INI"))
    If agLogFlg = "" Then agLogFlg = "0"

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("Main", "処理開始", "gmpe70", CInt(agLogFlg))
    
    'ﾃﾞｰﾀﾍﾞｰｽ接続
    If Not (cfConnectDatabase) Then
        Call csPutLog("Main", "ﾃﾞｰﾀﾍﾞｰｽ接続ｴﾗｰ", "Err_gmpe70")
        End
    End If
    
    '対象企業、店舗データ取得
    If afGetTaisyoData(apTenpoTbl) = False Then
        GoTo Error_Proc
    End If
        
    'Rev 12.11.20 ASP起動対応 edit-str
    apCabIdouFlag = Trim(INIGetSettingString("MASTERHAISHIN", "CABIDOU", CurDir & "\CONST.INI"))
    If apCabIdouFlag = "" Then
        apCabIdouFlag = "1" 'INIに指定が無い場合は1:CAB移動
    End If
    'Rev 12.11.20 ASP起動対応 edit-end
    
    '対象店舗分ループ
    For apintIdx = 0 To cGetArrayCount(apTenpoTbl) - 1
        
        'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
        xLogMsg = "処理対象企業【" & apTenpoTbl(COL_KIGYOCD, apintIdx) & "】" & _
                         " 店舗【" & apTenpoTbl(COL_TENPOCD, apintIdx) & "】"
        Call csPutLog("Main", xLogMsg, "gmpe70", CInt(agLogFlg))
    
        '更新時間取得
        apstrUpdTime = Format(Now, "yyyy/mm/dd hh:nn:ss")
    
        'CSV作成対象のﾃｰﾌﾞﾙと条件を取得
        Select Case afGetTblNm()
        Case SQL_NG
            GoTo Error_Proc
        Case SQL_DATA_NONE '次の店舗へ
        Case SQL_SUCCESS
                    
            '取得ﾃｰﾌﾞﾙ分 + [M_宅配ｼｽﾃﾑ出力ﾃｰﾌﾞﾙ管理]のCSVﾌｧｲﾙを作成→データ圧縮（cab化）
            If afMakeFile() = False Then
                GoTo Next_Proc
                Exit Sub
            End If
                                
            'Rev 12.11.20 ASP起動対応 edit-str
            If apCabIdouFlag = "1" Then
                'cabﾌｧｲﾙを出力ﾊﾟｽへ移動
                If afMoveCab() = False Then
                    GoTo Next_Proc
                    Exit Sub
                End If
            End If
            'Rev 12.11.20 ASP起動対応 edit-end
            
            'csv,cabﾌｧｲﾙの削除
            If afDeleteFiles = False Then
                GoTo Next_Proc
                Exit Sub
            End If
            
            'M_宅配ｼｽﾃﾑ管理更新(配信ﾃﾞｰﾀ作成時間)
            If afUpdTime = False Then
                GoTo Next_Proc
                Exit Sub
            End If
            
            '処理件数カウントアップ
            apintResult = apintResult + 1
            
        End Select
        
'次の店舗の処理へ
Next_Proc:
    Next

'終了処理
End_Proc:

    apstrEndTime = Format(Now, "yyyy/mm/dd hh:nn:ss")
    Call csInsBatchLog("gmpe70", apstrStartTime, apstrEndTime, "正常終了")  'ﾊﾞｯﾁ管理F登録
    Call asSetLogData               'Lﾒｰﾙ用ﾒｯｾｰｼﾞ作成
    Call csLMailSet(agstrLogData()) 'Lﾒｰﾙ登録

    'データベース切断
    Call cfCloseDatabase

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("Main", "処理終了", "gmpe70", CInt(agLogFlg))

Exit Sub

'ｴﾗｰ処理
Error_Proc:

    If dbErrDescription = "" Then
        dbErrDescription = Err.Description
        Call asErrorSet(dbErrDescription)
    End If
    dbErrDescription = Replace(dbErrDescription, "'", "")
    apstrEndTime = Format(Now, "yyyy/mm/dd hh:nn:ss")
    Call csInsBatchLog("gmpe70", apstrStartTime, apstrEndTime, CStr(dbErrDescription))  'ﾊﾞｯﾁ管理F登録
    Call asSetLogData                 'Lﾒｰﾙ用ﾒｯｾｰｼﾞ作成
    Call csLMailSet(agstrLogData())   'Lﾒｰﾙ登録
    
    'データベース切断
    Call cfCloseDatabase

End Sub

Function afGetTaisyoData(ByRef rTenpoTbl() As String)
'************************************************************************
'*  関数名　　: function afGetTaisyoData()
'*  機能概要　: 対象データを取得
'*  引数　　　: rTenpoTbl　(out) 対象データ格納配列
'*  戻り値　　: True:成功 False:エラー
'*  更新履歴　: 2009/06/17 新規作成  by 大庭
'　　　　　　 : 2012/11/20 ASP起動対応　by 酒匂
'************************************************************************
Dim xSql As String
Dim xTenpoShiteiFlg As Integer

On Error GoTo Error_Proc

    afGetTaisyoData = False
    
    'ｺﾏﾝﾄﾞﾗｲﾝ引数取得
    apstrCmdLine = Command
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("Main", "ﾏｽﾀ取得対象店舗取得 EXE引数：" & apstrCmdLine, "gmpe70", CInt(agLogFlg))
    
    
    xTenpoShiteiFlg = 0
    apintAllKbn = 0
    Select Case Len(apstrCmdLine)
    Case 4      'ｼｽﾃﾑﾌﾗｸﾞ+ALL
        If apstrCmdLine = "ALL" Then
            apintAllKbn = 1
        End If
    Case 13     'ｼｽﾃﾑﾌﾗｸﾞ+企業CD+店舗CD
        xTenpoShiteiFlg = 1
    Case 16     'ｼｽﾃﾑﾌﾗｸﾞ+企業CD+店舗CD+ALL
        xTenpoShiteiFlg = 1
        If Mid(apstrCmdLine, 13, 3) = "ALL" Then
            apintAllKbn = 1
        End If
    Case Else   '無し or 規格外
    End Select

    If UCase(Left(apstrCmdLine, 1)) = "Z" Then
        apSystemFlg = "Z"
        apstrTempCsvPath = PCON_PATH_ZAIKO
        apstrCabName = PCON_CABNAME_ZAIKO
    Else
        apSystemFlg = "T"
        'Rev 12.11.20 ASP起動対応 edit-str
        apstrTempCsvPath = Trim(INIGetSettingString("MASTERHAISHIN", "TEMPPATH", CurDir & "\CONST.INI"))
        If apstrTempCsvPath = "" Then
            apstrTempCsvPath = PCON_PATH
        End If
        Call cSetYenMark(apstrTempCsvPath)
        'Rev 12.11.20 ASP起動対応 edit-end
        apstrCabName = PCON_CABNAME
    End If

    xSql = "select  M_対象ﾏｽﾀ.企業CD,"
    xSql = xSql & " M_対象ﾏｽﾀ.店舗CD,"
    xSql = xSql & " M_店舗.業態CD,"
    xSql = xSql & " M_対象ﾏｽﾀ.配信データ作成時間,"
    xSql = xSql & " M_対象ﾏｽﾀ.出力区分,"
    xSql = xSql & " M_対象ﾏｽﾀ.出力パス,"
    If apSystemFlg = "T" Then
        xSql = xSql & " 99999 as ﾊﾟﾀｰﾝCD"
        xSql = xSql & " From M_宅配ｼｽﾃﾑ管理 as M_対象ﾏｽﾀ"
    Else
        xSql = xSql & " case when M_対象ﾏｽﾀ.店舗CD=0 then ﾊﾟﾀｰﾝCD else 99999 end as ﾊﾟﾀｰﾝCD"
        xSql = xSql & " From M_ﾛｰｶﾙ在庫ｼｽﾃﾑ管理 as M_対象ﾏｽﾀ"
    End If
    xSql = xSql & " left join M_店舗"
    xSql = xSql & "   on  M_対象ﾏｽﾀ.企業CD = M_店舗.企業CD"
    xSql = xSql & "   and M_対象ﾏｽﾀ.店舗CD = M_店舗.店舗CD"
    If xTenpoShiteiFlg = 1 Then
        xSql = xSql & " where M_対象ﾏｽﾀ.企業CD=" & CCur(Mid(apstrCmdLine, 2, 8))
        xSql = xSql & "   and M_対象ﾏｽﾀ.店舗CD=" & CCur(Mid(apstrCmdLine, 10, 4))
    End If
    
    Select Case cDaoSel2Mem(xSql, rTenpoTbl())
    Case SQL_SUCCESS
    Case SQL_NG
        GoTo Error_Proc
    Case SQL_DATA_NONE
    End Select
    
    afGetTaisyoData = True
    
Exit Function
    
'ｴﾗｰ処理
Error_Proc:

    'ﾛｸﾞ出力
    Call csPutLog("afGetTaisyoData", dbErrDescription, "Err_gmpe70")
    
    'ｴﾗｰ文字列ｾｯﾄ
    Call asErrorSet(dbErrDescription)
    On Error GoTo 0

End Function

Function afGetTblNm()
'************************************************************************
'*  関数名　　: function afGetTblNm()
'*  機能概要　: 対象テーブルを取得
'*  引数　　　: なし
'*  戻り値　　: SQL_SUCCESS;成功 SQL_DATA_NONE;ﾃﾞｰﾀ無し SQL_NG;エラー
'*  更新履歴　: 2007/09/27 新規作成  by 大庭
'************************************************************************

Dim xSql As String
Dim xRetry As Integer

    
    xRetry = 0

Retry:

On Error GoTo Error_Proc

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afGetTblNm", "対象テーブル名取得", "gmpe70", CInt(agLogFlg))

    xSql = "select 出力区分, ﾃｰﾌﾞﾙ名称, 出力ﾌｧｲﾙ名, 更新区分, "
    xSql = xSql & " 条件_企業, 条件_店舗, 条件_業態, 条件_更新日付, 条件_その他, 無条件区分, "
    xSql = xSql & " ﾕｰｻﾞID, 更新日付"
    xSql = xSql & " from M_宅配ｼｽﾃﾑ出力ﾃｰﾌﾞﾙ管理"
    xSql = xSql & " where 出力区分 = " & apTenpoTbl(COL_KBN, apintIdx)
    xSql = xSql & " order by ﾃｰﾌﾞﾙ名称"
    
    Select Case afDaoSel2Mem(xSql, apTblNmArray())
    Case SQL_SUCCESS
        afGetTblNm = SQL_SUCCESS
    Case SQL_DATA_NONE
        afGetTblNm = SQL_DATA_NONE
    Case SQL_NG
        afGetTblNm = SQL_NG
        GoTo Error_Proc
    End Select
    
Exit Function
    
'ｴﾗｰ処理
Error_Proc:

    'ﾛｸﾞ出力
    Call csPutLog("afGetTblNm", dbErrDescription, "Err_gmpe70")
    
    'ﾘﾄﾗｲ（1回）
    If xRetry < 1 Then
        xRetry = xRetry + 1
        DoEvents
        Sleep 60000
        On Error GoTo 0
        GoTo Retry
    End If
    
    'ｴﾗｰ文字列ｾｯﾄ
    Call asErrorSet(dbErrDescription)
    On Error GoTo 0

End Function


Function afMakeFile()
'************************************************************************
'*  関数名　　: function afMakeFile()
'*  機能概要　: 対象テーブル分、CSVファイルを作成後cab化
'*  引数　　　: なし
'*  戻り値　　: True:成功 False:エラー
'*  更新履歴　: 2007/09/27 新規作成  by 大庭
'　　　　　　 : 2009/06/17 ﾛｰｶﾙ在庫ｼｽﾃﾑ対応　by 大庭
'************************************************************************
Dim xIdx As Integer
Dim xIdxS As Integer
Dim xSql As String
Dim xWhere As String
Dim xResult As String
Dim xJTenpo() As String    '店舗条件
Dim xDataTbl() As String   '対象データ格納テーブル
Dim xstrCsvNm As String    '全CSVﾌｧｲﾙ名
Dim xRetry  As Integer     'ﾘﾄﾗｲ回数
Dim xSyuyakuTbl() As String
Dim xSyuyakuTenpo As String
Dim xSyuyakuGyotai As String

    afMakeFile = False
    xRetry = 0
    
Retry:

    On Error GoTo Error_Proc

    dbErrDescription = ""
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afMakeFile", "ﾃﾞｰﾀ取得･ﾌｧｲﾙ作成", "gmpe70", CInt(agLogFlg))


    '残っているcsv,cabﾌｧｲﾙの削除
    If afDeleteFiles = False Then
        GoTo Error_Proc
        Exit Function
    End If

    '店舗CD、業態CD取得
    If apTenpoTbl(COL_PATERNCD, apintIdx) <> 99999 Then
        
        '複数店舗集約出力時→M_ﾛｰｶﾙ在庫ｼｽﾃﾑ集約店舗管理より取得
        xSql = "select 業態CD,M_店舗.店舗CD from M_ﾛｰｶﾙ在庫ｼｽﾃﾑ集約店舗管理 "
        xSql = xSql & "inner join M_店舗 "
        xSql = xSql & "  on  M_ﾛｰｶﾙ在庫ｼｽﾃﾑ集約店舗管理.企業CD=M_店舗.企業CD "
        xSql = xSql & "  and M_ﾛｰｶﾙ在庫ｼｽﾃﾑ集約店舗管理.店舗CD=M_店舗.店舗CD "
        xSql = xSql & "where M_ﾛｰｶﾙ在庫ｼｽﾃﾑ集約店舗管理.企業CD=" & apTenpoTbl(COL_KIGYOCD, apintIdx)
        xSql = xSql & "  and M_ﾛｰｶﾙ在庫ｼｽﾃﾑ集約店舗管理.ﾊﾟﾀｰﾝCD=" & apTenpoTbl(COL_PATERNCD, apintIdx)
    
        Select Case cDaoSel2Mem(xSql, xSyuyakuTbl())
        Case SQL_NG
            GoTo Error_Proc
        Case SQL_DATA_NONE
            xRetry = 9
            dbErrDescription = "企業" & apTenpoTbl(COL_KIGYOCD, apintIdx) & " パターンCD" & apTenpoTbl(COL_PATERNCD, apintIdx) & _
                               " M_ﾛｰｶﾙ在庫ｼｽﾃﾑ集約店舗管理が設定されていません"
            GoTo Error_Proc
        End Select
        
        '店舗CD、業態CD、ｶﾝﾏ編集
        For xIdx = 0 To UBound(xSyuyakuTbl(), 2)
            If xIdx = 0 Then
                xSyuyakuTenpo = xSyuyakuTbl(1, xIdx)
                xSyuyakuGyotai = xSyuyakuTbl(0, xIdx)
            Else
                xSyuyakuTenpo = xSyuyakuTenpo & "," & xSyuyakuTbl(1, xIdx)
                xSyuyakuGyotai = xSyuyakuGyotai & "," & xSyuyakuTbl(0, xIdx)
            End If
        Next
    Else
        '通常出力時
        xSyuyakuTenpo = apTenpoTbl(COL_TENPOCD, apintIdx)
        xSyuyakuGyotai = apTenpoTbl(COL_GYOTAICD, apintIdx)
    End If

    '送信フォルダを作成
    If Dir(apstrTempCsvPath) = "" Then
        If cMakeAllDir(apstrTempCsvPath) = False Then
            GoTo Error_Proc
        End If
    End If
    
    xstrCsvNm = ""
    '対象テーブル分ループ
    For xIdx = 1 To UBound(apTblNmArray, 2)
    
         'ﾃｰﾌﾞﾙ名称が[I_顧客] の場合
        If apTblNmArray(COLT_TBLNM, xIdx) = "I_顧客" Then
            Select Case afMakeCsvbyBcp("I_顧客") 'bcpによりcsvﾌｧｲﾙ作成
            Case False
                Exit Function
            Case True
                'CSVﾌｧｲﾙ名 格納
                xstrCsvNm = xstrCsvNm & apTblNmArray(COLT_FILENM, xIdx) & " "
            End Select
        Else
        
        'データ抽出SQL文作成
            'ﾃｰﾌﾞﾙ名称が[食材] の場合
            If apTblNmArray(COLT_TBLNM, xIdx) = "食材" Then
                Call asSyokuzaiSql(xSql, xSyuyakuTenpo)   'SQL文作成
            Else
                
            'その他のﾃｰﾌﾞﾙの場合
                xSql = "select * from " & apTblNmArray(COLT_TBLNM, xIdx)
    
                'where句作成
                xWhere = ""
                '① 条件_企業CD
                If apTblNmArray(COLT_JKIGYO, xIdx) <> "" Then
                    xWhere = " 企業CD = " & apTenpoTbl(COL_KIGYOCD, apintIdx)
                End If
                '② 条件_店舗CD
                If apTblNmArray(COLT_JTENPO, xIdx) <> "" Then
                    If xWhere <> "" Then
                        xWhere = xWhere & " and "
                    End If
                    '業態CDにも指定有
                    If apTblNmArray(COLT_JGYOTAI, xIdx) <> "" Then
                        xWhere = xWhere & "("
                    End If
        
                    xJTenpo() = Split(apTblNmArray(COLT_JTENPO, xIdx), ",")
                    For xIdxS = 0 To UBound(xJTenpo)
                        If xIdxS = 0 Then
                            xWhere = xWhere & "("
                        Else
                            xWhere = xWhere & " or "
                        End If
                        xWhere = xWhere & xJTenpo(xIdxS) & " in (" & xSyuyakuTenpo & ")"
                    Next
                     xWhere = xWhere & ")"
                End If
                '③ 条件_業態CD
                If apTblNmArray(COLT_JGYOTAI, xIdx) <> "" Then
                    If xWhere <> "" Then
                        '店舗CDにも指定有
                        If apTblNmArray(COLT_JTENPO, xIdx) <> "" Then
                            xWhere = xWhere & " or "
                        Else
                            xWhere = xWhere & " and "
                        End If
                    End If
                    xWhere = xWhere & " 業態CD in (" & xSyuyakuGyotai & ")"
                    '店舗CDにも指定有
                    If apTblNmArray(COLT_JTENPO, xIdx) <> "" Then
                           xWhere = xWhere & ")"
                    End If
                
                End If
                '④ 条件_更新日時
                'ｺﾏﾝﾄﾞﾗｲﾝ引数="ALL"かつ無条件区分=0の場合､更新日付を無視して出力
                If Not (apintAllKbn = 1 And apTblNmArray(COLT_MUJOKEN, xIdx) = 0) Then
                    If apTblNmArray(COLT_JHIZUKE, xIdx) <> "" Then
                        If xWhere <> "" Then
                            xWhere = xWhere & " and "
                        End If
                        xWhere = xWhere & " 更新日付 between '" & apTenpoTbl(COL_JIKAN, apintIdx) & "' and '" & apstrUpdTime & "'"
                    End If
                End If
                '⑤ 条件_その他
                If apTblNmArray(COLT_JSONOTA, xIdx) <> "" Then
                    If apTblNmArray(COLT_JKIGYO, xIdx) = "" Then
                        xWhere = xWhere & " " & apTblNmArray(COLT_JSONOTA, xIdx)
                    Else
                        '「or」の場合対策
                        xWhere = xWhere & " " & apTblNmArray(COLT_JSONOTA, xIdx)
                        xWhere = xWhere & " and 企業CD = " & apTenpoTbl(COL_KIGYOCD, apintIdx) & ")"
                    End If
                End If
                
                If xWhere <> "" Then
                    xSql = xSql & " where " & xWhere
                End If
            End If
                
            'SQL実行
            Select Case apTblNmArray(COLT_KOUSHINKBN, xIdx)
            Case "1", "3"
                xResult = cDaoSel2Mem(xSql, xDataTbl())   'ﾍｯﾀﾞｰ無し
            Case Else
                xResult = afDaoSel2Mem(xSql, xDataTbl())  'ﾍｯﾀﾞｰ有り
            End Select
            
            Select Case xResult
                Case SQL_DATA_NONE '次のテーブルへ
                Case SQL_NG
                    GoTo Error_Proc
                Case SQL_SUCCESS
                    'CSVデータ書き込み処理
                    If afWriteData(xDataTbl(), apstrTempCsvPath & apTblNmArray(COLT_FILENM, xIdx)) = False Then
                        Exit Function
                    End If

             End Select
        End If
    Next
    
    '[M_宅配ｼｽﾃﾑﾃﾞｰﾀ出力管理] CSV作成
    If apSystemFlg = "T" Then
        If afWriteData(apTblNmArray(), apstrTempCsvPath & "Import_Control.csv") = False Then
            Exit Function
        End If
    End If
      
    '同名のが残っていれば削除
    If Dir(apstrCabName) <> "" Then
        Kill (apstrCabName)
    End If
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afMakeFile", "cab作成開始", "gmpe70", CInt(agLogFlg))
       
    'データ圧縮（cab化）
    'Cab 0, "-a -ml[:21] -i Master.cab " & xstrCsvNm, "", 0

    Dim xCmd As String
    Dim xWSH As Object
    Set xWSH = CreateObject("WScript.Shell")
    
    xCmd = "cabarc -r -p N " & apstrCabName & " " & apstrTempCsvPath & "*"
    xWSH.Run "%ComSpec% /c " & xCmd, 0, True

    'CABができたかチェック
    If Dir(apstrCabName) = "" Then
        dbErrDescription = apstrCabName & "の作成に失敗しました"
        GoTo Error_Proc
    End If
        
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afMakeFile", "cab作成終了", "gmpe70", CInt(agLogFlg))
    
    afMakeFile = True
        
Exit Function
    
'ｴﾗｰ処理
Error_Proc:

    If dbErrDescription = "" Then
        dbErrDescription = Err.Description
    End If
    'ﾛｸﾞ出力
    Call csPutLog("afMakeFile", dbErrDescription, "Err_gmpe70")
    
    'ﾘﾄﾗｲ（1回）
    If xRetry < 1 Then
        xRetry = xRetry + 1
        DoEvents
        Sleep 60000
        On Error GoTo 0
        GoTo Retry
    End If
    
    'ｴﾗｰ文字列ｾｯﾄ
    Call asErrorSet(dbErrDescription)
    On Error GoTo 0
    
End Function


Function afMakeCsvbyBcp(ByVal vTblNm As String)
'************************************************************************
'*  関数名　　: function afMakeCsvbyBcp()
'*  機能概要　: bcpによりcsv化（I_顧客のレスポンスUP対策）
'*  引数　　　:
'*  戻り値　　: True:成功  False:エラー SQL_DATA_NONE;データなし
'*  更新履歴　: 2007/09/27 新規作成  by 大庭
'************************************************************************
Dim xCmd As String
Dim xWSH As Object
Dim xFSO As Object
Dim xSql As String
Dim xServerNM As String
Dim xUserID As String
Dim xPassWord As String
Dim xDataBase As String
Dim xLineCnt As Long
Dim xCnt() As String

    On Error GoTo Error_Proc

    afMakeCsvbyBcp = False
    
    'DB上のデータのレコード数取得
    xSql = "select count(*) from " & vTblNm
    xSql = xSql & " where 企業CD=" & apTenpoTbl(COL_KIGYOCD, apintIdx)
    xSql = xSql & "   and 店舗CD=" & apTenpoTbl(COL_TENPOCD, apintIdx)

    Select Case cDaoSel2Mem(xSql, xCnt())
    Case SQL_SUCCESS
        'データ無し時
        If xCnt(0, 0) = "0" Then
            afMakeCsvbyBcp = SQL_DATA_NONE
            Exit Function
        End If

        'サーバー名
        xServerNM = Trim(INIGetSettingString("SQLSERVER", "SERVER", CurDir & "\CONST.INI"))
        'ユーザーID
        xUserID = Trim(INIGetSettingString("SQLSERVER", "USERID", CurDir & "\CONST.INI"))
        'パスワード
        xPassWord = Trim(INIGetSettingString("SQLSERVER", "PASSWORD", CurDir & "\CONST.INI"))
        'DBName
        xDataBase = Trim(INIGetSettingString("SQLSERVER", "DATABASE", CurDir & "\CONST.INI"))
    
        Set xWSH = CreateObject("WScript.Shell")
        
        xCmd = "bcp ""select * from " & xDataBase & ".dbo." & vTblNm
        xCmd = xCmd & " where 企業CD=" & apTenpoTbl(COL_KIGYOCD, apintIdx)
        xCmd = xCmd & "   and 店舗CD=" & apTenpoTbl(COL_TENPOCD, apintIdx) & """ "
        xCmd = xCmd & "queryout " & apstrTempCsvPath & vTblNm & ".csv "
        xCmd = xCmd & "-S " & xServerNM & " -U " & xUserID & " -P " & xPassWord & " -c -t "","""
        
        xWSH.Run "%ComSpec% /c " & xCmd, 0, True
    
        'csvの行数取得
        If Dir(apstrTempCsvPath & vTblNm & ".csv") = "" Then
            xLineCnt = 0   'csvなし
        Else
            Set xFSO = CreateObject("Scripting.FileSystemObject")
            xLineCnt = xFSO.OpenTextFile(apstrTempCsvPath & vTblNm & ".csv", ForAppending).Line - 1
        End If
    
        'csvの行数とﾚｺｰﾄﾞ数を比較
        If xLineCnt <> CCur(xCnt(0, 0)) Then
            dbErrDescription = "bcpにてcsvﾌｧｲﾙを作成する際にｴﾗｰが発生しました"
            GoTo Error_Proc
        End If

    Case SQL_NG
        GoTo Error_Proc
    End Select


afMakeCsvbyBcp = True

Exit Function

'ｴﾗｰ処理
Error_Proc:

    If dbErrDescription = "" Then
        dbErrDescription = Err.Description
    End If
    'ﾛｸﾞ出力
    Call csPutLog("afMakeCsvbyBcp", dbErrDescription, "Err_gmpe70")
    'ｴﾗｰ文字列ｾｯﾄ
    Call asErrorSet(Err.Description)
End Function

Function afDeleteFiles()
'************************************************************************
'*  関数名　　: function afDeleteFiles()
'*  機能概要　: csv.cabファイルの削除
'*  引数　　　: なし
'*  戻り値　　: True:成功  False:エラー
'*  更新履歴　: 2007/09/27 新規作成  by 大庭
'　　　　　　 : 2012/11/20 ASP起動対応　by 酒匂
'************************************************************************
afDeleteFiles = True

    On Error GoTo Error_Proc
    
    If Dir(apstrTempCsvPath & "*.csv") <> "" Then
        Kill (apstrTempCsvPath & "*.csv")
    End If
        
    'CAB削除
    'Rev 12.11.20 ASP起動対応 edit-str
    If apCabIdouFlag = "1" Then
        If Dir(apstrCabName) <> "" Then
            Kill (apstrCabName)
        End If
    End If
    'Rev 12.11.20 ASP起動対応 edit-end
    
Exit Function

'ｴﾗｰ処理
Error_Proc:
       
    'ﾛｸﾞ出力
    Call csPutLog("afDeleteFiles", Err.Description, "Err_gmpe70")
    'ｴﾗｰ文字列ｾｯﾄ
    Call asErrorSet(Err.Description)
    On Error GoTo 0
    
End Function


Function afWriteData(ByRef vDataTbl() As String, ByVal vFileNm As String)
'************************************************************************
'*  関数名　　: function afWriteData()
'*  機能概要　: 実際のCSVファイル作成処理
'*  引数　　　: vDataTbl() 書き込みデータ格納配列(in)
'*  　      　: vFileNm    CSVファイル名(in)
'*  戻り値　　: True:成功  False:エラー
'*  更新履歴　: 2007/09/27 新規作成  by 大庭
'************************************************************************
Dim xIdx As Long
Dim xIdxS As Long
Dim xFreefile As Integer
Dim xFilelength As Long
Dim xFileRec As String

    On Error GoTo Error_Proc

    afWriteData = False
    
    '同名のﾌｧｲﾙが送信フォルダに残っていたら削除
    If Dir(vFileNm) <> "" Then
        Kill (vFileNm)
    End If
    
    'フリーファイルナンバー取得
    xFreefile = FreeFile
    'ファイル書き込み
    For xIdx = 0 To UBound(vDataTbl, 2)
        '行文字列作成
        xFileRec = ""
        For xIdxS = 0 To UBound(vDataTbl, 1) - 1
            If afCSVStringChk(vDataTbl(xIdxS, xIdx)) = False Then
            '文字列に特殊文字が入っている場合
                xFileRec = xFileRec & Chr(34) & vDataTbl(xIdxS, xIdx) & Chr(34) & ","
            Else
                xFileRec = xFileRec & vDataTbl(xIdxS, xIdx) & ","
            End If
        Next
        '最終ﾃﾞｰﾀ
        If afCSVStringChk(vDataTbl(xIdxS, xIdx)) = False Then
            xFileRec = xFileRec & Chr(34) & vDataTbl(xIdxS, xIdx) & Chr(34) & Chr(13) & Chr(10)
        Else
            xFileRec = xFileRec & vDataTbl(xIdxS, xIdx) & Chr(13) & Chr(10)
        End If
        
        'ファイルオープン
        Open vFileNm For Binary Access Write As xFreefile
        
        'ファイルサイズ取得
        xFilelength = LOF(xFreefile)
        Put xFreefile, xFilelength + 1, xFileRec
        'ファイルクローズ
        Close xFreefile
    Next

    afWriteData = True
    
Exit Function

'ｴﾗｰ処理
Error_Proc:
       
    'ﾛｸﾞ出力
    Call csPutLog("afWriteData", Err.Description, "Err_gmpe70")
    'ｴﾗｰ文字列ｾｯﾄ
    Call asErrorSet(Err.Description)
    On Error GoTo 0
    
End Function


Function asSyokuzaiSql(ByRef rSql As String, xSyuyakuTenpo As String) As Boolean
'************************************************************************
'*  関数名　　: functon asSyokuzaiSql
'*  機能概要　: M_食材抽出用SQL文作成
'*  引数　　　: rSql         （OUT）SQL文
'*  引数　　　: xSyuyakuTenpo（IN） 対象店舗CD（ｶﾝﾏ編集値）
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2007/09/27 新規作成  by 大庭
'　　　　　　 : 2008/09/05 棚卸単位変換対応　by 大庭
'　　　　　　 : 2009/02/13 棚卸入力改善対応　by 北原
'　　　　　　 : 2009/06/17 ﾛｰｶﾙ在庫ｼｽﾃﾑ対応　by 大庭
'*            : Rev 19.6.19  No.18_055  宅配システム軽減税率対応(s-888) by 力久
'************************************************************************

    rSql = "select "
    rSql = rSql & "VM_企業店舗食材.企業CD,"
    rSql = rSql & "VM_企業店舗食材.店舗CD,"
    rSql = rSql & "VM_企業店舗食材.企業食材CD,"
    rSql = rSql & "VM_企業店舗食材.企業食材名称,"
    rSql = rSql & "VM_企業店舗食材.企業食材ｶﾅ名称,"
    rSql = rSql & "VM_企業店舗食材.大分類CD,"
    rSql = rSql & "isnull(VM_企業店舗食材.仕入先CD,0) as 仕入先CD,"
    rSql = rSql & "VM_企業店舗食材.新単価開始日,"
    rSql = rSql & "isnull(VM_企業店舗食材.店舗旧売価,0) as 店舗旧売価,"
    rSql = rSql & "isnull(VM_企業店舗食材.店舗新売価,0) as 店舗新売価,"
    rSql = rSql & "case when VM_企業店舗食材.配送部門CD = 0 then VM_企業店舗食材.単価単位 else VM_企業店舗食材.本部在庫単位 end as 単価単位CD,"
    rSql = rSql & "case when VM_企業店舗食材.配送部門CD = 0 then M_単位.単位名称 else M_本部在庫単位.単位名称 end as 単価単位,"
    rSql = rSql & "VM_企業店舗食材.取扱開始日,"
    rSql = rSql & "VM_企業店舗食材.取扱終了日,"
    rSql = rSql & "isnull(M_大分類.科目CD,0) as 科目CD,"
    rSql = rSql & "isnull(VM_企業店舗食材.相場品区分,0) as 相場品区分, "
    rSql = rSql & "case when VM_企業店舗食材.配送部門CD = 0 then isnull(M_棚卸単位変換.変換倍率,1) else isnull(M_棚卸単位変換2.変換倍率,1) end as 棚卸変換倍率,"
    rSql = rSql & "case when VM_企業店舗食材.配送部門CD = 0 then isnull(M_棚卸単位変換.変換後単価単位,VM_企業店舗食材.単価単位) else isnull(M_棚卸単位変換2.変換後単価単位,VM_企業店舗食材.本部在庫単位) end as 棚卸単位CD,"
    rSql = rSql & "case when VM_企業店舗食材.配送部門CD = 0 then isnull(M_棚卸単位変換.変換後単位名称,M_単位.単位名称) else isnull( M_棚卸単位変換2.変換後単位名称,M_本部在庫単位.単位名称) end as 棚卸単位, "
    rSql = rSql & "VM_企業店舗食材.調理倍率 as 調理倍率,"
    rSql = rSql & "VM_企業店舗食材.調理単位CD as 調理単位CD,"
    rSql = rSql & "M_調理単位.単位名称 as 調理単位, "
    rSql = rSql & "case when VM_企業店舗食材.配送部門CD = 0 then (1/ convert(decimal(23,15),VM_企業店舗食材.発注入数)) else (1/ convert(decimal(23,15),VM_企業店舗食材.本部入数)) end as 発注入数,"
    rSql = rSql & "case when VM_企業店舗食材.配送部門CD = 0 then VM_企業店舗食材.発注単位 else VM_企業店舗食材.本部発注単位 end as 発注単位CD,"
    rSql = rSql & "case when VM_企業店舗食材.配送部門CD = 0 then M_発注単位.単位名称 else M_本部発注単位.単位名称 end as 発注単位, "
    rSql = rSql & "VM_企業店舗食材.消費税率区分 "
    rSql = rSql & "from "
    rSql = rSql & "(select * from VM_企業店舗食材 WITH(NOLOCK) "
    rSql = rSql & " Where 企業CD = " & apTenpoTbl(COL_KIGYOCD, apintIdx)
    rSql = rSql & "   and 店舗CD in (" & xSyuyakuTenpo & ")) "
    rSql = rSql & "as VM_企業店舗食材 "
    rSql = rSql & "left join M_仕入先 WITH(NOLOCK)  "
    rSql = rSql & "  on VM_企業店舗食材.仕入先CD = M_仕入先.仕入先CD "
    rSql = rSql & "left join M_単位 WITH(NOLOCK)  "
    rSql = rSql & "  on VM_企業店舗食材.単価単位 = M_単位.単位CD "
    rSql = rSql & "left join M_単位 M_本部在庫単位 WITH(NOLOCK)  "
    rSql = rSql & "  on VM_企業店舗食材.本部在庫単位 = M_本部在庫単位.単位CD "
    rSql = rSql & "left join M_単位 M_調理単位 WITH(NOLOCK)  "
    rSql = rSql & "  on VM_企業店舗食材.調理単位CD = M_調理単位.単位CD "
    rSql = rSql & "left join M_単位 M_発注単位 WITH(NOLOCK)  "
    rSql = rSql & "  on VM_企業店舗食材.発注単位 = M_発注単位.単位CD "
    rSql = rSql & "left join M_単位 M_本部発注単位 WITH(NOLOCK)  "
    rSql = rSql & "  on VM_企業店舗食材.本部発注単位 = M_本部発注単位.単位CD "
    rSql = rSql & "left join M_大分類 WITH(NOLOCK)  "
    rSql = rSql & "  on  VM_企業店舗食材.企業CD = M_大分類.企業CD "
    rSql = rSql & "  and VM_企業店舗食材.大分類CD = M_大分類.大分類CD "
    rSql = rSql & "left join ("
    rSql = rSql & "     select M_棚卸単位変換.*,M_単位.単位名称 as 変換後単位名称 from M_棚卸単位変換 WITH(NOLOCK)  "
    rSql = rSql & "     left join M_単位 WITH(NOLOCK)  on M_棚卸単位変換.変換後単価単位=M_単位.単位CD) as M_棚卸単位変換 "
    rSql = rSql & "  on  VM_企業店舗食材.企業CD=M_棚卸単位変換.企業CD"
    rSql = rSql & "  and VM_企業店舗食材.企業食材CD=M_棚卸単位変換.企業食材CD"
    rSql = rSql & "  and VM_企業店舗食材.仕入先CD=M_棚卸単位変換.仕入先CD"
    rSql = rSql & "  and VM_企業店舗食材.配送部門CD=M_棚卸単位変換.配送部門CD"
    rSql = rSql & "  and VM_企業店舗食材.業者食材CD=M_棚卸単位変換.業者食材CD"
    rSql = rSql & "  and VM_企業店舗食材.単価単位=M_棚卸単位変換.単価単位 "
    rSql = rSql & "left join ("
    rSql = rSql & "     select M_棚卸単位変換.*,M_単位.単位名称 as 変換後単位名称 from M_棚卸単位変換 WITH(NOLOCK)  "
    rSql = rSql & "     left join M_単位 WITH(NOLOCK)  on M_棚卸単位変換.変換後単価単位=M_単位.単位CD) as M_棚卸単位変換2 "
    rSql = rSql & "  on  VM_企業店舗食材.企業CD=M_棚卸単位変換2.企業CD"
    rSql = rSql & "  and VM_企業店舗食材.企業食材CD=M_棚卸単位変換2.企業食材CD"
    rSql = rSql & "  and VM_企業店舗食材.仕入先CD=M_棚卸単位変換2.仕入先CD"
    rSql = rSql & "  and VM_企業店舗食材.配送部門CD=M_棚卸単位変換2.配送部門CD"
    rSql = rSql & "  and VM_企業店舗食材.業者食材CD=M_棚卸単位変換2.業者食材CD"
    rSql = rSql & "  and VM_企業店舗食材.本部在庫単位=M_棚卸単位変換2.単価単位 "
    rSql = rSql & "where VM_企業店舗食材.新仕入先開始日 > '" & Format(apstrUpdTime, "yyyy/mm/dd") & "' "
    rSql = rSql & "  and VM_企業店舗食材.半製品区分=0"

    rSql = rSql & "Union "

    rSql = rSql & "select "
    rSql = rSql & "VM_企業店舗食材.企業CD,"
    rSql = rSql & "VM_企業店舗食材.店舗CD,"
    rSql = rSql & "VM_企業店舗食材.企業食材CD,"
    rSql = rSql & "VM_企業店舗食材.企業食材名称,"
    rSql = rSql & "VM_企業店舗食材.企業食材ｶﾅ名称,"
    rSql = rSql & "VM_企業店舗食材.大分類CD,"
    rSql = rSql & "isnull(VM_企業店舗食材.新仕入先CD,0) as 新仕入先CD,"
    rSql = rSql & "VM_企業店舗食材.新新単価開始日,"
    rSql = rSql & "isnull(VM_企業店舗食材.新店舗旧売価,0) as 店舗旧売価,"
    rSql = rSql & "isnull(VM_企業店舗食材.新店舗新売価,0) as 店舗新売価,"
    rSql = rSql & "case when VM_企業店舗食材.配送部門CD = 0 then VM_企業店舗食材.新単価単位 else VM_企業店舗食材.本部在庫単位 end as 単価単位CD,"
    rSql = rSql & "case when VM_企業店舗食材.配送部門CD = 0 then M_単位.単位名称 else M_本部在庫単位.単位名称 end as 単価単位,"
    rSql = rSql & "VM_企業店舗食材.新取扱開始日,"
    rSql = rSql & "VM_企業店舗食材.新取扱終了日,"
    rSql = rSql & "isnull(M_大分類.科目CD,0) as 科目CD,"
    rSql = rSql & "isnull(VM_企業店舗食材.新相場品区分,0) as 相場品区分, "
    rSql = rSql & "case when VM_企業店舗食材.配送部門CD = 0 then isnull(M_棚卸単位変換.変換倍率,1) else isnull(M_棚卸単位変換2.変換倍率,1) end as 棚卸変換倍率,"
    rSql = rSql & "case when VM_企業店舗食材.配送部門CD = 0 then isnull(M_棚卸単位変換.変換後単価単位,VM_企業店舗食材.単価単位) else isnull(M_棚卸単位変換2.変換後単価単位,VM_企業店舗食材.本部在庫単位) end as 棚卸単位CD,"
    rSql = rSql & "case when VM_企業店舗食材.配送部門CD = 0 then isnull(M_棚卸単位変換.変換後単位名称,M_単位.単位名称) else isnull( M_棚卸単位変換2.変換後単位名称,M_本部在庫単位.単位名称) end as 棚卸単位, "
    rSql = rSql & "VM_企業店舗食材.調理倍率 as 調理倍率,"
    rSql = rSql & "VM_企業店舗食材.調理単位CD as 調理単位CD,"
    rSql = rSql & "M_調理単位.単位名称 as 調理単位, "
    rSql = rSql & "case when VM_企業店舗食材.配送部門CD = 0 then (1/ convert(decimal(23,15),VM_企業店舗食材.新発注入数)) else (1/ convert(decimal(23,15),VM_企業店舗食材.本部入数)) end as 発注入数,"
    rSql = rSql & "case when VM_企業店舗食材.配送部門CD = 0 then VM_企業店舗食材.新発注単位 else VM_企業店舗食材.本部発注単位 end as 発注単位CD,"
    rSql = rSql & "case when VM_企業店舗食材.配送部門CD = 0 then M_発注単位.単位名称 else M_本部発注単位.単位名称 end as 発注単位, "
    rSql = rSql & "VM_企業店舗食材.消費税率区分 "
    rSql = rSql & "from "
    rSql = rSql & "(select * from VM_企業店舗食材 WITH(NOLOCK) "
    rSql = rSql & " Where 企業CD = " & apTenpoTbl(COL_KIGYOCD, apintIdx)
    rSql = rSql & "   and 店舗CD in (" & xSyuyakuTenpo & ")) "
    rSql = rSql & "as VM_企業店舗食材 "
    rSql = rSql & "left join M_仕入先 WITH(NOLOCK)  "
    rSql = rSql & "  on VM_企業店舗食材.新仕入先CD = M_仕入先.仕入先CD "
    rSql = rSql & "left join M_単位 WITH(NOLOCK)  "
    rSql = rSql & "  on VM_企業店舗食材.新単価単位 = M_単位.単位CD "
    rSql = rSql & "left join M_単位 M_本部在庫単位 WITH(NOLOCK)  "
    rSql = rSql & "  on VM_企業店舗食材.本部在庫単位 = M_本部在庫単位.単位CD "
    rSql = rSql & "left join M_単位 M_調理単位 WITH(NOLOCK)  "
    rSql = rSql & "  on VM_企業店舗食材.調理単位CD = M_調理単位.単位CD "
    rSql = rSql & "left join M_単位 M_発注単位 WITH(NOLOCK)  "
    rSql = rSql & "  on VM_企業店舗食材.新発注単位 = M_発注単位.単位CD "
    rSql = rSql & "left join M_単位 M_本部発注単位 WITH(NOLOCK)  "
    rSql = rSql & "  on VM_企業店舗食材.本部発注単位 = M_本部発注単位.単位CD "
    rSql = rSql & "left join M_大分類 WITH(NOLOCK)  "
    rSql = rSql & "  on  VM_企業店舗食材.企業CD = M_大分類.企業CD "
    rSql = rSql & "  and VM_企業店舗食材.大分類CD = M_大分類.大分類CD "
    rSql = rSql & "left join ("
    rSql = rSql & "     select M_棚卸単位変換.*,M_単位.単位名称 as 変換後単位名称 from M_棚卸単位変換 WITH(NOLOCK)  "
    rSql = rSql & "     left join M_単位 WITH(NOLOCK)  on M_棚卸単位変換.変換後単価単位=M_単位.単位CD) as M_棚卸単位変換 "
    rSql = rSql & "  on  VM_企業店舗食材.企業CD=M_棚卸単位変換.企業CD"
    rSql = rSql & "  and VM_企業店舗食材.企業食材CD=M_棚卸単位変換.企業食材CD"
    rSql = rSql & "  and VM_企業店舗食材.新仕入先CD=M_棚卸単位変換.仕入先CD"
    rSql = rSql & "  and VM_企業店舗食材.配送部門CD=M_棚卸単位変換.配送部門CD"
    rSql = rSql & "  and VM_企業店舗食材.新業者食材CD=M_棚卸単位変換.業者食材CD"
    rSql = rSql & "  and VM_企業店舗食材.新単価単位=M_棚卸単位変換.単価単位 "
    rSql = rSql & "left join ("
    rSql = rSql & "     select M_棚卸単位変換.*,M_単位.単位名称 as 変換後単位名称 from M_棚卸単位変換 WITH(NOLOCK)  "
    rSql = rSql & "     left join M_単位 WITH(NOLOCK)  on M_棚卸単位変換.変換後単価単位=M_単位.単位CD) as M_棚卸単位変換2 "
    rSql = rSql & "  on  VM_企業店舗食材.企業CD=M_棚卸単位変換2.企業CD"
    rSql = rSql & "  and VM_企業店舗食材.企業食材CD=M_棚卸単位変換2.企業食材CD"
    rSql = rSql & "  and VM_企業店舗食材.仕入先CD=M_棚卸単位変換2.仕入先CD"
    rSql = rSql & "  and VM_企業店舗食材.配送部門CD=M_棚卸単位変換2.配送部門CD"
    rSql = rSql & "  and VM_企業店舗食材.業者食材CD=M_棚卸単位変換2.業者食材CD"
    rSql = rSql & "  and VM_企業店舗食材.本部在庫単位=M_棚卸単位変換2.単価単位 "
    rSql = rSql & "where VM_企業店舗食材.新仕入先開始日 <= '" & Format(apstrUpdTime, "yyyy/mm/dd") & "'"
    rSql = rSql & "  and VM_企業店舗食材.半製品区分=0 "
    rSql = rSql & "order by 1,2,3"

End Function

 
Function afCSVStringChk(ByRef xStr As String) As Boolean
'************************************************************************
'*  関数名　　: functon afCSVStringChk
'*  機能概要　: CSV作成時,文字列チェック
'*  引数　　　: xStr As String : 対象文字列
'*  戻り値　　: True:特殊文字なし False:特殊文字あり
'*  備考　　　: 特殊文字(,")
'*  更新履歴　: 2007/09/27 新規作成  by 大庭
'************************************************************************
Dim xIdx As Long
    
    afCSVStringChk = True
    
    If IsNull(xStr) Then Exit Function
    
    For xIdx = 1 To Len(xStr)
        'Chr(44) =「,」
        If Mid(xStr, xIdx, 1) = Chr(44) Then
            afCSVStringChk = False
        End If
        'Chr(34) =「"」
        If Mid(xStr, xIdx, 1) = Chr(34) Then
            '"を加える
            xStr = Left(xStr, xIdx) & Chr(34) & Right(xStr, Len(xStr) - xIdx)
            afCSVStringChk = False
            xIdx = xIdx + 1
        End If
        '改行文字を"++CrLf"に置き換え
        xStr = Replace(xStr, Chr(13) & Chr(10), "++CrLf")
    Next
    
End Function


Function afMoveCab()
'************************************************************************
'*  関数名　　: function afMoveCab
'*  機能概要　: cabﾌｧｲﾙを出力先パスへ移動・CurDirのcsv,cabﾌｧｲﾙ削除
'*  引数　　　: なし
'*  戻り値　　: True:成功  False:エラー
'*  備考　　　:
'*  更新履歴　: 2007/09/27 新規作成  by 大庭
'************************************************************************

Dim xFilePath As String      '出力先ﾊﾟｽ
Dim xCsvNm As String         '全CSVﾌｧｲﾙ名を格納
Dim xIdx As Integer
Dim xRetry As Integer        'ﾘﾄﾗｲ回数
Dim xFSO As FileSystemObject
Dim xFile As File
Dim xFileSizeBfr As Long     '移動前ﾌｧｲﾙｻｲｽﾞ
Dim xFileSizeAft As Long     '移動後ﾌｧｲﾙｻｲｽﾞ
  
    afMoveCab = False
    xRetry = 0
     
Retry:
     
    On Error GoTo Error_Proc
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afMoveCab", "CABﾌｧｲﾙ移動:" & apTenpoTbl(COL_PATH, apintIdx), "gmpe70", CInt(agLogFlg))

    xFilePath = apTenpoTbl(COL_PATH, apintIdx)

    'パスがなければ作成
    If Dir(xFilePath, vbDirectory) = "" Then
        If cMakeAllDir(xFilePath) = False Then
            dbErrDescription = "ファイル保存先のドライブが存在しません。"
            GoTo Error_Proc
        End If
    End If
    'パスの一番右に"\"がなければ付加
    Call cSetYenMark(xFilePath)
    
    dbErrDescription = ""
    
    '同名のﾌｧｲﾙが移動先に残っていれば削除
    If Dir(xFilePath & apstrCabName) <> "" Then
        Kill (xFilePath & apstrCabName)
    End If
    
    'FileSystemObject (FSO) のインスタンス生成
    Set xFSO = New FileSystemObject
    
    '移動前のファイルサイズ取得
    Set xFile = xFSO.GetFile(apstrCabName)
    xFileSizeBfr = xFile.size
    
    'ﾌｧｲﾙ移動
    FileCopy CurDir & "\" & apstrCabName, xFilePath & apstrCabName
   
    '移動後のファイルサイズ取得
    Set xFile = xFSO.GetFile(xFilePath & apstrCabName)
    xFileSizeAft = xFile.size

    'ﾌｧｲﾙ損傷ﾁｪｯｸ
    If xFileSizeBfr <> xFileSizeAft Then
        dbErrDescription = "Cabファイルを出力パスにコピーする際にファイルが損傷しました。"
        GoTo Error_Proc
    End If
    
    '参照を解放
    Set xFSO = Nothing
    Set xFile = Nothing
       
       
    afMoveCab = True
    
    Exit Function
            
'ｴﾗｰ処理
Error_Proc:

    If dbErrDescription = "" Then
        dbErrDescription = Err.Description
    End If
    'ﾛｸﾞ出力
    Call csPutLog("afMoveCab", dbErrDescription, "Err_gmpe70")
    
    'ﾘﾄﾗｲ（1回）
    If xRetry < 1 Then
        xRetry = xRetry + 1
        DoEvents
        Sleep 60000
        On Error GoTo 0
        GoTo Retry
    End If
    
    'ｴﾗｰ文字列ｾｯﾄ
    Call asErrorSet(dbErrDescription)
    On Error GoTo 0
    
End Function


Function afUpdTime()
'********************************************************************************
'*  関数名　　: afUpdTime
'*  機能概要　: M_宅配ｼｽﾃﾑ管理／M_ﾛｰｶﾙ在庫ｼｽﾃﾑ管理 更新(配信ﾃﾞｰﾀ作成時間)
'*  引数　　　: なし
'*  戻り値　　: True:成功 False:エラー
'*  備考　　　:
'*  更新履歴　: 2007/09/27 新規作成  by 大庭
'　　　　　　 : 2009/06/17 ﾛｰｶﾙ在庫ｼｽﾃﾑ対応　by 大庭
'********************************************************************************
Dim xSql As String
Dim xRetry As Integer  'ﾘﾄﾗｲ

   
    afUpdTime = False
    xRetry = 0

Retry:

    On Error GoTo Error_Proc

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afUpdTime", "配信ﾃﾞｰﾀ作成時間更新【" & apstrUpdTime & "】", "gmpe70", CInt(agLogFlg))

    If apSystemFlg = "T" Then
        xSql = "update M_宅配ｼｽﾃﾑ管理 set "
    Else
        xSql = "update M_ﾛｰｶﾙ在庫ｼｽﾃﾑ管理 set "
    End If
    xSql = xSql & "配信ﾃﾞｰﾀ作成時間 = '" & apstrUpdTime & "' "
    xSql = xSql & "where 企業CD = " & apTenpoTbl(COL_KIGYOCD, apintIdx)
    xSql = xSql & "and 店舗CD = " & apTenpoTbl(COL_TENPOCD, apintIdx)
    
    adoConn.Execute xSql
  
    afUpdTime = True
    
Exit Function
    
'ｴﾗｰ処理
Error_Proc:
    
    'ﾛｸﾞ出力
    Call csPutLog("afUpdTime", Err.Description, "Err_gmpe70")
    
    'ﾘﾄﾗｲ（1回）
    If xRetry < 1 Then
        xRetry = xRetry + 1
        DoEvents
        Sleep 60000
        On Error GoTo 0
        GoTo Retry
    End If
    
    'ｴﾗｰ文字列ｾｯﾄ
    Call asErrorSet(Err.Description)
    On Error GoTo 0

End Function


Sub asErrorSet(apstrMsg As Variant)
'********************************************************************************
'*  関数名　　: asErrorSet
'*  機能概要　: ｴﾗｰﾒｯｾｰｼﾞｾｯﾄ
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2007/09/27 新規作成  by 大庭
'********************************************************************************
Dim xIdx As Long
    
    xIdx = cGetArrayCount2(agstrError)
    ReDim Preserve agstrError(xIdx)
    agstrError(xIdx) = Replace(apstrMsg, "'", "")
    
End Sub


Sub asSetLogData()
'************************************************************************
'* 関数名　　: asSetLogData()
'* 機能概要　: ﾒｯｾｰｼﾞ作成
'* 引数　　　: なし
'* 戻り値　　: なし
'* 備考　　　:
'* 更新履歴　: 2007/09/27 新規作成  by 大庭
'************************************************************************
Dim xIdx As Long
Dim xstrMail As String
Dim xCnt As Long

    xCnt = cGetArrayCount2(agstrError)
    
    Call cDaoGetData("M_ｺﾝﾄﾛｰﾙ", "ASP担当ﾒｰﾙｱﾄﾞﾚｽ", "ID=1", xstrMail)
    
    If xCnt <> 0 Then
        ReDim Preserve agstrLogData(6, xCnt + 4)
        For xIdx = 0 To UBound(agstrLogData, 2)
            agstrLogData(0, xIdx) = "GMPE70"   'ﾌﾟﾛｸﾞﾗﾑID
            agstrLogData(1, xIdx) = xstrMail   'ﾒｰﾙｱﾄﾞﾚｽ
            agstrLogData(2, xIdx) = ""         'ﾌｧｲﾙ名
            agstrLogData(3, xIdx) = xIdx       '行番号
            agstrLogData(4, xIdx) = ""         '企業名
            agstrLogData(5, xIdx) = ""         '営業所名
            
            'ﾒｯｾｰｼﾞ
            Select Case xIdx
            Case 0
                agstrLogData(6, xIdx) = "～宅配マスタデータ配信_異常終了～"   'subject
            Case 1
                agstrLogData(6, xIdx) = "データ更新処理で以下のエラーが発生しました"
            Case xCnt + 2
                agstrLogData(6, xIdx) = "処理開始時間：" & apstrStartTime
            Case xCnt + 3
                agstrLogData(6, xIdx) = "処理終了時間：" & apstrEndTime
            Case xCnt + 4
                agstrLogData(6, xIdx) = "データ更新処理は､上記エラーの為失敗しました"
                agstrLogData(3, xIdx) = 99999      '行番号
            Case Else
                agstrLogData(6, xIdx) = agstrError(xIdx - 2)
            End Select
        Next
    Else
        ReDim Preserve agstrLogData(6, 4)
        For xIdx = 0 To UBound(agstrLogData, 2)
            agstrLogData(0, xIdx) = "GMPE70"   'ﾌﾟﾛｸﾞﾗﾑID
            agstrLogData(1, xIdx) = xstrMail   'ﾒｰﾙｱﾄﾞﾚｽ
            agstrLogData(2, xIdx) = ""         'ﾌｧｲﾙ名
            agstrLogData(3, xIdx) = xIdx       '行番号
            agstrLogData(4, xIdx) = ""         '企業名
            agstrLogData(5, xIdx) = ""         '営業所名
            'ﾒｯｾｰｼﾞ
            Select Case xIdx
            Case 0
                agstrLogData(6, xIdx) = "～宅配マスタデータ配信_結果報告～"   'subject
            Case 1
                agstrLogData(6, xIdx) = "正常終了"
            Case 2
                agstrLogData(6, xIdx) = "処理開始時間：" & apstrStartTime
            Case 3
                agstrLogData(6, xIdx) = "処理件数：" & CStr(apintResult) & "件"
            Case Else
                agstrLogData(6, xIdx) = "処理終了時間：" & apstrEndTime
                agstrLogData(3, xIdx) = 99999      '行番号
            End Select
        Next
    End If
    
End Sub

Public Function afDaoSel2Mem(pSQL As String, pRecBuf() As String) As Integer
'************************************************************************
'*  関数名　　: Public Function afDaoSel2Mem() As Integer
'*  版数　　　: 001
'*  機能概要　: 指定のSQLを発行し、その検索結果をString型2次元配列に格納
'*  引数　　　: pSQL As String(IN) SQL文
'*  　　　　　: pRecBuf() As String(OUT) 抽出ﾃﾞｰﾀ(ﾌｨｰﾙﾄﾞ,ﾚｺｰﾄﾞ)
'*  戻り値　　: SQL_SUCCESS : 成功 ,SQL_DATA_NONE : ﾃﾞｰﾀ無し ,
'*  　　　　　: SQL_NG : 異常終了
'*  備考　　　: 共通関数[cfDaoSel2Mem]よりコピー。1行目にDBの列名を挿入するよう変更
'*  更新履歴　: 2007/09/27 新規作成  by 大庭
'************************************************************************
    Dim xRs As New Recordset 'レコードセット
    Dim xIdx1 As Long
    Dim xIdx2 As Long
    Dim xColCnt As Long      '列数
    Dim xRowbuf As Variant
    Dim xWork As Variant     'ワーク

    On Error GoTo ErrorHandler
    
    afDaoSel2Mem = SQL_SUCCESS              '戻り値初期化
    
    Erase pRecBuf()

    xRs.ActiveConnection = adoConn
    xRs.Source = pSQL
    xRs.CursorType = adOpenKeyset
    xRs.LockType = adLockReadOnly
    xRs.Open
    
    If xRs.EOF = True Then
        afDaoSel2Mem = SQL_DATA_NONE        '戻り値セット
        xRs.Close
        Set xRs = Nothing
        Exit Function                       '０件の時処理を抜ける
    End If
    
    xColCnt = xRs.Fields.Count              '列数設定
    
    '1行目にDBの列名をｾｯﾄ
    xIdx1 = 0
    ReDim Preserve pRecBuf(xColCnt - 1, 0)
    For xIdx2 = 0 To xColCnt - 1
         pRecBuf(xIdx2, 0) = xRs.Fields.Item(xIdx2).Name
    Next
    
    '2行目以降にﾃﾞｰﾀｾｯﾄ
    xIdx1 = 1
    Do While (Not xRs.EOF)
        ReDim Preserve pRecBuf(xColCnt - 1, xIdx1)
        For xIdx2 = 0 To xColCnt - 1 Step 1
            xWork = xRs.Fields(xIdx2)
            If IsNull(xWork) Then
               pRecBuf(xIdx2, xIdx1) = ""
            Else
               pRecBuf(xIdx2, xIdx1) = CStr(xWork)
            End If
        Next xIdx2
        xIdx1 = xIdx1 + 1
        xRs.MoveNext
    Loop

    xRs.Close
    Set xRs = Nothing
    Exit Function
    
'ｴﾗｰ処理
ErrorHandler:
    afDaoSel2Mem = SQL_NG
    dbErrNumber = Err.Number
    dbErrDescription = Err.Description
    On Error GoTo 0
End Function


