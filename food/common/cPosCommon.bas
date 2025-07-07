Attribute VB_Name = "cPosCommon"
'************************************************************************
'*  ファイル名　  : cPosMian
'*  機能概要　　　: POSデータ更新(共通)
'*  備考　　　　　: ***.basの切替によりPOSのﾃﾞｰﾀ取り込みが可能
'*  更新履歴　　　: 2002/06/19 Ver 1.0.0 新規登録  by 山村
'*  更新履歴　　　: 2003/06/06 Ver 1.0.1 トヨコム対応  by 藤田
'*  更新履歴　　　: 2005/02/03 Ver 5.2.9 ﾛｸﾞ書出し対応,ﾁｹｯﾄ売上，明細売上，明細値引対応  by 山村
'*  更新履歴　　　: 2005/06/07 Rev 5.6.7 客層・AGENT追加対応 by toho大森
'*  更新履歴　　　: 2006/12/04 Rev 6.12.4 ｽﾄｱﾄﾞでｴﾗｰが発生した場合でも次処理を行うように対応 by 山村
'*　更新履歴　　　: 2008/10/30 Rev 8.10.23 NECi連携対応(売上区分・値引区分の取り込みを追加)
'*　              :                        9桁から14桁のメニューコードデータの取り込み処理を追加 by 安倍
'*  更新履歴　    : 2009/02/17 Rev 9.2.17 afWkToDB:SQLバグ修正 by M.Iiduka
'*  更新履歴　    : 2009/10/27 Rev 9.10.27 casio取込プログラム追加
'*  更新履歴　    : 2010/03/05 NECPOSF1連携フォーマット変更対応（税抜き対応） by M.Iiduka
'*  更新履歴      : Rev 18.7.20 No.18_031 CXD値引連携(s-852) by 八太
'*  更新履歴      : Rev 19.8.9  No.18_015 軽減税率対応(s-57) by 川村
'*  更新履歴      : Rev 24.11.25 V2A9-1167【dinii】商品名が空白になる 修正対応(優先度低)(help-12563) by 高柳
'*  更新履歴      : Rev 25.5.28  V2A9-1190 ABC分析のメニュー名が空白の日がある(help-10305) by 山下
'*  更新履歴      : Rev 25.5.28  V2A9-1190 ABC分析のメニュー名が空白の日がある(help-10305) TAP全て対象外対応 by 山下
'************************************************************************

Option Explicit

'◆◆◆　ＡＰＩ関数　◆◆◆
'CAB解凍API
Private Declare Function Cab Lib "cab32" (ByVal hwnd As Long, ByVal pszCmdLine As String, ByVal pszOutput As String, _
                                        ByVal dwSize As Long) As Long
'「待ち」を入れるためのAPI
Private Declare Sub Sleep Lib "Kernel32" (ByVal DWMILLISECONDS As Long)

'◆◆◆　変数・定数定義　◆◆◆
Public agPosDataPath As String                  'POSﾃﾞｰﾀ受信ﾊﾟｽ
Public agPosDataBkupPath As String              'POSﾃﾞｰﾀﾊﾞｯｸｱｯﾌﾟﾊﾟｽ
Public agPosExeID As String                     'EXEID
Public agPosCenterNm As String                  'POS集信ｾﾝﾀｰ名
Public agstrDBError As String                   'ﾊﾞｯﾁ管理ﾌｧｲﾙ用MSG
Public agFmtError As Boolean                    'ﾃﾞｰﾀのﾌｫｰﾏｯﾄｴﾗｰﾌﾗｸﾞ
Private apstrStartTime As String                'ﾊﾞｯﾁ開始時間
Private apstrEndTime As String                  'ﾊﾞｯﾁ終了時間
Private apstrAspitMail As String                'ASPITﾒｰﾙｱﾄﾞﾚｽ
Private apstrPosMail As String                  'POS集信ｾﾝﾀｰﾒｰﾙｱﾄﾞﾚｽ
Public agstrReduceTaxRateStartDate As String    '軽減税率開始日

Private apstrMail() As String           'ﾒｰﾙ送信用
Public agSysError() As String           'Systemｴﾗｰﾒｯｾｰｼﾞ用
Public agDatError() As String           'Dataｴﾗｰﾒｯｾｰｼﾞ用
Public agstrTenpo() As String           '処理済店舗格納配列

Public agstrKey() As String             'AK_登録キーテーブル 2003/03/11 ADD
Public aglngKey As Long                 'AK_登録キー登録件数 2003/03/11 ADD

Public agintSpan As Integer             '売上反映期間

Public agLogFlg As String               'ﾛｸﾞ吐出しﾌﾗｸﾞ(INIより取得)

Private Const CON_TRY_CNT  As Integer = 0    'リトライ回数

Public agintErrFlg As Integer           'エラーフラグ
Public agintMasterFlg As Integer        'マスタ取込フラグ

'Public Sub cPosMain(pPos As String, pPosCenterNm As String)
Public Sub cPosMain(pPos As String)
'************************************************************************
'*  関数名　　: cPosMain()
'*  機能概要　: POSﾒｲﾝ処理
'*  引数　　　: pPos：POSﾒｰｶｰ(INIの項目名称)
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2002/06/19 Ver 001 新規登録 by 山村
'************************************************************************
Dim xSpan As String

    If agLogFlg = "" Then agLogFlg = "0"

    'POS情報取得
    Call afPosIniGet(pPos)

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("Main", "処理開始", agPosExeID, CInt(agLogFlg))

    apstrStartTime = Format(Now, "yyyy/mm/dd hh:nn:ss")     '開始時間
    
    xSpan = Trim(INIGetSettingString(pPos, "SPAN", CurDir & "\CONST.INI"))
    If xSpan = "" Then
        agintSpan = 7           '未設定時は７日間
    Else
        agintSpan = CInt(xSpan)
    End If
    
    'ＤＢ接続
    If Not (cfConnectDatabase) Then
        Call csPutLog("cfConnectDatabase", "ﾃﾞｰﾀﾍﾞｰｽ接続ｴﾗｰ", "Err_" & agPosExeID)
        Exit Sub
        End
    End If
    agstrDBError = "正常終了"
    agFmtError = True   '初期化(ﾃﾞｰﾀ不備ﾌﾗｸﾞ)

    'ｺﾝﾄﾛｰﾙﾏｽﾀの取得
    If (afGetInfo) Then
        Call afPosPath(pPos)
        'ﾌｧｲﾙを解凍・更新
        Call afCabKaitou(pPos)
    End If
        
'    If Not (afWkToDB(1)) Then
    If Not (afWkToDB(agPosExeID)) Then
        Call csErrorSet(agstrDBError, agSysError())     'ASPITﾒｰﾙ設定
    End If
        
'☆☆☆　終了処理  ☆☆☆
EXIT_PROC:

    apstrEndTime = Format(Now, "yyyy/mm/dd hh:nn:ss")       '終了時間
    
    'POSﾃﾞｰﾀ集信ｾﾝﾀｰへﾒｰﾙ送信
    Erase apstrMail
    Call asSetMailData(agPosCenterNm, "", apstrPosMail, agDatError(), 1)

    agFmtError = True   '初期化(ﾃﾞｰﾀ不備ﾌﾗｸﾞ)
    'ASPITへﾒｰﾙ送信
    Erase apstrMail
    Call asSetMailData("", "", apstrAspitMail, agSysError(), 0)
    
    Call csInsBatchLog(agPosExeID, apstrStartTime, apstrEndTime, agstrDBError)
    
    'ＤＢ接続解除
    Call cfCloseDatabase

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("Main", "処理終了", agPosExeID, CInt(agLogFlg))

End Sub

Private Function afCabKaitou(pPos As String) As Boolean
'************************************************************************
'*  関数名　　: afCabKaitou()
'*  機能概要　: CABの解凍
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2002/06/19 Ver 001 新規登録 by 山村
'*            : 2009/09/14 Ver 002 casio 追加　by 東嶋
'*      　    : 2010/03/05 10.3.5  NECPOSF1追加 by M.Iiduka
'************************************************************************
Dim xCabNm As String        'CABﾌｧｲﾙ名称
Dim xDatNm As String        'CSVﾌｧｲﾙ名称
Dim xCsvNm As String        'CSVﾌｧｲﾙ名称
Dim xCnt As Integer         'CABﾌｧｲﾙ数

Dim xFolderNm As String
Dim xFileNmWk As String
Dim xbackuppass As String

Dim xWkCdNoChk As String
Dim xFileMvFlg As Integer '　ファイルコピー処理成否のﾌﾗｸﾞ
Dim xDirString As String ' 検索対象とする文字を格納する
Dim xCuntIntWk As Integer 'ループ用
Dim xErrFlg As Integer    'エラーフラグ

On Error GoTo Error_Proc

    afCabKaitou = False

    xErrFlg = 0
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afCabKaitou", "ﾌｧｲﾙ処理", agPosExeID, CInt(agLogFlg))

    'CABﾌｧｲﾙの数だけ繰り返す
    Do While Dir(agPosDataPath & "*.CAB") <> ""
    
'2003/03/11 ADD_S 日別売上Fキーテーブル初期化
        aglngKey = 0
        Erase agstrKey
'2003/03/11 ADD_E
    
        'CABﾌｧｲﾙ名称取得
        xCabNm = Dir(agPosDataPath & "*.CAB")
        'FTP送信済みﾁｪｯｸ
        If reName(agPosDataPath & xCabNm) Then
            'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
            Call csPutLog("afCabKaitou", "Cab解凍【" & xCabNm & "】", agPosExeID, CInt(agLogFlg))
           
            'CAB解凍
            Cab 0, "-x -o -i " & agPosDataPath & xCabNm & " " & agPosDataPath, "", 0
            
            Select Case pPos
            Case "NECPOS"
                'DATﾌｧｲﾙ分だけ処理を行う(NECPOS)
                Do While Dir(agPosDataPath & "*.DAT") <> ""
                    'DAT(CSV)ﾌｧｲﾙ名称取得
                    xDatNm = Dir(agPosDataPath & "*.DAT")
                    'POSﾃﾞｰﾀ更新(POS単位に関数を設定)
                    Call cfDatSyori(xDatNm)
                    Kill agPosDataPath & xDatNm
                Loop
            Case "TOYOCOM"
                '日別売上CSVﾌｧｲﾙ分だけ処理を行う（トヨコム対応）
                Do While Dir(agPosDataPath & "CNI*.CSV") <> ""
                    'DAT(CSV)ﾌｧｲﾙ名称取得
                    xCsvNm = Dir(agPosDataPath & "CNI*.CSV")
                    'POSﾃﾞｰﾀ更新(POS単位に関数を設定)
                    Call cfDatSyori(xCsvNm)
                    Kill agPosDataPath & xCsvNm
                Loop
                Do While Dir(agPosDataPath & "*.CSV") <> ""
                    'DAT(CSV)ﾌｧｲﾙ名称取得
                    xCsvNm = Dir(agPosDataPath & "*.CSV")
                    'POSﾃﾞｰﾀ更新(POS単位に関数を設定)
                    Call cfDatSyori(xCsvNm)
                    Kill agPosDataPath & xCsvNm
                Loop
            Case "TECPOS"
                'CSVﾌｧｲﾙ分だけ処理を行う(TECPOS)
                Do While Dir(agPosDataPath & "*.CSV") <> ""
                    'DAT(CSV)ﾌｧｲﾙ名称取得
                    xCsvNm = Dir(agPosDataPath & "*.CSV")
                    'POSﾃﾞｰﾀ更新(POS単位に関数を設定)
                    Call cfDatSyori(xCsvNm)
                    Kill agPosDataPath & xCsvNm
                Loop
            Case "NECPOSF1"
  
                agintMasterFlg = 1
                'CSVﾌｧｲﾙの取込（マスタデータ）
                Call cfDatSyori(xCabNm)
                agintMasterFlg = 0
                
                'DATﾌｧｲﾙ分だけ処理を行う(NECPOSF1)
                Do While Dir(agPosDataPath & "*.DAT") <> ""
                    If agintErrFlg = 0 Then '以前の処理でエラーがない場合のみ
                    'DATﾌｧｲﾙ名称取得
                    xDatNm = Dir(agPosDataPath & "*.DAT")
                    'POSﾃﾞｰﾀ更新(POS単位に関数を設定)
                    Call cfDatSyori(xDatNm)
                    End If
                    Kill agPosDataPath & xDatNm
                Loop
                
            End Select
                        
            'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
            Call csPutLog("afCabKaitou", "ﾌｧｲﾙﾊﾞｯｸｱｯﾌﾟ【" & xCabNm & "】", agPosExeID, CInt(agLogFlg))
            
            'ﾊﾞｯｸｱｯﾌﾟﾌｫﾙﾀﾞに移動
            If Dir(agPosDataBkupPath, vbDirectory) = "" Then
                MkDir agPosDataBkupPath
            End If
            FileCopy agPosDataPath & xCabNm, agPosDataBkupPath & xCabNm
            Kill agPosDataPath & xCabNm
        Else
            '未送信の場合はｴﾗｰをﾃｷｽﾄに書出し20秒待ってﾘﾄﾗｲ
'            Call asErrorLog_text(1, "POSﾃﾞｰﾀ更新:" & Format(Now, "yyyy/mm/dd hh:nn:ss") & "(" & agPosDataBkupPath & xCabNm & ")", "ftpchk")
            Call csPutLog("afCabKaitou", agPosExeID, "ftp_pos")
            DoEvents
            Sleep 20000
        End If
    Loop
    
    '*******　CASIOデータ取込
    If LCase(agPosExeID) = "gap770" Then
            xFolderNm = Dir(agPosDataPath, vbDirectory)
            Do While xFolderNm <> ""
                 
                Call cfDatSyori(xFolderNm)
                
            Loop
            
    End If
    afCabKaitou = True
    
Exit Function

'☆☆☆　異常処理  ☆☆☆
Error_Proc:
    agstrDBError = Err.Description
    Call csErrorSet(agstrDBError, agSysError(), "afCabKaitou")    'ASPITﾒｰﾙ設定

End Function

Private Function afGetInfo() As Boolean
'************************************************************************
'*  関数名　　: afGetInfo()
'*  機能概要　: 必要情報の取得
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2002/06/19 Ver 001 新規登録 by 山村
'************************************************************************
Dim xResult As Integer      '検索結果
Dim xTempArray() As String  '検索結果格納配列

    afGetInfo = False

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afGetInfo", "ｺﾝﾄﾛｰﾙﾏｽﾀ取得", agPosExeID, CInt(agLogFlg))

    dbSQL = "SELECT POSﾃﾞｰﾀ受信ﾊﾟｽ,ASP担当ﾒｰﾙｱﾄﾞﾚｽ,軽減税率開始日 FROM M_ｺﾝﾄﾛｰﾙ WHERE ID = 1"
    xResult = cDaoSel2Mem(dbSQL, xTempArray())      'ﾃﾞｰﾀ取得（戻り値ｾｯﾄ）
    Select Case xResult
    Case SQL_SUCCESS
        If xTempArray(0, 0) = "" Or IsNull(xTempArray(0, 0)) Then
            Call csErrorSet("ＰＯＳの受信パスが設定されていません", agSysError(), "afGetInfo")  'ASPITﾒｰﾙ設定
            Exit Function
        End If
        agPosDataPath = xTempArray(0, 0)                'POSﾃﾞｰﾀ受信ﾊﾟｽ
        apstrAspitMail = xTempArray(1, 0)               'ASPITﾒｰﾙｱﾄﾞﾚｽ
        agstrReduceTaxRateStartDate = xTempArray(2, 0)  '軽減税率開始日
    Case SQL_NG
        Call csErrorSet(dbErrDescription, agSysError(), "afGetInfo")     'ASPITﾒｰﾙ設定
        agstrDBError = dbErrDescription
        Exit Function
    Case Else
        Call csErrorSet("コントロールマスタが登録されていません", agSysError(), "afGetInfo")     'ASPITﾒｰﾙ設定
        Exit Function
    End Select

    afGetInfo = True

End Function

Private Sub afPosIniGet(pPos As String)
'************************************************************************
'*  関数名　　: afPosIniGet()
'*  機能概要　: INI情報の取得
'*  引数　　　: INIの項目名(ﾒｰｶｰ)
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2002/06/19 Ver 001 新規登録 by 山村
'************************************************************************
    
    'INI取得
    apstrPosMail = Trim(INIGetSettingString(pPos, "MAIL", CurDir & "\CONST.INI"))
    agPosCenterNm = Trim(INIGetSettingString(pPos, "NAME", CurDir & "\CONST.INI"))
    agPosCenterNm = Left(agPosCenterNm, Len(agPosCenterNm) - ZenCnt(agPosCenterNm))
    agPosExeID = LCase(Trim(INIGetSettingString(pPos, "ID", CurDir & "\CONST.INI")))

End Sub

Private Sub afPosPath(pPos As String)
'************************************************************************
'*  関数名　　: afPosPath()
'*  機能概要　: PATHの取得
'*  引数　　　: INIの項目名(ﾒｰｶｰ)
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2002/06/19 Ver 001 新規登録 by 山村
'************************************************************************
Dim xPath As String 'INI取得用
    
    
    'INI取得
    xPath = Trim(INIGetSettingString(pPos, "PATH", CurDir & "\CONST.INI"))
    
    '受信ﾊﾟｽ設定
    If Right(agPosDataPath, 1) = "\" Then
        agPosDataPath = agPosDataPath & xPath & "\"
    Else
        agPosDataPath = agPosDataPath & "\" & xPath & "\"
    End If
    'ﾊﾞｯｸｱｯﾌﾟﾊﾟｽ設定
    agPosDataBkupPath = agPosDataPath & "bkup\"
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afPosPath", "ﾊﾟｽ取得【" & agPosDataPath & "】", agPosExeID, CInt(agLogFlg))
    
End Sub

Public Sub csErrorSet(ByVal pMsg As String, ByRef pError() As String, Optional ByVal pFunc As String = "")
'********************************************************************************
'*  関数名　　: csErrorSet
'*  機能概要　: ｴﾗｰﾒｯｾｰｼﾞｾｯﾄ
'*  引数　　　: pMsg:ﾒｯｾｰｼﾞ pError:ｴﾗｰ格納配列
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2002/06/19 Ver 001 新規登録 by 山村
'********************************************************************************
Dim xIdx As Integer

    xIdx = cGetArrayCount2(pError)
    ReDim Preserve pError(xIdx)
    pError(xIdx) = Replace(pMsg, "'", "")
    If pFunc <> "" Then
        Call csPutLog(pFunc, pMsg, "Err_" & agPosExeID)
    End If

End Sub

Public Function afWkToDB(pKbn As String, Optional pSunCd As Currency = 0) As Boolean
'************************************************************************
'*  関数名　　: afInsDBMenu()
'*  機能概要　: WKDB → DB
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2002/06/20 Ver 001 新規登録 by 山村
'*  更新履歴　: 2005/06/07 Ver 002 客層・AGENT追加対応 by toho大森
'*  更新履歴　: 2009/02/17 Rev 9.2.17 SQLバグ修正 by M.Iiduka
'*            : Rev 18.7.20 No.18_031 CXD値引連携(s-852) by 八太
'*            : Rev 24.11.25 V2A9-1167【dinii】商品名が空白になる 修正対応(優先度低)(help-12563) by 高柳
'*            : Rev 25.5.28  V2A9-1190 ABC分析のメニュー名が空白の日がある(help-10305) by 山下
'*            : Rev 25.5.28  V2A9-1190 ABC分析のメニュー名が空白の日がある(help-10305) TAP全て対象外対応 by 山下
'************************************************************************
Dim xSql As String          'SQL
Dim xIdx As Integer         'ｶｳﾝﾀ
Dim xResult As Integer      '検索結果
Dim xTempData() As String   '検索結果格納配列
Dim xError As Integer       'Err
Dim xReTryCnt As Integer    'リトライ回数
Dim xRow As Integer         '処理店舗件数
Dim xKbn As Integer         'ﾒﾆｭｰ付与区分

On Error GoTo Error_Proc:

    afWkToDB = False
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    If agPosExeID = "" Then agPosExeID = "GAP070"
    Call csPutLog("afWkToDB", "WK→DB", agPosExeID, CInt(agLogFlg))
    
    xSql = "SELECT 更新区分,更新日付 FROM WA_POS更新監視 WHERE ID=1"
    xResult = cDaoSel2Mem(xSql, xTempData, , , True)
    If xResult = SQL_SUCCESS Then
        If CInt(xTempData(0, 0)) = 1 And CStr(xTempData(1, 0)) > Format(DateAdd("n", -30, Now), "yyyy/mm/dd hh:nn:ss") Then
            afWkToDB = True
            Exit Function
        End If
        xSql = "UPDATE WA_POS更新監視 SET 更新区分=1,更新日付='" & Format(Now, "yyyy/mm/dd hh:nn:dd") & "' WHERE ID=1"
    Else
        xSql = "INSERT INTO WA_POS更新監視 (ID,更新区分,更新日付) VALUES (1,1,'" & Format(Now, "yyyy/mm/dd hh:nn:dd") & "')"
    End If
    
    adoConn.BeginTrans
    adoConn.Execute xSql
    adoConn.CommitTrans
    
    Erase xTempData
    
    '処理対象店舗取得

    xReTryCnt = 0   '初期化
    
    xSql = "SELECT UNION_WT.企業CD, UNION_WT.店舗CD, UNION_WT.売上日, UNION_WT.企業略称, UNION_WT.店舗名称, UNION_WT.処理結果, UNION_WT.ﾒﾆｭｰ設定区分 ,MAX(UNION_WT.ﾕｰｻﾞID) "
    xSql = xSql & "FROM ( "
    
    'gap770(CXD)の場合は、処理対象店舗の取得方法が異なる
    If pKbn = "gap770" Then
        
        'gap770の場合は、WA(K)_POS日別売上Fのみを参照し、M_ｼｽﾃﾑ連携企業変換とJOIN
        xSql = xSql & "SELECT WA_POS日別売上F.企業CD,WA_POS日別売上F.店舗CD,売上日,企業略称,店舗名称,'済' AS 処理結果,M_ｼｽﾃﾑ連携企業変換.ｻｰﾊﾞ優先ﾌﾗｸﾞ AS ﾒﾆｭｰ設定区分 ,WA_POS日別売上F.ﾕｰｻﾞID "
        xSql = xSql & "FROM WA_POS日別売上F "
        xSql = xSql & "INNER JOIN M_企業 "
        xSql = xSql & "   ON WA_POS日別売上F.企業CD = M_企業.企業CD "
        xSql = xSql & "INNER JOIN M_店舗 "
        xSql = xSql & "   ON WA_POS日別売上F.企業CD = M_店舗.企業CD "
        xSql = xSql & "  AND WA_POS日別売上F.店舗CD = M_店舗.店舗CD "
        xSql = xSql & "INNER JOIN M_ｼｽﾃﾑ連携企業変換 "
        xSql = xSql & "   ON WA_POS日別売上F.企業CD = M_ｼｽﾃﾑ連携企業変換.ASPIT企業CD "
        xSql = xSql & "  AND WA_POS日別売上F.店舗CD = M_ｼｽﾃﾑ連携企業変換.ASPIT店舗CD "
        xSql = xSql & "WHERE WA_POS日別売上F.ﾕｰｻﾞID = '" & pKbn & "' "
        
        xSql = xSql & "UNION "
        xSql = xSql & "SELECT WAK_POS日別売上F.企業CD,WAK_POS日別売上F.店舗CD,売上日,企業略称,店舗名称,'保留' AS 処理結果,M_ｼｽﾃﾑ連携企業変換.ｻｰﾊﾞ優先ﾌﾗｸﾞ AS ﾒﾆｭｰ設定区分 ,WAK_POS日別売上F.ﾕｰｻﾞID "
        xSql = xSql & "FROM WAK_POS日別売上F "
        xSql = xSql & "INNER JOIN M_企業 "
        xSql = xSql & "   ON WAK_POS日別売上F.企業CD = M_企業.企業CD "
        xSql = xSql & "INNER JOIN M_店舗 "
        xSql = xSql & "   ON WAK_POS日別売上F.企業CD = M_店舗.企業CD "
        xSql = xSql & "  AND WAK_POS日別売上F.店舗CD = M_店舗.店舗CD "
        xSql = xSql & "INNER JOIN M_ｼｽﾃﾑ連携企業変換 "
        xSql = xSql & "   ON WAK_POS日別売上F.企業CD = M_ｼｽﾃﾑ連携企業変換.ASPIT企業CD "
        xSql = xSql & "  AND WAK_POS日別売上F.店舗CD = M_ｼｽﾃﾑ連携企業変換.ASPIT店舗CD "
        xSql = xSql & "WHERE WAK_POS日別売上F.ﾕｰｻﾞID = '" & pKbn & "' "
    Else
    
'日別売上
        xSql = xSql & "SELECT WA_POS日別売上F.企業CD,WA_POS日別売上F.店舗CD,売上日,企業略称,店舗名称,'済' AS 処理結果,ﾒﾆｭｰ設定区分 ,WA_POS日別売上F.ﾕｰｻﾞID "
        xSql = xSql & "FROM WA_POS日別売上F LEFT JOIN M_企業 "
        xSql = xSql & "  ON WA_POS日別売上F.企業CD = M_企業.企業CD "
        xSql = xSql & "LEFT JOIN M_企業修正 "
        xSql = xSql & "  ON WA_POS日別売上F.企業CD = M_企業修正.企業CD "
        xSql = xSql & "LEFT JOIN M_店舗 "
        xSql = xSql & "  ON WA_POS日別売上F.企業CD = M_店舗.企業CD "
        xSql = xSql & " AND WA_POS日別売上F.店舗CD = M_店舗.店舗CD "
        If Len(pKbn) <> 1 Then
            xSql = xSql & " WHERE WA_POS日別売上F.ﾕｰｻﾞID = '" & pKbn & "' "
        Else
            xSql = xSql & " WHERE LEFT(WA_POS日別売上F.ﾕｰｻﾞID,3) <> 'GAP' "
            xSql = xSql & "   AND LEFT(WA_POS日別売上F.ﾕｰｻﾞID,3) <> 'TAP' "
        End If
        xSql = xSql & "UNION "
        xSql = xSql & "SELECT WAK_POS日別売上F.企業CD,WAK_POS日別売上F.店舗CD,売上日,企業略称,店舗名称,'保留' AS 処理結果,ﾒﾆｭｰ設定区分 ,WAK_POS日別売上F.ﾕｰｻﾞID "
        xSql = xSql & "FROM WAK_POS日別売上F LEFT JOIN M_企業 "
        xSql = xSql & "  ON WAK_POS日別売上F.企業CD = M_企業.企業CD "
        xSql = xSql & "LEFT JOIN M_企業修正 "
        xSql = xSql & "  ON WAK_POS日別売上F.企業CD = M_企業修正.企業CD "
        xSql = xSql & "LEFT JOIN M_店舗 "
        xSql = xSql & "  ON WAK_POS日別売上F.企業CD = M_店舗.企業CD "
        xSql = xSql & " AND WAK_POS日別売上F.店舗CD = M_店舗.店舗CD "
        If Len(pKbn) <> 1 Then
            xSql = xSql & " WHERE WAK_POS日別売上F.ﾕｰｻﾞID = '" & pKbn & "' "
        Else
            xSql = xSql & " WHERE LEFT(WAK_POS日別売上F.ﾕｰｻﾞID,3) <> 'GAP' "
            xSql = xSql & "   AND LEFT(WAK_POS日別売上F.ﾕｰｻﾞID,3) <> 'TAP' "
        End If
        
'日別ﾒﾆｭｰ
        xSql = xSql & "UNION "
        xSql = xSql & "SELECT WA_POS日別ﾒﾆｭｰF.企業CD,WA_POS日別ﾒﾆｭｰF.店舗CD,売上日,企業略称,店舗名称,'済' AS 処理結果,ﾒﾆｭｰ設定区分 ,WA_POS日別ﾒﾆｭｰF.ﾕｰｻﾞID "
        xSql = xSql & "FROM WA_POS日別ﾒﾆｭｰF LEFT JOIN M_企業 "
        xSql = xSql & "  ON WA_POS日別ﾒﾆｭｰF.企業CD = M_企業.企業CD "
        xSql = xSql & "LEFT JOIN M_企業修正 "
        xSql = xSql & "  ON WA_POS日別ﾒﾆｭｰF.企業CD = M_企業修正.企業CD "
        xSql = xSql & "LEFT JOIN M_店舗 "
        xSql = xSql & "  ON WA_POS日別ﾒﾆｭｰF.企業CD = M_店舗.企業CD "
        xSql = xSql & " AND WA_POS日別ﾒﾆｭｰF.店舗CD = M_店舗.店舗CD "
        If Len(pKbn) <> 1 Then
            xSql = xSql & " WHERE WA_POS日別ﾒﾆｭｰF.ﾕｰｻﾞID = '" & pKbn & "' "
        Else
            xSql = xSql & " WHERE LEFT(WA_POS日別ﾒﾆｭｰF.ﾕｰｻﾞID,3) <> 'GAP' "
            xSql = xSql & "   AND LEFT(WA_POS日別ﾒﾆｭｰF.ﾕｰｻﾞID,3) <> 'TAP' "
        End If
        
'日別時間売上
        xSql = xSql & "UNION "
        xSql = xSql & "SELECT WA_POS日別時間売上F.企業CD,WA_POS日別時間売上F.店舗CD,売上日,企業略称,店舗名称,'済' AS 処理結果,ﾒﾆｭｰ設定区分 ,WA_POS日別時間売上F.ﾕｰｻﾞID "
        xSql = xSql & "FROM WA_POS日別時間売上F LEFT JOIN M_企業 "
        xSql = xSql & "  ON WA_POS日別時間売上F.企業CD = M_企業.企業CD "
        xSql = xSql & "LEFT JOIN M_企業修正 "
        xSql = xSql & "  ON WA_POS日別時間売上F.企業CD = M_企業修正.企業CD "
        xSql = xSql & "LEFT JOIN M_店舗 "
        xSql = xSql & "  ON WA_POS日別時間売上F.企業CD = M_店舗.企業CD "
        xSql = xSql & " AND WA_POS日別時間売上F.店舗CD = M_店舗.店舗CD "
        If Len(pKbn) <> 1 Then
            xSql = xSql & " WHERE WA_POS日別時間売上F.ﾕｰｻﾞID = '" & pKbn & "' "
        Else
            xSql = xSql & " WHERE LEFT(WA_POS日別時間売上F.ﾕｰｻﾞID,3) <> 'GAP' "
            xSql = xSql & "   AND LEFT(WA_POS日別時間売上F.ﾕｰｻﾞID,3) <> 'TAP' "
        End If
        
'日別時間別ﾒﾆｭｰ
        xSql = xSql & "UNION "
        xSql = xSql & "SELECT WA_POS日別時間別ﾒﾆｭｰF.企業CD,WA_POS日別時間別ﾒﾆｭｰF.店舗CD,売上日,企業略称,店舗名称,'済' AS 処理結果,ﾒﾆｭｰ設定区分 ,WA_POS日別時間別ﾒﾆｭｰF.ﾕｰｻﾞID "
        xSql = xSql & "FROM WA_POS日別時間別ﾒﾆｭｰF LEFT JOIN M_企業 "
        xSql = xSql & "  ON WA_POS日別時間別ﾒﾆｭｰF.企業CD = M_企業.企業CD "
        xSql = xSql & "LEFT JOIN M_企業修正 "
        xSql = xSql & "  ON WA_POS日別時間別ﾒﾆｭｰF.企業CD = M_企業修正.企業CD "
        xSql = xSql & "LEFT JOIN M_店舗 "
        xSql = xSql & "  ON WA_POS日別時間別ﾒﾆｭｰF.企業CD = M_店舗.企業CD "
        xSql = xSql & " AND WA_POS日別時間別ﾒﾆｭｰF.店舗CD = M_店舗.店舗CD "
        If Len(pKbn) <> 1 Then
            xSql = xSql & " WHERE WA_POS日別時間別ﾒﾆｭｰF.ﾕｰｻﾞID = '" & pKbn & "' "
        Else
            xSql = xSql & " WHERE LEFT(WA_POS日別時間別ﾒﾆｭｰF.ﾕｰｻﾞID,3) <> 'GAP' "
            xSql = xSql & "   AND LEFT(WA_POS日別時間別ﾒﾆｭｰF.ﾕｰｻﾞID,3) <> 'TAP' "
        End If

'日別客層 → 追加
        xSql = xSql & "UNION "
        xSql = xSql & "SELECT WA_POS日別客層F.企業CD,WA_POS日別客層F.店舗CD,売上日,企業略称,店舗名称,'済' AS 処理結果,ﾒﾆｭｰ設定区分 ,WA_POS日別客層F.ﾕｰｻﾞID "
        xSql = xSql & "FROM WA_POS日別客層F LEFT JOIN M_企業 "
        xSql = xSql & "  ON WA_POS日別客層F.企業CD = M_企業.企業CD "
        xSql = xSql & "LEFT JOIN M_企業修正 "
        xSql = xSql & "  ON WA_POS日別客層F.企業CD = M_企業修正.企業CD "
        xSql = xSql & "LEFT JOIN M_店舗 "
        xSql = xSql & "  ON WA_POS日別客層F.企業CD = M_店舗.企業CD "
        xSql = xSql & " AND WA_POS日別客層F.店舗CD = M_店舗.店舗CD "
        If Len(pKbn) <> 1 Then
            xSql = xSql & " WHERE WA_POS日別客層F.ﾕｰｻﾞID = '" & pKbn & "' "
        Else
            xSql = xSql & " WHERE LEFT(WA_POS日別客層F.ﾕｰｻﾞID,3) <> 'GAP' "
            xSql = xSql & "   AND LEFT(WA_POS日別客層F.ﾕｰｻﾞID,3) <> 'TAP' "
        End If

'日別時間別客層 → 追加
        xSql = xSql & "UNION "
        xSql = xSql & "SELECT WA_POS日別時間別客層F.企業CD,WA_POS日別時間別客層F.店舗CD,売上日,企業略称,店舗名称,'済' AS 処理結果,ﾒﾆｭｰ設定区分 ,WA_POS日別時間別客層F.ﾕｰｻﾞID "
        xSql = xSql & "FROM WA_POS日別時間別客層F LEFT JOIN M_企業 "
        xSql = xSql & "  ON WA_POS日別時間別客層F.企業CD = M_企業.企業CD "
        xSql = xSql & "LEFT JOIN M_企業修正 "
        xSql = xSql & "  ON WA_POS日別時間別客層F.企業CD = M_企業修正.企業CD "
        xSql = xSql & "LEFT JOIN M_店舗 "
        xSql = xSql & "  ON WA_POS日別時間別客層F.企業CD = M_店舗.企業CD "
        xSql = xSql & " AND WA_POS日別時間別客層F.店舗CD = M_店舗.店舗CD "
        If Len(pKbn) <> 1 Then
            xSql = xSql & " WHERE WA_POS日別時間別客層F.ﾕｰｻﾞID = '" & pKbn & "' "
        Else
            xSql = xSql & " WHERE LEFT(WA_POS日別時間別客層F.ﾕｰｻﾞID,3) <> 'GAP' "
            xSql = xSql & "   AND LEFT(WA_POS日別時間別客層F.ﾕｰｻﾞID,3) <> 'TAP' "
        End If

'日別AG売上 → 追加
        xSql = xSql & "UNION "
        xSql = xSql & "SELECT WA_POS日別AG売上F.企業CD,WA_POS日別AG売上F.店舗CD,売上日,企業略称,店舗名称,'済' AS 処理結果,ﾒﾆｭｰ設定区分 ,WA_POS日別AG売上F.ﾕｰｻﾞID "
        xSql = xSql & "FROM WA_POS日別AG売上F LEFT JOIN M_企業 "
        xSql = xSql & "  ON WA_POS日別AG売上F.企業CD = M_企業.企業CD "
        xSql = xSql & "LEFT JOIN M_企業修正 "
        xSql = xSql & "  ON WA_POS日別AG売上F.企業CD = M_企業修正.企業CD "
        xSql = xSql & "LEFT JOIN M_店舗 "
        xSql = xSql & "  ON WA_POS日別AG売上F.企業CD = M_店舗.企業CD "
        xSql = xSql & " AND WA_POS日別AG売上F.店舗CD = M_店舗.店舗CD "
        If Len(pKbn) <> 1 Then
            xSql = xSql & " WHERE WA_POS日別AG売上F.ﾕｰｻﾞID = '" & pKbn & "' "
        Else
            xSql = xSql & " WHERE LEFT(WA_POS日別AG売上F.ﾕｰｻﾞID,3) <> 'GAP' "
            xSql = xSql & "   AND LEFT(WA_POS日別AG売上F.ﾕｰｻﾞID,3) <> 'TAP' "
        End If
        
'支払明細
        xSql = xSql & "UNION "
        xSql = xSql & "SELECT WA_POS日別売上支払明細F.企業CD,WA_POS日別売上支払明細F.店舗CD,売上日,企業略称,店舗名称,'済' AS 処理結果,ﾒﾆｭｰ設定区分 ,WA_POS日別売上支払明細F.ﾕｰｻﾞID "
        xSql = xSql & "FROM WA_POS日別売上支払明細F LEFT JOIN M_企業 "
        xSql = xSql & "  ON WA_POS日別売上支払明細F.企業CD = M_企業.企業CD "
        xSql = xSql & "LEFT JOIN M_企業修正 "
        xSql = xSql & "  ON WA_POS日別売上支払明細F.企業CD = M_企業修正.企業CD "
        xSql = xSql & "LEFT JOIN M_店舗 "
        xSql = xSql & "  ON WA_POS日別売上支払明細F.企業CD = M_店舗.企業CD "
        xSql = xSql & " AND WA_POS日別売上支払明細F.店舗CD = M_店舗.店舗CD "
        If Len(pKbn) <> 1 Then
            xSql = xSql & " WHERE WA_POS日別売上支払明細F.ﾕｰｻﾞID = '" & pKbn & "' "
        Else
            xSql = xSql & " WHERE LEFT(WA_POS日別売上支払明細F.ﾕｰｻﾞID,3) <> 'GAP' "
            xSql = xSql & "   AND LEFT(WA_POS日別売上支払明細F.ﾕｰｻﾞID,3) <> 'TAP' "
        End If
        
'値引明細
        xSql = xSql & "UNION "
        xSql = xSql & "SELECT WA_POS日別値引明細F.企業CD,WA_POS日別値引明細F.店舗CD,売上日,企業略称,店舗名称,'済' AS 処理結果,ﾒﾆｭｰ設定区分 ,WA_POS日別値引明細F.ﾕｰｻﾞID "
        xSql = xSql & "FROM WA_POS日別値引明細F LEFT JOIN M_企業 "
        xSql = xSql & "  ON WA_POS日別値引明細F.企業CD = M_企業.企業CD "
        xSql = xSql & "LEFT JOIN M_企業修正 "
        xSql = xSql & "  ON WA_POS日別値引明細F.企業CD = M_企業修正.企業CD "
        xSql = xSql & "LEFT JOIN M_店舗 "
        xSql = xSql & "  ON WA_POS日別値引明細F.企業CD = M_店舗.企業CD "
        xSql = xSql & " AND WA_POS日別値引明細F.店舗CD = M_店舗.店舗CD "
        If Len(pKbn) <> 1 Then
            xSql = xSql & " WHERE WA_POS日別値引明細F.ﾕｰｻﾞID = '" & pKbn & "' "
        Else
            xSql = xSql & " WHERE LEFT(WA_POS日別値引明細F.ﾕｰｻﾞID,3) <> 'GAP' "
            xSql = xSql & "   AND LEFT(WA_POS日別値引明細F.ﾕｰｻﾞID,3) <> 'TAP' "
        End If
                
'ﾁｹｯﾄ
        xSql = xSql & "UNION "
        xSql = xSql & "SELECT WA_POS日別ﾁｹｯﾄ売上F.企業CD,WA_POS日別ﾁｹｯﾄ売上F.店舗CD,売上日,企業略称,店舗名称,'済' AS 処理結果,ﾒﾆｭｰ設定区分 ,WA_POS日別ﾁｹｯﾄ売上F.ﾕｰｻﾞID "
        xSql = xSql & "FROM WA_POS日別ﾁｹｯﾄ売上F LEFT JOIN M_企業 "
        xSql = xSql & "  ON WA_POS日別ﾁｹｯﾄ売上F.企業CD = M_企業.企業CD "
        xSql = xSql & "LEFT JOIN M_企業修正 "
        xSql = xSql & "  ON WA_POS日別ﾁｹｯﾄ売上F.企業CD = M_企業修正.企業CD "
        xSql = xSql & "LEFT JOIN M_店舗 "
        xSql = xSql & "  ON WA_POS日別ﾁｹｯﾄ売上F.企業CD = M_店舗.企業CD "
        xSql = xSql & " AND WA_POS日別ﾁｹｯﾄ売上F.店舗CD = M_店舗.店舗CD "
        If Len(pKbn) <> 1 Then
            xSql = xSql & " WHERE WA_POS日別ﾁｹｯﾄ売上F.ﾕｰｻﾞID = '" & pKbn & "' "
        Else
            xSql = xSql & " WHERE LEFT(WA_POS日別ﾁｹｯﾄ売上F.ﾕｰｻﾞID,3) <> 'GAP' "
            xSql = xSql & "   AND LEFT(WA_POS日別ﾁｹｯﾄ売上F.ﾕｰｻﾞID,3) <> 'TAP' "
        End If
'' add-sta 2008/10/30
'日別売上支払明細F2
        xSql = xSql & " union "
        xSql = xSql & " select WA_POS日別売上支払明細F2.企業CD, WA_POS日別売上支払明細F2.店舗CD, WA_POS日別売上支払明細F2.売上日, 企業略称, 店舗名称, '済' AS 処理結果, ﾒﾆｭｰ設定区分 ,WA_POS日別売上支払明細F2.ﾕｰｻﾞID "
        xSql = xSql & " from WA_POS日別売上支払明細F2 left join M_企業 "
        xSql = xSql & "   on WA_POS日別売上支払明細F2.企業CD = M_企業.企業CD "
        xSql = xSql & " left join M_企業修正 "
        xSql = xSql & "   on WA_POS日別売上支払明細F2.企業CD = M_企業修正.企業CD "
        xSql = xSql & " left join M_店舗 "
        xSql = xSql & "   on WA_POS日別売上支払明細F2.企業CD = M_店舗.企業CD "
        xSql = xSql & "  and WA_POS日別売上支払明細F2.店舗CD = M_店舗.店舗CD "
        If Len(pKbn) <> 1 Then
            xSql = xSql & " where WA_POS日別売上支払明細F2.ﾕｰｻﾞID = '" & pKbn & "' "
        Else
            xSql = xSql & " where left(WA_POS日別売上支払明細F2.ﾕｰｻﾞID, 3) <> 'GAP' "
            xSql = xSql & "   AND left(WA_POS日別売上支払明細F2.ﾕｰｻﾞID, 3) <> 'TAP' "
        End If
'日別値引明細F2
        xSql = xSql & " union "
        xSql = xSql & "select WA_POS日別値引明細F2.企業CD, WA_POS日別値引明細F2.店舗CD, WA_POS日別値引明細F2.売上日, 企業略称, 店舗名称, '済' AS 処理結果, ﾒﾆｭｰ設定区分 ,WA_POS日別値引明細F2.ﾕｰｻﾞID "
        xSql = xSql & "from WA_POS日別値引明細F2 left join M_企業 "
        xSql = xSql & "  on WA_POS日別値引明細F2.企業CD = M_企業.企業CD "
        xSql = xSql & "left join M_企業修正 "
        xSql = xSql & "  on WA_POS日別値引明細F2.企業CD = M_企業修正.企業CD "
        xSql = xSql & "left join M_店舗 "
        xSql = xSql & "  on WA_POS日別値引明細F2.企業CD = M_店舗.企業CD "
        xSql = xSql & " and WA_POS日別値引明細F2.店舗CD = M_店舗.店舗CD "
        If Len(pKbn) <> 1 Then
            xSql = xSql & " where WA_POS日別値引明細F2.ﾕｰｻﾞID = '" & pKbn & "' "
        Else
            xSql = xSql & " where left(WA_POS日別値引明細F2.ﾕｰｻﾞID, 3) <> 'GAP' "
            xSql = xSql & "   AND left(WA_POS日別値引明細F2.ﾕｰｻﾞID, 3) <> 'TAP' "
        End If
'' add-end 2008/10/30
    
    End If
        
    xSql = xSql & ") AS UNION_WT "
    xSql = xSql & "GROUP BY UNION_WT.企業CD, UNION_WT.店舗CD, UNION_WT.売上日, UNION_WT.企業略称, UNION_WT.店舗名称, UNION_WT.処理結果, UNION_WT.ﾒﾆｭｰ設定区分 "
    
    xSql = xSql & "ORDER BY 1,2,3 "
    xResult = cDaoSel2Mem(xSql, xTempData())      'ﾃﾞｰﾀ取得（戻り値ｾｯﾄ）
    Select Case xResult
    Case SQL_SUCCESS
                        
        For xIdx = 0 To UBound(xTempData, 2)

On Error Resume Next
            
            'ﾕｰｻﾞIDのログ出力
            Call csPutLog("afWkToDB", "企業CD:" & xTempData(0, xIdx) & ", 店舗CD:" & xTempData(1, xIdx) & ", 売上日:" & xTempData(2, xIdx) & ", 処理結果=" & xTempData(5, xIdx) & ", ﾕｰｻﾞID=" & xTempData(7, xIdx), agPosExeID)

            adoConn.BeginTrans      'ﾄﾗﾝｻﾞｸｼｮﾝ
            
            '**********  ローカル優先　サーバー優先判別　（開）
            If Len(pKbn) <> 1 And pKbn <> "gap770" Then
                xKbn = 1
            Else
                If pSunCd = CCur(xTempData(0, xIdx)) Then 'ｻﾝｴﾊﾞｰ
                    xKbn = 0
                Else
                    xKbn = xTempData(6, xIdx)
                End If
            End If
            '**********  ローカル優先　サーバー優先判別　（終）
                    
            With adoCmd
                'ｺﾈｸﾄ
                Set .ActiveConnection = adoConn
                'TimeOut時間の設定
                .CommandTimeout = 120
                'ｺﾏﾝﾄﾞﾀｲﾌﾟをｽﾄｱﾄﾞに設定
                .CommandType = 4
                'ｽﾄｱﾄﾞ名設定
                .CommandText = "PA_POS集信ﾃﾞｰﾀ更新"
                'ﾊﾟﾗﾒｰﾀ設定
                .Parameters.Append .CreateParameter("R_value", 3, 4)                                '実行結果
                .Parameters.Append .CreateParameter("KigyoCd", 3, 1, , xTempData(0, xIdx))          '企業CD
                .Parameters.Append .CreateParameter("Tenpo", 3, 1, , xTempData(1, xIdx))            '店舗CD
                .Parameters.Append .CreateParameter("UriDate", 200, 1, 10, xTempData(2, xIdx))      '売上日
                .Parameters.Append .CreateParameter("MenuKbn", 3, 1, , xKbn)                          'ﾒﾆｭｰ付与区分
                If pKbn = "gap770" Then
                    'GAP770の場合はPOS種別（3:CXD固定）も設定する
                    .Parameters.Append .CreateParameter("intPosType", 3, 1, , 3)                    'POS種別
                End If

                '実行
                .Execute
                'ｴﾗｰｺｰﾄﾞｾｯﾄ
                If .Parameters("R_value").Value = "" Then
                    xError = 99
                Else
                    xError = .Parameters("R_value").Value
                End If
                If xError <> 0 Then
                    Call csPutLog("afWkToDB", "【" & xTempData(0, xIdx) & "】" & xTempData(3, xIdx) & ",店舗CD:" & xTempData(1, xIdx) & ",売上日:" & xTempData(2, xIdx) & "Err:(" & xError & ")" & Err.Description, "Err_" & agPosExeID)
                    xReTryCnt = xReTryCnt + 1
                    Set adoCmd = Nothing
                    agstrDBError = "ＰＯＳ集信データ更新でエラー(ErrCd:" & xError & ")" & "【" & xTempData(0, xIdx) & "】" & xTempData(3, xIdx) & ",店舗CD:" & xTempData(1, xIdx) & ",売上日:" & xTempData(2, xIdx)
                    Call csErrorSet(agstrDBError, agSysError())      'ASPITﾒｰﾙ設定
                    adoConn.RollbackTrans
                Else
                    adoConn.CommitTrans   'ｺﾐｯﾄ
                    Set adoCmd = Nothing
                    xRow = cGetArrayCount(agstrTenpo)
                    ReDim Preserve agstrTenpo(5, xRow)
                    agstrTenpo(0, xRow) = xTempData(0, xIdx)    '企業CD
                    agstrTenpo(4, xRow) = xTempData(2, xIdx)    '売上日
                    agstrTenpo(2, xRow) = xTempData(1, xIdx)    '店舗CD
                    agstrTenpo(1, xRow) = xTempData(3, xIdx)    '企業名称
                    agstrTenpo(3, xRow) = xTempData(4, xIdx)    '店舗名称
                    agstrTenpo(5, xRow) = xTempData(5, xIdx)    '処理結果
                End If
            End With
        Next
    Case SQL_NG
        Call csPutLog("cPosCommon:afInsDBMenu", "WA_POSの取得ｴﾗｰ:" & dbErrDescription, "Err_" & agPosExeID)
        agstrDBError = dbErrDescription
        Exit Function
    Case Else
    End Select
  
    adoConn.BeginTrans
    xSql = "UPDATE WA_POS更新監視 SET 更新区分=0,更新日付='" & Format(Now, "yyyy/mm/dd hh:nn:dd") & "' WHERE ID=1"
    adoConn.Execute xSql
    adoConn.CommitTrans
    
    afWkToDB = True
   
Exit Function

'☆☆☆　異常処理  ☆☆☆
Error_Proc:
    adoConn.RollbackTrans   'ﾛｰﾙﾊﾞｯｸ
    Call csPutLog("afWkToDB", Err.Description & " 【SQL】" & xSql, "Err_" & agPosExeID)
       
End Function

Private Sub asSetMailData(pKigyo As String, pEigyosyo As String, pMailAdd As String, pError() As String, pFlg As Integer)
'********************************************************************************
'*  関数名　　: asSetMailData
'*  機能概要　: ﾒｰﾙ送信用ﾃﾞｰﾀｾｯﾄ
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2002/06/19 Ver 001 新規登録 by 山村
'*            : 2009/09/14 Ver 001.1 casio 追加　by　東嶋
'*      　    : 2010/03/05 NECPOSF1連携フォーマット変更対応（税抜き対応） by M.Iiduka
'*      　    : 2012/03/22 Rev 12.3.22 TECFS87追加 by 小川
'********************************************************************************
Dim xIdx As Long    'ｶｳﾝﾀ
Dim xCnt As Long    'ｴﾗｰ件数
Dim xTenpoCnt As Long
Dim xNoCnt As Long
Dim xTitle As String

    Select Case LCase(agPosExeID)
    Case "gap300"
        xTitle = "ＮＥＣＰＯＳ"
    Case "gap330"
        xTitle = "ＴＥＣＰＯＳ"
    Case "gap390"
        xTitle = "トヨコム券売機"
    Case "gap750"
        xTitle = "ＮＥＣＰＯＳ(Ｆ１)"
    Case "gap770"
        xTitle = "ＣＡＳＩＯＰＯＳ"
'Rev 12.3.22  TECFS87追加  ADD START
    Case "tap900"
        xTitle = "ＴＥＣＦＳ８７"
'Rev 12.3.22  TECFS87追加  ADD END
    End Select
    
    xCnt = cGetArrayCount2(pError)
    xTenpoCnt = cGetArrayCount(agstrTenpo)
  
    If xCnt <> 0 Then
    'ASPIT異常　OR　POSｾﾝﾀｰ送信
        If pFlg = 0 Then
            ReDim Preserve apstrMail(6, xCnt + 4)
        Else
            ReDim Preserve apstrMail(6, xCnt + 1)
        End If
        For xIdx = 0 To UBound(apstrMail, 2)
            apstrMail(0, xIdx) = agPosExeID         'ﾌﾟﾛｸﾞﾗﾑID
            apstrMail(1, xIdx) = pMailAdd           'ﾒｰﾙｱﾄﾞﾚｽ
            apstrMail(2, xIdx) = ""                 'ﾌｧｲﾙ名
            apstrMail(3, xIdx) = xIdx               '行番号
            apstrMail(4, xIdx) = pKigyo             '企業名
            apstrMail(5, xIdx) = pEigyosyo          '営業所名
            
            'ﾒｯｾｰｼﾞ
            If pFlg = 0 Then
            'ASPIT送信
                Select Case xIdx
                Case 0
                    apstrMail(6, xIdx) = "～" & xTitle & "データ更新_異常終了～"   'subject
                Case 1
                    apstrMail(6, xIdx) = "データ更新処理で以下のエラーが発生しました"
                Case xCnt + 2
                    apstrMail(6, xIdx) = "処理開始時間：" & apstrStartTime
                Case xCnt + 3
                    apstrMail(6, xIdx) = "処理終了時間：" & apstrEndTime
                Case xCnt + 4
                    If xTenpoCnt = 0 Then
                        apstrMail(3, xIdx) = 99999
                    End If
                    apstrMail(6, xIdx) = "データ更新処理は､上記エラーの為失敗しました"
                Case Else
                    apstrMail(6, xIdx) = pError(xIdx - 2)
                End Select
            Else
            'POSｾﾝﾀｰ送信
                Select Case xIdx
                Case 0
                    If Not (agFmtError) Then
                        apstrMail(6, xIdx) = "～ＰＯＳデータ更新_異常終了～"   'subject
                    Else
                        apstrMail(6, xIdx) = "～ＰＯＳデータ更新_結果報告～"   'subject
                    End If
                Case 1
                    apstrMail(6, xIdx) = "以下のファイルの処理が完了しました"
                Case Else
                    If xIdx = xCnt + 1 Then
                        apstrMail(3, xIdx) = 99999
                    End If
                    apstrMail(6, xIdx) = pError(xIdx - 2)
                End Select
            End If
        Next
        If pFlg = 0 Then
            If xTenpoCnt <> 0 Then
                ReDim Preserve apstrMail(6, xCnt + 4 + xTenpoCnt)
                xNoCnt = 0
                For xIdx = 0 To xTenpoCnt
                    apstrMail(0, xCnt + xIdx + 4) = agPosExeID     'ﾌﾟﾛｸﾞﾗﾑID
                    apstrMail(1, xCnt + xIdx + 4) = pMailAdd        'ﾒｰﾙｱﾄﾞﾚｽ
                    apstrMail(2, xCnt + xIdx + 4) = ""              'ﾌｧｲﾙ名
                    apstrMail(4, xCnt + xIdx + 4) = pKigyo          '企業名
                    apstrMail(5, xCnt + xIdx + 4) = pEigyosyo       '営業所名
                    If xIdx = xTenpoCnt Then
                        apstrMail(3, xCnt + xIdx + 4) = 99999       '行番号
                        apstrMail(6, xCnt + xIdx + 4) = "処理店舗数 = " & xTenpoCnt - xNoCnt & "件 保留店舗数 = " & xNoCnt & "件"
                    Else
                        apstrMail(3, xCnt + xIdx + 4) = xCnt + xIdx + 4  '行番号
                        apstrMail(6, xCnt + xIdx + 4) = "(企業名)" & agstrTenpo(0, xIdx) & ":" & agstrTenpo(1, xIdx) & _
                                               " (店舗名)" & agstrTenpo(2, xIdx) & ":" & agstrTenpo(3, xIdx) & _
                                               " (売上日)" & agstrTenpo(4, xIdx) & "  " & agstrTenpo(5, xIdx)
                        If agstrTenpo(5, xIdx) = "保留" Then
                            xNoCnt = xNoCnt + 1
                        End If
                    End If
                Next
            End If
        End If
        Call csLMailSet(apstrMail())
    Else
    'ASPIT正常
        If pFlg = 0 Then
            ReDim Preserve apstrMail(6, 3)
            For xIdx = 0 To 3
                apstrMail(0, xIdx) = agPosExeID         'ﾌﾟﾛｸﾞﾗﾑID
                apstrMail(1, xIdx) = pMailAdd           'ﾒｰﾙｱﾄﾞﾚｽ
                apstrMail(2, xIdx) = ""                 'ﾌｧｲﾙ名
                apstrMail(3, xIdx) = xIdx               '行番号
                apstrMail(4, xIdx) = pKigyo             '企業名
                apstrMail(5, xIdx) = pEigyosyo          '営業所名
                
                'ﾒｯｾｰｼﾞ
                Select Case xIdx
                Case 0
                    apstrMail(6, xIdx) = "～" & xTitle & "データ更新_結果報告～"   'subject
                Case 1
                    apstrMail(6, xIdx) = "正常終了"
                Case 2
                    apstrMail(6, xIdx) = "処理開始時間：" & apstrStartTime
                Case 3
                    If xTenpoCnt = 0 Then
                        apstrMail(3, xIdx) = 99999
                    End If
                    apstrMail(6, xIdx) = "処理終了時間：" & apstrEndTime
                End Select
            Next
            If xTenpoCnt <> 0 Then
                ReDim Preserve apstrMail(6, 4 + xTenpoCnt)
                xNoCnt = 0
                For xIdx = 0 To xTenpoCnt
                    apstrMail(0, xIdx + 4) = agPosExeID       'ﾌﾟﾛｸﾞﾗﾑID
                    apstrMail(1, xIdx + 4) = pMailAdd         'ﾒｰﾙｱﾄﾞﾚｽ
                    apstrMail(2, xIdx + 4) = ""               'ﾌｧｲﾙ名
                    apstrMail(4, xIdx + 4) = pKigyo           '企業名
                    apstrMail(5, xIdx + 4) = pEigyosyo        '営業所名
                    If xIdx = xTenpoCnt Then
                        apstrMail(3, xIdx + 4) = 99999        '行番号
                        apstrMail(6, xIdx + 4) = "処理店舗数 = " & xTenpoCnt - xNoCnt & "件 保留店舗数 = " & xNoCnt & "件"
                    Else
                        apstrMail(3, xIdx + 4) = xIdx + 4     '行番号
                        apstrMail(6, xIdx + 4) = "(企業名)" & agstrTenpo(0, xIdx) & ":" & agstrTenpo(1, xIdx) & _
                                               " (店舗名)" & agstrTenpo(2, xIdx) & ":" & agstrTenpo(3, xIdx) & _
                                               " (売上日)" & agstrTenpo(4, xIdx) & "  " & agstrTenpo(5, xIdx)
                        If agstrTenpo(5, xIdx) = "保留" Then
                            xNoCnt = xNoCnt + 1
                        End If
                    End If
                Next
                Call csLMailSet(apstrMail())    '更新対象がある場合のみメール送信
            End If
        End If
    End If
    
End Sub




