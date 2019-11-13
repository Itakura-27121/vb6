Attribute VB_Name = "mPOS"
'************************************************************************
'*  ファイル名  : POS.bas
'*  機能概要    : POSデータ更新(TEC ST-70/ST-700用)
'*  備考        : ***.basの切替によりPOSのﾃﾞｰﾀ取り込みが可能
'*  更新履歴    : Rev 17.6.7 No.16_098 売上速報対応(TECPOS)(s-579) GAP620を元に新規作成 by 西野
'************************************************************************
Option Explicit

'◆◆◆　ＡＰＩ関数　◆◆◆'「待ち」を入れるためのAPI
Private Declare Sub Sleep Lib "kernel32" (ByVal DWMILLISECONDS As Long)
Declare Function GetCurrentProcessId Lib "kernel32" () As Long 'ﾌﾟﾛｾｽIDの取得

'◆◆◆　定数定義  ◆◆◆
Private Const CON_MAKE_POSDATA_SUCCESS = 0    '正常終了
Private Const CON_MAKE_POSDATA_ABORT = 1      'アボート
Private Const CON_BKUP_FILE_KEEP_SPAN = 60    'バックアップファイル保管期間
Private Const apNetWorkDrive = "NETWORKDRIVE" 'ﾈｯﾄﾜｰｸﾄﾞﾗｲﾌﾞ(INI項目名称)

'◆◆◆　変数定義　◆◆◆
Public agPosDataPath As String                '各店舗用POSデータ受信ﾊﾟｽ(M_売上データ取込管理_付加情報より取得)
Public agPosDataBkupPath As String            'POSﾃﾞｰﾀﾊﾞｯｸｱｯﾌﾟﾊﾟｽ
Public agNetWorkPath As String                'ﾈｯﾄﾜｰｸﾊﾟｽ(CONST.INIより取得)
Public agSevenZipPath As String               '解凍7z.exeﾊﾟｽ
Public agPosExeID As String                   'EXEID
Public agPosSpan As String                    'Span
Public agPosCenterNm As String                'POS集信ｾﾝﾀｰ名
Public agstrDBError As String                 'ﾊﾞｯﾁ管理ﾌｧｲﾙ用MSG
Public agFmtError As Boolean                  'ﾃﾞｰﾀのﾌｫｰﾏｯﾄｴﾗｰﾌﾗｸﾞ
Public agRunFileError As Boolean              '処理中ﾌｧｲﾙのｴﾗｰﾌﾗｸﾞ
Public apstrStartTime As String               'ﾊﾞｯﾁ開始時間
Public apstrEndTime As String                 'ﾊﾞｯﾁ終了時間

Public apstrAspitMail As String               'ASPITﾒｰﾙｱﾄﾞﾚｽ
Public apstrPosMail As String                 'POS集信ｾﾝﾀｰﾒｰﾙｱﾄﾞﾚｽ
Public apstrMail() As String                  'ﾒｰﾙ送信用
Public agSysError() As String                 'Systemｴﾗｰﾒｯｾｰｼﾞ用
Public agDatError() As String                 'Dataｴﾗｰﾒｯｾｰｼﾞ用
Public agstrTenpo() As String                 '処理済店舗格納配列

Public agstrKey() As String                   'Z系登録キーテーブル
Public aglngKey As Long                       'Z系登録キー登録件数
Public agintSpan As Integer                   '売上反映時間
Public agLogFlg As String                     'ﾛｸﾞ吐出しﾌﾗｸﾞ(INIより取得)

Public agstrTorikomiKanriArray() As String    '企業取込用配列
Public agstrSyoriKigyo As String              '取込用企業CD
Public agstrSyoriTenpo As String              '取込用店舗CD
Public agstrSyoriKigyoName As String          '取込用企業名称
Public agstrSyoriTenpoName As String          '取込用店舗名称

Public agstrFileNameArray() As String         '処理対象ﾌｧｲﾙ名
Public agstrFileNameCount As Long             '処理対象ﾌｧｲﾙｶｳﾝﾄ

Private Function afMakePosData(ByVal pFileNm As String) As Integer
'************************************************************************
'*  関数名      : Function afMakePosData() As Integer
'*  機能概要    : csvのデータをテーブルに登録(関数：afLhaKaitouより分離)
'*  引数        : ByVal pFileNm : lzhファイル名またはzipファイル名(IN)
'*  戻り値      : 0 : 正常終了(CON_MAKE_POSDATA_SUCCESS)
'*  　　　      : 1 : ﾌｧｲﾙ処理エラー・Z系登録エラー　アボート(CON_MAKE_POSDATA_ABORT)
'*  備考        :
'*  更新履歴    : Rev 17.6.7 No.16_098 売上速報対応(TECPOS)(s-579) 新規作成 by 西野
'************************************************************************
Dim xCsvNm As String
Dim xAbort As Boolean

    afMakePosData = CON_MAKE_POSDATA_ABORT
    
On Error GoTo Err_Proc
        
    '---------------------------------
    '  取引別集計ファイル
    '---------------------------------
    ' 最初に「取引別集計ファイル」から処理を行う
    xCsvNm = "ZTOTAL.CSV"
    'POSﾃﾞｰﾀ更新(POS単位に関数を設定)
    If cfDatSyori(pFileNm, xCsvNm) = False Then
        '処理済CSVファイルを削除
        Kill agPosDataPath & xCsvNm
        afMakePosData = CON_MAKE_POSDATA_ABORT
        Exit Function
    End If

    '処理済CSVファイルを削除
    Kill agPosDataPath & xCsvNm

    Dim xIndex As Integer
    xIndex = 0
               
    '---------------------------------
    '  その他ファイル
    '---------------------------------
    Do While Dir(agPosDataPath & "Z*.CSV") <> ""
        xCsvNm = Dir(agPosDataPath & "Z*.CSV")
        'POSﾃﾞｰﾀ更新(POS単位に関数を設定)
        If cfDatSyori(pFileNm, xCsvNm) = False Then
            '処理済CSVファイルを削除
            Kill agPosDataPath & xCsvNm
            afMakePosData = CON_MAKE_POSDATA_ABORT
            Exit Function
        End If
        '処理済CSVファイルを削除
        Kill agPosDataPath & xCsvNm
    Loop

    '---------------------------------
    '  TTOTAL.CSV
    '---------------------------------
     If Dir(agPosDataPath & "TTOTAL.CSV") <> "" Then
        Do While Dir(agPosDataPath & "TTOTAL*.CSV") <> ""
            ' 最後に「TTOTALファイル」から処理を行う
             xCsvNm = Dir(agPosDataPath & "TTOTAL*.CSV")
             'POSﾃﾞｰﾀ更新(POS単位に関数を設定)
             If cfDatSyori(pFileNm, xCsvNm) = False Then
                '処理済CSVファイルを削除
                Kill agPosDataPath & xCsvNm
                afMakePosData = CON_MAKE_POSDATA_ABORT
                Exit Function
             End If
            '処理済CSVファイルを削除
            Kill agPosDataPath & xCsvNm
        Loop
     End If
       
    '---------------------------------
    '  Z*以外のファイルがあれば削除
    '---------------------------------
    'Z*以外のファイルがあれば削除
    Do While Dir(agPosDataPath & "*.CSV") <> ""
        xCsvNm = Dir(agPosDataPath & "*.CSV")
        '処理しないCSVファイルを削除
        Kill agPosDataPath & xCsvNm
    Loop

    afMakePosData = CON_MAKE_POSDATA_SUCCESS
    Exit Function

Err_Proc:
'戻り先でエラー処理を行うため、ここには記載しない
    agstrDBError = Err.Description
End Function

Public Function afLhaKaitou(ByRef rblnZtableTourokuFlg As Boolean) As Boolean
'************************************************************************
'*  関数名　　: afLhaKaitou()
'*  機能概要　: Lhaの解凍
'*  引数　　　: rblnZtableTourokuFlg:1件でもZ系への取込が行われている場合の判定ﾌﾗｸﾞ
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: Rev 17.6.7 No.16_098 売上速報対応(TECPOS)(s-579) 新規作成 by 西野
'************************************************************************
    Dim xLhaNm As String            'Lhaﾌｧｲﾙ名称
    Dim xDatNm As String            'CSVﾌｧｲﾙ名称
    Dim xCsvNm As String            'CSVﾌｧｲﾙ名称
    Dim xCnt As Integer             'Lhaﾌｧｲﾙ数
    Dim xAbort As Boolean
    Dim xOriginFileName As String   '変換元ﾌｧｲﾙ(.TXTまたは.lzh)
    Dim xIndex As Long
    Dim xFileSearchStr As String    'ﾌｧｲﾙ検索文字列(agPosDataPath & "*.TXT")またはﾌｧｲﾙ名("○○.TXT")
    Dim xShoriTaishoFile As String  '処理対象ﾌｧｲﾙ
    Dim xstrLogString As String     'ログ用文字列
    
    '速報データ比較用
    Dim xarrCompALLFile() As String '全てのﾃｷｽﾄﾌｧｲﾙ
    Dim xCompALLFile As String      'ﾃｷｽﾄﾌｧｲﾙ格納用(Dir関数)
    Dim xCompALLFileCount As Long   'ﾃｷｽﾄﾌｧｲﾙの数
    Dim xCompBkupALLFile As String  'ﾊﾞｯｸｱｯﾌﾟﾃｷｽﾄﾌｧｲﾙ格納用(Dir関数)
    Dim xTecSt70_FileName As String '変換ﾌｧｲﾙ(.lzh・複数lzh用)

    Dim xStatus As Integer          'ステータス
    Dim xWkLhaNm As String          'ファイル名格納用
    Dim xFileDate As String         'ﾌｧｲﾙの日付取得用
    On Error GoTo Error_Proc

    afLhaKaitou = False

    'ログ用に企業、店舗文字列を作成(メイン処理はCSV内の企業店舗のため、まだ決定していない)
    xstrLogString = "【企業CD：" & agstrSyoriKigyo & "】" & " 【店舗CD：" & agstrSyoriTenpo & "】"
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afLhaKaitou", "Lhaの解凍処理開始" & xstrLogString, agPosExeID, CInt(agLogFlg))
    Call csPutLog("afLhaKaitou", "処理ﾌｧｲﾙﾊﾟｽ【" & agPosDataPath & "】", agPosExeID, CInt(agLogFlg))
    
    'Z系の削除
    If Not afDelete_ZWk() Then
        GoTo Error_Proc
        Exit Function
    End If
    
    xAbort = True
    
    Erase agstrFileNameArray
    agstrFileNameCount = 0
    
    '処理ﾌｧｲﾙ名
    xFileSearchStr = "*.TXT"
    
    'フォルダ内のファイルをすべて取得
    Call cSetYenMark(agPosDataPath)
    xCompALLFile = Dir(agPosDataPath & xFileSearchStr)
    xIndex = 0
    Erase xarrCompALLFile
    Do While xCompALLFile <> ""
        '速報データ(PFRX****.TXT)であること、過去24時間以内であること
        If Mid(xCompALLFile, 20, 4) = "PFRX" And Right(xCompALLFile, 4) = ".TXT" Then
            xFileDate = Mid(xCompALLFile, 6, 4) & "/" & Mid(xCompALLFile, 10, 2) & "/" & Mid(xCompALLFile, 12, 2) & " " & _
                        Mid(xCompALLFile, 14, 2) & ":" & Mid(xCompALLFile, 16, 2) & ":" & Mid(xCompALLFile, 18, 2)
            If DateDiff("h", xFileDate, apstrStartTime) <= agintSpan Then
                ReDim Preserve xarrCompALLFile(xIndex)
                xarrCompALLFile(xIndex) = xCompALLFile
                xIndex = xIndex + 1
            Else
                Call csErrorSet("取込期間外のファイルです【" & xCompALLFile & "】", agDatError(), "afLhaKaitou")
               '■□画面用:取込対象が無い場合は正常終了とする
                apIntTorikomiStatus = CON_STATUS_OK
            End If
        Else
            '処理中ﾌｧｲﾙ以外の場合はﾛｸﾞを出力
            If xCompALLFile <> CON_RUNFILENAME Then
                agstrDBError = "速報取込ファイルではありません【" & xCompALLFile & "】"
                Call csErrorSet(agstrDBError, agDatError(), "afLhaKaitou")
            End If
        End If
        '次の要素を取得
        xCompALLFile = Dir
    Loop
    xCompALLFileCount = xIndex
    
    'Lhaﾌｧｲﾙの数だけ繰り返す(拡張子は ".TXT")
    If xCompALLFileCount > 0 Then
        
        Dim xTemp1 As String
        Dim xTemp2 As String
        Dim xIndex1 As Integer
        Dim xIndex2 As Integer
        Dim xTempFileName1 As String
        Dim xTempFileName2 As String
        
        'ファイルが複数ある場合、最新順に並び変える
        If xCompALLFileCount > 1 Then
            For xIndex1 = 0 To xCompALLFileCount - 2
                For xIndex2 = xIndex1 + 1 To xCompALLFileCount - 1
                    xTemp1 = Mid(xarrCompALLFile(xIndex1), 6, 14)
                    xTemp2 = Mid(xarrCompALLFile(xIndex2), 6, 14)
                    xTempFileName1 = xarrCompALLFile(xIndex1)
                    xTempFileName2 = xarrCompALLFile(xIndex2)
                    If xTemp1 < xTemp2 Then
                        xarrCompALLFile(xIndex1) = xTempFileName2
                        xarrCompALLFile(xIndex2) = xTempFileName1
                    End If
                Next
            Next
        End If
    
        For xIndex = 0 To UBound(xarrCompALLFile)
            
            xLhaNm = Dir(agPosDataPath & xarrCompALLFile(xIndex))
            Call csPutLog("afLhaKaitou", "処理ﾌｧｲﾙ【" & agPosDataPath & xLhaNm & "】", agPosExeID, CInt(agLogFlg))
            
            'FTP送信済みﾁｪｯｸ
            If reName(agPosDataPath & xLhaNm) Then
                If cfTecSt70File(agPosDataPath, xLhaNm) Then
                    
                    'バックアップフォルダが無い場合は作成
                    If Dir(agPosDataBkupPath, vbDirectory) = "" Then
                        MkDir agPosDataBkupPath
                    Else
                        'バックアップファイルが有る場合は、保管期間を過ぎているかどうかをチェック
                        xCompBkupALLFile = Dir(agPosDataBkupPath & xFileSearchStr)
                        Do While xCompBkupALLFile <> ""
                            If Mid(xCompBkupALLFile, 20, 4) = "PFRX" And Right(xCompBkupALLFile, 4) = ".TXT" Then
                               xFileDate = Mid(xCompBkupALLFile, 6, 4) & "/" & Mid(xCompBkupALLFile, 10, 2) & "/" & Mid(xCompBkupALLFile, 12, 2) & " " & _
                                           Mid(xCompBkupALLFile, 14, 2) & ":" & Mid(xCompBkupALLFile, 16, 2) & ":" & Mid(xCompBkupALLFile, 18, 2)
                                '保管期間を過ぎているファイルを削除
                                If DateDiff("d", xFileDate, apstrStartTime) > CON_BKUP_FILE_KEEP_SPAN Then
                                    Kill agPosDataBkupPath & xCompBkupALLFile
                                    Call csPutLog("afLhaKaitou", "バックアップファイルを削除しました ：" & xCompBkupALLFile & "】", agPosExeID, CInt(agLogFlg))
                                End If
                            End If
                            xCompBkupALLFile = Dir
                        Loop
                    End If
                    
                    '関数：cfTecSt70FileにてTXT⇒lzh分解する場合、ファイル名が27文字以上あると切り捨てて分解される
                    xWkLhaNm = Left(xLhaNm, Len(xLhaNm) - 4)
                    If Len(xWkLhaNm) > 27 Then
                        xWkLhaNm = Left(xWkLhaNm, 27)
                    End If
                    
                    '複数lzhﾌｧｲﾙに対応する
                    xTecSt70_FileName = Dir(agPosDataPath & xWkLhaNm & "*.lzh")
                    Do While xTecSt70_FileName <> ""
                        '処理対象ﾌｧｲﾙ名(TXT)を変数に格納(ｴﾗｰ時のﾏｯﾁﾝｸﾞ用)
                        ReDim Preserve agstrFileNameArray(1, agstrFileNameCount) As String
                        agstrFileNameArray(0, agstrFileNameCount) = xLhaNm
                        '処理対象ﾌｧｲﾙ名(lzh)を格納
                        agstrFileNameArray(1, agstrFileNameCount) = xTecSt70_FileName
                        '解凍したﾌｧｲﾙｶｳﾝﾄを取得
                        agstrFileNameCount = agstrFileNameCount + 1
                        '次の要素を取得
                        xTecSt70_FileName = Dir
                    Loop
                
                Else
                    GoTo Error_Proc
                    Exit Function
                End If
            End If
        
        Next
    Else
        If agstrDBError = "正常終了" Then
            '■□画面用:取込対象が無い場合は正常終了とする
            apIntTorikomiStatus = CON_STATUS_OK
        End If
    End If
    
    'Lhaﾌｧｲﾙの数だけ繰り返す(拡張子は ".lzh")
    If agstrFileNameCount > 0 Then
    
        For xIndex = 0 To UBound(agstrFileNameArray, 2)
            aglngKey = 0
            xAbort = True
            Erase agstrKey
    
            'Lhaﾌｧｲﾙ名称取得
            xLhaNm = agstrFileNameArray(1, xIndex)
            agstrDBError = "正常終了"
            
            '解凍する前のﾌｧｲﾙ名を取得
            xOriginFileName = agstrFileNameArray(0, xIndex)
            
            'ﾛｸﾞ出力 (基本的にはﾃﾞﾊﾞｯｸﾞ用)
            Call csPutLog("afLhaKaitou", "Lha解凍【" & xLhaNm & "】", agPosExeID, CInt(agLogFlg))
    
            'Lha解凍
            If afThawSevenZip(agPosDataPath & xLhaNm, agPosDataPath) = False Then
                xAbort = False
                GoTo BackUp_Proc
            End If
    
            'ztotal.csvが存在しない場合、処理を抜ける
            If Dir(agPosDataPath & "ztotal.csv") = "" Then
                Call csPutLog("afLhaKaitou", "速報実績ファイルが含まれていません", agPosExeID, CInt(agLogFlg))
                GoTo BackUp_Proc
            End If
    
            '-------------------------
            ' ファイル更新
            '-------------------------
            Call csPutLog("afLhaKaitou", "処理ﾌｧｲﾙ【" & xOriginFileName & "】", agPosExeID, CInt(agLogFlg))
            
            xStatus = 0
            Select Case afMakePosData(xOriginFileName)
            Case CON_MAKE_POSDATA_SUCCESS
                '成功
                xStatus = 100
                rblnZtableTourokuFlg = True
            Case CON_MAKE_POSDATA_ABORT
                '失敗(ﾌｧｲﾙ処理・Z系登録)
                xAbort = False
                If agstrDBError = "正常終了" Then
                    agstrDBError = ""
                End If
            End Select
    
BackUp_Proc:
            'ログ出力、ファイル削除
            Call asEndProcess(xOriginFileName, "afLhaKaitou", xAbort, xLhaNm)
        Next xIndex

    End If
    
    'ファイルのバックアップ処理へ
    Call asSetBkupFile

Exit Function

'☆☆☆　異常処理  ☆☆☆
Error_Proc:
    If agstrDBError = "" Or agstrDBError = "正常終了" Then
        agstrDBError = Err.Description
    End If
    
    xAbort = False
    'ファイルのバックアップ処理
    Call asSetBkupFile
    'ログ出力、ファイル削除
    Call asEndProcess(xOriginFileName, "afLhaKaitou", xAbort, xLhaNm)

End Function

Public Function afGetInfo() As Boolean
'************************************************************************
'*  関数名　　: afGetInfo()
'*  機能概要　: 必要情報の取得
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: Rev 17.6.7 No.16_098 売上速報対応(TECPOS)(s-579) 新規作成 by 西野
'************************************************************************
Dim xResult As Integer      '検索結果
Dim xTempArray() As String  '検索結果格納配列

    afGetInfo = False

    Call csPutLog("afGetInfo", "ｺﾝﾄﾛｰﾙﾏｽﾀ取得", agPosExeID, CInt(agLogFlg))

    dbSQL = "SELECT ASP担当ﾒｰﾙｱﾄﾞﾚｽ FROM M_ｺﾝﾄﾛｰﾙ WHERE ID = 1"
    xResult = cDaoSel2Mem(dbSQL, xTempArray())
    Select Case xResult
    Case SQL_SUCCESS
        apstrAspitMail = xTempArray(0, 0)                                                       'ASPITﾒｰﾙｱﾄﾞﾚｽ
    Case SQL_NG
        Call csErrorSet(dbErrDescription, agSysError(), "afGetInfo")                            'ASPITﾒｰﾙ設定
        agstrDBError = dbErrDescription
        Exit Function
    Case Else
        Call csErrorSet("コントロールマスタが登録されていません", agSysError(), "afGetInfo")    'ASPITﾒｰﾙ設定
        Exit Function
    End Select

    afGetInfo = True

End Function

Public Sub asPosIniGet(pPos As String)
'************************************************************************
'*  関数名　　: asPosIniGet()
'*  機能概要　: INI情報の取得
'*  引数　　　: INIの項目名(ﾒｰｶｰ)
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: Rev 17.6.7 No.16_098 売上速報対応(TECPOS)(s-579) 新規作成 by 西野
'************************************************************************
    'INI取得
    
    apstrPosMail = Trim(INIGetSettingString(pPos, "MAIL", CurDir & "\CONST.INI"))
    agPosCenterNm = Trim(INIGetSettingString(pPos, "NAME", CurDir & "\CONST.INI"))
    agPosCenterNm = Left(agPosCenterNm, Len(agPosCenterNm) - ZenCnt(agPosCenterNm))
    agPosExeID = LCase(Trim(INIGetSettingString(pPos, "ID", CurDir & "\CONST.INI")))
    'ﾌﾟﾛｸﾞﾗﾑID = ﾌﾟﾛｸﾞﾗﾑID + ﾌﾟﾛｾｽID
    agPosExeID = agPosExeID & "_" & GetCurrentProcessId
    agPosSpan = Trim(INIGetSettingString(pPos, "SPAN", CurDir & "\CONST.INI"))
    '未設定時は24時間とする
    If agPosSpan = "" Then
        agintSpan = 24
    Else
        agintSpan = CInt(agPosSpan)
    End If
    agNetWorkPath = Trim(INIGetSettingString(apNetWorkDrive, "NETWORKPATH", CurDir & "\CONST.INI"))
    Call cSetYenMark(agNetWorkPath)
    agSevenZipPath = Trim(INIGetSettingString("SEVENZIP", "EXEPATH", CurDir & "\CONST.INI"))
    Call cSetYenMark(agSevenZipPath)

End Sub

Private Sub afPosPath(pPos As String)
'************************************************************************
'*  関数名　　: afPosPath()
'*  機能概要　: PATHの取得
'*  引数　　　: INIの項目名(ﾒｰｶｰ)
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: Rev 17.6.7 No.16_098 売上速報対応(TECPOS)(s-579) 新規作成 by 西野
'************************************************************************
Dim xPath As String             'INI取得用
Dim xPosErrPath As String       '再取込受信対象ﾌｫﾙﾀﾞ取得用
    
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
'*  更新履歴　: Rev 17.6.7 No.16_098 売上速報対応(TECPOS)(s-579) 新規作成 by 西野
'********************************************************************************
Dim xIdx As Integer

    xIdx = cGetArrayCount2(pError)
    ReDim Preserve pError(xIdx)
    pError(xIdx) = Replace(pMsg, "'", "")
    If pFunc <> "" Then
        Call csPutLog(pFunc, pMsg, "Err_" & agPosExeID)
    End If

End Sub

Public Sub asSetMailData(ByVal pKigyo As String, ByVal pEigyosyo As String, ByVal pMailAdd As String, pError() As String, ByVal pFlg As Integer)
'********************************************************************************
'*  関数名　　: asSetMailData
'*  機能概要　: ﾒｰﾙ送信用ﾃﾞｰﾀｾｯﾄ
'*  引数　　　: pKigyo As String      :  企業名称(IN)
'*  　　　　　: pEigyosyo As String   :  営業所名称(IN)
'*  　　　　　: pMailAdd As String    :  メールアドレス(IN)
'*  　　　　　: pError() As String    :  エラー配列(IN)
'*  　　　　　: pFlg As Integer       :  0:ASPIT送信 1:POSｾﾝﾀｰ送信(IN)
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: Rev 17.6.7 No.16_098 売上速報対応(TECPOS)(s-579) 新規作成 by 西野
'********************************************************************************
Dim xIdx As Long            'ｶｳﾝﾀ
Dim xCnt As Long            'ｴﾗｰ件数
Dim xTenpoCnt As Long
Dim xTitle As String
Dim xLmailPosExeID As String

    Select Case Left(LCase(agPosExeID), 6)
        Case "gap62s"
            xTitle = "ＴＥＣＰＯＳ(ＳＴ７０系)"
    End Select
    
    xCnt = cGetArrayCount2(pError)
    xTenpoCnt = cGetArrayCount(agstrTenpo)
    xLmailPosExeID = agPosExeID & "_" & App.ThreadID 'ﾌﾟﾛｸﾞﾗﾑID+ﾌﾟﾛｾｽID+ｽﾚｯﾄﾞNO
    
    If xCnt <> 0 Then
    'ASPIT異常　OR　POSｾﾝﾀｰ送信
        If pFlg = 0 Then
            ReDim Preserve apstrMail(6, xCnt + 4)
        Else
            ReDim Preserve apstrMail(6, xCnt + 1)
        End If
        For xIdx = 0 To UBound(apstrMail, 2)
            apstrMail(0, xIdx) = xLmailPosExeID     'ﾌﾟﾛｸﾞﾗﾑID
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
                    If agRunFileError Then
                        '処理中ファイル以外の異常終了（後で対応可）
                        apstrMail(6, xIdx) = "～" & xTitle & "速報データ更新_警告終了～"   'subject
                    Else
                        '処理中ファイル関連の異常終了（即時対応する）
                        apstrMail(6, xIdx) = "～" & xTitle & "速報データ更新_異常終了～"   'subject
                    End If
                Case 1
                    apstrMail(6, xIdx) = "速報データ更新処理で以下のエラーが発生しました"
                Case xCnt + 2
                    apstrMail(6, xIdx) = "処理開始時間：" & apstrStartTime
                Case xCnt + 3
                    apstrMail(6, xIdx) = "処理終了時間：" & apstrEndTime
                Case xCnt + 4
                    apstrMail(3, xIdx) = 99999
                    apstrMail(6, xIdx) = "速報データ更新処理は､上記エラーの為失敗しました"
                Case Else
                    apstrMail(6, xIdx) = pError(xIdx - 2)
                End Select
            Else
            'POSｾﾝﾀｰ送信
                Select Case xIdx
                Case 0
                    If Not (agFmtError) Then
                        apstrMail(6, xIdx) = "～ＰＯＳデータ更新_警告終了～"   'subject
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
        Call csLMailSet(apstrMail())
    Else
    'ASPIT正常
        If pFlg = 0 Then
            ReDim Preserve apstrMail(6, 3)
            For xIdx = 0 To 3
                apstrMail(0, xIdx) = xLmailPosExeID     'ﾌﾟﾛｸﾞﾗﾑID
                apstrMail(1, xIdx) = pMailAdd           'ﾒｰﾙｱﾄﾞﾚｽ
                apstrMail(2, xIdx) = ""                 'ﾌｧｲﾙ名
                apstrMail(3, xIdx) = xIdx               '行番号
                apstrMail(4, xIdx) = pKigyo             '企業名
                apstrMail(5, xIdx) = pEigyosyo          '営業所名
                
                'ﾒｯｾｰｼﾞ
                Select Case xIdx
                Case 0
                    apstrMail(6, xIdx) = "～" & xTitle & "速報データ更新_結果報告～"   'subject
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
                For xIdx = 0 To xTenpoCnt
                    apstrMail(0, xIdx + 4) = xLmailPosExeID   'ﾌﾟﾛｸﾞﾗﾑID
                    apstrMail(1, xIdx + 4) = pMailAdd         'ﾒｰﾙｱﾄﾞﾚｽ
                    apstrMail(2, xIdx + 4) = ""               'ﾌｧｲﾙ名
                    apstrMail(4, xIdx + 4) = pKigyo           '企業名
                    apstrMail(5, xIdx + 4) = pEigyosyo        '営業所名
                    If xIdx = xTenpoCnt Then
                        apstrMail(3, xIdx + 4) = 99999        '行番号
                        apstrMail(6, xIdx + 4) = "処理店舗数 = " & xTenpoCnt & "件"
                    Else
                        apstrMail(3, xIdx + 4) = xIdx + 4     '行番号
                        apstrMail(6, xIdx + 4) = "(企業名)" & agstrTenpo(0, xIdx) & ":" & agstrTenpo(1, xIdx) & _
                                                 " (店舗名)" & agstrTenpo(2, xIdx) & ":" & agstrTenpo(3, xIdx) & _
                                                 " (売上日)" & agstrTenpo(4, xIdx) & "＊＊速報＊＊"
                    End If
                Next
            End If
            Call csLMailSet(apstrMail())
        End If
    End If
    
End Sub

Private Sub asEndProcess(vstrOriginFileName As String, vstrFunc As String, vblnAbort As Boolean, Optional vstrFileName As String = "")
'************************************************************************
'*  関数名      : Sub asEndProcess()
'*  機能概要    : ファイル解凍後の終了処理(ファイル削除、ログ出力)
'*  引数        : vstrOriginFileName As String   : 処理対象ﾌｧｲﾙ名(※TXT、zip)(IN)
'*  　　        : vstrFunc As String             : 処理関数名(IN)
'*  　　        : vblnAbort As Boolean           : 終了ｽﾃｰﾀｽ(True：正常終了/False：異常終了)(IN)
'*  　　        : vstrFileName As String         : 実際に処理したﾌｧｲﾙ名(※lzh、zip)(IN)
'*  備考        :
'*  更新履歴    : Rev 17.6.7 No.16_098 売上速報対応(TECPOS)(s-579) 新規作成 by 西野
'************************************************************************
On Error GoTo Error_Proc

    '削除漏れが有る場合を考慮して念のためCSVを削除
    Do While Dir(agPosDataPath & "*.CSV") <> ""
        Kill agPosDataPath & "*.CSV"
    Loop
    If vstrFileName <> "" Then
        Kill agPosDataPath & vstrFileName
    End If
    
    If Dir(agPosDataPath & "*.inf") <> "" Then
        'Zipﾌｧｲﾙを処理する際にできる"FswFtp.inf"というﾌｧｲﾙを削除
        Kill agPosDataPath & "*.inf"
    End If
         
    If vblnAbort = False Then
        Call csPutLog(vstrFunc, vstrOriginFileName & "：警告終了", agPosExeID, CInt(agLogFlg))
        If agstrDBError <> "" Then
            'ﾒｰﾙ設定
            Call csErrorSet(agstrDBError, agDatError(), vstrFunc)
        End If
        '終了のファイル名をﾒｰﾙ送信
        agstrDBError = vstrOriginFileName & "：警告終了"
        'ﾒｰﾙ設定
        Call csErrorSet(agstrDBError, agDatError(), vstrFunc)
    Else
        Call csPutLog(vstrFunc, vstrOriginFileName & "：正常終了", agPosExeID, CInt(agLogFlg))
        Call csErrorSet(vstrOriginFileName & "：正常終了", agDatError())          'POS集信ｾﾝﾀｰﾒｰﾙ設定
    End If
    
    Exit Sub

'☆☆☆　異常処理  ☆☆☆
Error_Proc:
    Call csErrorSet(Err.Number & ":" & Err.Description, agSysError(), "asEndProcess")    'ASPITﾒｰﾙ設定
    On Error GoTo 0 'ｴﾗｰを初期化
End Sub

Public Function afDelete_ZWk()
'************************************************************************
'*  関数名　　: afDelete_ZWk
'*  機能概要　: Z系の削除
'*  引数　　　:
'*  戻り値　　: True：正常終了/False：異常終了
'*  備考　　　:
'*  更新履歴　: Rev 17.6.7 No.16_098 売上速報対応(TECPOS)(s-579) 新規作成 by 西野
'************************************************************************
On Error GoTo Error_Proc
    Dim dbSQLWhere As String

    afDelete_ZWk = False

    dbSQLWhere = ""
    dbSQLWhere = dbSQLWhere & " WHERE 作成日時   =" & aptypeParam.strSakuseiDate
    dbSQLWhere = dbSQLWhere & "   AND SESSIONID  =" & aptypeParam.strSessionId
    dbSQLWhere = dbSQLWhere & "   AND サーバー名 =" & aptypeParam.strServerName
    
    dbSQL = "DELETE Z_速報_TEC取引別精算" & dbSQLWhere
    adoConn.Execute dbSQL
    dbSQL = "DELETE Z_速報_TEC合計ﾄﾗﾝｻﾞｸｼｮﾝ" & dbSQLWhere
    adoConn.Execute dbSQL
    dbSQL = "DELETE Z_速報_TEC時間別ﾒﾆｭｰ精算" & dbSQLWhere
    adoConn.Execute dbSQL
    dbSQL = "DELETE Z_速報_TECﾒﾆｭｰ別精算" & dbSQLWhere
    adoConn.Execute dbSQL
    dbSQL = "DELETE Z_速報_TEC時間別精算" & dbSQLWhere
    adoConn.Execute dbSQL
    dbSQL = "DELETE Z_速報_TEC時間別会計精算" & dbSQLWhere
    adoConn.Execute dbSQL
    
    afDelete_ZWk = True

Exit Function
Error_Proc:
    agstrDBError = Replace(Err.Description, "'", "")
    Call csErrorSet(agstrDBError, agSysError(), "afDelete_ZWk")    'ASPITﾒｰﾙ設定
    On Error GoTo 0                                                'ｴﾗｰを初期化
End Function

Public Sub asSetBkupFile()
'************************************************************************
'*  関数名　　: asSetBkupFile
'*  機能概要　: ファイルをバックアップへ移動
'*  引数　　　:
'*  戻り値　　: True：正常終了/False：異常終了
'*  備考　　　:
'*  更新履歴　: Rev 17.6.7 No.16_098 売上速報対応(TECPOS)(s-579) 新規作成 by 西野
'************************************************************************
On Error GoTo Error_Proc
    Dim xFso As FileSystemObject
    Set xFso = New FileSystemObject
    Dim xCompALLFile As String
    Dim xFileSearchStr As String    'ﾌｧｲﾙ検索文字列(agPosDataPath & "*.TXT")またはﾌｧｲﾙ名("○○.TXT")
    
    xFileSearchStr = "*.TXT"
    
    'バックアップフォルダが存在しない場合は作成
    If Dir(agPosDataBkupPath, vbDirectory) = "" Then
        MkDir agPosDataBkupPath
    End If

    'ファイルをバックアップフォルダへ移動
    xCompALLFile = Dir(agPosDataPath & xFileSearchStr)
    Do While xCompALLFile <> ""
        If xCompALLFile <> CON_RUNFILENAME Then
            Call xFso.CopyFile(agPosDataPath & xCompALLFile, agPosDataBkupPath & xCompALLFile, True)
            Kill agPosDataPath & xCompALLFile
            Call csPutLog("asSetBkupFile", "ファイルをバックアップフォルダへ移動【" & xCompALLFile & "】", agPosExeID, CInt(agLogFlg))
        End If
        '次の要素を取得
        xCompALLFile = Dir
    Loop
    Set xFso = Nothing

Exit Sub
Error_Proc:
    Set xFso = Nothing
    agstrDBError = "ファイルのバックアップに失敗：" & xCompALLFile
    Call csPutLog("asSetBkupFile", agstrDBError, agPosExeID, agLogFlg)
    Call csErrorSet(agstrDBError, agSysError(), "asSetBkupFile")      'ASPITﾒｰﾙ設定
    On Error GoTo 0                                                   'ｴﾗｰを初期化
End Sub

Public Function afThawSevenZip(ByVal pTargetFilePath As String, _
                         ByVal pDestinarionFilePath As String, _
                         Optional ByVal pGmn_hwnd As Long) As Boolean
'************************************************************************
'*  関数名      : Function afThawSevenZip()
'*  機能概要    : 対象ファイルを指定のフォルダに解凍する
'*  引数        : ByVal pTargetFilePath        : 処理対象ファイルのパス(IN)
'*  　　        : ByVal pDestinarionFilePath   : 解凍先パス(IN)
'*  　　        : ByVal pGmn_hwnd              : 画面ハンドル（画面有り時のみ指定）(IN)
'*  備考        : UNLHA.dllが複数プロセス起動に対応していないためlzhの解凍に7zipを利用
'*  更新履歴    : Rev 17.6.7 No.16_098 売上速報対応(TECPOS)(s-579) cZIPを元に新規作成 by 西野
'************************************************************************
    Dim oWShell As Object
    Set oWShell = CreateObject("WScript.Shell")
    Dim xRet As String * 255            '実行結果ログ
    Dim xSendStr As String              '7-Zipに渡すコマンド
    Dim xRetCd As Long                  '戻り値

    On Error GoTo Error_Proc
    
    afThawSevenZip = False
        
    '【e】 フォルダ構成を保存せずに解凍（出力先ディレクトリ直下に全ファイルを展開）
    '【-y】強制的に処理を続行（Yes/Noを入力する箇所で全てYesを選ぶ）
    '【-o】出力先を指定
    '【-ir!】取り出したいファイル名を指定（TXTファイルによってはフォルダができることがあるのでcsvファイルのみ取り出す）
    xSendStr = "e -y -o" & _
               Trim$(pDestinarionFilePath) & " -ir!*.csv " & _
               Trim$(pTargetFilePath)
    
    '-------------------
    ' 7z実行
    '-------------------
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afThawSevenZip", "7zipで解凍【" & pTargetFilePath & "】", agPosExeID, CInt(agLogFlg))

    xRetCd = oWShell.Run(agSevenZipPath & "7z.exe " & xSendStr, 1, True)
    '-------------------
    ' 戻り値確認
    '-------------------
    If xRetCd <> 0 Then
        GoTo Error_Proc
    End If
    Set oWShell = Nothing
        
    'MsgBox ("解凍完了。ファイルを入れ替えてください！")
 
    afThawSevenZip = True
    
    Exit Function

Error_Proc:
    agstrDBError = "ファイルの解凍に失敗：" & pTargetFilePath
    Call csPutLog("afThawSevenZip", agstrDBError, agPosExeID, agLogFlg)
    Call csErrorSet(agstrDBError, agSysError(), "asSetBkupFile")      'ASPITﾒｰﾙ設定
    On Error GoTo 0                                                   'ｴﾗｰを初期化
End Function
