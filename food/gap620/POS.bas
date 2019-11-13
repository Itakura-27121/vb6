Attribute VB_Name = "mPOS"
'************************************************************************
'*  ファイル名　  : POS.bas
'*  版数　　　　　: 001
'*  機能概要　　　: POSデータ更新(TEC ST-70/ST-700用)
'*  備考　　　　　: ***.basの切替によりPOSのﾃﾞｰﾀ取り込みが可能
'*  更新履歴　　　: 2006/05/12 Rev 6.5.12 新規作成 by 安倍
'*                : 2006/06/15 Rev 6.5.15 ストアドのリトライ処理の不具合修正 by 安倍
'*  更新履歴    　: 2013/03/18 Rev 13.3.18 解凍エラー時の処理を追加 by 福岡
'*              　: 2013/03/21 Rev 13.3.21 店内飲食/持ち帰りデータの取込み処理追加（虎Corp.対応） by 福岡
'*              　: Rev 13.9.2 虎コーポレーション要望対応　by 土井
'*                : Rev 16.2.9   No.15_060 取消項目追加及びレシート取消情報内訳機能(#182) by 藤本
'*                : Rev 16.3.25  [No.16_002] 日本ｼｽﾃﾑﾌﾟﾛｼﾞｪｸﾄPOS対応 by 江崎
'*                : Rev 16.9.29  [No.16_012] POS取込エラー時対応改善 by 江崎
'*                : Rev 16.12.21 [No.16_063] TECPOSでメニュー設定区分正常化対応 by 江崎
'*                : Rev 17.3.15  [No.16_083] TECPOS 客層別売上集信対応 by 江崎
'*                : Rev 17.11.20  No.17_067  TEC_POS　サーバ優先時の仕様変更(s-721) by 西野
'*                : Rev 18.8.21  No.18_034 売上データダウンロード項目追加の件②(s-853) by 松尾
'************************************************************************

Option Explicit

'◆◆◆　ＡＰＩ関数　◆◆◆
'「待ち」を入れるためのAPI
Private Declare Sub Sleep Lib "Kernel32" (ByVal DWMILLISECONDS As Long)

'◆◆◆　変数・定数定義　◆◆◆
Public agPosDataPath As String          'POSﾃﾞｰﾀ受信ﾊﾟｽ
Public agPosDataBkupPath As String      'POSﾃﾞｰﾀﾊﾞｯｸｱｯﾌﾟﾊﾟｽ
Public agPosExeID As String             'EXEID
Public agPosCenterNm As String          'POS集信ｾﾝﾀｰ名
Public agstrDBError As String           'ﾊﾞｯﾁ管理ﾌｧｲﾙ用MSG
Public agFmtError As Boolean            'ﾃﾞｰﾀのﾌｫｰﾏｯﾄｴﾗｰﾌﾗｸﾞ
Private apstrStartTime As String        'ﾊﾞｯﾁ開始時間
Private apstrEndTime As String          'ﾊﾞｯﾁ終了時間
Private apstrAspitMail As String        'ASPITﾒｰﾙｱﾄﾞﾚｽ
Private apstrPosMail As String          'POS集信ｾﾝﾀｰﾒｰﾙｱﾄﾞﾚｽ

Private apstrMail() As String           'ﾒｰﾙ送信用
Public agSysError() As String           'Systemｴﾗｰﾒｯｾｰｼﾞ用
Public agDatError() As String           'Dataｴﾗｰﾒｯｾｰｼﾞ用
Public agstrTenpo() As String           '処理済店舗格納配列
Public agSysAspitEnd() As String        'TECコンタクトセンターに送信しない場合の終了メッセージ格納用

Public agstrKey() As String             'AK_登録キーテーブル
Public aglngKey As Long                 'AK_登録キー登録件数

Public agintSpan As Integer             '売上反映期間

Public agLogFlg As String               'ﾛｸﾞ吐出しﾌﾗｸﾞ(INIより取得)

Public agstrKobetuArray() As String         '個別企業取込用配列
Public agstrKobetuKigyo As String           '個別企業取込用企業CD
Public agstrReImportPosArray() As String    'L_POS取込再指示Fで取得した再取込対象ﾌｧｲﾙ

Private Const CON_TRY_CNT  As Integer = 2    'リトライ回数
Public Const CON_POS_KIND_14  As Integer = 14    'POS種別14

Private Const CON_MAKE_POSDATA_SUCCESS = 0      '正常終了
Private Const CON_MAKE_POSDATA_ABORT = 1        'アボート
Private Const CON_MAKE_POSDATA_ERROR = 2        'エラー

Public agReImportPath As String                        '再取込指示受信ﾊﾟｽ
Public agReImportBkupPath As String                    '再取込指示受信ﾊﾞｯｸｱｯﾌﾟﾊﾟｽ
Public agstrFileNameArray() As String                  '処理対象ﾌｧｲﾙ名
Public agstrFileNameCount As Long                      '処理対象ﾌｧｲﾙｶｳﾝﾄ
Public agReImportKigyoCd As Long                       '再取込指示企業CD
Public agReImportTenpoCd As Integer                    '再取込指示店舗CD

'--- L_POS取込再指示F登録内容保持 ---
Public agstrPosImportInfo_PosKind As Integer           'POS種別
Public agstrPosImportInfo_ImportDate As String         '取込処理日時
Public agstrPosImportInfo_UriageDate As String         '売上日
Public agstrPosImportInfo_FileName As String           'ﾌｧｲﾙ名
Public agstrPosImportInfo_FilePass As String           'ﾌｧｲﾙﾊﾟｽ
Public agstrPosImportInfo_ErrString As String          'ｴﾗｰ内容
Public agstrPosImportInfo_KigyoCd As Long              '取込企業CD
Public agstrPosImportInfo_TenpoCd As Long              '取込店舗CD

'--- 再取込対象ﾌｧｲﾙ格納先ﾌｫﾙﾀﾞ ---
Private Const CON_REIMPORT_FOLDER  As String = "gap620"

Public Sub cPosMain(pPos As String)
'************************************************************************
'*  関数名　　: cPosMain()
'*  機能概要　: POSﾒｲﾝ処理
'*  引数　　　: pPos：POSﾒｰｶｰ(INIの項目名称)
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2006/05/12 Rev 6.5.12 新規作成 by 安倍
'*  更新履歴　: 2013/03/18 Rev 13.3.18 解凍エラー時の処理を追加 by 福岡
'*            : Rev 16.3.25 [No.16_002] 日本ｼｽﾃﾑﾌﾟﾛｼﾞｪｸﾄPOS対応 by 江崎
'*            : Rev 16.9.29 [No.16_012] POS取込エラー時対応改善 by 江崎
'************************************************************************
Dim xSpan As String

    If agLogFlg = "" Then agLogFlg = "0"

'★★★★★★★★★★★★★★★★★★★★★★★★★★テスト用
    'pPos = "TECPOS3"
'★★★★★★★★★★★★★★★★★★★★★★★★★★テスト用
    
    'POS情報取得
    Call afPosIniGet(pPos)

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("cPosMain", "処理開始", agPosExeID, CInt(agLogFlg))

    apstrStartTime = Format(Now, "yyyy/mm/dd hh:nn:ss")     '開始時間
    agstrPosImportInfo_ImportDate = apstrStartTime          'L_POS取込再指示F登録用
    agstrPosImportInfo_PosKind = 0                          'POS種別(メインの場合は、0固定)
    
    xSpan = Trim(INIGetSettingString(pPos, "SPAN", CurDir & "\CONST.INI"))
    If xSpan = "" Then
        agintSpan = 7           '未設定時は７日間
    Else
        agintSpan = CInt(xSpan)
    End If
    
    '受信ﾊﾟｽ設定
    agReImportPath = Trim(INIGetSettingString("POSERR", "PATH", CurDir & "\CONST.INI"))
    agReImportPath = agReImportPath & CON_REIMPORT_FOLDER & "\"
    agstrPosImportInfo_FilePass = agReImportPath
    'ﾊﾞｯｸｱｯﾌﾟﾊﾟｽ設定
    agReImportBkupPath = agReImportPath & "bkup\"
    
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
        Call afLhaKaitou
    End If

    ' WAorWAK系テーブルからAorAKテーブルへDB登録実行
    If Not (afWkToDB(agPosExeID)) Then
        Call csErrorSet(agstrDBError, agSysError(), "cPosMain")     'ASPITﾒｰﾙ設定
    End If
        
'☆☆☆　終了処理  ☆☆☆
EXIT_PROC:

    apstrEndTime = Format(Now, "yyyy/mm/dd hh:nn:ss")       '終了時間
    
    'POSﾃﾞｰﾀ集信ｾﾝﾀｰへﾒｰﾙ送信(POS種別=0が対象のため、全てPOSﾃﾞｰﾀ集信ｾﾝﾀｰへﾒｰﾙ送信)
    Erase apstrMail
    Call asSetMailData(agPosCenterNm, "", apstrPosMail, agDatError(), 1, agSysAspitEnd)
    Erase agDatError

    agFmtError = True   '初期化(ﾃﾞｰﾀ不備ﾌﾗｸﾞ)
    'ASPITへﾒｰﾙ送信
    Erase apstrMail
    Call asSetMailData("", "", apstrAspitMail, agSysError(), 0, agSysAspitEnd)
' Add -S- Rev 13.3.18
    Erase agSysError
' Add -E- Rev 13.3.18
    Erase agSysAspitEnd
    Call csInsBatchLog(agPosExeID, apstrStartTime, apstrEndTime, agstrDBError)
    
    'ＤＢ接続解除
    Call cfCloseDatabase
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("cPosMain", "処理終了", agPosExeID, CInt(agLogFlg))
End Sub

Private Function afLhaKaitou(Optional vPosShoriFlg As Boolean = False, Optional vFileName As String = "") As Boolean
'************************************************************************
'*  関数名　　: afLhaKaitou()
'*  機能概要　: Lhaの解凍
'*  引数　　　: Optional vPosShoriFlg As Boolean = False(IN):Trueの場合、リネーム処理を行う
'*  　　　　　: Optional vFileName As String = ""(IN):処理対象ﾌｧｲﾙ名
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2006/05/12 Rev 6.5.12 新規作成 by 安倍
'*  更新履歴　: 2013/03/18 Rev 13.3.18 解凍エラー時の処理を追加 by 福岡
'*            : 2016/02/09 Rev 16.2.9  No.15_060 取消項目追加及びレシート取消情報内訳機能(#182) by 藤本
'*  　　　　　: 2016/03/25 Rev 16.3.25 [No.16_002] 日本ｼｽﾃﾑﾌﾟﾛｼﾞｪｸﾄPOS対応 by 江崎
'*            : 2016/09/29 Rev 16.9.29 [No.16_012] POS取込エラー時対応改善  by 江崎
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

    Dim xTecSt70_FileName As String         '変換ﾌｧｲﾙ(.lzh・複数lzh用)

    Dim xStatus As Integer          'ステータス
    Dim xReImpPosAbort As Boolean   'L_POS再取込指示F更新用ステータス(再取込の場合、1つのファイルが対象となる)
    Dim xWkLhaNm As String          'ファイル名格納用

    On Error GoTo Error_Proc

    afLhaKaitou = False

    'ログ用に企業、店舗文字列を作成(メイン処理はCSV内の企業店舗のため、まだ決定していない)
    xstrLogString = ""
    Select Case agintDatSyoriFlg
    Case P_CON_FLG_KOBETU
        '個別企業取込
        xstrLogString = "【企業CD：" & agstrKobetuKigyo & "】"
    Case P_CON_FLG_REIMPORT
        '再取込
        If Not (agReImportKigyoCd = 0 Or agReImportTenpoCd = 0) Then
            xstrLogString = "【企業CD：" & agReImportKigyoCd & " 店舗CD：" & agReImportTenpoCd & "】"
        End If
    End Select
    
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afLhaKaitou", "Lhaの解凍処理開始" & xstrLogString, agPosExeID, CInt(agLogFlg))
    Call csPutLog("afLhaKaitou", "処理ﾌｧｲﾙﾊﾟｽ【" & agPosDataPath & "】", agPosExeID, CInt(agLogFlg))
    
    xAbort = True
    xReImpPosAbort = True
    
    Erase agstrFileNameArray
    agstrFileNameCount = 0
    
    'ﾌｧｲﾙ名が指定してある場合、処理は1ﾌｧｲﾙのみ
    If vFileName <> "" Then
        xFileSearchStr = vFileName
    Else
        xFileSearchStr = "*.TXT"
    End If
    
    'フォルダ内のファイルをすべて取得
    xCompALLFile = Dir(agPosDataPath & xFileSearchStr)
    xIndex = 0
    Erase xarrCompALLFile
    Do While xCompALLFile <> ""
        '速報データは処理を行わない
        If Right(xCompALLFile, 12) <> "PFRX8300.TXT" Then
            ReDim Preserve xarrCompALLFile(xIndex)
            xarrCompALLFile(xIndex) = xCompALLFile
            xIndex = xIndex + 1
        End If
        '次の要素を取得
        xCompALLFile = Dir
    Loop
    xCompALLFileCount = xIndex
    
    'Lhaﾌｧｲﾙの数だけ繰り返す(拡張子は ".TXT")
    '解凍方法変更　by 山村
    If xCompALLFileCount > 0 Then
        For xIndex = 0 To UBound(xarrCompALLFile)
            xLhaNm = Dir(agPosDataPath & xarrCompALLFile(xIndex))
            'Debug.Print xLhaNm
            
            'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
            Call csPutLog("afLhaKaitou", "処理ﾌｧｲﾙ【" & agPosDataPath & xLhaNm & "】", agPosExeID, CInt(agLogFlg))
            'FTP送信済みﾁｪｯｸ
            If reName(agPosDataPath & xLhaNm) Then
                If vPosShoriFlg = True Then
                    '処理対象ﾌｧｲﾙ名を変数に格納(ｴﾗｰ時のﾏｯﾁﾝｸﾞ用)
                    ReDim Preserve agstrFileNameArray(1, agstrFileNameCount) As String
                    agstrFileNameArray(0, agstrFileNameCount) = xLhaNm
            
                    If agintDatSyoriFlg <> P_CON_FLG_REIMPORT Then
                        'バックアップフォルダが無い場合は作成
                        If Dir(agPosDataBkupPath, vbDirectory) = "" Then
                            MkDir agPosDataBkupPath
                        End If
                        FileCopy agPosDataPath & xLhaNm, agPosDataBkupPath & xLhaNm
                        'ファイルの拡張子を『.lzh』に変更(Rev 16.3.25)
                        Name agPosDataPath & xLhaNm As agPosDataPath & Left(xLhaNm, Len(xLhaNm) - 4) & ".lzh"
                    Else
                        '『.lzh』ファイルをコピーして作成
                        FileCopy agPosDataPath & xLhaNm, agPosDataPath & Left(xLhaNm, Len(xLhaNm) - 4) & ".lzh"
                    End If
                    
                    '処理対象ﾌｧｲﾙ名を格納
                    agstrFileNameArray(1, agstrFileNameCount) = Left(xLhaNm, Len(xLhaNm) - 4) & ".lzh"
                    
                    '解凍したﾌｧｲﾙｶｳﾝﾄを取得
                    agstrFileNameCount = agstrFileNameCount + 1
                Else
                    If cfTecSt70File(agPosDataPath, xLhaNm) Then
                        '再取込の場合はバックアップフォルダにコピーしない
                        If agintDatSyoriFlg <> P_CON_FLG_REIMPORT Then
                            'バックアップフォルダが無い場合は作成
                            If Dir(agPosDataBkupPath, vbDirectory) = "" Then
                                MkDir agPosDataBkupPath
                            End If
                            FileCopy agPosDataPath & xLhaNm, agPosDataBkupPath & xLhaNm
                            Kill agPosDataPath & xLhaNm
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
            End If
        
        Next
    End If
    
    'Lhaﾌｧｲﾙの数だけ繰り返す(拡張子は ".lzh")
    If agstrFileNameCount > 0 Then
    'Do While Dir(agPosDataPath & "*.lzh") <> ""
    
        For xIndex = 0 To UBound(agstrFileNameArray, 2)
            aglngKey = 0
            xAbort = True
            Erase agstrKey
    
            'Lhaﾌｧｲﾙ名称取得
            'xLhaNm = Dir(agPosDataPath & "*.lzh")
            xLhaNm = agstrFileNameArray(1, xIndex)
            agstrDBError = "正常終了"
            
            '解凍する前のﾌｧｲﾙ名を取得
            xOriginFileName = agstrFileNameArray(0, xIndex)
            
            'ﾛｸﾞ出力 (基本的にはﾃﾞﾊﾞｯｸﾞ用)
            Call csPutLog("afLhaKaitou", "Lha解凍【" & xLhaNm & "】", agPosExeID, CInt(agLogFlg))
    
            'Lha解凍
            If cThawingAll(agPosDataPath & xLhaNm, agPosDataPath) = False Then
                xAbort = False
                xReImpPosAbort = False
                GoTo BackUp_Proc
            End If
    
            'ztotal.csvが存在しない場合、処理を抜ける
            If Dir(agPosDataPath & "ztotal.csv") = "" Then
                GoTo BackUp_Proc
            End If
    
            '-------------------------
            ' ファイル更新
            '-------------------------
            'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
            Call csPutLog("afLhaKaitou", "処理ﾌｧｲﾙ【" & xOriginFileName & "】", agPosExeID, CInt(agLogFlg))
            
            xStatus = 0
            Select Case afMakePosData(xOriginFileName)
            Case CON_MAKE_POSDATA_SUCCESS
                '成功
                xStatus = 100
            Case CON_MAKE_POSDATA_ABORT
                '失敗(ﾌｧｲﾙ処理・Z系登録)
                xAbort = False
                xReImpPosAbort = False
                If agstrDBError = "正常終了" Then
                    agstrDBError = ""
                End If
            Case CON_MAKE_POSDATA_ERROR
                '失敗(W系登録)
                If agstrDBError = "正常終了" Then
                    agstrDBError = ""
                End If
            End Select
    
BackUp_Proc:
            'ﾛｸﾞ出力、ﾌｧｲﾙ削除
            Call asEndProcess(xOriginFileName, "afLhaKaitou", xAbort, xLhaNm)
           
            'POS取込結果F(L_POS取込結果F)へ登録
            Call asInsPosResult(xStatus)
           
        Next xIndex
    'Loop
    End If

    '再取込・エラーが存在する場合はエラーとして関数を返す(再取込指示Fの更新ステータスをエラーとするため)
    If Not (agintDatSyoriFlg = P_CON_FLG_REIMPORT And xReImpPosAbort = False) Then
        afLhaKaitou = True
    End If

Exit Function

'☆☆☆　異常処理  ☆☆☆
Error_Proc:
    If agstrDBError = "" Or agstrDBError = "正常終了" Then
        agstrDBError = Err.Description
    End If
    'ファイルバックアップ、削除処理へ
    xAbort = False
    xReImpPosAbort = False
    Call asEndProcess(xOriginFileName, "afLhaKaitou", xAbort, xLhaNm)
End Function


Private Function afGetInfo() As Boolean
'************************************************************************
'*  関数名　　: afGetInfo()
'*  機能概要　: 必要情報の取得
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2006/05/12 Rev 6.5.12 新規作成 by 安倍
'************************************************************************
Dim xResult As Integer      '検索結果
Dim xTempArray() As String  '検索結果格納配列

    afGetInfo = False

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afGetInfo", "ｺﾝﾄﾛｰﾙﾏｽﾀ取得", agPosExeID, CInt(agLogFlg))

    dbSQL = "SELECT POSﾃﾞｰﾀ受信ﾊﾟｽ,ASP担当ﾒｰﾙｱﾄﾞﾚｽ FROM M_ｺﾝﾄﾛｰﾙ WHERE ID = 1"
    xResult = cDaoSel2Mem(dbSQL, xTempArray())      'ﾃﾞｰﾀ取得（戻り値ｾｯﾄ）
    Select Case xResult
    Case SQL_SUCCESS
        If xTempArray(0, 0) = "" Or IsNull(xTempArray(0, 0)) Then
            Call csErrorSet("ＰＯＳの受信パスが設定されていません", agSysError(), "afGetInfo")  'ASPITﾒｰﾙ設定
            Exit Function
        End If
        agPosDataPath = xTempArray(0, 0)      'POSﾃﾞｰﾀ受信ﾊﾟｽ
        apstrAspitMail = xTempArray(1, 0)     'ASPITﾒｰﾙｱﾄﾞﾚｽ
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
'*  更新履歴　: 2006/05/12 Rev 6.5.12 新規作成 by 安倍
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
'*  更新履歴　: 2006/05/12 Rev 6.5.12 新規作成 by 安倍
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
'*  更新履歴　: 2006/05/12 Rev 6.5.12 新規作成 by 安倍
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
'*  更新履歴　: 2006/05/12 Rev 6.5.12 新規作成 by 安倍
'*          　: 2013/03/21 Rev 13.3.21 店内飲食/持ち帰りデータの取込み処理追加（虎Corp.対応） by 福岡
'*            : 2016/12/21 Rev 16.12.21 [No.16_063] TECPOSでメニュー設定区分正常化対応 by 江崎
'*            : Rev 17.11.20  No.17_067  TEC_POS　サーバ優先時の仕様変更(s-721) by 西野
'************************************************************************
    Dim xSql As String          'SQL
    Dim xIdx As Integer         'ｶｳﾝﾀ
    Dim xResult As Integer      '検索結果
    Dim xTempData() As String   '検索結果格納配列
    Dim xError As Integer       'Err
    Dim xReTryIdx As Integer    'リトライカウンタ
    Dim xReTryCnt As Integer    'リトライ回数
    Dim xRow As Integer         '処理店舗件数
    Dim xKbn As Integer         'ﾒﾆｭｰ付与区分
    Dim xTemp As Variant
    Dim xTempUriageData() As String     '売上ﾃﾞｰﾀ取込管理取得格納配列
    Dim xPosKind As Integer     'POS種別
On Error GoTo Error_Proc:

    afWkToDB = False

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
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
    '日別売上
    'xSql = "SELECT WA_POS日別売上F.企業CD,WA_POS日別売上F.店舗CD,売上日,企業略称,店舗名称,'済',ﾒﾆｭｰ設定区分 "
    xSql = "SELECT WA_POS日別売上F.企業CD,WA_POS日別売上F.店舗CD,売上日,企業略称,店舗名称,'済' "
    xSql = xSql & "FROM WA_POS日別売上F LEFT JOIN M_企業 "
    xSql = xSql & "  ON WA_POS日別売上F.企業CD = M_企業.企業CD "
    'xSql = xSql & "LEFT JOIN M_企業修正 "
    'xSql = xSql & "  ON WA_POS日別売上F.企業CD = M_企業修正.企業CD "
    xSql = xSql & "LEFT JOIN M_店舗 "
    xSql = xSql & "  ON WA_POS日別売上F.企業CD = M_店舗.企業CD "
    xSql = xSql & " AND WA_POS日別売上F.店舗CD = M_店舗.店舗CD "
    xSql = xSql & " WHERE WA_POS日別売上F.ﾕｰｻﾞID = '" & pKbn & "' "
    xSql = xSql & "UNION "
    'xSql = xSql & "SELECT WAK_POS日別売上F.企業CD,WAK_POS日別売上F.店舗CD,売上日,企業略称,店舗名称,'保留',ﾒﾆｭｰ設定区分 "
    xSql = xSql & "SELECT WAK_POS日別売上F.企業CD,WAK_POS日別売上F.店舗CD,売上日,企業略称,店舗名称,'保留' "
    xSql = xSql & "FROM WAK_POS日別売上F LEFT JOIN M_企業 "
    xSql = xSql & "  ON WAK_POS日別売上F.企業CD = M_企業.企業CD "
    'xSql = xSql & "LEFT JOIN M_企業修正 "
    'xSql = xSql & "  ON WAK_POS日別売上F.企業CD = M_企業修正.企業CD "
    xSql = xSql & "LEFT JOIN M_店舗 "
    xSql = xSql & "  ON WAK_POS日別売上F.企業CD = M_店舗.企業CD "
    xSql = xSql & " AND WAK_POS日別売上F.店舗CD = M_店舗.店舗CD "
    xSql = xSql & " WHERE WAK_POS日別売上F.ﾕｰｻﾞID = '" & pKbn & "' "
' Del -S- Rev 13.3.21
'    '日別ﾒﾆｭｰ
'    xSql = xSql & "UNION "
'    xSql = xSql & "SELECT WA_POS日別ﾒﾆｭｰF.企業CD,WA_POS日別ﾒﾆｭｰF.店舗CD,売上日,企業略称,店舗名称,'済',ﾒﾆｭｰ設定区分 "
'    xSql = xSql & "FROM WA_POS日別ﾒﾆｭｰF LEFT JOIN M_企業 "
'    xSql = xSql & "  ON WA_POS日別ﾒﾆｭｰF.企業CD = M_企業.企業CD "
'    xSql = xSql & "LEFT JOIN M_企業修正 "
'    xSql = xSql & "  ON WA_POS日別ﾒﾆｭｰF.企業CD = M_企業修正.企業CD "
'    xSql = xSql & "LEFT JOIN M_店舗 "
'    xSql = xSql & "  ON WA_POS日別ﾒﾆｭｰF.企業CD = M_店舗.企業CD "
'    xSql = xSql & " AND WA_POS日別ﾒﾆｭｰF.店舗CD = M_店舗.店舗CD "
'    xSql = xSql & " WHERE WA_POS日別ﾒﾆｭｰF.ﾕｰｻﾞID = '" & pKbn & "' "
'    '日別時間売上
'    xSql = xSql & "UNION "
'    xSql = xSql & "SELECT WA_POS日別時間売上F.企業CD,WA_POS日別時間売上F.店舗CD,売上日,企業略称,店舗名称,'済',ﾒﾆｭｰ設定区分 "
'    xSql = xSql & "FROM WA_POS日別時間売上F LEFT JOIN M_企業 "
'    xSql = xSql & "  ON WA_POS日別時間売上F.企業CD = M_企業.企業CD "
'    xSql = xSql & "LEFT JOIN M_企業修正 "
'    xSql = xSql & "  ON WA_POS日別時間売上F.企業CD = M_企業修正.企業CD "
'    xSql = xSql & "LEFT JOIN M_店舗 "
'    xSql = xSql & "  ON WA_POS日別時間売上F.企業CD = M_店舗.企業CD "
'    xSql = xSql & " AND WA_POS日別時間売上F.店舗CD = M_店舗.店舗CD "
'    xSql = xSql & " WHERE WA_POS日別時間売上F.ﾕｰｻﾞID = '" & pKbn & "' "
'    '日別時間別ﾒﾆｭｰ
'    xSql = xSql & "UNION "
'    xSql = xSql & "SELECT WA_POS日別時間別ﾒﾆｭｰF.企業CD,WA_POS日別時間別ﾒﾆｭｰF.店舗CD,売上日,企業略称,店舗名称,'済',ﾒﾆｭｰ設定区分 "
'    xSql = xSql & "FROM WA_POS日別時間別ﾒﾆｭｰF LEFT JOIN M_企業 "
'    xSql = xSql & "  ON WA_POS日別時間別ﾒﾆｭｰF.企業CD = M_企業.企業CD "
'    xSql = xSql & "LEFT JOIN M_企業修正 "
'    xSql = xSql & "  ON WA_POS日別時間別ﾒﾆｭｰF.企業CD = M_企業修正.企業CD "
'    xSql = xSql & "LEFT JOIN M_店舗 "
'    xSql = xSql & "  ON WA_POS日別時間別ﾒﾆｭｰF.企業CD = M_店舗.企業CD "
'    xSql = xSql & " AND WA_POS日別時間別ﾒﾆｭｰF.店舗CD = M_店舗.店舗CD "
'    xSql = xSql & " WHERE WA_POS日別時間別ﾒﾆｭｰF.ﾕｰｻﾞID = '" & pKbn & "' "
'    '日別客層 → 追加
'    xSql = xSql & "UNION "
'    xSql = xSql & "SELECT WA_POS日別客層F.企業CD,WA_POS日別客層F.店舗CD,売上日,企業略称,店舗名称,'済',ﾒﾆｭｰ設定区分 "
'    xSql = xSql & "FROM WA_POS日別客層F LEFT JOIN M_企業 "
'    xSql = xSql & "  ON WA_POS日別客層F.企業CD = M_企業.企業CD "
'    xSql = xSql & "LEFT JOIN M_企業修正 "
'    xSql = xSql & "  ON WA_POS日別客層F.企業CD = M_企業修正.企業CD "
'    xSql = xSql & "LEFT JOIN M_店舗 "
'    xSql = xSql & "  ON WA_POS日別客層F.企業CD = M_店舗.企業CD "
'    xSql = xSql & " AND WA_POS日別客層F.店舗CD = M_店舗.店舗CD "
'    xSql = xSql & " WHERE WA_POS日別客層F.ﾕｰｻﾞID = '" & pKbn & "' "
'    '日別時間別客層 → 追加
'    xSql = xSql & "UNION "
'    xSql = xSql & "SELECT WA_POS日別時間別客層F.企業CD,WA_POS日別時間別客層F.店舗CD,売上日,企業略称,店舗名称,'済',ﾒﾆｭｰ設定区分 "
'    xSql = xSql & "FROM WA_POS日別時間別客層F LEFT JOIN M_企業 "
'    xSql = xSql & "  ON WA_POS日別時間別客層F.企業CD = M_企業.企業CD "
'    xSql = xSql & "LEFT JOIN M_企業修正 "
'    xSql = xSql & "  ON WA_POS日別時間別客層F.企業CD = M_企業修正.企業CD "
'    xSql = xSql & "LEFT JOIN M_店舗 "
'    xSql = xSql & "  ON WA_POS日別時間別客層F.企業CD = M_店舗.企業CD "
'    xSql = xSql & " AND WA_POS日別時間別客層F.店舗CD = M_店舗.店舗CD "
'    xSql = xSql & " WHERE WA_POS日別時間別客層F.ﾕｰｻﾞID = '" & pKbn & "' "
'    '日別AG売上 → 追加
'    xSql = xSql & "UNION "
'    xSql = xSql & "SELECT WA_POS日別AG売上F.企業CD,WA_POS日別AG売上F.店舗CD,売上日,企業略称,店舗名称,'済',ﾒﾆｭｰ設定区分 "
'    xSql = xSql & "FROM WA_POS日別AG売上F LEFT JOIN M_企業 "
'    xSql = xSql & "  ON WA_POS日別AG売上F.企業CD = M_企業.企業CD "
'    xSql = xSql & "LEFT JOIN M_企業修正 "
'    xSql = xSql & "  ON WA_POS日別AG売上F.企業CD = M_企業修正.企業CD "
'    xSql = xSql & "LEFT JOIN M_店舗 "
'    xSql = xSql & "  ON WA_POS日別AG売上F.企業CD = M_店舗.企業CD "
'    xSql = xSql & " AND WA_POS日別AG売上F.店舗CD = M_店舗.店舗CD "
'    xSql = xSql & " WHERE WA_POS日別AG売上F.ﾕｰｻﾞID = '" & pKbn & "' "
'    '支払明細
'    xSql = xSql & "UNION "
'    xSql = xSql & "SELECT WA_POS日別売上支払明細F.企業CD,WA_POS日別売上支払明細F.店舗CD,売上日,企業略称,店舗名称,'済',ﾒﾆｭｰ設定区分 "
'    xSql = xSql & "FROM WA_POS日別売上支払明細F LEFT JOIN M_企業 "
'    xSql = xSql & "  ON WA_POS日別売上支払明細F.企業CD = M_企業.企業CD "
'    xSql = xSql & "LEFT JOIN M_企業修正 "
'    xSql = xSql & "  ON WA_POS日別売上支払明細F.企業CD = M_企業修正.企業CD "
'    xSql = xSql & "LEFT JOIN M_店舗 "
'    xSql = xSql & "  ON WA_POS日別売上支払明細F.企業CD = M_店舗.企業CD "
'    xSql = xSql & " AND WA_POS日別売上支払明細F.店舗CD = M_店舗.店舗CD "
'    xSql = xSql & " WHERE WA_POS日別売上支払明細F.ﾕｰｻﾞID = '" & pKbn & "' "
'    '値引明細
'    xSql = xSql & "UNION "
'    xSql = xSql & "SELECT WA_POS日別値引明細F.企業CD,WA_POS日別値引明細F.店舗CD,売上日,企業略称,店舗名称,'済',ﾒﾆｭｰ設定区分 "
'    xSql = xSql & "FROM WA_POS日別値引明細F LEFT JOIN M_企業 "
'    xSql = xSql & "  ON WA_POS日別値引明細F.企業CD = M_企業.企業CD "
'    xSql = xSql & "LEFT JOIN M_企業修正 "
'    xSql = xSql & "  ON WA_POS日別値引明細F.企業CD = M_企業修正.企業CD "
'    xSql = xSql & "LEFT JOIN M_店舗 "
'    xSql = xSql & "  ON WA_POS日別値引明細F.企業CD = M_店舗.企業CD "
'    xSql = xSql & " AND WA_POS日別値引明細F.店舗CD = M_店舗.店舗CD "
'    xSql = xSql & " WHERE WA_POS日別値引明細F.ﾕｰｻﾞID = '" & pKbn & "' "
'    'ﾁｹｯﾄ
'    xSql = xSql & "UNION "
'    xSql = xSql & "SELECT WA_POS日別ﾁｹｯﾄ売上F.企業CD,WA_POS日別ﾁｹｯﾄ売上F.店舗CD,売上日,企業略称,店舗名称,'済',ﾒﾆｭｰ設定区分 "
'    xSql = xSql & "FROM WA_POS日別ﾁｹｯﾄ売上F LEFT JOIN M_企業 "
'    xSql = xSql & "  ON WA_POS日別ﾁｹｯﾄ売上F.企業CD = M_企業.企業CD "
'    xSql = xSql & "LEFT JOIN M_企業修正 "
'    xSql = xSql & "  ON WA_POS日別ﾁｹｯﾄ売上F.企業CD = M_企業修正.企業CD "
'    xSql = xSql & "LEFT JOIN M_店舗 "
'    xSql = xSql & "  ON WA_POS日別ﾁｹｯﾄ売上F.企業CD = M_店舗.企業CD "
'    xSql = xSql & " AND WA_POS日別ﾁｹｯﾄ売上F.店舗CD = M_店舗.店舗CD "
'    xSql = xSql & " WHERE WA_POS日別ﾁｹｯﾄ売上F.ﾕｰｻﾞID = '" & pKbn & "' "
' Del -E- Rev 13.3.21
    xSql = xSql & "ORDER BY 1,2,売上日 "
    xResult = cDaoSel2Mem(xSql, xTempData())      'ﾃﾞｰﾀ取得（戻り値ｾｯﾄ）
    Select Case xResult
        Case SQL_SUCCESS
            For xIdx = 0 To UBound(xTempData, 2)
' Upd -S- Rev 13.3.21
'                ' サーバ優先かローカル優先か取得
'                If cDaoGetData("M_企業修正", "ﾒﾆｭｰ設定区分", "企業CD = " & xTempData(0, xIdx), xTemp) = True Then
'                    xKbn = xTemp
'                Else
'                    ' 優先の設定がなかったのでローカル優先を設定
'                    xKbn = 0
'                End If
'                '常にローカル優先を設定
'                xKbn = 0
' Upd -E- Rev 13.3.21

                '売上ﾃﾞｰﾀ取込管理からローカル/サーバの区分を取得(対象店舗の設定がなければ、店舗CD=0の設定を使用する)
                xKbn = 0
                xSql = ""
                xSql = xSql & " SELECT TOP 1"
                xSql = xSql & "        CASE WHEN ISNULL(MNT_企業設定.ｻｰﾊﾞ優先ﾌﾗｸﾞ,0)=0 AND ISNULL(MNT_全企業設定.ｻｰﾊﾞ優先ﾌﾗｸﾞ,0)=0 THEN 0"
                xSql = xSql & "        ELSE M_売上ﾃﾞｰﾀ取込管理.ｻｰﾊﾞ優先ﾌﾗｸﾞ"
                xSql = xSql & "        END AS ｻｰﾊﾞ優先ﾌﾗｸﾞ,"
                xSql = xSql & "        M_売上ﾃﾞｰﾀ取込管理.POS種別"
                xSql = xSql & "   FROM M_売上ﾃﾞｰﾀ取込管理"
                
                xSql = xSql & "   LEFT JOIN"
                xSql = xSql & "        MNT_売上ﾃﾞｰﾀ取込_詳細ﾌﾗｸﾞ AS MNT_全企業設定"
                xSql = xSql & "     ON MNT_全企業設定.企業CD  = 0"
                xSql = xSql & "    AND MNT_全企業設定.POS種別 = M_売上ﾃﾞｰﾀ取込管理.POS種別"
                xSql = xSql & "   LEFT JOIN"
                xSql = xSql & "        ("
                xSql = xSql & "         SELECT"
                xSql = xSql & "             企業CD"
                xSql = xSql & "            ,POS種別"
                xSql = xSql & "            ,MAX(ｻｰﾊﾞ優先ﾌﾗｸﾞ) AS ｻｰﾊﾞ優先ﾌﾗｸﾞ"
                xSql = xSql & "         FROM MNT_売上ﾃﾞｰﾀ取込_詳細ﾌﾗｸﾞ"
                xSql = xSql & "         GROUP BY"
                xSql = xSql & "            企業CD"
                xSql = xSql & "           ,POS種別"
                xSql = xSql & "        ) AS MNT_企業設定"
                xSql = xSql & "     ON MNT_企業設定.企業CD  = M_売上ﾃﾞｰﾀ取込管理.企業CD"
                xSql = xSql & "    AND MNT_企業設定.POS種別 = M_売上ﾃﾞｰﾀ取込管理.POS種別"
                
                xSql = xSql & "  WHERE M_売上ﾃﾞｰﾀ取込管理.企業CD =" & xTempData(0, xIdx)
                xSql = xSql & "    AND M_売上ﾃﾞｰﾀ取込管理.店舗CD IN (0, " & xTempData(1, xIdx) & ")"
                Select Case agintDatSyoriFlg
                Case P_CON_FLG_MAIN
                    xSql = xSql & " AND M_売上ﾃﾞｰﾀ取込管理.POS種別 = 0"
                Case P_CON_FLG_KOBETU
                    xSql = xSql & " AND M_売上ﾃﾞｰﾀ取込管理.POS種別 = " & agstrPosImportInfo_PosKind
                    xSql = xSql & " AND M_売上ﾃﾞｰﾀ取込管理.個別取込ﾌﾗｸﾞ = 1"
                    xSql = xSql & " AND ISNULL(M_売上ﾃﾞｰﾀ取込管理.個別企業受信ﾊﾟｽ, '') <> ''"
                Case P_CON_FLG_REIMPORT
                    xSql = xSql & " AND M_売上ﾃﾞｰﾀ取込管理.POS種別 = " & agstrPosImportInfo_PosKind
                End Select
                
                xSql = xSql & "  ORDER BY 店舗CD DESC"

                xResult = cDaoSel2Mem(xSql, xTempUriageData())      'ﾃﾞｰﾀ取得（戻り値ｾｯﾄ）
                Select Case xResult
                    Case SQL_SUCCESS
                        xKbn = xTempUriageData(0, 0)
                        xPosKind = xTempUriageData(1, 0)
                    Case SQL_NG
                        agstrDBError = dbErrDescription
                        Exit Function
                End Select

                adoConn.BeginTrans      'ﾄﾗﾝｻﾞｸｼｮﾝ

                dbErrDescription = ""
                For xReTryCnt = 1 To CON_TRY_CNT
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
                        .Parameters.Append .CreateParameter("MenuKbn", 3, 1, , xKbn)                        'ﾒﾆｭｰ付与区分
                        .Parameters.Append .CreateParameter("intPosType", 3, 1, , xPosKind)                 'POS種別

                        '実行
                        .Execute
                        'ｴﾗｰｺｰﾄﾞｾｯﾄ
                        If .Parameters("R_Value").Value = "" Then
                            xError = 99
                        Else
                            xError = .Parameters("R_Value").Value
                        End If
                        If xError <> 0 Then
''                          xReTryCnt = xReTryCnt + 1
                            adoConn.RollbackTrans
                            Set adoCmd = Nothing
                            dbErrDescription = "企業CD:" & xTempData(0, xIdx) & "/店舗CD:" & xTempData(1, xIdx) & "/売上日:" & xTempData(2, xIdx) & "/エラーNo:" & xError & " " & Err.Description
''                          If xReTryCnt > CON_TRY_CNT + 1 Then
''                              agstrDBError = "ＰＯＳ集信データ更新でエラー(" & Replace(Err.Description, "'", "") & ")"
''                              Exit Function
''                          End If
                            adoConn.BeginTrans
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

                            ' ストアドが成功したのでリトライループから脱出
                            Exit For
                        End If
                    End With
                Next xReTryCnt

                If xReTryCnt > CON_TRY_CNT Then
                    adoConn.RollbackTrans
                    agstrDBError = "ＰＯＳ集信データ更新でエラー(" & Replace(dbErrDescription, "'", "") & ")"
                    Exit Function
                End If
            Next
        Case SQL_NG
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
    agstrDBError = Err.Description

End Function

Private Sub asSetMailData(pKigyo As String, pEigyosyo As String, pMailAdd As String, pError() As String, pFlg As Integer, pEndMsg() As String)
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
'*  更新履歴　: 2006/05/12 Rev 6.5.12 新規作成 by 安倍
'********************************************************************************
Dim xIdx As Long            'ｶｳﾝﾀ
Dim xCnt As Long            'ｴﾗｰ件数
Dim xCnt_EndMsg As Long     '処理ﾌｧｲﾙ数(TECコンタクトセンターに送らない場合)
Dim xTenpoCnt As Long
Dim xNoCnt As Long
Dim xTitle As String

    Select Case LCase(agPosExeID)
        Case "gap620"
            xTitle = "ＴＥＣＰＯＳ(ＳＴ７０系)"
    End Select
    
    xCnt = cGetArrayCount2(pError)
    xCnt_EndMsg = cGetArrayCount2(pEndMsg)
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
                    apstrMail(6, xIdx) = "～" & xTitle & "データ更新_警告終了～"   'subject
                Case 1
                    apstrMail(6, xIdx) = "データ更新処理で以下のエラーが発生しました"
                Case xCnt + 2
                    apstrMail(6, xIdx) = "処理開始時間：" & apstrStartTime
                Case xCnt + 3
                    apstrMail(6, xIdx) = "処理終了時間：" & apstrEndTime
                Case xCnt + 4
                    apstrMail(3, xIdx) = 99999
                    apstrMail(6, xIdx) = "データ更新処理は､上記エラーの為失敗しました"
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
            If xCnt_EndMsg <> 0 Then
                ReDim Preserve apstrMail(6, 4 + xCnt_EndMsg)
                For xIdx = 0 To UBound(pEndMsg)
                    apstrMail(0, xIdx + 4) = agPosExeID       'ﾌﾟﾛｸﾞﾗﾑID
                    apstrMail(1, xIdx + 4) = pMailAdd         'ﾒｰﾙｱﾄﾞﾚｽ
                    apstrMail(2, xIdx + 4) = ""               'ﾌｧｲﾙ名
                    apstrMail(4, xIdx + 4) = pKigyo           '企業名
                    apstrMail(5, xIdx + 4) = pEigyosyo        '営業所名
                    apstrMail(3, xIdx + 4) = xIdx + 4         '行番号
                    apstrMail(6, xIdx + 4) = pEndMsg(xIdx)
                Next
            End If
            If xTenpoCnt <> 0 Then
                ReDim Preserve apstrMail(6, 4 + xCnt_EndMsg + xTenpoCnt)
                xNoCnt = 0
                For xIdx = 0 To xTenpoCnt
                    apstrMail(0, xIdx + 4 + xCnt_EndMsg) = agPosExeID       'ﾌﾟﾛｸﾞﾗﾑID
                    apstrMail(1, xIdx + 4 + xCnt_EndMsg) = pMailAdd         'ﾒｰﾙｱﾄﾞﾚｽ
                    apstrMail(2, xIdx + 4 + xCnt_EndMsg) = ""               'ﾌｧｲﾙ名
                    apstrMail(4, xIdx + 4 + xCnt_EndMsg) = pKigyo           '企業名
                    apstrMail(5, xIdx + 4 + xCnt_EndMsg) = pEigyosyo        '営業所名
                    If xIdx = xTenpoCnt Then
                        apstrMail(3, xIdx + 4 + xCnt_EndMsg) = 99999        '行番号
                        apstrMail(6, xIdx + 4 + xCnt_EndMsg) = "処理店舗数 = " & xTenpoCnt - xNoCnt & "件 保留店舗数 = " & xNoCnt & "件"
                    Else
                        apstrMail(3, xIdx + 4 + xCnt_EndMsg) = xIdx + 4 + xCnt_EndMsg    '行番号
                        apstrMail(6, xIdx + 4 + xCnt_EndMsg) = "(企業名)" & agstrTenpo(0, xIdx) & ":" & agstrTenpo(1, xIdx) & _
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

Public Sub cPosMainKobetu(pPos As String)
'************************************************************************
'*  関数名　　: cPosMainKobetu()
'*  機能概要　: POSﾒｲﾝ処理(個別企業取込用）
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2012/02/17 Rev 12.2.17 新規作成 by tanaka
'*  　　　　　: 2016/03/25 Rev 16.3.25 [No.16_002] 日本ｼｽﾃﾑﾌﾟﾛｼﾞｪｸﾄPOS対応 by 江崎
'*            : Rev 16.9.29 [No.16_012] POS取込エラー時対応改善 by 江崎
'*            : Rev 17.11.20 No.17_067  TEC_POS　サーバ優先時の仕様変更(s-721) by 西野
'************************************************************************
Dim xSpan As String
Dim xRow As Integer
Dim xPosPath As String
Dim xPosShoriFlg As Boolean
Dim xPosErrPath As String               'POSｴﾗｰﾊﾟｽ

    If agLogFlg = "" Then agLogFlg = "0"

    'POS情報取得
    Call afPosIniGet(pPos)

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("cPosMainKobetu", "処理開始", agPosExeID, CInt(agLogFlg))

    apstrStartTime = Format(Now, "yyyy/mm/dd hh:nn:ss")     '開始時間
    agstrPosImportInfo_ImportDate = apstrStartTime          'L_POS取込再指示F登録用
    
    xSpan = Trim(INIGetSettingString(pPos, "SPAN", CurDir & "\CONST.INI"))
    If xSpan = "" Then
        agintSpan = 7           '未設定時は７日間
    Else
        agintSpan = CInt(xSpan)
    End If
    
    '受信ﾊﾟｽ設定
    agReImportPath = Trim(INIGetSettingString("POSERR", "PATH", CurDir & "\CONST.INI"))
    agReImportPath = agReImportPath & CON_REIMPORT_FOLDER & "\"
    agstrPosImportInfo_FilePass = agReImportPath
    'ﾊﾞｯｸｱｯﾌﾟﾊﾟｽ設定
    agReImportBkupPath = agReImportPath & "bkup\"
    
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
        xPosPath = agPosDataPath
        If afGetDataImportPath = SQL_SUCCESS Then
            For xRow = 0 To UBound(agstrKobetuArray, 2)
                agstrKobetuKigyo = agstrKobetuArray(0, xRow)
                agPosDataPath = xPosPath & agstrKobetuArray(1, xRow) & "\"
                agPosDataBkupPath = agPosDataPath & "bkup\"
                agstrPosImportInfo_PosKind = agstrKobetuArray(2, xRow)          'POS種別
                
                'POS種別によってファイルの取り込み方を変える
                xPosShoriFlg = False
                If agstrKobetuArray(2, xRow) = CON_POS_KIND_14 Then
                    xPosShoriFlg = True
                End If
                
                If xPosShoriFlg = True Then
                    'ﾌｧｲﾙを解凍・更新(Zipﾌｧｲﾙ)
                    '個別ﾌｧｲﾙ(POS種別=14)の場合は、直ﾊﾟｽが登録されている
                    agPosDataPath = agstrKobetuArray(1, xRow) & "\"
                    agPosDataBkupPath = agstrKobetuArray(1, xRow) & "\" & "bkup\"
                End If
                
                'ﾌｧｲﾙを解凍・更新(Lha)
                Call afLhaKaitou(xPosShoriFlg)
                
                If xPosShoriFlg = True Then
                    'ﾌｧｲﾙを解凍・更新(Zip)
                    Call afZipKaitou
                End If
               
                ' WAorWAK系テーブルからAorAKテーブルへDB登録実行
                If Not (afWkToDB(agPosExeID)) Then
                    Call csErrorSet(agstrDBError, agSysError(), "cPosMainKobetu")     'ASPITﾒｰﾙ設定
                End If
            
            Next
        End If
        
    End If
        
'☆☆☆　終了処理  ☆☆☆
EXIT_PROC:

    apstrEndTime = Format(Now, "yyyy/mm/dd hh:nn:ss")       '終了時間
    
    'POSﾃﾞｰﾀ集信ｾﾝﾀｰへﾒｰﾙ送信
    Erase apstrMail
    Call asSetMailData(agPosCenterNm, "", apstrPosMail, agDatError(), 1, agSysAspitEnd)

    agFmtError = True   '初期化(ﾃﾞｰﾀ不備ﾌﾗｸﾞ)
    'ASPITへﾒｰﾙ送信
    Erase apstrMail
    Call asSetMailData("", "", apstrAspitMail, agSysError(), 0, agSysAspitEnd)
    Erase agDatError
    Erase agSysError
    Erase agSysAspitEnd
    Call csInsBatchLog(agPosExeID, apstrStartTime, apstrEndTime, agstrDBError)
    
    'ＤＢ接続解除
    Call cfCloseDatabase
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("cPosMainKobetu", "処理終了", agPosExeID, CInt(agLogFlg))
End Sub

Private Function afMakePosData(ByVal pFileNm As String) As Integer
'************************************************************************
'*  関数名      : Function afMakePosData() As Integer
'*  機能概要    : csvのデータをテーブルに登録(関数：afLhaKaitouより分離)
'*  引数        : ByVal pFileNm : lzhファイル名またはzipファイル名(IN)
'*  戻り値      : 0 : 正常終了(CON_MAKE_POSDATA_SUCCESS)
'*  　　　      : 1 : ﾌｧｲﾙ処理エラー・Z系登録エラー　アボート(CON_MAKE_POSDATA_ABORT)
'*  　　　      : 2 : WK登録エラー(CON_MAKE_POSDATA_ERROR)
'*  備考        :
'*  更新履歴    : Rev 16.3.25  No.16_002 日本ｼｽﾃﾑﾌﾟﾛｼﾞｪｸﾄPOS対応 新規作成 by 江崎
'*  　　　　    : Rev 17.3.15  No.16_083 TECPOS 客層別売上集信対応 by 江崎
'*              : Rev 18.8.21  No.18_034 売上データダウンロード項目追加の件②(s-853) by 松尾
'************************************************************************
Dim xCsvNm As String
Dim xAbort As Boolean

    afMakePosData = CON_MAKE_POSDATA_ABORT
    
On Error GoTo Err_Proc

    '---------------------------------
    '  ワークテーブルを削除
    '---------------------------------
    dbSQL = "DELETE Z_TEC取引別精算"
    adoConn.Execute dbSQL
    dbSQL = "DELETE Z_TEC時間別会計精算"
    adoConn.Execute dbSQL
    dbSQL = "DELETE Z_TEC時間別精算"
    adoConn.Execute dbSQL
    dbSQL = "DELETE Z_TECﾒﾆｭｰ別精算"
    adoConn.Execute dbSQL
    dbSQL = "DELETE Z_TECﾒﾆｭｰ別精算ﾌﾘｰ集計"
    adoConn.Execute dbSQL
    dbSQL = "DELETE Z_TEC日別時間別ﾒﾆｭｰ精算"
    adoConn.Execute dbSQL
    dbSQL = "DELETE Z_TEC時間別INOUT会計"
    adoConn.Execute dbSQL
    dbSQL = "DELETE Z_TEC時間別INOUTｵｰﾀﾞｰ"
    adoConn.Execute dbSQL
    dbSQL = "DELETE Z_TEC時間別ﾒﾆｭｰINOUT"
    adoConn.Execute dbSQL
    dbSQL = "DELETE Z_TEC取引別精算INOUT"
    adoConn.Execute dbSQL
    dbSQL = "DELETE Z_TECﾒﾆｭｰ別精算INOUT"
    adoConn.Execute dbSQL
    dbSQL = "DELETE Z_TECﾒﾆｭｰﾄﾗﾝ情報"
    adoConn.Execute dbSQL
    dbSQL = "DELETE Z_TECﾚｼｰﾄ情報"
    adoConn.Execute dbSQL
    dbSQL = "DELETE Z_TEC合計ﾄﾗﾝｻﾞｸｼｮﾝ"
    adoConn.Execute dbSQL
    dbSQL = "DELETE Z_TEC商品明細ﾄﾗﾝｻﾞｸｼｮﾝ"
    adoConn.Execute dbSQL
    dbSQL = "DELETE Z_TEC支払明細ﾄﾗﾝｻﾞｸｼｮﾝ"
    adoConn.Execute dbSQL
    dbSQL = "DELETE Z_TEC扱者集計"
    adoConn.Execute dbSQL
    dbSQL = "DELETE Z_TEC監査"
    adoConn.Execute dbSQL
    dbSQL = "DELETE Z_TEC日別客層"
    adoConn.Execute dbSQL
    dbSQL = "DELETE Z_TEC日別時間別客層"
    adoConn.Execute dbSQL
        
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
    If agintInOutLoadFlg = 1 Then
        '解凍されたCSVﾌｧｲﾙ分だけ処理を行う
        Do While Dir(agPosDataPath & "Z*.CSV") <> ""
            
            Select Case xIndex
            Case 0
                xCsvNm = "ZTIME.CSV"
            Case 1
                xCsvNm = "ZITEM.CSV"
            Case 2
                xCsvNm = "ZTICKET.CSV"
            Case Else
                xCsvNm = Dir(agPosDataPath & "Z*.CSV")
            End Select
        
            'POSﾃﾞｰﾀ更新(POS単位に関数を設定)
            If cfDatSyori(pFileNm, xCsvNm) = False Then
                '処理済CSVファイルを削除
                Kill agPosDataPath & xCsvNm
                afMakePosData = CON_MAKE_POSDATA_ABORT
                Exit Function
            End If
            '処理済CSVファイルを削除
            Kill agPosDataPath & xCsvNm
        
            xIndex = xIndex + 1
        Loop
    
    Else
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
    
    End If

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
     ElseIf agintInOutLoadFlg = 1 Then
         Call csPutLog("afMakePosData", "INOUT取込を行う設定ですが、TTOTAL.TXTがありません。", agPosExeID, CInt(agLogFlg))
         agintInOutLoadFlg = 0
     End If
    
    '---------------------------------
    '  TITEM.CSV
    '---------------------------------
    If Dir(agPosDataPath & "TITEM.CSV") <> "" Then
        Do While Dir(agPosDataPath & "TITEM*.CSV") <> ""
            ' 最後に「TITEMファイル」から処理を行う
             xCsvNm = Dir(agPosDataPath & "TITEM*.CSV")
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
    ElseIf agintInOutLoadFlg = 1 Then
        Call csPutLog("afMakePosData", "INOUT取込を行う設定ですが、TITEM.TXTがありません。", agPosExeID, CInt(agLogFlg))
        agintInOutLoadFlg = 0
    End If
    
    '---------------------------------
    '  TTEND.CSV
    '---------------------------------
    'TTENDの存在チェク
    If Dir(agPosDataPath & "TTEND.CSV") <> "" Then
        Do While Dir(agPosDataPath & "TTEND*.CSV") <> ""
            ' 最後に「TITEMファイル」から処理を行う
             xCsvNm = Dir(agPosDataPath & "TTEND*.CSV")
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

    '---------------------------------
    '  Z系テーブルからWAorWAK系テーブルへ登録
    '---------------------------------
    If Not (afZWkToDB) Then
        afMakePosData = CON_MAKE_POSDATA_ERROR
        Exit Function
    End If


    afMakePosData = CON_MAKE_POSDATA_SUCCESS
    Exit Function

Err_Proc:
'戻り先でエラー処理を行うため、ここには記載しない
    agstrDBError = Err.Description
End Function

Private Function afZipKaitou(Optional vFileName As String = "") As Boolean
'************************************************************************
'*  関数名      : Function afZipKaitou()
'*  機能概要    : Zipの解凍
'*  引数        : Optional vFileName As String：処理対象ﾌｧｲﾙ名(IN)
'*  戻り値　　  : True:成功/False:失敗
'*  備考        :
'*  更新履歴    : Rev 16.3.25  No.16_002 日本ｼｽﾃﾑﾌﾟﾛｼﾞｪｸﾄPOS対応 新規作成 by 江崎
'*              : Rev 16.9.29  No.16_012 POS取込エラー時対応改善 by 江崎
'************************************************************************
Dim xZipNm As String            'zipファイル名
Dim xAbort As Boolean           'アボートフラグ
Dim xSendFlg As Boolean         '送信済みフラグ
Dim xstrLogString As String     'ログ用文字列
Dim xStatus As Integer          'ステータス

On Error GoTo Error_Proc

    afZipKaitou = False

    xAbort = True
    
    'ログ用に企業、店舗文字列を作成(メイン処理はCSV内の企業店舗のため、まだ決定していない)
    xstrLogString = ""
    Select Case agintDatSyoriFlg
    Case P_CON_FLG_KOBETU
        '個別企業取込
        xstrLogString = "【企業CD：" & agstrKobetuKigyo & "】"
    Case P_CON_FLG_REIMPORT
        '再取込
        If Not (agReImportKigyoCd = 0 Or agReImportTenpoCd = 0) Then
            xstrLogString = "【企業CD：" & agReImportKigyoCd & " 店舗CD：" & agReImportTenpoCd & "】"
        End If
    End Select
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afZipKaitou", "Zipの解凍処理開始 " & xstrLogString, agPosExeID, CInt(agLogFlg))
    Call csPutLog("afZipKaitou", "処理ﾌｧｲﾙﾊﾟｽ【" & agPosDataPath & "】", agPosExeID, CInt(agLogFlg))
    
    '-------------------------
    ' zipファイル処理
    '-------------------------
    Do While Dir(agPosDataPath & "*.zip") <> ""
        'Zipﾌｧｲﾙ名称取得
        xZipNm = Dir(agPosDataPath & "*.zip")
        
        'ﾌｧｲﾙ名が指定してある場合、そのﾌｧｲﾙを処理
        If vFileName <> "" Then
            xZipNm = Dir(agPosDataPath & vFileName)
        End If
        
        '送信ﾌﾗｸﾞ
        xSendFlg = False
        
        'FTP送信済みﾁｪｯｸ
        If reName(agPosDataPath & xZipNm) Then
            '再取込の場合はバックアップフォルダにコピーしない
            If agintDatSyoriFlg <> P_CON_FLG_REIMPORT Then
                'バックアップフォルダが無い場合は作成
                If Dir(agPosDataBkupPath, vbDirectory) = "" Then
                    MkDir agPosDataBkupPath
                End If
                FileCopy agPosDataPath & xZipNm, agPosDataBkupPath & xZipNm
            End If
            xSendFlg = True
        Else
            '未送信の場合はｴﾗｰをﾃｷｽﾄに書出し20秒待ってﾘﾄﾗｲ
            Call csPutLog("afZipKaitou", agPosExeID, "ftp_pos")
            DoEvents
            Sleep 20000
        End If
        
        '送信されている場合
        If xSendFlg Then
            aglngKey = 0
            xAbort = True
            Erase agstrKey
    
            'Zip解凍
            If cThawZip(agPosDataPath & xZipNm, agPosDataPath) = False Then
                xAbort = False
                GoTo BackUp_Proc
            End If
            
            'ztotal.csvが存在しない場合、処理を抜ける
            If Dir(agPosDataPath & "ztotal.csv") = "" Then
                afZipKaitou = True
                Exit Function
            End If
   
            '-------------------------
            ' ファイル更新
            '-------------------------
            xStatus = 0
            Select Case afMakePosData(xZipNm)
            Case CON_MAKE_POSDATA_SUCCESS
                '成功
                xStatus = 100
            Case CON_MAKE_POSDATA_ABORT
                '失敗(ﾌｧｲﾙ処理・Z系登録)
                xAbort = False
                If agstrDBError = "正常終了" Then
                    agstrDBError = ""
                End If
            Case CON_MAKE_POSDATA_ERROR
                '失敗(W系登録)
                If agstrDBError = "正常終了" Then
                    agstrDBError = ""
                End If
            End Select
    
BackUp_Proc:
            'ﾛｸﾞ出力、ﾌｧｲﾙ削除
            Call asEndProcess(xZipNm, "afZipKaitou", xAbort)
            
            'POS取込結果F(L_POS取込結果F)へ登録
            Call asInsPosResult(xStatus)
        
        End If
        
        'ﾌｧｲﾙ名が指定してある場合、処理は1ﾌｧｲﾙのみ
        If vFileName <> "" Then
            If xAbort = True Then
                afZipKaitou = True
            End If
            Exit Function
        End If

    Loop
    
    afZipKaitou = True
    Exit Function


'☆☆☆　異常処理  ☆☆☆
Error_Proc:
    If agstrDBError = "" Or agstrDBError = "正常終了" Then
        agstrDBError = Err.Description
    End If
    'ファイルバックアップ、削除処理へ
    xAbort = False
    Call asEndProcess(xZipNm, "afZipKaitou", xAbort)

End Function

Public Sub cReImportPosInstruct(ByVal vPos As String)
'************************************************************************
'*  関数名      : Sub cReImportPosInstruct()
'*  機能概要    : 再取込処理
'*  引数        : vPos As String : POSﾒｰｶｰ(INI項目名称)(IN)
'*  備考        :
'*  更新履歴    : Rev 16.9.29  No.16_012 POS取込エラー時対応改善 新規作成 by 江崎
'************************************************************************
Dim xSpan As String
Dim xIndex As Integer
Dim xPosShoriFlg As Boolean
Dim xStatus As Integer              '結果ｽﾃｰﾀｽ

    If agLogFlg = "" Then agLogFlg = "0"

    'POS情報取得
    Call afPosIniGet(vPos)

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("cReImportPosInstruct", "処理開始", agPosExeID, CInt(agLogFlg))

    apstrStartTime = Format(Now, "yyyy/mm/dd hh:nn:ss")     '開始時間
    agstrPosImportInfo_ImportDate = apstrStartTime
    
    xSpan = Trim(INIGetSettingString(vPos, "SPAN", CurDir & "\CONST.INI"))
    If xSpan = "" Then
        agintSpan = 7           '未設定時は７日間
    Else
        agintSpan = CInt(xSpan)
    End If
    
    '受信ﾊﾟｽ設定
    agReImportPath = Trim(INIGetSettingString("POSERR", "PATH", CurDir & "\CONST.INI"))
    agReImportPath = agReImportPath & CON_REIMPORT_FOLDER & "\"
    agstrPosImportInfo_FilePass = agReImportPath
    'ﾊﾞｯｸｱｯﾌﾟﾊﾟｽ設定
    agReImportBkupPath = agReImportPath & "bkup\"
    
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
        If afGetReImpPosInst = SQL_SUCCESS Then
            For xIndex = 0 To UBound(agstrReImportPosArray, 2)
                agPosDataPath = agstrReImportPosArray(5, xIndex)
                agPosDataBkupPath = agPosDataPath & "bkup\"
                agReImportKigyoCd = agstrReImportPosArray(2, xIndex)
                agReImportTenpoCd = agstrReImportPosArray(3, xIndex)
                agstrPosImportInfo_PosKind = agstrReImportPosArray(1, xIndex)          'POS種別
                agstrPosImportInfo_FilePass = agReImportPath
                agstrPosImportInfo_KigyoCd = agstrReImportPosArray(7, xIndex)
                agstrPosImportInfo_TenpoCd = agstrReImportPosArray(8, xIndex)
                
                xStatus = 0
                '"0"が指定されている場合、ファイル内の企業CD、店舗CDを使用するため組み合わせチェックは行わない
                If Not (agReImportKigyoCd = 0 Or agReImportTenpoCd = 0) Then
                    If afGetTenpoM(agReImportKigyoCd, agReImportTenpoCd, agstrReImportPosArray(4, xIndex)) = False Then
                        'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
                        Call csPutLog("cReImportPosInstruct", "店舗、企業の組み合わせなし " & agstrReImportPosArray(4, xIndex), agPosExeID, CInt(agLogFlg))
                        xStatus = 999
                    End If
                End If
                
                If xStatus <> 999 Then
                    'POS種別によってファイルの取り込み方を変える
                    xPosShoriFlg = False
                    If agstrReImportPosArray(1, xIndex) = CON_POS_KIND_14 Then
                        xPosShoriFlg = True
                    End If
                    
                    If Dir(agPosDataPath & agstrReImportPosArray(4, xIndex)) <> "" Then
                        xStatus = 100
                        If Right(agstrReImportPosArray(4, xIndex), 4) = ".zip" Then
                            'ﾌｧｲﾙを解凍・更新(Zip)
                            If Not (afZipKaitou(agstrReImportPosArray(4, xIndex))) Then
                                xStatus = 999
                            End If
                        Else
                            'ﾌｧｲﾙを解凍・更新(Lha)
                            If Not (afLhaKaitou(xPosShoriFlg, agstrReImportPosArray(4, xIndex))) Then
                                xStatus = 999
                            End If
                        End If
                        
                        ' WAorWAK系テーブルからAorAKテーブルへDB登録実行
                        If Not (afWkToDB(agPosExeID)) Then
                            Call csErrorSet(agstrDBError, agSysError(), "cReImportPosInstruct")     'ASPITﾒｰﾙ設定
                            xStatus = 999
                        End If
                        
                    Else
                        'ファイルが存在しない場合、異常終了
                        xStatus = 999
                        agstrDBError = agstrReImportPosArray(4, xIndex) & "：再取り込み対象ファイルが存在しません"
                        'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
                        Call csPutLog("cReImportPosInstruct", agstrDBError, agPosExeID, CInt(agLogFlg))
            
                        agstrPosImportInfo_UriageDate = ""
                        agstrPosImportInfo_FileName = ""
                        agstrPosImportInfo_FilePass = ""
                        agstrPosImportInfo_ErrString = "再取り込み対象ファイルが存在しません"
                        'POS取込再指示情報(L_POS取込再指示F)へ登録
                        Call afInsReImpPosInst
            
                    End If
                End If
                
                'L_POS取込再指示Fへ更新
                Call asUpdReImpPosInst(CLng(agstrReImportPosArray(0, xIndex)), xStatus)
                
            Next
        End If
        
    End If
        
'☆☆☆　終了処理  ☆☆☆
EXIT_PROC:

    apstrEndTime = Format(Now, "yyyy/mm/dd hh:nn:ss")       '終了時間
    
    agFmtError = True   '初期化(ﾃﾞｰﾀ不備ﾌﾗｸﾞ)
    'ASPITへﾒｰﾙ送信
    Erase apstrMail
    
    If xStatus <> 999 Then
        '正常終了の場合は、エラー内容をL_ﾒｰﾙFに登録しない
        Erase agSysError
    End If
    Call asSetMailData("", "", apstrAspitMail, agSysError(), 0, agSysAspitEnd)
    Call csInsBatchLog(agPosExeID, apstrStartTime, apstrEndTime, agstrDBError)
    
    'ＤＢ接続解除
    Call cfCloseDatabase
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("cReImportPosInstruct", "処理終了", agPosExeID, CInt(agLogFlg))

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
'*  更新履歴    : Rev 16.9.29  No.16_012 POS取込エラー時対応改善 新規作成 by 江崎
'************************************************************************

On Error GoTo Error_Proc

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog(vstrFunc, "ﾌｧｲﾙﾊﾞｯｸｱｯﾌﾟ【" & vstrOriginFileName & "】", agPosExeID, CInt(agLogFlg))

    ' 削除漏れが有る場合を考慮して念のためCSVを削除
    Do While Dir(agPosDataPath & "*.CSV") <> ""
        Kill agPosDataPath & "*.CSV"
    Loop
    If vstrFileName <> "" Then
        Kill agPosDataPath & vstrFileName
    Else
        '再取込の場合はファイルを削除しない
        If Not (agintDatSyoriFlg = P_CON_FLG_REIMPORT) Then
            Kill agPosDataPath & vstrOriginFileName
        End If
    End If
    
    If vstrFunc = "afZipKaitou" Then
        If Dir(agPosDataPath & "*.inf") <> "" Then
            'Zipﾌｧｲﾙを処理する際にできる"FswFtp.inf"というﾌｧｲﾙを削除
            Kill agPosDataPath & "*.inf"
        End If
    End If
        
    If vblnAbort = False Then
        'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
        Call csPutLog(vstrFunc, vstrOriginFileName & "：警告終了", agPosExeID, CInt(agLogFlg))
        If agstrDBError <> "" Then
            'ﾒｰﾙ設定
            Call asSetErrorArray(agstrDBError, vstrFunc)
        End If
        '終了のファイル名をﾒｰﾙ送信(POS種別=14、再取込以外)
        agstrDBError = vstrOriginFileName & "：警告終了"
        If (agstrPosImportInfo_PosKind = CON_POS_KIND_14) Or (agintDatSyoriFlg = P_CON_FLG_REIMPORT) Then
            'ｴﾗｰﾛｸﾞのみ
            Call csPutLog(vstrFunc, agstrDBError, "Err_" & agPosExeID)
        Else
            'ﾒｰﾙ設定
            Call asSetErrorArray(agstrDBError, vstrFunc)
        End If
    Else
        'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
        Call csPutLog(vstrFunc, vstrOriginFileName & "：正常終了", agPosExeID, CInt(agLogFlg))
        Select Case agintDatSyoriFlg
        Case P_CON_FLG_MAIN
            '全企業
            Call csErrorSet(vstrOriginFileName & "：正常終了", agDatError())          'POS集信ｾﾝﾀｰﾒｰﾙ設定
        Case P_CON_FLG_KOBETU
            '個別企業
            If (agstrPosImportInfo_PosKind <> CON_POS_KIND_14) Then
                Call csErrorSet(vstrOriginFileName & "：正常終了", agDatError())      'POS集信ｾﾝﾀｰﾒｰﾙ設定
            End If
        End Select
    End If
    
    Exit Sub

'☆☆☆　異常処理  ☆☆☆
Error_Proc:
    Call csErrorSet(Err.Number & ":" & Err.Description, agSysError(), "asEndProcess")    'ASPITﾒｰﾙ設定
    On Error GoTo 0 'ｴﾗｰを初期化
End Sub
