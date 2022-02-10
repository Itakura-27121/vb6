Attribute VB_Name = "mdlFile"
Option Explicit
Option Base 0
'************************************************************************
'*  モジュール名　: mdlFile
'*  版数　　　　　: 002
'*  機能概要　　　: ﾌｧｲﾙ操作処理用モジュール
'*  備考　　　　　:
'*  更新履歴　　　: 2009/11/17 新規作成 By 鈴木
'*          　　　: 2010/07/12 ﾊﾟﾀｰﾝ設定の項目名出力ﾌﾗｸﾞに対応 By 鈴木
'*          　　　: 2010/07/23 Rev 10.7.23 Finet連携用ﾃﾞｰﾀ抽出に対応 By 土井
'*          　　　: Rev 22.2.9   No.337 商品情報システムでのエラー（文字化け）について by 松尾
'************************************************************************


'■API
'LZH圧縮
Private Declare Function Unlha Lib "UNLHA32.DLL" _
    (ByVal Callhwnd As Long, ByVal LHACommand As String, ByVal RetBuff As String, ByVal RetBuffSize As Long) As Long


Public Function afCreatePictureFile( _
        vintMode As Integer, _
        vtypeTargetPattern As TYPE_PATTERN_DATA) As Boolean
'************************************************************************
'*  関数名    : Public Function afCreatePictureFile As Boolean
'*  機能概要  : 画像・その他のファイルを作成する
'*  引数　　　: vintMode           : ﾓｰﾄﾞ変数(0:卸/ﾒｰｶｰ登録情報 1:企業登録情報)
'*      　　　: vtypeTargetPattern : 対象ﾊﾟﾀｰﾝ情報
'*  戻り値　　: True:成功 False:失敗
'*  備考      :
'*  更新履歴  : 2009/11/17 Ver 001 版数を001とする By 鈴木
'************************************************************************
    Dim xIdx               As Long
    Dim xJdx               As Long
    Dim xSql               As String
    Dim xstrKeyName        As String
    Dim xarrTableName()    As String
    Dim xarrItemName()     As String
    Dim xarrItemName_Ext() As String
    Dim xarrTemp()         As String
    Dim xstrFileName       As String  'ファイル名(絶対パス含)
    Dim xstrTempWhere      As String
    Dim xintInfoJoinKbn    As Integer
    Dim xFso               As FileSystemObject

On Error GoTo Err_Proc
    
    afCreatePictureFile = False
    
    '----------------------------------------------
    '　ファイルを出力しない設定の場合、処理を抜ける
    '----------------------------------------------
    If vtypeTargetPattern.intImageNamePt = G_CON_IMAGE_FNAME_NONE Then
        afCreatePictureFile = True
        Exit Function
    End If
    
    '========== ログ出力(TXT) ==========
    If vintMode = 0 Then
        Call asPutLog("afCreatePictureFile", "画像・その他ファイル作成処理開始")
    Else
        Call asPutLog("afCreatePictureFile", "画像・その他ファイル作成処理開始(企業登録分)")
    End If
    
    
    '----------------------------------------------
    '　データ取得元のテーブル・項目名、ﾌﾗｸﾞ値を設定
    '----------------------------------------------
    ReDim xarrTableName(2)
    xarrTableName(0) = "M_FDB画像情報"
    xarrTableName(1) = "M_FDB商品情報_品質詳細"
    xarrTableName(2) = "M_FDB商品情報_品質詳細"
    ReDim xarrItemName(2)
    xarrItemName(0) = "画像ファイル"
    xarrItemName(1) = "製造工程図"
    xarrItemName(2) = "品質規格と管理基準"
    ReDim xarrItemName_Ext(3)
    xarrItemName_Ext(0) = "拡張子"
    xarrItemName_Ext(1) = "製造工程図_拡張子"
    xarrItemName_Ext(2) = "品質規格と管理基準_拡張子"
    'ﾓｰﾄﾞに応じて結合キー項目名を設定
    If vintMode = 0 Then
        xstrKeyName = "業者CD"
    Else
        xstrKeyName = "企業CD"
    End If
    '商品情報JOIN区分を設定
    If vintMode = 0 Then
        xintInfoJoinKbn = vtypeTargetPattern.intDLUserKigyoKbn
        If xintInfoJoinKbn = 4 Then
            xintInfoJoinKbn = 3
        End If
    Else
        xintInfoJoinKbn = 4
    End If
    'FileSystemObjectのインスタンス生成
    Set xFso = New FileSystemObject
    
    '----------------------------------------------
    '　データ種別ごとにファイル作成処理を行う
    '----------------------------------------------
    For xIdx = 0 To UBound(xarrTableName)
        
        '出力対象となるファイルのキーデータを取得
        xSql = ""
        xSql = xSql & "SELECT DISTINCT"
        xSql = xSql & "       " & xarrTableName(xIdx) & "." & xstrKeyName
        xSql = xSql & "     , " & xarrTableName(xIdx) & ".メーカーコード"
        xSql = xSql & "     , " & xarrTableName(xIdx) & ".メーカープライベートコード"
        xSql = xSql & "     , " & xarrTableName(xIdx) & ".共通商品コード"
        xSql = xSql & "     , " & xarrTableName(xIdx) & "." & xarrItemName_Ext(xIdx)
        xSql = xSql & "     , M_FDB商品情報_商品基本他.[商品名・短]"
        If xIdx = 0 Then
            '初回(画像ファイル)のみ画像区分を取得
            xSql = xSql & "     , " & xarrTableName(xIdx) & ".画像区分"
        End If
        xSql = xSql & "  FROM WM_FDB商品情報"
        '             ﾜｰｸの商品一覧と商品情報保持テーブルを関連付け
        xSql = xSql & afGetSqlJoinWkToFoodInfo(xintInfoJoinKbn, vtypeTargetPattern.lngDLUserKigyoCd)
        xSql = xSql & "  LEFT JOIN"
        xSql = xSql & "       " & xarrTableName(xIdx) & IIf((vintMode = 0), "", "_企業") & " " & xarrTableName(xIdx)
        xSql = xSql & "    ON M_FDB商品情報_商品基本他." & xstrKeyName & "        = " & xarrTableName(xIdx) & "." & xstrKeyName
        xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカーコード             = " & xarrTableName(xIdx) & ".メーカーコード"
        xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカープライベートコード = " & xarrTableName(xIdx) & ".メーカープライベートコード"
        xSql = xSql & "   AND M_FDB商品情報_商品基本他.共通商品コード             = " & xarrTableName(xIdx) & ".共通商品コード"
        xSql = xSql & " WHERE WM_FDB商品情報.SESSIONID    = '" & vtypeTargetPattern.strWkSessionId & "'"
        xSql = xSql & "   AND WM_FDB商品情報.作成日時     = '" & vtypeTargetPattern.strSearchedWkCreateDate & "'"
        xSql = xSql & "   AND WM_FDB商品情報.企業登録ﾌﾗｸﾞ =  " & CStr(vintMode)
        xSql = xSql & "   AND " & xarrTableName(xIdx) & "." & xarrItemName(xIdx) & " IS NOT NULL"
        'SQL実行
        Select Case cDaoSel2Mem(xSql, xarrTemp)
            Case SQL_NG '【ｴﾗｰ】
                Call asPutDBErrLog("afCreatePictureFile", xSql)
                Exit Function
            Case SQL_SUCCESS '【ﾃﾞｰﾀ有り】
                '取得した出力対象ファイルごとにファイル作成処理を行う
                For xJdx = 0 To UBound(xarrTemp, 2)
                    
                    'ファイル名を設定
                    xstrFileName = ""
                    xstrFileName = xstrFileName & vtypeTargetPattern.strWorkPath & "\"
                    '画像ﾌｧｲﾙ名区分に応じて商品名をファイル名に含める
                    If vtypeTargetPattern.intImageNamePt = G_CON_IMAGE_FNAME_CD_NM Then
                        xstrFileName = xstrFileName & xarrTemp(5, xJdx) & "^"
                    End If
                    xstrFileName = xstrFileName & xarrTemp(1, xJdx) & "^"
                    xstrFileName = xstrFileName & xarrTemp(3, xJdx) & "^"
                    xstrFileName = xstrFileName & xarrTemp(2, xJdx) & "^"
                    '画像区分
                    Select Case xIdx
                        Case 0: xstrFileName = xstrFileName & xarrTemp(6, xJdx)
                        Case 1: xstrFileName = xstrFileName & "G09"
                        Case 2: xstrFileName = xstrFileName & "G10"
                    End Select
                    xstrFileName = xstrFileName & "." & xarrTemp(4, xJdx)
                    
                    'ファイルの存在チェック
                    If (xFso.FileExists(xstrFileName) = True) Then
                        '既にファイルが存在する場合、業者CD(企業CD)を追加した形でファイル名を作り直し
                        xstrFileName = ""
                        xstrFileName = xstrFileName & vtypeTargetPattern.strWorkPath & "\"
                        If vtypeTargetPattern.intImageNamePt = G_CON_IMAGE_FNAME_CD_NM Then
                            xstrFileName = xstrFileName & xarrTemp(5, xJdx) & "^"
                        End If
                        xstrFileName = xstrFileName & xarrTemp(0, xJdx) & "^"
                        xstrFileName = xstrFileName & xarrTemp(1, xJdx) & "^"
                        xstrFileName = xstrFileName & xarrTemp(3, xJdx) & "^"
                        xstrFileName = xstrFileName & xarrTemp(2, xJdx) & "^"
                        Select Case xIdx
                            Case 0: xstrFileName = xstrFileName & xarrTemp(6, xJdx)
                            Case 1: xstrFileName = xstrFileName & "G09"
                            Case 2: xstrFileName = xstrFileName & "G10"
                        End Select
                        xstrFileName = xstrFileName & "." & xarrTemp(4, xJdx)
                    End If
                    
                    'where文の生成
                    xstrTempWhere = ""
                    xstrTempWhere = xstrTempWhere & xstrKeyName & " = " & xarrTemp(0, xJdx)
                    xstrTempWhere = xstrTempWhere & " AND メーカーコード = '" & xarrTemp(1, xJdx) & "'"
                    xstrTempWhere = xstrTempWhere & " AND メーカープライベートコード = '" & xarrTemp(2, xJdx) & "'"
                    xstrTempWhere = xstrTempWhere & " AND 共通商品コード = '" & xarrTemp(3, xJdx) & "'"
                    If xIdx = 0 Then
                        '初回(画像ファイル)のみ画像区分を検索条件に含める
                        xstrTempWhere = xstrTempWhere & " AND 画像区分 = '" & xarrTemp(6, xJdx) & "'"
                    End If
                    '画像ファイルを生成
                    If Not (cfCreateFileFromBinaryDB(xstrFileName, xarrTableName(xIdx) & IIf((vintMode = 0), "", "_企業"), xarrItemName(xIdx), xstrTempWhere)) Then
                        'エラー
                        Call asPutErrLog("afCreatePictureFile")
                        Call asPutErrLog("afCreatePictureFile", "　　ファイル名：" & xstrFileName)
                        Call asPutErrLog("afCreatePictureFile", "　　テーブル名：" & xarrTableName(xIdx) & IIf((vintMode = 0), "", "_企業"))
                        Call asPutErrLog("afCreatePictureFile", "　　項目名    ：" & xarrItemName(xIdx))
                        Call asPutErrLog("afCreatePictureFile", "　　抽出条件  ：" & xstrTempWhere)
                        Exit Function
                    End If
                Next
        End Select
    Next
    
    '正常終了
    Set xFso = Nothing
    afCreatePictureFile = True
    Exit Function
    
Err_Proc:
    '========== エラーログ出力(TXT) ==========
    Set xFso = Nothing
    Call asPutErrLog("afCreatePictureFile")
End Function

Private Function afHtmlDecode(vInputString As String) As String
'************************************************************************
'*  関数名    : afHtmlDecode
'*  機能概要  : 入力文字列に含まれる特殊文字リファレンスをデコードする
'*  引数　　　: vInputString : 入力文字列
'*  戻り値　　: HTMLデコード済み文字列
'*  備考      : 数値文字参照に使われる数値はUnix環境ベースの値なので、Windows環境においてはデコード不可。
'*              対応が必要な文字について、都度変換文字列を追加していくこととする。
'*  更新履歴  : Rev 22.2.9   No.337 商品情報システムでのエラー（文字化け）について by 松尾
'************************************************************************
    Dim xOutputString As String
    xOutputString = vInputString
    
    '全角マイナス「&#8722;」⇒「－」に置き換え
    xOutputString = Replace(xOutputString, "&#8722;", "－")
    
    afHtmlDecode = xOutputString
End Function

Public Function afCreateOutputFile( _
        vtypePatternData As TYPE_PATTERN_DATA, _
        varrOutputFileInfo() As TYPE_OUTPUT_FILE_INFO) As Boolean
'************************************************************************
'*  関数名    : afCreateOutputFile
'*  機能概要  : 出力ﾌｧｲﾙを作成する
'*  引数　　　: vtypePatternData   : 対象ﾊﾟﾀｰﾝ情報
'*      　　　: varrOutputFileInfo : 出力ﾌｧｲﾙ情報配列
'*  戻り値　　: True:成功 False:失敗
'*  備考      :
'*  更新履歴  : 2009/11/17 Ver 001 版数を001とする by 鈴木
'*          　: 2010/07/12 Ver 002 ﾊﾟﾀｰﾝ設定の項目名出力ﾌﾗｸﾞに対応 By 鈴木
'*          　: 2010/07/23 Rev 10.7.23 Finet連携用ﾃﾞｰﾀ抽出に対応 By 土井
'************************************************************************
    Dim xIdx                As Long
    Dim xJdx                As Long
    Dim xKdx                As Long
    Dim xstrFileName        As String  'ファイル名(絶対パス含)
    Dim xFileNum            As Integer 'ファイル番号
    Dim strLine             As String  '出力文字列
    Dim xstrTemp            As String
    
On Error GoTo Err_Proc
    
    afCreateOutputFile = False
    
    '========== ログ出力(TXT) ==========
    Call asPutLog("afCreateOutputFile", "商品情報のﾌｧｲﾙ書出し処理開始")
    
    '出力ﾌｧｲﾙごとに処理を実行
    For xIdx = 0 To UBound(varrOutputFileInfo)
        
        '出力項目が一つ以上あるかつ、対象データが存在する場合のみ処理を実行
        With varrOutputFileInfo(xIdx)
            
            If (.intItemCnt > 0) And (.blnDataExist) Then
                
                '出力ファイルのフルパスを設定(作業用ﾌｫﾙﾀﾞ以下に作成)
                xstrFileName = vtypePatternData.strWorkPath & "\" & .strFileName
                
                '同名ファイルがある場合、削除
                If Not (afDeleteFile(xstrFileName)) Then Exit Function
                
                'ファイルオープン
                xFileNum = FreeFile
                Open xstrFileName For Binary Access Write As xFileNum
                
                'ヘッダ行出力フラグがたっているかつCSV出力の場合、項目名のみの行を最初に出力する
                If vtypePatternData.blnAddHeaderLine And (.intFileType = G_CON_FILE_FORMAT_CSV) Then
                    strLine = ""
                    For xJdx = 0 To UBound(.arrItem)
                        '行文字列に項目名を追加
                        strLine = strLine & IIf(xJdx = 0, "", ",") & .arrItem(xJdx).strItemName
                    Next
                    'Rev 10.7.23 --Finet連携用DLの場合、「登録・更新・削除区分」項目を追加
                    If vtypePatternData.lngKigyoCD = 0 Then
                        strLine = strLine & ",登録・更新・削除区分"
                    End If
                    '文字列末尾に改行コードを付加して書込み
                    strLine = strLine & vbNewLine
                    Put xFileNum, LOF(xFileNum) + 1, strLine
                End If
                
                '商品毎(1行毎)に文字列を出力
                For xJdx = 0 To UBound(.arrInfoData, 2)
                    strLine = ""
                    For xKdx = 0 To UBound(.arrItem)
                        'データ取得
                        xstrTemp = .arrInfoData(xKdx, xJdx)
                        '改行コードを除去
                        xstrTemp = Replace(xstrTemp, vbCrLf, "")
                        'HTMLデコード
                        xstrTemp = afHtmlDecode(xstrTemp)
                        
                        Select Case .intFileType
                            Case G_CON_FILE_FORMAT_CSV  'CSVﾌｧｲﾙ出力の場合
                                '必要な場合ダブルクォートで括る
                                If .arrItem(xKdx).blnDoubleQuart Then
                                    xstrTemp = """" & xstrTemp & """"
                                End If
                                '日付データの場合、"/"を除去
                                If .arrItem(xKdx).blnDateType Then
                                    xstrTemp = Replace(xstrTemp, "/", "")
                                End If
                                '行文字列に追加
                                strLine = strLine & IIf(xKdx = 0, "", ",") & xstrTemp
                                
                            Case G_CON_FILE_FORMAT_DAT  'DATﾌｧｲﾙ出力の場合
                                '念のため指定長よりも長かった場合の処理を入れておく
                                If LenB(StrConv(xstrTemp, vbFromUnicode)) > CInt(.arrItem(xKdx).intMaxLength) Then
                                    xstrTemp = StrConv(LeftB$(StrConv(xstrTemp, vbFromUnicode), .arrItem(xKdx).intMaxLength), vbUnicode)
                                End If
                                If .arrItem(xKdx).intTypeKbn = 1 Then
                                    '文字型の場合、空文字で右埋め
                                    If LenB(StrConv(xstrTemp, vbFromUnicode)) < CInt(.arrItem(xKdx).intMaxLength) Then
                                        Do While LenB(StrConv(xstrTemp, vbFromUnicode)) <> CInt(.arrItem(xKdx).intMaxLength)
                                            xstrTemp = xstrTemp & " "
                                        Loop
                                    End If
                                Else
                                    '数値型の場合、ｾﾞﾛﾌｫｰﾏｯﾄ
                                    If LenB(StrConv(xstrTemp, vbFromUnicode)) < CInt(.arrItem(xKdx).intMaxLength) Then
                                        Do While LenB(StrConv(xstrTemp, vbFromUnicode)) <> CInt(.arrItem(xKdx).intMaxLength)
                                            xstrTemp = "0" & xstrTemp
                                        Loop
                                    End If
                                End If
                                '行文字列に追加
                                strLine = strLine & xstrTemp
                                
                        End Select
                    Next
                    'Rev 10.7.23 --Finet連携用DLの場合、「登録・更新・削除区分=5(新規or更新)」を追加
                    If vtypePatternData.lngKigyoCD = 0 Then
                        strLine = strLine & ",5"
                    End If
                    '文字列末尾に改行コードを付加して書込み
                    strLine = strLine & vbNewLine
                    Put xFileNum, LOF(xFileNum) + 1, strLine
                Next
                
                'ファイルクローズ
                Close xFileNum
            End If
            
        End With
        
    Next
    
    
    '正常終了
    afCreateOutputFile = True
    Exit Function
    
Err_Proc:
    Close xFileNum
    '========== エラーログ出力(TXT) ==========
    Call asPutErrLog("afCreateOutputFile")
End Function



Public Function afCreateFolder(strFolderPath As String) As Boolean
'************************************************************************
'*  関数名    : Public Function afCreateFolder
'*  機能概要  : 指定パスのフォルダを作成する
'*  引数　　　: strFolderPath : フォルダパス文字列
'*  戻り値　　: True:成功 False:失敗
'*  備考      :
'*  更新履歴　: 2009/11/17 Ver 001 版数を001とする By 鈴木
'************************************************************************
    Dim xFso As New FileSystemObject
    Dim strArr() As String
    Dim strTemp As String
    Dim xIdx As Long
    
On Error GoTo Err_Proc
    
    afCreateFolder = False
    
    '入力パスを一度分解
    strArr = Split(strFolderPath, "\")
    
    For xIdx = 0 To UBound(strArr)
        If xIdx = 0 Then
            strTemp = strArr(0) & "\"
        Else
            strTemp = strTemp & "\" & strArr(xIdx)
        End If
        'フォルダが存在しない場合作成
        If Not xFso.FolderExists(strTemp) Then
            Call xFso.CreateFolder(strTemp)
        End If
    Next
    
    Set xFso = Nothing
    
    '正常終了
    afCreateFolder = True
    Exit Function
Err_Proc:
    Set xFso = Nothing
    '========== エラーログ出力(TXT) ==========
    Call asPutErrLog("afCreateFolder")
End Function

Public Function afDeleteFolder(strForderPath As String) As Boolean
'************************************************************************
'*  関数名    : Public Function afDeleteFolder
'*  機能概要  : 指定フォルダが存在する場合削除
'*  引数　　　: strForderPath : フォルダパス
'*  戻り値　　: True:成功 False:失敗
'*  備考      :
'*  更新履歴　: 2009/11/17 Ver 001 版数を001とする By 鈴木
'************************************************************************
    Dim xFso As New FileSystemObject
    
On Error GoTo Err_Proc
    
    afDeleteFolder = False
    
    'フォルダが存在する場合、削除実行
    If xFso.FolderExists(strForderPath) Then
        Call xFso.DeleteFolder(strForderPath)
    End If
    
    Set xFso = Nothing
    
    '正常終了
    afDeleteFolder = True
    Exit Function
Err_Proc:
    Set xFso = Nothing
    '========== エラーログ出力(TXT) ==========
    Call asPutErrLog("afDeleteFolder")
End Function

Public Function afDeleteFile(strFilePath As String) As Boolean
'************************************************************************
'*  関数名    : Public Function afDeleteFile
'*  機能概要  : 指定ファイルが存在する場合削除
'*  引数　　　: strFilePath : ファイルパス
'*  戻り値　　: True:成功 False:失敗
'*  備考      :
'*  更新履歴　: 2009/11/17 Ver 001 版数を001とする By 鈴木
'************************************************************************
    Dim xFso As New FileSystemObject
    
On Error GoTo Err_Proc
    
    afDeleteFile = False
    
    'ファイルが存在する場合、削除実行
    If xFso.FileExists(strFilePath) Then
        Call xFso.DeleteFile(strFilePath)
    End If
    
    Set xFso = Nothing
    
    '正常終了
    afDeleteFile = True
    Exit Function
Err_Proc:
    Set xFso = Nothing
    '========== エラーログ出力(TXT) ==========
    Call asPutErrLog("afDeleteFile")
End Function

Public Function afCompressFilesToLZH( _
        vtypePgInfo As TYPE_PG_INFO, _
        ByRef rtypePatternData As TYPE_PATTERN_DATA) As Boolean
'************************************************************************
'*  関数名    : Public Function afCompressFilesToLZH
'*  機能概要  : 対象ﾊﾟﾀｰﾝの作成ﾌｧｲﾙの圧縮処理を実行
'*  引数　　　: vtypePgInfo      : ﾌﾟﾛｸﾞﾗﾑ情報
'*      　　　: rtypePatternData : DLパターン情報(OUT)
'*  戻り値　　: True:成功 False:失敗
'*  備考      :
'*  更新履歴　: 2009/11/17 Ver 001 版数を001とする By 鈴木
'************************************************************************
    Dim strRet As String * 255
    Dim strSend As String
    Dim lngResult As Long
    
On Error GoTo Err_Proc
    
    afCompressFilesToLZH = False
    
    '========== ログ出力(TXT) ==========
    Call asPutLog("afCompressFilesToLZH", "ファイル圧縮処理開始")
    
    With rtypePatternData
        
        '出力ﾌｧｲﾙ名を設定(企業CD + 圧縮時日時)
        .strOutputFileName = Right("00000000" & CStr(.lngDLUserKigyoCd), 8) & Format(Now(), "yyyymmddhhnnss") & ".LZH"
        
        '出力ﾌｧｲﾙのﾌﾙﾊﾟｽを設定
        If vtypePgInfo.blnTaskStartFlg Then
            'タスク起動時(FDB出力ﾊﾟｽ + 出力ﾌｧｲﾙ名)
            .strOutputFileFullPath = .strFDBOutputPath & "\" & .strOutputFileName
            'FDB出力ﾊﾟｽが存在しない場合作成
            If Not afCreateFolder(.strFDBOutputPath) Then
                'ﾌｫﾙﾀﾞ作成エラー
                Call asPutErrLog("afCompressFilesToLZH", "出力先ﾌｫﾙﾀﾞの作成に失敗しました[" & .strFDBOutputPath & "]")
                Exit Function
            End If
        Else
            'ASP起動時(ﾜｰｸﾊﾟｽ + 出力ﾌｧｲﾙ名)
            .strOutputFileFullPath = .strWorkPath & "\" & .strOutputFileName
        End If
        
        '既に対象ﾌｧｲﾙが存在する場合削除
        Call afDeleteFile(.strOutputFileFullPath)
        
        '圧縮処理実行(一時ﾌｫﾙﾀﾞ以下のﾌｧｲﾙを対象)
        strSend = "a " & .strOutputFileFullPath & " " & .strWorkPath & "\*.*"
        lngResult = Unlha(0, strSend, strRet, 255)
        If (lngResult <> 0) Then
            '圧縮処理エラー
            Exit Function
        End If
        
    End With
    
    '正常終了
    afCompressFilesToLZH = True
    Exit Function
Err_Proc:
    '========== エラーログ出力(TXT) ==========
    Call asPutErrLog("afCompressFilesToLZH")
End Function
