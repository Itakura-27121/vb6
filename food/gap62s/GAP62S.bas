Attribute VB_Name = "mGAP62S"
'************************************************************************
'*  ファイル名  : GAP62S
'*  機能概要    : TECPOS(ST-70/ST-700)データ更新
'*  備考        : ★改修完了時は再取込用のexe（GAP62S_解凍後Msg有.exe）も作成してください！★
'*              :【作成方法】
'*              : mPOS.basのafThawSevenZipの下記ソースのコメント化を解除する
'*              :　"MsgBox ("解凍完了。ファイルを入れ替えてください！")"
'*              :
'*  更新履歴    : Rev 17.6.7   No.16_098 売上速報対応(TECPOS)(s-579) GAP620を元に新規作成 by 西野
'*              : Rev 18.3.1   No.17_067 TEC_POS　サーバ優先時の仕様変更(s-721) by 西野
'*              : Rev 19.8.14  No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 吉村み
'*              : Rev 19.10.30 No.19_038 売上の出金データ｛テックPOS（ST-98F）｝の税区分種別に自動的に「０」をセットしたい。(s-1010) by 吉村み
'************************************************************************
Option Explicit

'◆◆◆　定数定義  ◆◆◆
Private Const apPosMaker = "TECPOS2_SOKUHOU" 'POSﾒｰｶｰ(INI項目名称)
Private Const CON_URIAGE  As Integer = 9     '日別売上(ZTOTAL.CSV)
Private Const CON_MENU  As Integer = 3       'ﾒﾆｭｰ別売上(ZITEM.CSV)
Private Const CON_JIKAN  As Integer = 5      '時間帯別売上(ZTIME.CSV)
Private Const CON_TTOTAL As Integer = 20     '合計ﾄﾗﾝｻﾞｸｼｮﾝ(TTOTAL.CSV)
Private Const P_CON_FLG_OFF = 0
Private Const P_CON_FLG_ON = 1
Private Const CON_ORIGIN_TIMEOUT = 600
Private Const CON_DRIVE_NAME = "M:\"         'ﾄﾞﾗｲﾌﾞ名
Public Const CON_STATUS_NG As String = "8"   '異常終了
Public Const CON_STATUS_OK As String = "9"   '正常終了
Public Const CON_RUNFILENAME As String = "RunningGAP62S.TXT" '処理中ﾌｧｲﾙ

'◆◆◆　変数定義  ◆◆◆
Public aptypeParam          As G_TYPE_ARGUMENT
Public Type G_TYPE_ARGUMENT
    intParamFlg         As Integer           'コマンドライン引数有無
    strSessionId        As String            'セッションID
    strSakuseiDate      As String            '作成日時
    strServerName       As String            'サーバー名
    lngKigyoCd          As Long              '企業CD
    lngTenpoCd          As Long              '店舗CD
End Type

Private xTimeMinute As Integer               '時間区切り（0分、30分）
Private agstrCsvData() As String             'DATA一時保存配列
Private apstrSysDate As String               '更新日付
Private xFreefile As Integer                 'ﾌｧｲﾙﾅﾝﾊﾞｰ
Private xIdx As Integer                      'ｶｳﾝﾀ
Private xFileNm As String                    'ﾌｧｲﾙ名称
Private pFile As String
Private xFilelength As Long
Private pTenko As Integer
Private aplngGyo As Long

'ヘッダー情報格納変数
Private xKigyoCD    As Long                 '企業CD
Private xTenpoCd    As Integer              '店舗CD
Private xPOSType    As Integer              'POSﾀｲﾌﾟ
Private xPOSNo      As Integer              'POS№
Private xDataKubun  As String               'データ種別
Private xEigyoYMD   As String               '営業日
Private xKoushinYMD As String               '更新日付
Private xZct        As Long                 '精算回数
Private xSokuhouYMD As String               '速報ﾃﾞｰﾀ作成日時

Private agErrFlg As String                  'ｴﾗｰ発生ﾌﾗｸﾞ

'売上取込設定画面の選択値により取込可否を判定
Private apintJikanInputFlg       As Integer '時間別取込ﾌﾗｸﾞ
Private apintMenuInputFlg        As Integer 'ﾒﾆｭｰ別取込ﾌﾗｸﾞ
Private apintServerFirstFlg      As Integer 'ｻｰﾊﾞｰ優先ﾌﾗｸﾞ
Private apintJikanbetuZeiFlg     As Integer '時間別税ﾌﾗｸﾞ(0:税込み、1:税抜き)
Private apintJikanNebikiFlg      As Integer '時間別値引ﾌﾗｸﾞ(0:値割引後、1:値割引前)
Private apblnLatestSokuhouFlg    As Boolean '営業日単位の最新速報ﾃﾞｰﾀ登録ﾌﾗｸﾞ

Public agTaisyoKigyoTenpoCD() As String     '取込対象企業店舗用配列
Public apRunFileName As String              '処理中ﾌｧｲﾙ
Private apCmdLineFlg  As Boolean            'ｺﾏﾝﾄﾞﾗｲﾝ引数まで処理が正常しているかどうかの判定
Public apIntTorikomiStatus As Integer       'WTA_売上速報.取込処理ｽﾃｰﾀｽ(0:取込ボタン非表示 8:異常終了 9:正常終了)

Private Type P_TYPE_MENU                    'ﾒﾆｭｰﾏｽﾀ情報
    intMenuBumonCd     As Integer           'ﾒﾆｭｰ部門CD
    strMenuName        As String            'ﾒﾆｭｰ名称
    lngBaika           As Long              '売価
    lngGenka           As Long              '原価
    strMenuBumonName   As String            'ﾒﾆｭｰ部門名称
    intMenuGroupCd     As Integer           'ﾒﾆｭｰｸﾞﾙｰﾌﾟCD
    strMenuGroupName   As String            'ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称
    intMenuExistFlg    As Integer           'ﾒﾆｭｰ存在ﾌﾗｸﾞ
End Type

Private Sub Main()
'******************************************************************************
'* 関数名　　: Main()
'* 機能概要　: ﾒｲﾝ処理
'* 引数　　　: 無し
'* 戻り値　　: 無し
'* 備考　　　: GAP620.bas【Main】/POS.bas【cPosMainKobetu】を元に作成
'* 更新履歴　: Rev 17.6.7 No.16_098 売上速報対応(TECPOS)(s-579) 新規作成 by 西野
'******************************************************************************
    Dim xarrCmdLine() As String             'ｺﾏﾝﾄﾞﾗｲﾝ引数の配列
    Dim xKigyoTenpoIndex As Integer
    Dim xIndex As Integer
    Dim xblnZtableTourokuFlg As Boolean     '1件でもZ系への取込が行われている場合の判定ﾌﾗｸﾞ
    Dim xblnAtableTourokuFlg As Boolean     'A系への取込が行われている場合の判定ﾌﾗｸﾞ
    Dim xRow As Long

    apIntTorikomiStatus = CON_STATUS_NG
        
    '----------------------------------------------
    '　ログ出力フラグの値をINIファイルから取得
    '----------------------------------------------
    agLogFlg = Trim(INIGetSettingString("LOG", "GAP62S", CurDir & "\CONST.INI"))
    If agLogFlg = "" Then agLogFlg = "0"
    
    '----------------------------------------------
    '　POS情報取得
    '----------------------------------------------
    Call asPosIniGet(apPosMaker)
    apstrStartTime = Format(Now, "yyyy/mm/dd hh:nn:ss")     '開始時間
    Call csPutLog("Main", "処理開始", agPosExeID, CInt(agLogFlg))
    
    '----------------------------------------------
    '　DB接続
    '----------------------------------------------
    If Not (cfConnectDatabase) Then
        Call csPutLog("cfConnectDatabase", "ﾃﾞｰﾀﾍﾞｰｽ接続ｴﾗｰ", "Err_" & agPosExeID)
        Exit Sub
        End
    End If
    agstrDBError = "正常終了"
    agFmtError = True   '初期化(ﾃﾞｰﾀ不備ﾌﾗｸﾞ)
    agRunFileError = True
    adoConn.CommandTimeout = CON_ORIGIN_TIMEOUT
    
    '----------------------------------------------
    '　引数取得
    '----------------------------------------------
     Call csPutLog("Main", "引数：" & Command(), agPosExeID, agLogFlg)
    '引数無：バッチ処理
    If Trim(Command()) = "" Then
        
        '二重起動チェック
        If Not cAppDupChk() Then
            agstrDBError = "二重起動チェックＮＧ"
            Call csErrorSet(agstrDBError, agSysError(), "Main")
            GoTo EXIT_PROC
        End If
        With aptypeParam
            .intParamFlg = "0"
            .strSessionId = cWrapString("", 20)
            .strSakuseiDate = cWrapString("", 19)
            .strServerName = cWrapString("", 20)
            .lngKigyoCd = "0"
            .lngTenpoCd = "0"
        End With

    Else
    '引数有：ASP起動
        
        xarrCmdLine = Split(Replace(Command, Chr(34), ""), " ")
        '引数の内容チェック
        If Not afCheckCmdLine(xarrCmdLine, apCmdLineFlg) Then
            GoTo EXIT_PROC
        End If
        With aptypeParam
            .intParamFlg = "1"
            .strSessionId = cWrapString(Replace(Trim(xarrCmdLine(0)), "'", ""), 20)
            .strSakuseiDate = cWrapString(Trim(xarrCmdLine(1)) & " " & Trim(xarrCmdLine(2)), 19)
            .strServerName = cWrapString(Trim(xarrCmdLine(3)), 20)
            .lngKigyoCd = CLng(Trim(xarrCmdLine(4)))
            .lngTenpoCd = CLng(Trim(xarrCmdLine(5)))
        End With

    End If
    
    '----------------------------------------------
    '　対象企業店舗の取得
    '----------------------------------------------
    If Not afGetTaisyoKigyoTenpoCD(agTaisyoKigyoTenpoCD) Then
        GoTo EXIT_PROC
    End If
    
    '----------------------------------------------
    '　コントロールマスタの取得
    '----------------------------------------------
    If Not afGetInfo Then
        GoTo EXIT_PROC
    End If
    
    '----------------------------------------------
    '　対象企業店舗分ループ処理
    '----------------------------------------------
    For xIndex = 0 To UBound(agTaisyoKigyoTenpoCD, 2)
        
        'マスタ存在チェック
        If afCheckKigyoTenpoM(agTaisyoKigyoTenpoCD(0, xIndex), agTaisyoKigyoTenpoCD(1, xIndex)) Then
            
            'M_売上ﾃﾞｰﾀ取込管理の取得
            If afGetDataImportPath(agTaisyoKigyoTenpoCD(0, xIndex), agTaisyoKigyoTenpoCD(1, xIndex)) Then
                
                xblnZtableTourokuFlg = False
                xblnAtableTourokuFlg = False
                apblnLatestSokuhouFlg = False
                'フォルダ存在チェック
                If afCheck_SokuhouFolder(agstrTorikomiKanriArray(2, 0)) Then
                
                    '■■処理中ファイルのセット■■
                    If afSetRunFile Then
                        
                        agstrSyoriKigyo = agTaisyoKigyoTenpoCD(0, xIndex)
                        agstrSyoriTenpo = agTaisyoKigyoTenpoCD(1, xIndex)
                        agstrSyoriKigyoName = agTaisyoKigyoTenpoCD(2, xIndex)
                        agstrSyoriTenpoName = agTaisyoKigyoTenpoCD(3, xIndex)
                        agPosDataPath = agstrTorikomiKanriArray(2, 0) & "\"
                        agPosDataBkupPath = agPosDataPath & "bkup\"
        
                        'ファイルを解凍・更新(Lha)
                        Call afLhaKaitou(xblnZtableTourokuFlg)
                    
                        'Z系からA系へDB登録実行
                        If xblnZtableTourokuFlg Then
                            If Not (afZWkToDB(xblnAtableTourokuFlg)) Then
                                Call csErrorSet(agstrDBError, agSysError(), "Main")       'ASPITﾒｰﾙ設定
                            End If
                        End If

                        '■■処理中ファイルの削除■■
                        If afDeleteRunfile Then
                            If xblnAtableTourokuFlg Then
                                '■□画面用:(WTA_売上速報.取込処理ｽﾃｰﾀｽ正常終了)
                                apIntTorikomiStatus = CON_STATUS_OK
                            End If
                        End If
                    End If
                
                End If
            
            End If
        End If
    Next
        
    '----------------------------------------------
    '　終了処理
    '----------------------------------------------
EXIT_PROC:
    '----------------------------------------------
    '　メール送信(バッチ起動の場合のみ)
    '----------------------------------------------
    apstrEndTime = Format(Now, "yyyy/mm/dd hh:nn:ss")
    If Trim(Command()) = "" Then
        'POSﾃﾞｰﾀ集信ｾﾝﾀｰへﾒｰﾙ送信
        Erase apstrMail
        Call asSetMailData(agPosCenterNm, "", apstrPosMail, agDatError(), 1)
        'ASPITへﾒｰﾙ送信
        Erase apstrMail
        Call asSetMailData("", "", apstrAspitMail, agSysError(), 0)
        Erase agDatError
        Erase agSysError
    End If
    agFmtError = True     '初期化(ﾃﾞｰﾀ不備ﾌﾗｸﾞ)
    agRunFileError = True
    '----------------------------------------------
    '　バッチ管理Fへの登録(バッチ起動の場合のみ)
    '----------------------------------------------
    If Trim(Command()) = "" Then
        Call csInsBatchLog(Left(agPosExeID, 6), apstrStartTime, apstrEndTime, agstrDBError)
    End If
    '----------------------------------------------
    '　WTA_売上速報への取込処理更新(画面起動の場合のみ)
    '----------------------------------------------
    If Trim(Command()) <> "" Then
        Call asUpdate_WTA_Urisoku
    End If
    '----------------------------------------------
    '　DB接続解除
    '----------------------------------------------
    Call cfCloseDatabase
    Call csPutLog("Main", "処理終了", agPosExeID, CInt(agLogFlg))
End Sub

Public Function cfDatSyori(ByVal xLha As String, pFile As String) As Boolean
'************************************************************************
'*  関数名　　: cfDatSyori()
'*  機能概要　: CSVﾌｧｲﾙのﾃﾞｰﾀ処理
'*  引数　　　: xLha : 処理対象Lhaファイル名
'*            : pFile: 処理対象CSVファイル名
'*  戻り値　　: 正常：True 異常：False
'*  備考　　　:
'*  更新履歴　: Rev 17.6.7 No.16_098 売上速報対応(TECPOS)(s-579) GAP620を元に新規作成 by 西野
'************************************************************************
    Dim xData As String
    Dim xTranFlg As String      'トラン判定フラグ(0:トランザクション無し 1:トランザクション中 2:ロールバック発生)
    Dim xErrFlg  As String      'エラー判定フラグ
    Dim xIdxCnt As Integer      ' データ項目数(読み込み行分)

    On Error GoTo Error_Proc

    Call csPutLog("cfDatSyori", "CSV→配列　ﾌｧｲﾙ名【" & pFile & "】", agPosExeID, CInt(agLogFlg))

    xTranFlg = 0
    xErrFlg = 0
    agErrFlg = 0

    ' 処理対象ファイルをオープン
    xFreefile = FreeFile
    xFileNm = agPosDataPath & pFile
    Open xFileNm For Input As xFreefile

    'ファイルサイズ取得
    xFilelength = LOF(xFreefile)
    'データ存在チェック
    If xFilelength = 0 Then
        Close #xFreefile
        Exit Function
    End If

    '1行目(ヘッダ行)を読み込み
    Line Input #xFreefile, xData
    ' 読み込み行番号カウンタに初期値を設定
    aplngGyo = 1

    'CSVファイルを配列へ(Header行)
    If Not (afHeadCsvToArray(xData)) Then
        agstrDBError = pFile & "：データフォーマットエラー" & " " & aplngGyo & "行目"
        'ﾒｰﾙ設定
        Call csErrorSet(agstrDBError, agDatError(), "cfDatSyori")
        GoTo Error_Warn
    End If
    
    xKigyoCD = agstrSyoriKigyo
    xTenpoCd = agstrSyoriTenpo

    ' POS種別
    xPOSType = 1  '' とりあえず暫定で設定してみる　"ST-70系"
    ' POS番号
    xPOSNo = CInt(agstrCsvData(2))
    ' 売上日(営業日付)
    xEigyoYMD = CStr(agstrCsvData(3))
    xEigyoYMD = Left(xEigyoYMD, 4) & "/" & Mid(xEigyoYMD, 5, 2) & "/" & Right(xEigyoYMD, 2)
    ' 日計精算日付時刻
    xKoushinYMD = CStr(agstrCsvData(4))
    If Len(xKoushinYMD) = 12 Then
        xKoushinYMD = Left(xKoushinYMD, 4) & "/" & Mid(xKoushinYMD, 5, 2) & "/" & Mid(xKoushinYMD, 7, 2) & " " & _
                      Mid(xKoushinYMD, 9, 2) & ":" & Right(xKoushinYMD, 2)
    Else
        'バッチ開始時間をセット(YYYY/MM/DD HH:MM)
        xKoushinYMD = Format(apstrStartTime, "yyyy/mm/dd hh:mm")
    End If
    If Not (IsDate(xKoushinYMD)) Then
        '日付として妥当でない場合、バッチ開始日付をセット
        xKoushinYMD = Format(apstrStartTime, "yyyy/mm/dd hh:mm")
    End If
    ' 日計精算回数
    xZct = CInt(agstrCsvData(5))
    ' 速報ﾃﾞｰﾀ作成日時
    xSokuhouYMD = Mid(xLha, 6, 4) & "/" & Mid(xLha, 10, 2) & "/" & Mid(xLha, 12, 2) & " " & _
                Mid(xLha, 14, 2) & ":" & Mid(xLha, 16, 2) & ":" & Mid(xLha, 18, 2)
                
    ' 2行目は項目名行なので読み飛ばし
    Line Input #xFreefile, xData
    aplngGyo = aplngGyo + 1

    xTimeMinute = 0
    ' 処理ファイル名称から処理データ区分を設定
    Select Case UCase(pFile)
        Case "ZTOTAL.CSV"
            ' データ種別を設定
            xDataKubun = CON_URIAGE
            ' 項目数を設定
            xIdxCnt = 13
        Case "ZITEM.CSV"
            ' データ種別を設定
            xDataKubun = CON_MENU
            ' 項目数を設定
            xIdxCnt = 195
        Case "ZTIME.CSV"
            ' データ種別を設定
            xDataKubun = CON_JIKAN
            ' 項目数を設定
            xIdxCnt = 63
        Case "TTOTAL.CSV"
            ' データ種別を設定
            xDataKubun = CON_TTOTAL
            ' 項目数を設定
            xIdxCnt = 183
            
        Case Else
            GoTo Next_Rec
    End Select

    If EOF(xFreefile) = True Then GoTo Next_Rec
    
    ' 次行(3行目)を読み込み
    Line Input #xFreefile, xData
    aplngGyo = aplngGyo + 1

    '読み込み行(3行目以降)の内容を配列へ格納
    If Not (afCsvToArray(xData, xIdxCnt)) Then
        GoTo Next_Rec
    End If

    ' トランザクション開始
    adoConn.BeginTrans
    xTranFlg = 1
    xErrFlg = 0

    '配列からWkへ
    If CInt(xDataKubun) = CON_URIAGE Then
        If Not (afInsWKUriage()) Then
            xErrFlg = 1
            GoTo Next_Rec
        End If
    End If
        
    '最新の速報ﾃﾞｰﾀの場合のみ登録実行
    If apblnLatestSokuhouFlg Then
        Select Case CInt(xDataKubun)
            Case CON_MENU
                If Not (afInsWKMenu()) Then
                    xErrFlg = 1
                    GoTo Next_Rec
                End If
            Case CON_JIKAN
                If Not (afInsWKJikan()) Then
                    xErrFlg = 1
                    GoTo Next_Rec
                End If
            Case CON_TTOTAL
                If Not afInsZTTOTAL() Then
                    xErrFlg = 1
                    GoTo Next_Rec
                End If
        End Select
    End If

Next_Rec:
    Close xFreefile

    If xTranFlg = 1 Then
        ' トランザクション発生中ならば
        If xErrFlg = 1 Then
            ' エラー発生ならば
            adoConn.RollbackTrans
            xTranFlg = 2
            xErrFlg = 0
        Else
            adoConn.CommitTrans
        End If
    End If

    ' 正常処理されているならば
    If agErrFlg = 0 Then
        cfDatSyori = True
    End If
    
    Exit Function

'☆☆☆　異常処理  ☆☆☆
Error_Proc:
    agstrDBError = pFile & "：データフォーマットエラー" & " " & aplngGyo & "行目"
    'ﾒｰﾙ設定
    Call csErrorSet(agstrDBError, agDatError(), "cfDatSyori")
    'TECコンタクトセンターに警告を出す
    agFmtError = False

    '例外系の場合も次行へ
    xErrFlg = 1
    agErrFlg = 1
    Resume Next_Rec

'☆☆☆　異常処理(致命的エラー)  ☆☆☆
Error_Warn:
    'トラン中の場合、ロールバック
    If xTranFlg = 1 Then
        adoConn.RollbackTrans   'ﾛｰﾙﾊﾞｯｸ
    End If
    Close xFreefile
    'TECコンタクトセンターに警告を出す
    agFmtError = False
End Function

Private Function afHeadCsvToArray(xData As String) As Boolean
'************************************************************************
'*  関数名　　: afHeadCsvToArray()
'*  機能概要　: CSV → 配列(ヘッダー情報取得)
'*  引数　　　: xData: 読み込みデータ文字列
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: Rev 17.6.7 No.16_098 売上速報対応(TECPOS)(s-579) 新規作成 by 西野
'************************************************************************
Dim apintindex As Long
Dim xField As Long

On Error GoTo Error_Proc

    afHeadCsvToArray = False

    xField = 0
    Erase agstrCsvData
    ReDim agstrCsvData(xField)

    For apintindex = 0 To Len(xData)
        ' ','を見つけた場合は配列の要素数を拡張
        If Mid(xData, apintindex + 1, 1) = Chr(44) Then
            xField = xField + 1
            ReDim Preserve agstrCsvData(xField)
        Else
            agstrCsvData(xField) = agstrCsvData(xField) & Mid(xData, apintindex + 1, 1)
        End If
    Next

    afHeadCsvToArray = True
Exit Function

'☆☆☆　異常処理  ☆☆☆
Error_Proc:
    agstrDBError = Replace(Err.Description, "'", "")
    agstrDBError = agstrDBError & " " & aplngGyo & "行目"
    Call csErrorSet(agstrDBError, agSysError())     'ASPITﾒｰﾙ設定
End Function

Private Function afCsvToArray(xData As String, xFldNum As Integer) As Boolean
'************************************************************************
'*  関数名　　: afCsvToArray()
'*  機能概要　: CSV → 配列
'*  引数　　　: xData:読み込みデータ文字列 xFldNum:データ格納配列
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: Rev 17.6.7 No.16_098 売上速報対応(TECPOS)(s-579) 新規作成 by 西野
'************************************************************************
    Dim i As Integer
    Dim j As Integer
    Dim xTempStr As String
    Dim xRecCnt As Long
    Dim xFldCnt As Integer

    On Error GoTo Error_Proc
    afCsvToArray = False

    Erase agstrCsvData

    xTempStr = ""
    xRecCnt = 2
    xFldCnt = 0

    Do
        ReDim Preserve agstrCsvData(xFldNum, xRecCnt)
        For i = 1 To Len(xData)
            Select Case Mid(xData, i, 1)
                Case Chr(34)    'ダブルクォーテーション
                    For j = i + 1 To Len(xData)
                        If Mid(xData, j, 1) = Chr(34) Then
                            j = j + 1
                            If j <= Len(xData) Then
                                If Mid(xData, j, 1) = Chr(34) Then
                                    'ダブルクォーテーションを加える
                                    xTempStr = xTempStr & Chr(34)
                                Else
                                    '現フィールド終了
                                    agstrCsvData(xFldCnt, xRecCnt) = xTempStr
                                    xFldCnt = xFldCnt + 1
                                    xTempStr = ""
                                    i = j
                                    Exit For
                                End If
                            Else
                                '現フィールド終了
                                agstrCsvData(xFldCnt, xRecCnt) = xTempStr
                                xFldCnt = xFldCnt + 1
                                xTempStr = ""
                                i = j
                                Exit For
                            End If
                        Else
                            xTempStr = xTempStr & Mid(xData, j, 1)
                        End If
                    Next
                Case Chr(44)    'カンマ
                    agstrCsvData(xFldCnt, xRecCnt) = xTempStr
                    If xFldCnt = xFldNum Then Exit For
                    xFldCnt = xFldCnt + 1
                    xTempStr = ""
                Case Else
                    'その他
                    xTempStr = xTempStr & Mid(xData, i, 1)
            End Select
        Next

        agstrCsvData(xFldCnt, xRecCnt) = xTempStr

        If EOF(xFreefile) = True Then Exit Do

        '次行読込
        Line Input #xFreefile, xData
        aplngGyo = aplngGyo + 1
        xTempStr = ""
        xRecCnt = xRecCnt + 1
        xFldCnt = 0
    Loop

    afCsvToArray = True
Exit Function

'☆☆☆　異常処理  ☆☆☆
Error_Proc:
    agstrDBError = Replace(Err.Description, "'", "")
    agstrDBError = agstrDBError & " " & aplngGyo & "行目"
    Call csErrorSet(agstrDBError, agSysError())
End Function

Private Function afInsWKUriage() As Boolean
'************************************************************************
'*  関数名　　: afInsWKUriage()
'*  機能概要　: 配列 → DB(日別売上)
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: Rev 17.6.7   No.16_098 売上速報対応(TECPOS)(s-579) 新規作成 by 西野
'*            : Rev 19.8.14  No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 吉村み
'************************************************************************
Dim xUriageNendo As Integer     '売上年度
Dim xWeekCd As Currency         '週CD
Dim xHolidayKbn As Integer      '休日区分
Dim xPosNm As String            'POSﾀｲﾌﾟ名称
Dim xCnt As Integer
Dim xTemp As Variant
Dim xRow As Long
Dim xErrStr As String       'エラー文言
Dim xIdx_ReducedTaxRateKingaku As Integer

On Error GoTo Error_Proc

    afInsWKUriage = False

    'POSタイプ
    ' 天候
    pTenko = agstrCsvData(3, 169)
    ' POS名称
    xPosNm = "ST70系"

    Call csPutLog("afInsWKUriage", "配列→Z_速報_TEC取引別精算　企業【" & xKigyoCD & "】店舗【" & xTenpoCd & "】売上日【" & xEigyoYMD & "】POSタイプ【" & xPosNm & "】", agPosExeID, CInt(agLogFlg))

    'Z_速報_TEC取引別精算を開く
    dbSQL = "SELECT 企業CD FROM Z_速報_TEC取引別精算 "
    dbSQL = dbSQL & "WHERE 作成日時  = " & aptypeParam.strSakuseiDate
    dbSQL = dbSQL & " AND SESSIONID  = " & aptypeParam.strSessionId
    dbSQL = dbSQL & " AND サーバー名 = " & aptypeParam.strServerName
    dbSQL = dbSQL & " AND 企業CD = " & xKigyoCD
    dbSQL = dbSQL & " AND 店NO = " & xTenpoCd
    dbSQL = dbSQL & " AND 営業日付 = '" & xEigyoYMD & "'"
    dbSQL = dbSQL & " AND 速報ﾃﾞｰﾀ作成日時 >='" & xSokuhouYMD & "'"
    adoConn.CommandTimeout = CON_ORIGIN_TIMEOUT
    adoConn.Execute dbSQL, xCnt

    If xCnt = 0 Then
        xRow = cGetArrayCount(agstrCsvData) - 1
        If xRow >= 0 Then
            If GetDateData(xEigyoYMD, xUriageNendo, xWeekCd, xHolidayKbn, xKigyoCD) Then
                dbSQL = "INSERT INTO Z_速報_TEC取引別精算 ("
                dbSQL = dbSQL & "作成日時,"
                dbSQL = dbSQL & "SESSIONID,"
                dbSQL = dbSQL & "サーバー名,"
                dbSQL = dbSQL & "速報データ作成日時,"
                dbSQL = dbSQL & "企業CD,"
                dbSQL = dbSQL & "営業日付,"
                dbSQL = dbSQL & "売上年度,"
                dbSQL = dbSQL & "週CD,"
                dbSQL = dbSQL & "曜日区分,"
                dbSQL = dbSQL & "休日区分,"
                dbSQL = dbSQL & "天候,"
                dbSQL = dbSQL & "店NO,"
                dbSQL = dbSQL & "REGNO,"
                dbSQL = dbSQL & "日付,"
                dbSQL = dbSQL & "時刻,"
                dbSQL = dbSQL & "日計ZCT,"
                dbSQL = dbSQL & "奉仕料1客数,奉仕料1金額,"
                dbSQL = dbSQL & "奉仕料2客数,奉仕料2金額,"
                dbSQL = dbSQL & "売上2金額,"
                dbSQL = dbSQL & "割引1回数,割引1金額,"
                dbSQL = dbSQL & "割引2回数,割引2金額,"
                dbSQL = dbSQL & "割引3回数,割引3金額,"
                dbSQL = dbSQL & "割引4回数,割引4金額,"
                dbSQL = dbSQL & "割引5回数,割引5金額,"
                dbSQL = dbSQL & "割引6回数,割引6金額,"
                dbSQL = dbSQL & "割引7回数,割引7金額,"
                dbSQL = dbSQL & "割引8回数,割引8金額,"
                dbSQL = dbSQL & "割引9回数,割引9金額,"
                dbSQL = dbSQL & "割引10回数,割引10金額,"
                dbSQL = dbSQL & "割引11回数,割引11金額,"
                dbSQL = dbSQL & "割引12回数,割引12金額,"
                dbSQL = dbSQL & "割引13回数,割引13金額,"
                dbSQL = dbSQL & "割引14回数,割引14金額,"
                dbSQL = dbSQL & "割引15回数,割引15金額,"
                dbSQL = dbSQL & "端数値引回数,端数値引金額,"
                dbSQL = dbSQL & "純売上総客数,純売上金額,"
                dbSQL = dbSQL & "総売上総組数,"
                dbSQL = dbSQL & "計1回数,計1金額,"
                dbSQL = dbSQL & "計2回数,計2金額,"
                dbSQL = dbSQL & "計3回数,計3金額,"
                dbSQL = dbSQL & "計4回数,計4金額,"
                dbSQL = dbSQL & "計5回数,計5金額,"
                dbSQL = dbSQL & "計6回数,計6金額,"
                dbSQL = dbSQL & "計7回数,計7金額,"
                dbSQL = dbSQL & "計8回数,計8金額,"
                dbSQL = dbSQL & "計9回数,計9金額,"
                dbSQL = dbSQL & "計10回数,計10金額,"
                dbSQL = dbSQL & "計11回数,計11金額,"
                dbSQL = dbSQL & "計12回数,計12金額,"
                dbSQL = dbSQL & "計13回数,計13金額,"
                dbSQL = dbSQL & "計14回数,計14金額,"
                dbSQL = dbSQL & "計15回数,計15金額,"
                dbSQL = dbSQL & "計16回数,計16金額,"
                dbSQL = dbSQL & "計17回数,計17金額,"
                dbSQL = dbSQL & "計18回数,計18金額,"
                dbSQL = dbSQL & "計19回数,計19金額,"
                dbSQL = dbSQL & "計20回数,計20金額,"
                dbSQL = dbSQL & "MEDIA釣回数,MEDIA釣金額,"
                dbSQL = dbSQL & "入金1回数,入金1金額,"
                dbSQL = dbSQL & "支払1回数,支払1金額,"
                dbSQL = dbSQL & "釣銭準備金回数,釣銭準備金金額,"
                dbSQL = dbSQL & "回収回数,回収金額,"
                dbSQL = dbSQL & "現金在高金額,手持在高金額,"
                dbSQL = dbSQL & "過不足金額,"
                dbSQL = dbSQL & "課税1対象額金額,課税2対象額金額,"
                dbSQL = dbSQL & "課税2税額金額,税合計金額,"
                dbSQL = dbSQL & "非課税対象額金額,"
                dbSQL = dbSQL & "取消回数,取消金額,"
                dbSQL = dbSQL & "一括取消回数,一括取消金額,"
                dbSQL = dbSQL & "VOID回数,VOID金額,"
                dbSQL = dbSQL & "万券枚数,銀行入金額金額, "
                dbSQL = dbSQL & "税抜割引券支払合計回数, 税抜割引券支払合計金額, "
                dbSQL = dbSQL & "ﾊﾝﾃﾞｨﾒﾆｭｰ取消回数,ﾊﾝﾃﾞｨﾒﾆｭｰ取消金額, "
                dbSQL = dbSQL & "会計前一括取消回数,会計前一括取消金額, "
                dbSQL = dbSQL & "未会計回数,未会計金額 "
                dbSQL = dbSQL & ", 軽減税率用_課税1対象額金額"
                dbSQL = dbSQL & ", 軽減税率用_課税1税額金額"
                dbSQL = dbSQL & ", 軽減税率用_課税2対象額金額"
                dbSQL = dbSQL & ", 軽減税率用_課税2税額金額"
                dbSQL = dbSQL & ", 軽減税率用_課税3対象額金額"
                dbSQL = dbSQL & ", 軽減税率用_課税3税額金額"
                dbSQL = dbSQL & ", 軽減税率用_課税4対象額金額"
                dbSQL = dbSQL & ", 軽減税率用_課税4税額金額"
                dbSQL = dbSQL & ", 軽減税率用_課税5対象額金額"
                dbSQL = dbSQL & ", 軽減税率用_課税5税額金額"
                dbSQL = dbSQL & ") "
                dbSQL = dbSQL & "VALUES "
                dbSQL = dbSQL & "(" & aptypeParam.strSakuseiDate & ","  '' 作成日時
                dbSQL = dbSQL & aptypeParam.strSessionId & ","      '' SESSIONID
                dbSQL = dbSQL & aptypeParam.strServerName & ","     '' サーバー名
                dbSQL = dbSQL & "'" & xSokuhouYMD & "',"
                dbSQL = dbSQL & xKigyoCD & ","                      '' 企業CD
                dbSQL = dbSQL & "'" & xEigyoYMD & "',"              '' 営業日付
                dbSQL = dbSQL & "" & xUriageNendo & ","             '' 売上年度
                dbSQL = dbSQL & "" & xWeekCd & ","                  '' 週CD
                dbSQL = dbSQL & "" & Weekday(xEigyoYMD) & ","       '' 曜日区分
                dbSQL = dbSQL & "" & xHolidayKbn & ","              '' 休日区分
                dbSQL = dbSQL & "" & pTenko & ","                   '' 天候
                dbSQL = dbSQL & "" & xTenpoCd & ","                 '' 店NO
                dbSQL = dbSQL & "" & xPOSNo & ","                   '' REGNO
                dbSQL = dbSQL & "'" & Format(xKoushinYMD, "yyyymmdd") & "',"    '' 日付
                dbSQL = dbSQL & "'" & Format(xKoushinYMD, "hh:mm") & "',"       '' 時刻
                dbSQL = dbSQL & "" & xZct & ","                     '' 日計ZCT
                dbSQL = dbSQL & "" & agstrCsvData(13, 42) & ","     '' 奉仕料1(客数)
                dbSQL = dbSQL & "" & agstrCsvData(3, 42) & ","      '' 奉仕料1(金額)
                dbSQL = dbSQL & "" & agstrCsvData(13, 43) & ","     '' 奉仕料2(客数)
                dbSQL = dbSQL & "" & agstrCsvData(3, 43) & ","      '' 奉仕料2(金額)
                dbSQL = dbSQL & "" & agstrCsvData(3, 45) & ","      '' 売上2金額
                dbSQL = dbSQL & "" & agstrCsvData(7, 50) & ","      '' 割引1回数
                dbSQL = dbSQL & "" & agstrCsvData(3, 50) & ","      '' 割引1金額
                dbSQL = dbSQL & "" & agstrCsvData(7, 51) & ","      '' 割引2回数
                dbSQL = dbSQL & "" & agstrCsvData(3, 51) & ","      '' 割引2金額
                dbSQL = dbSQL & "" & agstrCsvData(7, 52) & ","      '' 割引3回数
                dbSQL = dbSQL & "" & agstrCsvData(3, 52) & ","      '' 割引3金額
                dbSQL = dbSQL & "" & agstrCsvData(7, 53) & ","      '' 割引4回数
                dbSQL = dbSQL & "" & agstrCsvData(3, 53) & ","      '' 割引4金額
                dbSQL = dbSQL & "" & agstrCsvData(7, 54) & ","      '' 割引5回数
                dbSQL = dbSQL & "" & agstrCsvData(3, 54) & ","      '' 割引5金額
                dbSQL = dbSQL & "" & agstrCsvData(7, 55) & ","      '' 割引6回数
                dbSQL = dbSQL & "" & agstrCsvData(3, 55) & ","      '' 割引6金額
                dbSQL = dbSQL & "" & agstrCsvData(7, 56) & ","      '' 割引7回数
                dbSQL = dbSQL & "" & agstrCsvData(3, 56) & ","      '' 割引7金額
                dbSQL = dbSQL & "" & agstrCsvData(7, 57) & ","      '' 割引8回数
                dbSQL = dbSQL & "" & agstrCsvData(3, 57) & ","      '' 割引8金額
                dbSQL = dbSQL & "" & agstrCsvData(7, 58) & ","      '' 割引9回数
                dbSQL = dbSQL & "" & agstrCsvData(3, 58) & ","      '' 割引9金額
                dbSQL = dbSQL & "" & agstrCsvData(7, 59) & ","      '' 割引10回数
                dbSQL = dbSQL & "" & agstrCsvData(3, 59) & ","      '' 割引10金額
                dbSQL = dbSQL & "" & agstrCsvData(7, 60) & ","      '' 割引11回数
                dbSQL = dbSQL & "" & agstrCsvData(3, 60) & ","      '' 割引11金額
                dbSQL = dbSQL & "" & agstrCsvData(7, 61) & ","      '' 割引12回数
                dbSQL = dbSQL & "" & agstrCsvData(3, 61) & ","      '' 割引12金額
                dbSQL = dbSQL & "" & agstrCsvData(7, 62) & ","      '' 割引13回数
                dbSQL = dbSQL & "" & agstrCsvData(3, 62) & ","      '' 割引13金額
                dbSQL = dbSQL & "" & agstrCsvData(7, 63) & ","      '' 割引14回数
                dbSQL = dbSQL & "" & agstrCsvData(3, 63) & ","      '' 割引14金額
                dbSQL = dbSQL & "" & agstrCsvData(7, 64) & ","      '' 割引15回数
                dbSQL = dbSQL & "" & agstrCsvData(3, 64) & ","      '' 割引15金額
                dbSQL = dbSQL & "" & agstrCsvData(7, 67) & ","      '' 端数値引回数
                dbSQL = dbSQL & "" & agstrCsvData(3, 67) & ","      '' 端数値引金額
                dbSQL = dbSQL & "" & agstrCsvData(13, 8) & ","      '' 純売上総客数
                dbSQL = dbSQL & "" & agstrCsvData(3, 47) & ","      '' 純売上金額
                dbSQL = dbSQL & "" & agstrCsvData(11, 8) & ","      '' 純売上総客数
                dbSQL = dbSQL & "" & agstrCsvData(7, 113) & ","     '' 計1回数
                dbSQL = dbSQL & "" & agstrCsvData(3, 113) & ","     '' 計1金額
                dbSQL = dbSQL & "" & agstrCsvData(7, 114) & ","     '' 計2回数
                dbSQL = dbSQL & "" & agstrCsvData(3, 114) & ","     '' 計2金額
                dbSQL = dbSQL & "" & agstrCsvData(7, 115) & ","     '' 計3回数
                dbSQL = dbSQL & "" & agstrCsvData(3, 115) & ","     '' 計3金額
                dbSQL = dbSQL & "" & agstrCsvData(7, 116) & ","     '' 計4回数
                dbSQL = dbSQL & "" & agstrCsvData(3, 116) & ","     '' 計4金額
                dbSQL = dbSQL & "" & agstrCsvData(7, 117) & ","     '' 計5回数
                dbSQL = dbSQL & "" & agstrCsvData(3, 117) & ","     '' 計5金額
                dbSQL = dbSQL & "" & agstrCsvData(7, 118) & ","     '' 計6回数
                dbSQL = dbSQL & "" & agstrCsvData(3, 118) & ","     '' 計6金額
                dbSQL = dbSQL & "" & agstrCsvData(7, 119) & ","     '' 計7回数
                dbSQL = dbSQL & "" & agstrCsvData(3, 119) & ","     '' 計7金額
                dbSQL = dbSQL & "" & agstrCsvData(7, 120) & ","     '' 計8回数
                dbSQL = dbSQL & "" & agstrCsvData(3, 120) & ","     '' 計8金額
                dbSQL = dbSQL & "" & agstrCsvData(7, 121) & ","     '' 計9回数
                dbSQL = dbSQL & "" & agstrCsvData(3, 121) & ","     '' 計9金額
                dbSQL = dbSQL & "" & agstrCsvData(7, 122) & ","     '' 計10回数
                dbSQL = dbSQL & "" & agstrCsvData(3, 122) & ","     '' 計10金額
                dbSQL = dbSQL & "" & agstrCsvData(7, 123) & ","     '' 計11回数
                dbSQL = dbSQL & "" & agstrCsvData(3, 123) & ","     '' 計11金額
                dbSQL = dbSQL & "" & agstrCsvData(7, 124) & ","     '' 計12回数
                dbSQL = dbSQL & "" & agstrCsvData(3, 124) & ","     '' 計12金額
                dbSQL = dbSQL & "" & agstrCsvData(7, 125) & ","     '' 計13回数
                dbSQL = dbSQL & "" & agstrCsvData(3, 125) & ","     '' 計13金額
                dbSQL = dbSQL & "" & agstrCsvData(7, 126) & ","     '' 計14回数
                dbSQL = dbSQL & "" & agstrCsvData(3, 126) & ","     '' 計14金額
                dbSQL = dbSQL & "" & agstrCsvData(7, 127) & ","     '' 計15回数
                dbSQL = dbSQL & "" & agstrCsvData(3, 127) & ","     '' 計15金額
                dbSQL = dbSQL & "" & agstrCsvData(7, 128) & ","     '' 計16回数
                dbSQL = dbSQL & "" & agstrCsvData(3, 128) & ","     '' 計16金額
                dbSQL = dbSQL & "" & agstrCsvData(7, 129) & ","     '' 計17回数
                dbSQL = dbSQL & "" & agstrCsvData(3, 129) & ","     '' 計17金額
                dbSQL = dbSQL & "" & agstrCsvData(7, 130) & ","     '' 計18回数
                dbSQL = dbSQL & "" & agstrCsvData(3, 130) & ","     '' 計18金額
                dbSQL = dbSQL & "" & agstrCsvData(7, 131) & ","     '' 計19回数
                dbSQL = dbSQL & "" & agstrCsvData(3, 131) & ","     '' 計19金額
                dbSQL = dbSQL & "" & agstrCsvData(7, 132) & ","     '' 計20回数
                dbSQL = dbSQL & "" & agstrCsvData(3, 132) & ","     '' 計20金額
                dbSQL = dbSQL & "" & agstrCsvData(7, 100) & ","     '' MEDIA釣回数
                dbSQL = dbSQL & "" & agstrCsvData(3, 100) & ","     '' MEDIA釣金額
                dbSQL = dbSQL & "" & agstrCsvData(7, 85) & ","      '' 入金1回数
                dbSQL = dbSQL & "" & agstrCsvData(3, 85) & ","      '' 入金1金額
                dbSQL = dbSQL & "" & agstrCsvData(7, 135) & ","     '' 支払1回数
                dbSQL = dbSQL & "" & agstrCsvData(3, 135) & ","     '' 支払1金額
                dbSQL = dbSQL & "" & agstrCsvData(7, 148) & ","     '' 釣銭準備金回数
                dbSQL = dbSQL & "" & agstrCsvData(3, 148) & ","     '' 釣銭準備金金額
                dbSQL = dbSQL & "" & agstrCsvData(7, 149) & ","     '' 回収回数
                dbSQL = dbSQL & "" & agstrCsvData(3, 149) & ","     '' 回収金額
                dbSQL = dbSQL & "" & agstrCsvData(3, 150) & ","     '' 現金在高金額
                dbSQL = dbSQL & "" & agstrCsvData(3, 151) & ","     '' 手持在高金額
                dbSQL = dbSQL & "" & agstrCsvData(3, 152) & ","     '' 過不足金額
                dbSQL = dbSQL & "" & agstrCsvData(3, 82) & ","      '' 課税1対象額金額
                dbSQL = dbSQL & "" & agstrCsvData(3, 83) & ","      '' 課税2対象額金額
                dbSQL = dbSQL & "" & agstrCsvData(3, 81) & ","      '' 課税2税額金額
                dbSQL = dbSQL & "" & agstrCsvData(3, 79) & ","      '' 税合計金額
                dbSQL = dbSQL & "" & agstrCsvData(3, 84) & ","      '' 非課税対象金額
                dbSQL = dbSQL & "" & agstrCsvData(7, 157) & ","     '' 取消回数
                dbSQL = dbSQL & "" & agstrCsvData(3, 157) & ","     '' 取消金額
                dbSQL = dbSQL & "" & agstrCsvData(7, 159) & ","     '' 一括取消回数
                dbSQL = dbSQL & "" & agstrCsvData(3, 159) & ","     '' 一括取消金額
                dbSQL = dbSQL & "" & agstrCsvData(7, 159) & ","     '' VOID回数
                dbSQL = dbSQL & "" & agstrCsvData(3, 159) & ","     '' VOID金額
                dbSQL = dbSQL & "" & agstrCsvData(9, 154) & ","     '' 万券枚数
                dbSQL = dbSQL & "" & agstrCsvData(3, 153) & ","     '' 銀行入金額金額
                dbSQL = dbSQL & "" & agstrCsvData(7, 190) & ","     '' 税抜割引券支払合計回数
                dbSQL = dbSQL & "" & agstrCsvData(3, 190) & ","     '' 税抜割引券支払合計金額
                dbSQL = dbSQL & "" & agstrCsvData(7, 156) & ","     '' ﾊﾝﾃﾞｨﾒﾆｭｰ取消回数
                dbSQL = dbSQL & "" & agstrCsvData(3, 156) & ","     '' ﾊﾝﾃﾞｨﾒﾆｭｰ取消金額
                dbSQL = dbSQL & "" & agstrCsvData(7, 160) & ","     '' 会計前一括取消回数
                dbSQL = dbSQL & "" & agstrCsvData(3, 160) & ","     '' 会計前一括取消金額
                dbSQL = dbSQL & "" & agstrCsvData(7, 158) & ","     '' 未会計回数
                dbSQL = dbSQL & "" & agstrCsvData(3, 158) & ""      '' 未会計金額
                '' 軽減税率用_課税x対象額金額
                '' 軽減税率用_課税x税額金額
                For xIdx_ReducedTaxRateKingaku = 301 To 310
                    If UBound(agstrCsvData, 2) < xIdx_ReducedTaxRateKingaku Then
                        dbSQL = dbSQL & ",0"
                    Else
                        dbSQL = dbSQL & "," & IIf(Replace(agstrCsvData(3, xIdx_ReducedTaxRateKingaku), " ", "") = "", "0", agstrCsvData(3, xIdx_ReducedTaxRateKingaku)) & ""
                    End If
                Next
                dbSQL = dbSQL & ")"
                adoConn.CommandTimeout = CON_ORIGIN_TIMEOUT
                adoConn.Execute dbSQL
                
                apblnLatestSokuhouFlg = True
            End If
        End If
    Else
        'ﾛｸﾞ出力 (最新のﾃﾞｰﾀ登録済み)
        Call csPutLog("afInsWKUriage", "最新の速報ﾃﾞｰﾀ登録済み　企業【" & xKigyoCD & "】店舗【" & xTenpoCd & "】売上日【" & xEigyoYMD & "】速報ﾃﾞｰﾀ作成日時【" & xSokuhouYMD & "】", agPosExeID, CInt(agLogFlg))
        apblnLatestSokuhouFlg = False
    End If

    afInsWKUriage = True
    Exit Function

'☆☆☆　異常処理  ☆☆☆
Error_Proc:
    agErrFlg = 1
    'メール設定
    xErrStr = Err.Description
    Call csErrorSet(xErrStr, agSysError(), "afInsWKUriage")
    Call csErrorSet("企業CD【" & xKigyoCD & "】店舗CD【" & xTenpoCd & "】売上日【" & xEigyoYMD & "】【" & aplngGyo & "行目】", agSysError(), "afInsWKUriage")        'ASPITﾒｰﾙ設定
    'エラーログ出力
    Call csPutLog("afInsWKUriage", xErrStr & " 企業CD【" & xKigyoCD & "】店舗CD【" & xTenpoCd & "】売上日【" & xEigyoYMD & "】【" & aplngGyo & "行目】", agPosExeID)
End Function

Private Function afInsWKMenu() As Boolean
'************************************************************************
'*  関数名　　: afInsWKMenu()
'*  機能概要　: 配列 → DB(ﾒﾆｭｰ売上)
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: Rev 17.6.7 No.16_098 売上速報対応(TECPOS)(s-579) 新規作成   by 西野
'*            : Rev 18.3.1 No.17_067 TEC_POS　サーバ優先時の仕様変更(s-721) by 西野
'************************************************************************
Dim xRs As New Recordset
Dim xCnt As Integer
Dim xMenuArray() As String
Dim xMenuCnt() As String
Dim xMenuIndex As Integer
Dim i As Integer
Dim j As Integer
Dim xTempStr As String
Dim xTempInt As Integer
Dim xTempTbl() As String
Dim xMenuFlg As Integer
Dim xErrStr As String       'エラー文言
Dim xTime As String
Dim xTypeMenu     As P_TYPE_MENU
Dim xlngMenuCd As Long

    afInsWKMenu = False

    Call csPutLog("afInsWKMenu", "配列→Z_速報_TECﾒﾆｭｰ別精算　企業【" & xKigyoCD & "】店舗【" & xTenpoCd & "】売上日【" & xEigyoYMD & "】", agPosExeID, CInt(agLogFlg))

    On Error GoTo Error_Proc
    xCnt = 0 '初期化
    
    '==ｻｰﾊﾞ優先の場合、ﾒﾆｭｰﾃﾞｰﾀを事前取得==
    If apintServerFirstFlg <> 0 Then
    
        dbSQL = ""
        dbSQL = dbSQL & "SELECT COUNT(企業CD) "
        dbSQL = dbSQL & "  FROM M_店舗ﾒﾆｭｰ "
        dbSQL = dbSQL & " WHERE M_店舗ﾒﾆｭｰ.企業CD = " & xKigyoCD
        dbSQL = dbSQL & "   AND M_店舗ﾒﾆｭｰ.店舗CD = " & xTenpoCd
        dbSQL = dbSQL & "   AND M_店舗ﾒﾆｭｰ.予約日 <= '" & xEigyoYMD & "'"
        dbSQL = dbSQL & "   AND M_店舗ﾒﾆｭｰ.終了日 >= '" & xEigyoYMD & "'"
        Select Case cDaoSel2Mem(dbSQL, xMenuCnt())
         Case SQL_SUCCESS
         Case SQL_DATA_NONE
         Case SQL_NG
             GoTo Error_Proc
         End Select
    
        '==M_ﾒﾆｭｰからの取得==
        If xMenuCnt(0, 0) = 0 Then
            
            dbSQL = ""
            dbSQL = dbSQL & "SELECT "
            dbSQL = dbSQL & "   M_MENU.ﾒﾆｭｰCD, "
            dbSQL = dbSQL & "   CASE WHEN M_MENU.BUMON_CD IS NULL THEN 0 ELSE M_MENU.BUMON_CD END AS ﾒﾆｭｰ部門CD, "
            dbSQL = dbSQL & "   CASE WHEN M_MENU.MENU_NM IS NULL THEN '' ELSE M_MENU.MENU_NM END AS ﾒﾆｭｰ名称, "
            dbSQL = dbSQL & "   CASE WHEN M_MENU.BAIKA IS NULL THEN 0 ELSE M_MENU.BAIKA END AS 売価, "
            dbSQL = dbSQL & "   CASE WHEN M_MENU.GENKA IS NULL THEN 0 ELSE M_MENU.GENKA END AS 原価, "
            dbSQL = dbSQL & "   CASE WHEN M_ﾒﾆｭｰ部門.ﾒﾆｭｰ部門名称 IS NULL THEN '' ELSE M_ﾒﾆｭｰ部門.ﾒﾆｭｰ部門名称 END AS ﾒﾆｭｰ部門名称, "
            dbSQL = dbSQL & "   CASE WHEN M_ﾒﾆｭｰ部門.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD IS NULL THEN 0 ELSE M_ﾒﾆｭｰ部門.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD END AS ﾒﾆｭｰｸﾞﾙｰﾌﾟCD, "
            dbSQL = dbSQL & "   CASE WHEN M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称 IS NULL THEN '' ELSE M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称 END AS ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称 "
            dbSQL = dbSQL & "FROM "
            dbSQL = dbSQL & "   (SELECT "
            dbSQL = dbSQL & "       DISTINCT "
            dbSQL = dbSQL & "       M_店舗.企業CD, "
            dbSQL = dbSQL & "       M_店舗.業態CD, "
            dbSQL = dbSQL & "       M_店舗.店舗CD, "
            dbSQL = dbSQL & "       M_ﾒﾆｭｰ.ﾒﾆｭｰCD, "
            dbSQL = dbSQL & "       CASE WHEN 予約日 > '" & xEigyoYMD & "' OR 終了日 < '" & xEigyoYMD & "' THEN 0 WHEN 新予約日 > '" & xEigyoYMD & "' THEN M_ﾒﾆｭｰ.ﾒﾆｭｰ部門CD ELSE M_ﾒﾆｭｰ.新ﾒﾆｭｰ部門CD END AS BUMON_CD, "
            dbSQL = dbSQL & "       CASE WHEN 予約日 > '" & xEigyoYMD & "' OR 終了日 < '" & xEigyoYMD & "' THEN '' WHEN 新予約日 > '" & xEigyoYMD & "' THEN M_ﾒﾆｭｰ.ﾒﾆｭｰ名称 ELSE M_ﾒﾆｭｰ.新ﾒﾆｭｰ名称 END AS MENU_NM, "
            dbSQL = dbSQL & "       CASE WHEN 予約日 > '" & xEigyoYMD & "' OR 終了日 < '" & xEigyoYMD & "' THEN 0 WHEN 新予約日 > '" & xEigyoYMD & "' THEN M_ﾒﾆｭｰ.売価 ELSE M_ﾒﾆｭｰ.新売価 END AS BAIKA, "
            dbSQL = dbSQL & "       CASE WHEN 予約日 > '" & xEigyoYMD & "' OR 終了日 < '" & xEigyoYMD & "' THEN 0 WHEN 新予約日 > '" & xEigyoYMD & "' THEN M_ﾒﾆｭｰ.原価 ELSE M_ﾒﾆｭｰ.新原価 END AS GENKA "
            dbSQL = dbSQL & "   FROM M_店舗 "
            dbSQL = dbSQL & "   LEFT JOIN M_ﾒﾆｭｰ "
            dbSQL = dbSQL & "     ON M_店舗.企業CD = M_ﾒﾆｭｰ.企業CD "
            dbSQL = dbSQL & "    AND M_店舗.業態CD = M_ﾒﾆｭｰ.業態CD "
            dbSQL = dbSQL & "   WHERE M_店舗.企業CD = " & xKigyoCD
            dbSQL = dbSQL & "     AND M_店舗.店舗CD = " & xTenpoCd
            dbSQL = dbSQL & "     AND M_ﾒﾆｭｰ.ﾒﾆｭｰCD <> '0'"
            dbSQL = dbSQL & "     ) AS M_MENU "
            dbSQL = dbSQL & "LEFT JOIN M_ﾒﾆｭｰ部門 "
            dbSQL = dbSQL & "  ON M_MENU.企業CD   = M_ﾒﾆｭｰ部門.企業CD "
            dbSQL = dbSQL & " AND M_MENU.業態CD   = M_ﾒﾆｭｰ部門.業態CD "
            dbSQL = dbSQL & " AND M_MENU.BUMON_CD = M_ﾒﾆｭｰ部門.ﾒﾆｭｰ部門CD "
            dbSQL = dbSQL & "LEFT JOIN M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ "
            dbSQL = dbSQL & "  ON M_ﾒﾆｭｰ部門.企業CD = M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.企業CD "
            dbSQL = dbSQL & " AND M_ﾒﾆｭｰ部門.業態CD = M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.業態CD "
            dbSQL = dbSQL & " AND M_ﾒﾆｭｰ部門.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD = M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD "
            Select Case cDaoSel2Mem(dbSQL, xMenuArray())
            Case SQL_SUCCESS
            Case SQL_DATA_NONE
                Call csPutLog("afInsWKMenu", "M_ﾒﾆｭｰﾃﾞｰﾀ無し　企業【" & xKigyoCD & "】店舗【" & xTenpoCd & "】", agPosExeID)
                Exit Function
            Case SQL_NG
                GoTo Error_Proc
            End Select
        
        Else
        '==M_店舗ﾒﾆｭｰからの取得==
            
            dbSQL = ""
            dbSQL = dbSQL & "SELECT "
            dbSQL = dbSQL & "   M_MENU.ﾒﾆｭｰCD, "
            dbSQL = dbSQL & "   CASE WHEN M_MENU.BUMON_CD IS NULL THEN 0 ELSE M_MENU.BUMON_CD END AS ﾒﾆｭｰ部門CD, "
            dbSQL = dbSQL & "   CASE WHEN M_MENU.MENU_NM IS NULL THEN '' ELSE M_MENU.MENU_NM END AS ﾒﾆｭｰ名称, "
            dbSQL = dbSQL & "   CASE WHEN M_MENU.BAIKA IS NULL THEN 0 ELSE M_MENU.BAIKA END AS 売価, "
            dbSQL = dbSQL & "   CASE WHEN M_MENU.GENKA IS NULL THEN 0 ELSE M_MENU.GENKA END AS 原価, "
            dbSQL = dbSQL & "   CASE WHEN M_店舗ﾒﾆｭｰ部門.ﾒﾆｭｰ部門名称 IS NULL THEN '' ELSE M_店舗ﾒﾆｭｰ部門.ﾒﾆｭｰ部門名称 END AS ﾒﾆｭｰ部門名称, "
            dbSQL = dbSQL & "   CASE WHEN M_店舗ﾒﾆｭｰ部門.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD IS NULL THEN 0 ELSE M_店舗ﾒﾆｭｰ部門.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD END AS ﾒﾆｭｰｸﾞﾙｰﾌﾟCD, "
            dbSQL = dbSQL & "   CASE WHEN M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称 IS NULL THEN '' ELSE M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称 END AS ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称 "
            dbSQL = dbSQL & "FROM "
            dbSQL = dbSQL & "(SELECT DISTINCT "
            dbSQL = dbSQL & "       M_店舗.企業CD, "
            dbSQL = dbSQL & "       M_店舗.店舗CD, "
            dbSQL = dbSQL & "       M_店舗.業態CD, "
            dbSQL = dbSQL & "       M_店舗ﾒﾆｭｰ.ﾒﾆｭｰCD , "
            dbSQL = dbSQL & "       CASE WHEN 予約日 > '" & xEigyoYMD & "' OR 終了日 < '" & xEigyoYMD & "' THEN 0 WHEN 新予約日 > '" & xEigyoYMD & "' THEN M_店舗ﾒﾆｭｰ.ﾒﾆｭｰ部門CD ELSE M_店舗ﾒﾆｭｰ.新ﾒﾆｭｰ部門CD END AS BUMON_CD, "
            dbSQL = dbSQL & "       CASE WHEN 予約日 > '" & xEigyoYMD & "' OR 終了日 < '" & xEigyoYMD & "' THEN '' WHEN 新予約日 > '" & xEigyoYMD & "' THEN M_店舗ﾒﾆｭｰ.ﾒﾆｭｰ名称 ELSE M_店舗ﾒﾆｭｰ.新ﾒﾆｭｰ名称 END AS MENU_NM, "
            dbSQL = dbSQL & "       CASE WHEN 予約日 > '" & xEigyoYMD & "' OR 終了日 < '" & xEigyoYMD & "' THEN 0 WHEN 新予約日 > '" & xEigyoYMD & "' THEN M_店舗ﾒﾆｭｰ.売価 ELSE M_店舗ﾒﾆｭｰ.新売価 END AS BAIKA, "
            dbSQL = dbSQL & "       CASE WHEN 予約日 > '" & xEigyoYMD & "' OR 終了日 < '" & xEigyoYMD & "' THEN 0 WHEN 新予約日 > '" & xEigyoYMD & "' THEN M_店舗ﾒﾆｭｰ.原価 ELSE M_店舗ﾒﾆｭｰ.新原価 END AS GENKA "
            dbSQL = dbSQL & "   FROM M_店舗 "
            dbSQL = dbSQL & "   LEFT JOIN M_店舗ﾒﾆｭｰ "
            dbSQL = dbSQL & "     ON M_店舗.企業CD = M_店舗ﾒﾆｭｰ.企業CD "
            dbSQL = dbSQL & "    AND M_店舗.店舗CD = M_店舗ﾒﾆｭｰ.店舗CD "
            dbSQL = dbSQL & "  WHERE M_店舗.企業CD = " & xKigyoCD
            dbSQL = dbSQL & "    AND M_店舗.店舗CD = " & xTenpoCd
            dbSQL = dbSQL & "    AND M_店舗ﾒﾆｭｰ.ﾒﾆｭｰCD <> '0' "
            dbSQL = dbSQL & ") AS M_MENU "
            dbSQL = dbSQL & "LEFT JOIN M_店舗ﾒﾆｭｰ部門 "
            dbSQL = dbSQL & "  ON M_MENU.企業CD = M_店舗ﾒﾆｭｰ部門.企業CD "
            dbSQL = dbSQL & " AND M_MENU.店舗CD = M_店舗ﾒﾆｭｰ部門.店舗CD "
            dbSQL = dbSQL & " AND M_MENU.BUMON_CD = M_店舗ﾒﾆｭｰ部門.ﾒﾆｭｰ部門CD "
            dbSQL = dbSQL & "LEFT JOIN M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ "
            dbSQL = dbSQL & "  ON M_店舗ﾒﾆｭｰ部門.企業CD = M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.企業CD "
            dbSQL = dbSQL & " AND M_MENU.業態CD = M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.業態CD "
            dbSQL = dbSQL & " AND M_店舗ﾒﾆｭｰ部門.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD = M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD "
            Select Case cDaoSel2Mem(dbSQL, xMenuArray())
            Case SQL_SUCCESS
            Case SQL_DATA_NONE
                Call csPutLog("afInsWKMenu", "M_店舗ﾒﾆｭｰﾃﾞｰﾀ無し　企業【" & xKigyoCD & "】店舗【" & xTenpoCd & "】", agPosExeID)
                Exit Function
            Case SQL_NG
                GoTo Error_Proc
            End Select
            
        End If
    End If

    'Z_速報_TECﾒﾆｭｰ別精算を開く
    dbSQL = "SELECT * FROM Z_速報_TECﾒﾆｭｰ別精算"
    dbSQL = dbSQL & " WHERE 作成日時   =" & aptypeParam.strSakuseiDate
    dbSQL = dbSQL & "   AND SESSIONID  =" & aptypeParam.strSessionId
    dbSQL = dbSQL & "   AND サーバー名 =" & aptypeParam.strServerName
    dbSQL = dbSQL & "   AND 企業CD = " & xKigyoCD
    dbSQL = dbSQL & "   AND 店NO = " & xTenpoCd
    dbSQL = dbSQL & "   AND REGNO = " & xPOSNo
    dbSQL = dbSQL & "   AND 営業日付 = '" & xEigyoYMD & "'"
    dbSQL = dbSQL & "   AND 日計ZCT = " & xZct
    adoConn.CommandTimeout = CON_ORIGIN_TIMEOUT
    adoConn.Execute dbSQL, xCnt

    If xCnt = 0 Then
        For i = 2 To UBound(agstrCsvData, 2)
            For j = 23 To 92 Step 3
                ' 時刻を取得
                xTime = CStr(Format(agstrCsvData(j - 2, i), "0000"))
                Select Case Right(xTime, 2)
                    Case "01"
                        xTime = Left(xTime, 2) & "00"
                    Case "31"
                        xTime = Left(xTime, 2) & "30"
                        xTimeMinute = 30
                End Select
                xTime = Format(Left(xTime, 2) & ":" & Right(xTime, 2), "hh:mm")

                ' 数量が0でないか判定
                If CLng(agstrCsvData(j, i)) <> 0 Then
                    '日別時間別のﾒﾆｭｰ単位での精算を登録
                    
                    '==ﾛｰｶﾙ優先の場合==
                    If apintServerFirstFlg = 0 Then
                        
                        dbSQL = "insert into Z_速報_TEC時間別ﾒﾆｭｰ精算( "
                        dbSQL = dbSQL & " 作成日時,SESSIONID,サーバー名,"
                        dbSQL = dbSQL & " 企業CD, 営業日付, 天候, 店NO, REGNO, 日付, 時刻, 日計ZCT "
                        dbSQL = dbSQL & ", ﾒﾆｭｰｸﾞﾙｰﾌﾟCD, ﾒﾆｭｰ部門CD, MENU_CD "
                        dbSQL = dbSQL & ", 商品区分, ｻﾌﾞﾒﾆｭｰCD "
                        dbSQL = dbSQL & ", ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称, ﾒﾆｭｰ部門名称, ﾒﾆｭｰ名称 "
                        dbSQL = dbSQL & ", 売価, 原価 "
                        dbSQL = dbSQL & ", O数量, O売価金額, O原価金額 "
                        dbSQL = dbSQL & ", S数量, S売価金額, S原価金額 "
                        dbSQL = dbSQL & " ) values ( "
                        dbSQL = dbSQL & " " & aptypeParam.strSakuseiDate                ' 作成日時
                        dbSQL = dbSQL & "," & aptypeParam.strSessionId                  ' SESSIONID
                        dbSQL = dbSQL & "," & aptypeParam.strServerName                 ' サーバー名
                        dbSQL = dbSQL & "," & xKigyoCD                                  ' 企業CD
                        dbSQL = dbSQL & ", '" & xEigyoYMD & "' "                        ' 営業日付
                        dbSQL = dbSQL & ", " & pTenko                                   ' 天候
                        dbSQL = dbSQL & ", " & xTenpoCd                                 ' 店NO
                        dbSQL = dbSQL & ", " & xPOSNo                                   ' REGNO
                        dbSQL = dbSQL & ", '" & Format(xKoushinYMD, "yyyymmdd") & "' "  ' 日付(yyyymmdd)
                        dbSQL = dbSQL & ", '" & xTime & "' "                            ' 時刻(hh:mm)
                        dbSQL = dbSQL & ", " & xZct                                     ' 日計ZCT
                        dbSQL = dbSQL & ", " & CLng(agstrCsvData(17, i))                ' ﾒﾆｭｰｸﾞﾙｰﾌﾟCD
                        dbSQL = dbSQL & ", " & CLng(agstrCsvData(19, i))                ' ﾒﾆｭｰ部門CD
                        dbSQL = dbSQL & ", " & agstrCsvData(0, i)                       ' ﾒﾆｭｰCD
                        dbSQL = dbSQL & ", " & CLng(agstrCsvData(3, i))                 ' 商品区分
                        dbSQL = dbSQL & ", " & CLng(agstrCsvData(5, i))                 ' ｻﾌﾞﾒﾆｭｰCD
                        dbSQL = dbSQL & ", '" & Replace(Trim(CStr(agstrCsvData(18, i))), "'", "’") & "' "  ' ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称
                        dbSQL = dbSQL & ", '" & Replace(Trim(CStr(agstrCsvData(20, i))), "'", "’") & "' "  ' ﾒﾆｭｰ部門名称
                        dbSQL = dbSQL & ", '" & Replace(Trim(CStr(agstrCsvData(2, i))), "'", "’") & "' "   ' ﾒﾆｭｰ名称
                        dbSQL = dbSQL & ", " & CCur(agstrCsvData(7, i))                 ' 売価
                        dbSQL = dbSQL & ", " & CCur(agstrCsvData(16, i))                ' 原価
                        dbSQL = dbSQL & ", " & CCur(agstrCsvData(j, i))                 ' O数量
                        dbSQL = dbSQL & ", " & CCur(agstrCsvData(j, i)) * CCur(agstrCsvData(7, i))  ' O売価金額
                        dbSQL = dbSQL & ", " & CCur(agstrCsvData(j, i)) * CCur(agstrCsvData(16, i)) ' O原価金額
                        dbSQL = dbSQL & ", " & CCur(agstrCsvData(j, i))                 ' S数量
                        dbSQL = dbSQL & ", " & CCur(agstrCsvData(j, i)) * CCur(agstrCsvData(7, i))  ' S売価金額
                        dbSQL = dbSQL & ", " & CCur(agstrCsvData(j, i)) * CCur(agstrCsvData(16, i)) ' S原価金額
                        dbSQL = dbSQL & " ) "
    
                        adoConn.CommandTimeout = CON_ORIGIN_TIMEOUT
                        adoConn.Execute dbSQL
                    
                    Else

                        With xTypeMenu
                            .intMenuBumonCd = 0
                            .strMenuName = ""
                            .lngBaika = 0
                            .lngGenka = 0
                            .strMenuBumonName = ""
                            .intMenuGroupCd = 0
                            .strMenuGroupName = ""
                            .intMenuExistFlg = 0
                        End With
                        
                        'ﾒﾆｭｰﾏｽﾀと一致するﾒﾆｭｰCDがあればその他の情報をｾｯﾄ
                        If IsNumeric(Trim(agstrCsvData(0, i))) Then
                            xlngMenuCd = Val(Trim(agstrCsvData(0, i)))
                        Else
                            xlngMenuCd = Trim(agstrCsvData(0, i))
                        End If
                        For xMenuIndex = 0 To UBound(xMenuArray, 2)
                            If CStr(xlngMenuCd) = CStr(xMenuArray(0, xMenuIndex)) Then
                                With xTypeMenu
                                    .intMenuBumonCd = xMenuArray(1, xMenuIndex)
                                    .strMenuName = xMenuArray(2, xMenuIndex)
                                    .lngBaika = xMenuArray(3, xMenuIndex)
                                    .lngGenka = xMenuArray(4, xMenuIndex)
                                    .strMenuBumonName = xMenuArray(5, xMenuIndex)
                                    .intMenuGroupCd = xMenuArray(6, xMenuIndex)
                                    .strMenuGroupName = xMenuArray(7, xMenuIndex)
                                    .intMenuExistFlg = 1
                                End With
                            End If
                       Next
                       
                       'ﾒﾆｭｰﾏｽﾀが存在しない場合はﾛｸﾞを出力
                       If xTypeMenu.intMenuExistFlg = 0 Then
                           Call csPutLog("afInsWKMenu", "ﾒﾆｭｰﾏｽﾀの登録がありません　企業【" & xKigyoCD & "】店舗【" & xTenpoCd & "】ﾒﾆｭｰCD【" & xlngMenuCd & "】", agPosExeID)
                       End If
                        
                        dbSQL = "insert into Z_速報_TEC時間別ﾒﾆｭｰ精算( "
                        dbSQL = dbSQL & " 作成日時,SESSIONID,サーバー名,"
                        dbSQL = dbSQL & " 企業CD, 営業日付, 天候, 店NO, REGNO, 日付, 時刻, 日計ZCT "
                        dbSQL = dbSQL & ", ﾒﾆｭｰｸﾞﾙｰﾌﾟCD, ﾒﾆｭｰ部門CD, MENU_CD "
                        dbSQL = dbSQL & ", 商品区分, ｻﾌﾞﾒﾆｭｰCD "
                        dbSQL = dbSQL & ", ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称, ﾒﾆｭｰ部門名称, ﾒﾆｭｰ名称 "
                        dbSQL = dbSQL & ", 売価, 原価 "
                        dbSQL = dbSQL & ", O数量, O売価金額, O原価金額 "
                        dbSQL = dbSQL & ", S数量, S売価金額, S原価金額 "
                        dbSQL = dbSQL & " ) values ( "
                        dbSQL = dbSQL & " " & aptypeParam.strSakuseiDate                ' 作成日時
                        dbSQL = dbSQL & "," & aptypeParam.strSessionId                  ' SESSIONID
                        dbSQL = dbSQL & "," & aptypeParam.strServerName                 ' サーバー名
                        dbSQL = dbSQL & "," & xKigyoCD                                  ' 企業CD
                        dbSQL = dbSQL & ", '" & xEigyoYMD & "' "                        ' 営業日付
                        dbSQL = dbSQL & ", " & pTenko                                   ' 天候
                        dbSQL = dbSQL & ", " & xTenpoCd                                 ' 店NO
                        dbSQL = dbSQL & ", " & xPOSNo                                   ' REGNO
                        dbSQL = dbSQL & ", '" & Format(xKoushinYMD, "yyyymmdd") & "' "  ' 日付(yyyymmdd)
                        dbSQL = dbSQL & ", '" & xTime & "' "                            ' 時刻(hh:mm)
                        dbSQL = dbSQL & ", " & xZct                                     ' 日計ZCT
                        dbSQL = dbSQL & ", " & CLng(xTypeMenu.intMenuGroupCd)           ' ﾒﾆｭｰｸﾞﾙｰﾌﾟCD
                        dbSQL = dbSQL & ", " & CLng(xTypeMenu.intMenuBumonCd)           ' ﾒﾆｭｰ部門CD
                        dbSQL = dbSQL & ", " & agstrCsvData(0, i)                       ' ﾒﾆｭｰCD
                        dbSQL = dbSQL & ", " & CLng(agstrCsvData(3, i))                 ' 商品区分
                        dbSQL = dbSQL & ", " & CLng(agstrCsvData(5, i))                 ' ｻﾌﾞﾒﾆｭｰCD
                        dbSQL = dbSQL & ", '" & Replace(Trim(xTypeMenu.strMenuGroupName), "'", "’") & "' "  ' ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称
                        dbSQL = dbSQL & ", '" & Replace(Trim(xTypeMenu.strMenuBumonName), "'", "’") & "' "  ' ﾒﾆｭｰ部門名称
                        dbSQL = dbSQL & ", '" & Replace(Trim(xTypeMenu.strMenuName), "'", "’") & "' "       ' ﾒﾆｭｰ名称
                        dbSQL = dbSQL & ", " & CCur(agstrCsvData(7, i))                 ' 売価
                        dbSQL = dbSQL & ", " & CCur(xTypeMenu.lngGenka)                 ' 原価
                        dbSQL = dbSQL & ", " & CCur(agstrCsvData(j, i))                 ' O数量
                        dbSQL = dbSQL & ", " & CCur(agstrCsvData(j, i)) * CCur(agstrCsvData(7, i)) ' O売価金額
                        dbSQL = dbSQL & ", " & CCur(agstrCsvData(j, i)) * CCur(xTypeMenu.lngGenka) ' O原価金額
                        dbSQL = dbSQL & ", " & CCur(agstrCsvData(j, i))                 ' S数量
                        dbSQL = dbSQL & ", " & CCur(agstrCsvData(j, i)) * CCur(agstrCsvData(7, i)) ' S売価金額
                        dbSQL = dbSQL & ", " & CCur(agstrCsvData(j, i)) * CCur(xTypeMenu.lngGenka) ' S原価金額
                        dbSQL = dbSQL & " ) "
                        
                        adoConn.CommandTimeout = CON_ORIGIN_TIMEOUT
                        adoConn.Execute dbSQL
                
                    End If
                End If
            Next
        Next
    Else
        'ﾛｸﾞ出力 (重複ﾃﾞｰﾀ有り)
        Call csPutLog("afInsWKMenu", "重複ﾃﾞｰﾀ有り　企業【" & xKigyoCD & "】店舗【" & xTenpoCd & "】売上日【" & xEigyoYMD & "】精算回数【" & xZct & "】", agPosExeID)
    End If

    '日別ﾒﾆｭｰ単位での精算を登録
    dbSQL = "insert into Z_速報_TECﾒﾆｭｰ別精算( "
    dbSQL = dbSQL & "  作成日時,SESSIONID,サーバー名 "
    dbSQL = dbSQL & ", 企業CD, 営業日付, 天候, 店NO, REGNO, 日付, 時刻, 日計ZCT "
    dbSQL = dbSQL & ", ﾒﾆｭｰｸﾞﾙｰﾌﾟCD, ﾒﾆｭｰ部門CD, MENU_CD "
    dbSQL = dbSQL & ", ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称, ﾒﾆｭｰ部門名称, ﾒﾆｭｰ名称 "
    dbSQL = dbSQL & ", 売価, 原価, 原価金額, 点数, 金額 "
    dbSQL = dbSQL & " ) select "
    dbSQL = dbSQL & "  作成日時 "
    dbSQL = dbSQL & ", SESSIONID "
    dbSQL = dbSQL & ", サーバー名 "
    dbSQL = dbSQL & ", 企業CD "
    dbSQL = dbSQL & ", 営業日付 "
    dbSQL = dbSQL & ", 天候 "
    dbSQL = dbSQL & ", 店NO "
    dbSQL = dbSQL & ", REGNO "
    dbSQL = dbSQL & ", 日付 "
    dbSQL = dbSQL & ", '" & Format(xKoushinYMD, "hh:mm") & "' as 時刻 "
    dbSQL = dbSQL & ", 日計ZCT "
    dbSQL = dbSQL & ", ﾒﾆｭｰｸﾞﾙｰﾌﾟCD "
    dbSQL = dbSQL & ", ﾒﾆｭｰ部門CD "
    dbSQL = dbSQL & ", MENU_CD "
    dbSQL = dbSQL & ", ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称 "
    dbSQL = dbSQL & ", ﾒﾆｭｰ部門名称 "
    dbSQL = dbSQL & ", ﾒﾆｭｰ名称 "
    dbSQL = dbSQL & ", 売価 "
    dbSQL = dbSQL & ", 原価 "
    dbSQL = dbSQL & ", sum(O数量) * 原価 "
    dbSQL = dbSQL & ", sum(O数量) "
    dbSQL = dbSQL & ", sum(O数量) * 売価 "
    dbSQL = dbSQL & " from Z_速報_TEC時間別ﾒﾆｭｰ精算 "
    dbSQL = dbSQL & " where 作成日時   = " & aptypeParam.strSakuseiDate
    dbSQL = dbSQL & " and SESSIONID  = " & aptypeParam.strSessionId
    dbSQL = dbSQL & " and サーバー名 =" & aptypeParam.strServerName
    dbSQL = dbSQL & " and 企業CD = " & xKigyoCD
    dbSQL = dbSQL & " and 店NO = " & xTenpoCd
    dbSQL = dbSQL & " and REGNO = " & xPOSNo
    dbSQL = dbSQL & " and 営業日付 = '" & xEigyoYMD & "' "
    dbSQL = dbSQL & " and 日計ZCT = " & xZct
    dbSQL = dbSQL & " group by 作成日時,SESSIONID,サーバー名 "
    dbSQL = dbSQL & ", 企業CD, 営業日付, 天候, 店NO, REGNO, 日付, 日計ZCT "
    dbSQL = dbSQL & ", ﾒﾆｭｰｸﾞﾙｰﾌﾟCD, ﾒﾆｭｰ部門CD, MENU_CD "
    dbSQL = dbSQL & ", ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称, ﾒﾆｭｰ部門名称, ﾒﾆｭｰ名称 "
    dbSQL = dbSQL & ", 売価, 原価 "

    adoConn.CommandTimeout = CON_ORIGIN_TIMEOUT
    adoConn.Execute dbSQL

    afInsWKMenu = True

Exit Function
'☆☆☆　異常処理  ☆☆☆
Error_Proc:
    agErrFlg = 1
    'メール設定
    xErrStr = Err.Description
    Call csErrorSet(xErrStr, agSysError(), "afInsWKMenu")
    Call csErrorSet("企業CD【" & xKigyoCD & "】店舗CD【" & xTenpoCd & "】売上日【" & xEigyoYMD & "】【" & aplngGyo & "行目】", agSysError(), "afInsWKMenu")        'ASPITﾒｰﾙ設定
    'エラーログ出力
    Call csPutLog("afInsWKMenu", xErrStr & " 企業CD【" & xKigyoCD & "】店舗CD【" & xTenpoCd & "】売上日【" & xEigyoYMD & "】【" & aplngGyo & "行目】", agPosExeID)

End Function

Private Function afInsWKJikan() As Boolean
'************************************************************************
'*  関数名　　: afInsWKJikan()
'*  機能概要　: 配列 → DB(時間別)
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　:Rev 17.6.7 No.16_098 売上速報対応(TECPOS)(s-579) 新規作成 by 西野
'************************************************************************
    Dim xRs As New Recordset
    Dim i As Integer
    Dim j As Integer
    Dim xTempStr As String
    Dim xTempInt As Integer
    Dim xTempTbl() As String
    Dim xCnt As Integer
    Dim xTemp As Variant
    Dim xRow As Long
    Dim xErrStr As String       'エラー文言
    Dim xTempStrEnd As String
    Dim dbSQLWhere As String

    afInsWKJikan = False

    Call csPutLog("afInsWKJikan", "配列→Z_速報_TEC時間別精算,Z_速報_TEC時間別会計精算　企業【" & xKigyoCD & "】店舗【" & xTenpoCd & "】売上日【" & xEigyoYMD & "】", agPosExeID, CInt(agLogFlg))

    On Error GoTo Error_Proc
    
    '精算別とｵｰﾀﾞｰ別のデータに振分け
    xTempInt = 0
    xRow = cGetArrayCount(agstrCsvData) - 1
    If xRow >= 0 Then
        ReDim xTempTbl(13, xTempInt)
        For j = 0 To xRow
            For i = 0 To UBound(xTempTbl, 2)
                If xTempTbl(0, i) = agstrCsvData(1, j) Then
                    'ｵｰﾀﾞｰ別のデータ
                    xTempTbl(5, i) = agstrCsvData(47, j)         'ｵｰﾀﾞｰ別組数
                    xTempTbl(6, i) = agstrCsvData(46, j)         'ｵｰﾀﾞｰ別客数
                    If apintJikanbetuZeiFlg = 1 Then
                    '--- 税抜き
                        If apintJikanNebikiFlg = 0 Then
                        '--- 値割引後
                            xTempTbl(7, i) = agstrCsvData(35, j)     'ｵｰﾀﾞｰ別金額（税抜き・値割引後）
                        Else
                        '--- 値割引前
                            xTempTbl(7, i) = agstrCsvData(31, j)     'ｵｰﾀﾞｰ別金額（税抜き・値割引前）
                        End If
                    Else
                    '--- 税込み(内税込み金額+外税金額)
                        If apintJikanNebikiFlg = 0 Then
                        '--- 値割引後
                            xTempTbl(7, i) = agstrCsvData(37, j) + agstrCsvData(51, j)  'ｵｰﾀﾞｰ別金額（税込み・値割引後）
                        Else
                        '--- 値割引前
                            xTempTbl(7, i) = agstrCsvData(33, j) + agstrCsvData(51, j)  'ｵｰﾀﾞｰ別金額（税込み・値割引前）
                        End If
                    End If
                    If apintJikanbetuZeiFlg = 1 Then
                        xTempTbl(11, i) = agstrCsvData(4 - 1, j)    '店内飲食 金額 ← 店内飲食 合計Ⅰ(内税抜)金額
                        xTempTbl(12, i) = agstrCsvData(8 - 1, j)    'ﾃｲｸｱｳﾄ   金額 ← ﾃｲｸｱｳﾄ   合計Ⅰ(内税抜)金額
                        xTempTbl(13, i) = agstrCsvData(16 - 1, j)   '店頭売上 金額 ← 店頭売上 合計Ⅰ(内税抜)金額
                    Else
                        xTempTbl(11, i) = agstrCsvData(6 - 1, j)    '店内飲食 金額 ← 店内飲食 合計Ⅱ(内税込)金額
                        xTempTbl(12, i) = agstrCsvData(10 - 1, j)   'ﾃｲｸｱｳﾄ   金額 ← ﾃｲｸｱｳﾄ   合計Ⅱ(内税込)金額
                        xTempTbl(13, i) = agstrCsvData(18 - 1, j)   '店頭売上 金額 ← 店頭売上 合計Ⅱ(内税込)金額
                    End If
                    Exit For
                End If
            Next
            If i = UBound(xTempTbl, 2) + 1 Then
                '精算別のデータ
                ReDim Preserve xTempTbl(13, xTempInt)
                xTempTbl(0, xTempInt) = agstrCsvData(1, j)      '開始時間
                xTempTbl(1, xTempInt) = agstrCsvData(2, j)      '終了時間
                xTempTbl(2, xTempInt) = agstrCsvData(47, j)     '精算別組数
                xTempTbl(3, xTempInt) = agstrCsvData(46, j)     '精算別客数
                If apintJikanbetuZeiFlg = 1 Then
                '--- 税抜き
                    If apintJikanNebikiFlg = 0 Then
                    '--- 値割引後
                        xTempTbl(4, xTempInt) = agstrCsvData(35, j)     '精算別金額（税抜き・値割引後）
                    Else
                    '--- 値割引前
                        xTempTbl(4, xTempInt) = agstrCsvData(31, j)     '精算別金額（税抜き・値割引前）
                    End If
                Else
                '--- 税込み(内税込み金額+外税金額)
                    If apintJikanNebikiFlg = 0 Then
                    '--- 値割引後
                        xTempTbl(4, xTempInt) = agstrCsvData(37, j) + agstrCsvData(51, j)  '精算別金額（税込み・値割引後）
                    Else
                    '--- 値割引前
                        xTempTbl(4, xTempInt) = agstrCsvData(33, j) + agstrCsvData(51, j)  '精算別金額（税込み・値割引前）
                    End If
                End If
                xTempTbl(5, xTempInt) = agstrCsvData(47, j)     'ｵｰﾀﾞｰ別組数 ｵｰﾀﾞｰが無い場合の為
                xTempTbl(6, xTempInt) = agstrCsvData(46, j)     'ｵｰﾀﾞｰ別客数 ｵｰﾀﾞｰが無い場合の為
                If apintJikanbetuZeiFlg = 1 Then
                '--- 税抜き
                    If apintJikanNebikiFlg = 0 Then
                    '--- 値割引後
                        xTempTbl(7, xTempInt) = agstrCsvData(35, j)     'ｵｰﾀﾞｰ別金額（税抜き・値割引後） ｵｰﾀﾞｰが無い場合の為
                    Else
                    '--- 値割引前
                        xTempTbl(7, xTempInt) = agstrCsvData(31, j)     'ｵｰﾀﾞｰ別金額（税抜き・値割引前） ｵｰﾀﾞｰが無い場合の為
                    End If
                Else
                '--- 税込み（内税込み金額 + 外税金額）
                    If apintJikanNebikiFlg = 0 Then
                    '--- 値割引後
                        xTempTbl(7, xTempInt) = agstrCsvData(37, j) + agstrCsvData(51, j)  'ｵｰﾀﾞｰ別金額（税込み・値割引後） ｵｰﾀﾞｰが無い場合の為
                    Else
                    '--- 値割引前
                        xTempTbl(7, xTempInt) = agstrCsvData(33, j) + agstrCsvData(51, j)  'ｵｰﾀﾞｰ別金額（税込み・値割引前） ｵｰﾀﾞｰが無い場合の為
                    End If
                End If
                If apintJikanbetuZeiFlg = 1 Then
                    xTempTbl(8, xTempInt) = agstrCsvData(4 - 1, j)      '店内飲食 金額 ← 店内飲食 合計Ⅰ(内税抜)金額
                    xTempTbl(9, xTempInt) = agstrCsvData(8 - 1, j)      'ﾃｲｸｱｳﾄ   金額 ← ﾃｲｸｱｳﾄ   合計Ⅰ(内税抜)金額
                    xTempTbl(10, xTempInt) = agstrCsvData(16 - 1, j)    '店頭売上 金額 ← 店頭売上 合計Ⅰ(内税抜)金額
                    'ｵｰﾀﾞｰが無い場合の為、精算の値をｵｰﾀﾞｰにｾｯﾄ
                    xTempTbl(11, xTempInt) = agstrCsvData(4 - 1, j)     '店内飲食 金額 ← 店内飲食 合計Ⅰ(内税抜)金額
                    xTempTbl(12, xTempInt) = agstrCsvData(8 - 1, j)     'ﾃｲｸｱｳﾄ   金額 ← ﾃｲｸｱｳﾄ   合計Ⅰ(内税抜)金額
                    xTempTbl(13, xTempInt) = agstrCsvData(16 - 1, j)    '店頭売上 金額 ← 店頭売上 合計Ⅰ(内税抜)金額
                Else
                    xTempTbl(8, xTempInt) = agstrCsvData(6 - 1, j)      '店内飲食 金額 ← 店内飲食 合計Ⅱ(内税込)金額
                    xTempTbl(9, xTempInt) = agstrCsvData(10 - 1, j)     'ﾃｲｸｱｳﾄ   金額 ← ﾃｲｸｱｳﾄ   合計Ⅱ(内税込)金額
                    xTempTbl(10, xTempInt) = agstrCsvData(18 - 1, j)    '店頭売上 金額 ← 店頭売上 合計Ⅱ(内税込)金額
                    'ｵｰﾀﾞｰが無い場合の為、精算の値をｵｰﾀﾞｰにｾｯﾄ
                    xTempTbl(11, xTempInt) = agstrCsvData(6 - 1, j)     '店内飲食 金額 ← 店内飲食 合計Ⅱ(内税込)金額
                    xTempTbl(12, xTempInt) = agstrCsvData(10 - 1, j)    'ﾃｲｸｱｳﾄ   金額 ← ﾃｲｸｱｳﾄ   合計Ⅱ(内税込)金額
                    xTempTbl(13, xTempInt) = agstrCsvData(18 - 1, j)    '店頭売上 金額 ← 店頭売上 合計Ⅱ(内税込)金額
                End If
                xTempInt = xTempInt + 1
            End If
        Next

        'Z_速報_TEC時間別精算を開く
        dbSQL = " SELECT * FROM Z_速報_TEC時間別精算 "
        dbSQL = dbSQL & " WHERE 作成日時   = " & aptypeParam.strSakuseiDate
        dbSQL = dbSQL & "   AND SESSIONID  = " & aptypeParam.strSessionId
        dbSQL = dbSQL & "   AND サーバー名 = " & aptypeParam.strServerName
        dbSQL = dbSQL & "   AND 企業CD = " & xKigyoCD
        dbSQL = dbSQL & "   AND 店NO = " & xTenpoCd
        dbSQL = dbSQL & "   AND REGNO = " & xPOSNo
        dbSQL = dbSQL & "   AND 営業日付 = '" & xEigyoYMD & "'"
        dbSQL = dbSQL & "   AND 日計ZCT = " & xZct
        xCnt = 0
        adoConn.CommandTimeout = CON_ORIGIN_TIMEOUT
        adoConn.Execute dbSQL, xCnt
        
        dbSQLWhere = ""
        dbSQLWhere = dbSQLWhere & "       作成日時   =" & aptypeParam.strSakuseiDate
        dbSQLWhere = dbSQLWhere & "   AND SESSIONID  =" & aptypeParam.strSessionId
        dbSQLWhere = dbSQLWhere & "   AND サーバー名 =" & aptypeParam.strServerName

        If xCnt = 0 Then
            For i = 0 To UBound(xTempTbl, 2)
                '時間帯設定DATA
                xTempStr = CStr(Format(xTempTbl(0, i), "0000"))
                Select Case Right(xTempStr, 2)
                    Case "01"
                        xTempStr = Left(xTempStr, 2) & "00"
                    Case "31"
                        xTempStr = Left(xTempStr, 2) & "30"
                End Select
                ' -1時間をする必要はないと思われるので削除
                xTempStr = Format(Left(xTempStr, 2) & ":" & Right(xTempStr, 2) & ":00", "hh:mm:ss")

                If CStr(xTempTbl(0, i)) <> CStr(xTempTbl(1, i)) Then
                    If cDaoGetData("Z_速報_TEC時間別精算", "企業CD", dbSQLWhere & " AND 企業CD=" & xKigyoCD & " AND 店NO=" & xTenpoCd & " AND 営業日付 = '" & xEigyoYMD & "' AND 日計ZCT=" & xZct & " AND 時間帯設定DATA = '" & xTempStr & "'", xTemp) = False Then
                        dbSQL = "INSERT INTO Z_速報_TEC時間別精算 ("
                        dbSQL = dbSQL & "作成日時,SESSIONID,サーバー名,"
                        dbSQL = dbSQL & "企業CD,営業日付,天候,店NO,REGNO,日付,時刻,日計ZCT,時間帯設定DATA,点数組数,客数,金額) "
                        dbSQL = dbSQL & "VALUES "
                        dbSQL = dbSQL & "(" & aptypeParam.strSakuseiDate & ","          ' 作成日時
                        dbSQL = dbSQL & aptypeParam.strSessionId & ","                  ' SESSIONID
                        dbSQL = dbSQL & aptypeParam.strServerName & ","                 ' サーバー名
                        dbSQL = dbSQL & xKigyoCD & ","
                        dbSQL = dbSQL & "'" & xEigyoYMD & "',"
                        dbSQL = dbSQL & "" & pTenko & ","
                        dbSQL = dbSQL & "" & xTenpoCd & ","
                        dbSQL = dbSQL & "" & xPOSNo & ","
                        dbSQL = dbSQL & "'" & Format(xKoushinYMD, "yyyymmdd") & "',"
                        dbSQL = dbSQL & "'" & Format(xKoushinYMD, "hh:mm") & "',"
                        dbSQL = dbSQL & "" & xZct & ","
                        dbSQL = dbSQL & "'" & xTempStr & "',"
                        dbSQL = dbSQL & "" & xTempTbl(2, i) & ","
                        dbSQL = dbSQL & "" & xTempTbl(3, i) & ","
                        dbSQL = dbSQL & "" & xTempTbl(4, i) & ")"
                        adoConn.CommandTimeout = CON_ORIGIN_TIMEOUT
                        adoConn.Execute dbSQL
                    Else
                        dbSQL = "UPDATE Z_速報_TEC時間別精算 SET"
                        dbSQL = dbSQL & " 点数組数 = 点数組数 " + xTempTbl(2, i)
                        dbSQL = dbSQL & ",客数 = 客数 " + xTempTbl(3, i)
                        dbSQL = dbSQL & ",金額 = 金額 " + xTempTbl(4, i)
                        dbSQL = dbSQL & " WHERE 作成日時   =" & aptypeParam.strSakuseiDate
                        dbSQL = dbSQL & "   AND SESSIONID  =" & aptypeParam.strSessionId
                        dbSQL = dbSQL & "   AND サーバー名 =" & aptypeParam.strServerName
                        dbSQL = dbSQL & "   AND 企業CD = " & xKigyoCD
                        dbSQL = dbSQL & "   AND 店NO = " & xTenpoCd
                        dbSQL = dbSQL & "   AND 営業日付 = '" & xEigyoYMD & "'"
                        dbSQL = dbSQL & "   AND REGNO = " & xPOSNo
                        dbSQL = dbSQL & "   AND 日計ZCT = " & xZct
                        dbSQL = dbSQL & "   AND 時間帯設定DATA = '" & xTempStr & "'"

                        adoConn.CommandTimeout = CON_ORIGIN_TIMEOUT
                        adoConn.Execute dbSQL
                    End If

                    If cDaoGetData("Z_速報_TEC時間別会計精算", "企業CD", dbSQLWhere & " AND 企業CD=" & xKigyoCD & " AND 店NO=" & xTenpoCd & " AND 営業日付 = '" & xEigyoYMD & "' AND 日計ZCT=" & xZct & " AND 時間帯設定DATA = '" & xTempStr & "'", xTemp) = False Then
                        dbSQL = "INSERT INTO Z_速報_TEC時間別会計精算 ("
                        dbSQL = dbSQL & "作成日時,SESSIONID,サーバー名,"
                        dbSQL = dbSQL & "企業CD,営業日付,天候,店NO,REGNO,日付,時刻,日計ZCT,時間帯設定DATA,点数組数,客数,金額) "
                        dbSQL = dbSQL & "VALUES "
                        dbSQL = dbSQL & "(" & aptypeParam.strSakuseiDate & ","          ' 作成日時
                        dbSQL = dbSQL & aptypeParam.strSessionId & ","                  ' SESSIONID
                        dbSQL = dbSQL & aptypeParam.strServerName & ","                 ' サーバー名
                        dbSQL = dbSQL & xKigyoCD & ","
                        dbSQL = dbSQL & "'" & xEigyoYMD & "',"
                        dbSQL = dbSQL & "" & pTenko & ","
                        dbSQL = dbSQL & "" & xTenpoCd & ","
                        dbSQL = dbSQL & "" & xPOSNo & ","
                        dbSQL = dbSQL & "'" & Format(xKoushinYMD, "yyyymmdd") & "',"
                        dbSQL = dbSQL & "'" & Format(xKoushinYMD, "hh:mm") & "',"
                        dbSQL = dbSQL & "" & xZct & ","
                        dbSQL = dbSQL & "'" & xTempStr & "',"
                        dbSQL = dbSQL & "" & xTempTbl(5, i) & ","
                        dbSQL = dbSQL & "" & xTempTbl(6, i) & ","
                        dbSQL = dbSQL & "" & xTempTbl(7, i) & ")"
                        adoConn.CommandTimeout = CON_ORIGIN_TIMEOUT
                        adoConn.Execute dbSQL
                    Else
                        dbSQL = "UPDATE Z_速報_TEC時間別会計精算 SET"
                        dbSQL = dbSQL & " 点数組数 = 点数組数 " + xTempTbl(5, i)
                        dbSQL = dbSQL & ",客数 = 客数 " + xTempTbl(6, i)
                        dbSQL = dbSQL & ",金額 = 金額 " + xTempTbl(7, i)
                        dbSQL = dbSQL & " WHERE 作成日時   =" & aptypeParam.strSakuseiDate
                        dbSQL = dbSQL & "   AND SESSIONID  =" & aptypeParam.strSessionId
                        dbSQL = dbSQL & "   AND サーバー名 =" & aptypeParam.strServerName
                        dbSQL = dbSQL & "   AND 企業CD = " & xKigyoCD
                        dbSQL = dbSQL & "   AND 店NO = " & xTenpoCd
                        dbSQL = dbSQL & "   AND 営業日付 = '" & xEigyoYMD & "'"
                        dbSQL = dbSQL & "   AND REGNO = " & xPOSNo
                        dbSQL = dbSQL & "   AND 日計ZCT = " & xZct
                        dbSQL = dbSQL & "   AND 時間帯設定DATA = '" & xTempStr & "'"
                        adoConn.CommandTimeout = CON_ORIGIN_TIMEOUT
                        adoConn.Execute dbSQL
                    End If
                End If
            Next
        Else
            'ﾛｸﾞ出力 (重複ﾃﾞｰﾀ有り)
            Call csPutLog("afInsWKJikan", "重複ﾃﾞｰﾀ有り　企業【" & xKigyoCD & "】店舗【" & xTenpoCd & "】売上日【" & xEigyoYMD & "】精算回数【" & xZct & "】", agPosExeID)
        End If
    
    End If

    afInsWKJikan = True
    Exit Function
'☆☆☆　異常処理  ☆☆☆
Error_Proc:
    agErrFlg = 1
    'メール設定
    xErrStr = Err.Description
    Call csErrorSet(xErrStr, agSysError(), "afInsWKJikan")
    Call csErrorSet("企業CD【" & xKigyoCD & "】店舗CD【" & xTenpoCd & "】売上日【" & xEigyoYMD & "】【" & aplngGyo & "行目】", agSysError(), "afInsWKJikan")        'ASPITﾒｰﾙ設定
    'エラーログ出力
    Call csPutLog("afInsWKJikan", xErrStr & " 企業CD【" & xKigyoCD & "】店舗CD【" & xTenpoCd & "】売上日【" & xEigyoYMD & "】【" & aplngGyo & "行目】", agPosExeID)
End Function

Private Function afInsZTTOTAL() As Boolean
'************************************************************************
'*  関数名　　: afInsZTTOTAL()
'*  機能概要　: Z_速報_合計ﾄﾗﾝｻﾞｸｼｮﾝへのﾃﾞｰﾀｾｯﾄ
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: Rev 17.6.7 No.16_098 売上速報対応(TECPOS)(s-579) 新規作成 by 西野
'************************************************************************
Const P_CON_COL_RECEIPT_NO = 0
Const P_CON_COL_TORIHIKI_SYUBETSU = 1
Const P_CON_COL_VOID_RECEIPT_NO = 2
Const P_CON_COL_ATSUKAISHA_NO = 3
Const P_CON_COL_DENPYO_NO = 8
Const P_CON_COL_TABLE_NO = 9
Const P_CON_COL_KAIKEI_DATE = 15
Const P_CON_COL_KAIKEI_NINZU = 19

Const P_CON_COL_HOUSHIRYO1_KIN = 91
Const P_CON_COL_HOUSHIRYO2_KIN = 95
Const P_CON_COL_SEKIRYO_KIN = 99
Const P_CON_COL_HASU_NEBIKI_KIN = 103
Const P_CON_COL_SHOHIZEI_SOTO = 121
Const P_CON_COL_SHOHIZEI_UCHI = 122
Const P_CON_COL_SHOHIZEI_SOTO_TAISHOGAKU = 123
Const P_CON_COL_SHOHIZEI_UCHI_TAISHOGAKU = 124
Const P_CON_COL_SHOHIZEI_HIKAZEI_TAISHOGAKU = 125
Const P_CON_COL_SEIKYU_KIN = 126

Dim xErrStr As String

    afInsZTTOTAL = False
    On Error GoTo Error_Proc
    
    Call csPutLog("afInsZTTOTAL", "配列→Z_速報_合計ﾄﾗﾝｻﾞｸｼｮﾝ　企業【" & xKigyoCD & "】店舗【" & xTenpoCd & "】売上日【" & xEigyoYMD & "】", agPosExeID, CInt(agLogFlg))

    Dim xIdx As Long
    Dim xSql As String
    
    For xIdx = 2 To UBound(agstrCsvData, 2)
        xSql = ""
        xSql = xSql & "INSERT "
        xSql = xSql & "INTO Z_速報_TEC合計ﾄﾗﾝｻﾞｸｼｮﾝ ( "
        xSql = xSql & "    [作成日時] "
        xSql = xSql & "  , [SESSIONID] "
        xSql = xSql & "  , [サーバー名] "
        xSql = xSql & "  , [企業CD] "
        xSql = xSql & "  , [営業日付] "
        xSql = xSql & "  , [店番] "
        xSql = xSql & "  , [ﾚｼｰﾄNo] "
        xSql = xSql & "  , [取引種別] "
        xSql = xSql & "  , [VOIDﾚｼｰﾄNo] "
        xSql = xSql & "  , [扱者No] "
        xSql = xSql & "  , [伝票No] "
        xSql = xSql & "  , [テーブルNo] "
        xSql = xSql & "  , [会計日時] "
        xSql = xSql & "  , [会計人数] "
        xSql = xSql & "  , [奉仕料1_金額] "
        xSql = xSql & "  , [奉仕料2_深夜料金_金額] "
        xSql = xSql & "  , [席料_金額] "
        xSql = xSql & "  , [端数値引金額] "
        xSql = xSql & "  , [消費税_外] "
        xSql = xSql & "  , [消費税_内] "
        xSql = xSql & "  , [消費税_外_対象額] "
        xSql = xSql & "  , [消費税_内_対象額] "
        xSql = xSql & "  , [消費税非課税対象額] "
        xSql = xSql & "  , [請求金額] "
        xSql = xSql & ") "
        xSql = xSql & "VALUES ( "
        xSql = xSql & "   " & aptypeParam.strSakuseiDate                '' 作成日時
        xSql = xSql & "  ," & aptypeParam.strSessionId                  '' SESSIONID
        xSql = xSql & "  ," & aptypeParam.strServerName                 '' サーバー名
        xSql = xSql & "  , " & xKigyoCD
        xSql = xSql & "  , '" & xEigyoYMD & "'"
        xSql = xSql & "  , " & xTenpoCd
        xSql = xSql & "  , '" & agstrCsvData(P_CON_COL_RECEIPT_NO, xIdx) & "'"
        xSql = xSql & "  , " & agstrCsvData(P_CON_COL_TORIHIKI_SYUBETSU, xIdx)
        xSql = xSql & "  , " & IIf(Trim(agstrCsvData(P_CON_COL_VOID_RECEIPT_NO, xIdx)) <> "", "'" & Trim(agstrCsvData(P_CON_COL_VOID_RECEIPT_NO, xIdx)) & "'", "NULL")
        xSql = xSql & "  , '" & agstrCsvData(P_CON_COL_ATSUKAISHA_NO, xIdx) & "'"
        xSql = xSql & "  , " & IIf(Trim(agstrCsvData(P_CON_COL_DENPYO_NO, xIdx)) <> "", "'" & Trim(agstrCsvData(P_CON_COL_DENPYO_NO, xIdx)) & "'", "NULL")
        xSql = xSql & "  , " & IIf(Trim(agstrCsvData(P_CON_COL_TABLE_NO, xIdx)) <> "", "'" & Trim(agstrCsvData(P_CON_COL_TABLE_NO, xIdx)) & "'", "NULL")
        xSql = xSql & "  , '" & afGetDateFromYYYYMMDDHHMMSS(agstrCsvData(P_CON_COL_KAIKEI_DATE, xIdx)) & "'"
        xSql = xSql & "  , " & agstrCsvData(P_CON_COL_KAIKEI_NINZU, xIdx)
        xSql = xSql & "  , " & agstrCsvData(P_CON_COL_HOUSHIRYO1_KIN, xIdx)
        xSql = xSql & "  , " & agstrCsvData(P_CON_COL_HOUSHIRYO2_KIN, xIdx)
        xSql = xSql & "  , " & agstrCsvData(P_CON_COL_SEKIRYO_KIN, xIdx)
        xSql = xSql & "  , " & agstrCsvData(P_CON_COL_HASU_NEBIKI_KIN, xIdx)
        xSql = xSql & "  , " & agstrCsvData(P_CON_COL_SHOHIZEI_SOTO, xIdx)
        xSql = xSql & "  , " & agstrCsvData(P_CON_COL_SHOHIZEI_UCHI, xIdx)
        xSql = xSql & "  , " & agstrCsvData(P_CON_COL_SHOHIZEI_SOTO_TAISHOGAKU, xIdx)
        xSql = xSql & "  , " & agstrCsvData(P_CON_COL_SHOHIZEI_UCHI_TAISHOGAKU, xIdx)
        xSql = xSql & "  , " & agstrCsvData(P_CON_COL_SHOHIZEI_HIKAZEI_TAISHOGAKU, xIdx)
        xSql = xSql & "  , " & agstrCsvData(P_CON_COL_SEIKYU_KIN, xIdx)
        xSql = xSql & ") "
        adoConn.CommandTimeout = CON_ORIGIN_TIMEOUT
        adoConn.Execute xSql
    Next
    
    afInsZTTOTAL = True
    Exit Function
    
    '☆☆☆　異常処理  ☆☆☆
Error_Proc:
    agErrFlg = 1
    'メール設定
    xErrStr = Err.Description
    Call csErrorSet(xErrStr, agSysError(), "afInsZTTOTAL")
    Call csErrorSet("企業CD【" & xKigyoCD & "】店舗CD【" & xTenpoCd & "】売上日【" & xEigyoYMD & "】【" & aplngGyo & "行目】", agSysError(), "afInsZTTOTAL")        'ASPITﾒｰﾙ設定
    'エラーログ出力
    Call csPutLog("afInsZTTOTAL", xErrStr & " 企業CD【" & xKigyoCD & "】店舗CD【" & xTenpoCd & "】売上日【" & xEigyoYMD & "】【" & aplngGyo & "行目】", agPosExeID)
End Function

Function afGetDateFromYYYYMMDDHHMMSS(ByVal xstrDate)
'************************************************************************
'*  関数名　　: afGetDateFromYYYYMMDDHHMMSS()
'*  機能概要　: YYYYMMDDHHMMSS --> YYYY/MM/DD hh:mm:ss  へ変換
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: Rev 17.6.7 No.16_098 売上速報対応(TECPOS)(s-579) 新規作成 by 西野
'************************************************************************
    Dim xYear As String
    Dim xMonth As String
    Dim xDay As String
    Dim xHour As String
    Dim xMinutes As String
    Dim xSecond As String
    
    xYear = Mid(xstrDate, 1, 4)
    xMonth = Mid(xstrDate, 5, 2)
    xDay = Mid(xstrDate, 7, 2)
    xHour = Mid(xstrDate, 9, 2)
    xMinutes = Mid(xstrDate, 11, 2)
    xSecond = Mid(xstrDate, 13, 2)

    afGetDateFromYYYYMMDDHHMMSS = xYear & "/" & xMonth & "/" & xDay & " " & xHour & ":" & xMinutes & ":" & xSecond
End Function

Private Function afGetKeyData()
'************************************************************************
'*  関数名　　: afGetKeyData()
'*  機能概要　: Z_速報_TEC取引別精算からA系に登録するｷｰ項目を取得
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: Rev 17.6.7 No.16_098 売上速報対応(TECPOS)(s-579) 新規作成 by 西野
'************************************************************************
    Dim xSql As String
    Dim xErrStr As String

    afGetKeyData = False

    On Error GoTo Error_Proc

    Call csPutLog("afGetKeyData", "ｷｰ項目取得", agPosExeID, CInt(agLogFlg))
    
    xSql = "SELECT DISTINCT 企業CD, 店NO, 営業日付, MAX(日計ZCT) "
    xSql = xSql & "  FROM Z_速報_TEC取引別精算 "
    xSql = xSql & " WHERE 作成日時   =" & aptypeParam.strSakuseiDate
    xSql = xSql & "   AND SESSIONID  =" & aptypeParam.strSessionId
    xSql = xSql & "   AND サーバー名 =" & aptypeParam.strServerName
    xSql = xSql & " GROUP BY 企業CD, 店NO, 営業日付 "
    xSql = xSql & " ORDER BY 企業CD, 店NO, 営業日付 "
    Select Case cDaoSel2Mem(xSql, agstrKey())
    Case SQL_SUCCESS
    Case Else
        Exit Function
    End Select

    afGetKeyData = True
    Exit Function

Error_Proc:
    agErrFlg = 1
    'メール設定
    xErrStr = Err.Description
    Call csErrorSet(xErrStr, agSysError(), "afGetKeyData")
    Call csErrorSet("企業CD【" & xKigyoCD & "】店舗CD【" & xTenpoCd & "】売上日【" & xEigyoYMD & "】【" & aplngGyo & "行目】", agSysError(), "afGetKeyData")        'ASPITﾒｰﾙ設定
    'エラーログ出力
    Call csPutLog("afGetKeyData", xErrStr & " 企業CD【" & xKigyoCD & "】店舗CD【" & xTenpoCd & "】売上日【" & xEigyoYMD & "】【" & aplngGyo & "行目】", agPosExeID)
End Function

Public Function cfGetWeekCd(xDate As String, xWeekFirst As Integer, xWeekDay As String, _
                            xKessan As String, xYFlg As Integer, xMFlg As Integer) As Long
'************************************************************************
'*  関数名　　: cfGetWeekCd()
'*  版数　　　: 001
'*  機能概要　: 週CDを返す
'*  引数　　　: xDate:対象日付(yyyy/mm/dd)
'*  引数　　　: xWeekFist:週初曜日, xWeedDay:週初日(mm/dd)
'*  引数　　　: xKessan:決算月&決算日(mm/dd), xYFlg:年度ﾌﾗｸﾞ, xMFlg:月度ﾌﾗｸﾞ
'*  戻り値　　: 週CD(yyyy99)
'*  備考　　　:
'*  更新履歴　: Rev 17.6.7 No.16_098 売上速報対応(TECPOS)(s-579) 新規作成 by 西野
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
    xTempDay = Format(DateAdd("d", -xCnt, xTempWeekDay), "yyyy/mm/dd")

    If xTempDay > xDate Then
        xTempWeekDay = Format(xDate, "yyyy") & "/" & xWeekDay
        xYoubi = CInt(Format(xTempWeekDay, "w"))                        '週初日の曜日を取得
        xCnt = IIf(xYoubi - xWeekFirst < 0, xYoubi - xWeekFirst + 7, xYoubi - xWeekFirst)
        xTempDay = Format(DateAdd("d", -xCnt, xTempWeekDay), "yyyy/mm/dd")

        If xTempDay <= xDate Then
            xFirstDay = xTempDay
        Else
            xTempWeekDay = DateAdd("yyyy", -1, Format(xDate, "yyyy") & "/" & xWeekDay)
            xYoubi = CInt(Format(xTempWeekDay, "w"))                        '週初日の曜日を取得
            xCnt = IIf(xYoubi - xWeekFirst < 0, xYoubi - xWeekFirst + 7, xYoubi - xWeekFirst)
            xFirstDay = Format(DateAdd("d", -xCnt, xTempWeekDay), "yyyy/mm/dd")
        End If
    Else
        xFirstDay = xTempDay
    End If

    xMonth = csGetGetudo(xTempWeekDay, CInt(Right(xKessan, 2)), xMFlg)      '月度取得
    xNendo = cfGetNendo(xMonth, CInt(Left(xKessan, 2)), xYFlg)                 '年度取得

    xSpan = DateDiff("w", xFirstDay, xDate) + 1        '日付の間隔を取得

    cfGetWeekCd = CCur(CStr(xNendo) & CStr(Format(xSpan, "00")))
End Function

Function csGetGetudo(xDate As String, xShime As Integer, xFlg As Integer) As String
'************************************************************************
'*  関数名　　: csGetGetudo()
'*  版数　　　: 001
'*  機能概要　: 月度を返す
'*  引数　　　: xDate:入力日付, xShime:締日
'*            : xFlg:
'*  戻り値　　: 月度
'*  備考　　　:
'*  更新履歴　: Rev 17.6.7 No.16_098 売上速報対応(TECPOS)(s-579) 新規作成 by 西野
'************************************************************************

    If CInt(xFlg) = 0 Then
        If CInt(Format(xDate, "d")) > CInt(xShime) Or CInt(xShime) = 99 Then
            csGetGetudo = Format(xDate, "yyyy/mm")
        Else
            csGetGetudo = Format(DateAdd("m", -1, xDate), "yyyy/mm")
        End If
    Else
        If CInt(Format(xDate, "d")) <= CInt(xShime) Then
            csGetGetudo = Format(xDate, "yyyy/mm")
        Else
            csGetGetudo = Format(DateAdd("m", 1, xDate), "yyyy/mm")
        End If
    End If

End Function

Function cfGetNendo(apstrTaishoYM, apstrKessanM, apintNendoFlg)
'************************************************************************
'*  関数名　　: function cfGetNendo(apstrTaishoYM,apstrKessanM,apstrNendoFlg)
'*  版数　　　: 001
'*  機能概要　: 年度を取得する
'*  引数　　　: apstrTaishoM：対象年月度(yyyy/mm)、apstrKessanM：決算月度(mm)、apstrNendoFlg：年度ﾌﾗｸﾞ
'*  戻り値　　: 年度(yyyy)
'*  備考　　　:
'*  更新履歴　: Rev 17.6.7 No.16_098 売上速報対応(TECPOS)(s-579) 新規作成 by 西野
'************************************************************************
    If (apstrKessanM = "12") Then
        cfGetNendo = DatePart("yyyy", apstrTaishoYM & "/01")
    Else
        If (DatePart("m", apstrTaishoYM) > CInt(apstrKessanM)) Then
            cfGetNendo = DatePart("yyyy", DateAdd("yyyy", apintNendoFlg, apstrTaishoYM & "/01"))
        Else
            cfGetNendo = DatePart("yyyy", DateAdd("yyyy", -1, DateAdd("yyyy", apintNendoFlg, apstrTaishoYM & "/01")))
        End If
    End If
End Function

Private Function GetDateData(xDate As String, ByRef xUriageNendo As Integer, _
ByRef xWeekCd As Currency, ByRef xHolidayKbn As Integer, ByVal xKigyo As Long) As Boolean
'************************************************************************
'*  関数名　　: Private Function GetDateData() As Boolean
'*  版数　　　: 001
'*  機能概要　: M_企業等からデータを取得する
'*  引数　　　: xDate           営業日付
'*  　　　　　: xUriageNendo    売上年度
'*  　　　　　: xWeekCd         週CD
'*  　　　　　: xHolidayKbn     休日区分
'*  　　　　　: xKigyo
'*  戻り値　　: True : 成功 ,False : 異常終了
'*  備考　　　:
'*  更新履歴　: Rev 17.6.7 No.16_098 売上速報対応(TECPOS)(s-579) 新規作成 by 西野
'************************************************************************
    Dim xRs As New Recordset
On Error GoTo ErrorHandler

    GetDateData = False

    'M_企業からデータを取得
    dbSQL = "SELECT 決算月,週初日,週初曜日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ,決算日 FROM M_企業 WHERE 企業CD = " & xKigyo
    xRs.ActiveConnection = adoConn
    xRs.Source = dbSQL
    xRs.CursorType = adOpenKeyset
    xRs.LockType = adLockOptimistic
    xRs.Open

    If xRs.EOF Then
        'ﾛｸﾞ出力
        agstrDBError = Replace(Err.Description, "'", "")
        Call csErrorSet(agstrDBError, agSysError(), "GetDateData")
        Exit Function
    End If

    '売上年度
    If (CInt(xRs("決算月")) = 12) Then
        xUriageNendo = CInt(Left(xDate, 4))
    Else

        If (CInt(xRs("決算月")) < CInt(Mid(xDate, 6, 2))) Then

            xUriageNendo = Format(DateAdd("yyyy", CInt(xRs("年度ﾌﾗｸﾞ")), xDate), "yyyy")
        Else
            xUriageNendo = Format(DateAdd("yyyy", CInt(xRs("年度ﾌﾗｸﾞ")) - 1, xDate), "yyyy")

        End If
    End If

    xWeekCd = cfGetWeekCd(xDate, CInt(xRs("週初曜日")), xRs("週初日"), CStr(Format(xRs("決算月"), "00") & "/" & Format(xRs("決算日"), "00")), _
                        CInt(xRs("年度ﾌﾗｸﾞ")), CInt(xRs("月度ﾌﾗｸﾞ")))     '週CD

    xRs.Close
    'M_祝祭日からデータを取得
    dbSQL = "SELECT 年月日 FROM M_祝祭日 WHERE 年月日 = '" & xDate & "'"
    xRs.ActiveConnection = adoConn
    xRs.Source = dbSQL
    xRs.CursorType = adOpenKeyset
    xRs.LockType = adLockReadOnly
    xRs.Open
    If xRs.EOF Then
        Select Case Weekday(xDate)
        Case 1
            xHolidayKbn = 2                                     '休日区分
        Case 7
            xHolidayKbn = 1
        Case Else
            xHolidayKbn = 0
        End Select
    Else
        xHolidayKbn = 2
    End If
    xRs.Close
    Set xRs = Nothing
    
    GetDateData = True

    Exit Function
'*------------------*
'*   異常終了処理   *
'*------------------*
ErrorHandler:
    xRs.Close
    Set xRs = Nothing
    agstrDBError = Replace(Err.Description, "'", "")
    Call csErrorSet(agstrDBError, agSysError(), "GetDateData")     'ASPITﾒｰﾙ設定
End Function

Private Function afGet_ReducedTaxRateSql(ByVal vIdx As Long, ByVal vReducedTaxRateStartDate As String, ByRef rReducedTaxRateSql() As String) As Boolean
'************************************************************************
'*  関数名　　: afGet_ReducedTaxRateSql
'*  機能概要　: 軽減税率対応項目用SQLを取得
'*  引数　　　: vIdx：インデックス(IN)
'*      　　　: vReducedTaxRateStartDate：軽減税率開始日(IN)
'*      　　　: rReducedTaxRateSql：軽減税率対応項目用SQL(OUT)
'*  戻り値　　: True：正常 False：エラー
'*  備考　　　:
'*  更新履歴　: Rev 19.8.14  No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 吉村み
'************************************************************************
Dim xSql As String
Dim xIdxReducedTaxRate As Long
Dim xTaxType() As String                    '税種類設定取得用
Dim xReducedTaxRateItem() As String         '軽減税率項目用
Dim xReducedTaxRateStartKubun As Integer    '軽減税率開始区分
Dim xReducedTaxRateStartKubunName As String '軽減税率開始区分名
Const X_CON_REDUCED_TAX_RATE_START_KUBUN_BEFORE = 1     '軽減税率開始前
Const X_CON_REDUCED_TAX_RATE_START_KUBUN_AFTER_OLD = 2  '軽減税率開始後かつ旧フォーマット
Const X_CON_REDUCED_TAX_RATE_START_KUBUN_AFTER_NEW = 3  '軽減税率開始後かつ新フォーマット

    afGet_ReducedTaxRateSql = False

    '軽減税率開始区分を取得
    If vReducedTaxRateStartDate <= agstrKey(2, vIdx) Then
        '軽減税率開始後
        '[Z_速報_TEC取引別精算]の「軽減税率用」の項目のうち、いずれかの金額が「0」でないかを取得
        xSql = ""
        xSql = xSql & " SELECT"
        xSql = xSql & "   軽減税率用_課税1対象額金額"
        xSql = xSql & "   , 軽減税率用_課税2対象額金額"
        xSql = xSql & "   , 軽減税率用_課税3対象額金額"
        xSql = xSql & "   , 軽減税率用_課税4対象額金額"
        xSql = xSql & "   , 軽減税率用_課税5対象額金額"
        xSql = xSql & "   , 軽減税率用_課税1税額金額"
        xSql = xSql & "   , 軽減税率用_課税2税額金額"
        xSql = xSql & "   , 軽減税率用_課税3税額金額"
        xSql = xSql & "   , 軽減税率用_課税4税額金額"
        xSql = xSql & "   , 軽減税率用_課税5税額金額"
        xSql = xSql & " FROM Z_速報_TEC取引別精算 WITH(NOLOCK)"
        xSql = xSql & " WHERE 作成日時  = " & aptypeParam.strSakuseiDate
        xSql = xSql & "   AND SESSIONID = " & aptypeParam.strSessionId
        xSql = xSql & "   AND サーバー名= " & aptypeParam.strServerName
        xSql = xSql & "   AND 企業CD    = " & agstrKey(0, vIdx)
        xSql = xSql & "   AND 店NO      = " & agstrKey(1, vIdx)
        xSql = xSql & "   AND 営業日付  ='" & agstrKey(2, vIdx) & "'"
        xSql = xSql & "   AND 日計ZCT   = " & agstrKey(3, vIdx)
        Select Case cDaoSel2Mem(xSql, xReducedTaxRateItem())
            Case SQL_SUCCESS
                '軽減税率開始後_旧フォーマット
                xReducedTaxRateStartKubun = X_CON_REDUCED_TAX_RATE_START_KUBUN_AFTER_OLD
                xReducedTaxRateStartKubunName = "軽減税率開始後_旧フォーマット"
                For xIdxReducedTaxRate = 0 To UBound(xReducedTaxRateItem, 2)
                    If CLng(xReducedTaxRateItem(0, xIdxReducedTaxRate)) <> 0 _
                    Or CLng(xReducedTaxRateItem(1, xIdxReducedTaxRate)) <> 0 _
                    Or CLng(xReducedTaxRateItem(2, xIdxReducedTaxRate)) <> 0 _
                    Or CLng(xReducedTaxRateItem(3, xIdxReducedTaxRate)) <> 0 _
                    Or CLng(xReducedTaxRateItem(4, xIdxReducedTaxRate)) <> 0 _
                    Or CLng(xReducedTaxRateItem(5, xIdxReducedTaxRate)) <> 0 _
                    Or CLng(xReducedTaxRateItem(6, xIdxReducedTaxRate)) <> 0 _
                    Or CLng(xReducedTaxRateItem(7, xIdxReducedTaxRate)) <> 0 _
                    Or CLng(xReducedTaxRateItem(8, xIdxReducedTaxRate)) <> 0 _
                    Or CLng(xReducedTaxRateItem(9, xIdxReducedTaxRate)) <> 0 Then
                        '軽減税率開始後_新フォーマット
                        xReducedTaxRateStartKubun = X_CON_REDUCED_TAX_RATE_START_KUBUN_AFTER_NEW
                        xReducedTaxRateStartKubunName = "軽減税率開始後_新フォーマット"
                        Exit For
                    End If
                Next
            Case SQL_DATA_NONE
                '[Z_速報_TEC取引別精算]がデータ無しの場合、[A_速報_日別売上F]の登録は行わないが軽減税率開始後_新フォーマットをセットしておく
                xReducedTaxRateStartKubun = X_CON_REDUCED_TAX_RATE_START_KUBUN_AFTER_NEW
            Case SQL_NG
                Exit Function
        End Select
    Else
        '軽減税率開始前
        xReducedTaxRateStartKubun = X_CON_REDUCED_TAX_RATE_START_KUBUN_BEFORE
        xReducedTaxRateStartKubunName = "軽減税率開始前"
    End If
    Call csPutLog("afGet_ReducedTaxRateSql", "【軽減税率開始日：" & vReducedTaxRateStartDate & "】 【売上日：" & agstrKey(2, vIdx) & "】 " & xReducedTaxRateStartKubunName, agPosExeID, CInt(agLogFlg))
            
    '初期化(軽減税率対応項目)
    rReducedTaxRateSql(0, 0) = "0"  '外税対象売上_標準税率分
    rReducedTaxRateSql(1, 0) = "0"  '外税対象売上_軽減税率分
    rReducedTaxRateSql(0, 1) = "0"  '内税対象売上_標準税率分
    rReducedTaxRateSql(1, 1) = "0"  '内税対象売上_軽減税率分
    rReducedTaxRateSql(0, 2) = "0"  '消費税_標準税率分
    rReducedTaxRateSql(1, 2) = "0"  '消費税_軽減税率分
    rReducedTaxRateSql(0, 3) = "0"  '内税消費税_標準税率分
    rReducedTaxRateSql(1, 3) = "0"  '内税消費税_軽減税率分
    
    Select Case xReducedTaxRateStartKubun
        Case X_CON_REDUCED_TAX_RATE_START_KUBUN_AFTER_OLD
            '軽減税率開始後かつ旧フォーマット
            rReducedTaxRateSql(0, 0) = "SUM(課税1対象額金額)"   '外税対象売上_標準税率分
            rReducedTaxRateSql(1, 0) = "0"                      '外税対象売上_軽減税率分
            rReducedTaxRateSql(0, 1) = "SUM(課税2対象額金額)"   '内税対象売上_標準税率分
            rReducedTaxRateSql(1, 1) = "0"                      '内税対象売上_軽減税率分
            rReducedTaxRateSql(0, 2) = "SUM(税合計金額)"        '消費税_標準税率分
            rReducedTaxRateSql(1, 2) = "0"                      '消費税_軽減税率分
            rReducedTaxRateSql(0, 3) = "SUM(課税2税額金額)"     '内税消費税_標準税率分
            rReducedTaxRateSql(1, 3) = "0"                      '内税消費税_軽減税率分
        Case X_CON_REDUCED_TAX_RATE_START_KUBUN_AFTER_NEW
            '軽減税率開始後かつ新フォーマット
            xSql = ""
            xSql = xSql & " SELECT"
            xSql = xSql & "   税種類CD"
            xSql = xSql & "   , CASE WHEN ISNULL(新税種類開始日, '9999/99/99') > '" & agstrKey(2, vIdx) & "' THEN 消費税区分 ELSE 新消費税区分 END 消費税区分"
            xSql = xSql & "   , CASE WHEN ISNULL(新税種類開始日, '9999/99/99') > '" & agstrKey(2, vIdx) & "' THEN 消費税率区分 ELSE 新消費税率区分 END 消費税率区分"
            xSql = xSql & " FROM M_売上ﾃﾞｰﾀ取込_税種類設定 WITH(NOLOCK)"
            xSql = xSql & "   LEFT JOIN M_売上ﾃﾞｰﾀ取込管理_付加情報 WITH(NOLOCK)"
            xSql = xSql & "     ON M_売上ﾃﾞｰﾀ取込管理_付加情報.企業CD = M_売上ﾃﾞｰﾀ取込_税種類設定.企業CD"
            xSql = xSql & "     AND M_売上ﾃﾞｰﾀ取込管理_付加情報.店舗CD = M_売上ﾃﾞｰﾀ取込_税種類設定.店舗CD"
            xSql = xSql & "     AND M_売上ﾃﾞｰﾀ取込管理_付加情報. POS種別 = M_売上ﾃﾞｰﾀ取込_税種類設定.POS種別"
            xSql = xSql & " WHERE"
            xSql = xSql & "   M_売上ﾃﾞｰﾀ取込_税種類設定.企業CD = " & agstrKey(0, vIdx)
            xSql = xSql & "   AND M_売上ﾃﾞｰﾀ取込_税種類設定.POS種別 IN (0, 14)"
            xSql = xSql & "   AND ("
            xSql = xSql & "     M_売上ﾃﾞｰﾀ取込_税種類設定.店舗CD = " & agstrKey(1, vIdx)
            xSql = xSql & "     OR ("
            xSql = xSql & "       M_売上ﾃﾞｰﾀ取込_税種類設定.店舗CD = 0"
            xSql = xSql & "       AND NOT EXISTS ("
            xSql = xSql & "         SELECT * "
            xSql = xSql & "         FROM M_売上ﾃﾞｰﾀ取込_税種類設定 WITH(NOLOCK)"
            xSql = xSql & "         WHERE 企業CD = " & agstrKey(0, vIdx)
            xSql = xSql & "         AND 店舗CD = " & agstrKey(1, vIdx)
            xSql = xSql & "         AND POS種別 IN (0, 14)"
            xSql = xSql & "       )"
            xSql = xSql & "     )"
            xSql = xSql & "   )"
            Select Case cDaoSel2Mem(xSql, xTaxType())
                Case SQL_SUCCESS
                    For xIdxReducedTaxRate = 0 To UBound(xTaxType, 2)
                        '外税かつ標準税率
                        If xTaxType(1, xIdxReducedTaxRate) = "0" And xTaxType(2, xIdxReducedTaxRate) = "1" Then
                            '外税対象売上_標準税率分
                            rReducedTaxRateSql(0, 0) = rReducedTaxRateSql(0, 0) & "+SUM(軽減税率用_課税" & xTaxType(0, xIdxReducedTaxRate) & "対象額金額)"
                            '消費税_標準税率分
                            rReducedTaxRateSql(0, 2) = rReducedTaxRateSql(0, 2) & "+SUM(軽減税率用_課税" & xTaxType(0, xIdxReducedTaxRate) & "税額金額)"
                        End If
                        '外税かつ軽減税率
                        If xTaxType(1, xIdxReducedTaxRate) = "0" And xTaxType(2, xIdxReducedTaxRate) = "0" Then
                            '外税対象売上_軽減税率分
                            rReducedTaxRateSql(1, 0) = rReducedTaxRateSql(1, 0) & "+SUM(軽減税率用_課税" & xTaxType(0, xIdxReducedTaxRate) & "対象額金額)"
                            '消費税_軽減税率分
                            rReducedTaxRateSql(1, 2) = rReducedTaxRateSql(1, 2) & "+SUM(軽減税率用_課税" & xTaxType(0, xIdxReducedTaxRate) & "税額金額)"
                        End If
                        '内税かつ標準税率
                        If xTaxType(1, xIdxReducedTaxRate) = "1" And xTaxType(2, xIdxReducedTaxRate) = "1" Then
                            '内税対象売上_標準税率分
                            rReducedTaxRateSql(0, 1) = rReducedTaxRateSql(0, 1) & "+SUM(軽減税率用_課税" & xTaxType(0, xIdxReducedTaxRate) & "対象額金額)"
                            '消費税_標準税率分
                            rReducedTaxRateSql(0, 2) = rReducedTaxRateSql(0, 2) & "+SUM(軽減税率用_課税" & xTaxType(0, xIdxReducedTaxRate) & "税額金額)"
                            '内税消費税_標準税率分
                            rReducedTaxRateSql(0, 3) = rReducedTaxRateSql(0, 3) & "+SUM(軽減税率用_課税" & xTaxType(0, xIdxReducedTaxRate) & "税額金額)"
                        End If
                        '内税かつ軽減税率
                        If xTaxType(1, xIdxReducedTaxRate) = "1" And xTaxType(2, xIdxReducedTaxRate) = "0" Then
                            '内税対象売上_軽減税率分
                            rReducedTaxRateSql(1, 1) = rReducedTaxRateSql(1, 1) & "+SUM(軽減税率用_課税" & xTaxType(0, xIdxReducedTaxRate) & "対象額金額)"
                            '消費税_軽減税率分
                            rReducedTaxRateSql(1, 2) = rReducedTaxRateSql(1, 2) & "+SUM(軽減税率用_課税" & xTaxType(0, xIdxReducedTaxRate) & "税額金額)"
                            '内税消費税_軽減税率分
                            rReducedTaxRateSql(1, 3) = rReducedTaxRateSql(1, 3) & "+SUM(軽減税率用_課税" & xTaxType(0, xIdxReducedTaxRate) & "税額金額)"
                        End If
                    Next
                Case SQL_DATA_NONE
                    'デフォルト設定
                    rReducedTaxRateSql(0, 0) = "SUM(軽減税率用_課税3対象額金額)"                                '外税対象売上_標準税率分
                    rReducedTaxRateSql(1, 0) = "SUM(軽減税率用_課税1対象額金額)"                                '外税対象売上_軽減税率分
                    rReducedTaxRateSql(0, 1) = "SUM(軽減税率用_課税4対象額金額)"                                '内税対象売上_標準税率分
                    rReducedTaxRateSql(1, 1) = "SUM(軽減税率用_課税2対象額金額)"                                '内税対象売上_軽減税率分
                    rReducedTaxRateSql(0, 2) = "SUM(軽減税率用_課税3税額金額)+SUM(軽減税率用_課税4税額金額)"    '消費税_標準税率分
                    rReducedTaxRateSql(1, 2) = "SUM(軽減税率用_課税1税額金額)+SUM(軽減税率用_課税2税額金額)"    '消費税_軽減税率分
                    rReducedTaxRateSql(0, 3) = "SUM(軽減税率用_課税4税額金額)"                                  '内税消費税_標準税率分
                    rReducedTaxRateSql(1, 3) = "SUM(軽減税率用_課税2税額金額)"                                  '内税消費税_軽減税率分
                Case SQL_NG
                    Exit Function
            End Select
    End Select

    afGet_ReducedTaxRateSql = True
        
End Function

Private Function afInsert_Sokuhou_Uriage(ByVal pNow As String) As Boolean
'************************************************************************
'*  関数名　　: afInsert_Sokuhou_Uriage(pNow As String) As Boolean
'*  版数　　　: 001
'*  機能概要　: A_速報_日別売上F登録
'*  引数　　　: pNow：更新日付
'*  戻り値　　: True：正常 False：エラー
'*  備考　　　: GAP620 関数:afChk_Uriを元に作成
'*  更新履歴　: Rev 17.6.7   No.16_098 売上速報対応(TECPOS)(s-579) 新規作成 by 西野
'*            : Rev 19.8.14  No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 吉村み
'*            : Rev 19.10.30 No.19_038 売上の出金データ｛テックPOS（ST-98F）｝の税区分種別に自動的に「０」をセットしたい。(s-1010) by 吉村み
'************************************************************************
Dim xSql As String
Dim xIdx As Long
Dim xFlg As Boolean
Dim xUriKbn() As String             '売上区分取得用
Dim xUriKbnSql(1, 4) As String      '支払明細用SQL
Dim xGokeiTran() As String          '合計ﾄﾗﾝ取得用
Dim xRow As Integer
Dim xReducedTaxRateSql(1, 3) As String      '軽減税率対応項目用SQL
Dim xReducedTaxRateStartDate As String      '軽減税率開始日

On Error GoTo ErrorHandler

    afInsert_Sokuhou_Uriage = False
    
    '[M_ｺﾝﾄﾛｰﾙ].[軽減税率開始日]を取得
    If Not cDaoGetData("M_ｺﾝﾄﾛｰﾙ", "軽減税率開始日", "", xReducedTaxRateStartDate) Then
        agstrDBError = Replace(dbErrDescription, "'", "")
        Call csErrorSet(agstrDBError, agSysError(), "afInsert_Sokuhou_Uriage")    'ASPITﾒｰﾙ設定
    End If
    
    aglngKey = cGetArrayCount(agstrKey) - 1
    
    'A_速報_日別売上Fの削除
    xSql = xSql & "DELETE A_速報_日別売上F "
    xSql = xSql & " WHERE 企業CD = " & agstrKey(0, 0)
    xSql = xSql & "   AND 店舗CD = " & agstrKey(1, 0)
    If aglngKey = 0 Then
        xSql = xSql & "   AND 売上日 = '" & agstrKey(2, 0) & "'"
    Else
        xSql = xSql & "   AND 売上日 IN ('" & agstrKey(2, 0) & "'"
        For xIdx = 1 To aglngKey
            xSql = xSql & ",'" & agstrKey(2, xIdx) & "'"
        Next
        xSql = xSql & ")"
    End If
    adoConn.Execute xSql
    
    '売上区分マスタの取得
    Erase xUriKbn
    xFlg = False
    '初期化(支払明細)
    xUriKbnSql(0, 0) = ",0"             'ｸﾚｼﾞｯﾄ回数
    xUriKbnSql(1, 0) = ",0"             'ｸﾚｼﾞｯﾄ金額
    xUriKbnSql(0, 1) = ",SUM(MEDIA釣回数)"  '金券回数
    xUriKbnSql(1, 1) = ",SUM(MEDIA釣金額)"  '金券金額
    xUriKbnSql(0, 2) = ",0"             'ｸｰﾎﾟﾝ釣有回数
    xUriKbnSql(1, 2) = ",0"             'ｸｰﾎﾟﾝ釣有金額
    xUriKbnSql(0, 3) = ",0"             'ｸｰﾎﾟﾝ釣無回数
    xUriKbnSql(1, 3) = ",0"             'ｸｰﾎﾟﾝ釣無金額
    xUriKbnSql(0, 4) = ",0"             '掛売回数
    xUriKbnSql(1, 4) = ",0"             '掛売金額
    xSql = "SELECT 売上区分CD,売上区分,ﾁｹｯﾄCD FROM M_売上区分"
    xSql = xSql & " WHERE 企業CD=" & agstrKey(0, 0) & " AND 店舗CD=" & agstrKey(1, 0)
    xSql = xSql & " AND POS区分=0"
    xSql = xSql & " AND 売上区分CD>1"
    Select Case cDaoSel2Mem(xSql, xUriKbn())
    Case SQL_SUCCESS
        '店舗設定有り
        xFlg = True
    Case SQL_DATA_NONE
        xSql = "SELECT 売上区分CD,売上区分,ﾁｹｯﾄCD FROM M_売上区分"
        xSql = xSql & " WHERE 企業CD=" & agstrKey(0, 0) & " AND 店舗CD=0"
        xSql = xSql & " AND POS区分=0"
        xSql = xSql & " AND 売上区分CD>1"
        Select Case cDaoSel2Mem(xSql, xUriKbn())
            Case SQL_SUCCESS
                '企業設定有り
                xFlg = True
            Case SQL_DATA_NONE
                '企業設定,店舗設定共に無し
            Case SQL_NG
                agstrDBError = Replace(dbErrDescription, "'", "")
                Call csErrorSet(agstrDBError, agSysError(), "afInsert_Sokuhou_Uriage") 'ASPITﾒｰﾙ設定
        End Select
    Case SQL_NG
        agstrDBError = Replace(dbErrDescription, "'", "")
        Call csErrorSet(agstrDBError, agSysError(), "afInsert_Sokuhou_Uriage")         'ASPITﾒｰﾙ設定
    End Select

    If xFlg Then
        '売上区分ﾏｽﾀ有り
        For xRow = 0 To UBound(xUriKbn, 2)
            If CInt(xUriKbn(1, xRow)) > 0 And CInt(xUriKbn(1, xRow)) <= 5 Then
                xUriKbnSql(0, xUriKbn(1, xRow) - 1) = xUriKbnSql(0, xUriKbn(1, xRow) - 1) & "+SUM(計" & xUriKbn(0, xRow) & "回数)"
                xUriKbnSql(1, xUriKbn(1, xRow) - 1) = xUriKbnSql(1, xUriKbn(1, xRow) - 1) & "+SUM(計" & xUriKbn(0, xRow) & "金額)"
            End If
        Next
    End If
    
    'Z_速報_TEC取引別精算.営業日単位でループ
    For xIdx = 0 To aglngKey
        '軽減税率対応項目用SQLを取得
        If Not afGet_ReducedTaxRateSql(xIdx, xReducedTaxRateStartDate, xReducedTaxRateSql) Then
            agstrDBError = Replace(dbErrDescription, "'", "")
            Call csErrorSet(agstrDBError, agSysError(), "afInsert_Sokuhou_Uriage")    'ASPITﾒｰﾙ設定
        End If
        'Z_速報_TEC合計ﾄﾗﾝｻﾞｸｼｮﾝより種別：取引中止を取得
        xSql = ""
        xSql = xSql & "SELECT COUNT(企業CD),"
        xSql = xSql & "       ISNULL(SUM(請求金額),0)"
        xSql = xSql & "  FROM Z_速報_TEC合計ﾄﾗﾝｻﾞｸｼｮﾝ"
        xSql = xSql & " WHERE 作成日時  =" & aptypeParam.strSakuseiDate
        xSql = xSql & "   AND SESSIONID =" & aptypeParam.strSessionId
        xSql = xSql & "   AND サーバー名=" & aptypeParam.strServerName
        xSql = xSql & "   AND 企業CD    = " & agstrKey(0, xIdx)
        xSql = xSql & "   AND 店番      = " & agstrKey(1, xIdx)
        xSql = xSql & "   AND 営業日付  ='" & agstrKey(2, xIdx) & "'"
        xSql = xSql & "   AND 取引種別  = 31"
        Select Case cDaoSel2Mem(xSql, xGokeiTran())
        Case SQL_SUCCESS
        Case Else
            agstrDBError = Replace(dbErrDescription, "'", "")
            Call csErrorSet(agstrDBError, agSysError(), "afInsert_Sokuhou_Uriage")     'ASPITﾒｰﾙ設定
        End Select

        xSql = "INSERT INTO A_速報_日別売上F ("
        xSql = xSql & " 企業CD"
        xSql = xSql & " , 店舗CD"
        xSql = xSql & " , 売上日"
        xSql = xSql & " , 速報ﾃﾞｰﾀ作成日時"
        xSql = xSql & " , 天候"
        xSql = xSql & " , 総売上"
        xSql = xSql & " , 割引件数"
        xSql = xSql & " , 割引金額"
        xSql = xSql & " , 値引件数"
        xSql = xSql & " , 値引金額"
        xSql = xSql & " , 販促券件数"
        xSql = xSql & " , 販促券金額"
        xSql = xSql & " , ｻｰﾋﾞｽ料"
        xSql = xSql & " , 純売上"
        xSql = xSql & " , 外税対象売上"
        xSql = xSql & " , 内税対象売上"
        xSql = xSql & " , 非課税対象売上"
        xSql = xSql & " , 消費税"
        xSql = xSql & " , 内税消費税"
        xSql = xSql & " , 組数"
        xSql = xSql & " , 客数"
        xSql = xSql & " , 現金売上件数"
        xSql = xSql & " , 現金売上金額"
        xSql = xSql & " , ｸﾚｼﾞｯﾄ売上件数"
        xSql = xSql & " , ｸﾚｼﾞｯﾄ売上金額"
        xSql = xSql & " , 金券売上件数"
        xSql = xSql & " , 金券売上金額"
        xSql = xSql & " , ｸｰﾎﾟﾝ売上釣銭あり件数"
        xSql = xSql & " , ｸｰﾎﾟﾝ売上釣銭あり金額"
        xSql = xSql & " , ｸｰﾎﾟﾝ売上釣銭なし件数"
        xSql = xSql & " , ｸｰﾎﾟﾝ売上釣銭なし金額"
        xSql = xSql & " , 掛売売上件数"
        xSql = xSql & " , 掛売売上金額"
        xSql = xSql & " , 端数値引件数"
        xSql = xSql & " , 端数値引金額"
        xSql = xSql & " , ﾊﾝﾃﾞｨﾒﾆｭｰ取消件数"
        xSql = xSql & " , ﾊﾝﾃﾞｨﾒﾆｭｰ取消金額"
        xSql = xSql & " , POSﾒﾆｭｰ取消件数"
        xSql = xSql & " , POSﾒﾆｭｰ取消金額"
        xSql = xSql & " , 会計前一括取消件数"
        xSql = xSql & " , 会計前一括取消金額"
        xSql = xSql & " , 会計後一括取消件数"
        xSql = xSql & " , 会計後一括取消金額"
        xSql = xSql & " , 未会計件数"
        xSql = xSql & " , 未会計金額"
        xSql = xSql & " , 値割引税"
        xSql = xSql & " , ﾕｰｻﾞID"
        xSql = xSql & " , 更新日付"
        xSql = xSql & " , 外税対象売上_標準税率分"
        xSql = xSql & " , 外税対象売上_軽減税率分"
        xSql = xSql & " , 内税対象売上_標準税率分"
        xSql = xSql & " , 内税対象売上_軽減税率分"
        xSql = xSql & " , 消費税_標準税率分"
        xSql = xSql & " , 消費税_軽減税率分"
        xSql = xSql & " , 内税消費税_標準税率分"
        xSql = xSql & " , 内税消費税_軽減税率分"
        xSql = xSql & " )"
        xSql = xSql & " SELECT 企業CD"
        xSql = xSql & ",店NO"
        xSql = xSql & ",営業日付"
        xSql = xSql & ",MIN(速報ﾃﾞｰﾀ作成日時)"
        xSql = xSql & ",MIN(天候)"
        xSql = xSql & ",SUM(売上2金額 - 奉仕料1金額 - 奉仕料2金額)"
        xSql = xSql & ",SUM(税抜割引券支払合計回数)"
        xSql = xSql & ",SUM(税抜割引券支払合計金額)"
        xSql = xSql & ",0"                                              '値引件数
        xSql = xSql & ",0"                                              '値引金額
        xSql = xSql & ",0"                                              '販促券件数
        xSql = xSql & ",0"                                              '販促券金額
        xSql = xSql & ",SUM(奉仕料1金額 + 奉仕料2金額)"
        xSql = xSql & ",SUM(純売上金額)"
        xSql = xSql & ",SUM(課税1対象額金額)"
        xSql = xSql & ",SUM(課税2対象額金額)"
        xSql = xSql & ",SUM(非課税対象額金額)"
        xSql = xSql & ",SUM(税合計金額)"
        xSql = xSql & ",SUM(課税2税額金額)"
        xSql = xSql & ",SUM(総売上総組数)"
        xSql = xSql & ",SUM(純売上総客数)"
        xSql = xSql & ",SUM(計1回数)"
        xSql = xSql & ",SUM(計1金額)"
        xSql = xSql & xUriKbnSql(0, 0)                                  'ｸﾚｼﾞｯﾄ回数
        xSql = xSql & xUriKbnSql(1, 0)                                  'ｸﾚｼﾞｯﾄ金額
        xSql = xSql & xUriKbnSql(0, 1)                                  '金券回数
        xSql = xSql & xUriKbnSql(1, 1)                                  '金券金額
        xSql = xSql & xUriKbnSql(0, 2)                                  'ｸｰﾎﾟﾝ釣有回数
        xSql = xSql & xUriKbnSql(1, 2)                                  'ｸｰﾎﾟﾝ釣有金額
        xSql = xSql & xUriKbnSql(0, 3)                                  'ｸｰﾎﾟﾝ釣無回数
        xSql = xSql & xUriKbnSql(1, 3)                                  'ｸｰﾎﾟﾝ釣無金額
        xSql = xSql & xUriKbnSql(0, 4)                                  '掛売回数
        xSql = xSql & xUriKbnSql(1, 4)                                  '掛売金額
        xSql = xSql & ",SUM(端数値引回数)"
        xSql = xSql & ",SUM(端数値引金額)"
        xSql = xSql & ",SUM(ﾊﾝﾃﾞｨﾒﾆｭｰ取消回数)"
        xSql = xSql & ",SUM(ﾊﾝﾃﾞｨﾒﾆｭｰ取消金額)"
        xSql = xSql & ",SUM(取消回数)"
        xSql = xSql & ",SUM(取消金額)"
        xSql = xSql & ",SUM(会計前一括取消回数) + " & xGokeiTran(0, 0)  '会計前一括取消件数
        xSql = xSql & ",SUM(会計前一括取消金額) + " & xGokeiTran(1, 0)  '会計前一括取消金額
        xSql = xSql & ",SUM(一括取消回数)"
        xSql = xSql & ",SUM(一括取消金額)"
        xSql = xSql & ",SUM(未会計回数)"
        xSql = xSql & ",SUM(未会計金額)"
        xSql = xSql & ",0"  '値割引税
        xSql = xSql & ",'GAP62S'"
        xSql = xSql & ",'" & pNow & "'"
        xSql = xSql & "," & xReducedTaxRateSql(0, 0)                    '外税対象売上_標準税率分
        xSql = xSql & "," & xReducedTaxRateSql(1, 0)                    '外税対象売上_軽減税率分
        xSql = xSql & "," & xReducedTaxRateSql(0, 1)                    '内税対象売上_標準税率分
        xSql = xSql & "," & xReducedTaxRateSql(1, 1)                    '内税対象売上_軽減税率分
        xSql = xSql & "," & xReducedTaxRateSql(0, 2)                    '消費税_標準税率分
        xSql = xSql & "," & xReducedTaxRateSql(1, 2)                    '消費税_軽減税率分
        xSql = xSql & "," & xReducedTaxRateSql(0, 3)                    '内税消費税_標準税率分
        xSql = xSql & "," & xReducedTaxRateSql(1, 3)                    '内税消費税_軽減税率分
        xSql = xSql & "  FROM Z_速報_TEC取引別精算"
        xSql = xSql & " WHERE 作成日時  = " & aptypeParam.strSakuseiDate
        xSql = xSql & "   AND SESSIONID = " & aptypeParam.strSessionId
        xSql = xSql & "   AND サーバー名= " & aptypeParam.strServerName
        xSql = xSql & "   AND 企業CD    = " & agstrKey(0, xIdx)
        xSql = xSql & "   AND 店NO      = " & agstrKey(1, xIdx)
        xSql = xSql & "   AND 営業日付  ='" & agstrKey(2, xIdx) & "'"
        xSql = xSql & "   AND 日計ZCT   = " & agstrKey(3, xIdx)
        xSql = xSql & " GROUP BY 企業CD, 店NO, 営業日付"
        adoConn.CommandTimeout = CON_ORIGIN_TIMEOUT
        adoConn.Execute xSql

    Next xIdx

    afInsert_Sokuhou_Uriage = True
    Exit Function

ErrorHandler:
    agstrDBError = Replace(Err.Description, "'", "")
    Call csErrorSet(agstrDBError, agSysError(), "afInsert_Sokuhou_Uriage")    'ASPITﾒｰﾙ設定
End Function

Private Function afInsert_Sokuhou_JikanUriage(ByVal pNow As String) As Boolean
'************************************************************************
'*  関数名　　: afInsert_Sokuhou_JikanUriage(pNow As String) As Boolean
'*  版数　　　: 001
'*  機能概要　: A_速報_日別時間別売上F登録
'*  引数　　　: pNow：更新日付
'*  戻り値　　: True：正常 False：エラー
'*  備考　　　: GAP620 関数:afChk_Timeを元に作成
'*  更新履歴　: Rev 17.6.7   No.16_098 売上速報対応(TECPOS)(s-579) 新規作成 by 西野
'*            : Rev 19.8.14  No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 吉村み
'************************************************************************
Dim xSql As String
Dim xIdx As Long

On Error GoTo ErrorHandler

    afInsert_Sokuhou_JikanUriage = False
        
    'A_速報_日別時間別売上Fの削除
    xSql = xSql & "DELETE A_速報_日別時間別売上F "
    xSql = xSql & " WHERE 企業CD = " & agstrKey(0, 0)
    xSql = xSql & "   AND 店舗CD = " & agstrKey(1, 0)
    If aglngKey = 0 Then
        xSql = xSql & "   AND 売上日 = '" & agstrKey(2, 0) & "'"
    Else
        xSql = xSql & "   AND 売上日 IN ('" & agstrKey(2, 0) & "'"
        For xIdx = 1 To aglngKey
            xSql = xSql & ",'" & agstrKey(2, xIdx) & "'"
        Next
        xSql = xSql & ")"
    End If
    adoConn.Execute xSql

    For xIdx = 0 To aglngKey
        
        'M_売上ﾃﾞｰﾀ取込管理.時間別取込ﾌﾗｸﾞ = 1のときのみINSERT
        If apintJikanInputFlg = P_CON_FLG_ON Then
            
            xSql = "INSERT INTO A_速報_日別時間別売上F ("
            xSql = xSql & " 企業CD"
            xSql = xSql & " , 店舗CD"
            xSql = xSql & " , 売上日"
            xSql = xSql & " , 時間"
            xSql = xSql & " , 分"
            xSql = xSql & " , O組数"
            xSql = xSql & " , O客数"
            xSql = xSql & " , O金額"
            xSql = xSql & " , S組数"
            xSql = xSql & " , S客数"
            xSql = xSql & " , S金額"
            xSql = xSql & " , ﾕｰｻﾞID"
            xSql = xSql & " , 更新日付"
            xSql = xSql & " )"
            xSql = xSql & " SELECT "
            xSql = xSql & " S_精算.企業CD,"
            xSql = xSql & " S_精算.店NO,"
            xSql = xSql & " S_精算.営業日付,"
            xSql = xSql & " LEFT(S_精算.時間帯設定DATA, 2),"
            xSql = xSql & " SUBSTRING (S_精算.時間帯設定DATA, 4, 2),"
            xSql = xSql & " O_精算.点数組数,"
            xSql = xSql & " O_精算.客数,"
            xSql = xSql & " O_精算.金額,"
            xSql = xSql & " S_精算.点数組数,"
            xSql = xSql & " S_精算.客数,"
            xSql = xSql & " S_精算.金額,"
            xSql = xSql & " 'GAP62S',"
            xSql = xSql & " '" & pNow & "'"
            xSql = xSql & " FROM Z_速報_TEC時間別精算 AS S_精算 "
            xSql = xSql & " LEFT JOIN Z_速報_TEC時間別会計精算 AS O_精算 "
            xSql = xSql & "   ON S_精算.作成日時   = O_精算.作成日時"
            xSql = xSql & "  AND S_精算.SESSIONID  = O_精算.SESSIONID"
            xSql = xSql & "  AND S_精算.サーバー名 = O_精算.サーバー名"
            xSql = xSql & "  AND S_精算.企業CD     = O_精算.企業CD"
            xSql = xSql & "  AND S_精算.店NO       = O_精算.店NO"
            xSql = xSql & "  AND S_精算.営業日付   = O_精算.営業日付"
            xSql = xSql & "  AND S_精算.日計ZCT    = O_精算.日計ZCT"
            xSql = xSql & "  AND S_精算.時間帯設定DATA = O_精算.時間帯設定DATA"
            xSql = xSql & " WHERE "
            xSql = xSql & "      S_精算.作成日時 =  " & aptypeParam.strSakuseiDate
            xSql = xSql & "  AND S_精算.SESSIONID = " & aptypeParam.strSessionId
            xSql = xSql & "  AND S_精算.サーバー名= " & aptypeParam.strServerName
            xSql = xSql & "  AND S_精算.企業CD    = " & agstrKey(0, xIdx)
            xSql = xSql & "  AND S_精算.店NO      = " & agstrKey(1, xIdx)
            xSql = xSql & "  AND S_精算.営業日付  ='" & agstrKey(2, xIdx) & "'"
            xSql = xSql & "  AND S_精算.日計ZCT   = " & agstrKey(3, xIdx)
            xSql = xSql & "  AND ((S_精算.客数 <> 0 OR O_精算.客数 <> 0) "
            xSql = xSql & "   OR (S_精算.金額 <> 0 OR O_精算.金額 <> 0)) "
            adoConn.CommandTimeout = CON_ORIGIN_TIMEOUT
            adoConn.Execute xSql
       
       End If
    Next xIdx

    afInsert_Sokuhou_JikanUriage = True
    Exit Function

ErrorHandler:

    agstrDBError = Replace(Err.Description, "'", "")
    Call csErrorSet(agstrDBError, agSysError(), "afInsert_Sokuhou_JikanUriage")     'ASPITﾒｰﾙ設定

End Function

Private Function afInsert_Sokuhou_Menu(ByVal pNow As String) As Boolean
'************************************************************************
'*  関数名　　: afInsert_Sokuhou_Menu(pNow As String) As Boolean
'*  版数　　　: 001
'*  機能概要　: A_速報_日別ﾒﾆｭｰF登録
'*  引数　　　: pNow：更新日付
'*  戻り値　　: True：正常 False：エラー
'*  備考　　　: GAP620 関数:afChk_Menuを元に作成
'*  更新履歴　: Rev 17.6.7   No.16_098 売上速報対応(TECPOS)(s-579) 新規作成 by 西野
'*            : Rev 19.8.14  No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 吉村み
'************************************************************************
Dim xSql As String
Dim xIdx As Long
On Error GoTo ErrorHandler

    afInsert_Sokuhou_Menu = False
    
    'A_速報_日別ﾒﾆｭｰFの削除
    xSql = xSql & "DELETE A_速報_日別ﾒﾆｭｰF "
    xSql = xSql & " WHERE 企業CD = " & agstrKey(0, 0)
    xSql = xSql & "   AND 店舗CD = " & agstrKey(1, 0)
    If aglngKey = 0 Then
        xSql = xSql & "   AND 売上日 = '" & agstrKey(2, 0) & "'"
    Else
        xSql = xSql & "   AND 売上日 IN ('" & agstrKey(2, 0) & "'"
        For xIdx = 1 To aglngKey
            xSql = xSql & ",'" & agstrKey(2, xIdx) & "'"
        Next
        xSql = xSql & ")"
    End If
    adoConn.Execute xSql
    
    For xIdx = 0 To aglngKey

        'M_売上ﾃﾞｰﾀ取込管理.ﾒﾆｭｰ別取込ﾌﾗｸﾞ = 1のときのみINSERT
        If apintMenuInputFlg = P_CON_FLG_ON Then
            
            xSql = "INSERT INTO A_速報_日別ﾒﾆｭｰF ("
            xSql = xSql & " 企業CD"
            xSql = xSql & " , 店舗CD"
            xSql = xSql & " , 売上日"
            xSql = xSql & " , ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
            xSql = xSql & " , ﾒﾆｭｰ部門CD"
            xSql = xSql & " , ﾒﾆｭｰCD"
            xSql = xSql & " , ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称"
            xSql = xSql & " , ﾒﾆｭｰ部門名称"
            xSql = xSql & " , ﾒﾆｭｰ名称"
            xSql = xSql & " , 数量"
            xSql = xSql & " , 売価"
            xSql = xSql & " , 原価"
            xSql = xSql & " , 売価金額"
            xSql = xSql & " , 原価金額"
            xSql = xSql & " , ﾕｰｻﾞID"
            xSql = xSql & " , 更新日付"
            xSql = xSql & " )"
            xSql = xSql & " SELECT"
            xSql = xSql & " 企業CD,"
            xSql = xSql & " 店NO,"
            xSql = xSql & " 営業日付,"
            xSql = xSql & " ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,"
            xSql = xSql & " ﾒﾆｭｰ部門CD,"
            xSql = xSql & " MENU_CD,"
            xSql = xSql & " ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称,"
            xSql = xSql & " ﾒﾆｭｰ部門名称,"
            xSql = xSql & " ﾒﾆｭｰ名称,"
            xSql = xSql & " 点数,"
            xSql = xSql & " 売価,"
            xSql = xSql & " 原価,"
            xSql = xSql & " 金額,"
            xSql = xSql & " 原価金額,"
            xSql = xSql & " 'GAP62S',"
            xSql = xSql & " '" & pNow & "'"
            xSql = xSql & " FROM Z_速報_TECﾒﾆｭｰ別精算"
            xSql = xSql & " WHERE"
            xSql = xSql & "     作成日時 =  " & aptypeParam.strSakuseiDate
            xSql = xSql & " AND SESSIONID = " & aptypeParam.strSessionId
            xSql = xSql & " AND サーバー名= " & aptypeParam.strServerName
            xSql = xSql & " AND 企業CD    = " & agstrKey(0, xIdx)
            xSql = xSql & " AND 店NO      = " & agstrKey(1, xIdx)
            xSql = xSql & " AND 営業日付  ='" & agstrKey(2, xIdx) & "'"
            xSql = xSql & " AND 日計ZCT   = " & agstrKey(3, xIdx)
            adoConn.CommandTimeout = CON_ORIGIN_TIMEOUT
            adoConn.Execute xSql
       
       End If
    Next xIdx

    afInsert_Sokuhou_Menu = True

    Exit Function

ErrorHandler:
    agstrDBError = Replace(Err.Description, "'", "")
    Call csErrorSet(agstrDBError, agSysError(), "afInsert_Sokuhou_Menu")     'ASPITﾒｰﾙ設定
End Function

Public Function afCheckKigyoTenpoM(ByVal vKigyoCd As Long, ByVal vTenpoCd As Long)
'************************************************************************
'*  関数名　　: afCheckKigyoTenpoM
'*  版数　　　: 001
'*  機能概要　: M_企業、M_店舗を取得し、データの有無を判断する
'*  引数　　　: vKigyoCd：vTenpoCdM：M_売上ﾃﾞｰﾀ取込管理対象の企業CD、店舗CD
'*  戻り値　　: True:有り / False:無し
'*  備考　　　: 各種設定値の取得
'*  更新履歴　: Rev 17.6.7 No.16_098 売上速報対応(TECPOS)(s-579) 新規作成 by 西野
'************************************************************************
Dim xSql         As String
Dim xTempArray() As String
Dim xDataNoneMsg As String

    afCheckKigyoTenpoM = False
    
    '■M_企業からデータを取得
    xSql = ""
    xSql = xSql & " SELECT 企業CD"
    xSql = xSql & "  FROM M_企業"
    xSql = xSql & " WHERE 企業CD = " & vKigyoCd
    Select Case cDaoSel2Mem(xSql, xTempArray())
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        xDataNoneMsg = "M_企業に登録のない企業です【 " & vKigyoCd & "】"
        Call csPutLog("afCheckKigyoTenpoM", xDataNoneMsg, agPosExeID, CInt(agLogFlg))
        Exit Function
    Case SQL_NG
        agstrDBError = Replace(dbErrDescription, "'", "")
        'ﾒｰﾙ設定
        Call csErrorSet(agstrDBError, agDatError(), "afCheckKigyoTenpoM")
        Exit Function
    End Select

    '■M_店舗からデータを取得
    xSql = ""
    xSql = xSql & " SELECT 店舗CD"
    xSql = xSql & "  FROM M_店舗"
    xSql = xSql & " WHERE 企業CD = " & vKigyoCd
    xSql = xSql & "   AND 店舗CD = " & vTenpoCd
    Select Case cDaoSel2Mem(xSql, xTempArray())
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        xDataNoneMsg = "M_店舗に登録のない企業/店舗です【 " & vKigyoCd & " / " & vTenpoCd & "】"
        Call csPutLog("afCheckKigyoTenpoM", xDataNoneMsg, agPosExeID, CInt(agLogFlg))
        Exit Function
    Case SQL_NG
        agstrDBError = Replace(dbErrDescription, "'", "")
        'ﾒｰﾙ設定
        Call csErrorSet(agstrDBError, agDatError(), "afCheckKigyoTenpoM")
        Exit Function
    End Select
    
    afCheckKigyoTenpoM = True

End Function

Public Function afGetDataImportPath(ByVal vKigyoCd As Long, ByVal vTenpoCd As Long) As Boolean
'************************************************************************
'*  関数名　　: afGetDataImportPath
'*  版数　　　: 001
'*  機能概要　: M_売上ﾃﾞｰﾀ取込管理から受信パスを取得する
'*  引数　　　: vKigyoCd:速報取込対象企業CD,vTenpoCd:速報取込対象店舗CD
'*  戻り値　　: SQL実行結果
'*  備考　　　:
'*  更新履歴　: Rev 17.6.7 No.16_098 売上速報対応(TECPOS)(s-579) 新規作成 by 西野
'************************************************************************
    Dim xSql         As String

    afGetDataImportPath = False
    
    xSql = ""
    xSql = xSql & "  SELECT 売上ﾃﾞｰﾀ取込管理.企業CD ,"
    xSql = xSql & "         売上ﾃﾞｰﾀ取込管理.店舗CD ,"
    xSql = xSql & "         IsNull(付加情報.速報ﾃﾞｰﾀ受信ﾊﾟｽ,''),"
    xSql = xSql & "         IsNull(売上ﾃﾞｰﾀ取込管理.ﾒﾆｭｰ別取込ﾌﾗｸﾞ,0),"
    xSql = xSql & "         IsNull(売上ﾃﾞｰﾀ取込管理.時間別取込ﾌﾗｸﾞ,0),"
    xSql = xSql & "         IsNull(売上ﾃﾞｰﾀ取込管理.ｻｰﾊﾞ優先ﾌﾗｸﾞ,0),"
    xSql = xSql & "         IsNull(売上ﾃﾞｰﾀ取込管理.時間別税抜ﾌﾗｸﾞ,0),"
    xSql = xSql & "         IsNull(売上ﾃﾞｰﾀ取込管理.時間別値引ﾌﾗｸﾞ,0)"
    xSql = xSql & "    FROM M_売上ﾃﾞｰﾀ取込管理 売上ﾃﾞｰﾀ取込管理"
    xSql = xSql & "   INNER JOIN M_売上ﾃﾞｰﾀ取込管理_付加情報 付加情報"
    xSql = xSql & "      ON 売上ﾃﾞｰﾀ取込管理.企業CD = 付加情報.企業CD"
    xSql = xSql & "     AND 売上ﾃﾞｰﾀ取込管理.店舗CD = 付加情報.店舗CD"
    xSql = xSql & "     AND 売上ﾃﾞｰﾀ取込管理.POS種別 = 付加情報.POS種別"
    xSql = xSql & "   WHERE 売上ﾃﾞｰﾀ取込管理.POS種別 = 0 AND 売上速報取込ﾌﾗｸﾞ = 1"
    xSql = xSql & "     AND 売上ﾃﾞｰﾀ取込管理.企業CD = " & vKigyoCd
    xSql = xSql & "     AND 売上ﾃﾞｰﾀ取込管理.店舗CD = " & vTenpoCd
    
    Select Case cDaoSel2Mem(xSql, agstrTorikomiKanriArray())
    Case SQL_SUCCESS
         If agstrTorikomiKanriArray(2, 0) = "" Then
            Call csErrorSet("速報取込フォルダが設定されていません 【企業CD：" & vKigyoCd & "】【店舗CD：" & vTenpoCd & "】", agDatError(), "afGetDataImportPath")
            Call csPutLog("afGetDataImportPath()", "速報取込フォルダが設定されていません 【企業CD：" & vKigyoCd & "】【店舗CD：" & vTenpoCd & "】", agPosExeID, agLogFlg)
            Exit Function
         Else
            If InStr(UCase(agstrTorikomiKanriArray(2, 0)), CON_DRIVE_NAME) > 0 Then
                agstrTorikomiKanriArray(2, 0) = Replace(UCase(agstrTorikomiKanriArray(2, 0)), CON_DRIVE_NAME, agNetWorkPath)
            End If
            apintMenuInputFlg = agstrTorikomiKanriArray(3, 0)             'ﾒﾆｭｰ別取込ﾌﾗｸﾞ
            apintJikanInputFlg = agstrTorikomiKanriArray(4, 0)            '時間別取込ﾌﾗｸﾞ
            apintServerFirstFlg = agstrTorikomiKanriArray(5, 0)           'ｻｰﾊﾞｰ優先ﾌﾗｸﾞ
            apintJikanbetuZeiFlg = agstrTorikomiKanriArray(6, 0)          '時間別税抜ﾌﾗｸﾞ
            apintJikanNebikiFlg = agstrTorikomiKanriArray(7, 0)           '時間別値引ﾌﾗｸﾞ
         End If
    Case SQL_DATA_NONE
        Call csErrorSet("速報取込フォルダが設定されていません 【企業CD：" & vKigyoCd & "】【店舗CD：" & vTenpoCd & "】", agDatError(), "afGetDataImportPath")
        Call csPutLog("afGetDataImportPath()", "速報取込フォルダが設定されていません 【企業CD：" & vKigyoCd & "】【店舗CD：" & vTenpoCd & "】", agPosExeID, agLogFlg)
        Exit Function
    Case Else
        agstrDBError = Replace(dbErrDescription, "'", "")
        'ﾒｰﾙ設定
        Call csErrorSet(agstrDBError, agDatError(), "afGetDataImportPath")
        Exit Function
    End Select
    
    afGetDataImportPath = True
    
End Function

Public Function afZWkToDB(ByRef rblnAtableTourokuFlg As Boolean) As Boolean
'************************************************************************
'*  関数名　　: afZWkToDB()
'*  機能概要　: WKDB → DB
'*  引数　　　: rblnAtableTourokuFlg：処理結果
'*  戻り値　　: なし
'*  備考　　　: Z系から A系のテーブルにデータ登録
'*  更新履歴　: Rev 17.6.7 No.16_098 売上速報対応(TECPOS)(s-579) 新規作成 by 西野
'************************************************************************
Dim xNow As String
Dim xRet As Boolean
On Error GoTo Error_Proc:

    afZWkToDB = False

    xNow = Format(Now, "yyyy/mm/dd hh:mm:ss")     '更新日付
    
    'キー情報の取得
    If afGetKeyData() = False Then Exit Function

    'トランザクション開始
    adoConn.BeginTrans
    
    'A_速報_日別売上F登録
    xRet = afInsert_Sokuhou_Uriage(xNow)
    
    'A_速報_日別時間別売上F登録
    If xRet = True Then
        xRet = afInsert_Sokuhou_JikanUriage(xNow)
    End If
    
    'A_速報_日別ﾒﾆｭｰF
    If xRet = True Then
        xRet = afInsert_Sokuhou_Menu(xNow)
    End If
    
    'コミット／ロールバック
    If xRet = True Then
        adoConn.CommitTrans
    Else
        adoConn.RollbackTrans
        Exit Function
    End If
    
    'Z系の削除
    If Not afDelete_ZWk Then
        Exit Function
    End If
    
    '処理済み店舗配列の作成
    If Not afSetSyoriTenpo() Then
        Exit Function
    End If
    
    rblnAtableTourokuFlg = True
    
    afZWkToDB = True

Exit Function

'☆☆☆　異常処理  ☆☆☆
Error_Proc:
    adoConn.RollbackTrans   'ﾛｰﾙﾊﾞｯｸ
    agstrDBError = Replace(Err.Description, "'", "")
    Call csErrorSet(agstrDBError, agSysError(), "afZWkToDB")     'ASPITﾒｰﾙ設定
End Function

Private Function afCheck_SokuhouFolder(ByVal vForderPath As String)
'************************************************************************
'*  関数名　　: afCheck_SokuhoFolder
'*  機能概要　: 売上速報フォルダの存在をチェックする
'*  引数　　　:
'*  戻り値　　: True:フォルダ有(処理中ファイルの書出) False:フォルダ無
'*  備考　　　:
'*  更新履歴　: Rev 17.6.7 No.16_098 売上速報対応(TECPOS)(s-579) 新規作成 by 西野
'************************************************************************
On Error GoTo Error_Proc
    Dim xFso As FileSystemObject
    Set xFso = New FileSystemObject
    
    afCheck_SokuhouFolder = False
    Call cSetYenMark(vForderPath)
    
    '速報取込フォルダの存在チェック
    If Not xFso.FolderExists(vForderPath) Then
        Call csPutLog("afCheck_SokuhouFolder()", "速報取込フォルダがありません 【フォルダパス】" & vForderPath, agPosExeID, agLogFlg)
        Call csErrorSet("速報取込フォルダがありません", agDatError(), "afCheck_SokuhouFolder")
        Set xFso = Nothing
        '■□画面用ステータス
        apIntTorikomiStatus = CON_STATUS_OK
        Exit Function
    End If
    
    '処理中の確認
    apRunFileName = vForderPath & CON_RUNFILENAME
    If xFso.FileExists(apRunFileName) Then
        Call csPutLog("afCheck_SokuhouFolder()", "処理中ファイルが存在するため、処理スキップ　【フォルダパス】" & vForderPath, agPosExeID, agLogFlg)
        Set xFso = Nothing
        '■□画面用ステータス
        apIntTorikomiStatus = CON_STATUS_OK
        Exit Function
    End If
    Set xFso = Nothing
    
    afCheck_SokuhouFolder = True
    
    Exit Function
Error_Proc:
    Call csErrorSet(Err.Number & ":" & Err.Description, agSysError(), "asEndProcess")    'ASPITﾒｰﾙ設定
    On Error GoTo 0 'ｴﾗｰを初期化
End Function

Private Function afGetTaisyoKigyoTenpoCD(ByRef vTaisyoKigyoTenpoCd() As String)
'************************************************************************
'*  関数名　　: afGetTaisyoKigyoTenpoCD
'*  機能概要　: M_売上ﾃﾞｰﾀ取込管理から取込対象となる企業CD,店舗CDを取得する
'*  引数　　　: vTaisyoKigyoTenpoCd:取得結果を返す
'*  戻り値　　: SQL実行結果
'*  備考　　　:
'*  更新履歴　: Rev 17.6.7 No.16_098 売上速報対応(TECPOS)(s-579) 新規作成 by 西野
'************************************************************************
    Dim xSql As String
   
    afGetTaisyoKigyoTenpoCD = False

    xSql = ""
    xSql = xSql & " SELECT M_売上ﾃﾞｰﾀ取込管理.企業CD,M_売上ﾃﾞｰﾀ取込管理.店舗CD,企業略称,店舗名称"
    xSql = xSql & "   FROM M_売上ﾃﾞｰﾀ取込管理"
    xSql = xSql & "   LEFT JOIN M_企業"
    xSql = xSql & "     ON M_売上ﾃﾞｰﾀ取込管理.企業CD=M_企業.企業CD"
    xSql = xSql & "   LEFT JOIN M_店舗"
    xSql = xSql & "     ON M_売上ﾃﾞｰﾀ取込管理.企業CD=M_店舗.企業CD"
    xSql = xSql & "    AND M_売上ﾃﾞｰﾀ取込管理.店舗CD=M_店舗.店舗CD"
    xSql = xSql & "  WHERE 売上速報取込ﾌﾗｸﾞ = 1"
    xSql = xSql & "    AND POS種別 = 0 "
    '引数有の場合は、企業CD、店舗CDを条件に付加
    If aptypeParam.intParamFlg = "1" Then
        xSql = xSql & "    AND M_売上ﾃﾞｰﾀ取込管理.企業CD=" & aptypeParam.lngKigyoCd
        xSql = xSql & "    AND M_売上ﾃﾞｰﾀ取込管理.店舗CD=" & aptypeParam.lngTenpoCd
    Else
        xSql = xSql & "    AND M_売上ﾃﾞｰﾀ取込管理.店舗CD <> 0"
    End If

    Select Case cDaoSel2Mem(xSql, vTaisyoKigyoTenpoCd())
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        Call csPutLog("afGetTaisyoKigyoTenpoCD", "速報取込対象店舗がありません", agPosExeID, agLogFlg)
        '■□画面用ステータス
        apIntTorikomiStatus = CON_STATUS_OK
        Exit Function
    Case SQL_NG
        agstrDBError = Replace(dbErrDescription, "'", "")
        Call csErrorSet(agstrDBError, agDatError(), "afGetTaisyoKigyoTenpoCD")
        Exit Function
    End Select
    
    afGetTaisyoKigyoTenpoCD = True
    
End Function

Private Function afCheckCmdLine(vCmdLine() As String, rCmdFlg As Boolean) As Integer
'************************************************************************
'*  関数名　　: afCheckCmdLine
'*  機能概要　: 引数の整合性チェック
'*  引数　　　: vCmdLine:引数
'*  戻り値　　: rCmdFlg:チェック結果(asUpdate_WTA_Urisokuにて使用)
'*  備考　　　:
'*  更新履歴　: Rev 17.6.7 No.16_098 売上速報対応(TECPOS)(s-579) 新規作成 by 西野
'************************************************************************
    
    afCheckCmdLine = False
    
    If UBound(vCmdLine, 1) <> 5 Then
        Call csPutLog("afCheckCmdLine", "引数が不足しています：" & Command(), "Err_" & agPosExeID, agLogFlg)
        Exit Function
    End If
    
    '作成日時(日付型)
    If Not IsDate(vCmdLine(1) & " " & vCmdLine(2)) Then
        Call csPutLog("afCheckCmdLine", "引数が誤っています：" & Command(), "Err_" & agPosExeID, agLogFlg)
        Exit Function
    End If
    
    '企業CD(数値、8桁以内
    If Not IsNumeric(vCmdLine(4)) Or Len(vCmdLine(4)) = 0 Or Len(vCmdLine(4)) > 8 Then
        Call csPutLog("afCheckCmdLine", "引数が誤っています：" & Command(), "Err_" & agPosExeID, agLogFlg)
        Exit Function
    End If
    
    '店舗CD(数値、4桁以内
    If Not IsNumeric(vCmdLine(5)) Or Len(vCmdLine(5)) = 0 Or Len(vCmdLine(5)) > 4 Then
        Call csPutLog("afCheckCmdLine", "引数が誤っています：" & Command(), "Err_" & agPosExeID, agLogFlg)
        Exit Function
    End If
    
    rCmdFlg = True

    afCheckCmdLine = True
    
End Function

Private Sub asUpdate_WTA_Urisoku()
'************************************************************************
'*  関数名　　: asInsert_WTA_Urisoku
'*  機能概要　: WTA_売上速報の取込処理ｽﾃｰﾀｽを更新
'*  引数　　　:
'*  戻り値　　:
'*  備考　　　: (8:異常終了 9:正常終了)
'*  更新履歴　: Rev 17.6.7 No.16_098 売上速報対応(TECPOS)(s-579) 新規作成 by 西野
'************************************************************************
    
    '引数ﾁｪｯｸが正常の場合のみ
    If apCmdLineFlg = True Then
                
        dbSQL = ""
        dbSQL = dbSQL & "UPDATE WTA_売上速報"
        dbSQL = dbSQL & "   SET 取込処理ｽﾃｰﾀｽ =" & apIntTorikomiStatus
        dbSQL = dbSQL & " WHERE 作成日時   = " & aptypeParam.strSakuseiDate
        dbSQL = dbSQL & "   AND SESSIONID  = " & aptypeParam.strSessionId
        dbSQL = dbSQL & "   AND サーバー名 = " & aptypeParam.strServerName
        dbSQL = dbSQL & "   AND 企業CD     = " & aptypeParam.lngKigyoCd
        dbSQL = dbSQL & "   AND 店舗CD     = " & aptypeParam.lngTenpoCd
        
        adoConn.Execute dbSQL
        If Err <> 0 Then
            Call csPutLog("asUpdate_WTA_Urisoku", Err.Description, "Err_" & agPosExeID, agLogFlg)
        End If
        
    End If
    
End Sub

Private Function afSetRunFile()
'************************************************************************
'*  関数名　　: afSetRunFile
'*  機能概要　: 処理中ファイルをセットする
'*  引数　　　:
'*  戻り値　　: True:処理中ファイルセット成功 False:処理中ファイルセット失敗
'*  備考　　　:
'*  更新履歴　: Rev 17.6.7 No.16_098 売上速報対応(TECPOS)(s-579) 新規作成 by 西野
'************************************************************************
On Error GoTo Error_Proc
    Dim xFso As FileSystemObject
    Set xFso = New FileSystemObject
    Dim xTextStream As TextStream
    
    afSetRunFile = False

    Set xTextStream = xFso.CreateTextFile(apRunFileName)
    xTextStream.Close
    Set xFso = Nothing
    
    afSetRunFile = True
    
    Exit Function
Error_Proc:
    agRunFileError = False
    agstrDBError = "処理中ファイルのセット失敗：" & apRunFileName
    Call csPutLog("afSetRunFile", agstrDBError, agPosExeID, agLogFlg)
    Call csErrorSet(agstrDBError, agSysError(), "afSetRunFile")    'ASPITﾒｰﾙ設定
    On Error GoTo 0 'ｴﾗｰを初期化
End Function

Private Function afDeleteRunfile()
'************************************************************************
'*  関数名　　: afDeleteRunfile
'*  機能概要　: 処理中ファイルを削除する
'*  引数　　　:
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 17.6.7 No.16_098 売上速報対応(TECPOS)(s-579) 新規作成 by 西野
'************************************************************************
On Error GoTo Error_Proc
    
    afDeleteRunfile = False
    
    Kill apRunFileName
    
    afDeleteRunfile = True
    
    Exit Function
Error_Proc:
    agRunFileError = False
    agstrDBError = "処理中ファイルの削除失敗：" & apRunFileName
    Call csPutLog("afDeleteRunfile", agstrDBError, agPosExeID, agLogFlg)
    Call csErrorSet(agstrDBError, agSysError(), "afDeleteRunfile")    'ASPITﾒｰﾙ設定
    On Error GoTo 0 'ｴﾗｰを初期化
End Function

Private Function afSetSyoriTenpo()
'************************************************************************
'*  関数名　　: afSetSyoriTenpo
'*  機能概要　: 処理済店舗配列セット
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 17.6.7 No.16_098 売上速報対応(TECPOS)(s-579) 新規作成 by 西野
'************************************************************************
On Error GoTo Error_Proc
    Dim xIdx As Long             'ｶｳﾝﾀ
    Dim xNewRow As Long          '追加行数
    Dim xTempUriageDay As String '売上日比較用(agstrKeyには同一営業日複数も含まれるが、agstrTenpoへは1営業日分のみ登録)
    
    afSetSyoriTenpo = False
    
    '企業、店舗で取込営業日が複数行ある場合、処理済み店舗配列を追加
    xTempUriageDay = ""
    For xIdx = 0 To UBound(agstrKey, 2)
        If xTempUriageDay <> agstrKey(2, xIdx) Then
            xNewRow = cGetArrayCount(agstrTenpo)
            ReDim Preserve agstrTenpo(4, xNewRow)
            agstrTenpo(0, xNewRow) = agstrSyoriKigyo      '企業CD
            agstrTenpo(4, xNewRow) = agstrKey(2, xIdx)    '売上日
            agstrTenpo(2, xNewRow) = agstrSyoriTenpo      '店舗CD
            agstrTenpo(1, xNewRow) = agstrSyoriKigyoName  '企業名称
            agstrTenpo(3, xNewRow) = agstrSyoriTenpoName  '店舗名称
            xTempUriageDay = agstrKey(2, xIdx)
        End If
    Next
    
    afSetSyoriTenpo = True
    
    Exit Function
Error_Proc:
    agstrDBError = "処理済店舗配列セットに失敗"
    Call csPutLog("afSetSyoriTenpo", agstrDBError, agPosExeID, agLogFlg)
    Call csErrorSet(agstrDBError, agSysError(), "afSetSyoriTenpo")    'ASPITﾒｰﾙ設定
    On Error GoTo 0 'ｴﾗｰを初期化
End Function

