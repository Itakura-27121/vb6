Attribute VB_Name = "GNP010"
Option Explicit
Option Base 0
'************************************************************************
'*  プログラム名 ：食材マスタ更新(GNP010)
'*  更新履歴　: 2003/06/27 Ver 3.6.27 複数企業対応  by 藤田
'*  　　　　　: 2004/02/23 Ver 4.2.23 諸口を複数登録可能に変更  by 山村
'*  　　　　　: 2005/08/26 Ver 5.8.26 配送パターン・店舗単価区分対応  by toho大森
'*  　　　　　: 2005/09/22 Ver 5.9.22 エラーログ出力変更  by toho大森
'*  　　　　　: 2005/09/22            確認後は配送ﾊﾟﾀｰﾝCDを更新しない  by toho大森
'*  　　　　　: 2005/09/22            文字項目のSQL禁止文字チェック追加  by toho大森
'*  　　　　　: 2008/11/18 Rev 8.11.18 errログ出力および新食材IDのNULL対応  by 山村
'*            : Rev 19.5.31  No.18_015 軽減税率対応(s-57) - ④トーホー連携機能 by 松尾み
'*            : Rev 23.4.19  V2A9-488 トーホー様買掛システム（1次フェーズ）（s-1190） by 山下
'*            : Rev 23.12.12 V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 森口
'************************************************************************
'変数定義
Private agAryFileNm() As String             'ファイル名格納配列
Private agintFileCnt As Long                'ファイル数
Private agAryErrMsg() As String             'エラーメッセージ用配列
Private agErrIdx As Long                    'エラーメッセージ件数
Private agCtrlData() As String              'M_ｺﾝﾄﾛｰﾙデータ
Private agKigyoData() As String             'M_企業データ
Private agIniApriceComcd As String          'APRICE:CD(INI)
Private agIniApricePath As String           'APRICE:PATH(INI)
Private agIniApriceMail As String           'APRICE:MAIL(INI)
Private agstrStartTime As String            '起動時間
Private agstrEndTime As String              '終了時間
Private agRecvPath As String                '食材マスタパス名(受信用)
Private agBackPath As String                '食材マスタパス名(バックアップ用)
Private agDataCnt As Long                   'データ入力件数
Private agErrCnt As Long                    '発生エラー件数
Private agSyokuCnt As Long                  '食材件数
Private agInsCnt As Long                    '食材追加件数
Private agUpdCnt As Long                    '食材更新件数
Private agATenpoCnt As Long                 '店舗コード配列件数
Private agstrFileNm As String               'ファイル名
Private agstrFilePath As String             'ファイルのパス
Private agstrDataStrAry() As String         'データ格納配列
Private agTenpoCd As Integer                '店舗CD
Private agShiirebi As String                '仕入日
Private agGyosyaSID As Long                 '業者食材ID
Private agKigyoSID As Long                  '企業食材ID(旧)
Private agNSFrom As String                  '新仕入先開始日
Private agOSID As Long                      '旧食材ID
Private agNSID As Long                      '新食材ID
Private agM06TenpoCnt As Long               '店舗コード配列件数
Private agstrM06DataStrAry() As String      'M06のデータ格納配列
Private agM06TenpoCd() As String            'M06の店舗コード格納配列

'ＦＴＰファイル（明細１）レイアウト
Private M01GyosyaCd    As String            '業者CD
Private M01GyosyaSCd   As String            '業者食材CD
Private M01KigyoCd     As String            '企業CD
Private M01KigyoSCd    As String            '企業食材CD
Private M01ToriFrom    As String            '取扱開始日
Private M01ToriTo      As String            '取扱終了日
Private M01TankaFrom   As String            '新単価開始日
Private M01HOBaika     As String            '本部旧売価
Private M01HNBaika     As String            '本部新売価
Private M01TOBaika     As String            '店舗旧売価
Private M01TNBaika     As String            '店舗新売価
Private M01TTani       As String            '単価単位
Private M01HIrisu      As String            '発注入数
Private M01HTani       As String            '発注単位
Private M01SzeiKbn     As String            '消費税区分
Private M01HacyuKbn    As String            '発注区分
Private M01ButuryuKbn  As String            '物流区分
Private M01SyokutiKbn  As String            '諸口区分
Private M01SoubahinKbn As String            '相場品区分
Private M01SzeiRateKbn As String            '消費税率区分

'ＦＴＰファイル（明細２）レイアウト
Private M02GyosyaSNm   As String            '業者食材名称
Private M02GyosyaSNmk  As String            '業者食材カナ名称
Private M02Kikaku      As String            '規格名称
Private M02KikakuNmk   As String            '規格カナ名称

'ＦＴＰファイル（明細３）レイアウト
Private M03KigyoSNm    As String            '企業食材名称
Private M03KigyoSNmK   As String            '企業食材カナ名称
Private M032From       As String            '新二次店開始日
Private M032SiireCd    As String            '二次店仕入先CD
Private M032NSiireCd   As String            '二次店新仕入先CD
Private M03Daibunrui   As String            '大分類
Private M03Chubunrui   As String            '中分類
Private M03TenKTanKbn  As String            '店舗旧単価適用区分 → 追加
Private M03TenSTanKbn  As String            '店舗新単価適用区分 → 追加
Private M03HaisoPtnCd  As String            '配送パターンCD → 追加

'ＦＴＰファイル（明細４）レイアウト
Private M04Shiirebi    As String            '新仕入先開始日
Private M04TenpoCd()   As String            '店舗コード

'ＦＴＰファイル（明細５）レイアウト
Private M05TenpoCd     As String            '店舗コード
Private M05TekiyoFrom  As String            '適用開始日
Private M05TekiyoTo    As String            '適用終了日
Private M05TankaFrom   As String            '新単価開始日
Private M05HOBaika     As String            '本部旧売価
Private M05HNBaika     As String            '本部新売価
Private M05TOBaika     As String            '店舗旧売価
Private M05TNBaika     As String            '店舗新売価
Private agstrM05DataStrAry() As String      'M05のデータ格納配列
Private agM05Cnt As Long                    'M05の配列件数
Private agNewKigyoCd  As String            'M_FTP企業管理_新の企業CD

'ＦＴＰファイル（明細６）レイアウト
Private M06ChouaisakiCd As String           '帳合先業者CD
Private M06TenpoCd      As String           '店舗コード

'メッセージ定数
Private Const OpenErr = "でOPENエラーが発生しました"
Private Const CloseErr = "でCLOSEエラーが発生しました"
Private Const FmtErr1 = "データ更新処理で以下のエラーが発生しました"
Private Const FmtErr2 = "件目でフォーマットエラーが発生しました"
Private Const FmtErr3 = "データ更新処理は、上記エラーの為失敗しました"
Private Const FmtErr4 = "件目でデータ登録更新エラーが発生しました"
Private Const FmtErr5 = "件目でエラー件数が100件を越えました"
Private Const FieldErr1 = "データ更新処理で以下のエラーが発生しました"
Private Const FieldErr2 = "数値エラー"
Private Const FieldErr3 = "妥当性エラー"
Private Const FieldErr4 = "存在チェックエラー"
Private Const FieldErr5 = "NULLエラー"
Private Const FieldErr6 = "半角エラー"
Private Const DataErr1 = "S_入出荷予定伝票HF／MF 登録エラー"
Private Const DataErr2 = "受注データ(jyutyu.dat) 作成エラー"
Private Const DataErr3 = "受注データ(jyutyu.csv) 作成エラー"
Private Const DataErr4 = "H_発注締管理F 登録更新エラー"
Private Const DataErr5 = "D_発注締F 登録エラー"

'定数
'運賃食材
Private Const C_UNCHIN_8800001 = "0000008800001"
Private Const C_UNCHIN_8800002 = "0000008800002"
Private Const C_UNCHIN_8888888 = "0000008888888"
'ﾘﾍﾞｰﾄ食材
Private Const C_REBATE_8899999 = "0000008899999"
Private Const C_REBATE_2289999 = "0000002289999"

Sub Main()
'************************************************************************
'*  関数名　　: Sub Main()
'*  版数　　　: 001
'*  機能概要　: 食材マスタ更新
'*  引数　　  : なし
'*  戻り値　  : なし
'*  備考　　  :
'*  更新履歴  : 2002/11/26 Ver 001 版数を001とする  by 不老
'*  　　　　  : 2005/09/22 Ver 002 エラーログ出力変更  by toho大森
'************************************************************************
Dim xIdx As Long
Dim xRet As Integer
Dim xTemp() As String         'データ格納配列

On Error GoTo Main_End

    '初期化
    Erase agstrLogData
    Erase agstrError
    
'INI→DB　に変更          2003/06/27

    'APRICE:CD(INI)取得
'    agIniApriceComcd = Trim(INIGetSettingString("APRICE", "COMCD", CurDir & "\CONST.INI"))
'    agIniApriceComcd = Format(agIniApriceComcd, "00000000")
'    agIniApricePath = Trim(INIGetSettingString("APRICE", "PATH", CurDir & "\CONST.INI"))

    'ﾃﾞｰﾀﾍﾞｰｽ接続
    If Not (cfConnectDatabase) Then Exit Sub
    '引継ぎ情報

    agIniApriceComcd = Command()
''    agIniApriceComcd = 4817741     'デバッグ用
    agIniApriceComcd = Format(agIniApriceComcd, "00000000")

'    Call asErrorLog_text(0, "企業CD:" & agIniApriceComcd, "Err_Gnp010")
    Call csPutLog("Main", "企業CD:" & agIniApriceComcd, "Gnp010")

    'M_FTP企業管理情報取得
    dbSQL = "SELECT FTPパス, メールアドレス " & _
            "FROM M_FTP企業管理 WHERE 企業CD = " & agIniApriceComcd
    If cDaoSel2Mem(dbSQL, xTemp()) = SQL_NG Then
        dbErrDescription = "コントロールマスタの取得に失敗しました。" & dbErrDescription
        Call asErrorSet(dbErrDescription)
        GoTo Main_End
    ElseIf cDaoSel2Mem(dbSQL, xTemp()) = SQL_DATA_NONE Then
        'M_FTP企業管理_新情報取得
        dbSQL = "SELECT FTPパス, メールアドレス " & _
                "FROM M_FTP企業管理_新 WHERE 企業CD = " & agIniApriceComcd
        If cDaoSel2Mem(dbSQL, xTemp()) = SQL_NG Then
            dbErrDescription = "コントロールマスタの取得に失敗しました。" & dbErrDescription
            Call asErrorSet(dbErrDescription)
            GoTo Main_End
        ElseIf cDaoSel2Mem(dbSQL, xTemp()) = SQL_DATA_NONE Then
            dbErrDescription = "M_FTP企業管理、M_FTP企業管理_新のデータがありません" & dbErrDescription
            Call asErrorSet(dbErrDescription)
            GoTo Main_End
        Else
            agNewKigyoCd = agIniApriceComcd
        End If
    End If

    agIniApricePath = xTemp(0, 0)       'FTPパス
    agIniApriceMail = xTemp(1, 0)       'メールアドレス

    '起動時間取得
    agstrStartTime = Format(Now, "yyyy/mm/dd hh:nn:ss")
    
    'M_ｺﾝﾄﾛｰﾙ情報取得
    dbSQL = "SELECT  ﾃﾞｰﾀ受信ﾌｧｲﾙﾊﾟｽ " & _
            "FROM M_ｺﾝﾄﾛｰﾙ WHERE ID = 1"
    If cDaoSel2Mem(dbSQL, agCtrlData()) <> SQL_SUCCESS Then
        dbErrDescription = "コントロールマスタが設定されていません"
        Call asErrorSet(dbErrDescription)
        GoTo Main_End
    End If
    cSetYenMark (agCtrlData(0, 0))
    agRecvPath = agCtrlData(0, 0) & agIniApricePath & "\"
    agBackPath = agRecvPath & "BACK\"
    
    'M_企業情報取得
    dbSQL = "SELECT  企業略称 " & _
            "FROM M_企業 WHERE 企業CD = " & agIniApriceComcd
    If cDaoSel2Mem(dbSQL, agKigyoData()) <> SQL_SUCCESS Then
        dbErrDescription = "企業マスタが設定されていません"
        Call asErrorSet(dbErrDescription)
        GoTo Main_End
    End If
    
    'ファイル名取得
    If afFilesToArray(agRecvPath, False, False, agAryFileNm()) = False Then
        dbErrDescription = "フォルダ「" & agRecvPath & "」が存在しません"
        Call asErrorSet(dbErrDescription)
        GoTo Main_End
    End If
        
    '食材マスタ更新(フォルダに存在するファイル数分)
    If agintFileCnt > 0 Then
        For xIdx = 0 To UBound(agAryFileNm(), 1)
            
            '食材マスタファイル(ftpsyokuzai***.dat)データ取得
            If afGetDat(xIdx) = True Then
            
                '更新処理
                xRet = afChkAndKoushin
                
                '削除登録処理
                xRet = afDeleteInsertData
                
                'DATファイルのバックアップ
                xRet = afBackDat(agstrFileNm)
                
                '終了処理
                Call apEndTreatment
            End If
        Next xIdx
    End If
        
   dbErrDescription = "正常終了"

Main_End:
    
    '終了ログ出力
    If dbErrDescription = "" Then
        dbErrDescription = Err.Description
        Call asErrorSet(dbErrDescription)
        Call csPutLog("Main", dbErrDescription, "Err_gnp010")
    End If
    agstrEndTime = Format(Now, "yyyy/mm/dd hh:nn:ss")
    Call csInsBatchLog("GNP010", agstrStartTime, agstrEndTime, CStr(dbErrDescription))
    Call asSetLogData(agstrStartTime, agstrEndTime)
    Call csLMailSet(agstrLogData())
    
    'データベース切断
    Call cfCloseDatabase
    
End Sub

Private Function afFilesToArray(apstrDir As String, fIncludeHidden As Boolean, _
                                fIncludeSystem As Boolean, astrIn() As String) As Boolean
'**************************************************************************************************
'*  関数名　　: Private Function afFilesToArray(apstrDir As String, fIncludeHidden As Boolean, _
'*                                fIncludeSystem As Boolean, astrIn() As String)
'*  版数　　　: 001
'*  機能概要　: 与えられた配列に指定されたディレクトリのファイルのリストを格納
'*  引数　　　: apstrDir:上位フォルダのパス
'*            : fIncludeHidden:隠しファイルを含めるかどうかのフラグ
'*            : fIncludeSystem:システムファイルを含めるかどうかのフラグ
'*            : astrIn():ファイル名格納配列
'*  戻り値　　:
'*  備考　　　:
'*  更新履歴　: 2002/11/26 Ver 001 版数を001とする  by 不老
'**************************************************************************************************
Dim apstrTempFile As String     'File名
Dim lngAttr As Long             'オプションフラグ
Dim apstrTempDir As String      'フォルダのパス
Dim FSO

    'FileSystemObjectの作成
    Set FSO = CreateObject("Scripting.FileSystemObject")
    
    '初期化
    agintFileCnt = 0            'ファイル数
    afFilesToArray = False      '戻り値初期化
    Erase agAryFileNm
    
    ' オプションフラグを構築
    lngAttr = VBA.vbNormal
    
    If fIncludeHidden Then
      lngAttr = lngAttr + VBA.vbHidden
    End If
    
    If fIncludeSystem Then
      lngAttr = lngAttr + VBA.vbSystem
    End If
    
    ' 末尾の\マークを確認、なければ追加する
    If Right(apstrDir, 1) <> "\" Then
      apstrTempDir = apstrDir & "\"
    Else
      apstrTempDir = apstrDir
    End If
    
    'フォルダ存在チェック
    If Not FSO.FolderExists(apstrTempDir) Then
        Exit Function
    End If
    
    'パスで指定したフォルダの中の最初のファイル名を取得
    apstrTempFile = Dir(apstrTempDir, lngAttr)
    
    If apstrTempFile = "" Then
        'ファイル無し
        afFilesToArray = True
        Exit Function
    End If
       
    '個々のファイルを処理する
    Do Until apstrTempFile = ""
      'ファイル名が存在し、かつ頭6文字が"ftpsyokuzai"か"FTPSYOKUZAI"のファイルを検索
      If (apstrTempFile <> "" And Left(apstrTempFile, 11) = "ftpsyokuzai") Or (apstrTempFile <> "" And Left(apstrTempFile, 11) = "FTPSYOKUZAI") Then
        ' 配列を拡張し、ファイル名を配列にセット
        ReDim Preserve astrIn(agintFileCnt)
        astrIn(agintFileCnt) = apstrTempFile
        agintFileCnt = agintFileCnt + 1
      End If
      '次のファイルを検索
      apstrTempFile = Dir
    Loop
    
    afFilesToArray = True
    
End Function

Private Function afGetDat(apintIdx As Long) As Boolean
'************************************************************************
'*  関数名　　: Private Function afGetDat() As Boolean
'*  版数　　　: 001
'*  機能概要　: 食材マスタファイル(ftpsyokuzai***.dat)データ取得
'*  引数　　　: apintIdx:配列添え字
'*  戻り値　　: True:成功        false:失敗
'*  備考　　　:
'*  更新履歴　: 2002/11/26 Ver 001 版数を001とする  by 不老
'*  　　　　　: 2005/09/22 Ver 002 エラーログ出力変更  by toho大森
'************************************************************************
Dim xFreefile As Integer

On Error GoTo Err_Handler

    '初期値
    afGetDat = False
    agDataCnt = 0
    agSyokuCnt = 0
    agErrCnt = 0
    agUpdCnt = 0
    Erase agAryErrMsg
    agErrIdx = 0
    
    'ファイルのオープン
    agstrFileNm = agAryFileNm(apintIdx)
    agstrFilePath = agRecvPath & agstrFileNm
    
    'ＦＴＰ送信済みチェック
    If Not (reName(agstrFilePath)) Then
'        Call asErrorLog_text(0, "食材更新:" & Format(Now, "yyyy/mm/dd hh:nn:ss") & "(" & agstrFilePath & ")", "ftpchk")
        Call csPutLog("afGetDat", "食材更新:" & Format(Now, "yyyy/mm/dd hh:nn:ss") & "(" & agstrFilePath & ")", "ftpchk")
        Exit Function
    End If
    
    'ファイルオープン
    xFreefile = FreeFile
    Open agstrFilePath For Input As xFreefile
    
    'ファイルの終端までループを繰り返す
    Do While Not EOF(xFreefile)
        ReDim Preserve agstrDataStrAry(agDataCnt)
'        Input #xFreefile, agstrDataStrAry(agDataCnt)
        Line Input #xFreefile, agstrDataStrAry(agDataCnt)
        If Left(agstrDataStrAry(agDataCnt), 3) = "M01" Then
            agSyokuCnt = agSyokuCnt + 1 '食材追加件数
        End If
        agDataCnt = agDataCnt + 1
    Loop
    agDataCnt = agDataCnt - 2 'データ入力件数
    
    'ファイルクローズ
    Close xFreefile
    
    '戻り値(正常)設定
    afGetDat = True
    
    Exit Function

Err_Handler:

    dbErrNumber = Err.Number
    dbErrDescription = Err.Description
    Call csPutLog("afGetDat", dbErrDescription, "Err_gnp010")
    On Error GoTo 0
    Call asErrorSet(dbErrDescription & "(" & agstrFileNm & ")")

End Function

Private Function afChkAndKoushin() As Boolean
'************************************************************************
'*  関数名　　: Private Function afChkAndKoushin() As Boolean
'*  版数　　　: 001
'*  機能概要　: DATファイルの情報のチェック
'*  引数　　　: なし
'*  戻り値　　: True:成功        false:失敗
'*  備考　　　:
'*  更新履歴　: 2002/11/26 Ver 001 版数を001とする  by 不老
'*  　　　　　: 2023/04/18  Ver 002 case05を追加する by 山下
'************************************************************************
Dim xIdx As Integer             'ｶｳﾝﾀ
Dim xDataSyubetu As String      'ﾃﾞｰﾀ種別
Dim xFlg As Boolean             '更新ﾌﾗｸﾞ
Dim xACnt As Long               '配列(レコード)件数
Dim xSCnt As Long               '処理件数
Dim xICnt As Long               '追加件数(処理前)
Dim xUCnt As Long               '更新件数(処理前)

On Error GoTo Err_Handler

    '初期化
    xACnt = cGetArrayCount2(agstrDataStrAry)
    afChkAndKoushin = False
    xSCnt = 0
    xICnt = 0
    xUCnt = 0
    xFlg = True
    
    'ヘッダーチェック　エラー時、処理中断・次のファイルへ
    If afChkHF(0) = False Then
        agErrCnt = agErrCnt + 1
        Exit Function
    End If
    
    'フッターチェック　エラー時、処理中断・次のファイルへ
    If afChkEF(CInt(xACnt - 1)) = False Then
        agErrCnt = agErrCnt + 1
        Exit Function
    End If
    
    'データ件数分繰り返し
    For xIdx = 1 To xACnt - 2
        
        'カウント設定
        xSCnt = xSCnt + 1
        xICnt = agInsCnt
        xUCnt = agUpdCnt
        
        'エラー件数100件超の場合、処理中断・次のファイルへ
        If agErrCnt >= 100 Then
            Exit Function
        Else
            'レコード区分・データ種別判別
            Select Case Left(agstrDataStrAry(xIdx), 3)
            Case "M01"
                'データ登録更新(1件目レコード除く)
                If xFlg = True And xSCnt > 1 Then
                    If afData = False Then
                    
                        '登録更新エラー時、処理中断・次のファイルへ
                        agErrCnt = agErrCnt + 1
                        agInsCnt = xICnt
                        agUpdCnt = xUCnt
                        Exit Function
                    End If
                End If
                
                'レコード(M01)チェック
                xFlg = afChkM01(xIdx)
                If xFlg = False Then
                    agErrCnt = agErrCnt + 1
                End If
                
                '店舗コード配列初期化
                agATenpoCnt = 0
                Erase M04TenpoCd
                'M05の配列初期化
                agM05Cnt = 0
                Erase agstrM05DataStrAry
                'M06の配列初期化
                agM06TenpoCnt = 0
                Erase agstrM06DataStrAry
                Erase agM06TenpoCd
            Case "M02"
                'レコード(M02)チェック
                If xFlg = True Then
                    xFlg = afChkM02(xIdx)
                    If xFlg = False Then
                        agErrCnt = agErrCnt + 1
                    End If
                End If
            Case "M03"
                'レコード(M03)チェック
                If xFlg = True Then
                    xFlg = afChkM03(xIdx)
                    If xFlg = False Then
                        agErrCnt = agErrCnt + 1
                    End If
                End If
            Case "M04"
                'レコード(M04)チェック
                If xFlg = True Then
                    xFlg = afChkM04(xIdx)
                    If xFlg = False Then
                        agErrCnt = agErrCnt + 1
                        xFlg = True  'レコード(M04)にエラーがあっても、処理続行
                    End If
                End If
            Case "M05"
                'レコード(M05)チェック
                If xFlg = True Then
                    xFlg = afChkM05(xIdx)
                    If xFlg = False Then
                        agErrCnt = agErrCnt + 1
                        xFlg = True  'レコード(M05)にエラーがあっても、処理続行
                    End If
                End If
            Case "M06"
                'レコード(M06)チェック
                If xFlg = True Then
                    xFlg = afChkM06(xIdx)
                    If xFlg = False Then
                        agErrCnt = agErrCnt + 1
                        xFlg = True  'レコード(M06)にエラーがあっても、処理続行
                    End If
                End If
            Case Else
                '処理中断・次のファイルへ
                agErrCnt = agErrCnt + 1
                Exit Function
            End Select
        End If
    Next
    
    'データ登録更新(最終レコード)
    If xACnt > 2 Then
        If xFlg = True Then
            If afData = False Then
            
                '登録更新エラー時、処理中断・次のファイルへ
                agErrCnt = agErrCnt + 1
                agInsCnt = xICnt
                agUpdCnt = xUCnt
                Exit Function
            End If
        End If
    End If
    
    '戻り値(正常)設定
    afChkAndKoushin = True
    
    Exit Function

Err_Handler:

    dbErrNumber = Err.Number
    dbErrDescription = Err.Description
    Call csPutLog("afChkAndKoushin", dbErrDescription, "Err_gnp010")
    On Error GoTo 0
    Call asErrorSet(dbErrDescription & "(" & agstrFileNm & ")")
    
End Function

Private Function afChkHF(Idx As Integer) As Boolean
'************************************************************************
'*  関数名　　: afChkHF(Idx As Integer) As Boolean
'*  版数　　　: 001
'*  機能概要　: ヘッダーファイルチェック
'*  引数　　　: Idx:配列添え字
'*  戻り値　　: True:エラーなし        false:エラー有り
'*  備考　　　:
'*  更新履歴　: 2002/11/26 Ver 001 版数を001とする  by 不老
'************************************************************************
Dim wDate As String
Dim xErr As Boolean
    
On Error GoTo Error_Handler
    
    '初期化
    afChkHF = False
    xErr = False

    'レコード区分／データ種別
    If Left(agstrDataStrAry(Idx), 3) <> "F00" Then
        Call apSetErrForArray("ヘッダーファイルフォーマットエラー")
        Exit Function
    End If

    'データ処理日付
    If IsNumeric(Mid(agstrDataStrAry(Idx), 4, 8)) = False Then
        Call apSetErrForArray("ヘッダーファイル 『データ処理日付』数値エラー")
        xErr = True
    Else
        If CCur(Mid(agstrDataStrAry(Idx), 4, 8)) <> 0 Then
            wDate = Mid(agstrDataStrAry(Idx), 4, 4) & "/" & Mid(agstrDataStrAry(Idx), 8, 2) & "/" & Mid(agstrDataStrAry(Idx), 10, 2)
            If IsDate(wDate) = False Then
                Call apSetErrForArray("ヘッダーファイル 『データ処理日付』フォーマットエラー")
                xErr = True
            End If
        End If
    End If
    
    'データ処理時間
    If IsNumeric(Mid(agstrDataStrAry(Idx), 12, 6)) = False Then
            Call apSetErrForArray("ヘッダーファイル 『データ処理時間』" & FieldErr2)
        xErr = True
    Else
        If IsTime(CStr(Mid(agstrDataStrAry(Idx), 12, 6))) = False Then
            Call apSetErrForArray("ヘッダーファイル 『データ処理時間』フォーマットエラー")
            xErr = True
        End If
    End If
    
    '企業CD
    If IsNumeric(Mid(agstrDataStrAry(Idx), 18, 8)) = False Then
        Call apSetErrForArray("ヘッダーファイル 『企業コード』" & FieldErr2)
        xErr = True
    Else
        If CCur(Mid(agstrDataStrAry(Idx), 18, 8)) <= 0 Then
            Call apSetErrForArray("ヘッダーファイル 『企業コード』" & FieldErr3)
            xErr = True
        End If
    End If
    
'    チェックを外す      2003/06/27
'    If Mid(agstrDataStrAry(Idx), 18, 8) <> agIniApriceComcd Then
'        Call apSetErrForArray("ヘッダーファイル 『企業コード』" & FieldErr3)
'        xErr = True
'    End If
    
    'レコード件数
    If IsNumeric(Mid(agstrDataStrAry(Idx), 26, 6)) = False Then
        Call apSetErrForArray("ヘッダーファイル 『レコード件数』" & FieldErr2)
        xErr = True
    End If
    
    '戻り値(正常)設定
    If xErr = False Then
        afChkHF = True
    End If

    Exit Function

Error_Handler:
    
    Call csPutLog("afChkHF", Err.Description, "Err_gnp010")
    Call apSetErrForArray("ヘッダーファイル チェックエラー " & Err.Description)

End Function

Private Function afChkEF(Idx As Integer) As Boolean
'************************************************************************
'*  関数名　　: afChkEF(Idx As Integer) As Boolean
'*  版数　　　: 001
'*  機能概要　: フッターファイルチェック
'*  引数　　　: Idx:配列添え字
'*  戻り値　　: True:エラーなし        false:エラー有り
'*  備考　　　:
'*  更新履歴　: 2002/11/26 Ver 001 版数を001とする  by 不老
'************************************************************************
Dim wDate As String
Dim xErr As Boolean

On Error GoTo Error_Handler
    
    '初期化
    afChkEF = False
    xErr = False
    
    'レコード区分／データ種別
    If Left(agstrDataStrAry(Idx), 3) <> "E00" Then
        Call apSetErrForArray("フッターファイルフォーマットエラー")
        Exit Function
    End If

    'データ処理日付
    If IsNumeric(Mid(agstrDataStrAry(Idx), 4, 8)) = False Then
        Call apSetErrForArray("フッターファイル 『データ処理日付』" & FieldErr2)
        xErr = True
    Else
        If CCur(Mid(agstrDataStrAry(Idx), 4, 8)) <> 0 Then
            wDate = Mid(agstrDataStrAry(Idx), 4, 4) & "/" & Mid(agstrDataStrAry(Idx), 8, 2) & "/" & Mid(agstrDataStrAry(Idx), 10, 2)
            If IsDate(wDate) = False Then
                Call apSetErrForArray("フッターファイル 『データ処理日付』フォーマットエラー")
                xErr = True
            End If
        End If
    End If
    'データ時間
    If IsNumeric(Mid(agstrDataStrAry(Idx), 12, 6)) = False Then
        Call apSetErrForArray("フッターファイル 『データ処理時間』" & FieldErr2)
        xErr = True
    Else
        If IsTime(CStr(Mid(agstrDataStrAry(Idx), 12, 6))) = False Then
            Call apSetErrForArray("フッターファイル 『データ処理時間』フォーマットエラー")
            xErr = True
        End If
    End If
    
    '企業CD
    If IsNumeric(Mid(agstrDataStrAry(Idx), 18, 8)) = False Then
        Call apSetErrForArray("フッターファイル 『企業コード』" & FieldErr2)
        xErr = True
    Else
        If CCur(Mid(agstrDataStrAry(Idx), 18, 8)) <= 0 Then
            Call apSetErrForArray("フッターファイル 『企業コード』" & FieldErr3)
            xErr = True
        End If
    End If
'    チェックを外す      2003/06/27
'    If Mid(agstrDataStrAry(Idx), 18, 8) <> agIniApriceComcd Then
'        Call apSetErrForArray("フッターファイル 『企業コード』" & FieldErr3)
'        xErr = True
'    End If
    
    'レコード件数
    If IsNumeric(Mid(agstrDataStrAry(Idx), 26, 6)) = False Then
        Call apSetErrForArray("フッターファイル 『レコード件数』" & FieldErr2)
        xErr = True
    Else
        If CCur(Mid(agstrDataStrAry(Idx), 26, 6)) <> Idx - 1 Then
            Call apSetErrForArray("フッターファイル レコード件数が入力件数と異なります(入力データ：" & CCur(Mid(agstrDataStrAry(Idx), 26, 6)) & "件,実レコード件数：" & Idx - 1 & "件)")
            xErr = True
        End If
    End If
    
    '戻り値(正常)設定
    If xErr = False Then
        afChkEF = True
    End If
    
    Exit Function

Error_Handler:
    
    Call csPutLog("afChkEF", Err.Description, "Err_gnp010")
    Call apSetErrForArray("フッターファイル チェックエラー " & Err.Description)

End Function

Private Function afChkM01(Idx As Integer) As Boolean
'********************************************************************************
'*  関数名　　: Private Function afChkM01(Idx As Long) As Boolean
'*  版数　　　: 001
'*  機能概要　: 食材マスタ情報のチェック(M01)
'*  引数　　　: Idx:配列添え字
'*  戻り値　　: True:成功        false:失敗
'*  備考　　　:
'*  更新履歴　: 2002/11/26 Ver 001 版数を001とする  by 不老
'*            : Rev 19.5.31 No.18_015 軽減税率対応(s-57) - ④トーホー連携機能 by 松尾み
'********************************************************************************
Dim xErr As Boolean
Dim xStr As String
Dim xSoubaKyokaKbn As Integer   '相場品使用区分

On Error GoTo Error_Handler

    '初期化
    afChkM01 = False
    xErr = False
    
    '項目値取得
    M01GyosyaCd = Mid(agstrDataStrAry(Idx), 4, 8)          '業者CD
    M01GyosyaSCd = Trim(Mid(agstrDataStrAry(Idx), 12, 13)) '業者食材CD
    M01KigyoCd = Mid(agstrDataStrAry(Idx), 25, 8)          '企業CD
    M01KigyoSCd = Trim(Mid(agstrDataStrAry(Idx), 33, 13))  '企業食材CD
    M01ToriFrom = Mid(agstrDataStrAry(Idx), 46, 8)         '取扱開始日
    M01ToriFrom = Left(M01ToriFrom, 4) & "/" & Mid(M01ToriFrom, 5, 2) & "/" & Right(M01ToriFrom, 2)
    M01ToriTo = Mid(agstrDataStrAry(Idx), 54, 8)           '取扱終了日
    If M01ToriTo = "00000000" Then
        M01ToriTo = "99999999"
    End If
    M01ToriTo = Left(M01ToriTo, 4) & "/" & Mid(M01ToriTo, 5, 2) & "/" & Right(M01ToriTo, 2)
    M01TankaFrom = Mid(agstrDataStrAry(Idx), 62, 8)        '新単価開始日
    M01TankaFrom = Left(M01TankaFrom, 4) & "/" & Mid(M01TankaFrom, 5, 2) & "/" & Right(M01TankaFrom, 2)
    M01HOBaika = Mid(agstrDataStrAry(Idx), 70, 9)          '本部旧売価
    M01HNBaika = Mid(agstrDataStrAry(Idx), 79, 9)          '本部新売価
    M01TOBaika = Mid(agstrDataStrAry(Idx), 88, 9)          '店舗旧売価
    M01TNBaika = Mid(agstrDataStrAry(Idx), 97, 9)          '店舗新売価
    M01TTani = Mid(agstrDataStrAry(Idx), 106, 4)           '単価単位
    M01HIrisu = Mid(agstrDataStrAry(Idx), 110, 9)          '発注入数
    M01HTani = Mid(agstrDataStrAry(Idx), 119, 4)           '発注単位
    M01SzeiKbn = Mid(agstrDataStrAry(Idx), 123, 1)         '消費税区分
    M01HacyuKbn = Mid(agstrDataStrAry(Idx), 124, 1)        '発注区分
    M01ButuryuKbn = Mid(agstrDataStrAry(Idx), 125, 1)      '物流区分
    M01SyokutiKbn = Mid(agstrDataStrAry(Idx), 126, 1)      '諸口区分
    M01SoubahinKbn = Mid(agstrDataStrAry(Idx), 127, 1)     '相場品区分
    M01SzeiRateKbn = Mid(agstrDataStrAry(Idx), 128, 1)     '消費税率区分
    
    '業者CDコードチェック
    If IsNumeric(M01GyosyaCd) = False Then
        Call apSetErrForArray("業者CD(" & M01GyosyaCd & "),業者食材CD(" & M01GyosyaSCd & "),企業食材CD(" & M01KigyoSCd & ")『業者CD』" & FieldErr2)
        xErr = True
        If agErrCnt > 99 Then
            Exit Function
        End If
    Else
        M01GyosyaCd = CLng(M01GyosyaCd)
        If M01GyosyaCd <= 0 Then
            Call apSetErrForArray("業者CD(" & M01GyosyaCd & "),業者食材CD(" & M01GyosyaSCd & "),企業食材CD(" & M01KigyoSCd & ")『業者CD』" & FieldErr3)
            xErr = True
            If agErrCnt > 99 Then
                Exit Function
            End If
        Else
            If Not (cDaoGetData("M_企業仕入先", "仕入先CD", "企業CD=" & agIniApriceComcd & " AND 仕入先CD=" & M01GyosyaCd, xStr)) Then
                Call apSetErrForArray("業者CD(" & M01GyosyaCd & "),業者食材CD(" & M01GyosyaSCd & "),企業食材CD(" & M01KigyoSCd & ")『業者CD』" & FieldErr4)
                xErr = True
                If agErrCnt > 99 Then
                    Exit Function
                End If
            End If
        End If
    End If
    
    '業者食材CDチェック
    If StringChk(M01GyosyaSCd) = False Then
        Call apSetErrForArray("業者CD(" & M01GyosyaCd & "),業者食材CD(" & M01GyosyaSCd & "),企業食材CD(" & M01KigyoSCd & ")『業者食材CD』" & FieldErr3)
        xErr = True
        If agErrCnt > 99 Then
            Exit Function
        End If
    End If
    
    '企業CDコードチェック
    If IsNumeric(M01KigyoCd) = False Then
        Call apSetErrForArray("業者CD(" & M01GyosyaCd & "),業者食材CD(" & M01GyosyaSCd & "),企業食材CD(" & M01KigyoSCd & ")『企業CD』" & FieldErr2)
        xErr = True
        If agErrCnt > 99 Then
            Exit Function
        End If
    Else
        M01KigyoCd = CLng(M01KigyoCd)
        If M01KigyoCd <= 0 Then
            Call apSetErrForArray("業者CD(" & M01GyosyaCd & "),業者食材CD(" & M01GyosyaSCd & "),企業食材CD(" & M01KigyoSCd & ")『企業CD』" & FieldErr3)
            xErr = True
            If agErrCnt > 99 Then
                Exit Function
            End If
        Else
            If Not (cDaoGetData("M_企業", "企業CD", "企業CD=" & M01KigyoCd, xStr)) Then
                Call apSetErrForArray("業者CD(" & M01GyosyaCd & "),業者食材CD(" & M01GyosyaSCd & "),企業食材CD(" & M01KigyoSCd & ")『企業CD』" & FieldErr4)
                xErr = True
                If agErrCnt > 99 Then
                    Exit Function
                End If
            End If
            If Not (cDaoGetData("M_企業仕入先", "相場品使用区分", "企業CD = " & M01KigyoCd & " AND 仕入先CD = " & M01GyosyaCd, xSoubaKyokaKbn)) Then
                xSoubaKyokaKbn = 1
            End If
        End If
    End If
'    チェックを外す      2003/06/27
'    If Format(M01KigyoCd, "00000000") <> agIniApriceComcd Then
'        Call apSetErrForArray("業者CD(" & M01GyosyaCd & "),業者食材CD(" & M01GyosyaSCd & "),企業食材CD(" & M01KigyoSCd & ")『企業CD』" & FieldErr3)
'        xErr = True
'        If agErrCnt > 99 Then
'            Exit Function
'        End If
'    End If
    
    '企業食材CDチェック
    If StringChk(M01KigyoSCd) = False Then
        Call apSetErrForArray("業者CD(" & M01GyosyaCd & "),業者食材CD(" & M01GyosyaSCd & "),企業食材CD(" & M01KigyoSCd & ")『企業食材CD』" & FieldErr3)
        xErr = True
        If agErrCnt > 99 Then
            Exit Function
        End If
    End If
    
    '取扱開始日チェック
    If M01ToriFrom <> "9999/99/99" Then
        If IsDate(M01ToriFrom) = False Then
            Call apSetErrForArray("業者CD(" & M01GyosyaCd & "),業者食材CD(" & M01GyosyaSCd & "),企業食材CD(" & M01KigyoSCd & ")『取扱開始日』" & FieldErr3)
            xErr = True
            If agErrCnt > 99 Then
                Exit Function
            End If
        End If
    End If
    
    '取扱終了日チェック
    If M01ToriTo <> "9999/99/99" Then
        If IsDate(M01ToriTo) = False Then
            Call apSetErrForArray("業者CD(" & M01GyosyaCd & "),業者食材CD(" & M01GyosyaSCd & "),企業食材CD(" & M01KigyoSCd & ")『取扱終了日』" & FieldErr3)
            xErr = True
            If agErrCnt > 99 Then
                Exit Function
            End If
        End If
    End If
    If M01ToriFrom > M01ToriTo Then
        Call apSetErrForArray("業者CD(" & M01GyosyaCd & "),業者食材CD(" & M01GyosyaSCd & "),企業食材CD(" & M01KigyoSCd & ")『取扱開始日＞終了日』" & FieldErr3)
        xErr = True
        If agErrCnt > 99 Then
            Exit Function
        End If
    End If
    
    '新単価開始日チェック
    If M01TankaFrom <> "9999/99/99" And M01TankaFrom <> "0000/00/00" Then
        If IsDate(M01TankaFrom) = False Then
            Call apSetErrForArray("業者CD(" & M01GyosyaCd & "),業者食材CD(" & M01GyosyaSCd & "),企業食材CD(" & M01KigyoSCd & ")『新単価開始日』" & FieldErr3)
            xErr = True
            If agErrCnt > 99 Then
                Exit Function
            End If
        End If
    End If
    
    '本部旧売価チェック
    If IsNumeric(M01HOBaika) = False Then
        Call apSetErrForArray("業者CD(" & M01GyosyaCd & "),業者食材CD(" & M01GyosyaSCd & "),企業食材CD(" & M01KigyoSCd & ")『本部旧売価』" & FieldErr2)
        xErr = True
        If agErrCnt > 99 Then
            Exit Function
        End If
    Else
        M01HOBaika = CCur(M01HOBaika) / 100
        If IsNumeric(M01SoubahinKbn) And IsNumeric(M01SyokutiKbn) Then
            If CInt(M01SyokutiKbn) = 1 Then
                '諸口の場合(本部旧売価=0のみ）
                If CCur(M01HOBaika) <> 0 Then
                    Call apSetErrForArray("業者CD(" & M01GyosyaCd & "),業者食材CD(" & M01GyosyaSCd & "),企業食材CD(" & M01KigyoSCd & ")『本部旧売価』" & FieldErr3)
                    xErr = True
                    If agErrCnt > 99 Then
                        Exit Function
                    End If
                End If
            Else
                If CInt(M01SoubahinKbn) <> 2 And CCur(M01HOBaika) <= 0 Then
                    '通常品、相場品(通常)の場合(本部旧売価>0のみ)
                    Call apSetErrForArray("業者CD(" & M01GyosyaCd & "),業者食材CD(" & M01GyosyaSCd & "),企業食材CD(" & M01KigyoSCd & ")『本部旧売価』" & FieldErr3)
                    xErr = True
                    If agErrCnt > 99 Then
                        Exit Function
                    End If
                ElseIf CInt(M01SoubahinKbn) = 2 And CCur(M01HOBaika) < 0 Then
                    '相場品の場合(本部旧売価>=0のみ)
                    Call apSetErrForArray("業者CD(" & M01GyosyaCd & "),業者食材CD(" & M01GyosyaSCd & "),企業食材CD(" & M01KigyoSCd & ")『本部旧売価』" & FieldErr3)
                    xErr = True
                    If agErrCnt > 99 Then
                        Exit Function
                    End If
                End If
            End If
        End If
    End If
    
    '本部新売価チェック
    If IsNumeric(M01HNBaika) = False Then
        Call apSetErrForArray("業者CD(" & M01GyosyaCd & "),業者食材CD(" & M01GyosyaSCd & "),企業食材CD(" & M01KigyoSCd & ")『本部新売価』" & FieldErr2)
        xErr = True
        If agErrCnt > 99 Then
            Exit Function
        End If
    Else
        M01HNBaika = CCur(M01HNBaika) / 100
        If IsNumeric(M01SoubahinKbn) And IsNumeric(M01SyokutiKbn) Then
            If CInt(M01SyokutiKbn) = 1 Then
                '諸口の場合(本部新売価=0のみ）
                If CCur(M01HOBaika) <> 0 Then
                    Call apSetErrForArray("業者CD(" & M01GyosyaCd & "),業者食材CD(" & M01GyosyaSCd & "),企業食材CD(" & M01KigyoSCd & ")『本部新売価』" & FieldErr3)
                    xErr = True
                    If agErrCnt > 99 Then
                        Exit Function
                    End If
                End If
            Else
                If CInt(M01SoubahinKbn) <> 2 And CCur(M01HNBaika) <= 0 And M01TankaFrom <> "9999/99/99" And M01TankaFrom <> "0000/00/00" Then
                    '通常品、相場品(通常)の場合(本部新売価>0のみ)
                    Call apSetErrForArray("業者CD(" & M01GyosyaCd & "),業者食材CD(" & M01GyosyaSCd & "),企業食材CD(" & M01KigyoSCd & ")『本部新売価』" & FieldErr3)
                    xErr = True
                    If agErrCnt > 99 Then
                        Exit Function
                    End If
                ElseIf CInt(M01SoubahinKbn) = 2 And CCur(M01HNBaika) < 0 And M01TankaFrom <> "9999/99/99" And M01TankaFrom <> "0000/00/00" Then
                    '相場品の場合(本部新売価>=0のみ)
                    Call apSetErrForArray("業者CD(" & M01GyosyaCd & "),業者食材CD(" & M01GyosyaSCd & "),企業食材CD(" & M01KigyoSCd & ")『本部新売価』" & FieldErr3)
                    xErr = True
                    If agErrCnt > 99 Then
                        Exit Function
                    End If
                End If
            End If
        End If
    End If
    
    '店舗旧売価チェック
    If IsNumeric(M01TOBaika) = False Then
        Call apSetErrForArray("業者CD(" & M01GyosyaCd & "),業者食材CD(" & M01GyosyaSCd & "),企業食材CD(" & M01KigyoSCd & ")『店舗旧売価』" & FieldErr2)
        xErr = True
        If agErrCnt > 99 Then
            Exit Function
        End If
    Else
        M01TOBaika = CCur(M01TOBaika) / 100
        If IsNumeric(M01SoubahinKbn) And IsNumeric(M01SyokutiKbn) Then
            If CInt(M01SyokutiKbn) = 1 Then
                '諸口の場合(店舗旧売価=0のみ）
                If CCur(M01TOBaika) <> 0 Then
                    Call apSetErrForArray("業者CD(" & M01GyosyaCd & "),業者食材CD(" & M01GyosyaSCd & "),企業食材CD(" & M01KigyoSCd & ")『店舗旧売価』" & FieldErr3)
                    xErr = True
                    If agErrCnt > 99 Then
                        Exit Function
                    End If
                End If
            Else
                If CCur(M01TOBaika) <= 0 Then
                    '通常品,相場品(通常),相場品の場合(店舗旧売価>0のみ)
                    Call apSetErrForArray("業者CD(" & M01GyosyaCd & "),業者食材CD(" & M01GyosyaSCd & "),企業食材CD(" & M01KigyoSCd & ")『店舗旧売価』" & FieldErr3)
                    xErr = True
                    If agErrCnt > 99 Then
                        Exit Function
                    End If
                End If
            End If
        End If
    End If
    
    '店舗新売価チェック
    If IsNumeric(M01TNBaika) = False Then
        Call apSetErrForArray("業者CD(" & M01GyosyaCd & "),業者食材CD(" & M01GyosyaSCd & "),企業食材CD(" & M01KigyoSCd & ")『店舗新売価』" & FieldErr2)
        xErr = True
        If agErrCnt > 99 Then
            Exit Function
        End If
    Else
        M01TNBaika = CCur(M01TNBaika) / 100
        If IsNumeric(M01SoubahinKbn) And IsNumeric(M01SyokutiKbn) Then
            If CInt(M01SyokutiKbn) = 1 Then
                '諸口の場合(店舗新売価=0のみ）
                If CCur(M01TNBaika) <> 0 Then
                    Call apSetErrForArray("業者CD(" & M01GyosyaCd & "),業者食材CD(" & M01GyosyaSCd & "),企業食材CD(" & M01KigyoSCd & ")『店舗新売価』" & FieldErr3)
                    xErr = True
                    If agErrCnt > 99 Then
                        Exit Function
                    End If
                End If
            Else
                If CCur(M01TNBaika) <= 0 And M01TankaFrom <> "9999/99/99" And M01TankaFrom <> "0000/00/00" Then
                    '通常品,相場品(通常),相場品の場合(店舗新売価>0のみ)
                    Call apSetErrForArray("業者CD(" & M01GyosyaCd & "),業者食材CD(" & M01GyosyaSCd & "),企業食材CD(" & M01KigyoSCd & ")『店舗新売価』" & FieldErr3)
                    xErr = True
                    If agErrCnt > 99 Then
                        Exit Function
                    End If
                End If
            End If
        End If
    End If
    
    '単価単位チェック
    If IsNumeric(M01TTani) = False Then
        Call apSetErrForArray("業者CD(" & M01GyosyaCd & "),業者食材CD(" & M01GyosyaSCd & "),企業食材CD(" & M01KigyoSCd & ")『単価単位』" & FieldErr2)
        xErr = True
        If agErrCnt > 99 Then
            Exit Function
        End If
    Else
        M01TTani = CInt(M01TTani)
        If Not (cDaoGetData("M_単位", "単位CD", "単位CD=" & M01TTani, xStr)) Then
            Call apSetErrForArray("業者CD(" & M01GyosyaCd & "),業者食材CD(" & M01GyosyaSCd & "),企業食材CD(" & M01KigyoSCd & ")『単価単位』" & FieldErr4)
            xErr = True
            If agErrCnt > 99 Then
                Exit Function
            End If
        End If
    End If
    
    '発注入数チェック
    If IsNumeric(M01HIrisu) = False Then
        Call apSetErrForArray("業者CD(" & M01GyosyaCd & "),業者食材CD(" & M01GyosyaSCd & "),企業食材CD(" & M01KigyoSCd & ")『発注入数』" & FieldErr2)
        xErr = True
        If agErrCnt > 99 Then
            Exit Function
        End If
    Else
        M01HIrisu = CCur(M01HIrisu) / 1000
        If M01HIrisu <= 0 Then
            Call apSetErrForArray("業者CD(" & M01GyosyaCd & "),業者食材CD(" & M01GyosyaSCd & "),企業食材CD(" & M01KigyoSCd & ")『発注入数』" & FieldErr3)
            xErr = True
            If agErrCnt > 99 Then
                Exit Function
            End If
        End If
    End If
    
    '発注単位チェック
    If IsNumeric(M01HTani) = False Then
        Call apSetErrForArray("業者CD(" & M01GyosyaCd & "),業者食材CD(" & M01GyosyaSCd & "),企業食材CD(" & M01KigyoSCd & ")『発注単位』" & FieldErr2)
        xErr = True
        If agErrCnt > 99 Then
            Exit Function
        End If
    Else
        M01HTani = CInt(M01HTani)
        If Not (cDaoGetData("M_単位", "単位CD", "単位CD=" & M01HTani, xStr)) Then
            Call apSetErrForArray("業者CD(" & M01GyosyaCd & "),業者食材CD(" & M01GyosyaSCd & "),企業食材CD(" & M01KigyoSCd & ")『発注単位』" & FieldErr4)
            xErr = True
            If agErrCnt > 99 Then
                Exit Function
            End If
        End If
    End If
    
    '消費税区分チェック
    If IsNumeric(M01SzeiKbn) = False Then
        Call apSetErrForArray("業者CD(" & M01GyosyaCd & "),業者食材CD(" & M01GyosyaSCd & "),企業食材CD(" & M01KigyoSCd & ")『消費税区分』" & FieldErr2)
        xErr = True
        If agErrCnt > 99 Then
            Exit Function
        End If
    Else
        M01SzeiKbn = CInt(M01SzeiKbn)
        If Not (M01SzeiKbn = 0 Or M01SzeiKbn = 1 Or M01SzeiKbn = 2) Then
            Call apSetErrForArray("業者CD(" & M01GyosyaCd & "),業者食材CD(" & M01GyosyaSCd & "),企業食材CD(" & M01KigyoSCd & ")『消費税区分』" & FieldErr3)
            xErr = True
            If agErrCnt > 99 Then
                Exit Function
            End If
        End If
    End If
    
    '発注区分チェック
    If IsNumeric(M01HacyuKbn) = False Then
        Call apSetErrForArray("業者CD(" & M01GyosyaCd & "),業者食材CD(" & M01GyosyaSCd & "),企業食材CD(" & M01KigyoSCd & ")『発注区分』" & FieldErr2)
        xErr = True
        If agErrCnt > 99 Then
            Exit Function
        End If
    Else
        M01HacyuKbn = CInt(M01HacyuKbn)
        If Not (M01HacyuKbn = 0 Or M01HacyuKbn = 1) Then
            Call apSetErrForArray("業者CD(" & M01GyosyaCd & "),業者食材CD(" & M01GyosyaSCd & "),企業食材CD(" & M01KigyoSCd & ")『発注区分』" & FieldErr3)
            xErr = True
            If agErrCnt > 99 Then
                Exit Function
            End If
        End If
    End If
    
    '物流区分チェック
    If IsNumeric(M01ButuryuKbn) = False Then
        Call apSetErrForArray("業者CD(" & M01GyosyaCd & "),業者食材CD(" & M01GyosyaSCd & "),企業食材CD(" & M01KigyoSCd & ")『物流区分』" & FieldErr2)
        xErr = True
        If agErrCnt > 99 Then
            Exit Function
        End If
    Else
        M01ButuryuKbn = CInt(M01ButuryuKbn)
        If Not (M01ButuryuKbn = 0 Or M01ButuryuKbn = 1 Or M01ButuryuKbn = 2) Then
            Call apSetErrForArray("業者CD(" & M01GyosyaCd & "),業者食材CD(" & M01GyosyaSCd & "),企業食材CD(" & M01KigyoSCd & ")『物流区分』" & FieldErr3)
            xErr = True
            If agErrCnt > 99 Then
                Exit Function
            End If
        End If
    End If
    
    '諸口区分チェック
    If IsNumeric(M01SyokutiKbn) = False Then
        Call apSetErrForArray("業者CD(" & M01GyosyaCd & "),業者食材CD(" & M01GyosyaSCd & "),企業食材CD(" & M01KigyoSCd & ")『諸口区分』" & FieldErr2)
        xErr = True
        If agErrCnt > 99 Then
            Exit Function
        End If
    Else
        M01SyokutiKbn = CInt(M01SyokutiKbn)
        If IsNumeric(M01GyosyaCd) And IsNumeric(M01KigyoCd) Then
            If cDaoGetData("M_業者企業食材", "諸口区分", "業者食材CD='" & M01GyosyaSCd & "' AND 企業CD = " & M01KigyoCd & " AND 業者CD = " & M01GyosyaCd, xStr) Then
                If xStr = "" Or IsNull(xStr) Then
                
                ElseIf CInt(xStr) <> CInt(M01SyokutiKbn) Then
                    Call apSetErrForArray("業者CD(" & M01GyosyaCd & "),業者食材CD(" & M01GyosyaSCd & "),企業食材CD(" & M01KigyoSCd & ")『諸口区分』" & FieldErr3)
                    xErr = True
                    If agErrCnt > 99 Then
                        Exit Function
                    End If
                Else
                    If Not (M01SyokutiKbn = 0 Or M01SyokutiKbn = 1) Then
                        Call apSetErrForArray("業者CD(" & M01GyosyaCd & "),業者食材CD(" & M01GyosyaSCd & "),企業食材CD(" & M01KigyoSCd & ")『諸口区分』" & FieldErr3)
                        xErr = True
                        If agErrCnt > 99 Then
                            Exit Function
                        End If
                    End If
                End If
'                If M01SyokutiKbn = 1 Then
'                    If cDaoGetData("M_業者企業食材", "諸口区分", "業者食材CD<>'" & M01GyosyaSCd & "' AND 企業CD = " & M01KigyoCd & " AND 業者CD = " & M01GyosyaCd & " AND 諸口区分=1 ", xStr) Then
'                        Call apSetErrForArray("業者CD(" & M01GyosyaCd & "),業者食材CD(" & M01GyosyaSCd & "),企業食材CD(" & M01KigyoSCd & ")『諸口区分』" & FieldErr3)
'                        xErr = True
'                        If agErrCnt > 99 Then
'                            Exit Function
'                        End If
'                    End If
'                End If
            End If
        End If
    End If

    '相場品区分チェック
    '既存では相場品区分チェックができていなかったようだがこのチェックを有効にしたことによる影響が見えないので現行の動きと合わせることを優先とし､コメントアウトしておく
    'If CInt(M01SyokutiKbn) = 0 Then
    '    If IsNumeric(M01SoubahinKbn) = False Then
    '        Call apSetErrForArray("業者CD(" & M01GyosyaCd & "),業者食材CD(" & M01GyosyaSCd & "),企業食材CD(" & M01KigyoSCd & ")『相場品区分』" & FieldErr2)
    '        xErr = True
    '        If agErrCnt > 99 Then
    '            Exit Function
    '        End If
    '    Else
    '        M01SoubahinKbn = CInt(M01SoubahinKbn)
    '        If Not (M01SoubahinKbn = 0 Or M01SoubahinKbn = 1 Or M01SoubahinKbn = 2) Then
    '            Call apSetErrForArray("業者CD(" & M01GyosyaCd & "),業者食材CD(" & M01GyosyaSCd & "),企業食材CD(" & M01KigyoSCd & ")『相場品区分』" & FieldErr3)
    '            xErr = True
    '            If agErrCnt > 99 Then
    '                Exit Function
    '            End If
    '        Else
    '            If xSoubaKyokaKbn = 0 And CInt(M01SoubahinKbn) = 2 And CInt(M01SyokutiKbn) <> 1 Then
    '                Call apSetErrForArray("業者CD(" & M01GyosyaCd & "),業者食材CD(" & M01GyosyaSCd & "),企業食材CD(" & M01KigyoSCd & ")『相場品区分』" & FieldErr3)
    '                xErr = True
    '                If agErrCnt > 99 Then
    '                    Exit Function
    '                End If
    '            End If
    '        End If
    '    End If
    'Else
        '諸口の場合は相場品区分=2を設定
    '   M01SoubahinKbn = 2
    'End If
    
    '消費税率区分チェック
    If IsNumeric(M01SzeiRateKbn) = False Then
        Call apSetErrForArray("業者CD(" & M01GyosyaCd & "),業者食材CD(" & M01GyosyaSCd & "),企業食材CD(" & M01KigyoSCd & ")『消費税率区分』" & FieldErr2)
        xErr = True
        If agErrCnt > 99 Then
            Exit Function
        End If
    Else
        M01SzeiRateKbn = CInt(M01SzeiRateKbn)
        If Not (M01SzeiRateKbn = 0 Or M01SzeiRateKbn = 1) Then
            Call apSetErrForArray("業者CD(" & M01GyosyaCd & "),業者食材CD(" & M01GyosyaSCd & "),企業食材CD(" & M01KigyoSCd & ")『消費税率区分』" & FieldErr3)
            xErr = True
            If agErrCnt > 99 Then
                Exit Function
            End If
        End If
    End If
    
    '戻り値(正常)設定
    If xErr = False Then
        afChkM01 = True
    End If

    Exit Function

Error_Handler:
    
    Call csPutLog("afChkM01", Err.Description, "Err_gnp010")
    Call apSetErrForArray("M01チェックエラー " & Err.Description)

End Function

Private Function afChkM02(Idx As Integer) As Boolean
'********************************************************************************
'*  関数名　　: Private Function afChkM02(Idx As Long) As Boolean
'*  版数　　　: 001
'*  機能概要　: 食材マスタ情報のチェック(M02)
'*  引数　　　: Idx:配列添え字
'*  戻り値　　: True:成功        false:失敗
'*  備考　　　:
'*  更新履歴　: 2002/11/26 Ver 001 版数を001とする  by 不老
'*  　　　　　: 2005/09/22 Ver 002 文字項目のSQL禁止文字チェック追加  by toho大森
'********************************************************************************
Dim xErr As Boolean
Dim xIdx As Long

On Error GoTo Error_Handler
    
    '初期化
    afChkM02 = False
    xErr = False
    
    '項目値取得
    M02GyosyaSNm = RTrim(MidBB(agstrDataStrAry(Idx), 4, 50))    '業者食材名称
    M02GyosyaSNmk = RTrim(MidBB(agstrDataStrAry(Idx), 54, 30))  '業者食材カナ名称
    M02Kikaku = RTrim(MidBB(agstrDataStrAry(Idx), 84, 20))      '規格名称
    M02KikakuNmk = RTrim(MidBB(agstrDataStrAry(Idx), 104, 20))  '規格カナ名称
    
    '業者食材名称チェック
    If Trim(M02GyosyaSNm) = "" Then
        Call apSetErrForArray("業者CD(" & M01GyosyaCd & "),業者食材CD(" & M01GyosyaSCd & "),企業食材CD(" & M01KigyoSCd & ")『業者食材名称』" & FieldErr5)
        xErr = True
        If agErrCnt > 99 Then
            Exit Function
        End If
    End If

    If StringChk2(M02GyosyaSNm) = False Then
        Call apSetErrForArray("業者CD(" & M01GyosyaCd & "),業者食材CD(" & M01GyosyaSCd & "),企業食材CD(" & M01KigyoSCd & ")『業者食材名称』" & FieldErr3)
        xErr = True
        If agErrCnt > 99 Then
            Exit Function
        End If
    End If

    '業者食材カナ名称チェック
    If Trim(M02GyosyaSNmk) = "" Then
        Call apSetErrForArray("業者CD(" & M01GyosyaCd & "),業者食材CD(" & M01GyosyaSCd & "),企業食材CD(" & M01KigyoSCd & ")『業者食材カナ名称』" & FieldErr5)
        xErr = True
        If agErrCnt > 99 Then
            Exit Function
        End If
    Else
        If StringChk2(M02GyosyaSNmk) = False Then
            Call apSetErrForArray("業者CD(" & M01GyosyaCd & "),業者食材CD(" & M01GyosyaSCd & "),企業食材CD(" & M01KigyoSCd & ")『業者食材カナ名称』" & FieldErr3)
            xErr = True
            If agErrCnt > 99 Then
                Exit Function
            End If
        End If
        M02GyosyaSNmk = StrConv(M02GyosyaSNmk, vbNarrow)
        For xIdx = 1 To Len(Trim(M02GyosyaSNmk))
            If Not (Asc(Mid(Trim(M02GyosyaSNmk), xIdx, 1)) >= 0 And Asc(Mid(Trim(M02GyosyaSNmk), xIdx, 1)) <= &HFF) Then
                Call apSetErrForArray("業者CD(" & M01GyosyaCd & "),業者食材CD(" & M01GyosyaSCd & "),企業食材CD(" & M01KigyoSCd & ")『業者食材カナ名称』" & FieldErr6)
                xErr = True
                If agErrCnt > 99 Then
                    Exit Function
                End If
            End If
        Next xIdx
    End If

    '規格名称チェックなし
    If StringChk2(M02Kikaku) = False Then
        Call apSetErrForArray("業者CD(" & M01GyosyaCd & "),業者食材CD(" & M01GyosyaSCd & "),企業食材CD(" & M01KigyoSCd & ")『規格名称』" & FieldErr3)
        xErr = True
        If agErrCnt > 99 Then
            Exit Function
        End If
    End If

    '規格カナ名称チェック
    If Trim(M02KikakuNmk) = "" Then
    Else
        If StringChk2(M02KikakuNmk) = False Then
            Call apSetErrForArray("業者CD(" & M01GyosyaCd & "),業者食材CD(" & M01GyosyaSCd & "),企業食材CD(" & M01KigyoSCd & ")『規格カナ名称』" & FieldErr3)
            xErr = True
            If agErrCnt > 99 Then
                Exit Function
            End If
        End If
        M02KikakuNmk = StrConv(M02KikakuNmk, vbNarrow)
        For xIdx = 1 To Len(Trim(M02KikakuNmk))
            If Not (Asc(Mid(Trim(M02KikakuNmk), xIdx, 1)) >= 0 And Asc(Mid(Trim(M02KikakuNmk), xIdx, 1)) <= &HFF) Then
                Call apSetErrForArray("業者CD(" & M01GyosyaCd & "),業者食材CD(" & M01GyosyaSCd & "),企業食材CD(" & M01KigyoSCd & ")『規格カナ名称』" & FieldErr6)
                xErr = True
                If agErrCnt > 99 Then
                    Exit Function
                End If
            End If
        Next xIdx
    End If
    
    '戻り値(正常)設定
    If xErr = False Then
        afChkM02 = True
    End If
    
    Exit Function

Error_Handler:
    
    Call csPutLog("afChkM02", Err.Description, "Err_gnp010")
    Call apSetErrForArray("M02チェックエラー " & Err.Description)

End Function

Private Function afChkM03(Idx As Integer) As Boolean
'********************************************************************************
'*  関数名　　: Private Function afChkM03(Idx As Long) As Boolean
'*  版数　　　: 001
'*  機能概要　: 食材マスタ情報のチェック(M03)
'*  引数　　　: Idx:配列添え字
'*  戻り値　　: True:成功        false:失敗
'*  備考　　　:
'*  更新履歴　: 2002/11/26 Ver 001 版数を001とする  by 不老
'*  　　　　　: 2005/08/26 Ver 002 配送パターン・店舗単価区分対応  by toho大森
'*  　　　　　: 2005/09/22 Ver 003 バグ対応  by toho大森
'*  　　　　　: 2005/09/22 Ver 004 文字項目のSQL禁止文字チェック追加  by toho大森
'********************************************************************************
Dim xErr As Boolean
Dim xIdx As Long
Dim xStr As String

On Error GoTo Error_Handler
    
    '初期化
    afChkM03 = False
    xErr = False

    '項目値取得
    M03KigyoSNm = RTrim(MidBB(agstrDataStrAry(Idx), 4, 50))     '企業食材名称
    M03KigyoSNmK = RTrim(MidBB(agstrDataStrAry(Idx), 54, 30))   '企業食材カナ名称
    M032From = MidBB(agstrDataStrAry(Idx), 84, 8)               '新二次店開始日
    M032SiireCd = MidBB(agstrDataStrAry(Idx), 92, 8)            '二次店仕入先CD
    M032NSiireCd = MidBB(agstrDataStrAry(Idx), 100, 8)          '二次店新仕入先CD
    M03Daibunrui = MidBB(agstrDataStrAry(Idx), 108, 4)          '大分類
    M03Chubunrui = MidBB(agstrDataStrAry(Idx), 112, 4)          '中分類

    M03TenKTanKbn = MidBB(agstrDataStrAry(Idx), 116, 1)         '店舗旧単価適用区分 → 追加
    M03TenSTanKbn = MidBB(agstrDataStrAry(Idx), 117, 1)         '店舗新単価適用区分 → 追加
    M03HaisoPtnCd = MidBB(agstrDataStrAry(Idx), 118, 4)         '配送パターンCD → 追加

    '企業食材名称チェック
    If Trim(M03KigyoSNm) = "" Then
        Call apSetErrForArray("業者CD(" & M01GyosyaCd & "),業者食材CD(" & M01GyosyaSCd & "),企業食材CD(" & M01KigyoSCd & ")『企業食材名称』" & FieldErr5)
        xErr = True
        If agErrCnt > 99 Then
            Exit Function
        End If
    End If

    If StringChk2(M03KigyoSNm) = False Then
        Call apSetErrForArray("業者CD(" & M01GyosyaCd & "),業者食材CD(" & M01GyosyaSCd & "),企業食材CD(" & M01KigyoSCd & ")『企業食材名称』" & FieldErr3)
        xErr = True
        If agErrCnt > 99 Then
            Exit Function
        End If
    End If
    
    '企業食材カナ名称チェック
    If Trim(M03KigyoSNmK) = "" Then
        Call apSetErrForArray("業者CD(" & M01GyosyaCd & "),業者食材CD(" & M01GyosyaSCd & "),企業食材CD(" & M01KigyoSCd & ")『規格カナ名称』" & FieldErr5)
        xErr = True
        If agErrCnt > 99 Then
            Exit Function
        End If
    Else
        If StringChk2(M03KigyoSNmK) = False Then
            Call apSetErrForArray("業者CD(" & M01GyosyaCd & "),業者食材CD(" & M01GyosyaSCd & "),企業食材CD(" & M01KigyoSCd & ")『規格カナ名称』" & FieldErr3)
            xErr = True
            If agErrCnt > 99 Then
                Exit Function
            End If
        End If
        M03KigyoSNmK = StrConv(M03KigyoSNmK, vbNarrow)
        For xIdx = 1 To Len(Trim(M03KigyoSNmK))
            If Not (Asc(Mid(Trim(M03KigyoSNmK), xIdx, 1)) >= 0 And Asc(Mid(Trim(M03KigyoSNmK), xIdx, 1)) <= &HFF) Then
                Call apSetErrForArray("業者CD(" & M01GyosyaCd & "),業者食材CD(" & M01GyosyaSCd & "),企業食材CD(" & M01KigyoSCd & ")『規格カナ名称』" & FieldErr6)
                xErr = True
                If agErrCnt > 99 Then
                    Exit Function
                End If
            End If
        Next xIdx
    End If
 
    '大分類CDチェック
    If IsNumeric(M03Daibunrui) = False Then
        Call apSetErrForArray("業者CD(" & M01GyosyaCd & "),業者食材CD(" & M01GyosyaSCd & "),企業食材CD(" & M01KigyoSCd & ")『大分類CD』" & FieldErr2)
        xErr = True
        If agErrCnt > 99 Then
            Exit Function
        End If
    Else
        M03Daibunrui = CInt(M03Daibunrui)
        If IsNumeric(M01KigyoCd) = True Then
            If Not (cDaoGetData("M_大分類", "大分類CD", "企業CD = " & M01KigyoCd & " AND 大分類CD = " & M03Daibunrui, xStr)) Then
                Call apSetErrForArray("業者CD(" & M01GyosyaCd & "),業者食材CD(" & M01GyosyaSCd & "),企業食材CD(" & M01KigyoSCd & ")『大分類CD』" & FieldErr4)
                xErr = True
                If agErrCnt > 99 Then
                    Exit Function
                End If
            End If
        End If
    End If
 
    '中分類CDチェック
    If IsNumeric(M03Chubunrui) = False Then
        Call apSetErrForArray("業者CD(" & M01GyosyaCd & "),業者食材CD(" & M01GyosyaSCd & "),企業食材CD(" & M01KigyoSCd & ")『中分類CD』" & FieldErr2)
        xErr = True
        If agErrCnt > 99 Then
            Exit Function
        End If
    Else
        M03Chubunrui = CInt(M03Chubunrui)
        If CLng(M03Chubunrui) > 0 And IsNumeric(M03Daibunrui) = True And IsNumeric(M01KigyoCd) = True Then
            If Not (cDaoGetData("M_中分類", "中分類CD", "企業CD = " & M01KigyoCd & " AND 大分類CD = " & M03Daibunrui & " AND 中分類CD = " & M03Chubunrui, xStr)) Then
                Call apSetErrForArray("業者CD(" & M01GyosyaCd & "),業者食材CD(" & M01GyosyaSCd & "),企業食材CD(" & M01KigyoSCd & ")『中分類CD』" & FieldErr4)
                xErr = True
                If agErrCnt > 99 Then
                    Exit Function
                End If
            End If
        End If
    End If

    '店舗旧単価適用区分 → 追加
    If Trim(M03TenKTanKbn) = "" Then
        M03TenKTanKbn = 2       '空白はOKとし、既定値2をセット
    Else
        If IsNumeric(M03TenKTanKbn) = False Then
            Call apSetErrForArray("業者CD(" & M01GyosyaCd & "),業者食材CD(" & M01GyosyaSCd & "),企業食材CD(" & M01KigyoSCd & ")『店舗旧単価適用区分』" & FieldErr2)
            xErr = True
            If agErrCnt > 99 Then
                Exit Function
            End If
        Else
            If M03TenKTanKbn <> 0 And M03TenKTanKbn <> 1 And M03TenKTanKbn <> 2 Then
                Call apSetErrForArray("業者CD(" & M01GyosyaCd & "),業者食材CD(" & M01GyosyaSCd & "),企業食材CD(" & M01KigyoSCd & ")『店舗旧単価適用区分』" & FieldErr3)
            End If
        End If
    End If

    '店舗新単価適用区分 → 追加
    If Trim(M03TenSTanKbn) = "" Then
        M03TenSTanKbn = 2        '空白はOKとし、既定値2をセット
    Else
        If IsNumeric(M03TenSTanKbn) = False Then
            Call apSetErrForArray("業者CD(" & M01GyosyaCd & "),業者食材CD(" & M01GyosyaSCd & "),企業食材CD(" & M01KigyoSCd & ")『店舗新単価適用区分』" & FieldErr2)
            xErr = True
            If agErrCnt > 99 Then
                Exit Function
            End If
        Else
            If M03TenSTanKbn <> 0 And M03TenSTanKbn <> 1 And M03TenSTanKbn <> 2 Then
                Call apSetErrForArray("業者CD(" & M01GyosyaCd & "),業者食材CD(" & M01GyosyaSCd & "),企業食材CD(" & M01KigyoSCd & ")『店舗新単価適用区分』" & FieldErr3)
            End If
        End If
    End If

    '配送パターンCD → 追加
    If Trim(M03HaisoPtnCd) = "" Then
        M03HaisoPtnCd = 0        '空白はOKとし、既定値0をセット
    Else
        If IsNumeric(M03HaisoPtnCd) = False Then
            Call apSetErrForArray("業者CD(" & M01GyosyaCd & "),業者食材CD(" & M01GyosyaSCd & "),企業食材CD(" & M01KigyoSCd & ")『配送パターンCD』" & FieldErr2)
            xErr = True
            If agErrCnt > 99 Then
                Exit Function
            End If
        Else
            If CLng(M03HaisoPtnCd) > 0 And IsNumeric(M01KigyoCd) = True And IsNumeric(M01GyosyaCd) = True Then
                If Not (cDaoGetData("M_仕入先配送ﾊﾟﾀｰﾝ", "配送ﾊﾟﾀｰﾝCD", "企業CD = " & M01KigyoCd & " AND 仕入先CD = " & M01GyosyaCd & " AND 配送ﾊﾟﾀｰﾝCD = " & M03HaisoPtnCd, xStr)) Then
                    Call apSetErrForArray("業者CD(" & M01GyosyaCd & "),業者食材CD(" & M01GyosyaSCd & "),企業食材CD(" & M01KigyoSCd & ")『配送パターンCD』" & FieldErr4)
                    xErr = True
                    If agErrCnt > 99 Then
                        Exit Function
                    End If
                End If
            End If
        End If
    End If
    
    '戻り値(正常)設定
    If xErr = False Then
        afChkM03 = True
    End If

    Exit Function

Error_Handler:
    
    Call csPutLog("afChkM03", Err.Description, "Err_gnp010")
    Call apSetErrForArray("M03チェックエラー " & Err.Description)

End Function

Private Function afChkM04(Idx As Integer) As Boolean
'********************************************************************************
'*  関数名　　: Private Function afChkM04(Idx As Long) As Boolean
'*  版数　　　: 001
'*  機能概要　: 食材マスタ情報のチェック(M04)
'*  引数　　　: Idx:配列添え字
'*  戻り値　　: True:成功        false:失敗
'*  備考　　　:
'*  更新履歴　: 2002/11/26 Ver 001 版数を001とする  by 不老
'********************************************************************************
Dim xErr As Boolean
Dim xIdx As Long
Dim xStr As String
Dim xTenpoCd As String      '店舗コード

On Error GoTo Error_Handler
    
    '初期化
    afChkM04 = False
    xErr = False

    '新仕入先開始日 項目値取得・チェック
    M04Shiirebi = Mid(agstrDataStrAry(Idx), 4, 8)
    M04Shiirebi = Left(M04Shiirebi, 4) & "/" & Mid(M04Shiirebi, 5, 2) & "/" & Right(M04Shiirebi, 2)
    If M04Shiirebi = "0000/00/00" Or M04Shiirebi = "9999/99/99" Then
        M04Shiirebi = Format(Now(), "yyyy/mm/dd")
    Else
        If IsDate(M04Shiirebi) = False Then
            Call apSetErrForArray("業者CD(" & M01GyosyaCd & "),業者食材CD(" & M01GyosyaSCd & "),企業食材CD(" & M01KigyoSCd & ")『新仕入先開始日』" & FieldErr3)
            xErr = True
            Exit Function
        End If
    End If
    
    '店舗コード 項目値取得・チェック
    For xIdx = 0 To 27
        ReDim Preserve M04TenpoCd(agATenpoCnt)
        xTenpoCd = "" & Trim(Mid(agstrDataStrAry(Idx), 12 + (xIdx * 4), 4))
        
        '店舗CD = NULL, "0000"は処理対象外
        If xTenpoCd <> "" And xTenpoCd <> "0000" Then
            If IsNumeric(xTenpoCd) = False Then
                Call apSetErrForArray("業者CD(" & M01GyosyaCd & "),業者食材CD(" & M01GyosyaSCd & "),企業食材CD(" & M01KigyoSCd & "),店舗CD(" & xTenpoCd & ")『店舗CD』" & FieldErr2)
                xErr = True
                If agErrCnt > 99 Then
                    Exit Function
                End If
            Else
                If Not (cDaoGetData("M_店舗", "店舗CD", "企業CD = " & M01KigyoCd & " AND 店舗CD = " & xTenpoCd, xStr)) Then
                    Call apSetErrForArray("業者CD(" & M01GyosyaCd & "),業者食材CD(" & M01GyosyaSCd & "),企業食材CD(" & M01KigyoSCd & "),店舗CD(" & xTenpoCd & ")『店舗CD』" & FieldErr4)
                    xErr = True
                    If agErrCnt > 99 Then
                        Exit Function
                    End If
                Else
                    M04TenpoCd(agATenpoCnt) = xTenpoCd
                    agATenpoCnt = agATenpoCnt + 1
                End If
            End If
        End If
    Next xIdx
    
    '戻り値(正常)設定
    If xErr = False Then
        afChkM04 = True
    End If

    Exit Function

Error_Handler:
    
    Call csPutLog("afChkM04", Err.Description, "Err_gnp010")
    Call apSetErrForArray("M04チェックエラー " & Err.Description)

End Function

Private Function afChkM05(Idx As Integer) As Boolean
'********************************************************************************
'*  関数名　　: Private Function afChkM05(Idx As Long) As Boolean
'*  版数　　　: 001
'*  機能概要　: 食材マスタ情報のチェック(M05)
'*  引数　　　: Idx:配列添え字
'*  戻り値　　: True:成功        false:失敗
'*  備考　　　:
'*  更新履歴　: 2023/04/18 Ver 001 版数を001とする  by 山下
'********************************************************************************
Dim xErr As Boolean
Dim xStr As String
Dim xTenpoCd As String      '店舗CD
Dim xTekiyoFrom As String   '適用開始日
Dim xTekiyoTo As String     '適用終了日
Dim xTankaFrom As String    '新単価開始日
Dim xHOBaika As String      '本部旧売価
Dim xHNBaika As String      '本部新売価
Dim xTOBaika As String      '店舗旧売価
Dim xTNBaika As String      '店舗新売価

On Error GoTo Error_Handler

    '初期化
    afChkM05 = False
    xErr = False
    
    xTenpoCd = Mid(agstrDataStrAry(Idx), 4, 4)            '店舗CD
    xTekiyoFrom = Mid(agstrDataStrAry(Idx), 8, 8)         '適用開始日
    xTekiyoFrom = Left(xTekiyoFrom, 4) & "/" & Mid(xTekiyoFrom, 5, 2) & "/" & Right(xTekiyoFrom, 2)
    xTekiyoTo = Mid(agstrDataStrAry(Idx), 16, 8)           '適用終了日
    If xTekiyoTo = "00000000" Then
        xTekiyoTo = "99999999"
    End If
    xTekiyoTo = Left(xTekiyoTo, 4) & "/" & Mid(xTekiyoTo, 5, 2) & "/" & Right(xTekiyoTo, 2)
    xTankaFrom = Mid(agstrDataStrAry(Idx), 24, 8)        '新単価開始日
    xTankaFrom = Left(xTankaFrom, 4) & "/" & Mid(xTankaFrom, 5, 2) & "/" & Right(xTankaFrom, 2)
    xHOBaika = Mid(agstrDataStrAry(Idx), 32, 9)          '本部旧売価
    xHNBaika = Mid(agstrDataStrAry(Idx), 41, 9)          '本部新売価
    xTOBaika = Mid(agstrDataStrAry(Idx), 50, 9)          '店舗旧売価
    xTNBaika = Mid(agstrDataStrAry(Idx), 59, 9)          '店舗新売価
    
    '店舗CD = NULL, "0000"は処理対象外
    If xTenpoCd <> "" And xTenpoCd <> "0000" Then
        If IsNumeric(xTenpoCd) = False Then
            Call apSetErrForArray("業者CD(" & M01GyosyaCd & "),業者食材CD(" & M01GyosyaSCd & "),企業食材CD(" & M01KigyoSCd & "),店舗CD(" & xTenpoCd & ")『店舗CD』" & FieldErr2)
            xErr = True
            If agErrCnt > 99 Then
                Exit Function
            End If
        Else
            If Not (cDaoGetData("M_店舗", "店舗CD", "企業CD = " & M01KigyoCd & " AND 店舗CD = " & xTenpoCd, xStr)) Then
                Call apSetErrForArray("業者CD(" & M01GyosyaCd & "),業者食材CD(" & M01GyosyaSCd & "),企業食材CD(" & M01KigyoSCd & "),店舗CD(" & xTenpoCd & ")『店舗CD』" & FieldErr4)
                xErr = True
                If agErrCnt > 99 Then
                    Exit Function
                End If
            End If
        End If
    End If
    
    '適用開始日チェック
    If xTekiyoFrom <> "9999/99/99" Then
        If IsDate(xTekiyoFrom) = False Then
            Call apSetErrForArray("業者CD(" & M01GyosyaCd & "),業者食材CD(" & M01GyosyaSCd & "),企業食材CD(" & M01KigyoSCd & ")『適用開始日』" & FieldErr3)
            xErr = True
            If agErrCnt > 99 Then
                Exit Function
            End If
        End If
    End If
    
    '適用終了日チェック
    If xTekiyoTo <> "9999/99/99" Then
        If IsDate(xTekiyoTo) = False Then
            Call apSetErrForArray("業者CD(" & M01GyosyaCd & "),業者食材CD(" & M01GyosyaSCd & "),企業食材CD(" & M01KigyoSCd & ")『適用終了日』" & FieldErr3)
            xErr = True
            If agErrCnt > 99 Then
                Exit Function
            End If
        End If
    End If
    If xTekiyoFrom > xTekiyoTo Then
        Call apSetErrForArray("業者CD(" & M01GyosyaCd & "),業者食材CD(" & M01GyosyaSCd & "),企業食材CD(" & M01KigyoSCd & ")『適用開始日＞終了日』" & FieldErr3)
        xErr = True
        If agErrCnt > 99 Then
            Exit Function
        End If
    End If
    
    '新単価開始日チェック
    If xTankaFrom <> "9999/99/99" And xTankaFrom <> "0000/00/00" Then
        If IsDate(xTankaFrom) = False Then
            Call apSetErrForArray("業者CD(" & M01GyosyaCd & "),業者食材CD(" & M01GyosyaSCd & "),企業食材CD(" & M01KigyoSCd & ")『新単価開始日』" & FieldErr3)
            xErr = True
            If agErrCnt > 99 Then
                Exit Function
            End If
        End If
    End If
    
    '本部旧売価チェック
    If IsNumeric(xHOBaika) = False Then
        Call apSetErrForArray("業者CD(" & M01GyosyaCd & "),業者食材CD(" & M01GyosyaSCd & "),企業食材CD(" & M01KigyoSCd & ")『本部旧売価』" & FieldErr2)
        xErr = True
        If agErrCnt > 99 Then
            Exit Function
        End If
    Else
        xHOBaika = CCur(xHOBaika) / 100
        Mid(agstrDataStrAry(Idx), 32, 9) = Format(xHOBaika, "000000000")
    End If
    
    '本部新売価チェック
    If IsNumeric(xHNBaika) = False Then
        Call apSetErrForArray("業者CD(" & M01GyosyaCd & "),業者食材CD(" & M01GyosyaSCd & "),企業食材CD(" & M01KigyoSCd & ")『本部新売価』" & FieldErr2)
        xErr = True
        If agErrCnt > 99 Then
            Exit Function
        End If
    Else
        xHNBaika = CCur(xHNBaika) / 100
        Mid(agstrDataStrAry(Idx), 41, 9) = Format(xHNBaika, "000000000")
    End If
    
    '店舗旧売価チェック
    If IsNumeric(xTOBaika) = False Then
        Call apSetErrForArray("業者CD(" & M01GyosyaCd & "),業者食材CD(" & M01GyosyaSCd & "),企業食材CD(" & M01KigyoSCd & ")『店舗旧売価』" & FieldErr2)
        xErr = True
        If agErrCnt > 99 Then
            Exit Function
        End If
    Else
        xTOBaika = CCur(xTOBaika) / 100
        Mid(agstrDataStrAry(Idx), 50, 9) = Format(xTOBaika, "000000000")
    End If
    
    '店舗新売価チェック
    If IsNumeric(xTNBaika) = False Then
        Call apSetErrForArray("業者CD(" & M01GyosyaCd & "),業者食材CD(" & M01GyosyaSCd & "),企業食材CD(" & M01KigyoSCd & ")『店舗新売価』" & FieldErr2)
        xErr = True
        If agErrCnt > 99 Then
            Exit Function
        End If
    Else
        xTNBaika = CCur(xTNBaika) / 100
        Mid(agstrDataStrAry(Idx), 59, 9) = Format(xTNBaika, "000000000")
    End If
    
    'M05を配列に格納
    ReDim Preserve agstrM05DataStrAry(agM05Cnt)
    agstrM05DataStrAry(agM05Cnt) = agstrDataStrAry(Idx)
    agM05Cnt = agM05Cnt + 1
    
    '戻り値(正常)設定
    If xErr = False Then
        afChkM05 = True
    End If
    
    Exit Function
    
Error_Handler:
    
    Call csPutLog("afChkM05", Err.Description, "Err_gnp010")
    Call apSetErrForArray("M05チェックエラー " & Err.Description)

End Function

Private Function afChkM06(Idx As Integer) As Boolean
'********************************************************************************
'*  関数名　　: Private Function afChkM06(Idx As Long) As Boolean
'*  機能概要　: 食材マスタ情報のチェック(M06)
'*  引数　　　: Idx:配列添え字
'*  戻り値　　: True:成功        false:失敗
'*  備考　　　:
'*  更新履歴　: Rev 23.12.12 V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263）新規作成 by 森口
'********************************************************************************
Dim xErr As Boolean
Dim xIdx As Long
Dim xStr As String
Dim xChouaisakiCd As String '帳合先CD
Dim xTenpoCd As String      '店舗コード
Dim xDataStrAry() As String

On Error GoTo Error_Handler
    
    '初期化
    afChkM06 = False
    xErr = False
    
    '帳合先業者CD チェック
    xChouaisakiCd = Mid(agstrDataStrAry(Idx), 4, 8)
    If IsNumeric(xChouaisakiCd) = False Then
        Call apSetErrForArray("業者CD(" & M01GyosyaCd & "),業者食材CD(" & M01GyosyaSCd & "),企業食材CD(" & M01KigyoSCd & "),帳合先業者CD(" & xChouaisakiCd & ")『帳合先業者CD』" & FieldErr2)
        xErr = True
        If agErrCnt > 99 Then
            Exit Function
        End If
    Else
        If Not (cDaoGetData("M_仕入先", "仕入先CD", "仕入先CD = " & xChouaisakiCd, xStr)) Then
            Call apSetErrForArray("業者CD(" & M01GyosyaCd & "),業者食材CD(" & M01GyosyaSCd & "),企業食材CD(" & M01KigyoSCd & "),帳合先業者CD(" & xChouaisakiCd & ")『帳合先業者CD』" & FieldErr4)
            xErr = True
            If agErrCnt > 99 Then
                Exit Function
            End If
        End If
    End If
    
    '店舗コード 項目値取得・チェック
    For xIdx = 0 To 27
        xTenpoCd = "" & Trim(Mid(agstrDataStrAry(Idx), 12 + (xIdx * 4), 4))
        
        '店舗CD = NULL, "0000"は処理対象外
        If xTenpoCd <> "" And xTenpoCd <> "0000" Then
            If IsNumeric(xTenpoCd) = False Then
                Call apSetErrForArray("業者CD(" & M01GyosyaCd & "),業者食材CD(" & M01GyosyaSCd & "),企業食材CD(" & M01KigyoSCd & "),店舗CD(" & xTenpoCd & ")『店舗CD』" & FieldErr2)
                xErr = True
                If agErrCnt > 99 Then
                    Exit Function
                End If
            Else
                If Not (cDaoGetData("M_店舗", "店舗CD", "企業CD = " & M01KigyoCd & " AND 店舗CD = " & xTenpoCd, xStr)) Then
                    Call apSetErrForArray("業者CD(" & M01GyosyaCd & "),業者食材CD(" & M01GyosyaSCd & "),企業食材CD(" & M01KigyoSCd & "),店舗CD(" & xTenpoCd & ")『店舗CD』" & FieldErr4)
                    xErr = True
                    If agErrCnt > 99 Then
                        Exit Function
                    End If
                Else
                    If xErr = False Then
                        ReDim Preserve agstrM06DataStrAry(1, agM06TenpoCnt)
                        agstrM06DataStrAry(0, agM06TenpoCnt) = xChouaisakiCd
                        agstrM06DataStrAry(1, agM06TenpoCnt) = xTenpoCd
                        agM06TenpoCnt = agM06TenpoCnt + 1
                    End If
                End If
            End If
        End If
    Next xIdx

    '戻り値(正常)設定
    If xErr = False Then
        afChkM06 = True
    End If

    Exit Function

Error_Handler:
    
    Call csPutLog("afChkM06", Err.Description, "Err_gnp010")
    Call apSetErrForArray("M06チェックエラー " & Err.Description)

End Function

Private Function afData() As Boolean
'********************************************************************************
'*  関数名　　: Private Function afData() As Boolean
'*  版数　　　: 001
'*  機能概要　: データ更新/追加
'*  引数　　　:
'*  戻り値　　:
'*  備考　　　:
'*  更新履歴　: 2002/11/27 Ver 001 版数を001とする  by 不老
'*  　　　　　: 2023/04/20 Ver 002 業者企業食材_店舗毎マスタ登録更新処理追加
'*            : Rev 23.12.12 V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263）・ﾄｰﾎｰ食材店舗帳合先関連マスタ/ﾄｰﾎｰﾘﾍﾞｰﾄ食材マスタ登録更新処理追加 by 森口
'********************************************************************************
Dim xIdx As Long
Dim xTbl() As String
Dim xRet As Integer
Dim xM05Idx As Long
Dim xM06Idx As Long

On Error GoTo Error_Handler

    '初期化
    afData = False

    'トランザクション開始
    adoConn.BeginTrans
    
    '業者食材マスタ登録更新
    xRet = afGyosyaSyokuzai
   
    '企業食材マスタ登録更新
    xRet = afKigyoSyokuzai
   
    '店舗コード配列(M04)分繰り返し
    For xIdx = 0 To agATenpoCnt - 1
        
        '店舗仕入先選択マスタ存在チェック
        '　有：食材店舗単価マスタチェック
        '　無：店舗仕入先選択マスタ登録→食材店舗単価マスタチェック
        agTenpoCd = CInt(M04TenpoCd(xIdx))
        agShiirebi = M04Shiirebi
        dbSQL = "SELECT 企業CD " & _
                "FROM M_店舗仕入先選択 " & _
                "WHERE 企業CD = " & M01KigyoCd & " AND 店舗CD = " & agTenpoCd & " AND 仕入先CD = " & M01GyosyaCd
        xRet = cDaoSel2Mem(dbSQL, xTbl())
        Select Case xRet
            Case SQL_SUCCESS
                xRet = afChkSyokuzaiTenpoTanka
            Case SQL_DATA_NONE
                dbSQL = "Insert Into M_店舗仕入先選択 "
                dbSQL = dbSQL & "(企業CD, 店舗CD, 仕入先CD, "
                dbSQL = dbSQL & "優先順位, OB表改ﾍﾟｰｼﾞ有無, OB表出力有無, 自動検品区分, "
                dbSQL = dbSQL & "ﾕｰｻﾞID, 更新日付) "
                dbSQL = dbSQL & "Values("
                dbSQL = dbSQL & M01KigyoCd & "," & agTenpoCd & "," & M01GyosyaCd & ","
                dbSQL = dbSQL & "99,0,0,0,"
                dbSQL = dbSQL & "'GNP010','" & Format(Now, "yyyy/mm/dd hh:mm:ss") & "')"
                adoConn.Execute dbSQL
                xRet = afChkSyokuzaiTenpoTanka
            Case SQL_NG
                adoConn.RollbackTrans
                Call asErrorSet(dbErrDescription & "(" & agstrFileNm & ")")
                Exit Function
        End Select
    Next xIdx
    
    'データ配列(M05)分繰り返し
    For xM05Idx = 0 To agM05Cnt - 1
    
        M05TenpoCd = Mid(agstrM05DataStrAry(xM05Idx), 4, 4)            '店舗CD
        M05TekiyoFrom = Mid(agstrM05DataStrAry(xM05Idx), 8, 8)         '適用開始日
        M05TekiyoFrom = Left(M05TekiyoFrom, 4) & "/" & Mid(M05TekiyoFrom, 5, 2) & "/" & Right(M05TekiyoFrom, 2)
        M05TekiyoTo = Mid(agstrM05DataStrAry(xM05Idx), 16, 8)          '適用終了日
        If M05TekiyoTo = "00000000" Then
            M05TekiyoTo = "99999999"
        End If
        M05TekiyoTo = Left(M05TekiyoTo, 4) & "/" & Mid(M05TekiyoTo, 5, 2) & "/" & Right(M05TekiyoTo, 2)
        M05TankaFrom = Mid(agstrM05DataStrAry(xM05Idx), 24, 8)        '新単価開始日
        M05TankaFrom = Left(M05TankaFrom, 4) & "/" & Mid(M05TankaFrom, 5, 2) & "/" & Right(M05TankaFrom, 2)
        M05HOBaika = Mid(agstrM05DataStrAry(xM05Idx), 32, 9)          '本部旧売価
        M05HNBaika = Mid(agstrM05DataStrAry(xM05Idx), 41, 9)          '本部新売価
        M05TOBaika = Mid(agstrM05DataStrAry(xM05Idx), 50, 9)          '店舗旧売価
        M05TNBaika = Mid(agstrM05DataStrAry(xM05Idx), 59, 9)          '店舗新売価
        
        '業者企業食材_店舗毎マスタ登録更新
        xRet = afGyosyaSyokuzaiTenpo
    
    Next xM05Idx
    
    '店舗コード配列(M06)分繰り返し
    For xM06Idx = 0 To agM06TenpoCnt - 1
    
        M06ChouaisakiCd = agstrM06DataStrAry(0, xM06Idx)        '帳合先CD
        M06TenpoCd = agstrM06DataStrAry(1, xM06Idx)             '店舗CD
        
        ReDim Preserve agM06TenpoCd(xM06Idx)
        agM06TenpoCd(xM06Idx) = M06TenpoCd
        
        'ﾄｰﾎｰ食材店舗帳合先関連マスタ登録更新
        xRet = afTohoSyokuzaiTenpoChouaisaki
    
    Next xM06Idx
    
    'ﾄｰﾎｰ食材店舗帳合先関連マスタ削除更新
    xRet = afUpdateTohoSyokuzaiTenpoChouaisaki
    
    'ﾄｰﾎｰﾘﾍﾞｰﾄ食材マスタ登録
    If M01GyosyaSCd = C_REBATE_8899999 Or M01GyosyaSCd = C_REBATE_2289999 Then
        xRet = afTohoRebateSyokuzai
    End If
    
    'コミット
    adoConn.CommitTrans
    
    '戻り値(正常)設定
    afData = True
    
Exit Function

Error_Handler:
    
    'エラー
    dbErrNumber = Err.Number
    dbErrDescription = Replace(Err.Description, "'", "")
    Call csPutLog("afData", dbErrDescription, "Err_gnp010")
    'ロールバック
    adoConn.RollbackTrans
    On Error GoTo 0
    Call asErrorSet(dbErrDescription & "(" & agstrFileNm & ")")

End Function

Private Function afGyosyaSyokuzai() As Boolean
'********************************************************************************
'*  関数名　　: Private Function afGyosyaSyokuzai() As Boolean
'*  版数　　　: 001
'*  機能概要　: 業者企業食材マスタ登録更新
'*  引数　　　:
'*  戻り値　　:
'*  備考　　　:
'*  更新履歴　: 2002/11/27 Ver 001 版数を001とする  by 不老
'*  　　　　　: 2005/08/26 Ver 002 配送パターン・店舗単価区分対応  by toho大森
'*  　　　　　: 2005/09/22 Ver 003 確認後は配送ﾊﾟﾀｰﾝCDを更新しない  by toho大森
'*            : Rev 19.5.31 No.18_015 軽減税率対応(s-57) - ④トーホー連携機能 by 松尾み
'*            : 2023/04/21 Ver 004 M_FTP企業管理_新.企業CDの場合更新処理 by 山下
'*            : Rev 23.12.12 V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263）・伝票明細入力対象区分の登録更新処理 by 森口
'********************************************************************************
Dim xTbl() As String
Dim xRet As Integer
Dim xToriSYMD As String
Dim xInsYMD As String
Dim xUpdYMD As String
Dim xHenko As Boolean
Dim xUnchin As Boolean

    '初期化
    afGyosyaSyokuzai = False
    If M01ToriFrom = "9999/99/99" Then '取扱開始日
        xToriSYMD = Format(Now(), "yyyy/mm/dd")
    Else
        xToriSYMD = M01ToriFrom
    End If
    
    '運賃食材チェック
    If M01GyosyaSCd = C_UNCHIN_8800001 Or M01GyosyaSCd = C_UNCHIN_8800002 Or M01GyosyaSCd = C_UNCHIN_8888888 Then
        xUnchin = True
    End If

    '業者企業食材マスタ存在チェック
    '　有：業者企業食材マスタ更新
    '　無：業者企業食材マスタ登録
    dbSQL = "SELECT 食材ID, 登録日付, 修正日付, 規格, 規格ｶﾅ名称, 取扱開始日, 取扱終了日, "
    dbSQL = dbSQL & " 業者新単価開始日, 業者本部旧売価, 業者本部新売価, 業者店舗旧売価, 業者店舗新売価, "
    dbSQL = dbSQL & " 業者単価単位, 業者発注入数, 業者発注単位, 業者消費税区分, 業者発注区分, 業者物流区分, 業者相場品区分, "
    '業者店舗単価適用区分新旧・配送パターンCD → 追加
    dbSQL = dbSQL & " 業者店舗旧単価適用区分, 業者店舗新単価適用区分, 配送ﾊﾟﾀｰﾝCD "
    dbSQL = dbSQL & " , 登録日付 "  '確認後は配送ﾊﾟﾀｰﾝCDをロックするので取得
    dbSQL = dbSQL & " FROM M_業者企業食材 "
    dbSQL = dbSQL & " WHERE 業者CD = " & M01GyosyaCd & " AND 企業CD = " & M01KigyoCd & " AND 企業食材CD = '" & M01KigyoSCd & "'"

    xRet = cDaoSel2Mem(dbSQL, xTbl())
    Select Case xRet
    Case SQL_SUCCESS
        'M_業者企業食材.登録日付・更新日付取得
        xInsYMD = "" & xTbl(1, 0)
        xUpdYMD = "" & xTbl(2, 0)
        
        '業者＊＊と企業情報、規格、取扱日付の変更有無チェック
        xHenko = True
        If M02Kikaku = xTbl(3, 0) And M02KikakuNmk = xTbl(4, 0) And xToriSYMD = xTbl(5, 0) And M01ToriTo = xTbl(6, 0) Then
            If M01TankaFrom = xTbl(7, 0) And M01HOBaika = xTbl(8, 0) And M01HNBaika = xTbl(9, 0) And M01TOBaika = xTbl(10, 0) And M01TNBaika = xTbl(11, 0) Then
                If M01TTani = xTbl(12, 0) And M01HIrisu = xTbl(13, 0) And M01HTani = xTbl(14, 0) And M01SzeiKbn = xTbl(15, 0) And M01HacyuKbn = xTbl(16, 0) And M01ButuryuKbn = xTbl(17, 0) And M01SoubahinKbn = xTbl(18, 0) Then
                    '業者店舗単価適用区分新旧・配送パターンCD → 追加
                    If M03TenKTanKbn = xTbl(19, 0) And M03TenSTanKbn = xTbl(20, 0) And M03HaisoPtnCd = xTbl(21, 0) Then
                        xHenko = False
                    End If
                End If
            End If
        End If
        
        dbSQL = "UPDATE M_業者企業食材 "
        dbSQL = dbSQL & " SET "
        If xInsYMD = "" And xUpdYMD = "" Then
            dbSQL = dbSQL & " 業者食材CD = '" & M01GyosyaSCd & "',"
            dbSQL = dbSQL & " 業者食材名称 = '" & M02GyosyaSNm & "',"
            dbSQL = dbSQL & " 業者食材ｶﾅ名称 = '" & M02GyosyaSNmk & "',"
            dbSQL = dbSQL & " 業者取扱開始日 = '" & xToriSYMD & "',"
            dbSQL = dbSQL & " 業者取扱終了日 = '" & M01ToriTo & "',"
        End If
        dbSQL = dbSQL & " 企業食材名称 = '" & M03KigyoSNm & "',"
        dbSQL = dbSQL & " 企業食材ｶﾅ名称 = '" & M03KigyoSNmK & "',"
        dbSQL = dbSQL & " 規格 = '" & M02Kikaku & "',"
        dbSQL = dbSQL & " 規格ｶﾅ名称 = '" & M02KikakuNmk & "',"
        dbSQL = dbSQL & " 取扱開始日 = '" & xToriSYMD & "',"
        dbSQL = dbSQL & " 取扱終了日 = '" & M01ToriTo & "',"
        'M_FTP企業管理_新.企業CDの場合更新処理
        If agNewKigyoCd <> "" Or (xInsYMD = "" And xUpdYMD = "") Then
            dbSQL = dbSQL & " 業者新単価開始日 = '" & M01TankaFrom & "',"
            dbSQL = dbSQL & " 業者本部旧売価 = " & M01HOBaika & ","
            dbSQL = dbSQL & " 業者本部新売価 = " & M01HNBaika & ","
            dbSQL = dbSQL & " 業者店舗旧売価 = " & M01TOBaika & ","
            dbSQL = dbSQL & " 業者店舗新売価 = " & M01TNBaika & ","
            '業者店舗単価適用区分新旧 → 追加
            dbSQL = dbSQL & " 業者店舗旧単価適用区分 = " & M03TenKTanKbn & ","  '追加
            dbSQL = dbSQL & " 業者店舗新単価適用区分 = " & M03TenSTanKbn & ","  '追加
        End If
        dbSQL = dbSQL & " 新単価開始日 = '" & M01TankaFrom & "',"
        dbSQL = dbSQL & " 本部旧売価 = " & M01HOBaika & ","
        dbSQL = dbSQL & " 本部新売価 = " & M01HNBaika & ","
        dbSQL = dbSQL & " 店舗旧売価 = " & M01TOBaika & ","
        dbSQL = dbSQL & " 店舗新売価 = " & M01TNBaika & ","
        '店舗単価適用区分新旧 → 追加
        dbSQL = dbSQL & " 店舗旧単価適用区分 = " & M03TenKTanKbn & ","          '追加
        dbSQL = dbSQL & " 店舗新単価適用区分 = " & M03TenSTanKbn & ","          '追加
        dbSQL = dbSQL & " 単価単位 = " & M01TTani & ","
        dbSQL = dbSQL & " 発注入数 = " & M01HIrisu & ","
        dbSQL = dbSQL & " 発注単位 = " & M01HTani & ","
        dbSQL = dbSQL & " 消費税区分 = " & M01SzeiKbn & ","
        dbSQL = dbSQL & " 発注区分 = " & M01HacyuKbn & ","
        dbSQL = dbSQL & " 物流区分 = " & M01ButuryuKbn & ","
        dbSQL = dbSQL & " 相場品区分 = " & M01SoubahinKbn & ","
        '配送パターンCD → 追加
        If xTbl(21, 0) <> "" Then       '登録日付がNOT NULLの場合、確認済みなので更新しない
            dbSQL = dbSQL & " 配送ﾊﾟﾀｰﾝCD = " & M03HaisoPtnCd & ","                '追加
        End If
        dbSQL = dbSQL & " 新二次店開始日 = '9999/99/99',"
        dbSQL = dbSQL & " 二次店仕入先CD = 0,"
        dbSQL = dbSQL & " 新二次店仕入先CD = 0,"
        If xInsYMD = "" And xUpdYMD = "" Then
            dbSQL = dbSQL & " 業者単価単位 = " & M01TTani & ","
            dbSQL = dbSQL & " 業者発注入数 = " & M01HIrisu & ","
            dbSQL = dbSQL & " 業者発注単位 = " & M01HTani & ","
            dbSQL = dbSQL & " 業者消費税区分 = " & M01SzeiKbn & ","
            dbSQL = dbSQL & " 業者発注区分 = " & M01HacyuKbn & ","
            dbSQL = dbSQL & " 業者物流区分 = " & M01ButuryuKbn & ","
            dbSQL = dbSQL & " 業者相場品区分 = " & M01SoubahinKbn & ","
        End If
        dbSQL = dbSQL & " 企業反映ﾕｰｻﾞID = 'GNP010',"
        dbSQL = dbSQL & " 企業反映日付 = '" & Format(Now, "yyyy/mm/dd hh:mm:ss") & "',"
        If xHenko = True Then       '業者＊＊と企業情報、規格、取扱日付に変更がある場合
            dbSQL = dbSQL & " 企業更新ﾌﾗｸﾞ= 1,"
        End If
        dbSQL = dbSQL & " SESSIONID = '',"
        dbSQL = dbSQL & " 新規作成日時 = '',"
        If xUnchin = True Then      '運賃食材の場合
            dbSQL = dbSQL & " 伝票明細入力対象区分 = '1',"
        End If
        dbSQL = dbSQL & " 消費税率区分 = " & M01SzeiRateKbn
        dbSQL = dbSQL & " WHERE 業者CD = " & M01GyosyaCd & " AND 企業CD = " & M01KigyoCd & " AND 企業食材CD = '" & M01KigyoSCd & "'"
        adoConn.Execute dbSQL
        agGyosyaSID = xTbl(0, 0)    'M_業者企業食材.食材ID取得
        agUpdCnt = agUpdCnt + 1     '更新件数カウント
    Case SQL_DATA_NONE
        dbSQL = "Insert Into M_業者企業食材 "
        dbSQL = dbSQL & "(業者CD, 業者食材CD, 企業CD, 企業食材CD, "
        dbSQL = dbSQL & "業者食材名称, 業者食材ｶﾅ名称, 企業食材名称, 企業食材ｶﾅ名称, 規格, 規格ｶﾅ名称, 大分類CD, 中分類CD, "
        dbSQL = dbSQL & " 業者取扱開始日, 業者取扱終了日, 取扱開始日, 取扱終了日, 業者新単価開始日, 業者本部旧売価, 業者本部新売価, 業者店舗旧売価, 業者店舗新売価, "
        dbSQL = dbSQL & "業者前回新単価開始日, 業者前回本部旧売価, 業者前回本部新売価, 業者前回店舗旧売価, 業者前回店舗新売価, "
        dbSQL = dbSQL & "新単価開始日, 本部旧売価, 本部新売価, 店舗旧売価, 店舗新売価, "
        dbSQL = dbSQL & "前回新単価開始日, 前回本部旧売価, 前回本部新売価, 前回店舗旧売価, 前回店舗新売価, "
        dbSQL = dbSQL & "単価単位, 発注入数, 発注単位, 消費税区分, 発注区分, 物流区分, 相場品区分, 新二次店開始日, 二次店仕入先CD, 新二次店仕入先CD, "
        dbSQL = dbSQL & "業者単価単位, 業者発注入数, 業者発注単位, 業者消費税区分, 業者発注区分, 業者物流区分, 業者相場品区分, 業者新二次店開始日, 業者二次店仕入先CD, 業者新二次店仕入先CD, "
        '業者店舗単価適用区分新旧・店舗単価適用区分新旧・配送パターンCD → 追加
        dbSQL = dbSQL & "業者店舗旧単価適用区分, 業者店舗新単価適用区分, 店舗旧単価適用区分, 店舗新単価適用区分, 配送ﾊﾟﾀｰﾝCD, "
        dbSQL = dbSQL & "諸口区分, 登録ﾕｰｻﾞID, 登録日付, 修正ﾕｰｻﾞID, 修正日付, "
        dbSQL = dbSQL & "企業反映ﾕｰｻﾞID, 企業反映日付, 企業更新ﾌﾗｸﾞ, SESSIONID, 新規作成日時, "
        If xUnchin = True Then      '運賃食材の場合
            dbSQL = dbSQL & "伝票明細入力対象区分, "
        End If
        dbSQL = dbSQL & "消費税率区分) "
        dbSQL = dbSQL & "Values("
        dbSQL = dbSQL & M01GyosyaCd & ",'" & M01GyosyaSCd & "'," & M01KigyoCd & ",'" & M01KigyoSCd & "',"
        dbSQL = dbSQL & "'" & M02GyosyaSNm & "','" & M02GyosyaSNmk & "','" & M03KigyoSNm & "','" & M03KigyoSNmK & "','" & M02Kikaku & "','" & M02KikakuNmk & "'," & M03Daibunrui & "," & M03Chubunrui & ","
        dbSQL = dbSQL & "'" & xToriSYMD & "','" & M01ToriTo & "','" & xToriSYMD & "','" & M01ToriTo & "','" & M01TankaFrom & "'," & M01HOBaika & "," & M01HNBaika & "," & M01TOBaika & "," & M01TNBaika & ","
        dbSQL = dbSQL & "'',0,0,0,0,"
        dbSQL = dbSQL & "'" & M01TankaFrom & "'," & M01HOBaika & "," & M01HNBaika & "," & M01TOBaika & "," & M01TNBaika & ","
        dbSQL = dbSQL & "'',0,0,0,0,"
        dbSQL = dbSQL & M01TTani & "," & M01HIrisu & "," & M01HTani & "," & M01SzeiKbn & "," & M01HacyuKbn & "," & M01ButuryuKbn & "," & M01SoubahinKbn & ",'9999/99/99',0,0,"
        dbSQL = dbSQL & M01TTani & "," & M01HIrisu & "," & M01HTani & "," & M01SzeiKbn & "," & M01HacyuKbn & "," & M01ButuryuKbn & "," & M01SoubahinKbn & ",'9999/99/99',0,0,"
        '業者店舗単価適用区分新旧・店舗単価適用区分新旧・配送パターンCD → 追加
        dbSQL = dbSQL & M03TenKTanKbn & "," & M03TenSTanKbn & "," & M03TenKTanKbn & "," & M03TenSTanKbn & "," & M03HaisoPtnCd & ","
        dbSQL = dbSQL & M01SyokutiKbn & ",null,null,null,null,'GNP010','" & Format(Now, "yyyy/mm/dd hh:mm:ss") & "','1','','',"
        If xUnchin = True Then      '運賃食材の場合
            dbSQL = dbSQL & "'1', "
        End If
        dbSQL = dbSQL & M01SzeiRateKbn & ")"
        adoConn.Execute dbSQL
        
        'M_業者企業食材.食材ID取得
        dbSQL = "SELECT 食材ID " & _
                "FROM M_業者企業食材 " & _
                "WHERE 業者CD = " & M01GyosyaCd & " AND 企業CD = " & M01KigyoCd & " AND 企業食材CD = '" & M01KigyoSCd & "'"
        xRet = cDaoSel2Mem(dbSQL, xTbl())
        Select Case xRet
            Case SQL_SUCCESS
                agGyosyaSID = xTbl(0, 0)
            Case SQL_DATA_NONE
                Call apSetErrForArray("業者CD(" & M01GyosyaCd & "),業者食材CD(" & M01GyosyaSCd & "),企業食材CD(" & M01KigyoSCd & ")『食材ID』" & FieldErr4)
                adoConn.RollbackTrans
                Exit Function
            Case SQL_NG
                adoConn.RollbackTrans
                Call asErrorSet(dbErrDescription & "(" & agstrFileNm & ")")
                Exit Function
        End Select
        agInsCnt = agInsCnt + 1 '追加件数カウント
    Case SQL_NG
        Call asErrorSet(dbErrDescription & "(" & agstrFileNm & ")")
        Call csPutLog("afGyosyaSyokuzai", dbErrDescription, "Err_gnp010")
        Exit Function
    End Select
    
    '戻り値(正常)設定
    afGyosyaSyokuzai = True
    
Exit Function

End Function

Private Function afKigyoSyokuzai() As Boolean
'********************************************************************************
'*  関数名　　: Private Function afKigyoSyokuzai() As Boolean
'*  版数　　　: 001
'*  機能概要　: 企業食材マスタ登録更新
'*  引数　　　:
'*  戻り値　　:
'*  備考　　　:
'*  更新履歴　: 2002/11/27 Ver 001 版数を001とする  by 不老
'********************************************************************************
Dim xTbl() As String
Dim xRet As Integer

    '初期化
    afKigyoSyokuzai = False

    '企業食材マスタ存在チェック
    '　有：企業食材マスタ更新
    '　無：企業食材マスタ登録
    dbSQL = "SELECT 旧食材ID " & _
            "FROM M_企業食材 " & _
            "WHERE 企業CD = " & M01KigyoCd & " AND 企業食材CD = '" & M01KigyoSCd & "'"
    xRet = cDaoSel2Mem(dbSQL, xTbl())
    Select Case xRet
        Case SQL_SUCCESS
            dbSQL = "UPDATE M_企業食材 "
            dbSQL = dbSQL & " SET "
            dbSQL = dbSQL & " 企業食材名称 = '" & M03KigyoSNm & "',"
            dbSQL = dbSQL & " 企業食材ｶﾅ名称 = '" & M03KigyoSNmK & "',"
            dbSQL = dbSQL & " 大分類CD = " & M03Daibunrui & ","
            dbSQL = dbSQL & " 中分類CD = " & M03Chubunrui & ","
            dbSQL = dbSQL & " ﾕｰｻﾞID = 'GNP010',"
            dbSQL = dbSQL & " 更新日付 = '" & Format(Now, "yyyy/mm/dd hh:mm:ss") & "'"
            dbSQL = dbSQL & " WHERE 企業CD = " & M01KigyoCd & " AND 企業食材CD = '" & M01KigyoSCd & "'"
            adoConn.Execute dbSQL
            agKigyoSID = xTbl(0, 0) 'M_企業食材.旧食材ID取得
        Case SQL_DATA_NONE
            dbSQL = "Insert Into M_企業食材 "
            dbSQL = dbSQL & "(企業CD, 企業食材CD, 企業食材名称, 企業食材ｶﾅ名称, "
            dbSQL = dbSQL & "半製品区分, 新仕入先開始日, 旧食材ID, 新食材ID, 大分類CD, 中分類CD, "
            dbSQL = dbSQL & "配送部門CD, 調理単位CD, 調理倍率, 廃棄率, 仕入区分, 経費区分, "
            dbSQL = dbSQL & "棚番CD, 本部在庫単位, 本部発注単位, 本部入数, 振替単価, 半製品原価, "
            dbSQL = dbSQL & "ﾕｰｻﾞID, 更新日付) "
            dbSQL = dbSQL & "Values("
            dbSQL = dbSQL & M01KigyoCd & ",'" & M01KigyoSCd & "','" & M03KigyoSNm & "','" & M03KigyoSNmK & "',"
            dbSQL = dbSQL & 0 & ",'9999/99/99'," & agGyosyaSID & ",0," & M03Daibunrui & "," & M03Chubunrui & ","
            dbSQL = dbSQL & "0,0,1,0,0,0,0,0,0,0,0,0,"
            dbSQL = dbSQL & "'GNP010','" & Format(Now, "yyyy/mm/dd hh:mm:ss") & "')"
            adoConn.Execute dbSQL
            agKigyoSID = 0          'M_企業食材.旧食材ID取得
        Case SQL_NG
            Call asErrorSet(dbErrDescription & "(" & agstrFileNm & ")")
            Call csPutLog("afKigyoSyokuzai", dbErrDescription, "Err_gnp010")
            Exit Function
    End Select
    
    '戻り値(正常)設定
    afKigyoSyokuzai = True
    
Exit Function

End Function

Private Function afChkSyokuzaiTenpoTanka() As Boolean
'********************************************************************************
'*  関数名　　: Private Function afChkSyokuzaiTenpoTanka() As Boolean
'*  版数　　　: 001
'*  機能概要　: 食材店舗単価マスタチェック
'*  引数　　　:
'*  戻り値　　:
'*  備考　　　:
'*  更新履歴　: 2002/11/27 Ver 001 版数を001とする  by 不老
'********************************************************************************
Dim xTbl() As String
Dim xRet As Integer

On Error GoTo Err_Proc

    '初期化
    afChkSyokuzaiTenpoTanka = False

    '食材店舗単価マスタ存在チェック
    '　有：食材店舗単価マスタ更新
    '　無：企業食材マスタ存在チェック(M_企業食材.旧食材ID =  M_業者企業食材.食材ID)
    '　　　　有：－
    '　　　　無：食材店舗単価マスタ登録
    dbSQL = "SELECT 新仕入先開始日, 旧食材ID, IsNull(新食材ID,0) " & _
            "FROM M_食材店舗単価 " & _
            "WHERE 企業CD = " & M01KigyoCd & " AND 企業食材CD = '" & M01KigyoSCd & "' AND 店舗CD = " & agTenpoCd
    xRet = cDaoSel2Mem(dbSQL, xTbl())
    Select Case xRet
        Case SQL_SUCCESS
            agNSFrom = xTbl(0, 0)
            agOSID = xTbl(1, 0)
            agNSID = xTbl(2, 0)
            xRet = afUpdSyokuzaiTenpoTanka
            If xRet = False Then
                adoConn.RollbackTrans
                Call csPutLog("afChkSyokuzaiTenpoTanka", Err.Description, "Err_gnp010")
                Exit Function
            End If
        Case SQL_DATA_NONE
            dbSQL = "SELECT 旧食材ID " & _
                    "FROM M_企業食材 " & _
                    "WHERE 企業CD = " & M01KigyoCd & " AND 企業食材CD = '" & M01KigyoSCd & "' AND 旧食材ID = " & agGyosyaSID
            xRet = cDaoSel2Mem(dbSQL, xTbl())
            Select Case xRet
                Case SQL_DATA_NONE
                    xRet = afInsSyokuzaiTenpoTanka
                    If xRet = False Then
                        adoConn.RollbackTrans
                        Exit Function
                    End If
                Case SQL_NG
                    adoConn.RollbackTrans
                    Call asErrorSet(dbErrDescription & "(" & agstrFileNm & ")")
                    Exit Function
            End Select
        
        Case SQL_NG
            adoConn.RollbackTrans
            Call csPutLog("afChkSyokuzaiTenpoTanka", dbErrDescription, "Err_gnp010")
            Call asErrorSet(dbErrDescription & "(" & agstrFileNm & ")")
            Exit Function
    End Select
    
    '戻り値(正常)設定
    afChkSyokuzaiTenpoTanka = True
    
Exit Function

Err_Proc:
    Call csPutLog("afChkSyokuzaiTenpoTanka", Err.Description & "SQL:" & dbSQL, "Err_gnp010")
    
End Function

Private Function afInsSyokuzaiTenpoTanka() As Boolean
'********************************************************************************
'*  関数名　　: Private Function afInsSyokuzaiTenpoTanka() As Boolean
'*  版数　　　: 001
'*  機能概要　: 食材店舗単価マスタ登録
'*  引数　　　:
'*  戻り値　　:
'*  備考　　　:
'*  更新履歴　: 2002/11/28 Ver 001 版数を001とする  by 不老
'********************************************************************************
Dim xTbl() As String
Dim xRet As Integer
Dim xShiireCd As Long       '仕入先コード

    '初期化
    afInsSyokuzaiTenpoTanka = False
    
    '食材店舗単価マスタ登録
    'M_業者企業食材.仕入先CD取得(食材ID = M_企業食材.旧食材ID)
    '店舗仕入先選択存在チェック　有無により項目値切替
    '　有：(新仕入先開始日 = M04.新仕入先開始日) (旧食材ID = M_企業食材.旧食材ID  ) (新食材ID = M_業者企業食材.食材ID)設定
    '　無：(新仕入先開始日 = 9999/99/99       ) (旧食材ID = M_業者企業食材.食材ID) (新食材ID = 0                   )設定
    dbSQL = "SELECT 業者CD " & _
            "FROM M_業者企業食材 " & _
            "WHERE 食材ID = " & agKigyoSID
    xRet = cDaoSel2Mem(dbSQL, xTbl())
    Select Case xRet
        Case SQL_SUCCESS
            xShiireCd = xTbl(0, 0)
            dbSQL = "SELECT 仕入先CD " & _
                    "FROM M_店舗仕入先選択 " & _
                    "WHERE 企業CD = " & M01KigyoCd & " AND 店舗CD = " & agTenpoCd & " AND 仕入先CD = " & xShiireCd
            xRet = cDaoSel2Mem(dbSQL, xTbl())
            Select Case xRet
                Case SQL_SUCCESS
                    dbSQL = "Insert Into M_食材店舗単価 "
                    dbSQL = dbSQL & "(企業CD, 企業食材CD, 店舗CD, "
                    dbSQL = dbSQL & "新仕入先開始日, 旧食材ID, 新食材ID, "
                    dbSQL = dbSQL & "ﾕｰｻﾞID, 更新日付) "
                    dbSQL = dbSQL & "Values("
                    dbSQL = dbSQL & M01KigyoCd & ",'" & M01KigyoSCd & "'," & agTenpoCd & ","
                    dbSQL = dbSQL & "'" & agShiirebi & "'," & agKigyoSID & "," & agGyosyaSID & ","
                    dbSQL = dbSQL & "'GNP010','" & Format(Now, "yyyy/mm/dd hh:mm:ss") & "')"
                    adoConn.Execute dbSQL
                Case SQL_DATA_NONE
                    dbSQL = "Insert Into M_食材店舗単価 "
                    dbSQL = dbSQL & "(企業CD, 企業食材CD, 店舗CD, "
                    dbSQL = dbSQL & "新仕入先開始日, 旧食材ID, 新食材ID, "
                    dbSQL = dbSQL & "ﾕｰｻﾞID, 更新日付) "
                    dbSQL = dbSQL & "Values("
                    dbSQL = dbSQL & M01KigyoCd & ",'" & M01KigyoSCd & "'," & agTenpoCd & ","
                    dbSQL = dbSQL & "'9999/99/99'," & agGyosyaSID & ",0,"
                    dbSQL = dbSQL & "'GNP010','" & Format(Now, "yyyy/mm/dd hh:mm:ss") & "')"
                    adoConn.Execute dbSQL
                Case SQL_NG
                    adoConn.RollbackTrans
                    Call asErrorSet(dbErrDescription & "(" & agstrFileNm & ")")
                    Exit Function
            End Select
        Case SQL_DATA_NONE
            Call apSetErrForArray("業者CD(" & M01GyosyaCd & "),業者食材CD(" & M01GyosyaSCd & "),企業食材CD(" & M01KigyoSCd & ")『食材ID』" & FieldErr4)
            adoConn.RollbackTrans
            Exit Function
        Case SQL_NG
            adoConn.RollbackTrans
            Call asErrorSet(dbErrDescription & "(" & agstrFileNm & ")")
            Exit Function
    End Select
    
    '戻り値(正常)設定
    afInsSyokuzaiTenpoTanka = True
    
End Function

Private Function afUpdSyokuzaiTenpoTanka() As Boolean
'********************************************************************************
'*  関数名　　: Private Function afUpdSyokuzaiTenpoTanka() As Boolean
'*  版数　　　: 001
'*  機能概要　: 食材店舗単価マスタ更新
'*  引数　　　:
'*  戻り値　　:
'*  備考　　　:
'*  更新履歴　: 2002/11/28 Ver 001 版数を001とする  by 不老
'********************************************************************************
Dim xTbl() As String
Dim xYMD As String

    '初期化
    afUpdSyokuzaiTenpoTanka = False
    xYMD = Format(Now, "yyyy/mm/dd")

    '食材店舗単価マスタ更新
    'M04.新仕入先開始日 >= M_食材店舗単価.新仕入開始日, M_食材店舗単価.新仕入開始日 <= システム日付, M_食材店舗単価.新食材ID <> M_業者企業食材.食材IDの場合
    '　(新仕入先開始日 = M04.新仕入先開始日) (旧食材ID = 新食材ID  ) (新食材ID = M_業者企業食材.食材ID)設定
    'M04.新仕入先開始日 <  M_食材店舗単価.新仕入開始日, M_食材店舗単価.新食材ID <> M_業者企業食材.食材ID, M_食材店舗単価.旧食材ID <> M_業者企業食材.食材IDの場合
    '　(新仕入先開始日 = M04.新仕入先開始日) (新食材ID = M_業者企業食材.食材ID)設定
    If agShiirebi >= agNSFrom And agNSFrom <= xYMD Then
        dbSQL = "UPDATE M_食材店舗単価 "
        dbSQL = dbSQL & " SET "
        If agNSID <> agGyosyaSID Then   '旧食材ID=新食材IDになる場合、新仕入先開始日(9999/99/99)・新食材ID(0)設定
            dbSQL = dbSQL & " 新仕入先開始日 = '" & agShiirebi & "',"
            dbSQL = dbSQL & " 旧食材ID = " & agNSID & ","
            dbSQL = dbSQL & " 新食材ID = " & agGyosyaSID & ","
        Else
            dbSQL = dbSQL & " 新仕入先開始日 = '9999/99/99',"
            dbSQL = dbSQL & " 旧食材ID = " & agNSID & ","
            dbSQL = dbSQL & " 新食材ID = 0,"
        End If
        dbSQL = dbSQL & " ﾕｰｻﾞID = 'GNP010',"
        dbSQL = dbSQL & " 更新日付 = '" & Format(Now, "yyyy/mm/dd hh:mm:ss") & "'"
        dbSQL = dbSQL & " WHERE 企業CD = " & M01KigyoCd & " AND 企業食材CD = '" & M01KigyoSCd & "' AND 店舗CD = " & agTenpoCd
        adoConn.Execute dbSQL
    Else
        dbSQL = "UPDATE M_食材店舗単価 "
        dbSQL = dbSQL & " SET "
        If agOSID <> agGyosyaSID Then   '旧食材ID=新食材IDになる場合、新仕入先開始日(9999/99/99)・新食材ID(0)設定
            dbSQL = dbSQL & " 新仕入先開始日 = '" & agShiirebi & "',"
            dbSQL = dbSQL & " 新食材ID = " & agGyosyaSID & ","
        Else
            dbSQL = dbSQL & " 新仕入先開始日 = '9999/99/99',"
            dbSQL = dbSQL & " 新食材ID = 0,"
        End If
        dbSQL = dbSQL & " ﾕｰｻﾞID = 'GNP010',"
        dbSQL = dbSQL & " 更新日付 = '" & Format(Now, "yyyy/mm/dd hh:mm:ss") & "'"
        dbSQL = dbSQL & " WHERE 企業CD = " & M01KigyoCd & " AND 企業食材CD = '" & M01KigyoSCd & "' AND 店舗CD = " & agTenpoCd
        adoConn.Execute dbSQL
    End If
    
    '戻り値(正常)設定
    afUpdSyokuzaiTenpoTanka = True
    
End Function

Private Function afGyosyaSyokuzaiTenpo() As Boolean
'********************************************************************************
'*  関数名　　: Private Function afGyosyaSyokuzaiTenpo() As Boolean
'*  版数　　　: 001
'*  機能概要　: 業者企業食材_店舗毎マスタ登録更新
'*  引数　　　:
'*  戻り値　　:
'*  備考　　　:
'*  更新履歴　: 2023/04/19 Ver 001 版数を001とする by 山下
'********************************************************************************
Dim xTbl() As String
Dim xRet As Integer
Dim xHenko As Boolean
Dim xInsYMD As String    'M_業者企業食材.登録日付
Dim xUpdYMD As String    'M_業者企業食材.更新日付

    '初期化
    afGyosyaSyokuzaiTenpo = False
    
        '業者企業食材_店舗毎マスタ存在チェック
        '　有：業者企業食材_店舗毎マスタ更新
        '　無：業者企業食材_店舗毎マスタ登録
        dbSQL = "SELECT 食材ID, 登録日付, 修正日付 " & _
                "FROM M_業者企業食材_店舗毎 " & _
                "WHERE 食材ID = " & agGyosyaSID & " AND 店舗CD = " & M05TenpoCd
        xRet = cDaoSel2Mem(dbSQL, xTbl())
        Select Case xRet
            Case SQL_SUCCESS
            
                'M_業者企業食材.登録日付・更新日付取得
                xInsYMD = "" & xTbl(1, 0)
                xUpdYMD = "" & xTbl(2, 0)
                
                dbSQL = "UPDATE M_業者企業食材_店舗毎 "
                dbSQL = dbSQL & " SET "
                dbSQL = dbSQL & " 適用開始日 = '" & M05TekiyoFrom & "',"
                dbSQL = dbSQL & " 適用終了日 = '" & M05TekiyoTo & "',"
                If agNewKigyoCd <> "" Or (xInsYMD = "" And xUpdYMD = "") Then
                    dbSQL = dbSQL & " 業者適用開始日 = '" & M05TekiyoFrom & "',"
                    dbSQL = dbSQL & " 業者適用終了日 = '" & M05TekiyoTo & "',"
                    dbSQL = dbSQL & " 業者新単価開始日 = '" & M05TankaFrom & "',"
                    dbSQL = dbSQL & " 業者本部旧売価 = " & M05HOBaika & ","
                    dbSQL = dbSQL & " 業者本部新売価 = " & M05HNBaika & ","
                    dbSQL = dbSQL & " 業者店舗旧売価 = " & M05TOBaika & ","
                    dbSQL = dbSQL & " 業者店舗新売価 = " & M05TNBaika & ","
                    dbSQL = dbSQL & " 業者店舗旧単価適用区分 = " & M03TenKTanKbn & ","
                    dbSQL = dbSQL & " 業者店舗新単価適用区分 = " & M03TenSTanKbn & ","
                End If
                dbSQL = dbSQL & " 新単価開始日 = '" & M05TankaFrom & "',"
                dbSQL = dbSQL & " 本部旧売価 = " & M05HOBaika & ","
                dbSQL = dbSQL & " 本部新売価 = " & M05HNBaika & ","
                dbSQL = dbSQL & " 店舗旧売価 = " & M05TOBaika & ","
                dbSQL = dbSQL & " 店舗新売価 = " & M05TNBaika & ","
                dbSQL = dbSQL & " 店舗旧単価適用区分 = " & M03TenKTanKbn & ","
                dbSQL = dbSQL & " 店舗新単価適用区分 = " & M03TenSTanKbn & ","
                dbSQL = dbSQL & " 企業反映ﾕｰｻﾞID = 'GNP010',"
                dbSQL = dbSQL & " 企業反映日付 = '" & Format(Now, "yyyy/mm/dd hh:mm:ss") & "'"
                dbSQL = dbSQL & " WHERE 食材ID= " & agGyosyaSID & " AND 店舗CD = '" & M05TenpoCd & "'"
                adoConn.Execute dbSQL
                
            Case SQL_DATA_NONE
                dbSQL = "Insert Into M_業者企業食材_店舗毎 "
                dbSQL = dbSQL & "(食材ID, 店舗CD, "
                dbSQL = dbSQL & "適用開始日, 適用終了日, 業者適用開始日, 業者適用終了日, "
                dbSQL = dbSQL & "業者新単価開始日, 業者本部旧売価, 業者本部新売価, 業者店舗旧売価, 業者店舗新売価, "
                dbSQL = dbSQL & "業者前回新単価開始日, 業者前回本部旧売価, 業者前回本部新売価, 業者前回店舗旧売価, 業者前回店舗新売価, "
                dbSQL = dbSQL & "業者店舗旧単価適用区分, 業者店舗新単価適用区分, "
                dbSQL = dbSQL & "新単価開始日, 本部旧売価, 本部新売価, 店舗旧売価, 店舗新売価, "
                dbSQL = dbSQL & "店舗旧単価適用区分, 店舗新単価適用区分, "
                dbSQL = dbSQL & "前回新単価開始日, 前回本部旧売価, 前回本部新売価, 前回店舗旧売価, 前回店舗新売価, "
                dbSQL = dbSQL & "登録ﾕｰｻﾞID, 登録日付, 修正ﾕｰｻﾞID, 修正日付, "
                dbSQL = dbSQL & "企業反映ﾕｰｻﾞID, 企業反映日付 )"
                dbSQL = dbSQL & "Values("
                dbSQL = dbSQL & agGyosyaSID & "," & M05TenpoCd & ","
                dbSQL = dbSQL & "'" & M05TekiyoFrom & "','" & M05TekiyoTo & "','" & M05TekiyoFrom & "','" & M05TekiyoTo & "',"
                dbSQL = dbSQL & "'" & M05TankaFrom & "'," & M05HOBaika & "," & M05HNBaika & "," & M05TOBaika & "," & M05TNBaika & ","
                dbSQL = dbSQL & "'',0,0,0,0,"
                dbSQL = dbSQL & M03TenKTanKbn & "," & M03TenSTanKbn & ","
                dbSQL = dbSQL & "'" & M05TankaFrom & "'," & M05HOBaika & "," & M05HNBaika & "," & M05TOBaika & "," & M05TNBaika & ","
                dbSQL = dbSQL & M03TenKTanKbn & "," & M03TenSTanKbn & ","
                dbSQL = dbSQL & "'',0,0,0,0,"
                dbSQL = dbSQL & "null,null,null,null,"
                dbSQL = dbSQL & "'GNP010','" & Format(Now, "yyyy/mm/dd hh:mm:ss") & "'" & ")"
                adoConn.Execute dbSQL
                
            Case SQL_NG
                adoConn.RollbackTrans
                Call asErrorSet(dbErrDescription & "(" & agstrFileNm & ")")
                Exit Function
        End Select
        
    '戻り値(正常)設定
    afGyosyaSyokuzaiTenpo = True
    
Exit Function

End Function

Private Function afTohoSyokuzaiTenpoChouaisaki() As Boolean
'********************************************************************************
'*  関数名　　: Private Function afTohoSyokuzaiTenpoChouaisaki() As Boolean
'*  機能概要　: ﾄｰﾎｰ食材店舗帳合先関連マスタ登録更新
'*  引数　　　:
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 23.12.12 V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263）新規作成 by 森口
'********************************************************************************
Dim xTbl() As String
Dim xRet As Integer

    '初期化
    afTohoSyokuzaiTenpoChouaisaki = False
    
        'ﾄｰﾎｰ食材店舗帳合先関連毎マスタ存在チェック
        '　有：ﾄｰﾎｰ食材店舗帳合先関連マスタ更新
        '　無：ﾄｰﾎｰ食材店舗帳合先関連マスタ登録
        dbSQL = "SELECT 食材ID " & _
                "FROM M_ﾄｰﾎｰ食材店舗帳合先関連 " & _
                "WHERE 食材ID = " & agGyosyaSID & " AND 店舗CD = " & M06TenpoCd
        xRet = cDaoSel2Mem(dbSQL, xTbl())
        Select Case xRet
            Case SQL_SUCCESS
                
                dbSQL = "UPDATE M_ﾄｰﾎｰ食材店舗帳合先関連 "
                dbSQL = dbSQL & " SET "
                dbSQL = dbSQL & " 帳合先CD = " & M06ChouaisakiCd & ","
                dbSQL = dbSQL & " 削除日_受注仕入先 = '9999/99/99',"
                dbSQL = dbSQL & " 削除日_帳合仕入先 = '9999/99/99',"
                dbSQL = dbSQL & " ﾕｰｻﾞID = 'GNP010',"
                dbSQL = dbSQL & " 更新日付 = '" & Format(Now, "yyyy/mm/dd hh:mm:ss") & "'"
                dbSQL = dbSQL & " WHERE 食材ID= " & agGyosyaSID & " AND 店舗CD = " & M06TenpoCd
                adoConn.Execute dbSQL
                
            Case SQL_DATA_NONE
                dbSQL = "Insert Into M_ﾄｰﾎｰ食材店舗帳合先関連 "
                dbSQL = dbSQL & "(食材ID, "
                dbSQL = dbSQL & " 店舗CD, "
                dbSQL = dbSQL & " 帳合先CD, "
                dbSQL = dbSQL & " ﾕｰｻﾞID, "
                dbSQL = dbSQL & " 更新日付) "
                dbSQL = dbSQL & "Values("
                dbSQL = dbSQL & agGyosyaSID & ","
                dbSQL = dbSQL & M06TenpoCd & ","
                dbSQL = dbSQL & M06ChouaisakiCd & ","
                dbSQL = dbSQL & "'GNP010',"
                dbSQL = dbSQL & "'" & Format(Now, "yyyy/mm/dd hh:mm:ss") & "'" & ")"
                adoConn.Execute dbSQL
                
            Case SQL_NG
                adoConn.RollbackTrans
                Call asErrorSet(dbErrDescription & "(" & agstrFileNm & ")")
                Exit Function
        End Select
        
    '戻り値(正常)設定
    afTohoSyokuzaiTenpoChouaisaki = True

End Function

Private Function afUpdateTohoSyokuzaiTenpoChouaisaki() As Boolean
'********************************************************************************
'*  関数名　　: Private Function afUpdateTohoSyokuzaiTenpoChouaisaki() As Boolean
'*  機能概要　: ﾄｰﾎｰ食材店舗帳合先関連マスタ削除更新
'*  引数　　　:
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 23.12.12 V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263）新規作成 by 森口
'********************************************************************************
Dim xTbl() As String
Dim xRet As Integer
Dim xStrMatubi As String

    '初期化
    afUpdateTohoSyokuzaiTenpoChouaisaki = False

    'システム日付の月末日
    xStrMatubi = Format(DateAdd("d", -1, DateAdd("m", 1, Format(Now, "yyyy/mm") + "/" + "01")), "yyyy/mm/dd")

    dbSQL = "UPDATE M_ﾄｰﾎｰ食材店舗帳合先関連 "
    dbSQL = dbSQL & " SET "
    dbSQL = dbSQL & " 削除日_受注仕入先 = '" & Format(Now, "yyyy/mm/dd") & "',"
    dbSQL = dbSQL & " 削除日_帳合仕入先 = '" & xStrMatubi & "',"
    dbSQL = dbSQL & " ﾕｰｻﾞID = 'GNP010',"
    dbSQL = dbSQL & " 更新日付 = '" & Format(Now, "yyyy/mm/dd hh:mm:ss") & "'"
    dbSQL = dbSQL & " WHERE 食材ID= " & agGyosyaSID
    If agM06TenpoCnt > 0 Then
        dbSQL = dbSQL & " AND 店舗CD Not In (" & Join(agM06TenpoCd, ",") & ")"
    End If
    dbSQL = dbSQL & " AND 削除日_受注仕入先 = '9999/99/99'"
    dbSQL = dbSQL & " AND 削除日_帳合仕入先 = '9999/99/99'"
    adoConn.Execute dbSQL
        
    '戻り値(正常)設定
    afUpdateTohoSyokuzaiTenpoChouaisaki = True

End Function

Private Function afTohoRebateSyokuzai() As Boolean
'********************************************************************************
'*  関数名　　: Private Function afTohoRebateSyokuzai() As Boolean
'*  機能概要　: ﾄｰﾎｰﾘﾍﾞｰﾄ食材マスタ登録
'*  引数　　　:
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 23.12.12 V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263）新規作成 by 森口
'********************************************************************************
Dim xTbl() As String
Dim xRet As Integer

    '初期化
    afTohoRebateSyokuzai = False

    'ﾄｰﾎｰﾘﾍﾞｰﾄ食材マスタ存在チェック
    '　無：ﾄｰﾎｰﾘﾍﾞｰﾄ食材マスタ登録
    dbSQL = "SELECT 食材ID " & _
            "FROM M_ﾄｰﾎｰﾘﾍﾞｰﾄ食材 " & _
            "WHERE 食材ID = " & agGyosyaSID
    xRet = cDaoSel2Mem(dbSQL, xTbl())
    Select Case xRet
        Case SQL_DATA_NONE
            dbSQL = "Insert Into M_ﾄｰﾎｰﾘﾍﾞｰﾄ食材 "
            dbSQL = dbSQL & "(食材ID, "
            dbSQL = dbSQL & " ﾕｰｻﾞID, "
            dbSQL = dbSQL & " 更新日付) "
            dbSQL = dbSQL & "Values("
            dbSQL = dbSQL & agGyosyaSID & ","
            dbSQL = dbSQL & "'GNP010',"
            dbSQL = dbSQL & "'" & Format(Now, "yyyy/mm/dd hh:mm:ss") & "')"
            adoConn.Execute dbSQL
                
        Case SQL_NG
            adoConn.RollbackTrans
            Call asErrorSet(dbErrDescription & "(" & agstrFileNm & ")")
            Exit Function
    End Select
        
    '戻り値(正常)設定
    afTohoRebateSyokuzai = True

End Function

Private Function afDeleteInsertData() As Boolean
'********************************************************************************
'*  関数名　　: Private Function afDeleteInsertData() As Boolean
'*  機能概要　: データ削除/追加
'*  引数　　　:
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 23.12.12 V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263）新規作成 by 森口
'********************************************************************************
Dim xRet As Integer

On Error GoTo Error_Handler

    '初期化
    afDeleteInsertData = False

    'トランザクション開始
    adoConn.BeginTrans
    
    'ﾄｰﾎｰ食材店舗帳合先関連マスタ削除
    dbSQL = "DELETE " & _
            "  FROM M_ﾄｰﾎｰ食材店舗帳合先関連 " & _
            " WHERE 削除日_受注仕入先 < '" & Format(Now, "yyyy/mm/dd") & "'" & _
            "   AND 削除日_帳合仕入先 < '" & Format(Now, "yyyy/mm/dd") & "'"
    'SQL実行
    adoConn.Execute dbSQL
    
    'ﾄｰﾎｰ取引帳合先店舗関連マスタ削除
    dbSQL = "DELETE " & _
            "  FROM M_ﾄｰﾎｰ取引帳合先店舗関連 " & _
            " WHERE 企業CD = " & agIniApriceComcd
    adoConn.Execute dbSQL
    
    'ﾄｰﾎｰ取引帳合先店舗関連マスタ登録
    dbSQL = "INSERT INTO M_ﾄｰﾎｰ取引帳合先店舗関連 "
    dbSQL = dbSQL & "(帳合仕入先CD, "
    dbSQL = dbSQL & " 企業CD, "
    dbSQL = dbSQL & " 店舗CD, "
    dbSQL = dbSQL & " メーカー仕入先CD, "
    dbSQL = dbSQL & " ﾕｰｻﾞID, "
    dbSQL = dbSQL & " 更新日付)"
    dbSQL = dbSQL & "SELECT "
    dbSQL = dbSQL & "  M_ﾄｰﾎｰ食材店舗帳合先関連.帳合先CD AS 帳合仕入先CD "
    dbSQL = dbSQL & ", M_業者企業食材.企業CD AS 企業CD "
    dbSQL = dbSQL & ", M_ﾄｰﾎｰ食材店舗帳合先関連.店舗CD AS 店舗CD "
    dbSQL = dbSQL & ", M_業者企業食材.業者CD AS メーカー仕入先CD "
    dbSQL = dbSQL & ", 'GNP010' AS ﾕｰｻﾞID "
    dbSQL = dbSQL & ", '" & Format(Now, "yyyy/mm/dd hh:mm:ss") & "' AS  更新日付 "
    dbSQL = dbSQL & "  FROM M_ﾄｰﾎｰ食材店舗帳合先関連 "
    dbSQL = dbSQL & " INNER JOIN M_業者企業食材 "
    dbSQL = dbSQL & "         ON M_ﾄｰﾎｰ食材店舗帳合先関連.食材ID = M_業者企業食材.食材ID "
    dbSQL = dbSQL & " WHERE M_業者企業食材.企業CD = " & agIniApriceComcd
    dbSQL = dbSQL & " GROUP BY "
    dbSQL = dbSQL & "  M_ﾄｰﾎｰ食材店舗帳合先関連.帳合先CD "
    dbSQL = dbSQL & ", M_業者企業食材.企業CD "
    dbSQL = dbSQL & ", M_ﾄｰﾎｰ食材店舗帳合先関連.店舗CD "
    dbSQL = dbSQL & ", M_業者企業食材.業者CD "
    adoConn.Execute dbSQL
    
    'コミット
    adoConn.CommitTrans
    
    '戻り値(正常)設定
    afDeleteInsertData = True
    
Exit Function

Error_Handler:
    
    'エラー
    dbErrNumber = Err.Number
    dbErrDescription = Replace(Err.Description, "'", "")
    Call csPutLog("afDeleteInsertData", dbErrDescription, "Err_gnp010")
    'ロールバック
    adoConn.RollbackTrans
    On Error GoTo 0
    Call asErrorSet(dbErrDescription & "(" & agstrFileNm & ")")

End Function

Private Sub apEndTreatment()
'********************************************************************************
'*  関数名　　: Private Sub apEndTreatment()
'*  版数　　　: 001
'*  機能概要　: 終了処理を行う(L_メールFに更新.ﾌｧｲﾙのｸﾛｰｽﾞ.ﾌｧｲﾙの削除)
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2002/11/26 Ver 001 版数を001とする  by 不老
'********************************************************************************
'Dim xAddress As String      'メールアドレス
Dim xIdx3 As Long           'ｶｳﾝﾀｰ
Dim xMsgStrErr As String    'エラーメッセージ
Dim xSqlHina As String      'sql雛型
Dim xSql As String
Dim apintLoopCnt As Long    'ﾙｰﾌﾟｶｳﾝﾄ
Dim xIni As String          'MAIL(INI)

    'APRICE:MAIL(INI)取得
'    xIni = Trim(INIGetSettingString("APRICE", "MAIL", CurDir & "\CONST.INI"))

    xSqlHina = "Insert Into L_ﾒｰﾙF (ﾒｰﾙｱﾄﾞﾚｽ,ﾌｧｲﾙ名,企業名,営業所名,行番号,ﾒｯｾｰｼﾞ,ProgramID) " & _
               "Values ('" & agIniApriceMail & "','" & agstrFileNm & "','" & agKigyoData(0, 0) & "','',"
    
    adoConn.BeginTrans
    
    'エラーなしの場合
    If agErrCnt = 0 Then
        xSql = xSqlHina & "0,'～食材マスタ更新(FTP)_結果報告～','GNP010')"
        adoConn.Execute (xSql)
        
        For xIdx3 = 0 To 1
            Select Case xIdx3
                Case 0
                    xMsgStrErr = "正常終了"
                Case 1
                    xIdx3 = 99998
                    xMsgStrErr = "データ入力件数=" & agDataCnt & "件 食材追加件数=" & agInsCnt & "件 食材更新件数=" & agUpdCnt & "件"
            End Select
            xSql = xSqlHina & xIdx3 + 1 & ",'" & xMsgStrErr & "','GNP010')"
            adoConn.Execute (xSql)
        Next
    
    Else
        xSql = xSqlHina & "0,'～食材マスタ更新(FTP)_異常終了～','GNP010')"
        adoConn.Execute (xSql)
        xMsgStrErr = FieldErr1
        xSql = xSqlHina & "1,'" & xMsgStrErr & "','GNP010')"
        adoConn.Execute (xSql)
        
        apintLoopCnt = agErrIdx - 1
        
        'エラーメッセージ配列数分L_メールに吐き出す
        For xIdx3 = 0 To apintLoopCnt
            
            xMsgStrErr = agAryErrMsg(1, xIdx3)
            xSql = xSqlHina & xIdx3 + 2 & ",'" & xMsgStrErr & "','GNP010')"
            adoConn.Execute (xSql)
        Next
   
        xMsgStrErr = FmtErr3
        xSql = xSqlHina & apintLoopCnt + 3 & ",'" & xMsgStrErr & "','GNP010')"
        adoConn.Execute (xSql)
        
        If agErrCnt > 99 Then
            xMsgStrErr = "エラー件数が100件を超えましたので処理を中断しました"
            xSql = xSqlHina & apintLoopCnt + 4 & ",'" & xMsgStrErr & "','GNP010')"
            adoConn.Execute (xSql)
        End If
    
        xMsgStrErr = "データ入力件数=" & agDataCnt & "件 発生エラー件数=" & agErrCnt & "件 食材追加件数=" & agInsCnt & "件 食材更新件数=" & agUpdCnt & "件"
        xSql = xSqlHina & "99999,'" & xMsgStrErr & "','GNP010')"
        adoConn.Execute (xSql)
        
    End If
    
    adoConn.CommitTrans

End Sub

Sub asSetLogData(apstrST As String, apstrET As String)
'************************************************************************
'* 関数名　　: asSetLogData()
'* 版数　　　: 001
'* 機能概要　: ﾒｯｾｰｼﾞ作成
'* 引数　　　:
'* 戻り値　　:
'* 備考　　　:
'* 更新履歴　: 2002/11/11 Ver 001 版数を001とする  by 不老
'************************************************************************
Dim apIdx As Long
Dim apstrMail As String
Dim aplngCnt As Long

    aplngCnt = cGetArrayCount2(agstrError)
    
    Call cDaoGetData("M_ｺﾝﾄﾛｰﾙ", "ASP担当ﾒｰﾙｱﾄﾞﾚｽ", "ID=1", apstrMail)
    
    If aplngCnt <> 0 Then
        ReDim Preserve agstrLogData(6, aplngCnt + 4)
        For apIdx = 0 To UBound(agstrLogData, 2)
            agstrLogData(0, apIdx) = "GNP010"   'ﾌﾟﾛｸﾞﾗﾑID
            agstrLogData(1, apIdx) = apstrMail  'ﾒｰﾙｱﾄﾞﾚｽ
            agstrLogData(2, apIdx) = ""         'ﾌｧｲﾙ名
            agstrLogData(3, apIdx) = apIdx      '行番号
            agstrLogData(4, apIdx) = ""         '企業名
            agstrLogData(5, apIdx) = ""         '営業所名
            
            'ﾒｯｾｰｼﾞ
            Select Case apIdx
            Case 0
                agstrLogData(6, apIdx) = "～食材マスタ更新(FTP)_異常終了～"
            Case 1
                agstrLogData(6, apIdx) = "データ更新処理で以下のエラーが発生しました"
            Case aplngCnt + 2
                agstrLogData(6, apIdx) = "処理開始時間：" & agstrStartTime
            Case aplngCnt + 3
                agstrLogData(6, apIdx) = "処理終了時間：" & agstrEndTime
            Case aplngCnt + 4
                agstrLogData(3, apIdx) = 99999
                agstrLogData(6, apIdx) = "データ更新処理は､上記エラーの為失敗しました"
            Case Else
                agstrLogData(6, apIdx) = agstrError(apIdx - 2)
            End Select
        Next
    Else
        ReDim Preserve agstrLogData(6, 3)
        For apIdx = 0 To UBound(agstrLogData, 2)
            agstrLogData(0, apIdx) = "GNP010"   'ﾌﾟﾛｸﾞﾗﾑID
            agstrLogData(1, apIdx) = apstrMail  'ﾒｰﾙｱﾄﾞﾚｽ
            agstrLogData(2, apIdx) = ""         'ﾌｧｲﾙ名
            agstrLogData(3, apIdx) = apIdx      '行番号
            agstrLogData(4, apIdx) = ""         '企業名
            agstrLogData(5, apIdx) = ""         '営業所名
            'ﾒｯｾｰｼﾞ
            Select Case apIdx
            Case 0
                agstrLogData(6, apIdx) = "～食材マスタ更新(FTP)_結果報告～"
            Case 1
                agstrLogData(6, apIdx) = "正常終了"
            Case 2
                agstrLogData(6, apIdx) = "処理開始時間：" & agstrStartTime
            Case 3
                agstrLogData(3, apIdx) = 99999
                agstrLogData(6, apIdx) = "処理終了時間：" & agstrEndTime
            End Select
        Next
    End If
    
End Sub

Private Function apSetErrForArray(apMsgStr As String)
'********************************************************************************
'*  関数名　　: Private Function apSetErrForArray(apMsgStr As String) As Integer
'*  版数　　　: 001
'*  機能概要　: エラーメッセージ配列にエラーメッセージを格納
'*  引数　　　: apMsgStr : エラーメッセージ
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2002/11/29 Ver 001 版数を001とする  by 不老
'********************************************************************************
    ReDim Preserve agAryErrMsg(1, agErrIdx)
    
    agErrIdx = agErrIdx + 1     'エラーメッセージ件数
    
    '行番号
    agAryErrMsg(0, agErrIdx - 1) = agErrIdx
    'メッセージ
    agAryErrMsg(1, agErrIdx - 1) = apMsgStr
    
End Function

Sub asErrorSet(apstrMsg As Variant)
'********************************************************************************
'*  関数名　　: asErrorSet
'*  版数　　　: 001
'*  機能概要　: ｴﾗｰﾒｯｾｰｼﾞｾｯﾄ
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2001/06/19 Ver 001 版数を001とする  by 山村
'********************************************************************************
Dim aplngIdx As Long
    aplngIdx = cGetArrayCount2(agstrError)
    ReDim Preserve agstrError(aplngIdx)
    agstrError(aplngIdx) = apstrMsg
    
End Sub

'時間ﾌｫｰﾏｯﾄチェック
Function IsTime(xTime As String)
    
    IsTime = False
    
    If 0 > CInt(Left(xTime, 2)) Or 23 < CInt(Left(xTime, 2)) Then Exit Function
    If 0 > CInt(Mid(xTime, 3, 2)) Or 59 < CInt(Mid(xTime, 3, 2)) Then Exit Function
    If 0 > CInt(Right(xTime, 2)) Or 59 < CInt(Right(xTime, 2)) Then Exit Function
    
    IsTime = True
    
End Function

Private Function afBackDat(FileNM As String) As Boolean
'********************************************************************************
'*  関数名　　: Private Function afBackDat() As Boolean
'*  版数　　　: 001
'*  機能概要　: DATファイルのバックアップ
'*  引数　　　: FileNM:ファイル名
'*  戻り値　　: True:エラーなし        false:エラー有り
'*  備考　　　:
'*  更新履歴　: 2002/11/27 Ver 001 版数を001とする  by 不老
'********************************************************************************
On Error GoTo ErrorHandler

Dim xFile As String
    
    '初期化
    afBackDat = False

    'ファイルの移動と名前の変更
    If Dir(agBackPath, vbDirectory) = "" Then
        MkDir agBackPath
    End If
    xFile = agBackPath & Format(Now(), "yyyymmddhhnnss") & FileNM
    Name agRecvPath & FileNM As xFile
    
    '戻り値(正常)設定
    afBackDat = True
    
    Exit Function

ErrorHandler:
    
    dbErrNumber = Err.Number
    dbErrDescription = Err.Description
    On Error GoTo 0
    Call asErrorSet(dbErrDescription & "(" & agstrFileNm & ")")
    
End Function

Public Function StringChk(xStr As String) As Boolean
'************************************************************************
'*  関数名　　: Public Function StringChk() As Boolean
'*  版数　　　: 001
'*  機能概要　: 文字列チェック
'*  引数　　　: xStr As String : 対象文字列
'*  戻り値　　: 文字数
'*  備考　　　: SQL構文違反文字と全角文字は禁止
'*  更新履歴　: 2001/05/16 Ver 001 版数を001とする  by 志藤
'************************************************************************
Dim i As Integer
    
    If IsNull(xStr) Then
        StringChk = False
        Exit Function
    End If
    
    xStr = Trim(xStr)
    For i = 1 To Len(xStr)
        'SQL対応チェック(39=' 34=")
        If Mid(xStr, i, 1) = Chr(39) Or Mid(xStr, i, 1) = Chr(34) Then
            StringChk = False
            Exit Function
        End If
        
        If Asc(Mid(xStr, i, 1)) >= 0 And Asc(Mid(xStr, i, 1)) <= &HFF Then
        '半角文字

        Else
        '全角文字
            StringChk = False
            Exit Function
        End If
    Next
    StringChk = True
End Function

Public Function StringChk2(xStr As String) As Boolean
'************************************************************************
'*  関数名　　: Public Function StringChk2() As Boolean
'*  版数　　　: 001
'*  機能概要　: 文字列チェック
'*  引数　　　: xStr As String : 対象文字列
'*  戻り値　　: 文字数
'*  備考　　　: SQL構文違反文字は禁止
'*  更新履歴　: 2005/09/22 Ver 001 版数を001とする  by toho大森
'************************************************************************
Dim i As Integer
    
    If IsNull(xStr) Then
        StringChk2 = False
        Exit Function
    End If
    
    xStr = Trim(xStr)
    For i = 1 To Len(xStr)
        'SQL対応チェック(39=' 34=")
        If Mid(xStr, i, 1) = Chr(39) Or Mid(xStr, i, 1) = Chr(34) Then
            StringChk2 = False
            Exit Function
        End If
    Next
    StringChk2 = True
End Function

'バイト数で文字分割
Public Function MidBB(sTargetStr As String, lStrPos As Long, lLength As Long) As String

    '対象文字の戻り値をイニシャルクリア！
    MidBB = ""

    '対象文字が"Null"の場合には"Null"を返す。
    If IsNull(sTargetStr) Then
        MidBB = Null
        Exit Function
    End If

    '対象文字列を"Unicode"からシステムの既定のコードページに変換し、
    '"MidB"を使用して、バイト数分の文字列を取得する。
    '再度、システムの既定のコードページを使って、文字列を"Unicode"に変換します。
    MidBB = StrConv(MidB(StrConv(sTargetStr, vbFromUnicode), _
                                             lStrPos, lLength), vbUnicode)

End Function


