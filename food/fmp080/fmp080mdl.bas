Attribute VB_Name = "fmp080mdl"
'************************************************************************
'*  ファイル名    : FMP080
'*  版数          : 22.2.9
'*  機能概要      : FDB商品情報抽出
'*  備考          :
'*  更新履歴      : 2009/04/23 新規作成 by 鈴木
'*                : 2009/11/17 ASP起動に対応
'*                :            企業登録商品に対応
'*                :            ﾀﾞｳﾝﾛｰﾄﾞﾊﾟﾀｰﾝ設定に対応 By 鈴木
'*                : 2010/07/12 FDB項目追加に対応
'*                :            ﾊﾟﾀｰﾝ設定の項目名出力ﾌﾗｸﾞに対応 By 鈴木
'*                : 2010/10/19 検索条件の追加 By 鈴木
'*                : 2012/01/30 速度アップのためワークテーブルへの中間データ登録を廃止しサブクエリ化 By 酒匂
'*                : Rev 12.2.10 ASPIT使用終了日より１年ダウンロード可能に変更 by 酒匂
'*                : Rev 12.3.21 画面からのDL時に上限数を設定 by 鈴木
'*                : Rev 12.9.4  食の安心３次対応(企業が仕入先へ商品情報を公開) by 西野
'*                : Rev 15.4.21  レスポンス対応 by tamura
'*                : Rev 15.5.19  商品関連有無が画面で選択した企業/仕入先以外で関連付けされたものも対象となるバグ修正 by tamura
'*                : Rev 20.11.27 No.165 食の安心情報サービスへのアレルゲン一覧表の機能追加（s-1037） by 鈴木
'*                : Rev 22.2.9   No.337 商品情報システムでのエラー（文字化け）について by 松尾
'************************************************************************
Option Explicit


'■変数
'INIファイルからの取得データ保持変数
Private apstrLogFlg             As String  'ログ吐出しフラグ
Private apstrFDBOutputPath      As String  'ファイル出力フォルダ名
Private apstrFDBDataCntLimit    As String  '画面起動時データ抽出最大件数
'PG情報
Private aptypePgInfo            As TYPE_PG_INFO
'処理対象ﾊﾟﾀｰﾝ情報
Private aplngTargetPatternCnt   As Long
Private aparrTargetPatternTbl() As TYPE_PATTERN_DATA
'DBから取得した商品情報抽出条件
Private aparrWhereConditionTbl()          As String     '商品抽出条件
Private apintWhereConditionCnt_Maker      As Integer    '選択ﾒｰｶｰ名件数
Private aparrWhereConditionTbl_Maker()    As String     '選択ﾒｰｶｰ名一覧
Private apintWhereConditionCnt_JICFS      As Integer    '選択JICFS件数
Private aparrWhereConditionTbl_JICFS()    As String     '選択JICFS一覧
Private apintWhereConditionCnt_Allergen   As Integer    '選択ｱﾚﾙｹﾞﾝ件数
Private aparrWhereConditionTbl_Allergen() As String     '選択ｱﾚﾙｹﾞﾝ一覧
Private apintWhereConditionCnt_Chiku      As Integer    '選択地区件数
Private aparrWhereConditionTbl_Chiku()    As String     '選択地区一覧
Private apintWhereConditionCnt_Gyotai     As Integer    '選択業態件数
Private aparrWhereConditionTbl_Gyotai()   As String     '選択業態一覧
Private apintWhereConditionCnt_Tenpo      As Integer    '選択店舗件数
Private aparrWhereConditionTbl_Tenpo()    As String     '選択店舗一覧
Private apintWhereConditionCnt_Bumon      As Integer    '選択部門件数
Private aparrWhereConditionTbl_Bumon()    As String     '選択部門一覧
'出力ﾌｧｲﾙ情報
Private aparrOutputFileInfo()   As TYPE_OUTPUT_FILE_INFO

'ログ出力処理用変数
Private apstrMailToAdd  As String   'L_ﾒｰﾙ送信先アドレス
Private apblnLoopErrFlg As Boolean  '仕入先別処理ループ内でのエラー発生フラグ
'Rev 14.7.29 add
Private apblnWkDelFlg   As Boolean  'ワーク削除実行済みフラグ


Sub Main()
'************************************************************************
'*  関数名      : Sub Main()
'*  機能概要    : メイン処理
'*  引数        : なし
'*  備考        :
'*  更新履歴    : 2009/04/23 Ver 001 版数を001とする by 鈴木
'*              : 2009/11/17 Ver 002 ASP起動に対応
'*              :                    ﾀﾞｳﾝﾛｰﾄﾞﾊﾟﾀｰﾝ設定に対応 by 鈴木
'*              : Rev 14.7.29  食の安心２次対応 by 土井
'*              : Rev 14.9.4   食の安心３次対応 by 西野
'************************************************************************
    Dim xIdx As Integer
    Dim xJdx As Integer
    Dim xblnTemp As Boolean
    Dim xstrErrMsg As String
    Dim xintErrStatus As Integer
    
On Error GoTo ErrorHandler
    
    '----------------------------------------------
    '　初期処理
    '----------------------------------------------
    xstrErrMsg = ""
    xintErrStatus = 0
    
    '処理開始時間を取得
    aptypePgInfo.strPgStartTime = Format(Now, "yyyy/mm/dd hh:nn:ss")
    
    'INIファイル読み込み
    apstrLogFlg = Trim(INIGetSettingString("LOG", G_CON_PROGRAM_ID, CurDir & "\CONST.INI"))
    If IsNumeric(apstrLogFlg) = False Then
        apstrLogFlg = "0"
    End If
    apstrFDBOutputPath = Trim(INIGetSettingString("FDB", "OUTPUTPATH", CurDir & "\CONST.INI"))
    apstrFDBDataCntLimit = Trim(INIGetSettingString("FDB", "DATACNTLIMIT", CurDir & "\CONST.INI"))
    If IsNumeric(apstrFDBDataCntLimit) = False Then
        apstrFDBDataCntLimit = ""
    End If
    
    '========== ログ出力(TXT) ==========
    Call asPutLog("Main", "処理開始")
    
    
    
    '----------------------------------------------
    '　引数取得
    '----------------------------------------------
    Dim xarrCmd
    With aptypePgInfo
        If Trim(Command()) <> "" Then
            xarrCmd = Split(Trim(Command()), ",")
            If UBound(xarrCmd) = 0 Then
                '引数が1つ ⇒ タスク起動
                .blnTaskStartFlg = True
                .strArgTaskStartTime = Trim(CStr(xarrCmd(0)))
                .intDBType = G_CON_BATCH_DB_TYPE
            Else
                '引数が2つ以上 ⇒ ASP起動
                .blnTaskStartFlg = False
                .strArgSessionID = Trim(CStr(xarrCmd(0)))
                .strArgCreateDate = Trim(CStr(xarrCmd(1)))
                .intDBType = CInt(Trim(CStr(xarrCmd(2))))
            End If
        Else
            '引数無し ⇒ タスク起動
            .blnTaskStartFlg = True
            .strArgTaskStartTime = Format(Now(), "hh:nn")
            If CInt(Right(.strArgTaskStartTime, 2)) < 30 Then
                .strArgTaskStartTime = Left(.strArgTaskStartTime, 3) & "00"
            Else
                .strArgTaskStartTime = Left(.strArgTaskStartTime, 3) & "30"
            End If
            .intDBType = G_CON_BATCH_DB_TYPE
        End If
    End With
    
    
    '========== ログ出力(TXT) ==========
    If aptypePgInfo.blnTaskStartFlg Then
        Call asPutLog("Main", "タスク起動")
        Call asPutLog("Main", "　起動時間[" & aptypePgInfo.strArgTaskStartTime & "]")
    Else
        Call asPutLog("Main", "ASP起動")
        Call asPutLog("Main", "　SESSIONID[" & aptypePgInfo.strArgSessionID & "]")
        Call asPutLog("Main", "　作成日時[" & aptypePgInfo.strArgCreateDate & "]")
    End If
    
    
    '----------------------------------------------
    '　処理開始準備
    '----------------------------------------------
    'データベース接続
    If Not (cfConnectDatabase2(aptypePgInfo.intDBType)) Then
        '========== エラーログ出力(TXT) ==========
        Call asPutErrLog("Main", "ﾃﾞｰﾀﾍﾞｰｽ接続ｴﾗｰ")
        Exit Sub
    End If
    
    'ﾀｲﾑｱｳﾄ時間を設定
    adoConn.CommandTimeout = G_CON_DB_TIMEOUT_MINUTE
    
    'L_ﾒｰﾙ送信先ｱﾄﾞﾚｽを取得
    Call cDaoGetData("M_ｺﾝﾄﾛｰﾙ", "ASP担当ﾒｰﾙｱﾄﾞﾚｽ", "ID=1", apstrMailToAdd)
    
    'ﾃﾞｰﾀ送信ﾌｧｲﾙﾊﾟｽ取得
    Call cDaoGetData("M_ｺﾝﾄﾛｰﾙ", "ﾃﾞｰﾀ送信ﾌｧｲﾙﾊﾟｽ", "ID=1", aptypePgInfo.strSendFilePath)
    
    'W_処理状況を作成
    If Not afInsertProcStatus(aptypePgInfo) Then
        xstrErrMsg = "処理状況作成ｴﾗｰ"
        GoTo ErrorHandler   '▽▽ エラー処理へ ▽▽
    End If
    
    
    
    '----------------------------------------------
    '　処理対象ﾊﾟﾀｰﾝ情報の一覧を取得
    '----------------------------------------------
    '取得処理実行
    If Not afSelectTargetPatternList(aptypePgInfo, aplngTargetPatternCnt, aparrTargetPatternTbl) Then
        xstrErrMsg = "抽出条件取得ｴﾗｰ"
        GoTo ErrorHandler   '▽▽ エラー処理へ ▽▽
    End If
    'ASP起動の場合、処理対象ﾊﾟﾀｰﾝがなければエラー
    If (aptypePgInfo.blnTaskStartFlg = False) And (aplngTargetPatternCnt = 0) Then
        xintErrStatus = G_CON_STATUS_MST_DEL
        xstrErrMsg = "指定DLﾊﾟﾀｰﾝが存在しません"
        GoTo ErrorHandler   '▽▽ エラー処理へ ▽▽
    End If
    
    
    '========== 処理状況更新(10%) ==========
    If Not afUpdateProcStatus(aptypePgInfo, 10) Then
        xstrErrMsg = "処理状況更新ｴﾗｰ"
        GoTo ErrorHandler   '▽▽ エラー処理へ ▽▽
    End If
    
    
    
    '----------------------------------------------
    '　処理対象ﾊﾟﾀｰﾝ毎にループして処理を行う(対象ﾊﾟﾀｰﾝが存在する場合のみ)
    '----------------------------------------------
    If aplngTargetPatternCnt > 0 Then
        
        '========== ログ出力(TXT) ==========
        Call asPutLog("Main", "ﾊﾟﾀｰﾝ別ﾙｰﾌﾟ処理開始")
        
        'ループ用変数の初期化
        apblnLoopErrFlg = False
        
        
        '▼▽▼▽▼▽▼ ループ処理開始 ▼▽▼▽▼▽▼
        '　※ ループ中の処理でエラーになった場合、エラー変数に必要な情報を代入し『NextLabel』へGoToする
        '　　　　xstrErrMsg    : エラー内容
        '　　　　xintErrStatus : 処理ｽﾃｰﾀｽ(未入力時通常エラー)
        For xIdx = 0 To (aplngTargetPatternCnt - 1)
            
            '========== ログ出力(TXT) ==========
            Call asPutLog("Main", "処理対象ﾊﾟﾀｰﾝ情報")
            Call asPutLog("Main", "　ﾊﾟﾀｰﾝID  : " & aparrTargetPatternTbl(xIdx).lngPatternID)
            Call asPutLog("Main", "　ﾊﾟﾀｰﾝ名  : " & aparrTargetPatternTbl(xIdx).strPatternName)
            
            
            '処理変数の初期化
            aparrTargetPatternTbl(xIdx).blnFlgSuccess = False
            aparrTargetPatternTbl(xIdx).strErrMsg = ""
            
            
            '☆ 作業用フォルダの設定
            If aptypePgInfo.blnTaskStartFlg Then
                'タスク起動時
                aparrTargetPatternTbl(xIdx).strWorkPath = apstrFDBOutputPath
            Else
                'ASP起動時(同時実行を考慮)
                aparrTargetPatternTbl(xIdx).strWorkPath = apstrFDBOutputPath _
                                                        & aptypePgInfo.strArgSessionID _
                                                        & Format(Now(), "yyyymmddhhnnss")
            End If
            
            
            '☆ 作業用フォルダの作成
            Call afDeleteFolder(aparrTargetPatternTbl(xIdx).strWorkPath)
            If Not afCreateFolder(aparrTargetPatternTbl(xIdx).strWorkPath) Then
                'エラー
                xstrErrMsg = "作業用ﾌｫﾙﾀﾞ作成ｴﾗｰ[" & aparrTargetPatternTbl(xIdx).strWorkPath & "]"
                GoTo NextLabel  '▽次データへ▽
            End If
            
            '========== 処理状況更新(20%) ==========
            If Not afUpdateProcStatus(aptypePgInfo, 20) Then
                xstrErrMsg = "処理状況更新ｴﾗｰ"
                GoTo NextLabel  '▽次データへ▽
            End If
            
            
            '☆ 商品情報抽出に必要な条件設定を取得する
            If Not afSelectWhereCondition(aparrTargetPatternTbl(xIdx) _
                                    , aparrWhereConditionTbl _
                                    , apintWhereConditionCnt_Maker _
                                    , aparrWhereConditionTbl_Maker _
                                    , apintWhereConditionCnt_JICFS _
                                    , aparrWhereConditionTbl_JICFS _
                                    , apintWhereConditionCnt_Allergen _
                                    , aparrWhereConditionTbl_Allergen _
                                    , apintWhereConditionCnt_Chiku _
                                    , aparrWhereConditionTbl_Chiku _
                                    , apintWhereConditionCnt_Gyotai _
                                    , aparrWhereConditionTbl_Gyotai _
                                    , apintWhereConditionCnt_Tenpo _
                                    , aparrWhereConditionTbl_Tenpo _
                                    , apintWhereConditionCnt_Bumon _
                                    , aparrWhereConditionTbl_Bumon) Then
                'エラ－
                xstrErrMsg = "抽出対象商品の検索条件取得処理ｴﾗｰ"
                GoTo NextLabel  '▽次データへ▽
            End If
            
            
            '========== 処理状況更新(30%) ==========
            If Not afUpdateProcStatus(aptypePgInfo, 30) Then
                xstrErrMsg = "処理状況更新ｴﾗｰ"
                GoTo NextLabel  '▽次データへ▽
            End If
            
            '☆ 抽出対象商品をワークに登録する
            'Rev 14.7.29 edit start
            apblnWkDelFlg = False
            ' - not(参照対象=食材 AND 関連付=無) の場合、商品情報主体のデータを取得する
            If Not aparrTargetPatternTbl(xIdx).blnFlgWkData Then
                If Not afCreateWkFDBData(aparrTargetPatternTbl(xIdx)) Then
                    'エラ－
                    xstrErrMsg = "抽出商品のﾜｰｸ登録処理ｴﾗｰ"
                    GoTo NextLabel  '▽次データへ▽
                End If
            Else
                If Not (aparrWhereConditionTbl(G_CON_WHERE_REF_TARGET, 0) = "1" And aparrWhereConditionTbl(G_CON_WHERE_RELATION, 0) = "1") Then
                    If Not afCreateWkFDBData(aparrTargetPatternTbl(xIdx)) Then
                        'エラ－
                        xstrErrMsg = "抽出商品のﾜｰｸ登録処理ｴﾗｰ"
                        GoTo NextLabel  '▽次データへ▽
                    End If
                End If
                'Rev 14.7.29 add start
                If aparrWhereConditionTbl(G_CON_WHERE_REF_TARGET, 0) = "1" And aparrWhereConditionTbl(G_CON_WHERE_RELATION, 0) <> "0" Then
                ' - 参照対象=食材 AND 関連付<>有 の場合、商品情報と関連付いていない食材データを取得する
                    If Not afCreateWkFOODData(aparrTargetPatternTbl(xIdx)) Then
                        'エラ－
                        xstrErrMsg = "抽出食材のﾜｰｸ登録処理ｴﾗｰ"
                        GoTo NextLabel  '▽次データへ▽
                    End If
                End If
                'Rev 14.7.29 add end
            End If
            
            
            '========== 処理状況更新(35%) ==========
            If Not afUpdateProcStatus(aptypePgInfo, 35) Then
                xstrErrMsg = "処理状況更新ｴﾗｰ"
                GoTo NextLabel  '▽次データへ▽
            End If
            
            
            '★★★ 以下の処理は抽出対象商品データが存在する場合のみ実行する ★★★
            If aparrTargetPatternTbl(xIdx).lngTargetFoodInfoCnt > 0 Then
                
                '========== ログ出力(TXT) ==========
                Call asPutLog("Main", "抽出対象商品データ件数 ： " & aparrTargetPatternTbl(xIdx).lngTargetFoodInfoCnt & "[件]")
                
                
                '☆ ASP起動の場合、抽出対象制限件数をオーバーしていればエラー
                If (aptypePgInfo.blnTaskStartFlg = False) And (apstrFDBDataCntLimit <> "") Then
                    If CLng(apstrFDBDataCntLimit) < aparrTargetPatternTbl(xIdx).lngTargetFoodInfoCnt Then
                        xintErrStatus = G_CON_STATUS_CNT_LIMIT
                        xstrErrMsg = "DL可能最大商品数をオーバーしています"
                        GoTo ErrorHandler   '▽▽ エラー処理へ ▽▽
                    End If
                End If
                
                '========== 処理状況更新(40%) ==========
                If Not afUpdateProcStatus(aptypePgInfo, 40) Then
                    xstrErrMsg = "処理状況更新ｴﾗｰ"
                    GoTo NextLabel  '▽次データへ▽
                End If
                
                
                '☆ DL項目一覧を取得する(店舗によるASP起動時の非公開項目を考慮する)
                If Not afSetOutputFileInfo(aparrTargetPatternTbl(xIdx)) Then
                    'エラ－
                    xstrErrMsg = "出力対象項目の取得処理ｴﾗｰ"
                    GoTo NextLabel  '▽次データへ▽
                End If
                
                '========== 処理状況更新(45%) ==========
                If Not afUpdateProcStatus(aptypePgInfo, 45) Then
                    xstrErrMsg = "処理状況更新ｴﾗｰ"
                    GoTo NextLabel  '▽次データへ▽
                End If
                
                
                '☆ ワーク登録商品を元に必要な商品情報を取得する
                If Not afSelectFoodInfoData(aparrTargetPatternTbl(xIdx), aparrWhereConditionTbl, aparrOutputFileInfo) Then
                    'エラ－
                    xstrErrMsg = "商品情報取得処理ｴﾗｰ"
                    GoTo NextLabel  '▽次データへ▽
                End If
                
                '========== 処理状況更新(50%) ==========
                If Not afUpdateProcStatus(aptypePgInfo, 50) Then
                    xstrErrMsg = "処理状況更新ｴﾗｰ"
                    GoTo NextLabel  '▽次データへ▽
                End If
                
                
                '☆ ファイル出力処理実行
                If Not afCreateOutputFile(aparrTargetPatternTbl(xIdx), aparrOutputFileInfo) Then
                    'エラ－
                    xstrErrMsg = "ﾌｧｲﾙ書出し処理ｴﾗｰ"
                    GoTo NextLabel  '▽次データへ▽
                End If
                
                '========== 処理状況更新(60%) ==========
                If Not afUpdateProcStatus(aptypePgInfo, 60) Then
                    xstrErrMsg = "処理状況更新ｴﾗｰ"
                    GoTo NextLabel  '▽次データへ▽
                End If
                
                
                '☆ 画像・添付ファイル出力処理
                If Not (afCreatePictureFile(0, aparrTargetPatternTbl(xIdx))) Then
                    'エラ－
                    xstrErrMsg = "画像・その他ﾌｧｲﾙ出力ｴﾗｰ"
                    GoTo NextLabel  '▽次データへ▽
                End If
                If (aparrTargetPatternTbl(xIdx).intDLUserKigyoKbn = 3) Or (aparrTargetPatternTbl(xIdx).intDLUserKigyoKbn = 4) Then
                    'DL者が企業ﾕｰｻﾞの場合、企業情報のファイル出力も行う
                    If Not (afCreatePictureFile(1, aparrTargetPatternTbl(xIdx))) Then
                        'エラ－
                        xstrErrMsg = "画像・その他ﾌｧｲﾙ出力ｴﾗｰ"
                        GoTo NextLabel  '▽次データへ▽
                    End If
                End If
                
                '========== 処理状況更新(70%) ==========
                If Not afUpdateProcStatus(aptypePgInfo, 70) Then
                    xstrErrMsg = "処理状況更新ｴﾗｰ"
                    GoTo NextLabel  '▽次データへ▽
                End If
                
                
                '☆ ファイル圧縮処理実行
                If Not afCompressFilesToLZH(aptypePgInfo, aparrTargetPatternTbl(xIdx)) Then
                    'エラー
                    xstrErrMsg = "ﾌｧｲﾙ圧縮処理ｴﾗｰ"
                    GoTo NextLabel  '▽次データへ▽
                End If
            
            Else
                '抽出対象商品がない場合
                
                '========== ログ出力(TXT) ==========
                Call asPutLog("Main", "抽出対象商品が存在しませんでした")
                
                If aptypePgInfo.blnTaskStartFlg = False Then
                    'ASP起動の場合、処理を中断する
                    '========== 処理状況更新 ==========
                    Call afUpdateProcStatus(aptypePgInfo, G_CON_STATUS_NODATA)
                    'データベース切断
                    Call cfCloseDatabase
                    '処理終了
                    Exit Sub
                End If
            End If
            
            '========== 処理状況更新(80%) ==========
            If Not afUpdateProcStatus(aptypePgInfo, 80) Then
                xstrErrMsg = "処理状況更新ｴﾗｰ"
                GoTo NextLabel  '▽次データへ▽
            End If
            
            
            '☆ ﾀﾞｳﾝﾛｰﾄﾞ履歴登録
            If Not afInsertDownloadHistory(aptypePgInfo, aparrTargetPatternTbl(xIdx)) Then
                'エラー
                xstrErrMsg = "ﾀﾞｳﾝﾛｰﾄﾞ履歴登録処理ｴﾗｰ"
                GoTo NextLabel  '▽次データへ▽
            End If
            
            
            '========== 処理状況更新(85%) ==========
            If Not afUpdateProcStatus(aptypePgInfo, 85) Then
                xstrErrMsg = "処理状況更新ｴﾗｰ"
                GoTo NextLabel  '▽次データへ▽
            End If
            
            
            '☆ ﾜｰｸﾃﾞｰﾀの場合、対象ﾊﾟﾀｰﾝのﾃﾞｰﾀを削除
            If Not afDeletePatternWkData(aparrTargetPatternTbl(xIdx)) Then
                'エラー
                xstrErrMsg = "ﾜｰｸﾊﾟﾀｰﾝﾃﾞｰﾀ削除ｴﾗｰ"
                GoTo NextLabel  '▽次データへ▽
            End If
            
            
            '========== 処理状況更新(90%) ==========
            If Not afUpdateProcStatus(aptypePgInfo, 90) Then
                xstrErrMsg = "処理状況更新ｴﾗｰ"
                GoTo NextLabel  '▽次データへ▽
            End If
            
            
            '☆ FDB抽出管理ﾃﾞｰﾀの更新
            If Not afUpdateConditionManage(aptypePgInfo, aparrTargetPatternTbl(xIdx), aptypePgInfo.strPgStartTime) Then
                'エラー
                xstrErrMsg = "FDB抽出管理ﾃﾞｰﾀ更新ｴﾗｰ"
                GoTo NextLabel  '▽次データへ▽
            End If
            
            
            '========== 処理状況更新(95%) ==========
            If Not afUpdateProcStatus(aptypePgInfo, 95) Then
                xstrErrMsg = "処理状況更新ｴﾗｰ"
                GoTo NextLabel  '▽次データへ▽
            End If
            
            
            '該当ﾊﾟﾀｰﾝの処理が正常に終了
            aparrTargetPatternTbl(xIdx).blnFlgSuccess = True
            
NextLabel:  '←←←←← ラベル：次データへ進む
            
            'エラーの場合、エラー処理を実行
            If Not aparrTargetPatternTbl(xIdx).blnFlgSuccess Then
                If aptypePgInfo.blnTaskStartFlg Then
                    'タスク起動の場合、次パターンの処理へ移行する
                    apblnLoopErrFlg = True
                    '========== ログ出力(TXT) ==========
                    Call asPutLog("Main", xstrErrMsg & ":次ﾃﾞｰﾀ処理へ")
                    '========== エラーログ出力(TXT) ==========
                    Call asPutErrLog("Main", xstrErrMsg)
                    Call asPutErrLog("Main", IIf(Err.Description = "", dbErrDescription, Err.Description))
                    'エラーメッセージ設定
                    aparrTargetPatternTbl(xIdx).strErrMsg = IIf(Err.Description = "", dbErrDescription, Err.Description)
                Else
                    'ASP起動の場合、処理を終了する
                    GoTo ErrorHandler   '▽▽ エラー処理へ ▽▽
                End If
            End If
            
            'タスク起動の場合、作業用フォルダを削除
            If aptypePgInfo.blnTaskStartFlg Then
                Call afDeleteFolder(aparrTargetPatternTbl(xIdx).strWorkPath)
            End If
            
            'エラークリア
            Err = 0
            dbErrDescription = ""
            xstrErrMsg = ""
            xintErrStatus = 0
            
            
        Next
        '▲△▲△▲△▲ ループ処理ここまで ▲△▲△▲△▲
        
        
        '========== ログ出力(TXT) ==========
        Call asPutLog("Main", "ﾊﾟﾀｰﾝ別ﾙｰﾌﾟ処理終了")
        
    Else
        '========== ログ出力(TXT) ==========
        Call asPutLog("Main", "処理対象ﾊﾟﾀｰﾝ無し")
    End If
    
    
    '========== 処理状況更新(100%) ==========
    Call afUpdateProcStatus(aptypePgInfo, 100)
    
    
    '----------------------------------------------
    '　終了処理
    '----------------------------------------------
    'PG終了時間を設定
    aptypePgInfo.strPgEndTime = Format(Now, "yyyy/mm/dd hh:nn:ss")
    
    '========== ログ出力(DB) ==========
    If Not apblnLoopErrFlg Then
        Call asInsertBatchLog("正常終了")
    Else
        Call asInsertBatchLog("異常終了")
    End If
    '========== ログ出力(MAIL) ==========
    Call asOutputLMailLog
    '========== ログ出力(TXT) ==========
    Call asPutLog("Main", "処理終了")
    
    'データベース切断
    Call cfCloseDatabase
    
    
    '正常終了
    Exit Sub
    
ErrorHandler: '←←←←← ラベル：エラー処理
    
    'PG終了時間を設定
    aptypePgInfo.strPgEndTime = Format(Now, "yyyy/mm/dd hh:nn:ss")
    
    '========== エラーログ出力(DB) ==========
    Call asInsertBatchLog("異常終了")
    '========== エラーログ出力(MAIL) ==========
    Call asOutputLMailAbortErrLog
    '========== エラーログ出力(TXT) ==========
    Call asPutErrLog("Main", xstrErrMsg)
    Call asPutLog("Main", "エラー終了：" & xstrErrMsg)
    '========== 処理状況更新 ==========
    If xintErrStatus = 0 Then
        xintErrStatus = G_CON_STATUS_ERR
    End If
    Call afUpdateProcStatus(aptypePgInfo, xintErrStatus)
    
    'データベース切断
    Call cfCloseDatabase

End Sub


Private Function afCreateWkFDBData(vtypePatternData As TYPE_PATTERN_DATA) As Boolean
'************************************************************************
'*  関数名    : afCreateWkFDBData
'*  機能概要  : 抽出対象の商品情報一覧をワークデータに作成する
'*  引数　　　: vtypePatternData : 対象DLﾊﾟﾀｰﾝ情報
'*  戻り値　　: True:成功 False:失敗
'*  備考      :
'*  更新履歴  : 2009/11/17 Ver 001 版数を001とする By 鈴木
'*            : 2010/09/16 Ver 002 PB/NB公開設定 By 樋野
'*            : 2012/01/30 Ver 003 速度アップのためワークテーブルへの中間データ登録を廃止しサブクエリ化 By 酒匂
'*            : Rev 20.11.27 No.165 食の安心情報サービスへのアレルゲン一覧表の機能追加（s-1037） by 鈴木
'************************************************************************
    Dim xblnResult As Boolean
    Dim xintDLUserKigyouKbn As Integer
    
    afCreateWkFDBData = False
    
    
    '========== ログ出力(TXT) ==========
    Call asPutLog("afCreateWkFDBData", "検索対象データのワーク登録処理開始")
    
    
    '----------------------------------------------
    '　ワーク作成用の変数設定
    '----------------------------------------------
    'セッションID
    If aptypePgInfo.blnTaskStartFlg Then
        'ﾀｽｸ起動の場合 ⇒ ﾌﾟﾛｸﾞﾗﾑIDを利用
        vtypePatternData.strWkSessionId = G_CON_PROGRAM_ID
    Else
        'ASP起動の場合 ⇒ DLﾊﾟﾀｰﾝをﾜｰｸに登録した際のIDを利用
        vtypePatternData.strWkSessionId = aptypePgInfo.strArgSessionID
    End If
'    '作成日時
    If vtypePatternData.blnFlgWkData Then
        'ﾜｰｸﾃﾞｰﾀの場合 ⇒ 後でもう一度ﾜｰｸﾃﾞｰﾀを作成するので異なる作成日時を利用する
        'vtypePatternData.strWkCreateDate = G_CON_WK_TEMP_CREATE_DATE
        vtypePatternData.strWkCreateDate = Format(DateAdd("s", -1, CDate(aptypePgInfo.strPgStartTime)), "yyyy/MM/dd HH:mm:ss")
        vtypePatternData.strSearchedWkCreateDate = aptypePgInfo.strPgStartTime
    Else
        'ﾏｽﾀﾃﾞｰﾀの場合 ⇒ PG開始時間を設定
        vtypePatternData.strWkCreateDate = aptypePgInfo.strPgStartTime
        vtypePatternData.strSearchedWkCreateDate = aptypePgInfo.strPgStartTime
    End If
    'DL者企業区分
    Select Case vtypePatternData.intDLUserKigyoKbn
        Case 3, 4
            xintDLUserKigyouKbn = 3
        Case Else
            xintDLUserKigyouKbn = vtypePatternData.intDLUserKigyoKbn
    End Select
    
    
    '----------------------------------------------
    '　キー重複回避のためワークデータを削除
    '----------------------------------------------
    'Rev 14.7.29 edit ワーク未削除の場合のみ処理実施
    If Not apblnWkDelFlg Then
        If Not afDeleteWkFDBData(vtypePatternData.strWkSessionId, vtypePatternData.strWkCreateDate) Then
            Exit Function
        End If
        If Not afDeleteWkFDBData(vtypePatternData.strWkSessionId, vtypePatternData.strSearchedWkCreateDate) Then
            Exit Function
        End If
        apblnWkDelFlg = True
    End If
    
    
    '----------------------------------------------
    '　検索対象データをワークに登録する(サブクエリ使用)
    '----------------------------------------------
    
    'ワークデータ作成実行(DL者の企業区分に応じて商品情報の取得法を変える)
    If Not afInsertSearchWkFDBData(xintDLUserKigyouKbn _
                                    , aptypePgInfo _
                                    , vtypePatternData _
                                    , aparrWhereConditionTbl _
                                    , apintWhereConditionCnt_Maker _
                                    , aparrWhereConditionTbl_Maker _
                                    , apintWhereConditionCnt_JICFS _
                                    , aparrWhereConditionTbl_JICFS _
                                    , apintWhereConditionCnt_Allergen _
                                    , aparrWhereConditionTbl_Allergen _
                                    , apintWhereConditionCnt_Chiku _
                                    , aparrWhereConditionTbl_Chiku _
                                    , apintWhereConditionCnt_Gyotai _
                                    , aparrWhereConditionTbl_Gyotai _
                                    , apintWhereConditionCnt_Tenpo _
                                    , aparrWhereConditionTbl_Tenpo _
                                    , apintWhereConditionCnt_Bumon _
                                    , aparrWhereConditionTbl_Bumon) Then
        'エラー
        Exit Function
    End If
    'DL者が企業ﾕｰｻﾞの場合、企業登録情報取得のためもう一度処理を実行
    If (xintDLUserKigyouKbn = 3) Then
        If Not afInsertSearchWkFDBData(4 _
                                    , aptypePgInfo _
                                    , vtypePatternData _
                                    , aparrWhereConditionTbl _
                                    , apintWhereConditionCnt_Maker _
                                    , aparrWhereConditionTbl_Maker _
                                    , apintWhereConditionCnt_JICFS _
                                    , aparrWhereConditionTbl_JICFS _
                                    , apintWhereConditionCnt_Allergen _
                                    , aparrWhereConditionTbl_Allergen _
                                    , apintWhereConditionCnt_Chiku _
                                    , aparrWhereConditionTbl_Chiku _
                                    , apintWhereConditionCnt_Gyotai _
                                    , aparrWhereConditionTbl_Gyotai _
                                    , apintWhereConditionCnt_Tenpo _
                                    , aparrWhereConditionTbl_Tenpo _
                                    , apintWhereConditionCnt_Bumon _
                                    , aparrWhereConditionTbl_Bumon) Then
            'エラー
            Exit Function
        End If
    End If
    
    'Rev 14.7.29 add start
    '不要データの削除
    If vtypePatternData.blnFlgWkData Then
        '関連付:有 の場合、WM_FDB商品情報.業者CD is null のデータを削除する
        If aparrWhereConditionTbl(G_CON_WHERE_RELATION, 0) = "0" Then
            If Not afDeleteWkFoodData(vtypePatternData.strWkSessionId, vtypePatternData.strSearchedWkCreateDate) Then Exit Function
        End If
        '参照対象:食材 かつ 関連付:全て の場合、WM_FDB商品情報.業者食材CD is null のデータを削除する
        If aparrWhereConditionTbl(G_CON_WHERE_REF_TARGET, 0) = "1" And aparrWhereConditionTbl(G_CON_WHERE_RELATION, 0) = "2" Then
            If Not afDeleteWkFoodData2(vtypePatternData.strWkSessionId, vtypePatternData.strSearchedWkCreateDate) Then Exit Function
        End If
        '商品情報登録元 のチェック内容に応じて処理（店舗区分 <> メーカー の場合のみ）
        If aparrWhereConditionTbl(G_CON_WHERE_COM_TYPE, 0) <> "6" Then
            If Not afDeleteWkFDBData2(vtypePatternData.strWkSessionId, vtypePatternData.strSearchedWkCreateDate, aparrWhereConditionTbl) Then
                Exit Function
            End If
        End If
    End If
    'Rev 14.7.29 add end
    
    '----------------------------------------------
    '　出力対象商品の件数を取得する
    '----------------------------------------------
    With vtypePatternData
        If Not afSelectWkDataCnt(.strWkSessionId, .strSearchedWkCreateDate, .lngTargetFoodInfoCnt) Then
            'エラー
            Exit Function
        End If
    End With
    
    '正常終了
    afCreateWkFDBData = True
End Function


Private Function afCreateWkFOODData(vtypePatternData As TYPE_PATTERN_DATA) As Boolean
'************************************************************************
'*  関数名    : afCreateWkFOODData
'*  機能概要  : 抽出対象の食材情報をワークデータに作成する
'*  引数　　　: vtypePatternData : 対象DLﾊﾟﾀｰﾝ情報
'*  戻り値　　: True:成功 False:失敗
'*  備考      :
'*  更新履歴　: Rev 14.7.29  食の安心２次対応 by 土井
'************************************************************************
    Dim xblnResult As Boolean
    Dim xintDLUserKigyouKbn As Integer
    
    afCreateWkFOODData = False
    
    '========== ログ出力(TXT) ==========
    Call asPutLog("afCreateWkFOODData", "検索対象データのワーク登録処理開始(食材)")
       
    '----------------------------------------------
    '　ワーク作成用の変数設定
    '----------------------------------------------
    'セッションID
    If aptypePgInfo.blnTaskStartFlg Then
        'ﾀｽｸ起動の場合 ⇒ ﾌﾟﾛｸﾞﾗﾑIDを利用
        vtypePatternData.strWkSessionId = G_CON_PROGRAM_ID
    Else
        'ASP起動の場合 ⇒ DLﾊﾟﾀｰﾝをﾜｰｸに登録した際のIDを利用
        vtypePatternData.strWkSessionId = aptypePgInfo.strArgSessionID
    End If
    '作成日時
    If vtypePatternData.blnFlgWkData And Not apblnWkDelFlg Then
        'ﾜｰｸﾃﾞｰﾀの場合 ⇒ 後でもう一度ﾜｰｸﾃﾞｰﾀを作成するので異なる作成日時を利用する
        vtypePatternData.strWkCreateDate = Format(DateAdd("s", -1, CDate(aptypePgInfo.strPgStartTime)), "yyyy/MM/dd HH:mm:ss")
        vtypePatternData.strSearchedWkCreateDate = aptypePgInfo.strPgStartTime
    ElseIf Not apblnWkDelFlg Then
        'ﾏｽﾀﾃﾞｰﾀの場合 ⇒ PG開始時間を設定
        vtypePatternData.strWkCreateDate = aptypePgInfo.strPgStartTime
        vtypePatternData.strSearchedWkCreateDate = aptypePgInfo.strPgStartTime
    End If
    'DL者企業区分
    Select Case vtypePatternData.intDLUserKigyoKbn
        Case 3, 4
            xintDLUserKigyouKbn = 3
        Case Else
            xintDLUserKigyouKbn = vtypePatternData.intDLUserKigyoKbn
    End Select
    
    
    '----------------------------------------------
    '　キー重複回避のためワークデータを削除(ワーク未削除の場合のみ処理実施)
    '----------------------------------------------
    If Not apblnWkDelFlg Then
        If Not afDeleteWkFDBData(vtypePatternData.strWkSessionId, vtypePatternData.strWkCreateDate) Then
            Exit Function
        End If
        If Not afDeleteWkFDBData(vtypePatternData.strWkSessionId, vtypePatternData.strSearchedWkCreateDate) Then
            Exit Function
        End If
    End If
    
    '----------------------------------------------
    '　検索対象データをワークに登録する(サブクエリ使用)
    '----------------------------------------------
    '商品情報と関連付いていない食材情報を取得する
    If Not afInsertSearchWkFoodData(aptypePgInfo _
                                    , vtypePatternData _
                                    , aparrWhereConditionTbl _
                                    , apintWhereConditionCnt_Chiku _
                                    , aparrWhereConditionTbl_Chiku _
                                    , apintWhereConditionCnt_Gyotai _
                                    , aparrWhereConditionTbl_Gyotai _
                                    , apintWhereConditionCnt_Tenpo _
                                    , aparrWhereConditionTbl_Tenpo _
                                    , apintWhereConditionCnt_Bumon _
                                    , aparrWhereConditionTbl_Bumon) Then
        'エラー
        Exit Function
    End If
    
    '----------------------------------------------
    '　出力対象商品の件数を取得する
    '----------------------------------------------
    With vtypePatternData
        If Not afSelectWkDataCnt(.strWkSessionId, .strSearchedWkCreateDate, .lngTargetFoodInfoCnt) Then
            'エラー
            Exit Function
        End If
    End With
    
    '正常終了
    afCreateWkFOODData = True
End Function


Private Function afSetOutputFileInfo(vtypePatternData As TYPE_PATTERN_DATA) As Boolean
'************************************************************************
'*  関数名    : Private Function afSetOutputFileInfo As Boolean
'*  版数      : 002
'*  機能概要  : 出力ﾌｧｲﾙ情報の設定
'*  引数　　　: vtypePatternData : 対象DLﾊﾟﾀｰﾝ情報
'*  戻り値　　: True:成功 False:失敗
'*  備考      :
'*  更新履歴　: 2009/11/17 Ver 001 版数を001とする By 鈴木
'*　　　　　　: 2010/09/16 Ver 002 食材情報追加対応 By 樋野
'************************************************************************
    Dim xIdx As Integer
    Dim xJdx As Integer
    Dim xintOutputFileNum As Integer
    Dim xstrTemp As String
    Dim xblnIsSameName As Boolean
    
    afSetOutputFileInfo = False
    
    '========== ログ出力(TXT) ==========
    Call asPutLog("afSetOutputFileInfo", "出力ﾌｧｲﾙ情報の設定処理開始")
    
    '出力ﾌｧｲﾙ情報保持変数のクリア
    Erase aparrOutputFileInfo
    xintOutputFileNum = 0
    
    'ﾏｽﾀ区分ごとに出力情報変数にセット
    For xIdx = 0 To 9
        
        '対象ﾏｽﾀ区分の出力ﾌｧｲﾙ名を取得
        Select Case xIdx
            Case G_CON_INFO_CATEGORY_GOODS:    xstrTemp = vtypePatternData.strFileName_Info
            Case G_CON_INFO_CATEGORY_ITF:      xstrTemp = vtypePatternData.strFileName_ITF
            Case G_CON_INFO_CATEGORY_UCHIWAKE: xstrTemp = vtypePatternData.strFileName_Uchi
            Case G_CON_INFO_CATEGORY_IMAGE:    xstrTemp = vtypePatternData.strFileName_Tenpu
            Case G_CON_INFO_CATEGORY_SYOKUZAI: xstrTemp = vtypePatternData.strFileName_Syoku    'Ins 10.09.16
            Case Else:                         xstrTemp = ""
        End Select
        
        If xstrTemp <> "" Then
        
            '対象ﾏｽﾀ区分の出力ﾌｧｲﾙ名と同名ﾌｧｲﾙの出力情報があるかチェック
            xblnIsSameName = False
            If xintOutputFileNum > 0 Then
                For xJdx = 0 To UBound(aparrOutputFileInfo)
                    If aparrOutputFileInfo(xJdx).strFileName = xstrTemp Then
                        '同名ﾌｧｲﾙが存在する場合、対象ﾏｽﾀ区分を出力対象に含める
                        aparrOutputFileInfo(xJdx).strOutputMstKbnCsv = aparrOutputFileInfo(xJdx).strOutputMstKbnCsv & "," & CStr(xIdx)
                        xblnIsSameName = True
                    End If
                Next
            End If
            
            '同名ﾌｧｲﾙの出力情報が存在しなかった場合、別の出力ﾌｧｲﾙ情報を作成
            If Not xblnIsSameName Then
                ReDim Preserve aparrOutputFileInfo(xintOutputFileNum)
                With aparrOutputFileInfo(xintOutputFileNum)
                    .strFileName = xstrTemp
                    .intFileType = vtypePatternData.intFileFormat
                    .strOutputMstKbnCsv = CStr(xIdx)
                    .intItemCnt = 0
                    Erase .arrItem
                End With
                '出力ﾌｧｲﾙ情報件数をｶｳﾝﾄｱｯﾌﾟ
                xintOutputFileNum = xintOutputFileNum + 1
            End If
        
        End If
        
    Next
    
    '出力ﾌｧｲﾙ情報別に出力項目一覧を取得
    For xIdx = 0 To UBound(aparrOutputFileInfo)
        If Not afSelectPatternItemList(vtypePatternData, aparrOutputFileInfo(xIdx)) Then
            'エラー
            Exit Function
        End If
    Next
    
    '正常終了
    afSetOutputFileInfo = True
End Function



'■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■
'                        L_メール出力
'■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■

Private Sub asPutLMailMessage(index As Integer, ByRef arrstrData() As String, strMsg As String)
'************************************************************************
'*  関数名      : Private Sub asPutLMailMessage()
'*  版数        : 001
'*  機能概要    : L_ﾒｰﾙ出力用文字配列に指定文字列を追加する
'*  引数        : index      : 行数
'*              : arrstrData : 文字配列
'*              : strMsg     : メッセージ文字列
'*  戻り値      : なし
'*  備考        :
'*  更新履歴    : 2009/04/24 新規作成 by Suzuki
'************************************************************************
    '項目の設定
    arrstrData(0, index) = G_CON_PROGRAM_ID 'ﾌﾟﾛｸﾞﾗﾑID
    arrstrData(1, index) = apstrMailToAdd   'ﾒｰﾙｱﾄﾞﾚｽ
    arrstrData(2, index) = ""               'ﾌｧｲﾙ名
    arrstrData(3, index) = index            '行番号
    arrstrData(4, index) = ""               '企業名
    arrstrData(5, index) = ""               '営業所名
    arrstrData(6, index) = strMsg           'メッセージ
End Sub

Private Sub asOutputLMailLog()
'************************************************************************
'*  関数名      : Private Sub asOutputLMailLog()
'*  版数        : 001
'*  機能概要    : L_ﾒｰﾙにログを出力
'*  引数        : 無し
'*  戻り値      : なし
'*  備考        :
'*  更新履歴    : 2009/04/24 新規作成 by Suzuki
'************************************************************************
    Dim xIdx     As Integer
    Dim xTempMsg As String
    
    'ASP起動の場合、処理を抜ける
    If Not aptypePgInfo.blnTaskStartFlg Then Exit Sub
    
    '========== ログ出力(TXT) ==========
    Call asPutLog("asOutputLMailLog", "Lメール出力(正常終了)")
    
    
    '配列確保(ヘッダ行数 + 明細行数(抽出ﾊﾟﾀｰﾝ数) + フッタ行数 - 1)
    Erase agstrLogData
    ReDim agstrLogData(6, aplngTargetPatternCnt + 2)
    
    'ヘッダ文章書出し
    If Not apblnLoopErrFlg Then
        'ループ処理中のエラー無し → 正常終了
        Call asPutLMailMessage(0, agstrLogData, "～商品情報抽出_正常終了～")
    Else
        'ループ処理中のエラーあり → 異常終了
        Call asPutLMailMessage(0, agstrLogData, "～商品情報抽出_異常終了～")
    End If
    
    '明細(処理結果)書出し
    If aplngTargetPatternCnt <> 0 Then
        '処理対象ﾊﾟﾀｰﾝが存在する場合
        For xIdx = 0 To (aplngTargetPatternCnt - 1)
            With aparrTargetPatternTbl(xIdx)
                xTempMsg = ""
                If .blnFlgSuccess Then
                    'ファイル出力処理成功
                    xTempMsg = xTempMsg & "(パターン名)" & .lngPatternID & "：" & .strPatternName
                    xTempMsg = xTempMsg & "(出力ファイル名)" & .strOutputFileName
                    xTempMsg = xTempMsg & "(出力食材情報件数)" & .lngTargetFoodInfoCnt
                Else
                    'ファイル出力処理失敗
                    xTempMsg = xTempMsg & "エラー発生"
                    xTempMsg = xTempMsg & "(パターン名)" & .lngPatternID & "：" & .strPatternName
                    xTempMsg = xTempMsg & "(エラーメッセージ)" & .strErrMsg
                End If
                'シングルクォーテーションを二重化
                xTempMsg = Replace(xTempMsg, "'", "''")
                Call asPutLMailMessage(xIdx + 1, agstrLogData, xTempMsg)
            End With
        Next
    End If
    
    'フッタ文章書出し
    Call asPutLMailMessage(1 + aplngTargetPatternCnt, agstrLogData, "処理開始時間：" & aptypePgInfo.strPgStartTime)
    Call asPutLMailMessage(2 + aplngTargetPatternCnt, agstrLogData, "処理終了時間：" & aptypePgInfo.strPgEndTime)
    agstrLogData(3, 2 + aplngTargetPatternCnt) = 99999    '最終行設定
    
    'DBに登録
    Call csLMailSet(agstrLogData)
    
End Sub

Private Sub asOutputLMailAbortErrLog(Optional strErrMsg As String = "")
'************************************************************************
'*  関数名      : Private Sub asOutputLMailAbortErrLog()
'*  版数        : 001
'*  機能概要    : L_ﾒｰﾙに処理エラーのログを出力(異常終了)
'*  引数        : strErrMsg : エラー文字列
'*  戻り値      : なし
'*  備考        :
'*  更新履歴    : 2009/04/24 新規作成 by Suzuki
'************************************************************************
    
    'ASP起動の場合、処理を抜ける
    If Not aptypePgInfo.blnTaskStartFlg Then Exit Sub
    
    '========== ログ出力(TXT) ==========
    Call asPutLog("asOutputLMailAbortErrLog", "Lメール出力(異常終了)")
    
    '配列確保
    Erase agstrLogData
    ReDim agstrLogData(6, 3)
    
    'エラー文字列取得
    If (strErrMsg = "") Then
        strErrMsg = IIf(Err.Description = "", dbErrDescription, Err.Description)
        'シングルクォーテーションを２重化
        strErrMsg = Replace(strErrMsg, "'", "''")
    End If
    
    '文章書出し
    Call asPutLMailMessage(0, agstrLogData, "～商品情報抽出_異常終了～")
    Call asPutLMailMessage(1, agstrLogData, strErrMsg)
    Call asPutLMailMessage(2, agstrLogData, "処理開始時間：" & aptypePgInfo.strPgStartTime)
    Call asPutLMailMessage(3, agstrLogData, "処理終了時間：" & aptypePgInfo.strPgEndTime)
    agstrLogData(3, 3) = 99999    '最終行設定
    
    'DBに登録
    Call csLMailSet(agstrLogData)
    
End Sub



'■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■
'                  共通処理・外部処理のラッピング
'■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■

Public Sub asPutErrLog(funName As String, Optional strMes As String = "")
'************************************************************************
'*  関数名    : asPutErrLog
'*  機能概要  : エラーログ出力
'*  引数　　　: funName : エラー発生関数名
'*      　　　: strMes  : ログ文章
'*  戻り値　　:
'*  備考      :
'*  更新履歴　: 2009/03/23 新規作成  by Suzuki
'************************************************************************
    Select Case True
        Case strMes <> ""
            dbErrDescription = strMes
        Case dbErrDescription = ""
            dbErrDescription = Err.Description
    End Select
    Call csPutLog(funName, dbErrDescription, G_CON_PROGRAM_ID_ERR)
End Sub

Public Sub asPutDBErrLog(funName As String, errSql As String)
'************************************************************************
'*  関数名    : asPutDBErrLog
'*  機能概要  : DBエラーログ出力
'*  引数　　　: funName : エラー発生関数名
'*      　　　: errSql   :エラー発生SQL
'*  戻り値　　:
'*  備考      :
'*  更新履歴　: 2009/03/23 新規作成  by Suzuki
'************************************************************************
    If dbErrDescription = "" Then
        dbErrDescription = Err.Description
    End If
    Call csPutLog(funName, dbErrDescription & " 【SQL】" & errSql, G_CON_PROGRAM_ID_ERR)
End Sub

Public Sub asPutLog(strFuncNM As String, strLog As String)
'************************************************************************
'*  関数名    : asPutLog
'*  機能概要  : ログ出力
'*  引数　　　: strFuncNM : 関数名
'*      　　　: strLog    : ログ文章
'*  戻り値　　:
'*  備考      :
'*  更新履歴　: 2009/03/23 新規作成  by Suzuki
'************************************************************************
    If apstrLogFlg = "1" Then
        Call csPutLog(strFuncNM, strLog, G_CON_PROGRAM_ID)
    End If
End Sub

Public Sub asInsertBatchLog(vstrStatus As String)
'************************************************************************
'*  関数名    : asInsertBatchLog
'*  機能概要  : バッチログ登録
'*  引数　　　: vstrMsg       : 処理ｽﾃｰﾀｽ文字列
'*  戻り値　　: 無し
'*  備考      :
'*  更新履歴　: 2009/11/17 新規作成  by Suzuki
'************************************************************************
    If aptypePgInfo.blnTaskStartFlg Then
        Call csInsBatchLog(G_CON_PROGRAM_ID, aptypePgInfo.strPgStartTime, aptypePgInfo.strPgEndTime, vstrStatus)
    End If
End Sub


