Attribute VB_Name = "fmp010p"
Option Explicit
'************************************************************************
'*  ファイル名    : fmp010
'*  版数          : 19.9.10
'*  機能概要      : FDB連携データ取込処理
'*  備考          :
'*  更新履歴      : 2008/11/06 新規作成  by 大庭
'*                : 2009/05/07 FDBﾒｰｶｰ機能対応  by tamura
'*                : 2009/12/15 Rev9.12.11 Finet複数ﾕｰｻﾞ対応,履歴保持 by 池松
'*                : 2010/01/08 Rev9.12.11 公開制御対応(見難いのでコメント削除) by 山村
'*                : 2010/06/29 Rev10.6.29 商品情報項目追加変更対応 by 樋野
'*                : 2010/08/10 Rev10.8.10 履歴登録時のｴﾗｰ回避対応 by 土井
'*                : 2011/02/21 Rev11.2.21 詳細ログ追加 by 飯塚
'*                : Rev11.8.11 項目追加、米トレーサビリティ対応、ZIP形式対応 by oisi
'*                : Rev12.2.6  不要テーブル(M_FDB画像情報2,M_履歴_FDB画像情報2)削除対応
'*                :            米トレーサビリティ関連項目追加対応(ASPIT取込時、無視する)
'*                :            zip解凍方法変更、エラーメール対象処理変更 by 田坂
'*                : Rev12.9.14 品質230対応(重複項目の統合、項目長の変更) by 田坂
'*                :            時間切れが発生した場合のリトライを実装 by 鈴木
'*                : Rev14.5.30 項目追加対応
'*                :            米トレーサビリティ対象区分が取込済なので配列数修正
'*                :            アレルギー物質：カシューナッツ、アレルギー物質：ごま、荷姿規格はM_FDBﾏｽﾀ項目名管理に登録で対応可 by 西野
'*                : Rev15.3.10 ZIP解凍の方法を修正(サーバー移行によりMドライブへの直接解凍ができなくなったため) by 鈴木
'*                : Rev16.6.17 No.16_019 FDB画像履歴データ削除 by 力久
'*                : Rev19.9.10 No.19_021  FDB連携正常化に伴う改修(s-998) by 小川
'*                : Rev19.11.27 No.35 FDB連携正常化に伴う追加改修 (s-1013) by 岩武
'************************************************************************

'LZH解凍用API
Private Declare Function Unlha Lib "UNLHA32.DLL" _
    (ByVal Callhwnd As Long, ByVal LHACommand As String, ByVal RetBuff As String, ByVal RetBuffSize As Long) As Long

'変数定義
Dim apErrorFlg As Boolean                   ' True:正常状態 False:異常状態
Dim apstrStartTime As String                ' 処理開始日時(yyyy/mm/dd hh:mm:ss)
Dim apstrEndTime As String                  ' 処理終了日時(yyyy/mm/dd hh:mm:ss)
Dim apLogFlg As Integer                     ' ログ出力フラグ(1:出力、それ以外：出力しない)
Dim agstrMailMsg() As String                ' Lﾒｰﾙ用ﾒｯｾｰｼﾞ配列

Dim aplngGyosyaCd As Long                   ' 対象業者CD
Dim apstrPath As String                     ' データ受信パス
Dim apstrCsvData() As String                ' CSV読込データ格納配列
Dim apstrAllFileNm() As String
Dim aplngErrorCount As Long                 ' エラー件数
Dim aplngImportCount As Long                ' 取込件数
Dim apTorikomiErrFlg As Integer             ' レコード単位でのエラーフラグ
Dim apFDBPath As String                     ' FDB圧縮ファイル受信先
Dim apFDBPathMain As String                 ' FDB圧縮ファイル受信先上位階層
Dim apFDBAllSyouhinPath As String           ' 全商品のFDB圧縮ファイル受信先
Dim apHikisu As String                      ' 取り込み処理判定を行うための引数
Dim apSyouhinKyouseiUpdFlg As Integer       ' データ強制更新をおこなうためのフラグ(1:強制更新、0：強制更新しない)
Dim apTorikomiErrMsgFlg As Integer          ' 公開設定のみの場合にマスタ登録がない商品の通知を行うためのフラグ(1:マスタ登録なし、0：マスタ登録あり)
Dim apUnregisteredMailFlg As Integer        ' マスタ未登録商品有の警告メール送信制御フラグ
Dim apHikisuErrFlg As Integer               ' 引数取得エラーフラグ(1:引数取得エラー 0:引数取得OK)
Dim apFileTimeStamp As String               ' 商品情報取込時のファイル名から最終取込日を取得し格納するための変数
Dim apFileNoneFlg As Integer                ' 取込対象のファイルが存在するか判定を行うフラグ(1:ファイルなし 0:ファイルあり)
Dim apCaptureDate As String                 ' M_FDBﾃﾞｰﾀ取込管理の最終取込日を格納するための変数
Dim apUpdateErrFlg As Integer               ' M_FDBﾃﾞｰﾀ取込管理の 企業区分=0 and 企業CD=0 の最終取込日の値より最新のファイルである場合の判定を行うフラグ
Dim apstrShoriStartTime As String           ' 取込処理にて使用する処理開始日時(yyyy/mm/dd hh:mm:ss)

Dim aplngKigyoCD As Long      '企業CD
Dim apIntKigyoKbn As Integer  '企業区分

Const CON_MAXERRORCOUNT As Integer = 99     ' 最大エラー件数（超えたら処理中断）

'  M_FDBﾏｽﾀ項目管理のﾃﾞｰﾀを各ﾏｽﾀ別に格納
Dim apSyouhinKihonM() As String
Dim apSyouhinKakakuM()  As String
Dim apSyouhinIppanM()  As String
Dim apSyouhinAllergyM()  As String
Dim apSyouhinKeisanEiyouM()  As String
Dim apSyouhinHyojiEiyouM()  As String
Dim apSyouhinHyoji1M()  As String
Dim apSyouhinHyoji2M() As String
Dim apSyouhinSyosaiM() As String
Dim apSyouhinSyosai2M() As String       '100629追加
Dim apITFM() As String
Dim apUchiwakeM() As String
Dim apGazouM()  As String
Dim apGazou2M()  As String
Dim apHinshitsuCtlM() As String
Dim apKakakuCtlM() As String

'  各ﾏｽﾀのｶﾗﾑ名をｶﾝﾏ編集にて格納
Dim apCol_SyouhinKihonM As String
Dim apCol_SyouhinKakakuM As String
Dim apCol_SyouhinIppanM As String
Dim apCol_SyouhinAllergyM As String
Dim apCol_SyouhinKeisanEiyouM As String
Dim apCol_SyouhinHyojiEiyouM As String
Dim apCol_SyouhinHyoji1M As String
Dim apCol_SyouhinHyoji2M As String
Dim apCol_SyouhinSyosaiM As String
Dim apCol_SyouhinSyosai2M As String     '100629追加
Dim apCol_ITFM As String
Dim apCol_UchiwakeM As String
Dim apCol_GazouM As String
Dim apCol_Gazou2M As String
Dim apCol_HinshitsuCtlM As String
Dim apCol_KakakuCtlM As String

'  Data1～4.CSVの正常項目数を格納
Dim apColumnCountData(3) As Integer

' M_FDBﾏｽﾀ項目名管理対象外項目連番
Const CON_NONUSABLE_ITEM As String = "(500,501)"
Const CON_SYOUHIN_CAPTURE As String = "1"   '商品情報取込処理
Const CON_KOUKAI_CAPTURE As String = "2"    '公開情報取込処理

Private Sub Main()
'************************************************************************
'*  関数名    : Sub Main()
'*  機能概要  : メイン処理
'*  引数      : なし
'*  更新履歴  : 2008/11/06 新規作成  by 大庭
'*            : 2009/12/15 Rev9.12.11 Finet複数ﾕｰｻﾞ対応,履歴保持 by 池松
'*            : Rev19.9.10 No.19_021  FDB連携正常化に伴う改修(s-998) by 小川
'************************************************************************
    Dim xTmpLog As String
    Dim xIdx As Long
    Dim xPathArry() As String
    Dim xSysErrorFlg As Boolean
    Dim xCommand() As String
    Dim xMsg As String
    Dim xSql As String
    Dim xFileTimeStamp As String
    '--------------------------------------------------------
    ' 初期処理実行
    '--------------------------------------------------------
    '二重起動チェック
    If Not cAppDupChk() Then
        End
    End If
    
    'INIファイルからログ出力フラグを取得
    xTmpLog = Trim(INIGetSettingString("LOG", "FMP010", CurDir & "\CONST.INI"))
    If IsNumeric(xTmpLog) Then apLogFlg = CInt(xTmpLog)
    
    '状態フラグに初期値を設定
    apErrorFlg = True
    xSysErrorFlg = True
    apUnregisteredMailFlg = 0
    '処理開始日時を取得
    apstrStartTime = Format(Now, "yyyy/mm/dd hh:nn:ss")
    
    Call csPutLog("Main", "処理開始", "fmp010", apLogFlg)
    
        'DB接続
    If cfConnectDatabase() = False Then
        dbErrDescription = "データベース接続失敗"
        apErrorFlg = False
        xSysErrorFlg = False
        GoTo Finish_Handler
    End If
    adoConn.CommandTimeout = 60
    
    '引数から値を取得
    xCommand() = Split(Command(), " ")
    
    '引数の値を取得
    If UBound(xCommand) = "0" Or UBound(xCommand) = "1" Then
        If xCommand(0) = CON_SYOUHIN_CAPTURE Or xCommand(0) = CON_KOUKAI_CAPTURE Then
            apHikisu = xCommand(0)
        Else
            '引数の値が1、もしくは2以外の場合
            dbErrDescription = "第一引数取得エラー"
            apErrorFlg = False
            xSysErrorFlg = False
            apHikisuErrFlg = 1
            GoTo Finish_Handler
        End If
        
        If UBound(xCommand) = "1" Then
            '強制更新フラグの初期化
            apSyouhinKyouseiUpdFlg = 0
        
            If xCommand(1) = "1" Then
                apSyouhinKyouseiUpdFlg = 1
            End If
        End If
    Else
        '引数の数が正しくセットされていない場合
        dbErrDescription = "引数の数が正しくありません"
        apErrorFlg = False
        xSysErrorFlg = False
        apHikisuErrFlg = 1
        GoTo Finish_Handler
    End If
    
    '--------------------------------------------------------
    ' 各種マスタ情報取得
    '--------------------------------------------------------
    'データ受信フォルダ情報を取得、取込処理判断設定
    If afGetPath(xPathArry) = False Then
        xSysErrorFlg = False
        GoTo Finish_Handler
    End If

    'M_FDBﾏｽﾀ項目名管理の情報を取得
    If afSetMasterData() = False Then
        xSysErrorFlg = False
        GoTo Finish_Handler
    End If
    
    '--------------------------------------------------------
    ' 処理対象フォルダ毎に取込処理を実行する
    ' 全商品情報取込の場合
    '--------------------------------------------------------
    If apHikisu = CON_SYOUHIN_CAPTURE Then
        apstrPath = apFDBAllSyouhinPath
        
        '--------------------------------------------------------
        '不要データ削除
        '--------------------------------------------------------
        If Not (afDeleteData) Then
            xSysErrorFlg = False
            GoTo Finish_Handler
        End If
        
        '--------------------------------------------------------
        ' 取込処理実行
        '--------------------------------------------------------
        If afMainImport_PerFolder() = False Then
            xSysErrorFlg = False
            GoTo Finish_Handler
        End If
        
    End If
    
    '--------------------------------------------------------
    ' 処理対象フォルダ毎に取込処理を実行する
    ' 公開情報取込の場合
    ' 　ただし、仕入先が直接取込データ配置した場合(M_FDB仕入先)は、商品情報も取り込む
    '--------------------------------------------------------
    If apHikisu = CON_KOUKAI_CAPTURE Then
        For xIdx = 0 To UBound(xPathArry, 2)
    
            '企業区分、企業CDを設定する
            apIntKigyoKbn = xPathArry(2, xIdx)
            aplngKigyoCD = xPathArry(0, xIdx)
            apFDBPath = apFDBPathMain & apIntKigyoKbn & Format(aplngKigyoCD, "00000000") & "\"
            '業者CDを設定
            If CInt(xPathArry(3, xIdx)) = 1 Then
                'FDB取得データの場合"0"をセット
                aplngGyosyaCd = 0
            Else
                aplngGyosyaCd = xPathArry(0, xIdx)
            End If
            'データ受信パスを設定
            If aplngGyosyaCd = 0 Then
                apstrPath = apFDBPathMain & apIntKigyoKbn & Format(aplngKigyoCD, "00000000") & "\"
            Else
                apstrPath = xPathArry(1, xIdx)     '受信ﾊﾟｽ
            End If
            
            '--------------------------------------------------------
            ' 取込処理実行
            '--------------------------------------------------------
            If afMainImport_PerFolder() = False Then
                xSysErrorFlg = False
                GoTo Finish_Handler
            End If
            
            'M_FDBﾒｰｶｰ登録商品_IN非公開フラグアップデート
            '企業区分=3の場合、ﾒｰｶｰ登録を行わないので、実施しない
            If apIntKigyoKbn <> 3 And aplngGyosyaCd = 0 Then
                If afUpdOpenFlg() = False Then
                    GoTo Finish_Handler
                End If
            End If
            
        Next
        
    End If
    
Finish_Handler:

    If dbErrDescription = "" Then dbErrDescription = Err.Description
    apstrEndTime = Format(Now, "yyyy/mm/dd hh:nn:ss")
    
    If apHikisuErrFlg = 1 Then
        '引数取得エラーの場合
        Call csPutLog("Main", "引数取得エラー", "fmp010", apLogFlg)
        Call csPutLog("Main", dbErrDescription, "Err_fmp010")
        Call csInsBatchLog("fmp010", apstrStartTime, apstrEndTime, CStr(dbErrDescription))            'ﾊﾞｯﾁ管理F登録
    Else
    
        If xSysErrorFlg = True Then
        
            If apHikisu = CON_SYOUHIN_CAPTURE Then
                '商品情報取込の場合
                Call csPutLog("Main", "商品情報取込_処理終了", "fmp010", apLogFlg)
                Call csInsBatchLog("fmp010", apstrStartTime, apstrEndTime, "正常終了")                'ﾊﾞｯﾁ管理F登録
            Else
                '公開情報取込の場合
                Call csPutLog("Main", "公開情報取込_処理終了", "fmp010", apLogFlg)
                
                If apUnregisteredMailFlg = 0 And apUpdateErrFlg = 0 Then
                    '正常終了の場合
                    Call csInsBatchLog("fmp010", apstrStartTime, apstrEndTime, "正常終了")            'ﾊﾞｯﾁ管理F登録
                Else
                    'マスタ未登録商品有、もしくは取込中止の場合
                    Call csInsBatchLog("fmp010", apstrStartTime, apstrEndTime, "警告終了")            'ﾊﾞｯﾁ管理F登録
                End If
            End If
        Else
            If apHikisu = CON_SYOUHIN_CAPTURE Then
                '商品情報取込の場合
                Call csPutLog("Main", "商品情報取込_異常終了", "fmp010", apLogFlg)
                Call csInsBatchLog("fmp010", apstrStartTime, apstrEndTime, CStr(dbErrDescription))    'ﾊﾞｯﾁ管理F登録
            Else
                '公開情報取込の場合
                Call csPutLog("Main", "公開情報取込_異常終了", "fmp010", apLogFlg)
                Call csInsBatchLog("fmp010", apstrStartTime, apstrEndTime, CStr(dbErrDescription))    'ﾊﾞｯﾁ管理F登録
            End If
        End If
    End If
    
    'マスタ未登録の商品がある場合
    If apUnregisteredMailFlg = 1 Then
        xMsg = "マスタ未登録商品が存在しました"
        Call asSetMailMsg(xMsg)
    End If
    
    Call asSetLogData                 'Lﾒｰﾙ用ﾒｯｾｰｼﾞ作成
    Call csLMailSet(agstrLogData())   'Lﾒｰﾙ登録

    ' データベース切断
    Call cfCloseDatabase
End Sub

Private Function afSetMasterData() As Boolean
'************************************************************************
'*  関数名    : afSetMasterData()
'*  機能概要  : 取込に使用するマスタ情報を取得する
'*  引数      : なし
'*  戻り値    : True:正常 False:異常
'*  更新履歴  : 2008/11/06 新規作成  by 大庭
'*            : 2010/06/29 品質詳細2追加  by 樋野
'*            : Rev12.2.6 不要テーブル(M_FDB画像情報2,M_履歴_FDB画像情報2)削除対応 by 田坂
'************************************************************************

afSetMasterData = False

    'M_FDBﾏｽﾀ項目管理のﾃﾞｰﾀを各ﾏｽﾀ別に取得
    If afGetMaster(0, "M_FDB商品情報_商品基本他", apSyouhinKihonM(), apCol_SyouhinKihonM) = False Then
        Exit Function
    End If
    If afGetMaster(0, "M_FDB商品情報_価格他", apSyouhinKakakuM(), apCol_SyouhinKakakuM) = False Then
        Exit Function
    End If
    If afGetMaster(0, "M_FDB商品情報_品質一般", apSyouhinIppanM(), apCol_SyouhinIppanM) = False Then
        Exit Function
    End If
    If afGetMaster(0, "M_FDB商品情報_ｱﾚﾙｹﾞﾝ他", apSyouhinAllergyM(), apCol_SyouhinAllergyM) = False Then
        Exit Function
    End If
    If afGetMaster(0, "M_FDB商品情報_計算用栄養成分", apSyouhinKeisanEiyouM(), apCol_SyouhinKeisanEiyouM) = False Then
        Exit Function
    End If
    If afGetMaster(0, "M_FDB商品情報_表示用栄養成分", apSyouhinHyojiEiyouM(), apCol_SyouhinHyojiEiyouM) = False Then
        Exit Function
    End If
    If afGetMaster(0, "M_FDB商品情報_表示1", apSyouhinHyoji1M(), apCol_SyouhinHyoji1M) = False Then
        Exit Function
    End If
    If afGetMaster(0, "M_FDB商品情報_表示2", apSyouhinHyoji2M(), apCol_SyouhinHyoji2M) = False Then
        Exit Function
    End If
    If afGetMaster(0, "M_FDB商品情報_品質詳細", apSyouhinSyosaiM(), apCol_SyouhinSyosaiM) = False Then
        Exit Function
    End If
    If afGetMaster(0, "M_FDB商品情報_品質詳細2", apSyouhinSyosai2M(), apCol_SyouhinSyosai2M) = False Then '100629追加
        Exit Function
    End If
    If afGetMaster(1, "M_FDBITF情報", apITFM(), apCol_ITFM) = False Then
        Exit Function
    End If
    If afGetMaster(2, "M_FDB内訳情報", apUchiwakeM(), apCol_UchiwakeM) = False Then
        Exit Function
    End If
    If afGetMaster(3, "M_FDB画像情報", apGazouM(), apCol_GazouM) = False Then
        Exit Function
    End If

    'Data1～4.CSVの正常項目数を取得
    If afGetColumnCount(0) = False Then
        Exit Function
    End If
    If afGetColumnCount(1) = False Then
        Exit Function
    End If
    If afGetColumnCount(2) = False Then
        Exit Function
    End If
    If afGetColumnCount(3) = False Then
        Exit Function
    End If

    '品質非公開制御項目を取得
    If afGetMaster2("品質公開項目", apHinshitsuCtlM(), apCol_HinshitsuCtlM) = False Then
        Exit Function
    End If
    '価格非公開制御項目を取得
    If afGetMaster2("価格公開項目", apKakakuCtlM(), apCol_KakakuCtlM) = False Then
        Exit Function
    End If

afSetMasterData = True

Exit Function

'===== 異常処理 =====
ErrProc:
    If dbErrDescription = "" Then dbErrDescription = Err.Description
    Call csPutLog("afSetMasterData", dbErrDescription, "Err_fmp010")
    Call asSetMailMsg(CStr(dbErrDescription))
    apErrorFlg = False
End Function


Private Function afGetMaster(ByVal vMasterCd As String, _
                             ByVal vTblNm As String, _
                             ByRef rMasterArray() As String, _
                             ByRef rColumn As String) As Boolean
'************************************************************************
'*  関数名    : afGetMaster()
'*  機能概要  : M_FDBﾏｽﾀ項目管理のﾃﾞｰﾀを各ﾏｽﾀ別に取得
'*  引数      : vMasterCd    ﾏｽﾀ識別CD（0:商品 1:ITF 2:内訳 3:画像）
'*            : vTblNm       取込先ﾏｽﾀ名称
'*            : rMasterArray 取得データ格納配列
'*            : rColumn      ｶﾗﾑ名格納変数（ｶﾝﾏ編集値）
'*  戻り値    : True:正常 False:異常
'*  更新履歴  : 2008/11/06 新規作成  by 大庭
'*            : 2009/12/15 Rev9.12.11 Finet複数ﾕｰｻﾞ対応,履歴保持 by 池松
'*            : Rev12.9.14 品質230対応(重複項目の統合、項目長の変更) by 田坂
'************************************************************************
afGetMaster = False
Dim xSql As String
Dim xIdx As Long

Const COL_NAME As Integer = 1

    Call csPutLog("afGetMaster", "ﾏｽﾀ項目管理取得(" & vTblNm & ")", "fmp010", apLogFlg)

    xSql = ""
    xSql = xSql & "SELECT "
    If vMasterCd = 3 Then
        xSql = xSql & "      CASE WHEN M_FDBﾏｽﾀ項目名管理.項目連番 >=18 THEN M_FDBﾏｽﾀ項目名管理.項目連番 -2 ELSE M_FDBﾏｽﾀ項目名管理.項目連番 END AS 項目連番 "
   
    Else
        xSql = xSql & "      M_FDBﾏｽﾀ項目名管理.項目連番 "
    End If
    xSql = xSql & "    , M_FDBﾏｽﾀ項目名管理.項目名 "
    xSql = xSql & "    , M_FDBﾏｽﾀ項目名管理.型区分 "
    xSql = xSql & "    , M_FDBﾏｽﾀ項目名管理.品質公開項目 "
    xSql = xSql & "    , M_FDBﾏｽﾀ項目名管理.価格公開項目  "
    xSql = xSql & "FROM "
    xSql = xSql & "    M_FDBﾏｽﾀ項目名管理  "
    xSql = xSql & "WHERE "
    xSql = xSql & "    M_FDBﾏｽﾀ項目名管理.ﾏｽﾀ識別CD = " & vMasterCd
    xSql = xSql & "    AND (  "
    xSql = xSql & "        M_FDBﾏｽﾀ項目名管理.登録ﾃｰﾌﾞﾙ名 = '" & vTblNm & "'"
    xSql = xSql & "        OR M_FDBﾏｽﾀ項目名管理.項目名 IN (  "
    xSql = xSql & "            'メーカーコード' "
    xSql = xSql & "            , 'メーカープライベートコード' "
    xSql = xSql & "            , '共通商品コード' "
    xSql = xSql & "            , 'ITFコード' "
    xSql = xSql & "            , '内訳商品のメーカープライベートコード' "
    xSql = xSql & "            , '画像区分' "
    xSql = xSql & "        ) "
    xSql = xSql & "    )  "
    xSql = xSql & "    AND M_FDBﾏｽﾀ項目名管理.取込対象フラグ = 1 "
    xSql = xSql & "ORDER BY "
    xSql = xSql & "    M_FDBﾏｽﾀ項目名管理.項目連番 "
    
    Select Case cDaoSel2Mem(xSql, rMasterArray())
        Case SQL_SUCCESS
        Case SQL_DATA_NONE
            dbErrDescription = "M_FDBﾏｽﾀ項目名管理が登録されていません"
            GoTo ErrProc
        Case Else
            GoTo ErrProc
    End Select

    '各ﾏｽﾀのｶﾗﾑ名をｶﾝﾏ編集にて格納
    For xIdx = 0 To UBound(rMasterArray, 2)
        rColumn = rColumn & ",[" & rMasterArray(COL_NAME, xIdx) & "]"
    Next

afGetMaster = True

Exit Function

'===== 異常処理 =====
ErrProc:
    If dbErrDescription = "" Then dbErrDescription = Err.Description
    Call csPutLog("afGetMaster", dbErrDescription & "【SQL】" & xSql, "Err_fmp010")
    Call asSetMailMsg(CStr(dbErrDescription))
    apErrorFlg = False
End Function

Private Function afGetMaster2(ByVal vCtlColum As String, _
                             ByRef rMasterArray() As String, _
                             ByRef rColumn As String) As Boolean
'************************************************************************
'*  関数名    : afGetMaster()
'*  機能概要  : M_FDBﾏｽﾀ項目管理のﾃﾞｰﾀを各ﾏｽﾀ別に取得
'*  引数      : vCtlColum    公開制御項目名
'*            : rMasterArray 取得データ格納配列
'*            : rColumn      ｶﾗﾑ名格納変数（ｶﾝﾏ編集値）
'*  戻り値    : True:正常 False:異常
'*  更新履歴  : 2010/01/06 新規作成  by 山村
'************************************************************************
Dim xSql As String
Dim xIdx As Long

Const COL_NAME As Integer = 1

afGetMaster2 = False

    xSql = "select 項目連番,項目名,登録ﾃｰﾌﾞﾙ名 from M_FDBﾏｽﾀ項目名管理"
    xSql = xSql & " where " & vCtlColum & "=1"
    xSql = xSql & " order by 登録ﾃｰﾌﾞﾙ名,項目連番"
    Select Case cDaoSel2Mem(xSql, rMasterArray())
        Case SQL_SUCCESS
        Case SQL_DATA_NONE
            dbErrDescription = "M_FDBﾏｽﾀ項目名管理が登録されていません"
            GoTo ErrProc
        Case Else
            GoTo ErrProc
    End Select

    For xIdx = 0 To UBound(rMasterArray, 2)
        rColumn = rColumn & ",[" & rMasterArray(COL_NAME, xIdx) & "]"
    Next

afGetMaster2 = True

Exit Function

'===== 異常処理 =====
ErrProc:
    If dbErrDescription = "" Then dbErrDescription = Err.Description
    Call csPutLog("afGetMaster2", dbErrDescription & "【SQL】" & xSql, "Err_fmp010")
    Call asSetMailMsg(CStr(dbErrDescription))

End Function

Private Function afGetColumnCount(ByVal vMasterCd As Integer) As Boolean
'************************************************************************
'*  関数名    : afGetColumnCount()
'*  機能概要  : Data1～4.CSVの正常項目数を格納
'*  引数      : vMasterCd     ﾏｽﾀ識別CD（0:商品 1:ITF 2:内訳 3:画像）
'*  戻り値    : True:正常 False:異常
'*  更新履歴  : 2008/11/06 新規作成  by 大庭
'*            : Rev12.2.6 米トレーサビリティ関連項目追加対応 by 田坂
'*            : Rev12.9.14 品質230対応(重複項目の統合、項目長の変更) by 田坂
'*            : Rev14.5.30 項目追加対応 by 西野
'************************************************************************
Dim xSql As String
Dim xTempArray() As String

    afGetColumnCount = False

    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "      COUNT(*)  "
    xSql = xSql & "FROM "
    xSql = xSql & "    M_FDBﾏｽﾀ項目名管理  "
    xSql = xSql & "WHERE "
    xSql = xSql & "    ﾏｽﾀ識別CD = " & vMasterCd
    xSql = xSql & "    AND M_FDBﾏｽﾀ項目名管理.取込対象フラグ = 1 "
    If vMasterCd = 0 Then
        xSql = xSql & "    AND 項目連番 NOT IN " & CON_NONUSABLE_ITEM
    End If

    Select Case cDaoSel2Mem(xSql, xTempArray())
        Case SQL_SUCCESS
            If vMasterCd = 0 Then
                '商品情報の場合、以下の4項目を無視する為、テーブルの項目数より4多くする
                '[米トレーサビリティ対象区分]
                '[伝達義務対象原材料名]
                '[産地情報伝達方法]
                '[米原料産地情報]
                '(Rev14.5.30)
                'apColumnCountData(vMasterCd) = CInt(xTempArray(0, 0)) + 4
                 apColumnCountData(vMasterCd) = CInt(xTempArray(0, 0)) + 3
                '(Rev14.5.30)
            Else
                apColumnCountData(vMasterCd) = CInt(xTempArray(0, 0))
            End If
        Case SQL_DATA_NONE
            dbErrDescription = "M_FDBﾏｽﾀ項目名管理が登録されていません"
            GoTo ErrProc
        Case Else
            GoTo ErrProc
    End Select

afGetColumnCount = True

Exit Function

'===== 異常処理 =====
ErrProc:
    If dbErrDescription = "" Then dbErrDescription = Err.Description
    Call asSetMailMsg(CStr(dbErrDescription))
    Call csPutLog("afGetColumnCount", dbErrDescription & "【SQL】" & xSql, "Err_fmp010")
End Function


Private Function afGetPath(ByRef rPathArry() As String) As Boolean
'************************************************************************
'*  関数名    : Function afGetPath()
'*  機能概要  : 連携データ処理フォルダ情報取得
'*  引数      : rPathArry  (out) フォルダ情報返却配列
'*  戻り値    : True:正常 False:異常
'*  更新履歴  : 2008/11/06 新規作成  by 大庭
'*            : Rev19.9.10 No.19_021  FDB連携正常化に伴う改修(s-998) by 小川
'************************************************************************
    Dim xSql As String

    Call csPutLog("afGetPath", "フォルダ情報取得", "fmp010", apLogFlg)

    '商品情報取得
    If apHikisu = CON_SYOUHIN_CAPTURE Then
        apFDBAllSyouhinPath = Trim(INIGetSettingString("FDB", "ALLSYOUHINPATH", CurDir & "\CONST.INI"))
        
        If apFDBAllSyouhinPath = "" Then
            dbErrDescription = "INIファイルに全商品情報取得の場合のパスが設定されていません"
            GoTo ErrProc
        End If
        Call cSetYenMark(apFDBAllSyouhinPath)
        
    Else
        '公開情報取得
        apFDBPathMain = Trim(INIGetSettingString("FDB", "PATH", CurDir & "\CONST.INI"))
        
        If apFDBPathMain = "" Then
            dbErrDescription = "INIファイルにFDBパスが設定されていません"
            GoTo ErrProc
        End If
        Call cSetYenMark(apFDBPathMain)

         'FDBﾌｫﾙﾀﾞ＋業者からのデータ受信ﾊﾟｽの配列を作成
         xSql = "select 企業CD, '" & apFDBPathMain & "',企業区分,1 AS Finetﾌﾗｸﾞ FROM M_FDBﾃﾞｰﾀ取込管理 with(nolock) WHERE Rec_Key=1 And 企業区分 <> 0 And 企業CD <> 0 "
         xSql = xSql & " union "
         xSql = xSql & " select M_FDB仕入先.仕入先CD,食材ﾃﾞｰﾀｻｰﾊﾞｰﾊﾟｽ +'fdb\',2 企業区分,0 AS Finetﾌﾗｸﾞ"
         xSql = xSql & " from M_FDB仕入先 with(nolock)"
         xSql = xSql & " inner join M_仕入先"
         xSql = xSql & "   on M_FDB仕入先.仕入先CD=M_仕入先.仕入先CD"
         xSql = xSql & " order by 4 desc,1"

        Select Case cDaoSel2Mem(xSql, rPathArry())
            Case SQL_SUCCESS
            Case SQL_DATA_NONE
            Case Else
                GoTo ErrProc
        End Select

    End If
    
    afGetPath = True
    Exit Function

ErrProc:
    If Trim(CStr(dbErrDescription)) = "" Then dbErrDescription = Err.Description
    apErrorFlg = False
    Call csPutLog("afGetPath", dbErrDescription & "【SQL】" & xSql, "Err_fmp010")
    Call asSetMailMsg(CStr(dbErrDescription))
    Exit Function
End Function


Private Function afMainImport_PerFolder() As Boolean
'************************************************************************
'*  関数名    : afMainImport_PerFolder()
'*  機能概要  : データ取込処理（フォルダ毎処理）
'*  引数      : なし
'*  戻り値    : True:正常 False:異常
'*  更新履歴  : 2008/11/06 新規作成  by 大庭
'*            : 2009/12/15 Rev9.12.11 Finet複数ﾕｰｻﾞ対応,履歴保持 by 池松
'*            : Rev19.9.10 No.19_021  FDB連携正常化に伴う改修(s-998) by 小川
'************************************************************************
    Dim xMsg As String
    Dim xIdx As Long
    Dim xTempTimeStamp As String
    Dim xIdxCsv As Long
    Dim xLzhNmArray() As String
    Dim xSql As String
    Dim xTempArray() As String
    Dim xKoukaiTorikomiFlg As Integer
    Dim xFileNm() As String 'ファイル名から出力日を取得するための一時的な変数
    
    afMainImport_PerFolder = False

    '--------------------------------------------------------
    ' 受信パスの存在チェック
    '--------------------------------------------------------
    If Dir(apstrPath, vbDirectory) = "" Then
        Call csPutLog("afMainImport_PerFolder", "パスが存在しません：" & apstrPath, "Err_fmp010")
        Call asSetMailMsg("パスが存在しません：" & apstrPath)
        apErrorFlg = False
        Exit Function
    End If
    
    '--------------------------------------------------------
    ' 受信パス配下の取込対象ファイル一覧を取得
    '--------------------------------------------------------
    If afGetLzhNm(xLzhNmArray) = False Then
        Exit Function
    End If

    '全商品取込時の最終取込日を取得する
    If apHikisu = CON_KOUKAI_CAPTURE And aplngGyosyaCd = 0 Then
        xSql = "SELECT ISNULL(REPLACE(最終取込日, '/', ''),'') FROM M_FDBﾃﾞｰﾀ取込管理 "
        xSql = xSql & "WHERE Rec_Key = 1 "
        xSql = xSql & "AND 企業区分 = 0 "
        xSql = xSql & "AND 企業CD = 0 "
    
        Select Case cDaoSel2Mem(xSql, xTempArray())
            Case SQL_SUCCESS
                '最終取込日を取得
                apCaptureDate = xTempArray(0, 0)
                
                If apCaptureDate = "" Then
                    apUpdateErrFlg = 1
                    Call csPutLog("afMainImport_PerFolder", "商品情報の最終取込日の取得に失敗しました：" & apstrPath, "Err_fmp010")
                    Call asSetMailMsg("商品情報の最終取込日の取得に失敗しました：" & apstrPath)
                    Exit Function
                End If
                
            Case Else
                Call csPutLog("afMainImport_PerFolder", "商品情報の最終取込日の取得に失敗しました：" & apstrPath, "Err_fmp010")
                Call asSetMailMsg("商品情報の最終取込日の取得に失敗しました：" & apstrPath)
                Exit Function
        End Select
    End If

    '▼▼▼▼▼ 取込対象ファイル毎ループここから ▼▼▼▼▼
    For xIdx = 0 To cGetArrayCount2(xLzhNmArray) - 1
    
        '取込処理にて使用する処理開始日時を取得
        apstrShoriStartTime = Format(Now, "yyyy/mm/dd hh:nn:ss")
        
        'ファイル名から日付を取得
        xFileNm() = Split(xLzhNmArray(xIdx), ".")
        '拡張子を除く、右から8桁が出力日
        xTempTimeStamp = Right(xFileNm(0), 8)
        apFileTimeStamp = Left(xTempTimeStamp, 4) & "/" & Mid(xTempTimeStamp, 5, 2) & "/" & Right(xTempTimeStamp, 2)
        
        '商品情報取得の場合
        If apHikisu = CON_SYOUHIN_CAPTURE Then
            xMsg = "【全商品情報取込:】" & xLzhNmArray(xIdx)
            
        '公開情報取得の場合
        ElseIf apHikisu = CON_KOUKAI_CAPTURE Then
            If aplngGyosyaCd = 0 Then
                xMsg = "【FDB:" & aplngKigyoCD & "(" & IIf(apIntKigyoKbn = 2, "仕入先", "企業") & ")】" & xLzhNmArray(xIdx)
            Else
                xMsg = "【業者CD:" & aplngGyosyaCd & "】 " & xLzhNmArray(xIdx)
            End If
        End If
        
        '公開情報取の場合、M_FDBﾃﾞｰﾀ取込管理の 企業区分=0 and 企業CD=0 の最終取込日の値より最新のファイルは処理しない
        If apHikisu = CON_KOUKAI_CAPTURE And aplngGyosyaCd = 0 Then
            If xTempTimeStamp > apCaptureDate Then
                'ファイル名から日付を取得
                xMsg = "" & xMsg & " " & apFileTimeStamp & "の商品情報取込未完了のため取込中止"
                apUpdateErrFlg = 1
                Call csPutLog("afMainImport_PerFolder", xMsg, "fmp010", apLogFlg)
                Call asSetMailMsg(xMsg)
                Exit For
            End If
        End If
        
        Call csPutLog("afMainImport_PerFolder", "データ取込開始" & xMsg, "fmp010", apLogFlg)
        Call asSetMailMsg(xMsg)
        
        '--------------------------------------------------------
        ' 処理対象ファイル毎の取込処理実行
        '--------------------------------------------------------
        'フラグの初期化
        apTorikomiErrMsgFlg = 0
        
        Call afMainImport_PerFile(xLzhNmArray(xIdx))
        
        '--------------------------------------------------------
        ' 処理対象ファイルをバックアップへ移動 + 解凍後ファイルを削除
        '--------------------------------------------------------
        If afMoveToBkup(xLzhNmArray(xIdx)) = False Then
            Exit Function
        End If
               
        '--------------------------------------------------------
        'エラー件数が1件以上場合
        '　処理対象企業での処理は中断し、別企業の処理へ
        '--------------------------------------------------------
        If aplngErrorCount > 0 Or apTorikomiErrMsgFlg = 1 Then
            Call csPutLog("afMainImport_PerFolder", "取込処理実行中にエラーが発生しました。対象企業での処理を中断します。" & xMsg, "fmp010", apLogFlg)
            Exit For
        Else
            '--------------------------------------------------------
            '最終取込日更新
            '--------------------------------------------------------
            If afCaptureDayUpdate() = False Then
                Exit Function
            End If

        End If


    Next
    '▲▲▲▲▲ 取込対象ファイル毎ループここまで ▲▲▲▲▲
    
    '正常終了
    afMainImport_PerFolder = True
    
End Function


Private Function afGetLzhNm(ByRef rLzhNmArray() As String) As Boolean
'************************************************************************
'*  関数名    : afGetLzhNm()
'*  機能概要  : 受信ﾊﾟｽ内にあるLzhﾌｧｲﾙ名を取得
'*  引数      : rLzhNmArray  (out)取得Lzhﾌｧｲﾙ名返却配列
'*  戻り値    : True:正常 False:異常
'*  更新履歴  : 2008/11/06 新規作成  by 大庭
'*            : Rev19.9.10 No.19_021  FDB連携正常化に伴う改修(s-998) by 小川
'*            : Rev19.11.27 No.35 FDB連携正常化に伴う追加改修 (s-1013) by 岩武
'************************************************************************
    Dim xIdx As Long
    Dim xFile As File
    Dim xFSO As FileSystemObject
    Dim xFileNm As String
    Dim xFileNm2() As String 'ファイル名から出力日を取得するための一時的な変数
    Dim xMsg As String
    Dim xTempFileArray() As String
    Dim xTimeStamp As String
    Dim xCnt As Long

On Error GoTo ErrProc
    
    afGetLzhNm = False

    Set xFSO = New FileSystemObject
    
    'Folder オブジェクトを取得する
    Dim xFolder As Folder
    Set xFolder = xFSO.GetFolder(apstrPath)

    '受信ﾊﾟｽ内にあるLzhﾌｧｲﾙ名を配列に格納
    For Each xFile In xFolder.Files
        xFileNm = Trim(xFile.Name)
        xTimeStamp = xFile.DateLastModified
        If UCase(Right(xFileNm, 3)) = "LZH" Or UCase(Right(xFileNm, 3)) = "ZIP" Then
            ReDim Preserve xTempFileArray(1, xIdx)
            xTempFileArray(0, xIdx) = xFileNm
            
            If aplngGyosyaCd = 0 Then
                '拡張子を除く、右から8桁が出力日、その手前2桁がカウント数
                xFileNm2() = Split(xFileNm, ".")
                'FDB連携の場合、出力日＋カウント数の順に並べ替え
                xTempFileArray(1, xIdx) = Right(xFileNm2(0), 8) & Left(Right(xFileNm2(0), 10), 2)
            Else
                '仕入先連携の場合、タイムスタンプにて判定を行う
                xTempFileArray(1, xIdx) = xTimeStamp
            End If
            
            xIdx = xIdx + 1
        End If
    Next xFile

    '参照を解放
    Set xFSO = Nothing
    Set xFolder = Nothing
    Set xFile = Nothing

    'ファイル件数取得
    xCnt = cGetArrayCount2(xTempFileArray)

    Dim xOldest As String

    '2件以上ある場合→タイムスタンプ順に並べ替え
    Dim xOldestTS   As String
    Dim xOldestIdx As Long
    Dim xIdxS As Long

    'フラグの初期化
    apFileNoneFlg = 0

    If xCnt <> 0 Then
        ReDim rLzhNmArray(UBound(xTempFileArray, 2))
        For xIdxS = 0 To UBound(rLzhNmArray)
            xOldestTS = xTempFileArray(1, 0)
            xOldestIdx = 0
            For xIdx = 0 To UBound(xTempFileArray, 2)
                If xTempFileArray(1, xIdx) < xOldestTS Then
                    xOldestTS = xTempFileArray(1, xIdx)
                    xOldestIdx = xIdx
                End If
            Next
            rLzhNmArray(xIdxS) = xTempFileArray(0, xOldestIdx)
            xTempFileArray(1, xOldestIdx) = "9999/99/99 99:99:99"
        Next
    Else
        '商品情報取得の場合
        If apHikisu = CON_SYOUHIN_CAPTURE Then
            'ファイルがなかったとき
            xMsg = "【全商品情報取込】" & "対象ファイル無し"

        End If
        '公開情報取得の場合
        If apHikisu = CON_KOUKAI_CAPTURE Then
            'ファイルがなかったとき
            If aplngGyosyaCd = 0 Then
                xMsg = "【FDB:" & aplngKigyoCD & "(" & IIf(apIntKigyoKbn = 2, "仕入先", "企業") & ")】 " & "対象ファイル無し"

            Else
                xMsg = "【業者CD:" & aplngGyosyaCd & "】 対象ファイル無し"

            End If
        End If
            
            apFileNoneFlg = 1
            Call csPutLog("afGetLzhNm", xMsg, "fmp010", apLogFlg)
            Call asSetMailMsg(xMsg)
    End If

    '正常終了
    afGetLzhNm = True

    Exit Function

'===== 異常処理 =====
ErrProc:
    If dbErrDescription = "" Then dbErrDescription = Err.Description
    Call csPutLog("afGetLzhNm", dbErrDescription, "Err_fmp010")
    Call asSetMailMsg(CStr(dbErrDescription))
    apErrorFlg = False
End Function



Private Function afMainImport_PerFile(ByVal vFileName As String) As Boolean
'************************************************************************
'*  関数名    : afMainImport_PerFile()
'*  機能概要  : データ取込処理（ファイル毎処理）
'*  引数      : vFileName : ファイル名
'*  戻り値    : True:正常 False:異常
'*  更新履歴  : Rev12.9.14 新規作成  by 鈴木
'*            : Rev19.9.10 No.19_021  FDB連携正常化に伴う改修(s-998) by 小川
'************************************************************************
    Dim xIdx As Integer
    Dim RetryCount As Integer
    
    afMainImport_PerFile = False
    
    '--------------------------------------------------------
    ' 処理対象ファイルを解凍
    '--------------------------------------------------------
    If afDecompressor(apstrPath & vFileName, apstrPath) = False Then
        Call csPutLog("afMainImport_PerFile", "ファイル解凍に失敗しました", "fmp010", apLogFlg)
        Exit Function
    End If
        
    RetryCount = -1
RetryProc:  '←←←←リトライ開始場所
    RetryCount = RetryCount + 1 'リトライ回数加算
    'リトライは一回だけ
    If RetryCount > 1 Then
        Call csPutLog("afMainImport_PerFile", "リトライ回数オーバー", "fmp010", apLogFlg)
        Call asSetMailMsg("リトライ回数オーバー")
        apErrorFlg = False
        Exit Function
    End If
    If RetryCount > 0 Then
        Call csPutLog("afMainImport_PerFile", "リトライ開始：" & RetryCount & "回目", "fmp010", apLogFlg)
        Call asSetMailMsg("リトライ実行")
    End If
    
    '--------------------------------------------------------
    ' ワークテーブルをクリア
    '--------------------------------------------------------
    If afDeleteWork() = False Then
        Call csPutLog("afMainImport_PerFile", "ワークテーブルのクリアに失敗しました", "fmp010", apLogFlg)
        GoTo RetryProc
    End If
    
    '--------------------------------------------------------
    ' Data1～4.CSV読込 ⇒ ワークテーブルに登録
    ' 　ただし公開設定のみの処理を行う場合は、商品情報（DATA1.csv）しか参照しない
    '--------------------------------------------------------
    aplngErrorCount = 0
    
    '公開設定のみの場合
    If apHikisu = CON_KOUKAI_CAPTURE And aplngGyosyaCd = 0 Then
        If afImportCsvData(0) = False Then
            Call csPutLog("afMainImport_PerFile", "CSVファイルの読込みに失敗しました", "fmp010", apLogFlg)
            GoTo RetryProc
        End If
    Else
        For xIdx = 0 To 3
            If afImportCsvData(xIdx) = False Then
                Call csPutLog("afMainImport_PerFile", "CSVファイルの読込みに失敗しました", "fmp010", apLogFlg)
                GoTo RetryProc
            End If
        Next
    End If
    
    '--------------------------------------------------------
    ' 画像の処理
    ' 商品情報取込の場合、もしくは仕入先が直接取込データ配置した場合(M_FDB仕入先)に画像・添付ファイルの取込を行う
    '--------------------------------------------------------
    If Not (apHikisu = CON_KOUKAI_CAPTURE And aplngGyosyaCd = 0) Then
        If afImportBinaryData() = False Then
            Call csPutLog("afMainImport_PerFile", "画像ファイルの処理に失敗しました", "fmp010", apLogFlg)
            GoTo RetryProc
        End If
    End If
    
    '--------------------------------------------------------
    ' ワークテーブル ⇒ 実テーブルへデータ登録
    '--------------------------------------------------------
    If afWorkToMaster() = False Then
        Call csPutLog("afMainImport_PerFile", "ワークデータの実データ登録処理に失敗しました", "fmp010", apLogFlg)
        GoTo RetryProc
    End If
    
    '正常終了
    afMainImport_PerFile = True
    
End Function



Public Function afDecompressor(ByVal vFilepath As String, ByVal vDestinationFilepath As String) As Boolean
'**************************************************************************
'*  関数名    : afDecompressor
'*  機能概要  : LZH又はZIPファイル内の全ファイルを指定フォルダに解凍する
'*  引数      : vFilepath         圧縮ファイルのパス
'*            : vDestinationFilepath 解凍先パス（末尾に\マーク有）
'*  戻り値    : True:正常 False:異常
'*  更新履歴  : 2008/11/06 新規作成  by 大庭
'*            : Rev11.8.11 ZIP形式対応 by oisi
'*            : Rev12.2.6  ZIP解凍方法変更 by 田坂
'*            : Rev12.9.19 ZIPのTempフォルダ削除処理追加 by 田坂
'*            : Rev15.3.10 ZIP解凍の方法を修正(サーバー移行によりMドライブへの直接解凍ができなくなったため) by 鈴木
'**************************************************************************
    Dim xRet As String * 255
    Dim xSendStr As String
    Dim xRetCd As Long
    Dim xFileNmLength As Integer
    Dim xIdx As Long
    Dim xFSO As FileSystemObject
    Dim xFolder As Folder
    Dim xFile As File
    Dim xTempPath As String
    
On Error GoTo ErrProc
    
    afDecompressor = False

    'FileSystemObject取得
    Set xFSO = New FileSystemObject

    '解凍処理を実施
    If UCase(Right(vFilepath, 3)) = "ZIP" Then

        Call csPutLog("afDecompressor", "ZIPファイル解凍", "fmp010", apLogFlg)

        'カレントフォルダに作業用フォルダ作成
        Dim xTempFolderPath As String
        xTempFolderPath = App.Path & "\fmf010Work"

        If xFSO.FolderExists(xTempFolderPath) Then

            Call xFSO.DeleteFile(xTempFolderPath & "\*.*")
        Else
            Call xFSO.CreateFolder(xTempFolderPath)
        End If

        Dim zipFile As Variant
        Dim unzipFolder As Variant
        Dim sh As Shell32.Shell
        zipFile = vFilepath 'zipファイル
        unzipFolder = vDestinationFilepath '解凍フォルダ
        Set sh = New Shell32.Shell
        sh.NameSpace(xTempFolderPath).CopyHere sh.NameSpace(zipFile).Items
        Set sh = Nothing
        If Err.Number <> 0 Then
            dbErrDescription = "UnZip実行エラー"
            Call xFSO.CreateFolder(xTempFolderPath)
            GoTo ErrProc
        End If
        '解凍ファイルを移動
        Call xFSO.MoveFile(xTempFolderPath & "\*.*", vDestinationFilepath)
        '作業用フォルダを削除
        Call xFSO.DeleteFolder(xTempFolderPath)
        
    Else
        Call csPutLog("afDecompressor", "LZHファイル解凍", "fmp010", apLogFlg)
        xSendStr = "e -n -f -gm1 " & Trim$(vFilepath) & " " & Trim$(vDestinationFilepath) & " -jyo"
        xRetCd = Unlha(0, Trim$(xSendStr), xRet, 255) 'UnLHA実行

        If xRetCd <> 0 Then
            dbErrDescription = "UnLHA実行エラー"
            GoTo ErrProc
        End If
    End If

    '解凍されたファイルを配列に保存
    Erase apstrAllFileNm
    
    Set xFolder = xFSO.GetFolder(vDestinationFilepath)

    xIdx = 0

    For Each xFile In xFolder.Files
        xTempPath = xFile.Path
        If UCase(Right(xTempPath, 3)) <> "LZH" And UCase(Right(xTempPath, 3)) <> "ZIP" And Right(xTempPath, 10) <> "\Thumbs.db" Then
            ReDim Preserve apstrAllFileNm(xIdx)
            apstrAllFileNm(xIdx) = xFile.Path
            xIdx = xIdx + 1
        End If
    Next xFile
    'Zipの場合、TEMPフォルダに残骸が残るので削除
    If UCase(Right(vFilepath, 3)) = "ZIP" Then
        Dim xTempFolder As Folder
        Set xFolder = xFSO.GetSpecialFolder(2)
'        Call xFSO.DeleteFolder(xFolder.Path & "\*.zip*", True)
'        ↑の方法では権限の問題で削除出来ない為、↓の方法で削除する
        For Each xTempFolder In xFolder.SubFolders
            If InStr(xTempFolder.Name, xFSO.GetFileName(vFilepath)) > 0 Then
                Call xTempFolder.Delete(True)
            End If
        Next xTempFolder
    End If
    Set xFSO = Nothing
    Set xFolder = Nothing
    Set xFile = Nothing
    
    '正常終了
    afDecompressor = True

    Exit Function

ErrProc:
    If dbErrDescription = "" Then dbErrDescription = Err.Description
    Call csPutLog("afDecompressor", Err.Number & ":" & dbErrDescription, "Err_fmp010")
    Call asSetMailMsg(CStr(dbErrDescription))
    apErrorFlg = False
    Set xFSO = Nothing
    Set xFolder = Nothing
    Set xFile = Nothing
End Function


Private Function afImportCsvData(ByVal vMasterCd As Integer) As Boolean
'************************************************************************
'*  関数名    : afImportCsvData()
'*  機能概要  : DATA1.CSV～DATA4.CSVをワークに取込
'*  引数      : vMasterCd    ﾏｽﾀ識別CD（0:商品 1:ITF 2:内訳 3:画像）
'*  戻り値    : True:正常 False:異常
'*  更新履歴  : 2008/11/06 新規作成  by 大庭
'*            : 2010/06/29 品質詳細2追加  by 樋野
'*            : Rev12.2.6 不要テーブル(M_FDB画像情報2,M_履歴_FDB画像情報2)削除対応 by 田坂
'*            : Rev19.9.10 No.19_021  FDB連携正常化に伴う改修(s-998) by 小川
'************************************************************************
    Dim xMsg As String
    Dim xFreefile As Integer    'ﾌｧｲﾙﾅﾝﾊﾞｰ
    Dim xRowString As String
    Dim xCsvNm As String
    Dim xErrMsg As String
    
    Dim xHinshituFlg As Integer '品質公開判定ﾌﾗｸﾞ
    Dim xKakakuFlg As Integer   '価格公開判定ﾌﾗｸﾞ

On Error GoTo ErrProc:

    afImportCsvData = False

    aplngImportCount = 0

    xCsvNm = "DATA" & vMasterCd + 1 & ".CSV"
    
    'DATA.CSVがあるかどうか
    If Dir(apstrPath & xCsvNm) = "" Then
        afImportCsvData = True
        Exit Function
    End If

    xFreefile = FreeFile
    Open apstrPath & xCsvNm For Input As xFreefile

    '読み終わるまでループ
    Do Until EOF(xFreefile) = True
    
        '次行読込
        Line Input #xFreefile, xRowString

        'ｴﾗｰﾌﾗｸﾞｵﾌ
        apTorikomiErrFlg = 0
        
        '★CSV→配列
        If afCsvToArray(xRowString, xCsvNm) = False Then
            Exit Function
        End If
        
        '★項目数判定
        If UBound(apstrCsvData) + 1 <> apColumnCountData(vMasterCd) Then
            xErrMsg = "DATA" & vMasterCd + 1 & ".CSV（" & aplngImportCount + 1 & "行目）項目数が一致しません"
            Call asSetMailMsg(xErrMsg)
            'apErrorFlg = False

            'ｴﾗｰ判定ﾃｰﾌﾞﾙへ
            Select Case vMasterCd
            Case 0, 2, 3 '商品,内訳,画像
                If afInsErrTable(aplngGyosyaCd, apstrCsvData(1), apstrCsvData(2), apstrCsvData(3)) = False Then
                    Exit Function
                End If
            Case 1       'ITF
                If afInsErrTable(aplngGyosyaCd, apstrCsvData(2), apstrCsvData(3), apstrCsvData(4)) = False Then
                    Exit Function
                End If
            End Select
            
        Else

            '★配列→WORK
            Select Case vMasterCd
            Case 0
                '取込判定
                If afUpdHantei(aplngGyosyaCd, xHinshituFlg, xKakakuFlg, apstrCsvData()) Then
                    If (apHikisu = CON_SYOUHIN_CAPTURE And apTorikomiErrFlg = 0) Or (apHikisu = CON_KOUKAI_CAPTURE And aplngGyosyaCd <> 0 And apTorikomiErrFlg = 0) Then
                        If afArrayToWork(vMasterCd, "M_FDB商品情報_商品基本他", apSyouhinKihonM(), apCol_SyouhinKihonM) = False Then
                            Close #xFreefile
                            Exit Function
                        End If
                        If afArrayToWork(vMasterCd, "M_FDB商品情報_価格他", apSyouhinKakakuM(), apCol_SyouhinKakakuM) = False Then
                            Close #xFreefile
                            Exit Function
                        End If
                        If afArrayToWork(vMasterCd, "M_FDB商品情報_品質一般", apSyouhinIppanM(), apCol_SyouhinIppanM) = False Then
                            Close #xFreefile
                            Exit Function
                        End If
                        If afArrayToWork(vMasterCd, "M_FDB商品情報_ｱﾚﾙｹﾞﾝ他", apSyouhinAllergyM(), apCol_SyouhinAllergyM) = False Then
                            Close #xFreefile
                            Exit Function
                        End If
                        If afArrayToWork(vMasterCd, "M_FDB商品情報_計算用栄養成分", apSyouhinKeisanEiyouM(), apCol_SyouhinKeisanEiyouM) = False Then
                            Close #xFreefile
                            Exit Function
                        End If
                        If afArrayToWork(vMasterCd, "M_FDB商品情報_表示用栄養成分", apSyouhinHyojiEiyouM(), apCol_SyouhinHyojiEiyouM) = False Then
                            Close #xFreefile
                            Exit Function
                        End If
                        If afArrayToWork(vMasterCd, "M_FDB商品情報_表示1", apSyouhinHyoji1M(), apCol_SyouhinHyoji1M) = False Then
                            Close #xFreefile
                            Exit Function
                        End If
                        If afArrayToWork(vMasterCd, "M_FDB商品情報_表示2", apSyouhinHyoji2M(), apCol_SyouhinHyoji2M) = False Then
                            Close #xFreefile
                            Exit Function
                        End If
                        If afArrayToWork(vMasterCd, "M_FDB商品情報_品質詳細", apSyouhinSyosaiM(), apCol_SyouhinSyosaiM) = False Then
                            Close #xFreefile
                            Exit Function
                        End If
                        If afArrayToWork(vMasterCd, "M_FDB商品情報_品質詳細2", apSyouhinSyosai2M(), apCol_SyouhinSyosai2M) = False Then      '100629追加
                            Close #xFreefile
                            Exit Function
                        End If
                    End If
                End If
                If apHikisu = CON_KOUKAI_CAPTURE And aplngGyosyaCd = 0 And apTorikomiErrFlg = 0 Then
                '公開設定
                    If Not (afUpdKokaiHantei(apstrCsvData(), xHinshituFlg, xKakakuFlg)) Then Exit Function
                    If afMakerRegistProductWorkInsert(apstrCsvData(), xHinshituFlg, xKakakuFlg) = False Then
                        Close #xFreefile
                        Exit Function
                    End If
                End If
            Case 1
                If afArrayToWork(vMasterCd, "M_FDBITF情報", apITFM(), apCol_ITFM) = False Then
                    Close #xFreefile
                    Exit Function
                End If

            Case 2
                If afArrayToWork(vMasterCd, "M_FDB内訳情報", apUchiwakeM(), apCol_UchiwakeM) = False Then
                    Close #xFreefile
                    Exit Function
                End If

            Case 3
                If afArrayToWork(vMasterCd, "M_FDB画像情報", apGazouM(), apCol_GazouM) = False Then
                    Close #xFreefile
                    Exit Function
                End If
            End Select

        End If

        aplngImportCount = aplngImportCount + 1
        'マスタ未登録商品有の場合、エラーのカウントアップは行わない
        If apTorikomiErrFlg <> 0 And apTorikomiErrMsgFlg = 0 Then
            aplngErrorCount = aplngErrorCount + 1
            '最大エラー件数との判定
            If aplngErrorCount > CON_MAXERRORCOUNT Then
                xMsg = "処理中断（エラー件数が" & CON_MAXERRORCOUNT & "件を超えました）"
                Call asSetMailMsg(xMsg)
                Call csPutLog("afImportCsvData", xMsg, "fmp010", apLogFlg)

                Close #xFreefile
                Exit Function
            End If
        End If

    Loop

    Close #xFreefile

    'ログ・メール用メッセージ設定
    If aplngErrorCount = 0 Then
        xMsg = xCsvNm & " ワーク取込" & aplngImportCount & "行"
    Else
        xMsg = xCsvNm & " ワーク取込" & aplngImportCount - aplngErrorCount & "行 エラー" & aplngErrorCount & "行"
    End If
    
    If apHikisu = CON_KOUKAI_CAPTURE Then
        'マスタ未登録の商品があった場合
        If apTorikomiErrMsgFlg = 1 Then
            Call csPutLog("afImportCsvData", "マスタ未登録商品が存在しました", "Err_fmp010")
        End If
    End If

    Call asSetMailMsg(xMsg)
    Call csPutLog("afImportCsvData", xMsg, "fmp010", apLogFlg)

    afImportCsvData = True

Exit Function

'===== 異常処理 =====
ErrProc:
    If dbErrDescription = "" Then dbErrDescription = Err.Description
    Call csPutLog("afImportCsvData", dbErrDescription, "Err_fmp010")
    Call asSetMailMsg(CStr(dbErrDescription))
    'apErrorFlg = False
End Function


Private Function afCsvToArray(ByVal vRowString As String, ByVal vFile As String) As Boolean
'************************************************************************
'*  関数名    : afCsvToArray()
'*  機能概要  : CSV読込データ → 配列
'*  引数      : vRowString   CSV読込データ（1行分）
'*            : vFile        CSV名
'*  戻り値    : True:正常 False:異常
'*  更新履歴  : 2008/11/06 新規作成  by 大庭
'************************************************************************
Dim xIdx As Long
Dim xIdxS As Long
Dim xFileNm As String       'ﾌｧｲﾙ名称
Dim xTempStr As String
Dim xFldCnt As Long

afCsvToArray = False

On Error GoTo Error_Proc

    Erase apstrCsvData()
    For xIdx = 1 To Len(vRowString)

        Select Case Mid(vRowString, xIdx, 1)
            Case Chr(34)    'ダブルクォーテーション
                For xIdxS = xIdx + 1 To Len(vRowString)
                    If Mid(vRowString, xIdxS, 1) = Chr(34) Then
                        xIdxS = xIdxS + 1
                        If xIdxS <= Len(vRowString) Then
                            If Mid(vRowString, xIdxS, 1) = Chr(34) Then
                                'ダブルクォーテーションを加える
                                xTempStr = xTempStr & Chr(34)
                            Else
                                '現フィールド終了
                                ReDim Preserve apstrCsvData(xFldCnt)
                                apstrCsvData(xFldCnt) = xTempStr
                                xFldCnt = xFldCnt + 1
                                xTempStr = ""
                                xIdx = xIdxS
                                Exit For
                            End If
                        Else
                            '現フィールド終了
                            ReDim Preserve apstrCsvData(xFldCnt)
                            apstrCsvData(xFldCnt) = xTempStr
                            xFldCnt = xFldCnt + 1
                            xTempStr = ""
                            xIdx = xIdxS
                            Exit For
                        End If
                    Else
                        xTempStr = xTempStr & Mid(vRowString, xIdxS, 1)
                    End If
                Next
            Case Chr(44)    'カンマ
                ReDim Preserve apstrCsvData(xFldCnt)
                apstrCsvData(xFldCnt) = xTempStr
                xFldCnt = xFldCnt + 1
                xTempStr = ""
            Case Else
                'その他
                xTempStr = xTempStr & Mid(vRowString, xIdx, 1)
        End Select
    Next

    ReDim Preserve apstrCsvData(xFldCnt)
    apstrCsvData(xFldCnt) = xTempStr

afCsvToArray = True

Exit Function

'===== 異常処理 =====
Error_Proc:
    dbErrDescription = vFile & "（" & aplngImportCount + 1 & "行目）" & Err.Description
    Call csPutLog("afCsvToArray", dbErrDescription, "Err_fmp010")
    Call asSetMailMsg(CStr(dbErrDescription))
    apTorikomiErrFlg = 1
End Function

Private Function afArrayToWork(ByVal vMasterCd As Integer, ByVal vTblNm As String, ByRef vMasterArray() As String, ByVal vColumn As String) As Boolean
'************************************************************************
'*  関数名    : afArrayToWork()
'*  機能概要  : 配列 → ワーク
'*  引数      : vMasterCd    ﾏｽﾀ識別CD（0:商品 1:ITF 2:内訳 3:画像）
'*            : vTblNm       取込先ﾏｽﾀ名称
'*            : vMasterArray 取得データ格納配列
'*            : vColumn      ｶﾗﾑ名格納変数（ｶﾝﾏ編集値）
'*  戻り値    : True:正常 False:異常
'*  更新履歴  : 2008/11/06 新規作成  by 大庭
'*            : 2009/12/15 Rev9.12.11 Finet複数ﾕｰｻﾞ対応,履歴保持 by 池松
'************************************************************************
Const COL_IDX As Integer = 0
Const COL_NAME As Integer = 1
Const COL_KATA As Integer = 2

Dim xSql As String
Dim xValue As String
Dim xColIdx As Integer
Dim xErrMsg As String

On Error Resume Next

    afArrayToWork = False

    '★INSERT
    xValue = "'','" & apstrStartTime & "'," & aplngGyosyaCd
    For xColIdx = 0 To UBound(vMasterArray, 2)

        '登録値
        Select Case vMasterArray(COL_KATA, xColIdx)
        Case "0"
            '数値ﾀｲﾌﾟ
            If Trim(apstrCsvData(vMasterArray(COL_IDX, xColIdx) - 1)) <> "" Then
                xValue = xValue & "," & Replace(apstrCsvData(vMasterArray(COL_IDX, xColIdx) - 1), "'", "''")
            Else
                'ﾚｺｰﾄﾞ連番=Nullの時、0を挿入する
                If (vMasterCd = 0 And xColIdx = 90) Or (vMasterCd = 1 And xColIdx = 91) Then
                    xValue = xValue & ",0"
                Else
                    xValue = xValue & ",null"
                End If
            End If
        Case "1"
            '文字ﾀｲﾌﾟ
            xValue = xValue & ",'" & Replace(apstrCsvData(vMasterArray(COL_IDX, xColIdx) - 1), "'", "''") & "'"
        Case "2"
            '日付ﾀｲﾌﾟ
            If Len(apstrCsvData(vMasterArray(COL_IDX, xColIdx) - 1)) <> 8 Then
                xValue = xValue & ",''"
            Else
                xValue = xValue & ",'" & Left(apstrCsvData(vMasterArray(COL_IDX, xColIdx) - 1), 4) & "/"
                xValue = xValue & Mid(apstrCsvData(vMasterArray(COL_IDX, xColIdx) - 1), 5, 2) & "/"
                xValue = xValue & Mid(apstrCsvData(vMasterArray(COL_IDX, xColIdx) - 1), 7, 2) & "'"
            End If
        End Select
    Next

    xValue = xValue & ",'','" & apstrStartTime & "'"

    xSql = "insert into W" & vTblNm
    xSql = xSql & "([SESSIONID],[作成日時]," & "[業者CD]" & vColumn & ",[ﾕｰｻﾞID],[更新日付])"
    xSql = xSql & " values "
    xSql = xSql & "(" & xValue & ")"

    adoConn.Execute xSql

    If Err <> 0 Then
        xErrMsg = "W" & vTblNm & "（" & aplngImportCount + 1 & "行目）" & Err.Description
        Call csPutLog("afArrayToWork", xErrMsg, "Err_fmp010")
        Call asSetMailMsg(xErrMsg)
        'apErrorFlg = False

        'ｴﾗｰ判定ﾃｰﾌﾞﾙへ
        Select Case vMasterCd
        Case 0, 2, 3 '商品,内訳,画像
            If afInsErrTable(aplngGyosyaCd, apstrCsvData(1), apstrCsvData(2), apstrCsvData(3)) = False Then
                Exit Function
            End If
        Case 1 'ITF
            If afInsErrTable(aplngGyosyaCd, apstrCsvData(2), apstrCsvData(3), apstrCsvData(4)) = False Then
                Exit Function
            End If
        End Select
    End If

    afArrayToWork = True

Exit Function

ErrProc:
    If dbErrDescription = "" Then dbErrDescription = Err.Description
    Call csPutLog("afArrayToWork", dbErrDescription, "Err_fmp010")
    Call asSetMailMsg(CStr(dbErrDescription))
    'apErrorFlg = False
End Function


Private Function afMakerRegistProductWorkInsert(ByRef vMasterArray() As String, ByRef rHinshitu As Integer, ByRef rKakaku As Integer)
'************************************************************************
'*  関数名    : afMakerRegistProductWorkInsert()
'*  機能概要  : WK_FDBﾒｰｶｰ登録商品作成処理
'*  引数      : なし
'*  戻り値    : True:正常 False:異常
'*  更新履歴  : 2009/04/28 新規作成  by tamura
'*            : 2010/01/07 Rev9.12.11 1件ずつ保持するように変更 by 池松
'************************************************************************
Dim xSql As String
Dim xIdx As Long
Dim xErrMsg As String
Dim xKeyArray() As String

On Error GoTo ErrProc

    afMakerRegistProductWorkInsert = False

    If apIntKigyoKbn = 2 Then
    '仕入先で取得時

        xSql = "insert into WM_FDBﾒｰｶｰ登録商品_IN ("
        xSql = xSql & " SESSIONID"
        xSql = xSql & ",作成日時"
        xSql = xSql & ",ASPITﾒｰｶｰCD"
        xSql = xSql & ",メーカーコード"
        xSql = xSql & ",メーカープライベートコード"
        xSql = xSql & ",共通商品コード"
        xSql = xSql & ",指定業者CD"
        xSql = xSql & ",非公開ﾌﾗｸﾞ"
        xSql = xSql & ",ﾌｧｲﾈｯﾄﾌﾗｸﾞ"
        xSql = xSql & ",品質非公開ﾌﾗｸﾞ"
        xSql = xSql & ",価格非公開ﾌﾗｸﾞ"
        xSql = xSql & ",ﾕｰｻﾞID"
        xSql = xSql & ",更新日付"
        xSql = xSql & ") values "
        xSql = xSql & "("
        xSql = xSql & "'', "
        xSql = xSql & "'" & apstrStartTime & "', "
        xSql = xSql & "0,"
        xSql = xSql & "'" & vMasterArray(1) & "', "
        xSql = xSql & "'" & vMasterArray(2) & "', "
        xSql = xSql & "'" & vMasterArray(3) & "', "
        xSql = xSql & aplngKigyoCD & ","
        xSql = xSql & "0, "
        xSql = xSql & "1, "
        xSql = xSql & rHinshitu & ","
        xSql = xSql & rKakaku & ","
        xSql = xSql & "'FMP010', "
        xSql = xSql & "'" & apstrStartTime & "')"

        adoConn.Execute xSql

        xSql = "insert into WM_FDBﾒｰｶｰ登録商品_IN ("
        xSql = xSql & " SESSIONID"
        xSql = xSql & ",作成日時"
        xSql = xSql & ",ASPITﾒｰｶｰCD"
        xSql = xSql & ",メーカーコード"
        xSql = xSql & ",メーカープライベートコード"
        xSql = xSql & ",共通商品コード"
        xSql = xSql & ",指定業者CD"
        xSql = xSql & ",非公開ﾌﾗｸﾞ"
        xSql = xSql & ",ﾌｧｲﾈｯﾄﾌﾗｸﾞ"
        xSql = xSql & ",品質非公開ﾌﾗｸﾞ"
        xSql = xSql & ",価格非公開ﾌﾗｸﾞ"
        xSql = xSql & ",ﾕｰｻﾞID"
        xSql = xSql & ",更新日付)"
        xSql = xSql & " SELECT "
        xSql = xSql & "'', "
        xSql = xSql & "'" & apstrStartTime & "', "
        xSql = xSql & "0,"
        xSql = xSql & "'" & vMasterArray(1) & "', "
        xSql = xSql & "'" & vMasterArray(2) & "', "
        xSql = xSql & "'" & vMasterArray(3) & "', "
        xSql = xSql & "M_仕入先グループ.関連仕入先CD,"
        xSql = xSql & "0, "
        xSql = xSql & "1, "
        xSql = xSql & rHinshitu & ","
        xSql = xSql & rKakaku & ","
        xSql = xSql & "'FMP010', "
        xSql = xSql & "'" & apstrStartTime & "'"
        xSql = xSql & " FROM M_仕入先グループ"
        xSql = xSql & " WHERE 仕入先CD=" & aplngKigyoCD

        adoConn.Execute xSql
    Else

        xSql = "insert into WM_FDB公開商品設定 ("
        xSql = xSql & " SESSIONID"
        xSql = xSql & ",作成日時"
        xSql = xSql & ",仕入先CD"
        xSql = xSql & ",企業CD"
        xSql = xSql & ",業者CD"
        xSql = xSql & ",メーカーコード"
        xSql = xSql & ",メーカープライベートコード"
        xSql = xSql & ",共通商品コード"
        xSql = xSql & ",品質非公開ﾌﾗｸﾞ"
        xSql = xSql & ",価格非公開ﾌﾗｸﾞ"
        xSql = xSql & ",ﾕｰｻﾞID"
        xSql = xSql & ",更新日付"
        xSql = xSql & ") values "
        xSql = xSql & "("
        xSql = xSql & "'', "
        xSql = xSql & "'" & apstrStartTime & "', "
        xSql = xSql & "0,"
        xSql = xSql & aplngKigyoCD & ","
        xSql = xSql & "0,"
        xSql = xSql & "'" & vMasterArray(1) & "', "
        xSql = xSql & "'" & vMasterArray(2) & "', "
        xSql = xSql & "'" & vMasterArray(3) & "', "
        xSql = xSql & rHinshitu & ","
        xSql = xSql & rKakaku & ","
        xSql = xSql & "'FMP010', "
        xSql = xSql & "'" & apstrStartTime & "')"

        adoConn.Execute xSql
    End If

    afMakerRegistProductWorkInsert = True

Exit Function

ErrProc:
    If dbErrDescription = "" Then dbErrDescription = Err.Description
    Call csPutLog("afMakerRegistProductWorkInsert", dbErrDescription & "【SQL】" & xSql, "Err_fmp010")
    Call asSetMailMsg(CStr(dbErrDescription))
    'apErrorFlg = False
End Function

Private Function afImportBinaryData() As Boolean
'************************************************************************
'*  関数名    : afImportBinaryData()
'*  機能概要  : 画像データ・添付ファイルデータを取込
'*  引数      : なし
'*  戻り値    : True:正常 False:異常
'*  更新履歴  : 2008/11/06 新規作成  by 大庭
'*            : 2009/12/15 Rev9.12.11 Finet複数ﾕｰｻﾞ対応,履歴保持 by 池松
'*            : Rev12.2.6 不要テーブル(M_FDB画像情報2,M_履歴_FDB画像情報2)削除対応
'*                        エラーメール対象処理変更 by 田坂
'************************************************************************
Dim xIdx As Long
Dim xIdxStr As Long
Dim xstrTemp As String
Dim xFilelength As Integer
Dim xIdxStrTo As Integer
Dim xKeyArray(3) As String
Dim xIdxKey As Integer
Dim xSql As String
Dim xTempArray() As String
Dim xFileNm As String
Dim xColNm As String
Dim xCnt As Integer
Dim xErrMsg As String
Dim xImportCount As Long

Dim xWhere As String

Dim xTblName As String

On Error Resume Next

    afImportBinaryData = False


    '解凍された全ファイル分ループ
    For xIdx = 0 To UBound(apstrAllFileNm)

        If UCase(Mid(apstrAllFileNm(xIdx), Len(apstrAllFileNm(xIdx)) - 8, 4)) <> "DATA" And UCase(Right(apstrAllFileNm(xIdx), 4)) <> ".CSV" Then

            'ファイル名からKEY項目を切り出す
            '(･･･\メーカーコード^共通商品コード^メーカープライベートコード^画像区分.拡張子)
            xFilelength = Len(apstrAllFileNm(xIdx))
            xIdxStrTo = 4
            xIdxKey = 0
            'ファイルパスの後ろから検索
            For xIdxStr = xIdxStrTo To xFilelength
                xstrTemp = Left(Right(apstrAllFileNm(xIdx), xIdxStr), 1)
                If xstrTemp = "^" Or xstrTemp = "\" Then
                    'キー項目を切り出して配列に保存
                    xKeyArray(xIdxKey) = Mid(apstrAllFileNm(xIdx), xFilelength - xIdxStr + 2, xIdxStr - xIdxStrTo - 1)
                    If xstrTemp = "\" Then
                        'ファイル名を変数に保存
                        xFileNm = Right(apstrAllFileNm(xIdx), xIdxStr - 1)
                        Exit For
                    End If
                    xIdxStrTo = xIdxStr
                    xIdxKey = xIdxKey + 1
                End If
            Next xIdxStr

            If xIdxKey <> 3 Then
                'エラー
                xErrMsg = "画像(" & xFileNm & "）KEY項目取得失敗"
                Call csPutLog("afImportBinaryData", xErrMsg, "Err_fmp010")
                Call asSetMailMsg(xErrMsg)
                'apErrorFlg = False
            Else

                'KEYにて絞込み設定
                xWhere = " 業者CD=" & aplngGyosyaCd
                xWhere = xWhere & " and メーカープライベートコード='" & xKeyArray(1) & "'"
                xWhere = xWhere & " and 共通商品コード='" & xKeyArray(2) & "'"
                xWhere = xWhere & " and メーカーコード='" & xKeyArray(3) & "'"
                xWhere = xWhere & " and SESSIONID=''"
                xWhere = xWhere & " and 作成日時='" & apstrStartTime & "'"

                Select Case xKeyArray(0)
                '★添付ファイルデータ-------------------------------------------
                Case "G09", "G10"

                     'ワークの存在チェック
                    xSql = "select 業者CD from WM_FDB商品情報_品質詳細 "
                    xSql = xSql & "where " & xWhere

                    Select Case cDaoSel2Mem(xSql, xTempArray())
                        Case SQL_SUCCESS
                            If xKeyArray(0) = "G09" Then
                                xColNm = "製造工程図"
                            Else
                                xColNm = "品質規格と管理基準"
                            End If

                            'ワークにとりこみ
                            If cfCreateBinaryDBFromFile(apstrAllFileNm(xIdx), "WM_FDB商品情報_品質詳細", xColNm, xWhere) = False Then
                                'エラー
                                xErrMsg = "画像(" & xFileNm & "）ﾊﾞｲﾅﾘ取込失敗" & dbErrDescription
                                Call csPutLog("afImportBinaryData", xErrMsg, "Err_fmp010")
                                Call asSetMailMsg(xErrMsg)
                                'apErrorFlg = False

                                'エラー判定テーブルへ
                                If afInsErrTable(aplngGyosyaCd, xKeyArray(3), xKeyArray(1), xKeyArray(2)) = False Then
                                    Exit Function
                                End If
                            Else
                                '拡張子をUPDATE
                                xSql = "update WM_FDB商品情報_品質詳細 set "
                                xSql = xSql & xColNm & "_拡張子='" & Right(xFileNm, 3) & "' "
                                xSql = xSql & "where " & xWhere

                                adoConn.Execute xSql, xCnt

                                If Err <> 0 Then
                                    'エラー
                                    xErrMsg = "画像(" & xFileNm & "）拡張子更新失敗" & Err.Description
                                    Call csPutLog("afImportBinaryData", xErrMsg, "Err_fmp010")
                                    Call asSetMailMsg(xErrMsg)
                                    'apErrorFlg = False

                                   'エラー判定テーブルへ
                                    If afInsErrTable(aplngGyosyaCd, xKeyArray(3), xKeyArray(1), xKeyArray(2)) = False Then
                                        Exit Function
                                    End If
                                Else
                                    xImportCount = xImportCount + 1
                                End If
                            End If
                        Case SQL_DATA_NONE
                             'エラー
                            xErrMsg = "画像(" & xFileNm & "）DATA1.CSVに該当レコードなし"
                            Call csPutLog("afImportBinaryData", xErrMsg, "fmp010")
                            Call asSetMailMsg(xErrMsg)
                            'テーブルに無い商品情報の画像の場合は、エラーとしない
                            'apErrorFlg = False
                        Case Else
                            GoTo ErrProc
                    End Select

                '★画像データ-------------------------------------------
                Case Else

                    xSql = "select 業者CD from WM_FDB画像情報 "
                    xWhere = xWhere & " and 画像区分='" & xKeyArray(0) & "'"
                    xSql = xSql & "where " & xWhere

                    Select Case cDaoSel2Mem(xSql, xTempArray())
                        Case SQL_SUCCESS


                        Case SQL_DATA_NONE
                            'ワークがない場合→マスタからワーク作成
                        '---- upd-sta (Rev 9.12.11) by y.ikematsu ----

                            xSql = "insert into WM_FDB画像情報 ([SESSIONID],[作成日時],[業者CD]" & apCol_GazouM & ") "
                            xSql = xSql & " select '','" & apstrStartTime & "',[業者CD]" & apCol_GazouM
                            xSql = xSql & " from M_FDB画像情報"
                            xSql = xSql & " where 業者CD=" & aplngGyosyaCd
                        '---- upd-end (Rev 9.12.11) by y.ikematsu ----

                            xSql = xSql & "   and メーカープライベートコード='" & xKeyArray(1) & "'"
                            xSql = xSql & "   and 共通商品コード='" & xKeyArray(2) & "'"
                            xSql = xSql & "   and メーカーコード='" & xKeyArray(3) & "'"
                            xSql = xSql & "   and 画像区分='" & xKeyArray(0) & "'"

                            adoConn.Execute xSql, xCnt

                            If Err <> 0 Then
                                'エラー
                                xErrMsg = "画像(" & xFileNm & "）ワーク作成失敗" & Err.Description
                                Call csPutLog("afImportBinaryData", xErrMsg, "Err_fmp010")
                                Call asSetMailMsg(xErrMsg)
                                'apErrorFlg = False

                                'エラー判定テーブルへ
                                If afInsErrTable(aplngGyosyaCd, xKeyArray(3), xKeyArray(1), xKeyArray(2)) = False Then
                                    Exit Function
                                End If
                            End If

                            'マスタがなかった場合、キーにてレコード作成
                            If xCnt = 0 Then
                                xSql = "insert into WM_FDB画像情報 ([SESSIONID],[作成日時],[業者CD],"
                                xSql = xSql & "[メーカープライベートコード],[共通商品コード],[メーカーコード],[画像区分])"
                                xSql = xSql & " values ('','" & apstrStartTime & "'," & aplngGyosyaCd & ",'" & xKeyArray(1) & "',"
                                xSql = xSql & "'" & xKeyArray(2) & "','" & xKeyArray(3) & "','" & xKeyArray(0) & "')"

                                adoConn.Execute xSql, xCnt

                                If Err <> 0 Then
                                    'エラー
                                    xErrMsg = "画像(" & xFileNm & "）ワーク作成失敗" & Err.Description
                                    Call csPutLog("afImportBinaryData", xErrMsg, "Err_fmp010")
                                    Call asSetMailMsg(xErrMsg)
                                    'apErrorFlg = False

                                    'エラー判定テーブルへ
                                    If afInsErrTable(aplngGyosyaCd, xKeyArray(3), xKeyArray(1), xKeyArray(2)) = False Then
                                        Exit Function
                                    End If
                                End If
                            End If

                        Case Else
                            GoTo ErrProc
                    End Select

                    'ワークにとりこみ
                    If cfCreateBinaryDBFromFile(apstrAllFileNm(xIdx), "WM_FDB画像情報", "画像ファイル", xWhere) = False Then
                        'エラー
                        xErrMsg = "画像(" & xFileNm & "）ﾊﾞｲﾅﾘ取込失敗" & dbErrDescription
                        Call csPutLog("afImportBinaryData", xErrMsg, "Err_fmp010")
                        Call asSetMailMsg(xErrMsg)
                        'apErrorFlg = False

                        'エラー判定テーブルへ
                        If afInsErrTable(aplngGyosyaCd, xKeyArray(3), xKeyArray(1), xKeyArray(2)) = False Then
                            Exit Function
                        End If
                    Else
                        '拡張子をUPDATE
                        xSql = "update WM_FDB画像情報 set "
                        xSql = xSql & "拡張子='" & Right(xFileNm, 3) & "' "
                        xSql = xSql & "where " & xWhere

                        adoConn.Execute xSql, xCnt

                        If Err <> 0 Then
                            'エラー
                            xErrMsg = "画像(" & xFileNm & "）拡張子更新失敗" & Err.Description
                            Call csPutLog("afImportBinaryData", xErrMsg, "Err_fmp010")
                            Call asSetMailMsg(xErrMsg)
                            'apErrorFlg = False

                           'エラー判定テーブルへ
                            If afInsErrTable(aplngGyosyaCd, xKeyArray(3), xKeyArray(1), xKeyArray(2)) = False Then
                                Exit Function
                            End If
                        Else
                            xImportCount = xImportCount + 1
                        End If
                    End If

                End Select
            End If
        End If
    Next
    Dim xMsg As String
    'ログ・メール用メッセージ設定
    xMsg = "画像・添付ファイルデータ ワーク取込" & xImportCount & "件"


    '画像NULLで上書きを防ぐため、マスタに登録されている画像ファイルでワークを上書き

'---- upd-sta (Rev 9.12.11) by y.ikematsu ----

    xTblName = "M_FDB画像情報"

    xSql = "update WM_FDB画像情報 set"
    xSql = xSql & " 画像ファイル = " & xTblName & ".画像ファイル"
    xSql = xSql & ",拡張子=" & xTblName & ".拡張子"
    xSql = xSql & " From " & xTblName
    xSql = xSql & " Where WM_FDB画像情報.業者CD = " & xTblName & ".業者CD"
    xSql = xSql & "   and WM_FDB画像情報.メーカープライベートコード=" & xTblName & ".メーカープライベートコード"
    xSql = xSql & "   and WM_FDB画像情報.共通商品コード=" & xTblName & ".共通商品コード"
    xSql = xSql & "   and WM_FDB画像情報.メーカーコード=" & xTblName & ".メーカーコード"
    xSql = xSql & "   and WM_FDB画像情報.画像区分=" & xTblName & ".画像区分"
    xSql = xSql & "   and WM_FDB画像情報.SESSIONID=''"
    xSql = xSql & "   and WM_FDB画像情報.作成日時='" & apstrStartTime & "'"
    xSql = xSql & "   and isnull(WM_FDB画像情報.拡張子,'') =''"
    xSql = xSql & "   and isnull(" & xTblName & ".拡張子,'') <>''"
'---- upd-end (Rev 9.12.11) by y.ikematsu ----

    adoConn.Execute xSql, xCnt

    If Err <> 0 Then
        'エラー
        xErrMsg = "画像更新失敗" & Err.Description
        Call csPutLog("afImportBinaryData", xErrMsg, "Err_fmp010")
        Call asSetMailMsg(xErrMsg)
        'apErrorFlg = False
        Exit Function
    End If

'---- upd-sta (Rev 9.12.11) by y.ikematsu ----

    xTblName = "M_FDB商品情報_品質詳細"

    xSql = "update WM_FDB商品情報_品質詳細 set"
    xSql = xSql & " 品質規格と管理基準 = " & xTblName & ".品質規格と管理基準"
    xSql = xSql & ",品質規格と管理基準_拡張子=" & xTblName & ".品質規格と管理基準_拡張子"
    xSql = xSql & " From " & xTblName
    xSql = xSql & " Where WM_FDB商品情報_品質詳細.業者CD = " & xTblName & ".業者CD"
    xSql = xSql & "   and WM_FDB商品情報_品質詳細.メーカープライベートコード=" & xTblName & ".メーカープライベートコード"
    xSql = xSql & "   and WM_FDB商品情報_品質詳細.共通商品コード=" & xTblName & ".共通商品コード"
    xSql = xSql & "   and WM_FDB商品情報_品質詳細.メーカーコード=" & xTblName & ".メーカーコード"
    xSql = xSql & "   and WM_FDB商品情報_品質詳細.SESSIONID=''"
    xSql = xSql & "   and WM_FDB商品情報_品質詳細.作成日時='" & apstrStartTime & "'"
    xSql = xSql & "   and isnull(WM_FDB商品情報_品質詳細.品質規格と管理基準_拡張子,'') =''"
    xSql = xSql & "   and isnull(" & xTblName & ".品質規格と管理基準_拡張子,'') <>''"
'---- upd-end (Rev 9.12.11) by y.ikematsu ----

    adoConn.Execute xSql, xCnt

    If Err <> 0 Then
        'エラー
        xErrMsg = "画像更新失敗" & Err.Description
        Call csPutLog("afImportBinaryData", xErrMsg, "Err_fmp010")
        Call asSetMailMsg(xErrMsg)
        'apErrorFlg = False
        Exit Function
    End If

'---- upd-sta (Rev 9.12.11) by y.ikematsu ----

    xTblName = "M_FDB商品情報_品質詳細"

    xSql = "update WM_FDB商品情報_品質詳細 set"
    xSql = xSql & " 製造工程図 = " & xTblName & ".製造工程図"
    xSql = xSql & ",製造工程図_拡張子=" & xTblName & ".製造工程図_拡張子"
    xSql = xSql & " From " & xTblName
    xSql = xSql & " Where WM_FDB商品情報_品質詳細.業者CD = " & xTblName & ".業者CD"
    xSql = xSql & "   and WM_FDB商品情報_品質詳細.メーカープライベートコード=" & xTblName & ".メーカープライベートコード"
    xSql = xSql & "   and WM_FDB商品情報_品質詳細.共通商品コード=" & xTblName & ".共通商品コード"
    xSql = xSql & "   and WM_FDB商品情報_品質詳細.メーカーコード=" & xTblName & ".メーカーコード"
    xSql = xSql & "   and WM_FDB商品情報_品質詳細.SESSIONID=''"
    xSql = xSql & "   and WM_FDB商品情報_品質詳細.作成日時='" & apstrStartTime & "'"
    xSql = xSql & "   and isnull(WM_FDB商品情報_品質詳細.製造工程図_拡張子,'') = ''"
    xSql = xSql & "   and isnull(" & xTblName & ".製造工程図_拡張子,'') <>''"
'---- upd-end (Rev 9.12.11) by y.ikematsu ----
    adoConn.Execute xSql, xCnt

    'DATA4.csvにデータがない場合の対策
    xSql = "update WM_FDB画像情報 set"
    xSql = xSql & " メーカーコード区分 = WM_FDB商品情報_商品基本他.メーカーコード区分"
    xSql = xSql & " From WM_FDB商品情報_商品基本他"
    xSql = xSql & " Where WM_FDB画像情報.業者CD = WM_FDB商品情報_商品基本他.業者CD"
    xSql = xSql & "   and WM_FDB画像情報.メーカープライベートコード=WM_FDB商品情報_商品基本他.メーカープライベートコード"
    xSql = xSql & "   and WM_FDB画像情報.共通商品コード=WM_FDB商品情報_商品基本他.共通商品コード"
    xSql = xSql & "   and WM_FDB画像情報.メーカーコード=WM_FDB商品情報_商品基本他.メーカーコード"
    xSql = xSql & "   and WM_FDB画像情報.SESSIONID=''"
    xSql = xSql & "   and WM_FDB画像情報.作成日時='" & apstrStartTime & "'"
    xSql = xSql & "   and WM_FDB画像情報.メーカーコード区分 is Null"
    adoConn.Execute xSql, xCnt

    If Err <> 0 Then
        'エラー
        xErrMsg = "画像更新失敗" & Err.Description
        Call csPutLog("afImportBinaryData", xErrMsg, "Err_fmp010")
        Call asSetMailMsg(xErrMsg)
        'apErrorFlg = False
        Exit Function
    End If

    Call asSetMailMsg(xMsg)
    Call csPutLog("afImportBinaryData", xMsg, "fmp010", apLogFlg)

    afImportBinaryData = True
    Exit Function

ErrProc:
    If dbErrDescription = "" Then dbErrDescription = Err.Description
    Call csPutLog("afImportBinaryData", dbErrDescription & "【SQL】" & xSql, "Err_fmp010")
    Call asSetMailMsg(CStr(dbErrDescription))
    'apErrorFlg = False
End Function


Private Function afInsErrTable(ByVal vGyosyaCd As String, ByVal vMakerCd As String, ByVal vMakerPrivateCd As String, ByVal vJanCd As String) As Boolean
'************************************************************************
'*  関数名    : afInsErrTable()
'*  機能概要  : WM_FDB取込ｴﾗｰに登録
'*  引数      : vGyosyaCd       業者CD
'*            : vMakerCd        メーカーコード
'*            : vMakerPrivateCd メーカープライベートコード
'*            : vJanCd          共通商品コード
'*  戻り値    : True:正常 False:異常
'*  更新履歴  : 2008/11/06 新規作成  by 大庭
'************************************************************************
Dim xSql As String
Dim xTempArray() As String

On Error GoTo ErrProc

afInsErrTable = False

    '存在ﾁｪｯｸ
    xSql = "SELECT * from WM_FDB取込ｴﾗｰ "
    xSql = xSql & "where SESSIONID=''"
    xSql = xSql & "  and 作成日時='" & apstrStartTime & "'"
    xSql = xSql & "  and 業者CD=" & vGyosyaCd
    xSql = xSql & "  and メーカーコード='" & vMakerCd & "'"
    xSql = xSql & "  and メーカープライベートコード='" & vMakerPrivateCd & "'"
    xSql = xSql & "  and 共通商品コード='" & vJanCd & "'"

    Select Case cDaoSel2Mem(xSql, xTempArray())
        Case SQL_SUCCESS
        Case SQL_DATA_NONE
            'INSERT
            xSql = "insert into WM_FDB取込ｴﾗｰ ("
            xSql = xSql & "SESSIONID,作成日時,業者CD,メーカーコード,メーカープライベートコード,共通商品コード"
            xSql = xSql & ") values ("
            xSql = xSql & "'','" & apstrStartTime & "'," & vGyosyaCd & ",'" & vMakerCd & "',"
            xSql = xSql & "'" & vMakerPrivateCd & "','" & vJanCd & "')"

            adoConn.Execute xSql

        Case Else
            GoTo ErrProc
    End Select

    'ｴﾗ-ﾌﾗｸﾞON
    apTorikomiErrFlg = 1

afInsErrTable = True

Exit Function

'===== 異常処理 =====
ErrProc:
    If dbErrDescription = "" Then dbErrDescription = Err.Description
    Call csPutLog("afInsErrTable", dbErrDescription & "【SQL】" & xSql, "Err_fmp010")
    Call asSetMailMsg(CStr(dbErrDescription))
    'apErrorFlg = False

End Function


Private Function afDeleteWork() As Boolean
'************************************************************************
'*  関数名    : afDeleteWork()
'*  機能概要  : ワークを削除
'*  引数      : なし
'*  戻り値    : True:正常 False:異常
'*  更新履歴  : 2008/11/06 新規作成  by 大庭
'*            : 2010/06/29 品質詳細2追加  by 樋野
'*            : Rev12.2.6 不要テーブル(M_FDB画像情報2,M_履歴_FDB画像情報2)削除対応 by 田坂
'*            : Rev19.9.10 No.19_021  FDB連携正常化に伴う改修(s-998) by 小川
'************************************************************************
    Dim xSql As String
    Dim xIdx As Integer
    Dim xMsg As String
    
On Error Resume Next

    afDeleteWork = False
    
    '商品情報取込の場合
    If apHikisu = CON_SYOUHIN_CAPTURE Then
        ReDim xMasterArray(12)
        xMasterArray(0) = "M_FDB商品情報_商品基本他"
        xMasterArray(1) = "M_FDB商品情報_価格他"
        xMasterArray(2) = "M_FDB商品情報_品質一般"
        xMasterArray(3) = "M_FDB商品情報_ｱﾚﾙｹﾞﾝ他"
        xMasterArray(4) = "M_FDB商品情報_計算用栄養成分"
        xMasterArray(5) = "M_FDB商品情報_表示用栄養成分"
        xMasterArray(6) = "M_FDB商品情報_表示1"
        xMasterArray(7) = "M_FDB商品情報_表示2"
        xMasterArray(8) = "M_FDB商品情報_品質詳細"
        xMasterArray(9) = "M_FDB商品情報_品質詳細2"
        xMasterArray(10) = "M_FDBITF情報"
        xMasterArray(11) = "M_FDB内訳情報"
        xMasterArray(12) = "M_FDB画像情報"
    '公開情報取込(仕入)かつ、FDB連携データの場合
    ElseIf apHikisu = CON_KOUKAI_CAPTURE And apIntKigyoKbn = 2 And aplngGyosyaCd = 0 Then
        ReDim xMasterArray(1)
        xMasterArray(0) = "M_FDB商品情報_商品基本他"
        xMasterArray(1) = "M_FDBﾒｰｶｰ登録商品_IN"
    '公開情報取込(企業)かつ、FDB連携データの場合
    ElseIf apHikisu = CON_KOUKAI_CAPTURE And apIntKigyoKbn = 3 And aplngGyosyaCd = 0 Then
        ReDim xMasterArray(2)
        xMasterArray(0) = "M_FDB商品情報_商品基本他"
        xMasterArray(1) = "M_FDBﾒｰｶｰ登録商品_IN"
        xMasterArray(2) = "M_FDB公開商品設定"
    '公開情報取込(仕入先)かつ、FDB未連携データの場合
    ElseIf apHikisu = CON_KOUKAI_CAPTURE And apIntKigyoKbn = 2 And aplngGyosyaCd <> 0 Then
        ReDim xMasterArray(14)
        xMasterArray(0) = "M_FDB商品情報_商品基本他"
        xMasterArray(1) = "M_FDB商品情報_価格他"
        xMasterArray(2) = "M_FDB商品情報_品質一般"
        xMasterArray(3) = "M_FDB商品情報_ｱﾚﾙｹﾞﾝ他"
        xMasterArray(4) = "M_FDB商品情報_計算用栄養成分"
        xMasterArray(5) = "M_FDB商品情報_表示用栄養成分"
        xMasterArray(6) = "M_FDB商品情報_表示1"
        xMasterArray(7) = "M_FDB商品情報_表示2"
        xMasterArray(8) = "M_FDB商品情報_品質詳細"
        xMasterArray(9) = "M_FDB商品情報_品質詳細2"
        xMasterArray(10) = "M_FDBITF情報"
        xMasterArray(11) = "M_FDB内訳情報"
        xMasterArray(12) = "M_FDB画像情報"
        xMasterArray(13) = "M_FDBﾒｰｶｰ登録商品_IN"
        xMasterArray(14) = "M_FDB公開商品設定"
    End If
    
    For xIdx = 0 To UBound(xMasterArray)
        xSql = "delete from W" & xMasterArray(xIdx)
        xSql = xSql & " where SESSIONID='' and 作成日時='" & apstrStartTime & "'"
        'SQL実行
        adoConn.Execute xSql
        If Err <> 0 Then
            xMsg = CStr(Err.Description)
            Call asSetMailMsg(xMsg)
            Call csPutLog("afDeleteWork", xMsg & "【SQL】" & xSql, "Err_fmp010")
            Exit Function
        End If
    Next

    '正常終了
    afDeleteWork = True
    
End Function

Private Function afWorkToMaster() As Boolean
'************************************************************************
'*  関数名    : afWorkToMaster()
'*  機能概要  : ワークから本テーブルへ登録
'*  引数      : なし
'*  戻り値    : True:正常 False:異常
'*  更新履歴  : 2008/11/06 新規作成  by 大庭
'*            : 2009/12/15 Rev9.12.11 Finet複数ﾕｰｻﾞ対応,履歴保持 by 池松
'************************************************************************
    Dim xSql As String
    Dim xKeyArray() As String
    Dim xIdx As Long
    Dim xMsg As String
    Dim xDataExistsFlag As Boolean
    
On Error Resume Next

    afWorkToMaster = False
    
    If Not (apHikisu = CON_KOUKAI_CAPTURE And aplngGyosyaCd = 0) Then
    
        '----------------------------------------------------
        ' 取込対象商品のキー情報を取得
        '   ※エラーのないもののみ
        '----------------------------------------------------
        xSql = ""
        xSql = xSql & "SELECT WM_FDB商品情報_商品基本他.業者CD"
        xSql = xSql & "     , WM_FDB商品情報_商品基本他.メーカーコード"
        xSql = xSql & "     , WM_FDB商品情報_商品基本他.メーカープライベートコード"
        xSql = xSql & "     , WM_FDB商品情報_商品基本他.共通商品コード"
        xSql = xSql & "  FROM WM_FDB商品情報_商品基本他"
        xSql = xSql & "  LEFT JOIN"
        xSql = xSql & "       WM_FDB取込エラー"
        xSql = xSql & "    ON WM_FDB商品情報_商品基本他.SESSIONID                  = WM_FDB取込ｴﾗｰ.SESSIONID"
        xSql = xSql & "   AND WM_FDB商品情報_商品基本他.作成日時                   = WM_FDB取込ｴﾗｰ.作成日時"
        xSql = xSql & "   AND WM_FDB商品情報_商品基本他.業者CD                     = WM_FDB取込ｴﾗｰ.業者CD"
        xSql = xSql & "   AND WM_FDB商品情報_商品基本他.メーカーコード             = WM_FDB取込ｴﾗｰ.メーカーコード"
        xSql = xSql & "   AND WM_FDB商品情報_商品基本他.メーカープライベートコード = WM_FDB取込ｴﾗｰ.メーカープライベートコード"
        xSql = xSql & "   AND WM_FDB商品情報_商品基本他.共通商品コード             = WM_FDB取込ｴﾗｰ.共通商品コード "
        xSql = xSql & " WHERE WM_FDB商品情報_商品基本他.SESSIONID = ''"
        xSql = xSql & "   AND WM_FDB商品情報_商品基本他.作成日時  = '" & apstrStartTime & "'"
        xSql = xSql & "   AND WM_FDB商品情報_商品基本他.業者CD    =  " & aplngGyosyaCd
        xSql = xSql & "   AND WM_FDB取込ｴﾗｰ.業者CD Is Null"
        Select Case cDaoSel2Mem(xSql, xKeyArray())
            Case SQL_SUCCESS
                xDataExistsFlag = True
            Case SQL_DATA_NONE
                xDataExistsFlag = False
            Case Else
                GoTo ErrProc
        End Select
        
        '処理件数の計数用変数を初期化
        aplngImportCount = 0
        
        
        '▼▼▼▼▼ 商品毎のループここから ▼▼▼▼▼
        If xDataExistsFlag = True Then
            For xIdx = 0 To UBound(xKeyArray, 2)
        
                '----- トランザクション -----
                adoConn.BeginTrans
                
                '----------------------------------------------------
                ' 対象商品の実データ登録処理を実行
                '----------------------------------------------------
                If afDeleteInsert(xKeyArray(0, xIdx), xKeyArray(1, xIdx), xKeyArray(2, xIdx), xKeyArray(3, xIdx)) = False Then
                    '----- ロールパック -----
                    adoConn.RollbackTrans
                    Exit Function
                Else
                    '----- コミット -----
                    adoConn.CommitTrans
                End If
        
            Next
        End If
        '▲▲▲▲▲ 商品毎のループここまで ▲▲▲▲▲
    End If
    
    '----------------------------------------------------
    ' 公開情報登録
    '----------------------------------------------------
    If apHikisu = CON_KOUKAI_CAPTURE Then
        If Not (afKokaiInsert()) Then
            Exit Function
        End If
    End If
    
    '----------------------------------------------------
    ' ログ・メール用メッセージ設定
    '----------------------------------------------------
    If Not (apHikisu = CON_KOUKAI_CAPTURE And aplngGyosyaCd = 0) Then
        If aplngErrorCount = 0 Then
            xMsg = "取込成功商品" & aplngImportCount & "件"
        Else
            xMsg = "取込成功商品" & aplngImportCount & "件 エラー" & aplngErrorCount & "件"
        End If
    Else
        If aplngErrorCount = 0 Then
            xMsg = "公開情報設定更新完了"
        Else
            xMsg = "公開情報設定更新エラー"
        End If
    End If
    
    'マスタ未登録の商品がある場合
    If apTorikomiErrMsgFlg = 1 Then
        xMsg = "マスタ未登録商品有"
        apFileNoneFlg = 1
    End If
    
    Call asSetMailMsg(xMsg)
    Call csPutLog("afWorkToMaster", xMsg, "fmp010", apLogFlg)
    
    
    '正常終了
    afWorkToMaster = True
    
    Exit Function
    
ErrProc:
    If dbErrDescription = "" Then dbErrDescription = Err.Description
    Call csPutLog("afWorkToMaster", dbErrDescription, "Err_fmp010")
    Call asSetMailMsg(CStr(dbErrDescription))
    'apErrorFlg = False
End Function


Private Function afKokaiInsert() As Boolean
'************************************************************************
'*  関数名    : afKokaiInsert()
'*  機能概要  : 公開情報をまとめてDELETE-INSERT
'*  引数      : なし
'*  戻り値    : True:正常 False:異常
'*  更新履歴  : 2010/01/08 新規作成  by 山村
'************************************************************************
    Dim xSql As String

On Error GoTo ErrProc:

    afKokaiInsert = False

    If apIntKigyoKbn = 3 Then
        '企業時
        '--- DELETE ---
        Call csPutLog("afKokaiInsert", "公開情報設定-FDB公開情報-DEL", "fmp010", apLogFlg)
        xSql = ""
        xSql = xSql & "DELETE M_FDB公開商品設定"
        xSql = xSql & "  FROM M_FDB公開商品設定"
        xSql = xSql & " INNER JOIN"
        xSql = xSql & "       WM_FDB公開商品設定"
        xSql = xSql & "    ON M_FDB公開商品設定.企業CD                     = WM_FDB公開商品設定.企業CD"
        xSql = xSql & "   AND M_FDB公開商品設定.仕入先CD                   = WM_FDB公開商品設定.仕入先CD"
        xSql = xSql & "   AND M_FDB公開商品設定.業者CD                     = WM_FDB公開商品設定.業者CD"
        xSql = xSql & "   AND M_FDB公開商品設定.メーカーコード             = WM_FDB公開商品設定.メーカーコード"
        xSql = xSql & "   AND M_FDB公開商品設定.メーカープライベートコード = WM_FDB公開商品設定.メーカープライベートコード"
        xSql = xSql & "   AND M_FDB公開商品設定.共通商品コード             = WM_FDB公開商品設定.共通商品コード"
        xSql = xSql & " WHERE WM_FDB公開商品設定.SESSIONID = ''"
        xSql = xSql & "   AND WM_FDB公開商品設定.作成日時  = '" & apstrStartTime & "'"
        'SQL実行
        adoConn.Execute xSql
        '--- INSERT ---
        Call csPutLog("afKokaiInsert", "公開情報設定-FDB公開情報-INS", "fmp010", apLogFlg)
        xSql = ""
        xSql = xSql & "INSERT INTO M_FDB公開商品設定"
        xSql = xSql & "     ( 仕入先CD,企業CD,業者CD,メーカーコード,メーカープライベートコード,共通商品コード,品質非公開ﾌﾗｸﾞ,価格非公開ﾌﾗｸﾞ,ﾕｰｻﾞID,更新日付) "
        xSql = xSql & "SELECT 0       ,企業CD,業者CD,メーカーコード,メーカープライベートコード,共通商品コード,品質非公開ﾌﾗｸﾞ,価格非公開ﾌﾗｸﾞ,ﾕｰｻﾞID,更新日付"
        xSql = xSql & "  FROM WM_FDB公開商品設定"
        xSql = xSql & " WHERE SESSIONID = ''"
        xSql = xSql & "   AND 作成日時  = '" & apstrStartTime & "'"
        'SQL実行
        adoConn.Execute xSql
    End If

    If aplngGyosyaCd = 0 Then
        '--- DELETE ---
        Call csPutLog("afKokaiInsert", "公開情報設定-ﾒｰｶｰ登録商品-DEL", "fmp010", apLogFlg)
        xSql = ""
        xSql = xSql & "DELETE M_FDBﾒｰｶｰ登録商品_IN"
        xSql = xSql & "  FROM M_FDBﾒｰｶｰ登録商品_IN"
        xSql = xSql & " INNER JOIN"
        xSql = xSql & "       WM_FDBﾒｰｶｰ登録商品_IN"
        xSql = xSql & "    ON M_FDBﾒｰｶｰ登録商品_IN.メーカーコード             = WM_FDBﾒｰｶｰ登録商品_IN.メーカーコード"
        xSql = xSql & "   AND M_FDBﾒｰｶｰ登録商品_IN.メーカープライベートコード = WM_FDBﾒｰｶｰ登録商品_IN.メーカープライベートコード"
        xSql = xSql & "   AND M_FDBﾒｰｶｰ登録商品_IN.共通商品コード             = WM_FDBﾒｰｶｰ登録商品_IN.共通商品コード"
        xSql = xSql & "   AND M_FDBﾒｰｶｰ登録商品_IN.指定業者CD                 = WM_FDBﾒｰｶｰ登録商品_IN.指定業者CD"
        xSql = xSql & " WHERE WM_FDBﾒｰｶｰ登録商品_IN.SESSIONID = ''"
        xSql = xSql & "   AND WM_FDBﾒｰｶｰ登録商品_IN.作成日時  = '" & apstrStartTime & "'"
        'SQL実行
        adoConn.Execute xSql
        '--- INSERT ---
        Call csPutLog("afKokaiInsert", "公開情報設定-ﾒｰｶｰ登録商品-INS", "fmp010", apLogFlg)
        xSql = ""
        xSql = xSql & "INSERT INTO M_FDBﾒｰｶｰ登録商品_IN"
        xSql = xSql & "     ( ASPITﾒｰｶｰCD,メーカーコード,メーカープライベートコード,共通商品コード,指定業者CD,非公開ﾌﾗｸﾞ,ﾌｧｲﾈｯﾄﾌﾗｸﾞ,品質非公開ﾌﾗｸﾞ,価格非公開ﾌﾗｸﾞ,ﾕｰｻﾞID,更新日付) "
        xSql = xSql & "SELECT ASPITﾒｰｶｰCD,メーカーコード,メーカープライベートコード,共通商品コード,指定業者CD,非公開ﾌﾗｸﾞ,ﾌｧｲﾈｯﾄﾌﾗｸﾞ,品質非公開ﾌﾗｸﾞ,価格非公開ﾌﾗｸﾞ,ﾕｰｻﾞID,更新日付"
        xSql = xSql & "  FROM WM_FDBﾒｰｶｰ登録商品_IN"
        xSql = xSql & " WHERE SESSIONID = ''"
        xSql = xSql & "   AND 作成日時  = '" & apstrStartTime & "'"
        'SQL実行
        adoConn.Execute xSql
    End If
    
    '正常終了
    afKokaiInsert = True

Exit Function

ErrProc:
    If dbErrDescription = "" Then dbErrDescription = Err.Description
    Call csPutLog("afKokaiInsert", dbErrDescription & "【SQL】" & xSql, "Err_fmp010")
    Call asSetMailMsg(CStr(dbErrDescription))
    'apErrorFlg = False
End Function


Private Function afDeleteInsert(ByVal vGyosyaCd As String, ByVal vMakerCd As String, ByVal vMakerPrivateCd As String, ByVal vJanCd As String) As Boolean
'************************************************************************
'*  関数名    : afDeleteInsert()
'*  機能概要  : 商品のキーごとに各マスタをDELETE－INSERT
'*  引数      : vGyosyaCd       業者CD
'*            : vMakerCd        メーカーコード
'*            : vMakerPrivateCd メーカープライベートコード
'*            : vJanCd          共通商品コード
'*  戻り値    : True:正常 False:異常
'*  更新履歴  : 2008/11/06 新規作成  by 大庭
'*            : 2009/12/15 Rev9.12.11 Finet複数ﾕｰｻﾞ対応,履歴保持 by 池松
'*            : 2010/06/29 Rev10.6.29 品質詳細2追加  by 樋野
'*            : Rev16.6.17 No.16_019 FDB画像履歴データ削除 by 力久
'************************************************************************
    Const COL_TBLNM As Integer = 0
    Const COL_COLUMN As Integer = 1
    Const COL_HISTORYTBLNM As Integer = 2
    Const COL_HISTORYCOLUMN As Integer = 3
    
    Dim xSql As String
    Dim xIdx As Long
    Dim xCnt As Long
    Dim xMasterArray() As String
    Dim CompareResult As Boolean

On Error GoTo ErrProc
    
    afDeleteInsert = False

    Call csPutLog("afDeleteInsert", "登録対象データ(" & vMakerCd & ":" & vMakerPrivateCd & ":" & vJanCd & ")", "fmp010", apLogFlg)
    
    '配列に定数登録
    ReDim xMasterArray(3, 12)
    'テーブル名
    xMasterArray(COL_TBLNM, 0) = "M_FDB商品情報_商品基本他"
    xMasterArray(COL_TBLNM, 1) = "M_FDB商品情報_価格他"
    xMasterArray(COL_TBLNM, 2) = "M_FDB商品情報_品質一般"
    xMasterArray(COL_TBLNM, 3) = "M_FDB商品情報_ｱﾚﾙｹﾞﾝ他"
    xMasterArray(COL_TBLNM, 4) = "M_FDB商品情報_計算用栄養成分"
    xMasterArray(COL_TBLNM, 5) = "M_FDB商品情報_表示用栄養成分"
    xMasterArray(COL_TBLNM, 6) = "M_FDB商品情報_表示1"
    xMasterArray(COL_TBLNM, 7) = "M_FDB商品情報_表示2"
    xMasterArray(COL_TBLNM, 8) = "M_FDB商品情報_品質詳細"
    xMasterArray(COL_TBLNM, 9) = "M_FDB商品情報_品質詳細2"
    xMasterArray(COL_TBLNM, 10) = "M_FDBITF情報"
    xMasterArray(COL_TBLNM, 11) = "M_FDB内訳情報"
    xMasterArray(COL_TBLNM, 12) = "M_FDB画像情報"
    'テーブルのカラム名
    xMasterArray(COL_COLUMN, 0) = apCol_SyouhinKihonM
    xMasterArray(COL_COLUMN, 1) = apCol_SyouhinKakakuM
    xMasterArray(COL_COLUMN, 2) = apCol_SyouhinIppanM
    xMasterArray(COL_COLUMN, 3) = apCol_SyouhinAllergyM
    xMasterArray(COL_COLUMN, 4) = apCol_SyouhinKeisanEiyouM
    xMasterArray(COL_COLUMN, 5) = apCol_SyouhinHyojiEiyouM
    xMasterArray(COL_COLUMN, 6) = apCol_SyouhinHyoji1M
    xMasterArray(COL_COLUMN, 7) = apCol_SyouhinHyoji2M
    xMasterArray(COL_COLUMN, 8) = apCol_SyouhinSyosaiM & ",[製造工程図],[品質規格と管理基準],[製造工程図_拡張子],[品質規格と管理基準_拡張子]"
    xMasterArray(COL_COLUMN, 9) = apCol_SyouhinSyosai2M
    xMasterArray(COL_COLUMN, 10) = apCol_ITFM
    xMasterArray(COL_COLUMN, 11) = apCol_UchiwakeM
    xMasterArray(COL_COLUMN, 12) = apCol_GazouM & ",[画像ファイル],[拡張子]"
    '履歴テーブル名
    xMasterArray(COL_HISTORYTBLNM, 0) = "M_履歴_FDB商品情報_商品基本他"
    xMasterArray(COL_HISTORYTBLNM, 1) = "M_履歴_FDB商品情報_価格他"
    xMasterArray(COL_HISTORYTBLNM, 2) = "M_履歴_FDB商品情報_品質一般"
    xMasterArray(COL_HISTORYTBLNM, 3) = "M_履歴_FDB商品情報_アレルゲン他"
    xMasterArray(COL_HISTORYTBLNM, 4) = "M_履歴_FDB商品情報_計算用栄養成分"
    xMasterArray(COL_HISTORYTBLNM, 5) = "M_履歴_FDB商品情報_表示用栄養成分"
    xMasterArray(COL_HISTORYTBLNM, 6) = "M_履歴_FDB商品情報_表示1"
    xMasterArray(COL_HISTORYTBLNM, 7) = "M_履歴_FDB商品情報_表示2"
    xMasterArray(COL_HISTORYTBLNM, 8) = "M_履歴_FDB商品情報_品質詳細"
    xMasterArray(COL_HISTORYTBLNM, 9) = "M_履歴_FDB商品情報_品質詳細2"
    xMasterArray(COL_HISTORYTBLNM, 10) = "M_履歴_FDBITF情報"
    xMasterArray(COL_HISTORYTBLNM, 11) = "M_履歴_FDB内訳情報"
    xMasterArray(COL_HISTORYTBLNM, 12) = "M_履歴_FDB画像情報"
    '履歴テーブルのカラム名
    xMasterArray(COL_HISTORYCOLUMN, 0) = apCol_SyouhinKihonM
    xMasterArray(COL_HISTORYCOLUMN, 1) = apCol_SyouhinKakakuM
    xMasterArray(COL_HISTORYCOLUMN, 2) = apCol_SyouhinIppanM
    xMasterArray(COL_HISTORYCOLUMN, 3) = apCol_SyouhinAllergyM
    xMasterArray(COL_HISTORYCOLUMN, 4) = apCol_SyouhinKeisanEiyouM
    xMasterArray(COL_HISTORYCOLUMN, 5) = apCol_SyouhinHyojiEiyouM
    xMasterArray(COL_HISTORYCOLUMN, 6) = apCol_SyouhinHyoji1M
    xMasterArray(COL_HISTORYCOLUMN, 7) = apCol_SyouhinHyoji2M
    xMasterArray(COL_HISTORYCOLUMN, 8) = apCol_SyouhinSyosaiM & ",[製造工程図_拡張子],[品質規格と管理基準_拡張子]"
    xMasterArray(COL_HISTORYCOLUMN, 9) = apCol_SyouhinSyosai2M
    xMasterArray(COL_HISTORYCOLUMN, 10) = apCol_ITFM
    xMasterArray(COL_HISTORYCOLUMN, 11) = apCol_UchiwakeM
    xMasterArray(COL_HISTORYCOLUMN, 12) = apCol_GazouM & ",[拡張子]"
    
    
    '-------------------------------------------------------
    ' 実テーブルとワークテーブルのデータを比較して
    ' 相違があったら履歴登録対象とする
    '-------------------------------------------------------
    CompareResult = afCompareItem(vMakerCd, vMakerPrivateCd, vJanCd, vGyosyaCd, xMasterArray)
    If CompareResult = True Then
        '履歴登録対象の場合、登録後に履歴保持数をオーバーする場合は古いデータから削除
        If afCheckRecCount(vMakerCd, vMakerPrivateCd, vJanCd, vGyosyaCd, xMasterArray) = False Then
            Call csPutLog("afDeleteInsert", "履歴データ削除処理失敗", "fmp010", apLogFlg)
            Exit Function
        End If
    End If
    
    
    '-------------------------------------------------------
    ' M_FDBASPIT使用期間が存在する場合は履歴をとってデータ削除
    '   ※このテーブルはASPITからの登録時のみ作成されるテーブルであり
    '     FINETからの取り込みの場合は不要
    '-------------------------------------------------------
    '実テーブル ⇒ 履歴テーブル
    xSql = ""
    xSql = xSql & "INSERT INTO M_履歴_FDBASPIT使用期間 "
    xSql = xSql & "     ( [変更日付],[業者CD],[メーカーコード],[メーカープライベートコード],[共通商品コード] "
    xSql = xSql & "     , [ASPIT使用開始日],[ASPIT使用終了日],[ﾕｰｻﾞID],[更新日付]"
    xSql = xSql & "     ) "
    xSql = xSql & "SELECT '" & apstrStartTime & "'"
    xSql = xSql & "     , [業者CD],[メーカーコード],[メーカープライベートコード],[共通商品コード] "
    xSql = xSql & "     , [ASPIT使用開始日],[ASPIT使用終了日],[ﾕｰｻﾞID],[更新日付]"
    xSql = xSql & "  FROM M_FDBASPIT使用期間 "
    xSql = xSql & " WHERE 業者CD                     =  " & vGyosyaCd
    xSql = xSql & "   AND メーカーコード             = '" & vMakerCd & "'"
    xSql = xSql & "   AND メーカープライベートコード = '" & vMakerPrivateCd & "'"
    xSql = xSql & "   AND 共通商品コード             = '" & vJanCd & "'"
    'SQL実行
    adoConn.Execute xSql, xCnt
    '実テーブル削除
    xSql = ""
    xSql = xSql & "DELETE "
    xSql = xSql & "  FROM M_FDBASPIT使用期間 "
    xSql = xSql & " WHERE 業者CD                     =  " & vGyosyaCd
    xSql = xSql & "   AND メーカーコード             = '" & vMakerCd & "'"
    xSql = xSql & "   AND メーカープライベートコード = '" & vMakerPrivateCd & "'"
    xSql = xSql & "   AND 共通商品コード             = '" & vJanCd & "'"
    'SQL実行
    adoConn.Execute xSql, xCnt
    
    
    '▼▼▼▼▼ テーブル毎処理ここから ▼▼▼▼▼
    For xIdx = 0 To UBound(xMasterArray, 2)

        '実テーブル ⇒ 履歴テーブル ※履歴登録対象の場合のみ
        If CompareResult = True Then
            xSql = ""
            xSql = xSql & "INSERT INTO " & xMasterArray(COL_HISTORYTBLNM, xIdx)
            xSql = xSql & "     ( [変更日付],[業者CD]" & xMasterArray(COL_HISTORYCOLUMN, xIdx) & ",[ﾕｰｻﾞID],[更新日付]) "
            xSql = xSql & "SELECT '" & apstrShoriStartTime & "'"
            If (xIdx = 13) Then
                xSql = xSql & "     " & xMasterArray(COL_HISTORYCOLUMN, xIdx)
            Else
                xSql = xSql & "     , [業者CD]" & xMasterArray(COL_HISTORYCOLUMN, xIdx)
            End If
            xSql = xSql & "     , [ﾕｰｻﾞID], [更新日付] "
            xSql = xSql & "  FROM " & xMasterArray(COL_TBLNM, xIdx) & " duplicationTable "
            xSql = xSql & " WHERE duplicationTable.メーカーコード             = '" & vMakerCd & "'"
            xSql = xSql & "   AND duplicationTable.メーカープライベートコード = '" & vMakerPrivateCd & "'"
            xSql = xSql & "   AND duplicationTable.共通商品コード             = '" & vJanCd & "'"
            xSql = xSql & "   AND duplicationTable.業者CD                     =  " & vGyosyaCd
            'SQL実行
            adoConn.Execute xSql, xCnt
        End If
        
        '実テーブル削除
        xSql = ""
        xSql = xSql & "DELETE "
        xSql = xSql & "  FROM " & xMasterArray(COL_TBLNM, xIdx)
        xSql = xSql & " WHERE 業者CD                     =  " & vGyosyaCd
        xSql = xSql & "   AND メーカーコード             = '" & vMakerCd & "'"
        xSql = xSql & "   AND メーカープライベートコード = '" & vMakerPrivateCd & "'"
        xSql = xSql & "   AND 共通商品コード             = '" & vJanCd & "'"
        'SQL実行
        adoConn.Execute xSql, xCnt

        'ワークテーブル ⇒ 実テーブル
        xSql = ""
        xSql = xSql & "INSERT INTO " & xMasterArray(COL_TBLNM, xIdx)
        xSql = xSql & "     ( [業者CD]" & xMasterArray(COL_COLUMN, xIdx) & ", [ﾕｰｻﾞID], [更新日付]) "
        xSql = xSql & "SELECT [業者CD]" & xMasterArray(COL_COLUMN, xIdx) & ", 'fmp010', '" & apstrShoriStartTime & "'"
        xSql = xSql & "  FROM W" & xMasterArray(COL_TBLNM, xIdx)
        xSql = xSql & " WHERE SESSIONID                  = ''"
        xSql = xSql & "   AND 作成日時                   = '" & apstrStartTime & "'"
        xSql = xSql & "   AND 業者CD                     =  " & vGyosyaCd
        xSql = xSql & "   AND メーカーコード             = '" & vMakerCd & "'"
        xSql = xSql & "   AND メーカープライベートコード = '" & vMakerPrivateCd & "'"
        xSql = xSql & "   AND 共通商品コード             = '" & vJanCd & "'"
        'SQL実行
        adoConn.Execute xSql, xCnt

    Next
    '▲▲▲▲▲ テーブル毎処理ここから ▲▲▲▲▲
    
    '登録成功件数に加算
    aplngImportCount = aplngImportCount + 1
    
    '正常終了
    afDeleteInsert = True

Exit Function

'===== 異常処理 =====
ErrProc:
    Dim xErrMsg As String
    xErrMsg = xMasterArray(COL_TBLNM, xIdx) & "登録失敗:" & Err.Description & "【SQL】" & xSql
    Call csPutLog("afDeleteInsert", xErrMsg, "Err_fmp010")
    Call asSetMailMsg(xErrMsg)
    'apErrorFlg = False
    aplngErrorCount = aplngErrorCount + 1
End Function



Private Function afUpdOpenFlg() As Boolean
'************************************************************************
'*  関数名    : afUpdOpenFlg()
'*  機能概要  : M_FDBﾒｰｶｰ登録商品_IN非公開フラグアップデート
'*  引数      : なし
'*  戻り値    : True:正常 False:異常
'*  更新履歴  : 2008/04/28 新規作成  by tamura
'************************************************************************
Dim xSql As String
Dim xErrMsg As String

On Error Resume Next

    afUpdOpenFlg = False

    Call csPutLog("afUpdOpenFlg", "非公開フラグアップデート", "fmp010", apLogFlg)

    xSql = "update M_FDBﾒｰｶｰ登録商品_IN set"
    xSql = xSql & " 非公開フラグ = 0 "
    xSql = xSql & " Where 非公開フラグ = 1 "
    xSql = xSql & "   and exists "

    '情報公開可能年月日 <= システム日付 のデータ抽出
    xSql = xSql & "         (select * from M_FDB商品情報_商品基本他 "
    xSql = xSql & "         where M_FDB商品情報_商品基本他.情報公開可能年月日 <= '" & Left(apstrStartTime, 10) & "' "
    xSql = xSql & "         and M_FDBﾒｰｶｰ登録商品_IN.ﾒｰｶｰｺｰﾄﾞ = M_FDB商品情報_商品基本他.ﾒｰｶｰｺｰﾄﾞ "
    xSql = xSql & "         and M_FDBﾒｰｶｰ登録商品_IN.ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ = M_FDB商品情報_商品基本他.ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ"
    xSql = xSql & "         and M_FDBﾒｰｶｰ登録商品_IN.共通商品ｺｰﾄﾞ = M_FDB商品情報_商品基本他.共通商品ｺｰﾄﾞ "
    xSql = xSql & "   ) "

    adoConn.Execute xSql

    If Err <> 0 Then
        'エラー
        xErrMsg = "非公開フラグ更新失敗" & Err.Description
        Call csPutLog("afUpdOpenFlg", xErrMsg & "【SQL】" & xSql, "Err_fmp010")
        Call asSetMailMsg(xErrMsg)
        'apErrorFlg = False
        Exit Function
    End If

    afUpdOpenFlg = True
Exit Function

'===== 異常処理 =====
ErrProc:
    If dbErrDescription = "" Then dbErrDescription = Err.Description
    Call csPutLog("afUpdOpenFlg", dbErrDescription & "【SQL】" & xSql, "Err_fmp010")
    Call asSetMailMsg(CStr(dbErrDescription))
    'apErrorFlg = False

End Function


Private Function afMoveToBkup(ByVal vLZHName As String) As Boolean
'************************************************************************
'*  関数名    : Function afMoveToBkup()
'*  機能概要  : LZHファイルをバックアップ+ファイル削除
'*  引数      : vLZHName  処理対象LZHファイル名
'*  戻り値    : True:正常 False:異常
'*  更新履歴  : 2008/11/06 新規作成  by 大庭
'************************************************************************
    Dim xFSO As FileSystemObject
    Dim xFolder As Folder
    Dim xFile As File
    Dim xCabHozonSu As String
    Dim xBkLzhNmArray() As String
    Dim xIdx As Long
    Dim xBlnFlg As Boolean
    Dim xOldestLZH As String
    Dim xKillCnt As Long

    Dim xBkupPath As String
    afMoveToBkup = False

    On Error Resume Next

    Call csPutLog("afMoveToBkup", "バックアップ移動・ファイル削除", "fmp010", apLogFlg)

    xBkupPath = apstrPath & "bkup\"

    'バックアップフォルダ存在チェック
    If Dir(xBkupPath, vbDirectory) = "" Then
        'なければ作成
        If Not cMakeAllDir(xBkupPath) Then
            dbErrDescription = Err.Description
            dbErrDescription = "バックアップフォルダ作成失敗"
            GoTo ErrProc
        End If
        Call csPutLog("afMoveToBkup", "バックアップフォルダ作成", "fmp010", apLogFlg)
    End If

    '処理済みLZHファイルをバックアップフォルダにコピー
    If aplngErrorCount = 0 And apFileNoneFlg = 0 Then
        FileCopy apstrPath & vLZHName, xBkupPath & vLZHName
        
        If Err <> 0 Then
            dbErrDescription = "ファイルコピー失敗：" & apstrPath & vLZHName & " → " & xBkupPath & vLZHName & "：" & Err.Description
            GoTo ErrProc
        End If
    End If
    
    'ﾊﾞｯｸｱｯﾌﾟﾌｫﾙﾀﾞ内の全LZHﾌｧｲﾙ名を配列に保存
    Set xFSO = New FileSystemObject
    Set xFolder = xFSO.GetFolder(xBkupPath)

    xIdx = 0
    For Each xFile In xFolder.Files
        ReDim Preserve xBkLzhNmArray(xIdx)
        xBkLzhNmArray(xIdx) = xFile.Path
        xIdx = xIdx + 1
    Next xFile

    Set xFSO = Nothing
    Set xFolder = Nothing
    Set xFile = Nothing

    'CAB最大保存数取得
    xCabHozonSu = Trim(INIGetSettingString("CABHOZON", "LOCALMASTER", CurDir & "\CONST.INI"))
    If xCabHozonSu = "" Then
        xCabHozonSu = "10"
    End If

    'ﾊﾞｯｸｱｯﾌﾟﾌｫﾙﾀﾞ内のLZHﾌｧｲﾙの数が、ﾌｧｲﾙ保存数を超えている場合
    If xIdx <> 0 Then
        If CInt(xCabHozonSu) <= UBound(xBkLzhNmArray) Then
            '超えている数だけ古いほうから削除
            For xKillCnt = 0 To UBound(xBkLzhNmArray) - CInt(xCabHozonSu)
                Kill (xBkLzhNmArray(xKillCnt))
                'xKillCnt = xKillCnt + 1
            Next xKillCnt
        End If
    End If

    '全ファイルを削除
    If aplngErrorCount = 0 And apFileNoneFlg = 0 Then
        If Dir(apstrPath & vLZHName) <> "" Then
            Kill apstrPath & vLZHName
        End If
        If Err <> 0 Then
            dbErrDescription = "削除失敗：" & apstrPath & vLZHName
            GoTo ErrProc
        End If
    End If
    For xIdx = 0 To UBound(apstrAllFileNm)
        If Dir(apstrAllFileNm(xIdx)) <> "" Then
            Kill apstrAllFileNm(xIdx)
        End If
        If Err <> 0 Then
            dbErrDescription = "削除失敗：" & apstrAllFileNm(xIdx)
            GoTo ErrProc
        End If
    Next


    afMoveToBkup = True

Exit Function

'===== 異常処理 =====
ErrProc:
    If dbErrDescription = "" Then dbErrDescription = Err.Description
    Call csPutLog("afMoveToBkup", dbErrDescription, "Err_fmp010")
    Call asSetMailMsg(CStr(dbErrDescription))
    apErrorFlg = False
End Function


Sub asSetMailMsg(ByRef vMsg As String)
'********************************************************************************
'* 関数名    : asSetMailMsg
'* 機能概要  : Lメール用メッセージを配列にセット
'* 引数      : vMsg  メッセージ
'* 更新履歴  : 2008/11/06 新規作成   by 大庭
'********************************************************************************
Dim xIdx As Long

    xIdx = cGetArrayCount2(agstrMailMsg)
    vMsg = Replace(vMsg, "'", "")

    ReDim Preserve agstrMailMsg(xIdx)
    agstrMailMsg(xIdx) = vMsg

End Sub


Sub asSetLogData()
'************************************************************************
'* 関数名    : asSetLogData()
'* 機能概要  : Lメール用メッセージ作成
'* 引数      : なし
'* 更新履歴  : 2008/11/06 新規作成   by 大庭
'*           : 2010/06/29 企業名""編集 by 樋野
'*           : Rev19.9.10 No.19_021  FDB連携正常化に伴う改修(s-998) by 小川
'************************************************************************
Dim xIdx As Long
Dim xstrMail As String
Dim xMsgCnt As Long

On Error Resume Next

    '担当者ﾒｰﾙｱﾄﾞﾚｽ取得
    Call cDaoGetData("M_ｺﾝﾄﾛｰﾙ", "ASP担当ﾒｰﾙｱﾄﾞﾚｽ", "ID=1", xstrMail)

    xMsgCnt = cGetArrayCount2(agstrMailMsg)

    ReDim Preserve agstrLogData(6, xMsgCnt + 3)
    For xIdx = 0 To UBound(agstrLogData, 2)
        agstrLogData(0, xIdx) = "fmp010"         'ﾌﾟﾛｸﾞﾗﾑID
        agstrLogData(1, xIdx) = xstrMail         'ﾒｰﾙｱﾄﾞﾚｽ
        agstrLogData(2, xIdx) = ""               'ﾌｧｲﾙ名
        agstrLogData(3, xIdx) = xIdx             '行番号
 '      agstrLogData(4, xIdx) = "システム管理者" '企業名（携帯メールに送信されないため）    '100629削除
        agstrLogData(4, xIdx) = ""               '企業名    '100629追加
        agstrLogData(5, xIdx) = ""               '営業所名

        'ﾒｯｾｰｼﾞ
        Select Case xIdx
        Case 0
            '商品情報取込の場合
            If apHikisu = CON_SYOUHIN_CAPTURE Then
                If apErrorFlg = True Then  '正常
                    agstrLogData(6, xIdx) = "～FDB連携データ_商品情報取込処理_結果報告～"
                Else                        'ｴﾗｰ有
                    agstrLogData(6, xIdx) = "～FDB連携データ_商品情報取込処理_異常終了～"
                End If
            ElseIf apHikisu = CON_KOUKAI_CAPTURE And apUnregisteredMailFlg = 0 And apUpdateErrFlg = 0 Then
                '公開情報取込の場合
                If apErrorFlg = True Then  '正常
                    agstrLogData(6, xIdx) = "～FDB連携データ_公開情報取込処理_結果報告～"
                Else                        'ｴﾗｰ有
                    agstrLogData(6, xIdx) = "～FDB連携データ_公開情報取込処理_異常終了～"
                End If
            Else
                'マスタ未登録の商品、もしくは商品情報取込の際に最終取込日が取得出来なかった場合
                If apUnregisteredMailFlg = 1 Or apUpdateErrFlg = 1 Then
                    agstrLogData(6, xIdx) = "～FDB連携データ取込処理_警告終了～"
                End If
            End If
            
        Case 1
            If apErrorFlg = True Then  '正常
                If Not (apUnregisteredMailFlg = 1 Or apUpdateErrFlg = 1) Then
                    agstrLogData(6, xIdx) = "正常終了"
                Else                        'ｴﾗｰ有
                    agstrLogData(6, xIdx) = "データ更新処理で以下のエラーが発生しました"
                End If
            Else                        'ｴﾗｰ有
                agstrLogData(6, xIdx) = "データ更新処理で以下のエラーが発生しました"
            End If
            
        Case xMsgCnt + 2
            agstrLogData(6, xIdx) = "処理開始時間：" & apstrStartTime

        Case xMsgCnt + 3
            agstrLogData(6, xIdx) = "処理終了時間：" & apstrEndTime
            agstrLogData(3, xIdx) = 99999      '行番号
            
        Case Else
            agstrLogData(6, xIdx) = agstrMailMsg(xIdx - 2)
            
        End Select
    Next
End Sub

Public Function afGetArrayCount2(pRecBuf As Variant) As Long
'************************************************************************
'*  関数名    : Public Function afGetArrayCount2() As Long
'*  機能概要  : cDaoSel2Memにおいて、配列(pRecBuf())に格納したい行(2次元目の
'*            : 添字)を求める
'*  引数      : pRecBuf() As String(IN)
'*  戻り値    : 格納開始行(1次元目添字)
'*  備考      : Variant型版
'*  更新履歴  : 2008/12/09 新規作成  by 大庭
'************************************************************************
    '要素数が0の配列はｴﾗｰﾄﾗｯﾌﾟさせる
    On Error GoTo ErrorHandler
    '戻り値 = 配列の2次元目MAX値+1 を設定
    afGetArrayCount2 = UBound(pRecBuf) + 1
    Exit Function

ErrorHandler:
    '配列にﾃﾞｰﾀがひとつも存在しないとき、戻り値 = 0を設定
    afGetArrayCount2 = 0
End Function


Private Function afCompareItem(ByVal vMakerCd As String, _
                               ByVal vMakerPrvCd As String, _
                               ByVal vComItemCd As String, _
                               ByVal vGyosyaCd As String, _
                               ByRef xTblArray() As String) As Boolean
'************************************************************************
'*  関数名    : Public Function afCompareItem As Boolean
'*  機能概要  : マスタデータと、登録する内容を比較し、履歴を取るか判定する
'*  引数      : vMakerCd     : メーカーコード
'*            : vMakerPrvCd  : メーカープライベートコード
'*            : vComItemCd   : 共通商品コード
'*            : vGyosyaCd    : 業者CD
'*  戻り値    : true(成功) or false(失敗)
'*  備考      :
'*  更新履歴  : 2009/12/14 Rev 9.12.14 新規作成  by 池松
'************************************************************************
    Const COL_TBLNM As Integer = 0
    Const COL_COLUMN As Integer = 1
    Const COL_HISTORYTBLNM As Integer = 2
    
    Dim xArrayMst() As String   'マスタのデータ配列
    Dim xArrayWk()  As String   'ワークのデータ配列
    Dim xSql As String
    Dim xTblName As String
    Dim xIdx As Long
    Dim xIdx2 As Long

    '初期化
    afCompareItem = False

    For xIdx = 0 To UBound(xTblArray, 2)

        '企業登録対応
        xTblName = xTblArray(COL_TBLNM, xIdx)
        '1) マスタの内容を取得(マスタより)
        xSql = "SELECT [業者CD]" & xTblArray(COL_COLUMN, xIdx) & " FROM "
        xSql = xSql & xTblName & " "
        xSql = xSql & "WHERE "
        xSql = xSql & "メーカーコード = '" & vMakerCd & "' "
        xSql = xSql & "AND メーカープライベートコード = '" & vMakerPrvCd & "' "
        xSql = xSql & "AND 共通商品コード = '" & vComItemCd & "' "
        If (xIdx = 13) Then
            '(aplngGyosyaCd = 0 時のみメーカー登録の判定を行う)
            'WM_FDBﾒｰｶｰ登録商品_IN時
            xSql = xSql & "AND ASPITﾒｰｶｰCD = 0 "
        Else
            '通常時
            xSql = xSql & "AND 業者CD=" & vGyosyaCd
        End If
        'SQL実行
        Select Case cDaoSel2Mem(xSql, xArrayMst())
            Case SQL_SUCCESS
            Case SQL_DATA_NONE
                '一番最初の登録時、比較は行わず登録処理続行
                Exit Function
            Case Else
                GoTo ErrProc
        End Select


        '2)登録する内容を取得(ワークより)
        xSql = "SELECT [業者CD]" & xTblArray(COL_COLUMN, xIdx)
        xSql = xSql & " FROM W" & xTblArray(COL_TBLNM, xIdx) & " "
        xSql = xSql & "WHERE SESSIONID='' "
        xSql = xSql & "AND 作成日時='" & apstrStartTime & "' "
        xSql = xSql & "AND メーカーコード = '" & vMakerCd & "' "
        xSql = xSql & "AND メーカープライベートコード = '" & vMakerPrvCd & "' "
        xSql = xSql & "AND 共通商品コード = '" & vComItemCd & "' "
        If (xIdx = 13) Then
        '(aplngGyosyaCd = 0 時のみこの処理に入る)
            'WM_FDBﾒｰｶｰ登録商品_IN時
            xSql = xSql & "AND ASPITﾒｰｶｰCD = 0 "
        Else
            '通常時
            xSql = xSql & "AND 業者CD=" & vGyosyaCd
        End If

        'SQL実行
        Select Case cDaoSel2Mem(xSql, xArrayWk())
           Case SQL_SUCCESS
            Case SQL_DATA_NONE
                dbErrDescription = "登録データがありません"
                GoTo ErrProc
            Case Else
                GoTo ErrProc
        End Select

        '1) と 2)のデータを1件ずつ比較。
        For xIdx2 = 0 To UBound(xArrayMst)
            '相違があった時点でループを抜ける。 -> 返り値true(履歴INSERT有)
            '最後まで相違がなければ、返り値fales(履歴INSERT無)
            If xArrayMst(xIdx2, 0) <> xArrayWk(xIdx2, 0) Then
                afCompareItem = True
                Exit Function
            End If
        Next
    Next

Exit Function

'===== 異常処理 =====
ErrProc:
    If dbErrDescription = "" Then dbErrDescription = Err.Description
    Call csPutLog("afCompareItem", dbErrDescription & "【SQL】" & xSql, "Err_fmp010")
    Call asSetMailMsg(CStr(dbErrDescription))
    'apErrorFlg = False
End Function


Private Function afCheckRecCount(ByVal vMakerCd As String, _
                                 ByVal vMakerPrvCd As String, _
                                 ByVal vComItemCd As String, _
                                 ByVal vGyosyaCd As String, _
                                 ByRef xTblArray() As String) As Boolean
'************************************************************************
'*  関数名    : Public Function afCheckRecCount() As Boolean
'*  機能概要  : 履歴保持最大件数をDBより取得し、不要履歴を削除する
'*  引数      : vMakerCd       : メーカーコード
'*            : vMakerPrvCd    : メーカープライベートコード
'*            : vComItemCd     : 共通商品コード
'*            : vGyosyaCd      : 業者CD
'*            : vMastaTblArray : テーブル配列
'*  戻り値    : true(成功) or false(失敗)
'*  備考      :
'*  更新履歴  : 2009/12/14 Rev 9.12.14 新規作成  by 池松
'************************************************************************
    Dim xSql As String
    Dim xArrayData() As String
    Dim xDataCnt As Long
    Dim xMaxCnt As Long
    Dim xWhereDate As String
    Dim xIdx As Integer
    
    Const COL_HISTORYTBLNM As Integer = 2

    '初期値設定
    afCheckRecCount = False

    'DBより、履歴取得最大数を取得する
    xSql = "SELECT 履歴件数 FROM M_FDBコントロール WHERE Rec_key = 1"
    Select Case cDaoSel2Mem(xSql, xArrayData())
        Case SQL_SUCCESS
            xMaxCnt = xArrayData(0, 0)
        Case SQL_DATA_NONE
            Exit Function
        Case Else
            GoTo ErrProc
    End Select

    '現在の履歴件数をチェック(M_商品情報基本でチェックを行う)
    xSql = ""
    xSql = xSql & "SELECT 変更日付"
    xSql = xSql & "  FROM M_履歴_FDB商品情報_商品基本他"
    xSql = xSql & " WHERE メーカーコード             = '" & vMakerCd & "'"
    xSql = xSql & "   AND メーカープライベートコード = '" & vMakerPrvCd & "'"
    xSql = xSql & "   AND 共通商品コード             = '" & vComItemCd & "'"
    xSql = xSql & "   AND 業者CD                     =  " & vGyosyaCd
    xSql = xSql & " ORDER BY 変更日付"
    Select Case cDaoSel2Mem(xSql, xArrayData())
        Case SQL_SUCCESS
            xDataCnt = UBound(xArrayData, 2) + 1
        Case SQL_DATA_NONE
            xDataCnt = 0
        Case Else
            GoTo ErrProc
    End Select

    '件数チェック -> 超えていたらその分をDELETE
    If xMaxCnt - 1 < xDataCnt Then
        
        '削除時の検索条件(日付)を作成
        For xIdx = 0 To xDataCnt - xMaxCnt
            If xIdx = 0 Then
                xWhereDate = "'" & xArrayData(0, xIdx) & "' "
            Else
                xWhereDate = xWhereDate & "OR 変更日付 = '" & xArrayData(0, xIdx) & "' "
            End If
        Next
        
        '削除処理 - 商品情報基本はじめ、全てのTblをループしながら削除する
        For xIdx = 0 To UBound(xTblArray, 2)
            xSql = ""
            xSql = xSql & "DELETE "
            xSql = xSql & "  FROM " & xTblArray(COL_HISTORYTBLNM, xIdx)
            xSql = xSql & " WHERE メーカーコード             = '" & vMakerCd & "'"
            xSql = xSql & "   AND メーカープライベートコード = '" & vMakerPrvCd & "'"
            xSql = xSql & "   AND 共通商品コード             = '" & vComItemCd & "'"
            If (xIdx <> 12) Then
                xSql = xSql & "   AND 業者CD = " & vGyosyaCd
            End If
            xSql = xSql & "   AND (変更日付 =" & xWhereDate & ")"
            'SQL実行
            adoConn.Execute xSql
            If Err <> 0 Then
                dbErrDescription = "過去履歴削除処理失敗（W" & xTblArray(COL_HISTORYTBLNM, xIdx) & "）" & Err.Description
                GoTo ErrProc
            End If
        Next
        
    End If

    '戻り値設定
    afCheckRecCount = True

Exit Function

'===== 異常処理 =====
ErrProc:
    If dbErrDescription = "" Then dbErrDescription = Err.Description
    Call csPutLog("afCheckRecCount", dbErrDescription & "【SQL】" & xSql, "Err_fmp010")
    Call asSetMailMsg(CStr(dbErrDescription))

End Function

Private Function afUpdHantei(ByVal vGyosyaCd As Long, ByVal vHinshitu As Integer, ByVal vKakaku As Integer, ByRef vMasterArray() As String) As Boolean
'************************************************************************
'*  関数名    : Function afUpdHantei() As Boolean
'*  機能概要  : M_FDB商品情報_商品基本他より更新データか判断
'*  引数      : vGyosyaCd    業者CD
'*            : vMasterArray 取得データ格納配列
'*            : vHinshitu 品質公開時:0
'*            : vKakaku   価格公開時:0
'*  戻り値    : なし
'*  備考      :
'*  更新履歴  : 2010/01/07 Rev 9.12.14 新規作成  by 山村
'*            : Rev19.9.10 No.19_021  FDB連携正常化に伴う改修(s-998) by 小川
'************************************************************************

Dim xSql As String
Dim xTempArray() As String
Dim xIdx As Integer

On Error GoTo ErrProc

    afUpdHantei = False
    
    '強制更新フラグが1の場合、強制更新
    If apSyouhinKyouseiUpdFlg = 1 Then
        afUpdHantei = True
        Exit Function
    End If
    
    xSql = "SELECT 最新変更日付 FROM M_FDB商品情報_商品基本他 "
    xSql = xSql & "WHERE "
    xSql = xSql & "メーカーコード = '" & vMasterArray(1) & "' "
    xSql = xSql & "AND メーカープライベートコード = '" & vMasterArray(2) & "' "
    xSql = xSql & "AND 共通商品コード = '" & vMasterArray(3) & "' "
    xSql = xSql & "AND 業者CD =" & vGyosyaCd & " "
    Select Case cDaoSel2Mem(xSql, xTempArray())
        Case SQL_SUCCESS
            '商品登録処理の場合
            If apHikisu = CON_SYOUHIN_CAPTURE Or (apHikisu = CON_KOUKAI_CAPTURE And aplngGyosyaCd <> 0) Then
                If vMasterArray(69) > Format(xTempArray(0, 0), "yyyymmdd") Then
                    afUpdHantei = True
                Else
                    Call csPutLog("afUpdHantei", "最新変更日付：CSV≦ﾏｽﾀ：KEY=" & vMasterArray(1) & "." & vMasterArray(2) & "." & vMasterArray(3) & "【ﾏｽﾀ:" & Format(xTempArray(0, 0), "yyyymmdd") & " CSV:" & vMasterArray(69) & "】", "fmp010", apLogFlg)
                End If
            Else
                afUpdHantei = True
            End If
        Case SQL_DATA_NONE
                '商品登録処理の場合
                If Not (apHikisu = CON_KOUKAI_CAPTURE And aplngGyosyaCd = 0) Then
                    afUpdHantei = True
                Else
                    '公開情報設定のみの場合
                    afUpdHantei = True
                    apTorikomiErrFlg = 1
                    apTorikomiErrMsgFlg = 1
                    apUnregisteredMailFlg = 1
                    Call csPutLog("afUpdHantei", "マスタ未登録商品有:KEY=(メーカーコード:" & vMasterArray(1) & ",メーカープライベートコード:" & vMasterArray(2) & ",共通商品コード:" & vMasterArray(3) & ")", "fmp010", apLogFlg)
                End If
        Case Else
            GoTo ErrProc
    End Select
    
Exit Function

'===== 異常処理 =====
ErrProc:
    If dbErrDescription = "" Then dbErrDescription = Err.Description
    Call csPutLog("afUpdHantei", dbErrDescription & "【SQL】" & xSql, "Err_fmp010")
    Call asSetMailMsg(CStr(dbErrDescription))
 
End Function

Private Function afUpdKokaiHantei(ByRef vMasterArray() As String, ByRef rHinshitu As Integer, ByRef rKakaku As Integer) As Boolean
'************************************************************************
'*  関数名    : Function afUpdKokaiHantei() As Boolean
'*  機能概要  : 価格情報、品質情報の公開判定
'*  引数      : vMasterArray 取得データ格納配列
'*  戻り値    : rHinshitu 品質公開時:0
'*            : rKakaku   価格公開時:0
'*  備考      :
'*  更新履歴  : 2010/01/07 Rev 9.12.14 新規作成  by 山村
'************************************************************************
Dim xIdx As Integer

On Error GoTo ErrProc

    afUpdKokaiHantei = False

    '価格公開ﾁｪｯｸ
    rKakaku = 1
    For xIdx = 0 To UBound(apKakakuCtlM, 2)
        If vMasterArray(CInt(apKakakuCtlM(0, xIdx)) - 1) <> "" Then
            rKakaku = 0
            Exit For
        End If
    Next

    '品質公開ﾁｪｯｸ
    rHinshitu = 1
    For xIdx = 0 To UBound(apHinshitsuCtlM, 2)
        If vMasterArray(CInt(apHinshitsuCtlM(0, xIdx)) - 1) <> "" Then
            rHinshitu = 0
            Exit For
        End If
    Next
    If Dir(apFDBPath & vMasterArray(1) & "^" & vMasterArray(3) & "^" & vMasterArray(2) & "^" & "*G09*") <> "" Then
        rHinshitu = 0
    End If
    If Dir(apFDBPath & vMasterArray(1) & "^" & vMasterArray(3) & "^" & vMasterArray(2) & "^" & "*G10*") <> "" Then
        rHinshitu = 0
    End If

    afUpdKokaiHantei = True

Exit Function

'===== 異常処理 =====
ErrProc:
    If dbErrDescription = "" Then dbErrDescription = Err.Description
    Call csPutLog("afUpdKokaiHantei", dbErrDescription, "Err_fmp010")
    Call asSetMailMsg(CStr(dbErrDescription))

End Function



Private Function afDeleteData() As Boolean
'************************************************************************
'*  関数名    : afDeleteData()
'*  機能概要  : 不要データ(削除日付が設定されているデータ)を削除
'*  引数      : なし
'*  戻り値    : True:正常 False:異常
'*  更新履歴  : 2010/02/14 新規作成  by 山村
'*            : 2010/06/29 品質詳細2追加  by 樋野
'************************************************************************
Dim xSql As String
Dim xMasterArray(16)
Dim xIdx As Integer
Dim xDeleteData() As String
Dim xItemIdx As Integer

On Error GoTo ErrProc:

    afDeleteData = False

    Call csPutLog("afDeleteData", "削除対象ﾃﾞｰﾀ抽出", "fmp010", apLogFlg)

    xSql = "SELECT 業者CD,メーカーコード,メーカープライベートコード,共通商品コード"
    xSql = xSql & " FROM M_FDB商品情報_商品基本他"
    xSql = xSql & " WHERE 削除日付<'" & Format(apstrStartTime, "yyyy/mm/dd") & "'"
    xSql = xSql & " AND IsNull(削除日付,'')<>''"

    Select Case cDaoSel2Mem(xSql, xDeleteData())
    Case SQL_SUCCESS
        xMasterArray(0) = "M_FDB商品情報_商品基本他"
        xMasterArray(1) = "M_FDB商品情報_価格他"
        xMasterArray(2) = "M_FDB商品情報_品質一般"
        xMasterArray(3) = "M_FDB商品情報_ｱﾚﾙｹﾞﾝ他"
        xMasterArray(4) = "M_FDB商品情報_計算用栄養成分"
        xMasterArray(5) = "M_FDB商品情報_表示用栄養成分"
        xMasterArray(6) = "M_FDB商品情報_表示1"
        xMasterArray(7) = "M_FDB商品情報_表示2"
        xMasterArray(8) = "M_FDB商品情報_品質詳細"
        xMasterArray(9) = "M_FDB商品情報_品質詳細2"         '100629追加
        xMasterArray(10) = "M_FDBITF情報"
        xMasterArray(11) = "M_FDB内訳情報"
        xMasterArray(12) = "M_FDB画像情報"
        xMasterArray(13) = "M_FDBﾒｰｶｰ登録商品_IN"
        xMasterArray(14) = "M_FDB公開商品設定"
        xMasterArray(15) = "M_FDBASPIT使用期間"
        xMasterArray(16) = "M_FDB商品関連"

        Call csPutLog("afDeleteData", "削除対象件数:" & UBound(xDeleteData, 2) + 1 & "件", "fmp010", apLogFlg)

        For xItemIdx = 0 To UBound(xDeleteData, 2)

            adoConn.BeginTrans

            Call csPutLog("afDeleteData", "削除対象ﾃﾞｰﾀ:[業者CD]" & xDeleteData(0, xItemIdx) & " [ﾒｰｶｰｺｰﾄﾞ]" & xDeleteData(1, xItemIdx) & " [ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ]" & xDeleteData(2, xItemIdx) & " [共通商品ｺｰﾄﾞ]" & xDeleteData(3, xItemIdx), "fmp010", apLogFlg)
            For xIdx = 0 To UBound(xMasterArray)

                If xIdx <> 16 Then
                '関連付けは履歴なし
                    If xIdx = 13 Then
                        xSql = "INSERT INTO M_履歴_FDBﾒｰｶｰ登録商品"
                    Else
                        xSql = "INSERT INTO M_履歴" & Mid(xMasterArray(xIdx), 2)
                    End If
                    'Rev 10.8.10 削除ﾃﾞｰﾀInsert時は変更日付＋1sとする by doi
                    'xSql = xSql & " SELECT '" & apstrStartTime & "',* FROM " & xMasterArray(xIdx)
                    xSql = xSql & " SELECT '" & DateAdd("s", 1, apstrStartTime) & "',* FROM " & xMasterArray(xIdx)
                    xSql = xSql & " where メーカーコード='" & xDeleteData(1, xItemIdx) & "'"
                    xSql = xSql & " and メーカープライベートコード='" & xDeleteData(2, xItemIdx) & "'"
                    xSql = xSql & " and 共通商品コード='" & xDeleteData(3, xItemIdx) & "'"
                    If xIdx = 13 Then
                        xSql = xSql & " and ASPITﾒｰｶｰCD=0"
                    Else
                        xSql = xSql & " and 業者CD=" & xDeleteData(0, xItemIdx)
                    End If
                    adoConn.Execute xSql

                End If

                xSql = "delete from " & xMasterArray(xIdx)
                xSql = xSql & " where メーカーコード='" & xDeleteData(1, xItemIdx) & "'"
                xSql = xSql & " and メーカープライベートコード='" & xDeleteData(2, xItemIdx) & "'"
                xSql = xSql & " and 共通商品コード='" & xDeleteData(3, xItemIdx) & "'"
                If xIdx = 13 Then
                    xSql = xSql & " and ASPITﾒｰｶｰCD=0"
                Else
                    xSql = xSql & " and 業者CD=" & xDeleteData(0, xItemIdx)
                End If
                adoConn.Execute xSql
            Next

            adoConn.CommitTrans

        Next

    Case SQL_DATA_NONE
        Call csPutLog("afDeleteData", "削除対象ﾃﾞｰﾀなし", "fmp010", apLogFlg)
    Case Else
        GoTo ErrProc
    End Select

    afDeleteData = True

Exit Function

'===== 異常処理 =====
ErrProc:
    If dbErrDescription = "" Then dbErrDescription = Err.Description
    adoConn.RollbackTrans
    Call csPutLog("afDeleteData", dbErrDescription & "【SQL】" & xSql, "Err_fmp010")
    Call asSetMailMsg(CStr(dbErrDescription))
    apErrorFlg = False
End Function


Private Function afCaptureDayUpdate() As Boolean
'************************************************************************
'*  関数名    : afLastCaptureDayUpdate()
'*  機能概要  : 取込対象ファイル名の日付を参照し、日付更新を行う
'*  引数      : なし
'*  戻り値    : True:正常 False:異常
'*  更新履歴  : 2019/09/10 新規作成  by 小川
'************************************************************************
Dim xSql As String
Dim xSysErrorFlg As Boolean
    
    afCaptureDayUpdate = False
    
    '--------------------------------------------------------
    '取込対象ファイル名の日付を参照し、マスタの日付更新を行う
    '　ただし正常終了以外、対象ファイルなしの場合は更新しない
    '--------------------------------------------------------
    If apErrorFlg = True And apFileNoneFlg = 0 Then
        If apHikisu = CON_SYOUHIN_CAPTURE Then
            '商品情報取込の場合
            xSql = "UPDATE M_FDBデータ取込管理 SET "
            xSql = xSql & " 最終取込日 ='" & apFileTimeStamp & "'"
            xSql = xSql & ",ﾕｰｻﾞID ='FMP010' "
            xSql = xSql & ",更新日付 ='" & apstrStartTime & "'"
            xSql = xSql & "WHERE Rec_Key = 1 "
            xSql = xSql & "AND 企業CD = 0 "
            xSql = xSql & "AND 企業区分 = 0 "
        Else
            If apUpdateErrFlg = 0 Then
                If aplngGyosyaCd = 0 Then
                    '公開情報設定のみの場合
                    xSql = "UPDATE M_FDBデータ取込管理 SET "
                    xSql = xSql & " 最終取込日 ='" & apFileTimeStamp & "'"
                    xSql = xSql & ",ﾕｰｻﾞID ='FMP010' "
                    xSql = xSql & ",更新日付 ='" & apstrStartTime & "'"
                    xSql = xSql & "WHERE Rec_Key = 1 "
                    xSql = xSql & "AND 企業CD = " & aplngKigyoCD & " "
                    xSql = xSql & "AND 企業区分 = " & apIntKigyoKbn & " "
                Else
                    '仕入先配置時の場合
                    xSql = "UPDATE M_FDB仕入先 SET "
                    xSql = xSql & " ﾕｰｻﾞID ='FMP010' "
                    xSql = xSql & ",更新日付 ='" & apstrStartTime & "'"
                    xSql = xSql & "WHERE 仕入先CD = " & aplngKigyoCD & " "
                End If
            End If
        End If
        
        adoConn.Execute xSql
        
    End If
        
    afCaptureDayUpdate = True

End Function


