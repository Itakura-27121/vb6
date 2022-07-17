VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "fdb"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit
'************************************************************************
'*  ファイル名　  : datachk
'*  版数　　　　　: 10.7.1
'*  機能概要　　　: FDB入力チェック
'*  備考　　　　　: 商品情報登録時、FDBの入力チェックを行う
'*  更新履歴　　　: 2010/01/04 新規作成  by 池松
'*          　　　: 2010/07/01 テーブル/項目追加対応  by M.Iiduka
'*          　　　: 2010/10/27 オーバーフロー修正 by 鈴木
'*                : 2014/05/08 Rev 14.4.24 食の安心１次対応 (DB項目追加他) by 鶴田
'*                : 2014/06/26 Rev 14.6.19 食の安心２次対応 (ITF・内訳のレコードが複数存在した場合、一件目のレコードしかチェックしない不具合の対応)by 鶴田
'*                : 2019/11/26 Rev 19.11.20 No.19_036  食の安心改修(s-971)by 川浪
'*                : 2022/07/15 Rev 22.7.15  No.278 食の安心情報サービス　アレルゲン項目追加対応（s-1128）by 鈴木
'************************************************************************

'■ 定数定義
Const P_CON_KUBUN_SHIIRE = "2"          '企業区分:仕入先
Const P_CON_KUBUN_MAKER = "6"           '企業区分:メーカー
Const P_CON_FLG_FMP020 = 1              '商品情報登録(fmf020)
Const P_CON_FLG_FMP120 = 2              '商品情報アップロード(fmf120)
'ﾁｪｯｸ対象ﾌﾗｸﾞDBｶﾗﾑ
Const P_CON_CHK_COL_ZENKAKU = 0         'ﾁｪｯｸ_全角
Const P_CON_CHK_COL_NUM = 1             'ﾁｪｯｸ_数値
Const P_CON_CHK_COL_MINUS = 2           'ﾁｪｯｸ_負数
Const P_CON_CHK_COL_KETAS = 3           'ﾁｪｯｸ_桁数指定
Const P_CON_CHK_COL_HISJK = 4           'ﾁｪｯｸ_必須条件
'区切り文字
Const P_CON_CHAR_DELIMITER = "$"

'■ 変数定義
'引数
Dim agstrSessionID As String            'SessionID
Dim agstrLogonID As String              'LogonID
Dim agstrWkComCd As String              'ﾛｸﾞｲﾝ企業CD
Dim agstrWkComType As String            '企業区分
Dim agstrWkTime As String               '作成日時
Dim agKanrenUserID As String            '関連ﾕｰｻﾞID
Dim agKanrenKigyoCd As String           '関連企業CD
Dim agGyosyaCd As String                '業者CD
Dim agMakerCd As String                 'ﾒｰｶｰｺｰﾄﾞ
Dim agMakerPrvCd As String              'ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ
Dim agComItemCd As String               '共通商品ｺｰﾄﾞ
Dim agTblFlg As Integer                 '登録先ﾃｰﾌﾞﾙ区分
'商品情報
Dim agstrSyohinData() As String         'ﾁｪｯｸ対象ﾃﾞｰﾀ配列
'エラー情報
Dim agstrErrMstKbn(100) As String       'ｴﾗｰﾏｽﾀ区分
Dim agstrErrKomoku(100) As String       'ｴﾗｰ項目名
Dim agstrErrNaiyo(100) As String        'ｴﾗｰ内容
Dim agErrCnt           As Long          'ｴﾗｰｶｳﾝﾀ
'警告情報
Dim agstrWarnMstKbn(5) As String        '警告マスタ区分
Dim agstrWarnKomoku(5) As String        '警告項目名
Dim agstrWarnNaiyo(5) As String         '警告内容
Dim agWarnCnt           As Long         '警告ｶｳﾝﾀ
'SQL定型文
Dim agKihonSQL As String                '商品情報基本関連テーブルSQL文
Dim agITFSQL As String                  'ITFテーブルSQL文
Dim agUchiSQL As String                 '内訳テーブルSQL文
Dim agGazouSQL As String                '画像テーブルSQL文
'特定ﾕｰｻﾞﾌﾗｸﾞ
Dim agTokuteiUserFlag As Boolean


'Call afDBInputChk(440024170, "2022/07/17 13:51:02", 52526, 1234567, "00006", "0000000000000", "fdbdoi", 52526, 2, 0, 1, 1)


Public Function afDBInputChk( _
        ByVal vSessionID As String, _
        ByVal vWkTime As String, _
        ByVal vGyosyaCd As String, _
        ByVal vMakerCd As String, _
        ByVal vMakerPrvCd As String, _
        ByVal vComItemCd As String, _
        ByVal vLogonID As String, _
        ByVal vWK_ComCD As String, _
        ByVal vWK_ComType As String, _
        ByVal vTblFlg As Integer, _
        ByVal vFlg As Integer, _
        ByVal vDBFlg As Integer) As Boolean
'************************************************************************
'*  関数名　　: Function afDBInputChk()
'*  機能概要　: FDB入力チェック(メイン処理)
'*  引数　　　: vSessionID   : ｾｯｼｮﾝID
'*            : vWkTime      : 作成日時
'*            : vGyosyaCd    : 業者CD
'*            : vMakerCd     : メーカーコード
'*            : vMakerPrvCd  : メーカープライベートコード
'*            : vComItemCd   : 共通商品コード
'*            : vLogonID     : ﾛｸﾞｲﾝﾕｰｻﾞID
'*            : vWk_ComCd    : ﾛｸﾞｲﾝ企業ｺｰﾄﾞ
'*            : vWk_ComType  : ﾛｸﾞｲﾝ企業区分
'*            : vTblFlg      : 登録ﾃｰﾌﾞﾙ区分ﾌﾗｸﾞ(0:既存Tbl / 1:_企業Tbl)
'*            : vFlg         : 呼出元判定ﾌﾗｸﾞ
'*            : vDBFlg       : 接続DB種別ﾌﾗｸﾞ
'*  戻り値　　: true(成功) or false（失敗)
'*  更新履歴　: 2010/01/04 新規作成  by 池松
'************************************************************************
    Dim xSql As String
    Dim xTemp() As String
    Dim xChkKoumoku() As String
    Dim xIdx As Long

On Error GoTo ErrorHandler
    
    '-------------------------------------------
    ' 変数初期化
    '-------------------------------------------
    afDBInputChk = False
    agKanrenUserID = ""
    agKanrenKigyoCd = ""
    agErrCnt = 0
    agWarnCnt = 0
    Call asGetSQL   '← SQL定型文取得
    
    '-------------------------------------------
    ' 引数をグルーバル変数に格納
    '-------------------------------------------
    agstrSessionID = vSessionID
    agstrWkTime = vWkTime
    agGyosyaCd = vGyosyaCd
    agMakerCd = vMakerCd
    agMakerPrvCd = vMakerPrvCd
    agComItemCd = vComItemCd
    agstrLogonID = vLogonID
    agstrWkComCd = vWK_ComCD
    agstrWkComType = vWK_ComType
    agTblFlg = vTblFlg
    
    '-------------------------------------------
    ' DB接続
    '-------------------------------------------
    If cfConnectDatabase2(vDBFlg) = False Then
        dbErrDescription = "データベース接続失敗"
        GoTo ErrorHandler
    End If
    
    '-------------------------------------------
    ' 関連情報取得(仕入先ﾛｸﾞｲﾝ時のみ)
    '-------------------------------------------
    If agstrWkComType = P_CON_KUBUN_SHIIRE Then
        If Not afGetKanrenInfo() Then
            GoTo ErrorHandler
        End If
    End If
    
    '-------------------------------------------
    ' 特定ユーザ判定
    '-------------------------------------------
    agTokuteiUserFlag = False
    xSql = ""
    xSql = xSql & "SELECT *"
    xSql = xSql & "  FROM MNT_FDB特定ﾕｰｻﾞ"
    xSql = xSql & " WHERE 利用者区分 = " & agstrWkComType
    xSql = xSql & "   AND 企業CD = " & agstrWkComCd
    'SQL実行
    Select Case cDaoSel2Mem(xSql, xTemp())
        Case SQL_NG
            GoTo ErrorHandler
        Case SQL_SUCCESS
            agTokuteiUserFlag = True
    End Select
    
    '-------------------------------------------
    ' チェック対象項目取得 + 共通チェック
    '-------------------------------------------
    xSql = ""
    xSql = xSql & "SELECT ﾁｪｯｸ_全角, ﾁｪｯｸ_数値, ﾁｪｯｸ_数値_負数, ﾁｪｯｸ用桁数_指定, ﾁｪｯｸ_必須条件, 項目名, 項目連番, ﾏｽﾀ識別CD, Replace(登録ﾃｰﾌﾞﾙ名, '_特定ﾕｰｻﾞ専用', '') AS 登録ﾃｰﾌﾞﾙ名"
    xSql = xSql & "  FROM (SELECT * FROM M_FDBﾏｽﾀ項目名管理 "
    If agTokuteiUserFlag Then
        xSql = xSql & "         UNION ALL "
        xSql = xSql & "        SELECT * FROM M_FDBﾏｽﾀ項目名管理_特定ﾕｰｻﾞ専用 "
    End If
    xSql = xSql & "       ) AS M_FDBﾏｽﾀ項目名管理"

    'SQL実行
    Select Case cDaoSel2Mem(xSql, xChkKoumoku())
        Case SQL_NG
            GoTo ErrorHandler
        Case SQL_SUCCESS
            '共通チェック (項目別に行う)
            For xIdx = 0 To UBound(xChkKoumoku, 2)
                '全角チェック (全角ﾁｪｯｸﾌﾗｸﾞ=2)
                If xChkKoumoku(P_CON_CHK_COL_ZENKAKU, xIdx) = "2" Then
                    If Not afChkZenDoll(xChkKoumoku(5, xIdx), xChkKoumoku(8, xIdx), xChkKoumoku(7, xIdx)) Then
                        GoTo ErrorHandler
                    End If
                End If
                '負数チェック (数値項目の場合)
                If xChkKoumoku(P_CON_CHK_COL_MINUS, xIdx) = "0" And xChkKoumoku(P_CON_CHK_COL_NUM, xIdx) = "1" Then
                    If Not afChkMinusOK(xChkKoumoku(5, xIdx), xChkKoumoku(8, xIdx), xChkKoumoku(7, xIdx)) Then
                        GoTo ErrorHandler
                    End If
                End If
                '桁数チェック (桁数指定がある場合)
                If Not IsNull(xChkKoumoku(P_CON_CHK_COL_KETAS, xIdx)) And Not xChkKoumoku(P_CON_CHK_COL_KETAS, xIdx) = "" Then
                    If Not afChkKetaOther(xChkKoumoku(5, xIdx), xChkKoumoku(8, xIdx), xChkKoumoku(7, xIdx), xChkKoumoku(P_CON_CHK_COL_KETAS, xIdx)) Then
                        GoTo ErrorHandler
                    End If
                End If
                '必須チェック
                If Not IsNull(xChkKoumoku(P_CON_CHK_COL_HISJK, xIdx)) And Not xChkKoumoku(P_CON_CHK_COL_HISJK, xIdx) = "" Then
                    If Not afChkHissuJoken(xChkKoumoku(5, xIdx), xChkKoumoku(8, xIdx), xChkKoumoku(7, xIdx), xChkKoumoku(P_CON_CHK_COL_HISJK, xIdx)) Then
                        GoTo ErrorHandler
                    End If
                End If
            Next
    End Select
    
    '-------------------------------------------
    ' その他チェック
    '-------------------------------------------
    'イレギュラー入力チェック
    If Not afIrregularChk(vFlg) Then
        GoTo ErrorHandler
    End If
    'リスト内選択チェック
    If Not afChkList() Then
        GoTo ErrorHandler
    End If
    '必須チェック１
    If Not afChkHissu(1) Then
        GoTo ErrorHandler
    End If
    '必須チェック２
    If Not afChkHissu(2) Then
        GoTo ErrorHandler
    End If
    
    '-------------------------------------------
    ' エラーテーブル登録処理
    '-------------------------------------------
    If vFlg = P_CON_FLG_FMP020 Then
        '商品情報登録時 ⇒ WM_FDB商品情報登録ｴﾗｰにｴﾗｰ内容を登録
        If Not afErrTblInsert() Then
            GoTo ErrorHandler
        End If
    ElseIf vFlg = P_CON_FLG_FMP120 Then
        '商品情報アップロード時 ⇒ L_FDB商品情報ｱｯﾌﾟﾃﾞｰﾄに結果を登録
        If Not afLUpdTblInsert() Then
            GoTo ErrorHandler
        End If
    End If
    
    '-------------------------------------------
    ' 終了処理
    '-------------------------------------------
    'DB切断
    Call cfCloseDatabase
    '正常終了
    afDBInputChk = True
    Exit Function
    
ErrorHandler:
    'DB切断
    Call cfCloseDatabase
End Function


Public Function afGetKanrenInfo() As Boolean
'************************************************************************
'*  関数名　　: Function afGetKanrenInfo
'*  機能概要　: 関連ﾕｰｻﾞID情報取得
'*  引数　　　: 無し
'*  戻り値　　: true(正常) or false（異常終了)
'*  更新履歴　: 2010/01/06 新規作成  by 池松
'************************************************************************
    Dim xSql As String
    Dim xData() As String

On Error GoTo ErrorHandler
    
    afGetKanrenInfo = False
    
    '関連ユーザ情報取得
    xSql = "SELECT M_ﾕｰｻﾞ関連付け.関連ﾕｰｻﾞID,M_ﾕｰｻﾞ関連付け.関連企業CD"
    xSql = xSql & " FROM M_ﾕｰｻﾞ関連付け"
    xSql = xSql & " INNER JOIN M_ﾒｰｶｰ ON M_ﾕｰｻﾞ関連付け.関連企業CD=M_ﾒｰｶｰ.ASPITﾒｰｶｰCD"
    xSql = xSql & " WHERE M_ﾕｰｻﾞ関連付け.ﾕｰｻﾞID = '" & agstrLogonID & "'"
    xSql = xSql & " AND M_ﾕｰｻﾞ関連付け.企業CD = " & agstrWkComCd
    'SQL実行
    Select Case cDaoSel2Mem(xSql, xData)
        Case SQL_NG
            GoTo ErrorHandler
        Case SQL_DATA_NONE
            afGetKanrenInfo = True
            Exit Function
        Case SQL_SUCCESS
            agKanrenUserID = xData(0, 0)
            agKanrenKigyoCd = xData(1, 0)
    End Select
    
    '正常終了
    afGetKanrenInfo = True
    Exit Function
    
ErrorHandler:
    If Err.Number = 0 Then
        afGetKanrenInfo = True
    Else
        afGetKanrenInfo = False
    End If
End Function


Public Sub asGetSQL()
'************************************************************************
'*  関数名　　: Sub asGetSQL
'*  機能概要　: SQL定型文取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  更新履歴　: 2010/01/06 新規作成  by 池松
'*          　: 2010/07/01 Rev 10.7.1 テーブル/項目追加対応  by M.Iiduka
'************************************************************************
    '商品情報基本
    agKihonSQL = "LEFT JOIN WM_FDB商品情報_価格他 ON (WM_FDB商品情報_商品基本他.業者CD=WM_FDB商品情報_価格他.業者CD AND WM_FDB商品情報_商品基本他.メーカーコード=WM_FDB商品情報_価格他.メーカーコード "
    agKihonSQL = agKihonSQL & "AND WM_FDB商品情報_商品基本他.メーカープライベートコード=WM_FDB商品情報_価格他.メーカープライベートコード AND WM_FDB商品情報_商品基本他.共通商品コード=WM_FDB商品情報_価格他.共通商品コード "
    agKihonSQL = agKihonSQL & "AND WM_FDB商品情報_商品基本他.作成日時=WM_FDB商品情報_価格他.作成日時 AND WM_FDB商品情報_商品基本他.SESSIONID=WM_FDB商品情報_価格他.SESSIONID) "
    agKihonSQL = agKihonSQL & "LEFT JOIN WM_FDB商品情報_ｱﾚﾙｹﾞﾝ他 ON (WM_FDB商品情報_商品基本他.業者CD=WM_FDB商品情報_ｱﾚﾙｹﾞﾝ他.業者CD AND WM_FDB商品情報_商品基本他.メーカーコード=WM_FDB商品情報_ｱﾚﾙｹﾞﾝ他.メーカーコード "
    agKihonSQL = agKihonSQL & "AND WM_FDB商品情報_商品基本他.メーカープライベートコード=WM_FDB商品情報_ｱﾚﾙｹﾞﾝ他.メーカープライベートコード AND WM_FDB商品情報_商品基本他.共通商品コード=WM_FDB商品情報_ｱﾚﾙｹﾞﾝ他.共通商品コード "
    agKihonSQL = agKihonSQL & "AND WM_FDB商品情報_商品基本他.作成日時=WM_FDB商品情報_ｱﾚﾙｹﾞﾝ他.作成日時 AND WM_FDB商品情報_商品基本他.SESSIONID=WM_FDB商品情報_ｱﾚﾙｹﾞﾝ他.SESSIONID) "
    agKihonSQL = agKihonSQL & "LEFT JOIN WM_FDB商品情報_品質一般 ON (WM_FDB商品情報_商品基本他.業者CD=WM_FDB商品情報_品質一般.業者CD AND WM_FDB商品情報_商品基本他.メーカーコード=WM_FDB商品情報_品質一般.メーカーコード "
    agKihonSQL = agKihonSQL & "AND WM_FDB商品情報_商品基本他.メーカープライベートコード=WM_FDB商品情報_品質一般.メーカープライベートコード AND WM_FDB商品情報_商品基本他.共通商品コード=WM_FDB商品情報_品質一般.共通商品コード "
    agKihonSQL = agKihonSQL & "AND WM_FDB商品情報_商品基本他.作成日時=WM_FDB商品情報_品質一般.作成日時 AND WM_FDB商品情報_商品基本他.SESSIONID=WM_FDB商品情報_品質一般.SESSIONID) "
    agKihonSQL = agKihonSQL & "LEFT JOIN WM_FDB商品情報_品質詳細 ON (WM_FDB商品情報_商品基本他.業者CD=WM_FDB商品情報_品質詳細.業者CD AND WM_FDB商品情報_商品基本他.メーカーコード=WM_FDB商品情報_品質詳細.メーカーコード "
    agKihonSQL = agKihonSQL & "AND WM_FDB商品情報_商品基本他.メーカープライベートコード=WM_FDB商品情報_品質詳細.メーカープライベートコード AND WM_FDB商品情報_商品基本他.共通商品コード=WM_FDB商品情報_品質詳細.共通商品コード "
    agKihonSQL = agKihonSQL & "AND WM_FDB商品情報_商品基本他.作成日時=WM_FDB商品情報_品質詳細.作成日時 AND WM_FDB商品情報_商品基本他.SESSIONID=WM_FDB商品情報_品質詳細.SESSIONID) "
    agKihonSQL = agKihonSQL & "LEFT JOIN WM_FDB商品情報_品質詳細2 ON (WM_FDB商品情報_商品基本他.業者CD=WM_FDB商品情報_品質詳細2.業者CD AND WM_FDB商品情報_商品基本他.メーカーコード=WM_FDB商品情報_品質詳細2.メーカーコード "
    agKihonSQL = agKihonSQL & "AND WM_FDB商品情報_商品基本他.メーカープライベートコード=WM_FDB商品情報_品質詳細2.メーカープライベートコード AND WM_FDB商品情報_商品基本他.共通商品コード=WM_FDB商品情報_品質詳細2.共通商品コード "
    agKihonSQL = agKihonSQL & "AND WM_FDB商品情報_商品基本他.作成日時=WM_FDB商品情報_品質詳細2.作成日時 AND WM_FDB商品情報_商品基本他.SESSIONID=WM_FDB商品情報_品質詳細2.SESSIONID) "
    agKihonSQL = agKihonSQL & "LEFT JOIN WM_FDB商品情報_計算用栄養成分 ON (WM_FDB商品情報_商品基本他.業者CD=WM_FDB商品情報_計算用栄養成分.業者CD AND WM_FDB商品情報_商品基本他.メーカーコード=WM_FDB商品情報_計算用栄養成分.メーカーコード "
    agKihonSQL = agKihonSQL & "AND WM_FDB商品情報_商品基本他.メーカープライベートコード=WM_FDB商品情報_計算用栄養成分.メーカープライベートコード AND WM_FDB商品情報_商品基本他.共通商品コード=WM_FDB商品情報_計算用栄養成分.共通商品コード "
    agKihonSQL = agKihonSQL & "AND WM_FDB商品情報_商品基本他.作成日時=WM_FDB商品情報_計算用栄養成分.作成日時 AND WM_FDB商品情報_商品基本他.SESSIONID=WM_FDB商品情報_計算用栄養成分.SESSIONID) "
    agKihonSQL = agKihonSQL & "LEFT JOIN WM_FDB商品情報_表示用栄養成分 ON (WM_FDB商品情報_商品基本他.業者CD=WM_FDB商品情報_表示用栄養成分.業者CD AND WM_FDB商品情報_商品基本他.メーカーコード=WM_FDB商品情報_表示用栄養成分.メーカーコード "
    agKihonSQL = agKihonSQL & "AND WM_FDB商品情報_商品基本他.メーカープライベートコード=WM_FDB商品情報_表示用栄養成分.メーカープライベートコード AND WM_FDB商品情報_商品基本他.共通商品コード=WM_FDB商品情報_表示用栄養成分.共通商品コード "
    agKihonSQL = agKihonSQL & "AND WM_FDB商品情報_商品基本他.作成日時=WM_FDB商品情報_表示用栄養成分.作成日時 AND WM_FDB商品情報_商品基本他.SESSIONID=WM_FDB商品情報_表示用栄養成分.SESSIONID) "
    agKihonSQL = agKihonSQL & "LEFT JOIN WM_FDB商品情報_表示1 ON (WM_FDB商品情報_商品基本他.業者CD=WM_FDB商品情報_表示1.業者CD AND WM_FDB商品情報_商品基本他.メーカーコード=WM_FDB商品情報_表示1.メーカーコード "
    agKihonSQL = agKihonSQL & "AND WM_FDB商品情報_商品基本他.メーカープライベートコード=WM_FDB商品情報_表示1.メーカープライベートコード AND WM_FDB商品情報_商品基本他.共通商品コード=WM_FDB商品情報_表示1.共通商品コード "
    agKihonSQL = agKihonSQL & "AND WM_FDB商品情報_商品基本他.作成日時=WM_FDB商品情報_表示1.作成日時 AND WM_FDB商品情報_商品基本他.SESSIONID=WM_FDB商品情報_表示1.SESSIONID) "
    agKihonSQL = agKihonSQL & "LEFT JOIN WM_FDB商品情報_表示2 ON (WM_FDB商品情報_商品基本他.業者CD=WM_FDB商品情報_表示2.業者CD AND WM_FDB商品情報_商品基本他.メーカーコード=WM_FDB商品情報_表示2.メーカーコード "
    agKihonSQL = agKihonSQL & "AND WM_FDB商品情報_商品基本他.メーカープライベートコード=WM_FDB商品情報_表示2.メーカープライベートコード AND WM_FDB商品情報_商品基本他.共通商品コード=WM_FDB商品情報_表示2.共通商品コード "
    agKihonSQL = agKihonSQL & "AND WM_FDB商品情報_商品基本他.作成日時=WM_FDB商品情報_表示2.作成日時 AND WM_FDB商品情報_商品基本他.SESSIONID=WM_FDB商品情報_表示2.SESSIONID) "
    agKihonSQL = agKihonSQL & "LEFT JOIN WM_FDBASPIT使用期間 ON (WM_FDB商品情報_商品基本他.業者CD=WM_FDBASPIT使用期間.業者CD AND WM_FDB商品情報_商品基本他.メーカーコード=WM_FDBASPIT使用期間.メーカーコード "
    agKihonSQL = agKihonSQL & "AND WM_FDB商品情報_商品基本他.メーカープライベートコード=WM_FDBASPIT使用期間.メーカープライベートコード AND WM_FDB商品情報_商品基本他.共通商品コード=WM_FDBASPIT使用期間.共通商品コード "
    agKihonSQL = agKihonSQL & "AND WM_FDB商品情報_商品基本他.作成日時=WM_FDBASPIT使用期間.作成日時 AND WM_FDB商品情報_商品基本他.SESSIONID=WM_FDBASPIT使用期間.SESSIONID) "
    'ITF情報
    agITFSQL = "LEFT JOIN WM_FDBITF情報 ON (WM_FDB商品情報_商品基本他.業者CD=WM_FDBITF情報.業者CD AND WM_FDB商品情報_商品基本他.メーカーコード=WM_FDBITF情報.メーカーコード "
    agITFSQL = agITFSQL & "AND WM_FDB商品情報_商品基本他.メーカープライベートコード=WM_FDBITF情報.メーカープライベートコード AND WM_FDB商品情報_商品基本他.共通商品コード=WM_FDBITF情報.共通商品コード "
    agITFSQL = agITFSQL & "AND WM_FDB商品情報_商品基本他.作成日時=WM_FDBITF情報.作成日時 AND WM_FDB商品情報_商品基本他.SESSIONID=WM_FDBITF情報.SESSIONID) "
    '内訳情報
    agUchiSQL = agUchiSQL & "LEFT JOIN WM_FDB内訳情報 ON (WM_FDB商品情報_商品基本他.業者CD=WM_FDB内訳情報.業者CD AND WM_FDB商品情報_商品基本他.メーカーコード=WM_FDB内訳情報.メーカーコード "
    agUchiSQL = agUchiSQL & "AND WM_FDB商品情報_商品基本他.メーカープライベートコード=WM_FDB内訳情報.メーカープライベートコード AND WM_FDB商品情報_商品基本他.共通商品コード=WM_FDB内訳情報.共通商品コード "
    agUchiSQL = agUchiSQL & "AND WM_FDB商品情報_商品基本他.作成日時=WM_FDB内訳情報.作成日時 AND WM_FDB商品情報_商品基本他.SESSIONID=WM_FDB内訳情報.SESSIONID) "
    '画像情報
    agGazouSQL = agGazouSQL & "LEFT JOIN WM_FDB画像情報 ON (WM_FDB商品情報_商品基本他.業者CD=WM_FDB画像情報.業者CD AND WM_FDB商品情報_商品基本他.メーカーコード=WM_FDB画像情報.メーカーコード "
    agGazouSQL = agGazouSQL & "AND WM_FDB商品情報_商品基本他.メーカープライベートコード=WM_FDB画像情報.メーカープライベートコード AND WM_FDB商品情報_商品基本他.共通商品コード=WM_FDB画像情報.共通商品コード "
    agGazouSQL = agGazouSQL & "AND WM_FDB商品情報_商品基本他.作成日時=WM_FDB画像情報.作成日時 AND WM_FDB商品情報_商品基本他.SESSIONID=WM_FDB画像情報.SESSIONID) "
End Sub


Public Function afJICFSChk(ByVal JICFS As String) As String
'************************************************************************
'*  関数名　　: afJICFSChk()
'*  版数　　　: 001
'*  機能概要　: JICFSコードチェック
'*  引数　　　: JICFコード
'*  戻り値　　: ERROR:異常終了 / NG:チェックNG / OK:チェックOK
'*  備考　　　: FDB登録入力チェック
'*  更新履歴  : 2010/01/05 Rev 10.1.4 新規作成  by 池松
'************************************************************************
    Dim xSql As String
    Dim xDataArr() As String
    Dim xIdx As Long
    Dim xChkData As String

On Error GoTo ErrorHandler
    
    '初期値設定
    afJICFSChk = "NG"
    
    If IsNull(JICFS) Or Trim(JICFS) = "" Then
        afJICFSChk = "OK"
        Exit Function
    End If
    
    'JICFS分類ｺｰﾄﾞ取得
    xSql = "SELECT 大分類CD, 中分類CD, 小分類CD, 細分類CD FROM M_FDB_JICFSｺｰﾄﾞ細分類"
    'SQL実行
    Select Case cDaoSel2Mem(xSql, xDataArr())
        Case SQL_NG
            afJICFSChk = "ERROR"
            GoTo ErrorHandler
        Case SQL_SUCCESS
            For xIdx = 0 To UBound(xDataArr, 2)
                xChkData = xDataArr(0, xIdx) & xDataArr(1, xIdx) & xDataArr(2, xIdx) & xDataArr(3, xIdx)
                If xChkData = JICFS Then
                    afJICFSChk = "OK"
                    Exit Function
                End If
            Next
    End Select
    
    
    Exit Function

ErrorHandler:
    If Err.Number <> 0 Then
        afJICFSChk = "ERROR"
    End If
End Function

Public Function afChkHissu(ByVal HsCtgry As Integer) As Boolean
'************************************************************************
'*  関数名　　: Function afChkHissu
'*  機能概要　: 必須項目の一括ﾁｪｯｸを行う
'*  引数　　　: HsCtgry : 1:必須ﾁｪｯｸ1(ﾏｽﾀ項目名管理必須項目) 2:必須ﾁｪｯｸ2(条件設定必須項目)
'*  戻り値　　: true(正常) or false（異常終了)
'*  更新履歴　: 2010/01/06 新規作成  by 池松
'*  更新履歴　: 2010/02/18 NULL,空文字以外の値を未入力値としてみなせるように改修  by 山村
'*            : 2014/06/26 Rev 14.6.19 食の安心２次対応  by 鶴田
'************************************************************************
    Dim xSql As String
    Dim xSyohin() As String
    Dim xKoumokuNm() As String
    Dim xIdx As Long
'2014/06/26 Add Start   'ITF・内訳のレコードが複数存在した場合、一件目のレコードしかチェックしない不具合の対応
    Dim yIdx As Long
'2014/06/26 Add End
    Dim xChkFlg As Boolean

On Error GoTo ErrorHandler
    
    afChkHissu = False
    
    xSql = ""
    If HsCtgry = 1 Then
        '必須項目ﾁｪｯｸ1(ﾏｽﾀ項目名管理必須ﾁｪｯｸ)
        xSql = xSql & "SELECT M_FDBﾏｽﾀ項目名管理.項目名"
        xSql = xSql & "     , Replace(M_FDBﾏｽﾀ項目名管理.登録ﾃｰﾌﾞﾙ名, '_特定ﾕｰｻﾞ専用', '') AS 登録ﾃｰﾌﾞﾙ名"
        xSql = xSql & "     , M_FDBﾏｽﾀ項目名管理.ﾏｽﾀ識別CD"
        xSql = xSql & "     , M_FDBﾏｽﾀ項目名管理.未入力値"
        xSql = xSql & "  FROM (SELECT * FROM M_FDBﾏｽﾀ項目名管理 "
        If agTokuteiUserFlag Then
            xSql = xSql & "         UNION ALL "
            xSql = xSql & "        SELECT * FROM M_FDBﾏｽﾀ項目名管理_特定ﾕｰｻﾞ専用 "
        End If
        xSql = xSql & "       ) AS M_FDBﾏｽﾀ項目名管理"
        xSql = xSql & " WHERE ﾁｪｯｸ_必須 = 1"
        xSql = xSql & " ORDER BY ﾏｽﾀ識別CD"
    Else
        '必須項目ﾁｪｯｸ2(条件設定必須ﾁｪｯｸ)
        xSql = xSql & "SELECT M_FDBﾏｽﾀ項目名管理.項目名"
        xSql = xSql & "     , Replace(M_FDBﾏｽﾀ項目名管理.登録ﾃｰﾌﾞﾙ名, '_特定ﾕｰｻﾞ専用', '') AS 登録ﾃｰﾌﾞﾙ名"
        xSql = xSql & "     , M_FDBﾏｽﾀ項目名管理.マスタ識別CD"
        xSql = xSql & "     , M_FDBﾏｽﾀ項目名管理.未入力値"
        xSql = xSql & "  FROM M_FDB商品情報条件設定_必須項目"
        xSql = xSql & " INNER JOIN"
        xSql = xSql & "       (SELECT 項目連番,マスタ識別CD, 項目名,登録テーブル名,未入力値"
        xSql = xSql & "          FROM (SELECT * FROM M_FDBﾏｽﾀ項目名管理 "
        If agTokuteiUserFlag Then
            xSql = xSql & "                 UNION ALL "
            xSql = xSql & "                SELECT * FROM M_FDBﾏｽﾀ項目名管理_特定ﾕｰｻﾞ専用 "
        End If
        xSql = xSql & "               ) AS M_FDBﾏｽﾀ項目名管理"
        xSql = xSql & "         WHERE ﾁｪｯｸ_必須 = 0"
        xSql = xSql & "       ) AS M_FDBﾏｽﾀ項目名管理"
        xSql = xSql & "    ON M_FDB商品情報条件設定_必須項目.項目連番 = M_FDBﾏｽﾀ項目名管理.項目連番"
        xSql = xSql & "   AND M_FDB商品情報条件設定_必須項目.ﾏｽﾀ識別CD = M_FDBﾏｽﾀ項目名管理.ﾏｽﾀ識別CD"
        If agKanrenUserID <> "" Then
            xSql = xSql & " WHERE 企業区分 =" & P_CON_KUBUN_MAKER
            xSql = xSql & "   AND 企業CD = "
            xSql = xSql & " ( SELECT M_ﾒｰｶｰ.ASPITﾒｰｶｰCD FROM M_ﾕｰｻﾞ関連付け"
            xSql = xSql & " INNER JOIN M_ﾒｰｶｰ ON M_ﾕｰｻﾞ関連付け.関連企業CD = M_ﾒｰｶｰ.ASPITﾒｰｶｰCD"
            xSql = xSql & " WHERE M_ﾕｰｻﾞ関連付け.ﾕｰｻﾞID = '" & agstrLogonID & "'"
            xSql = xSql & " AND M_ﾕｰｻﾞ関連付け.企業CD = " & agstrWkComCd & ")"
        Else
            xSql = xSql & " WHERE 企業区分 =" & agstrWkComType
            xSql = xSql & " AND 企業CD =" & agstrWkComCd
        End If
    End If

    'sql実行
    Select Case cDaoSel2Mem(xSql, xKoumokuNm())
    Case SQL_NG
        GoTo ErrorHandler
    Case SQL_SUCCESS
        xSql = "SELECT "
        For xIdx = 0 To UBound(xKoumokuNm, 2)
            If InStr(xKoumokuNm(0, xIdx), "：") <> 0 Or InStr(xKoumokuNm(0, xIdx), "（") <> 0 Or InStr(xKoumokuNm(0, xIdx), "）") <> 0 _
                Or InStr(xKoumokuNm(0, xIdx), "＜") <> 0 Or InStr(xKoumokuNm(0, xIdx), "＞") <> 0 Or InStr(xKoumokuNm(0, xIdx), "/") <> 0 _
                Or InStr(xKoumokuNm(0, xIdx), "・") <> 0 Or InStr(xKoumokuNm(0, xIdx), "－") <> 0 Or InStr(xKoumokuNm(0, xIdx), "、") <> 0 _
                Or InStr(xKoumokuNm(0, xIdx), "＋") <> 0 Then
                xSql = xSql & "W" & xKoumokuNm(1, xIdx) & ".[" & xKoumokuNm(0, xIdx) & "]"
            Else
                xSql = xSql & "W" & xKoumokuNm(1, xIdx) & "." & xKoumokuNm(0, xIdx)
            End If
            If xIdx <> UBound(xKoumokuNm, 2) Then
                xSql = xSql & ","
            End If
        Next
        xSql = xSql & " ,WM_FDBITF情報.業者CD, WM_FDB内訳情報.業者CD,WM_FDB画像情報.業者CD"
        xSql = xSql & " FROM WM_FDB商品情報_商品基本他 "
        xSql = xSql & agKihonSQL & " " & agITFSQL & " " & agUchiSQL & " " & agGazouSQL
        xSql = xSql & "WHERE "
        xSql = xSql & "WM_FDB商品情報_商品基本他.業者CD = " & agGyosyaCd & " "
        xSql = xSql & "AND WM_FDB商品情報_商品基本他.メーカーコード = '" & agMakerCd & "' "
        xSql = xSql & "AND WM_FDB商品情報_商品基本他.メーカープライベートコード = '" & agMakerPrvCd & "' "
        xSql = xSql & "AND WM_FDB商品情報_商品基本他.共通商品コード = '" & agComItemCd & "' "
        xSql = xSql & "AND WM_FDB商品情報_商品基本他.SESSIONID = '" & agstrSessionID & "' "
        xSql = xSql & "AND WM_FDB商品情報_商品基本他.作成日時 = '" & agstrWkTime & "'"

         'sql実行
        Select Case cDaoSel2Mem(xSql, xSyohin)
        Case SQL_NG
            GoTo ErrorHandler
        Case SQL_SUCCESS
            For xIdx = 0 To UBound(xSyohin, 1) - 3
                xChkFlg = True
                '商品情報_基本以外は設定があるもののみﾁｪｯｸ
                Select Case xKoumokuNm(1, xIdx)
                Case "M_FDBITF情報"
                    If IsNull(xSyohin(UBound(xKoumokuNm, 2) + 1, 0)) Or xSyohin(UBound(xKoumokuNm, 2) + 1, 0) = "" Then
                        xChkFlg = False
                    End If
                Case "M_FDB内訳情報"
                    If IsNull(xSyohin(UBound(xKoumokuNm, 2) + 2, 0)) Or xSyohin(UBound(xKoumokuNm, 2) + 2, 0) = "" Then
                        xChkFlg = False
                    End If
                
                Case "M_FDB画像情報"
                    If IsNull(xSyohin(UBound(xKoumokuNm, 2) + 3, 0)) Or xSyohin(UBound(xKoumokuNm, 2) + 3, 0) = "" Then
                        xChkFlg = False
                    End If
                End Select
                
'2014/06/26 Upd Start   'ITF・内訳のレコードが複数存在した場合、一件目のレコードしかチェックしない不具合の対応
                If xChkFlg = True Then
                    For yIdx = 0 To UBound(xSyohin, 2)
                        If xSyohin(xIdx, yIdx) = "" Or IsNull(xSyohin(xIdx, yIdx)) Then
                            agstrErrMstKbn(agErrCnt) = xKoumokuNm(2, xIdx)
                            agstrErrKomoku(agErrCnt) = xKoumokuNm(0, xIdx)
                            agstrErrNaiyo(agErrCnt) = "登録してください。"
                            agErrCnt = agErrCnt + 1
                            Exit For
                        Else
                            If Not IsNull(xKoumokuNm(3, xIdx)) And xKoumokuNm(3, xIdx) <> "" Then
                                If xSyohin(xIdx, yIdx) = Replace(xKoumokuNm(3, xIdx), "'", "") Then
                                    agstrErrMstKbn(agErrCnt) = xKoumokuNm(2, xIdx)
                                    agstrErrKomoku(agErrCnt) = xKoumokuNm(0, xIdx)
                                    agstrErrNaiyo(agErrCnt) = "登録してください。"
                                    agErrCnt = agErrCnt + 1
                                    Exit For
                                End If
                            End If
                        End If
                    Next
                End If
'                If xChkFlg = True Then
'                    If xSyohin(xIdx, 0) = "" Or IsNull(xSyohin(xIdx, 0)) Then
'                        agstrErrMstKbn(agErrCnt) = xKoumokuNm(2, xIdx)
'                        agstrErrKomoku(agErrCnt) = xKoumokuNm(0, xIdx)
'                        'agstrErrNaiyo(agErrCnt) = xKoumokuNm(0, xIdx) & "を登録してください。"
'                        agstrErrNaiyo(agErrCnt) = "登録してください。"
'                        agErrCnt = agErrCnt + 1
'                    Else
'                        If Not IsNull(xKoumokuNm(3, xIdx)) And xKoumokuNm(3, xIdx) <> "" Then
'                            If xSyohin(xIdx, 0) = Replace(xKoumokuNm(3, xIdx), "'", "") Then
'                                agstrErrMstKbn(agErrCnt) = xKoumokuNm(2, xIdx)
'                                agstrErrKomoku(agErrCnt) = xKoumokuNm(0, xIdx)
'                                agstrErrNaiyo(agErrCnt) = "登録してください。"
'                                agErrCnt = agErrCnt + 1
'                            End If
'                        End If
'                    End If
'                End If
'2014/06/26 Upd End
            Next
        End Select
    End Select
    
    '正常終了
    afChkHissu = True
    Exit Function

ErrorHandler:
    If Err.Number = 0 Then
        afChkHissu = True
    Else
        afChkHissu = False
    End If
End Function

Private Function afChkZenDoll(ByVal vKoumokuNM As String, ByVal vTblNm As String, ByVal vMasterCD) As Boolean
'************************************************************************
'*  関数名　　: afChkZenDoll()
'*  機能概要　: 全角半角$ﾁｪｯｸ
'*  引数　　　: vKoumokuNM  項目名
'*      　　　: vTblNm      ﾃｰﾌﾞﾙ名
'*      　　　: vMasterCd   ﾏｽﾀ識別ｺｰﾄﾞ
'*  戻り値　　: なし
'*  更新履歴　: 2010/01/07 新規作成  by 池松
'*          　: 2010/07/01 Rev 10.7.1 【OK】"$","＄"以外の全角 【NG】"＄",半角 by M.Iiduka
'************************************************************************
    Dim xMoji As String
    Dim xIdx As Long
    Dim xCnt As Long
    Dim xSql As String
    Dim xData() As String

On Error GoTo ErrorHandler
    
    afChkZenDoll = False
    
    'ﾁｪｯｸ対象のﾃﾞｰﾀを取得する
    xSql = "SELECT "
    '取得項目ｶﾗﾑ名設定
    If InStr(vKoumokuNM, "：") <> 0 Or InStr(vKoumokuNM, "（") <> 0 Or InStr(vKoumokuNM, "）") <> 0 _
        Or InStr(vKoumokuNM, "＜") <> 0 Or InStr(vKoumokuNM, "＞") <> 0 Or InStr(vKoumokuNM, "/") <> 0 _
        Or InStr(vKoumokuNM, "・") <> 0 Or InStr(vKoumokuNM, "－") <> 0 Or InStr(vKoumokuNM, "、") <> 0 _
        Or InStr(vKoumokuNM, "＋") <> 0 Then
        xSql = xSql & "W" & vTblNm & ".[" & vKoumokuNM & "]"
    Else
        xSql = xSql & "W" & vTblNm & "." & vKoumokuNM
    End If
    Select Case vMasterCD
        Case 1 'ITF情報
            xSql = xSql & ",ITFｺｰﾄﾞ As ｺｰﾄﾞ"
        Case 2 '内訳情報
            xSql = xSql & ",内訳商品のメーカープライベートコード As ｺｰﾄﾞ"
        Case 3 '画像情報
            xSql = xSql & ",画像区分 As ｺｰﾄﾞ"
    End Select
    xSql = xSql & " FROM "
    xSql = xSql & "W" & vTblNm
    xSql = xSql & " WHERE "
    xSql = xSql & "業者CD = " & agGyosyaCd & "AND "
    xSql = xSql & "メーカーコード = '" & agMakerCd & "' AND "
    xSql = xSql & "メーカープライベートコード = '" & agMakerPrvCd & "' AND "
    xSql = xSql & "共通商品コード = '" & agComItemCd & "' AND "
    xSql = xSql & "SESSIONID = '" & agstrSessionID & "' AND "
    xSql = xSql & "作成日時 = '" & agstrWkTime & "'"
    'SQL実行
    Select Case cDaoSel2Mem(xSql, xData)
    Case SQL_NG
        GoTo ErrorHandler
    Case SQL_SUCCESS
        For xCnt = 0 To UBound(xData, 2)
            If CStr(xData(xCnt, 0)) <> "" Then
                '一文字ずつチェック
                For xIdx = 1 To Len(CStr(xData(0, xCnt)))
                    xMoji = Mid(CStr(xData(0, xCnt)), xIdx, 1)
                    If LenB(StrConv(xMoji, vbFromUnicode)) = 1 Or CStr(xMoji) = "＄" Then
                        If xMoji <> P_CON_CHAR_DELIMITER Then
                            '区切り文字以外の半角文字の場合エラー
                            agstrErrMstKbn(agErrCnt) = vMasterCD
                            agstrErrKomoku(agErrCnt) = vKoumokuNM
                            agstrErrNaiyo(agErrCnt) = "全角もしくは半角$記号のみ入力できます。※全角＄は不可"
                            '商品情報以外は、複数件ある可能性があるので、Insert時のDupliｴﾗｰを回避
                            If vMasterCD <> 0 Then
                                agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & "(" & xData(1, xCnt) & ")"
                            End If
                            'ｴﾗｰｶｳﾝﾄ
                            agErrCnt = agErrCnt + 1
                            Exit For
                        End If
                    End If
                Next
            End If
        Next
    End Select
    
    '正常終了
    afChkZenDoll = True
    Exit Function

ErrorHandler:

End Function

Private Function afChkMinusOK(ByVal vKoumokuNM As String, ByVal vTblNm As String, ByVal vMasterCD) As Boolean
'************************************************************************
'*  関数名　　: afChkMinusOK()
'*  機能概要　: 負数入力可不可ﾁｪｯｸ
'*  引数　　　: vKoumokuNM  項目名
'*      　　　: vTblNm      ﾃｰﾌﾞﾙ名
'*      　　　: vMasterCd   ﾏｽﾀ識別ｺｰﾄﾞ
'*  戻り値　　: なし
'*  更新履歴　: 2010/01/08 新規作成  by 池松
'************************************************************************
    Dim xIdx As Long
    Dim xSql As String
    Dim xData() As String

    'NOTE:ﾁｪｯｸ対象は、 1.数値型であること(数値ﾁｪｯｸを行っている)、2.負数ﾌﾗｸﾞが0であること(負数入力不可)
On Error GoTo ErrorHandler
    
    afChkMinusOK = False
    
    'ﾁｪｯｸ対象のﾃﾞｰﾀを取得する
    xSql = "SELECT "
    '取得項目ｶﾗﾑ名設定
    If InStr(vKoumokuNM, "：") <> 0 Or InStr(vKoumokuNM, "（") <> 0 Or InStr(vKoumokuNM, "）") <> 0 _
        Or InStr(vKoumokuNM, "＜") <> 0 Or InStr(vKoumokuNM, "＞") <> 0 Or InStr(vKoumokuNM, "/") <> 0 _
        Or InStr(vKoumokuNM, "・") <> 0 Or InStr(vKoumokuNM, "－") <> 0 Or InStr(vKoumokuNM, "、") <> 0 _
        Or InStr(vKoumokuNM, "＋") <> 0 Then
        xSql = xSql & "W" & vTblNm & ".[" & vKoumokuNM & "]"
    Else
        xSql = xSql & "W" & vTblNm & "." & vKoumokuNM
    End If
    
    Select Case vMasterCD
    Case 1 'ITF情報
        xSql = xSql & ",ITFｺｰﾄﾞ As ｺｰﾄﾞ"
    Case 2 '内訳情報
        xSql = xSql & ",内訳商品のメーカープライベートコード As ｺｰﾄﾞ"
    Case 3 '画像情報
        xSql = xSql & ",画像区分 As ｺｰﾄﾞ"
    End Select
    
    xSql = xSql & " FROM "
    xSql = xSql & "W" & vTblNm
    xSql = xSql & " WHERE "
    xSql = xSql & "業者CD = " & agGyosyaCd & "AND "
    xSql = xSql & "メーカーコード = '" & agMakerCd & "' AND "
    xSql = xSql & "メーカープライベートコード = '" & agMakerPrvCd & "' AND "
    xSql = xSql & "共通商品コード = '" & agComItemCd & "' AND "
    xSql = xSql & "SESSIONID = '" & agstrSessionID & "' AND "
    xSql = xSql & "作成日時 = '" & agstrWkTime & "'"
    'sql実行
    Select Case cDaoSel2Mem(xSql, xData)
    Case SQL_NG
        GoTo ErrorHandler
    Case SQL_SUCCESS
        '取得ﾃﾞｰﾀの先頭が「"-"」かどうか確認する
        For xIdx = 0 To UBound(xData, 2)
            If Left(CStr(xData(0, xIdx)), 1) = "-" Then
                agstrErrMstKbn(agErrCnt) = vMasterCD
                agstrErrKomoku(agErrCnt) = vKoumokuNM
                agstrErrNaiyo(agErrCnt) = "正しい数値を入力してください(負数入力不可)。"
                
                '商品情報以外は、複数件ある可能性があるので、Insert時のDupliｴﾗｰを回避
                If vMasterCD <> 0 Then
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & "(" & xData(1, xIdx) & ")"
                End If
                'ｴﾗｰｶｳﾝﾄ
                agErrCnt = agErrCnt + 1
            End If
        Next
    End Select
    
    '正常終了
    afChkMinusOK = True
    Exit Function

ErrorHandler:

End Function

Private Function afChkKetaOther(ByVal vKoumokuNM As String, ByVal vTblNm As String, _
                                 ByVal vMasterCD, ByVal vChkTaisyo As String) As Boolean
'************************************************************************
'*  関数名　　: afChkKetaOther()
'*  機能概要　: ﾁｪｯｸ用桁数_指定に指定された条件をﾁｪｯｸする
'*  引数　　　: vKoumokuNM  項目名
'*      　　　: vTblNm      ﾃｰﾌﾞﾙ名
'*            : vChkTaisyo  ﾁｪｯｸ対象項目(ﾏｽﾀ項目管理内容)
'*      　　　: vMasterCd   ﾏｽﾀ識別ｺｰﾄﾞ
'*  戻り値　　: なし
'*  更新履歴　: 2010/01/08 新規作成  by 池松
'************************************************************************
    Dim xIdx As Long
    Dim xCnt As Long
    Dim xSql As String
    Dim xChkData() As String
    Dim xData() As String
    Dim strSplit() As String
    Dim xErrFlg As Boolean
    Dim xMsg As String
    Dim xMsg2 As String

    'NOTE:ﾁｪｯｸ対象は、 ﾁｪｯｸ用桁数_指定が NOT NULLの項目
On Error GoTo ErrorHandler
    
    afChkKetaOther = False
    
    '初期値設定
    xErrFlg = False
    
    'ﾁｪｯｸ対象ﾃﾞｰﾀ取得
    xSql = "SELECT "
    '取得項目ｶﾗﾑ名設定
    If InStr(vKoumokuNM, "：") <> 0 Or InStr(vKoumokuNM, "（") <> 0 Or InStr(vKoumokuNM, "）") <> 0 _
        Or InStr(vKoumokuNM, "＜") <> 0 Or InStr(vKoumokuNM, "＞") <> 0 Or InStr(vKoumokuNM, "/") <> 0 _
        Or InStr(vKoumokuNM, "・") <> 0 Or InStr(vKoumokuNM, "－") <> 0 Or InStr(vKoumokuNM, "、") <> 0 _
        Or InStr(vKoumokuNM, "＋") <> 0 Then
        xSql = xSql & "W" & vTblNm & ".[" & vKoumokuNM & "]"
    Else
        xSql = xSql & "W" & vTblNm & "." & vKoumokuNM
    End If

    Select Case vMasterCD
    Case 1 'ITF情報
        xSql = xSql & ",ITFｺｰﾄﾞ As ｺｰﾄﾞ"
    Case 2 '内訳情報
        xSql = xSql & ",内訳商品のメーカープライベートコード As ｺｰﾄﾞ"
    Case 3 '画像情報
        xSql = xSql & ",画像区分 As ｺｰﾄﾞ"
    End Select

    xSql = xSql & " FROM "
    xSql = xSql & "W" & vTblNm
    xSql = xSql & " WHERE "
    xSql = xSql & "業者CD = " & agGyosyaCd & "AND "
    xSql = xSql & "メーカーコード = '" & agMakerCd & "' AND "
    xSql = xSql & "メーカープライベートコード = '" & agMakerPrvCd & "' AND "
    xSql = xSql & "共通商品コード = '" & agComItemCd & "' AND "
    xSql = xSql & "SESSIONID = '" & agstrSessionID & "' AND "
    xSql = xSql & "作成日時 = '" & agstrWkTime & "'"
    'sql実行
    Select Case cDaoSel2Mem(xSql, xChkData)
    Case SQL_NG
        GoTo ErrorHandler
    Case SQL_SUCCESS
        'ﾁｪｯｸ対象桁数取得
        strSplit = Split(vChkTaisyo, ":")
        For xCnt = 0 To UBound(xChkData, 2)
            If Len(xChkData(0, xCnt)) > 0 Then
                For xIdx = 0 To UBound(strSplit)
                    If Left(strSplit(xIdx), 1) = "!" Then
                        '文頭が「！」の時、桁数が同じでないなら、ｴﾗｰ
                        If Len(xChkData(0, xCnt)) <> Mid(strSplit(xIdx), 2) Then
                            xErrFlg = True
                        Else
                            '1件でもあてはまれば、ﾌﾗｸﾞを戻してﾙｰﾌﾟを抜ける
                            xErrFlg = False
                            Exit For
                        End If
                    Else
                        '文頭に「！」無しの場合、指定桁数＞実桁数ならOK
                         If Len(xChkData(0, xCnt)) < Mid(strSplit(xIdx), 2) Then
                            xErrFlg = True
                        Else
                            '1件でもあてはまれば、ﾌﾗｸﾞを戻してﾙｰﾌﾟを抜ける
                            xErrFlg = False
                            Exit For
                        End If
                    End If
                Next
                
                'ﾒｯｾｰｼﾞ設定
                If xErrFlg = True Then
                    agstrErrMstKbn(agErrCnt) = vMasterCD
                    agstrErrKomoku(agErrCnt) = vKoumokuNM
                    
                    'ﾒｯｾｰｼﾞ詳細文字列設定
                    xMsg = ""
                    For xIdx = 0 To UBound(strSplit)
                        If Left(strSplit(xIdx), 1) = "!" Then
                            If xMsg = "" Then
                                xMsg = Mid(strSplit(xIdx), 2) & "桁"
                            Else
                                xMsg = xMsg & ", " & Mid(strSplit(xIdx), 2) & "桁"
                            End If
                            
                            If xIdx = 0 Then
                                'ﾙｰﾌﾟ初回のみ、後半文字列を登録
                                If UBound(strSplit) > 0 Then
                                    xMsg2 = "のいずれかの数値で登録してください。"
                                Else
                                    xMsg2 = "の数値で登録してください。"
                                End If
                            End If
                        Else
                            If xMsg = "" Then
                                xMsg = strSplit(xIdx) & "桁"
                            Else
                                xMsg = xMsg & ", " & strSplit(xIdx) & "桁"
                            End If
                            
                            If xIdx = 0 Then
                                'ﾙｰﾌﾟ初回のみ、後半文字列を登録
                                xMsg2 = "以内の文字数で登録してください。"
                            End If
                        End If
                    Next
                    
                    agstrErrNaiyo(agErrCnt) = xMsg & xMsg2
        
                    If vMasterCD <> 0 Then
                        agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & "(" & xChkData(1, xCnt) & ")"
                    End If
                    'ｴﾗｰｶｳﾝﾄ
                    agErrCnt = agErrCnt + 1
                End If
            End If
        Next
    End Select

    '正常終了
    afChkKetaOther = True
    Exit Function
    
ErrorHandler:

End Function
    
Private Function afChkHissuJoken( _
        ByVal vKoumokuNM As String, _
        ByVal vTblNm As String, _
        ByVal vMasterCD, _
        ByVal vChkTaisyo As String) As Boolean
'************************************************************************
'*  関数名　　: afChkHissuJoken()
'*  機能概要　: 条件付必須ﾁｪｯｸ
'*  引数　　　: vKoumokuNM  項目名
'*      　　　: vTblNm      ﾃｰﾌﾞﾙ名
'*            : vChkTaisyo  ﾁｪｯｸ対象項目(ﾏｽﾀ項目管理内容)
'*      　　　: vMasterCd   ﾏｽﾀ識別ｺｰﾄﾞ
'*  戻り値　　: なし
'*  更新履歴　: 2010/01/07 新規作成  by 池松
'************************************************************************
    Dim xMoji As String
    Dim xIdx As Long
    Dim xSql As String
    Dim xChkData() As String
    Dim xKoumokuNm() As String
    Dim xData() As String
    Dim strSplit() As String

    'NOTE:ﾁｪｯｸ対象は、 必須条件ﾌﾗｸﾞがNOT NULLの項目
On Error GoTo ErrorHandler

    afChkHissuJoken = False
    
    '登録有無ﾁｪｯｸ対象ﾃﾞｰﾀ取得
    xSql = "SELECT "
    '取得項目ｶﾗﾑ名設定
    If InStr(vKoumokuNM, "：") <> 0 Or InStr(vKoumokuNM, "（") <> 0 Or InStr(vKoumokuNM, "）") <> 0 _
        Or InStr(vKoumokuNM, "＜") <> 0 Or InStr(vKoumokuNM, "＞") <> 0 Or InStr(vKoumokuNM, "/") <> 0 _
        Or InStr(vKoumokuNM, "・") <> 0 Or InStr(vKoumokuNM, "－") <> 0 Or InStr(vKoumokuNM, "、") <> 0 _
        Or InStr(vKoumokuNM, "＋") <> 0 Then
        xSql = xSql & "W" & vTblNm & ".[" & vKoumokuNM & "]"
    Else
        xSql = xSql & "W" & vTblNm & "." & vKoumokuNM
    End If
    
    Select Case vMasterCD
    Case 1 'ITF情報
        xSql = xSql & ",ITFｺｰﾄﾞ As ｺｰﾄﾞ"
    Case 2 '内訳情報
        xSql = xSql & ",内訳商品のメーカープライベートコード As ｺｰﾄﾞ"
    Case 3 '画像情報
        xSql = xSql & ",画像区分 As ｺｰﾄﾞ"
    End Select
    
    xSql = xSql & " FROM "
    xSql = xSql & "W" & vTblNm
    xSql = xSql & " WHERE "
    xSql = xSql & "業者CD = " & agGyosyaCd & "AND "
    xSql = xSql & "メーカーコード = '" & agMakerCd & "' AND "
    xSql = xSql & "メーカープライベートコード = '" & agMakerPrvCd & "' AND "
    xSql = xSql & "共通商品コード = '" & agComItemCd & "' AND "
    xSql = xSql & "SESSIONID = '" & agstrSessionID & "' AND "
    xSql = xSql & "作成日時 = '" & agstrWkTime & "'"
    'sql実行
    Select Case cDaoSel2Mem(xSql, xChkData)
    Case SQL_NG
        GoTo ErrorHandler
    Case SQL_SUCCESS
        strSplit = Split(vChkTaisyo, ":")
        '必須条件項目名称取得(DB登録はｺｰﾄﾞ値なので)
        xSql = ""
        xSql = xSql & "SELECT 項目名,Replace(登録ﾃｰﾌﾞﾙ名, '_特定ﾕｰｻﾞ専用', '') AS 登録ﾃｰﾌﾞﾙ名"
        xSql = xSql & "  FROM (SELECT * FROM M_FDBﾏｽﾀ項目名管理 "
        If agTokuteiUserFlag Then
            xSql = xSql & "         UNION ALL "
            xSql = xSql & "        SELECT * FROM M_FDBﾏｽﾀ項目名管理_特定ﾕｰｻﾞ専用 "
        End If
        xSql = xSql & "       ) AS M_FDBﾏｽﾀ項目名管理"
        xSql = xSql & " WHERE ﾏｽﾀ識別CD = 0 "
        xSql = xSql & "   AND 項目連番 = " & strSplit(0)
        'sql実行
        Select Case cDaoSel2Mem(xSql, xKoumokuNm)
        Case SQL_NG
            GoTo ErrorHandler
        Case SQL_SUCCESS
            '必須条件項目ﾃﾞｰﾀ取得
            xSql = "SELECT "
            '取得項目ｶﾗﾑ名設定
            If InStr(xKoumokuNm(0, 0), "：") <> 0 Or InStr(xKoumokuNm(0, 0), "（") <> 0 Or InStr(xKoumokuNm(0, 0), "）") <> 0 _
                Or InStr(xKoumokuNm(0, 0), "＜") <> 0 Or InStr(xKoumokuNm(0, 0), "＞") <> 0 Or InStr(xKoumokuNm(0, 0), "/") <> 0 _
                Or InStr(xKoumokuNm(0, 0), "・") <> 0 Or InStr(xKoumokuNm(0, 0), "－") <> 0 Or InStr(xKoumokuNm(0, 0), "、") <> 0 _
                Or InStr(xKoumokuNm(0, 0), "＋") <> 0 Then
                xSql = xSql & "W" & xKoumokuNm(1, 0) & ".[" & xKoumokuNm(0, 0) & "]"
            Else
                xSql = xSql & "W" & xKoumokuNm(1, 0) & "." & xKoumokuNm(0, 0)
            End If
            xSql = xSql & " FROM "
            xSql = xSql & "W" & xKoumokuNm(1, 0)
            xSql = xSql & " WHERE "
            xSql = xSql & "業者CD = " & agGyosyaCd & "AND "
            xSql = xSql & "メーカーコード = '" & agMakerCd & "' AND "
            xSql = xSql & "メーカープライベートコード = '" & agMakerPrvCd & "' AND "
            xSql = xSql & "共通商品コード = '" & agComItemCd & "' AND "
            xSql = xSql & "SESSIONID = '" & agstrSessionID & "' AND "
            xSql = xSql & "作成日時 = '" & agstrWkTime & "'"
            'sql実行
            Select Case cDaoSel2Mem(xSql, xData)
            Case SQL_NG
                GoTo ErrorHandler
            Case SQL_SUCCESS
                '必須ﾁｪｯｸ
                If xData(0, 0) = strSplit(1) Then
                
                    For xIdx = 0 To UBound(xChkData, 2)
                
                        If IsNull(CStr(xChkData(0, xIdx))) Or CStr(xChkData(0, xIdx)) = "" Then
                        
                            'ﾒｯｾｰｼﾞ出力用項目(ﾘｽﾄの場合の表示用、「●●が××の場合…」)
                            xSql = "SELECT ｺｰﾄﾞ名称 FROM M_FDBﾏｽﾀｺｰﾄﾞﾘｽﾄ "
                            xSql = xSql & "WHERE "
                            xSql = xSql & "ﾏｽﾀ識別CD = 0 AND "
                            xSql = xSql & "項目連番 = " & strSplit(0) & " AND "
                            xSql = xSql & "ｺｰﾄﾞ値 = '" & strSplit(1) & "' "
                            'sql実行
                            Select Case cDaoSel2Mem(xSql, xData)
                            Case SQL_NG
                                GoTo ErrorHandler
                            Case SQL_DATA_NONE
                                agstrErrNaiyo(agErrCnt) = xKoumokuNm(0, 0) & "が「" & strSplit(1) & "」の場合、登録してください。"
                            Case SQL_SUCCESS
                                agstrErrNaiyo(agErrCnt) = xKoumokuNm(0, 0) & "が「" & strSplit(1) & "：" & _
                                                          xData(0, 0) & "」の場合、登録してください。"
                            End Select
                        
                            agstrErrMstKbn(agErrCnt) = vMasterCD
                            agstrErrKomoku(agErrCnt) = vKoumokuNM
                            If vMasterCD <> 0 Then
                                agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & "(" & xChkData(1, xIdx) & ")"
                            End If
                            'ｴﾗｰｶｳﾝﾄ
                            agErrCnt = agErrCnt + 1
                            
                        End If
                    Next
                End If
            End Select
        End Select
    End Select
    
    '正常終了
    afChkHissuJoken = True
    Exit Function

ErrorHandler:

End Function

Public Function afIrregularChk(ByVal vFlg As String) As Boolean
'************************************************************************
'*  関数名　　: afIrregularChk()
'*  機能概要　: 各ｲﾚｷﾞｭﾗｰﾁｪｯｸ(ﾒｲﾝ)
'*  引数　　　: vFlg : 呼出し元判定ﾌﾗｸﾞ
'*  戻り値　　: なし
'*  更新履歴　: 2010/01/08 新規作成  by 池松
'*  更新履歴　: 2010/06/22 商品情報登録バグ修正  by 宮本
'*          　: 2010/07/01 Rev 10.7.1 テーブル/項目追加対応  by M.Iiduka
'*            : 2014/05/08 Rev 14.4.24 食の安心１次対応 (DB項目追加他) by 鶴田
'*            : 2019/11/26 Rev 19.11.20 No.19_036  食の安心改修(s-971)by 川浪
'************************************************************************
    Dim xSql As String
    Dim xITF() As String
    Dim xIdx As Long
    Dim xChkResult As String

On Error GoTo ErrorHandler
    
    afIrregularChk = False
    
    '初期値設定
    xChkResult = ""
    

' ---------------------- ●●商品情報 基本●● Start ----------------------
    xSql = "SELECT WM_FDB商品情報_商品基本他.メーカーコード, WM_FDB商品情報_商品基本他.メーカープライベートコード, "            '1
    xSql = xSql & "WM_FDB商品情報_商品基本他.共通商品コード, メーカーコード区分, 情報提供者ＧＬＮ, 情報受領者ＧＬＮ, "          '5
    xSql = xSql & "[メーカーコード（代表メーカーコード）], ＧＴＩＮ, 次下位層ＧＴＩＮ, 次下位層アイテム数, 最下位層ＧＴＩＮ, "  '10
    xSql = xSql & "以前のＧＴＩＮ, [ＪＩＣＦＳコード（標準分類）], [GPC（グローバル商品分類コード）], 同一JAN存在数, "          '14
    xSql = xSql & "商品コード種別, ソースマーキングの有無, [標準・短縮識別区分], [単品（個装）・集合包装識別区分], "            '18
    xSql = xSql & "内訳レコードの有無区分, 内訳レコード登録完了フラグ, 商品種別識別区分, [単品（個装）入数], "                  '22
    xSql = xSql & "内容量, 内容量単位コード, [容器形態コード（内容物容器形態）], [容器形態コード（外装容器形態）], "            '26
    xSql = xSql & "保存時温度帯区分, [保存時最高温度（℃）（メーカー）], [保存時最低温度（℃）（メーカー）], "                  '29
    xSql = xSql & "[賞味・消費区分], 品質保証期間値, 品質保証期間単位コード, [商品サイズ＜幅＞], [商品サイズ＜高さ＞], "        '34
    xSql = xSql & "[商品サイズ＜奥行＞], [商品サイズ単位], 総重量, 総重量単位コード, 固形量, 固形量単位コード, "                '40
    xSql = xSql & "容積, [商品特徴（フル）], [商品特徴（概要）], [商品特徴（短）], 輸入国産区分, 登録内容区分, "                '46
    xSql = xSql & "関連商品区分, 関連商品共通商品コード, 関連商品プライベートコード, [PB/NB分類コード], 販売エリア, "           '51
    xSql = xSql & "販売チャンネル, 内訳商品数, [内包商品コード（プライベートコード）], [内包商品コード（共通商品コード）], "    '55
    xSql = xSql & "[メーカー出荷単位（商品情報）], [店頭販売単位フラグ], [物流単位フラグ], [決済単位フラグ], "                  '59
    xSql = xSql & "販売対象国コード, 販売対象地域コード, [定貫/不定貫フラグ], [ＣＦ投入量], [取り扱い注意（危険物等）区分], "   '64
    xSql = xSql & "基本情報の更新日, メーカー発売日, メーカー終売日, 新規登録日付, 最新変更日付, 削除日付, 情報公開可能年月日, " '71
    xSql = xSql & "[メーカー名（正式メーカー名）], [メーカー名（正式メーカーカナ名）], [商品名－短縮メーカー名], "              '74
    xSql = xSql & "[商品カナ名－短縮メーカー名], [メーカー正式商品名], [メーカー正式商品名（カナ）], [商品名（漢字）], "        '78
    xSql = xSql & "[商品名・長], [商品名・短], [商品カナ名・長], [商品カナ名・短], レシート名, [ブランド名（漢字）], "          '84
    xSql = xSql & "[ブランド名（カナ）], [サブブランド名（漢字）], 商品グループ, 変更内容, [IF/DB登録許可区分], "               '89
    xSql = xSql & "ユニット容量, ユニット単位コード, 消費税区分, 消費税率, [tax agency code], メーカー希望小売価格区分, "       '95
    xSql = xSql & "メーカー希望小売価格本体総額区分, メーカー希望小売価格, 新価格, 希望小売価格切替日付, 新価格適用日, "        '100
    xSql = xSql & "空容器保証金単価, 空容器保証金単価切替日, 仕切価格, 二次卸価格, 三次卸価格, 倉入れ条件, 二次直送条件, "      '107
    xSql = xSql & "三次直送条件, 小売直送条件, 条件単位, [納価・条件情報の更新日], 酒類識別区分, 酒類分類, 単品容量, "          '114
    xSql = xSql & "アルコール分, ワインカラー, ワイン原産地, ワイン分類, エキス分, 製法品質表示コード, 製法品質内訳コード, "    '121
    xSql = xSql & "日本酒度, 酸度, 都道府県コード, 酒類味分類, 清酒麹米名, 清酒麹米歩合, 清酒掛米名, 清酒掛米歩合, "            '129
    xSql = xSql & "清酒濃淡度区分, 洋酒分類, 調理方法有無区分, 揚げる, 電子レンジ, フライパン, コンベクションオーブン, "        '136
    xSql = xSql & "湯煎, 蒸す, 煮る, オーブントースター, 自然解凍, 流水解凍, 冷蔵庫解凍, 希釈, "                                '144
    xSql = xSql & "業界カテゴリ分類, 原型バラ単位の重量規定, 原型バラ重量, [原型バラサイズ＜幅＞], [原型バラサイズ＜高さ＞], "  '149
    xSql = xSql & "[原型バラサイズ＜奥行＞], 原型バラの単品当たり入数目安, [召し上がり方・利用方法], 製造者名, 製造者住所, "    '154
    xSql = xSql & "製造者電話番号, 販売者名, 販売者住所, 販売者電話番号, 輸入者名, 輸入者住所, 輸入者電話番号, 加工者名, "      '162
    xSql = xSql & "加工者住所, 消費者問い合わせ先, 品質情報作成承認日, 品質保持剤の有無, [有機・特定栽培表示], "                '167
    xSql = xSql & "[警告・ＰＬ対応表示], 病者用食品, [妊産婦、授乳婦用調製粉乳], 乳幼児用調製粉乳, "                            '171
    xSql = xSql & "[えん下困難者用食品（高齢者用食品）], 特定保健用食品, 栄養機能食品, 特別用途食品等の商品コメント, "          '175
    xSql = xSql & "製造者のＰＬ保険加入内容, 製造工場のアレルゲンコンタミ注意喚起, 販売者のＰＬ保険加入内容, "                  '178
    xSql = xSql & "[品質系・栄養情報の更新日], [原材料（個別）], [原材料（個別）の配合比率], 製造工程図, 製造工程図_拡張子, "   '183
    xSql = xSql & "自社検査室の有無, 品質規格と管理基準, [品質規格と管理基準_拡張子], "                                         '186
    xSql = xSql & "[アレルギー物質：小麦], [アレルギー物質：そば], [アレルギー物質：卵], [アレルギー物質：乳], "                '190
    xSql = xSql & "[アレルギー物質：落花生], 推奨以下のアレルギー物質確認実施, [アレルギー物質：あわび], "                      '193
    xSql = xSql & "[アレルギー物質：いか], [アレルギー物質：いくら], [アレルギー物質：えび], [アレルギー物質：オレンジ], "      '197
    xSql = xSql & "[アレルギー物質：かに], [アレルギー物質：キウイフルーツ], [アレルギー物質：牛肉], [アレルギー物質：くるみ], "    '201
    xSql = xSql & "[アレルギー物質：さけ], [アレルギー物質：さば], [アレルギー物質：大豆], [アレルギー物質：鶏肉], "            '205
    xSql = xSql & "[アレルギー物質：豚肉], [アレルギー物質：まつたけ], [アレルギー物質：もも], [アレルギー物質：やまいも], "    '209
    xSql = xSql & "[アレルギー物質：りんご], [アレルギー物質：ゼラチン], [アレルギー物質：バナナ], [アレルギー物質：魚介類], "  '213
    xSql = xSql & "主原料の遺伝子組み換え区分, 主原料の遺伝子組み換え表示の有無, 主原料の遺伝子組み換え義務表示, "              '216
    xSql = xSql & "[計算用栄養成分：分析・計算単位], [計算用栄養成分：分析・計算区分（栄養表示基準５項目）], "                  '218
    xSql = xSql & "[計算用栄養成分：エネルギー（ｋｃａｌ）], [計算用栄養成分：たんぱく質（ｇ）], [計算用栄養成分：脂質（ｇ）], "    '221
    xSql = xSql & "[計算用栄養成分：炭水化物（ｇ）], [計算用栄養成分：ナトリウム（ｍｇ）], [計算用栄養成分：分析・計算区分（栄養表示基準５項目以外）], "    '224
    xSql = xSql & "[計算用栄養成分：灰分（ｇ）], [計算用栄養成分：カリウム（ｍｇ）], [計算用栄養成分：カルシウム（ｍｇ）], "    '227
    xSql = xSql & "[計算用栄養成分：マグネシウム（ｍｇ）], [計算用栄養成分：リン（ｍｇ）], [計算用栄養成分：鉄（ｍｇ）], "      '230
    xSql = xSql & "[計算用栄養成分：亜鉛（ｍｇ）], [計算用栄養成分：銅（ｍｇ）], [計算用栄養成分：マンガン（ｍｇ）], "          '233
    xSql = xSql & "[計算用栄養成分：ビタミンＡ（μｇ）], [計算用栄養成分：レチノール（μｇ）], [計算用栄養成分：α－カロテン（μｇ）], "    '236
    xSql = xSql & "[計算用栄養成分：β－カロテン（μｇ）], [計算用栄養成分：クリプトキサンチン（μｇ）], [計算用栄養成分：β－カロテン当量（μｇ）], "  '239
    xSql = xSql & "[計算用栄養成分：レチノール当量（μｇ）], [計算用栄養成分：ビタミンＤ（μｇ）], [計算用栄養成分：ビタミンＥ（ｍｇ）], "  '242
    xSql = xSql & "[計算用栄養成分：α－トコフェロール（ｍｇ）], [計算用栄養成分：β－トコフェロール（ｍｇ）], [計算用栄養成分：γ－トコフェロール（ｍｇ）], "  '245
    xSql = xSql & "[計算用栄養成分：δ－トコフェロール（ｍｇ）], [計算用栄養成分：ビタミンＫ（μｇ）], [計算用栄養成分：ビタミンＢ１（ｍｇ）], "    '248
    xSql = xSql & "[計算用栄養成分：ビタミンＢ２（ｍｇ）], [計算用栄養成分：ナイアシン（ｍｇ）], [計算用栄養成分：ビタミンＢ６（ｍｇ）], "  '251
    xSql = xSql & "[計算用栄養成分：ビタミンＢ１２（μｇ）], [計算用栄養成分：葉酸（μｇ）], [計算用栄養成分：パントテン酸（ｍｇ）], "  '254
    xSql = xSql & "[計算用栄養成分：ビタミンＣ（ｍｇ）], [計算用栄養成分：飽和脂肪酸（ｇ）], [計算用栄養成分：一価不飽和脂肪酸（ｇ）], "    '257
    xSql = xSql & "[計算用栄養成分：多価不飽和脂肪酸（ｇ）], [計算用栄養成分：コレステロール（ｍｇ）], [計算用栄養成分：水溶性食物繊維（ｇ）], "    '260
    xSql = xSql & "[計算用栄養成分：不水溶性食物繊維（ｇ）], [計算用栄養成分：食物繊維総量（ｇ）], [計算用栄養成分：糖質（ｇ）], "  '263
    xSql = xSql & "[計算用栄養成分：食塩相当量（ｇ）], [計算用栄養成分：ショ糖（ｇ）], [計算用栄養成分：クロム（μｇ）], "      '266
    xSql = xSql & "[計算用栄養成分：セレン（μｇ）], [計算用栄養成分：ヨウ素（μｇ）], [計算用栄養成分：ビオチン（μｇ）], "    '269
    xSql = xSql & "[計算用栄養成分：糖類（ｇ）], "                                                                              '270
    xSql = xSql & "[栄養成分表示の有無], 栄養成分強調表示, [表示栄養成分：分析・計算単位], [表示栄養成分：分析・計算区分], "    '274
    xSql = xSql & "[表示栄養成分：エネルギー], [表示栄養成分：たんぱく質], [表示栄養成分：脂質], [表示栄養成分：炭水化物], "    '278
    xSql = xSql & "[表示栄養成分：ナトリウム], [表示栄養成分：灰分], [表示栄養成分：カリウム], [表示栄養成分：カルシウム], "    '282
    xSql = xSql & "[表示栄養成分：マグネシウム], [表示栄養成分：リン], [表示栄養成分：鉄], [表示栄養成分：亜鉛], "              '286
    xSql = xSql & "[表示栄養成分：銅], [表示栄養成分：マンガン], [表示栄養成分：ビタミンＡ], [表示栄養成分：レチノール], "      '290
    xSql = xSql & "[表示栄養成分：α－カロテン], [表示栄養成分：β－カロテン], [表示栄養成分：クリプトキサンチン], "            '293
    xSql = xSql & "[表示栄養成分：β－カロテン当量], [表示栄養成分：レチノール当量], [表示栄養成分：ビタミンＤ], "              '296
    xSql = xSql & "[表示栄養成分：ビタミンＥ], [表示栄養成分：α－トコフェロール], [表示栄養成分：β－トコフェロール], "        '299
    xSql = xSql & "[表示栄養成分：γ－トコフェロール], [表示栄養成分：δ－トコフェロール], [表示栄養成分：ビタミンＫ], "        '302
    xSql = xSql & "[表示栄養成分：ビタミンＢ１], [表示栄養成分：ビタミンＢ２], [表示栄養成分：ナイアシン], "                    '305
    xSql = xSql & "[表示栄養成分：ビタミンＢ６], [表示栄養成分：ビタミンＢ１２], [表示栄養成分：葉酸], "                        '308
    xSql = xSql & "[表示栄養成分：パントテン酸], [表示栄養成分：ビタミンＣ], [表示栄養成分：飽和脂肪酸], "                      '311
    xSql = xSql & "[表示栄養成分：一価不飽和脂肪酸], [表示栄養成分：多価不飽和脂肪酸], [表示栄養成分：コレステロール], "        '314
    xSql = xSql & "[表示栄養成分：水溶性食物繊維], [表示栄養成分：不溶性食物繊維], [表示栄養成分：食物繊維総量], "              '317
    xSql = xSql & "[表示栄養成分：糖質], [表示栄養成分：食塩相当量], [表示栄養成分：ショ糖], [表示栄養成分：クロム], "          '321
    xSql = xSql & "[表示栄養成分：セレン], [表示栄養成分：ヨウ素], [表示栄養成分：ビオチン], [表示栄養成分：糖類], "            '325
    xSql = xSql & "[容器材質表示の有無], [使用資材], [使用資材（部位名）], [製造年月日の表示有無], "                            '329
    xSql = xSql & "[賞味期限・消費期限の表示有無], 原産国コード, 原産国, 一括表示の有無, [一括表示：名称区分], "                '334
    xSql = xSql & "[一括表示：名称], [一括表示：原材料名], [一括表示：内容量], [内容量表示（カナ）], "                          '338
    xSql = xSql & "[一括表示：固形量], [一括表示：内容総量], [一括表示：保存方法], [一括表示：原料原産地名], "                  '342
    xSql = xSql & "[一括表示：使用上の注意], [一括表示：使用方法], [一括表示：殺菌方法], [一括表示：凍結前加熱の有無], "        '346
    xSql = xSql & "[一括表示：加熱調理の必要性], [一括表示：でん粉含有量], [一括表示：無脂乳固形分], "                          '349
    xSql = xSql & "[一括表示：乳脂肪分], [一括表示：期限], [一括表示：その他表示], 産地表示対象原材料の有無, "                  '353
    xSql = xSql & "産地表示対象原材料の名称, 産地表示対象原材料の産地, 対象原材料に占める表示産地原材料の割合, "                '356
    xSql = xSql & "販売者PL保険加入の有無, 製造者PL保険加入の有無, 工場名, 工場住所, 金属探知器の有無, [金属探知器（ＦＥ）], "  '362
    xSql = xSql & "[金属探知器（ＳＵＳ）], その他異物除去方法, ウエイトチェッカーの有無, アレルギー物質コンタミ可能性の有無,"   '366
    xSql = xSql & "[品質規格（検査項目）], [品質規格（管理基準）], [品質規格（検査頻度）], [製造工程図（文字）], "              '370
    xSql = xSql & "[米トレーサビリティ対象区分], [アレルギー物質：カシューナッツ], [アレルギー物質：ごま],[アレルギー物質：アーモンド] "  '374
    
    'FROM句
    xSql = xSql & "FROM WM_FDB商品情報_商品基本他 "
    xSql = xSql & agKihonSQL
    xSql = xSql & "WHERE "
    xSql = xSql & "WM_FDB商品情報_商品基本他.業者CD = " & agGyosyaCd & " "
    xSql = xSql & "AND WM_FDB商品情報_商品基本他.メーカーコード = '" & agMakerCd & "' "
    xSql = xSql & "AND WM_FDB商品情報_商品基本他.メーカープライベートコード = '" & agMakerPrvCd & "' "
    xSql = xSql & "AND WM_FDB商品情報_商品基本他.共通商品コード = '" & agComItemCd & "' "
    xSql = xSql & "AND WM_FDB商品情報_商品基本他.SESSIONID = '" & agstrSessionID & "' "
    xSql = xSql & "AND WM_FDB商品情報_商品基本他.作成日時 = '" & agstrWkTime & "'"
    
    'sql実行
    Select Case cDaoSel2Mem(xSql, agstrSyohinData())
    Case SQL_NG
        GoTo ErrorHandler
    Case SQL_SUCCESS
    
        '商品情報基本ｲﾚｷﾞｭﾗｰﾁｪｯｸ --- Start
        For xIdx = 0 To UBound(agstrSyohinData, 2)
        
            'ﾒｰｶｰｺｰﾄﾞ・ﾒｰｶｰｺｰﾄﾞ区分
            If agstrSyohinData(3, xIdx) = "1" Then
                If Len(agstrSyohinData(0, xIdx)) = "7" Then
                Else
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "メーカーコード"
                    agstrErrNaiyo(agErrCnt) = "メーカーコード区分が「1:7桁ＪＡＮメーカーコード」の場合、7桁のメーカーコードを登録してください。"
                    agErrCnt = agErrCnt + 1
                End If
            ElseIf agstrSyohinData(3, xIdx) = "2" Then
                If Len(agstrSyohinData(0, xIdx)) = "9" Then
                Else
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "メーカーコード"
                    agstrErrNaiyo(agErrCnt) = "メーカーコード区分が「2:9桁ＪＡＮメーカーコード」の場合、9桁のメーカーコードを登録してください。"
                    agErrCnt = agErrCnt + 1
                End If
            End If
            
            '共通商品コード/商品コード種別
            Select Case CStr(agstrSyohinData(15, xIdx)) '商品コード種別
            Case "0" '設定なし
                If agstrSyohinData(2, xIdx) = "0000000000000" Then
                Else
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "共通商品コード"
                    agstrErrNaiyo(agErrCnt) = "商品コード種別が「0:共通商品コードなし」の場合、13桁全て「0(ゼロ)」を登録してください。"
                    agErrCnt = agErrCnt + 1
                End If
            Case "1", "2" 'JAN/EAN
                If agstrSyohinData(17, xIdx) = "1" And CInt(Len(agstrSyohinData(2, xIdx))) <> 13 Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "共通商品コード"
                    agstrErrNaiyo(agErrCnt) = "商品コード種別が「1:JAN」または「2:EAN」で標準･短縮識別区分が「1:標準コード」の場合、13桁の共通商品コードを登録してください。"
                    agErrCnt = agErrCnt + 1
                End If
                If agstrSyohinData(17, xIdx) = "2" And CInt(Len(agstrSyohinData(2, xIdx))) <> 8 Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "共通商品コード"
                    agstrErrNaiyo(agErrCnt) = "商品コード種別が「1:JAN」または「2:EAN」で標準･短縮識別区分が「2:短縮コード」の場合、8桁の共通商品コードを登録してください。"
                    agErrCnt = agErrCnt + 1
                End If
            Case "3" 'UPC
                If agstrSyohinData(17, xIdx) = "1" And CInt(Len(agstrSyohinData(2, xIdx))) <> 12 Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "共通商品コード"
                    agstrErrNaiyo(agErrCnt) = "商品コード種別が「3:UPC」で標準･短縮識別区分が「1:標準コード」の場合、12桁の共通商品コードを登録してください。"
                    agErrCnt = agErrCnt + 1
                End If
                If agstrSyohinData(17, xIdx) = "2" And CInt(Len(agstrSyohinData(2, xIdx))) <> 8 Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "共通商品コード"
                    agstrErrNaiyo(agErrCnt) = "商品コード種別が「3:UPC」で標準･短縮識別区分が「2:短縮コード」の場合、8桁の共通商品コードを登録してください。"
                    agErrCnt = agErrCnt + 1
                End If
            End Select
            
            '標準･短縮識別区分
            If agstrSyohinData(15, xIdx) = "0" And agstrSyohinData(17, xIdx) <> "" Then
                agstrErrMstKbn(agErrCnt) = 0
                agstrErrKomoku(agErrCnt) = "標準･短縮識別区分"
                agstrErrNaiyo(agErrCnt) = "商品コード種別が「0:共通商品コード無し」の場合、当項目は選択できません。"
                agErrCnt = agErrCnt + 1
            End If
            If CStr(agstrSyohinData(15, xIdx)) <> "0" And _
                (agstrSyohinData(17, xIdx) = "0" Or agstrSyohinData(17, xIdx) = "") Then
                agstrErrMstKbn(agErrCnt) = 0
                agstrErrKomoku(agErrCnt) = "標準・短縮識別区分"
                agstrErrNaiyo(agErrCnt) = "商品コード種別が「0:共通商品コードなし」以外の場合、当項目を選択してください。"
                agErrCnt = agErrCnt + 1
            End If
            
            'JICFSコード
            xChkResult = afJICFSChk(agstrSyohinData(12, xIdx))
            If xChkResult = "NG" Then
                agstrErrMstKbn(agErrCnt) = 0
                agstrErrKomoku(agErrCnt) = "JICFSコード(標準分類)"
                agstrErrNaiyo(agErrCnt) = "登録されていないコードです。参照ボタンより選択してください。"
                agErrCnt = agErrCnt + 1
            ElseIf xChkResult = "ERROR" Then
                GoTo ErrorHandler
            End If
            
            '単品集合包装識別区分
            If agstrSyohinData(22, xIdx) = "1" Then
                If agstrSyohinData(18, xIdx) = "1" Or agstrSyohinData(18, xIdx) = "4" Then
                Else
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "単品(個装)･集合包装識別区分"
                    agstrErrNaiyo(agErrCnt) = "単品(個装)入数が「1」の場合、「1:単品(個装)」「4:セット(ギフト商品)」を選択してください。"
                    agErrCnt = agErrCnt + 1
                End If
            End If
            
            '内訳レコードの有無区分
            If agstrSyohinData(18, xIdx) = "4" Then
                If agstrSyohinData(19, xIdx) = "" Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "内訳レコードの有無区分"
                    agstrErrNaiyo(agErrCnt) = "単品(個装)･集合包装識別区分が「4:セット(ギフト商品)」の場合、内訳レコードの有無を選択してください。"
                    agErrCnt = agErrCnt + 1
                End If
            End If
            
            '単品（個装）入数
            If agstrSyohinData(22, xIdx) < "1" Then
                agstrErrMstKbn(agErrCnt) = 0
                agstrErrKomoku(agErrCnt) = "単品（個装）入数"
                agstrErrNaiyo(agErrCnt) = "単品（個装）入数を入力してください。"
                agErrCnt = agErrCnt + 1
            End If
            
            '内容量単位ｺｰﾄﾞ
            If agstrSyohinData(23, xIdx) = "" Or agstrSyohinData(23, xIdx) = "0" Then
            Else
                If agstrSyohinData(24, xIdx) = "" Or IsNull(agstrSyohinData(24, xIdx)) Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "内容量単位コード"
                    agstrErrNaiyo(agErrCnt) = "内容量が登録されている場合、選択してください。"
                    agErrCnt = agErrCnt + 1
                End If
            End If
            
            '2019/11/20 Add
            If agstrSyohinData(112, xIdx) = "0" And (agstrSyohinData(21, xIdx) = "1" Or agstrSyohinData(21, xIdx) = "4") And _
              ((agstrSyohinData(12, xIdx) >= "100000" And agstrSyohinData(12, xIdx) <= "199700") Or (agstrSyohinData(12, xIdx) >= "199702" And agstrSyohinData(12, xIdx) <= "199999")) And _
               agstrSyohinData(62, xIdx) = "1" Then
                If agstrSyohinData(24, xIdx) = "" Or IsNull(agstrSyohinData(24, xIdx)) Then
                   agstrErrMstKbn(agErrCnt) = 0
                   agstrErrKomoku(agErrCnt) = "内容量単位コード"
                   agstrErrNaiyo(agErrCnt) = "「酒類識別区分」が「0：当該ケースに酒類を含まない」、かつ、「商品種別識別区分」が「1：通常商品（市販用）」または、「4：業務用商品」、かつ"
                   agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & "「ＪＩＣＦＳコード（標準分類）」が「100000～199999（199701は除く）」、かつ、「定貫/不定貫フラグ」が「1：定貫」の場合、未入力はエラーとなります。"
                   agErrCnt = agErrCnt + 1
                End If
             End If


            
            '容器形態コード（内容物容器形態）
            If agstrSyohinData(25, xIdx) = "" Or agstrSyohinData(25, xIdx) = "0" Then
                If agstrSyohinData(18, xIdx) = "1" Or agstrSyohinData(18, xIdx) = "2" Or agstrSyohinData(18, xIdx) = "3" _
                    Or agstrSyohinData(18, xIdx) = "5" Or agstrSyohinData(18, xIdx) = "6" Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "容器形態コード（内容物容器形態）"
                    agstrErrNaiyo(agErrCnt) = "単品(個装)･集合包装識別区分が「1:単品(個装)」、「2:パック(中装)」、「3:ケース(外装)」、「5:梱(バンド掛・半裁品)」または「6：パレット」の場合、"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & "容器形態コード（内容物容器形態）を選択してください。"
                    agErrCnt = agErrCnt + 1
                End If
            End If
            
            '保存時最高温度(28)、最低温度(29)
            If (agstrSyohinData(28, xIdx) = "" Or IsNull(agstrSyohinData(28, xIdx))) Then
            Else
                If (agstrSyohinData(29, xIdx) = "" Or IsNull(agstrSyohinData(29, xIdx))) Then
                Else
                    If CLng(agstrSyohinData(28, xIdx)) < CLng(agstrSyohinData(29, xIdx)) Then
                        agstrErrMstKbn(agErrCnt) = 0
                        agstrErrKomoku(agErrCnt) = "保存時最低温度（℃）（メーカー）"
                        agstrErrNaiyo(agErrCnt) = "最低温度が最高温度より高く入力されています。"
                        agErrCnt = agErrCnt + 1
                    End If
                End If
            End If
            
            
            '品質保証期間単位コード
            If agstrSyohinData(31, xIdx) = "0" Or agstrSyohinData(31, xIdx) = "" Then
            Else
                'agstrSyohinData(311, xIdx) = "1" の場合、必須のｴﾗｰﾒｯｾｰｼﾞが出るので、重複しないようにする
                If agstrSyohinData(311, xIdx) <> "1" Then
                    If agstrSyohinData(32, xIdx) = "" Or IsNull(agstrSyohinData(32, xIdx)) Then
                        agstrErrMstKbn(agErrCnt) = 0
                        agstrErrKomoku(agErrCnt) = "品質保証期間単位コード"
                        agstrErrNaiyo(agErrCnt) = "品質保証期間値が登録されている場合、選択してください。"
                        agErrCnt = agErrCnt + 1
                    End If
                End If
            End If
            
            
            '商品ｻｲｽﾞ(幅・奥行・高さ)、総重量
            If ((agstrSyohinData(21, xIdx) = "1" Or agstrSyohinData(21, xIdx) = "4") And (agstrSyohinData(62, xIdx) = "1" Or Trim(agstrSyohinData(62, xIdx)) = "")) Then
                '商品ｻｲｽﾞ・幅
                If agstrSyohinData(33, xIdx) = "" Or agstrSyohinData(33, xIdx) = "0" Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "商品サイズ＜幅＞"
                    If agstrSyohinData(21, xIdx) = "1" Then
                        agstrErrNaiyo(agErrCnt) = "商品種別識別区分が「1:通常商品」の場合、0(ゼロ)より大きいサイズを入力してください。"
                    ElseIf agstrSyohinData(21, xIdx) = "4" Then
                        agstrErrNaiyo(agErrCnt) = "商品種別識別区分が「4:業務用商品」かつ定貫/不定貫フラグが「1:定貫」の場合、0(ゼロ)より大きいサイズを入力してください。。"
                    End If
                    agErrCnt = agErrCnt + 1
                End If
                
                '商品ｻｲｽﾞ・高さ
                If agstrSyohinData(34, xIdx) = "" Or agstrSyohinData(34, xIdx) = "0" Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "商品サイズ＜高さ＞"
                    If agstrSyohinData(21, xIdx) = "1" Then
                        agstrErrNaiyo(agErrCnt) = "商品種別識別区分が「1:通常商品」の場合、0(ゼロ)より大きいサイズを入力してください。"
                    ElseIf agstrSyohinData(21, xIdx) = "4" Then
                        agstrErrNaiyo(agErrCnt) = "商品種別識別区分が「4:業務用商品」かつ定貫/不定貫フラグが「1:定貫」の場合、0(ゼロ)より大きいサイズを入力してください。"
                    End If
                    agErrCnt = agErrCnt + 1
                End If
                
                '商品ｻｲｽﾞ・奥行
                If agstrSyohinData(35, xIdx) = "" Or agstrSyohinData(35, xIdx) = "0" Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "商品サイズ＜奥行＞"
                    If agstrSyohinData(21, xIdx) = "1" Then
                        agstrErrNaiyo(agErrCnt) = "商品種別識別区分が「1:通常商品」の場合、0(ゼロ)より大きいサイズを入力してください。"
                    ElseIf agstrSyohinData(21, xIdx) = "4" Then
                        agstrErrNaiyo(agErrCnt) = "商品種別識別区分が「4:業務用商品」かつ定貫/不定貫フラグが「1:定貫」の場合、0(ゼロ)より大きいサイズを入力してください。"
                    End If
                    agErrCnt = agErrCnt + 1
                End If
                
                '総重量
                If agstrSyohinData(37, xIdx) = "" Or agstrSyohinData(37, xIdx) = "0" Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "総重量"
                    If agstrSyohinData(21, xIdx) = "1" Then
                        agstrErrNaiyo(agErrCnt) = "商品種別識別区分が「1:通常商品」の場合、0(ゼロ)より大きい総重量を入力してください。"
                    ElseIf agstrSyohinData(21, xIdx) = "4" Then
                        agstrErrNaiyo(agErrCnt) = "商品種別識別区分が「4:業務用商品」かつ定貫/不定貫フラグが「1:定貫」の場合、0(ゼロ)より大きい総重量を入力してください。"
                    End If
                    agErrCnt = agErrCnt + 1
                End If
            End If
            
            '商品ｻｲｽﾞ単位
            If (agstrSyohinData(33, xIdx) <> "0" And Trim(agstrSyohinData(33, xIdx)) <> "") _
                    Or (agstrSyohinData(34, xIdx) <> "0" And Trim(agstrSyohinData(34, xIdx)) <> "") _
                    Or (agstrSyohinData(35, xIdx) <> "0" And Trim(agstrSyohinData(35, xIdx)) <> "") Then
                If agstrSyohinData(36, xIdx) = "" Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "商品サイズ単位"
                    agstrErrNaiyo(agErrCnt) = "商品サイズ(幅、高さ、奥行)が登録されている場合、選択してください。"
                    agErrCnt = agErrCnt + 1
                End If
            End If
            
            '総重量単位コード
            If agstrSyohinData(37, xIdx) = "" Or IsNull(agstrSyohinData(37, xIdx)) Then
                agstrSyohinData(37, xIdx) = 0
            End If
            If CCur(agstrSyohinData(37, xIdx)) > 0 And (agstrSyohinData(38, xIdx) = "" Or IsNull(agstrSyohinData(38, xIdx))) Then
                agstrErrMstKbn(agErrCnt) = 0
                agstrErrKomoku(agErrCnt) = "総重量単位コード"
                agstrErrNaiyo(agErrCnt) = "総重量が登録されている場合、選択してください。"
                agErrCnt = agErrCnt + 1
            End If
            
            '固形量単位コード
            If agstrSyohinData(39, xIdx) = "" Or IsNull(agstrSyohinData(39, xIdx)) Then
                agstrSyohinData(39, xIdx) = 0
            End If
            If CCur(agstrSyohinData(39, xIdx)) > 0 And (agstrSyohinData(40, xIdx) = "" Or IsNull(agstrSyohinData(40, xIdx))) Then
                agstrErrMstKbn(agErrCnt) = 0
                agstrErrKomoku(agErrCnt) = "固形量単位コード"
                agstrErrNaiyo(agErrCnt) = "固形量が登録されている場合、選択してください。"
                agErrCnt = agErrCnt + 1
            End If
            
            '内包商品コード（プライベートコード）
'            If Left(agstrSyohinData(54, xIdx), 1) = "0" Then
'                agstrErrMstKbn(agErrCnt) = 0
'                agstrErrKomoku(agErrCnt) = "内包商品コード（プライベートコード）"
'                agstrErrNaiyo(agErrCnt) = "前「0（ゼロ）」編集はせず、左詰で登録してください。"
'                agErrCnt = agErrCnt + 1
'            End If
            If agstrSyohinData(54, xIdx) = "" Or IsNull(agstrSyohinData(54, xIdx)) Then
                If agstrSyohinData(18, xIdx) = "2" Or agstrSyohinData(18, xIdx) = "3" _
                    Or agstrSyohinData(18, xIdx) = "5" Or agstrSyohinData(18, xIdx) = "6" Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "内包商品コード（プライベートコード）"
                    agstrErrNaiyo(agErrCnt) = "前「0（ゼロ）」編集はせず、左詰で登録してください。"
                    agstrErrNaiyo(agErrCnt) = "単品(個装)･集合包装識別区分が「2:パック(中装)」、「3:ケース(外装)」、「5:梱(バンド掛・半裁品)」または「6：パレット」の場合、"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & "内包商品コード（プライベートコード）を選択してください。"
                    agErrCnt = agErrCnt + 1
                End If
            End If
            
            '内包商品コード（共通商品コード）
'            If Left(agstrSyohinData(55, xIdx), 1) = "0" Then
'                agstrErrMstKbn(agErrCnt) = 0
'                agstrErrKomoku(agErrCnt) = "内包商品コード（共通商品コード）"
'                agstrErrNaiyo(agErrCnt) = "前「0（ゼロ）」編集はせず、左詰で登録してください。"
'                agErrCnt = agErrCnt + 1
'            End If
            If agstrSyohinData(55, xIdx) = "" Or IsNull(agstrSyohinData(55, xIdx)) Then
                If agstrSyohinData(18, xIdx) = "2" Or agstrSyohinData(18, xIdx) = "3" _
                    Or agstrSyohinData(18, xIdx) = "5" Or agstrSyohinData(18, xIdx) = "6" Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "内包商品コード（共通商品コード）"
                    agstrErrNaiyo(agErrCnt) = "前「0（ゼロ）」編集はせず、左詰で登録してください。"
                    agstrErrNaiyo(agErrCnt) = "単品(個装)･集合包装識別区分が「2:パック(中装)」、「3:ケース(外装)」、「5:梱(バンド掛・半裁品)」または「6：パレット」の場合、"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & "内包商品コード（共通商品コード）を選択してください。"
                    agErrCnt = agErrCnt + 1
                End If
            End If
            
            'メーカー発売日・メーカー終売日
            If (agstrSyohinData(66, xIdx) = "" Or IsNull(agstrSyohinData(66, xIdx))) Then
            Else
                If (agstrSyohinData(67, xIdx) = "" Or IsNull(agstrSyohinData(67, xIdx))) Then
                Else
                    If agstrSyohinData(66, xIdx) > agstrSyohinData(67, xIdx) Then
                        agstrErrMstKbn(agErrCnt) = 0
                        agstrErrKomoku(agErrCnt) = "メーカー発売日"
                        agstrErrNaiyo(agErrCnt) = "メーカー発売日がメーカー終売日より後の日付で入力されています。"
                        agErrCnt = agErrCnt + 1
                    End If
                End If
            End If
            
            'ユニット単位ｺｰﾄﾞ
            If agstrSyohinData(90, xIdx) = "" Or agstrSyohinData(90, xIdx) = "0" Then
            Else
                If agstrSyohinData(91, xIdx) = "" Or IsNull(agstrSyohinData(91, xIdx)) Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "ユニット単位コード"
                    agstrErrNaiyo(agErrCnt) = "ユニット容量が登録されている場合、選択してください。"
                    agErrCnt = agErrCnt + 1
                End If
            End If
            
            'メーカー希望小売価格本体総額区分
            Dim xKouriKakaku
            xKouriKakaku = agstrSyohinData(97, xIdx)
            If agstrSyohinData(97, xIdx) = "" Or IsNull(agstrSyohinData(97, xIdx)) Then
                xKouriKakaku = 0
            End If
            If (agstrSyohinData(96, xIdx) = "" Or IsNull(agstrSyohinData(96, xIdx))) And CCur(xKouriKakaku) > 0 Then
                agstrErrMstKbn(agErrCnt) = 0
                agstrErrKomoku(agErrCnt) = "メーカー希望小売価格本体総額区分"
                agstrErrNaiyo(agErrCnt) = "メーカー希望小売価格が１以上の場合、選択してください。"
                agErrCnt = agErrCnt + 1
            End If
            
            'メーカー希望小売価格
            If (agstrSyohinData(97, xIdx) = "" Or IsNull(agstrSyohinData(97, xIdx))) And agstrSyohinData(21, xIdx) = "1" Then
                agstrErrMstKbn(agErrCnt) = 0
                agstrErrKomoku(agErrCnt) = "メーカー希望小売価格"
                agstrErrNaiyo(agErrCnt) = "商品種別識別区分「1:通常商品」を登録する場合、「メーカー希望小売価格」を登録してください。"
                agErrCnt = agErrCnt + 1
            End If
            
            '関連商品共通商品コード
            If agstrSyohinData(47, xIdx) = "2" Or agstrSyohinData(47, xIdx) = "3" Then
                If Len(agstrSyohinData(48, xIdx)) = 8 Or Len(agstrSyohinData(48, xIdx)) = 12 Or Len(agstrSyohinData(48, xIdx)) = 13 Then
                Else
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "関連商品共通商品コード"
                    agstrErrNaiyo(agErrCnt) = "関連商品区分が「2:併売」「3:終売」の場合、8桁もしくは12桁もしくは13桁の関連商品共通商品コードを登録してください。"
                    agErrCnt = agErrCnt + 1
                End If
            End If

            '調理方法有無区分
            If agstrSyohinData(21, xIdx) = "4" And Not (agstrSyohinData(132, xIdx) <> "") Then
                agstrErrMstKbn(agErrCnt) = 0
                agstrErrKomoku(agErrCnt) = "調理方法有無区分"
                agstrErrNaiyo(agErrCnt) = "商品種別識別区分「4:業務用商品」を登録する場合、「調理方法有無区分」を登録してください。"
                agErrCnt = agErrCnt + 1
            End If
            If agstrSyohinData(132, xIdx) = "0" Then
                If agstrSyohinData(133, xIdx) = "1" Or agstrSyohinData(134, xIdx) = "1" Or agstrSyohinData(135, xIdx) = "1" Or _
                   agstrSyohinData(136, xIdx) = "1" Or agstrSyohinData(137, xIdx) = "1" Or agstrSyohinData(138, xIdx) = "1" Or _
                   agstrSyohinData(139, xIdx) = "1" Or agstrSyohinData(140, xIdx) = "1" Or agstrSyohinData(141, xIdx) = "1" Or _
                   agstrSyohinData(142, xIdx) = "1" Or agstrSyohinData(143, xIdx) = "1" Or agstrSyohinData(144, xIdx) = "1" Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "調理方法有無区分"
                    agstrErrNaiyo(agErrCnt) = "「揚げる」～「希釈」に「該当有り」の項目が存在します。"
                    agErrCnt = agErrCnt + 1
                End If
            ElseIf agstrSyohinData(132, xIdx) = "1" Then
                If agstrSyohinData(133, xIdx) = "" And agstrSyohinData(134, xIdx) = "" And agstrSyohinData(135, xIdx) = "" And _
                   agstrSyohinData(136, xIdx) = "" And agstrSyohinData(137, xIdx) = "" And agstrSyohinData(138, xIdx) = "" And _
                   agstrSyohinData(139, xIdx) = "" And agstrSyohinData(140, xIdx) = "" And agstrSyohinData(141, xIdx) = "" And _
                   agstrSyohinData(142, xIdx) = "" And agstrSyohinData(143, xIdx) = "" And agstrSyohinData(144, xIdx) = "" Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "調理方法有無区分"
                    agstrErrNaiyo(agErrCnt) = "「調理方法がある」を選択した場合、「揚げる」～「希釈」のいづれかは「該当有り」を選択してください。"
                    agErrCnt = agErrCnt + 1
                End If
            End If

            '酒類分類
            If agstrSyohinData(112, xIdx) = "1" And agstrSyohinData(18, xIdx) = "4" Then
                If agstrSyohinData(113, xIdx) <> "" Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "酒類分類"
                    agstrErrNaiyo(agErrCnt) = "酒類識別区分「1:酒類」かつ、単品(個装)･集合包装識別区分「4:セット(ギフト商品)」の場合、酒類分類は選択できません。"
                    agErrCnt = agErrCnt + 1
                End If
            ElseIf agstrSyohinData(112, xIdx) = "1" And agstrSyohinData(18, xIdx) <> "4" Then
                If agstrSyohinData(113, xIdx) = "" Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "酒類分類"
                    agstrErrNaiyo(agErrCnt) = "酒類識別区分「1:酒類」かつ、単品(個装)･集合包装識別区分「4:セット(ギフト商品)」以外の場合、酒類分類を選択してください。"
                    agErrCnt = agErrCnt + 1
                End If
            End If
            '2019/11/20 Add
            If agstrSyohinData(45, xIdx) = "3" Then
                If agstrSyohinData(113, xIdx) <> "410" And _
                   agstrSyohinData(113, xIdx) <> "415" And _
                   agstrSyohinData(113, xIdx) <> "417" And _
                   agstrSyohinData(113, xIdx) <> "450" And _
                   agstrSyohinData(113, xIdx) <> "455" And _
                   agstrSyohinData(113, xIdx) <> "457" Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "酒類分類"
                    agstrErrNaiyo(agErrCnt) = "「輸入国産区分」に「3：日本ワイン」を指定した場合、「酒類分類」に「410：果実酒」、「415：果実酒（発泡）」、「417：果実酒（発泡（本則））」、"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & " 「450：甘味果実酒」、「455：甘味果実酒（発泡）」、「457：甘味果実酒（発泡（本則））」以外は指定できません。 "
                    agErrCnt = agErrCnt + 1
                End If
            End If
            
            
            '単品容量
            If agstrSyohinData(112, xIdx) = "1" And agstrSyohinData(18, xIdx) = "4" Then
                If agstrSyohinData(114, xIdx) <> "0" Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "単品容量"
                    agstrErrNaiyo(agErrCnt) = "酒類識別区分「1:酒類」かつ、単品(個装)･集合包装識別区分「4:セット(ギフト商品)」の場合、単品容量は登録できません。"
                    agErrCnt = agErrCnt + 1
                End If
            ElseIf agstrSyohinData(112, xIdx) = "1" And agstrSyohinData(18, xIdx) <> "4" Then
                If agstrSyohinData(114, xIdx) = "0" Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "単品容量"
                    agstrErrNaiyo(agErrCnt) = "酒類識別区分「1:酒類」かつ、単品(個装)･集合包装識別区分「4:セット(ギフト商品)」以外の場合、単品容量を登録してください。"
                    agErrCnt = agErrCnt + 1
                End If
            End If
            
            'アルコール分
            If agstrSyohinData(112, xIdx) = "1" And agstrSyohinData(18, xIdx) = "4" Then
                If agstrSyohinData(115, xIdx) <> "0" Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "アルコール分"
                    agstrErrNaiyo(agErrCnt) = "酒類識別区分「1:酒類」かつ、単品(個装)･集合包装識別区分「4:セット(ギフト商品)」の場合、アルコール分は登録できません。"
                    agErrCnt = agErrCnt + 1
                End If
            ElseIf agstrSyohinData(112, xIdx) = "1" And agstrSyohinData(18, xIdx) <> "4" Then
                If agstrSyohinData(115, xIdx) = "0" Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "アルコール分"
                    agstrErrNaiyo(agErrCnt) = "酒類識別区分「1:酒類」かつ、単品(個装)･集合包装識別区分「4:セット(ギフト商品)」以外の場合、アルコール分を登録してください。"
                    agErrCnt = agErrCnt + 1
                End If
            End If
            
            '変更内容(項目がないため、FMP020の場合のみ実施する制御を入れる)
            If vFlg = P_CON_FLG_FMP020 Then
                If agstrSyohinData(46, xIdx) = "2" Or agstrSyohinData(46, xIdx) = "3" Then
                    If agstrSyohinData(88, xIdx) = "" Then
                        agstrErrMstKbn(agErrCnt) = 0
                        agstrErrKomoku(agErrCnt) = "変更内容"
                        agstrErrNaiyo(agErrCnt) = "登録内容区分が「2:リニューアル」または「3:特定目的商品」の場合、選択してください。"
                        agErrCnt = agErrCnt + 1
                    End If
                End If
            End If
            
            
            '使用資材
            If (agstrSyohinData(327, xIdx) = "" Or IsNull(agstrSyohinData(327, xIdx))) Then
            Else
                xChkResult = chkUseSource(agstrSyohinData(327, xIdx))
                If xChkResult = "NG" Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "使用資材"
                    agstrErrNaiyo(agErrCnt) = "リストに存在する項目、及び｢$｣のみ入力が可能です。"
                    agErrCnt = agErrCnt + 1
                ElseIf xChkResult = "ERROR" Then
                    GoTo ErrorHandler
                End If
            End If
'2014/05/08 Add Start
            '単品（個装）・集合包装識別区分
            If agstrSyohinData(18, xIdx) = "4" And _
               (agstrSyohinData(371, xIdx) <> "3" Or _
                IsNull(agstrSyohinData(371, xIdx))) Then
                agstrErrMstKbn(agErrCnt) = 0
                agstrErrKomoku(agErrCnt) = "米トレーサビリティ対象区分"
                agstrErrNaiyo(agErrCnt) = "単品（個装）・集合包装識別区分が「4：セット(ギフト商品)」の場合、「3：対象(セット品)」を選択してください。"
                agErrCnt = agErrCnt + 1
            End If
                    
            '商品種別識別区分
            If (agstrSyohinData(21, xIdx) = "1" Or _
                agstrSyohinData(21, xIdx) = "2" Or _
                agstrSyohinData(21, xIdx) = "4") And _
               (agstrSyohinData(371, xIdx) = "" Or _
                IsNull(agstrSyohinData(371, xIdx))) Then
                agstrErrMstKbn(agErrCnt) = 0
                agstrErrKomoku(agErrCnt) = "米トレーサビリティ対象区分"
                agstrErrNaiyo(agErrCnt) = "商品種別識別区分が「1：通常商品」「2：ギフト商品」「4：業務用商品」の場合、米トレーサビリティ対象区分を登録してください。"
                agErrCnt = agErrCnt + 1
            End If
'2014/05/08 Add End

'2019/11/20 Add Start
            '内容量
                If agstrSyohinData(112, xIdx) = "0" And (agstrSyohinData(21, xIdx) = "1" Or agstrSyohinData(21, xIdx) = "4") And _
                  ((agstrSyohinData(12, xIdx) >= "100000" And agstrSyohinData(12, xIdx) <= "199700") Or (agstrSyohinData(12, xIdx) >= "199702" And agstrSyohinData(12, xIdx) <= "199999")) And _
                   agstrSyohinData(62, xIdx) = "1" And _
                  (agstrSyohinData(24, xIdx) <> "666" And agstrSyohinData(24, xIdx) <> "777") Then
                    If agstrSyohinData(23, xIdx) = "" Or IsNull(agstrSyohinData(23, xIdx)) Then
                        agstrErrMstKbn(agErrCnt) = 0
                        agstrErrKomoku(agErrCnt) = "内容量"
                        agstrErrNaiyo(agErrCnt) = "「酒類識別区分」が「0：当該ケースに酒類を含まない」、かつ、「商品種別識別区分」が「1：通常商品（市販用）」または、「4：業務用商品」、かつ"
                        agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & "「ＪＩＣＦＳコード（標準分類）」が「100000～199999（199701は除く）」、かつ、「定貫/不定貫フラグ」が「1：定貫」の場合、未入力はエラーとなります。"
                        agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & "ただし、「内容量単位コード」が「666：内容量値なし」または「777：内容量後日登録」の場合は、未入力でも問題ありません。"
                        agErrCnt = agErrCnt + 1
                    End If
                End If
            
            '保存時温度帯区分
            If agstrSyohinData(12, xIdx) >= "100000" And agstrSyohinData(12, xIdx) <= "199999" Then
                If (agstrSyohinData(27, xIdx) = "" Or IsNull(agstrSyohinData(27, xIdx))) Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "保存時温度帯区分"
                    agstrErrNaiyo(agErrCnt) = "「ＪＩＣＦＳコード（標準分類）」が「100000～199999（酒類・加工食品限定）」の場合、未入力はエラーとなります。 "
                    agErrCnt = agErrCnt + 1
                End If
            End If

            '消費税区分
            If agstrSyohinData(92, xIdx) = "1" Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "消費税区分"
                    agstrErrNaiyo(agErrCnt) = "課税対象は2019年10月1日以降は指定できません。"
                    agErrCnt = agErrCnt + 1
            End If

            '原型バラ単位の重量規定
            If (agstrSyohinData(12, xIdx) >= "100000" And agstrSyohinData(12, xIdx) <= "199999") And _
               agstrSyohinData(21, xIdx) = "4" And agstrSyohinData(112, xIdx) = "0" Then
                If (agstrSyohinData(146, xIdx) = "" Or IsNull(agstrSyohinData(146, xIdx))) Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "原型バラ単位の重量規定"
                    agstrErrNaiyo(agErrCnt) = "「酒類識別区分」が「0：当該ケースに酒類を含まない」、かつ、「商品種別識別区分」が「4：業務用商品」、かつ、"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & " 「ＪＩＣＦＳコード（標準分類）」が「100000～199999（酒類・加工食品限定）」の場合、未入力はエラーとなります。 "
                    agErrCnt = agErrCnt + 1
                End If
            End If

            '召し上がり方・利用方法
            If agstrSyohinData(112, xIdx) = "0" And (agstrSyohinData(21, xIdx) = "1" Or agstrSyohinData(21, xIdx) = "4") And _
              ((agstrSyohinData(12, xIdx) >= "100000" And agstrSyohinData(12, xIdx) <= "199700") Or (agstrSyohinData(12, xIdx) >= "199702" And agstrSyohinData(12, xIdx) <= "199999")) Then
                If agstrSyohinData(152, xIdx) = "" Or IsNull(agstrSyohinData(152, xIdx)) Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "召し上がり方・利用方法"
                    agstrErrNaiyo(agErrCnt) = "「酒類識別区分」が「0：当該ケースに酒類を含まない」、かつ、「商品種別識別区分」が「1：通常商品（市販用）」または、「4：業務用商品」、かつ"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & " 「ＪＩＣＦＳコード（標準分類）」が「100000～199999（199701は除く）」の場合、未入力はエラーとなります。  "
                    agErrCnt = agErrCnt + 1
                End If
            End If

            '製造者名
            If agstrSyohinData(112, xIdx) = "0" And (agstrSyohinData(21, xIdx) = "1" Or agstrSyohinData(21, xIdx) = "4") And _
              ((agstrSyohinData(12, xIdx) >= "100000" And agstrSyohinData(12, xIdx) <= "199700") Or (agstrSyohinData(12, xIdx) >= "199702" And agstrSyohinData(12, xIdx) <= "199999")) Then
                If agstrSyohinData(153, xIdx) = "" Or IsNull(agstrSyohinData(153, xIdx)) Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "製造者名"
                    agstrErrNaiyo(agErrCnt) = "「酒類識別区分」が「0：当該ケースに酒類を含まない」、かつ、「商品種別識別区分」が「1：通常商品（市販用）」または、「4：業務用商品」、かつ"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & " 「ＪＩＣＦＳコード（標準分類）」が「100000～199999（199701は除く）」の場合、未入力はエラーとなります。  "
                    agErrCnt = agErrCnt + 1
                End If
            End If

            '製造者住所
            If agstrSyohinData(112, xIdx) = "0" And (agstrSyohinData(21, xIdx) = "1" Or agstrSyohinData(21, xIdx) = "4") And _
              ((agstrSyohinData(12, xIdx) >= "100000" And agstrSyohinData(12, xIdx) <= "199700") Or (agstrSyohinData(12, xIdx) >= "199702" And agstrSyohinData(12, xIdx) <= "199999")) Then
                If agstrSyohinData(154, xIdx) = "" Or IsNull(agstrSyohinData(154, xIdx)) Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "製造者住所"
                    agstrErrNaiyo(agErrCnt) = "「酒類識別区分」が「0：当該ケースに酒類を含まない」、かつ、「商品種別識別区分」が「1：通常商品（市販用）」または、「4：業務用商品」、かつ"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & " 「ＪＩＣＦＳコード（標準分類）」が「100000～199999（199701は除く）」の場合、未入力はエラーとなります。  "
                    agErrCnt = agErrCnt + 1
                End If
            End If

            '製造者電話番号
            If agstrSyohinData(112, xIdx) = "0" And (agstrSyohinData(21, xIdx) = "1" Or agstrSyohinData(21, xIdx) = "4") And _
              ((agstrSyohinData(12, xIdx) >= "100000" And agstrSyohinData(12, xIdx) <= "199700") Or (agstrSyohinData(12, xIdx) >= "199702" And agstrSyohinData(12, xIdx) <= "199999")) Then
                If agstrSyohinData(155, xIdx) = "" Or IsNull(agstrSyohinData(155, xIdx)) Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "製造者電話番号"
                    agstrErrNaiyo(agErrCnt) = "「酒類識別区分」が「0：当該ケースに酒類を含まない」、かつ、「商品種別識別区分」が「1：通常商品（市販用）」または、「4：業務用商品」、かつ"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & " 「ＪＩＣＦＳコード（標準分類）」が「100000～199999（199701は除く）」の場合、未入力はエラーとなります。  "
                    agErrCnt = agErrCnt + 1
                End If
            End If

            '製造工場のアレルゲンコンタミ注意喚起
            If agstrSyohinData(112, xIdx) = "0" And (agstrSyohinData(21, xIdx) = "1" Or agstrSyohinData(21, xIdx) = "4") And _
              ((agstrSyohinData(12, xIdx) >= "100000" And agstrSyohinData(12, xIdx) <= "199700") Or (agstrSyohinData(12, xIdx) >= "199702" And agstrSyohinData(12, xIdx) <= "199999")) And _
               agstrSyohinData(62, xIdx) = "1" Then
                If agstrSyohinData(177, xIdx) = "" Or IsNull(agstrSyohinData(177, xIdx)) Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "製造工場のアレルゲンコンタミ注意喚起"
                    agstrErrNaiyo(agErrCnt) = "「酒類識別区分」が「0：当該ケースに酒類を含まない」、かつ、「商品種別識別区分」が「1：通常商品（市販用）」または、「4：業務用商品」、かつ"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & "「ＪＩＣＦＳコード（標準分類）」が「100000～199999（199701は除く）」、"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & "かつ、「定貫/不定貫フラグ」が「1：定貫」の場合、未入力はエラーとなります。"
                    agErrCnt = agErrCnt + 1
                End If
            End If

            '販売者名
            If agstrSyohinData(112, xIdx) = "0" And (agstrSyohinData(21, xIdx) = "1" Or agstrSyohinData(21, xIdx) = "4") And _
              ((agstrSyohinData(12, xIdx) >= "100000" And agstrSyohinData(12, xIdx) <= "199700") Or (agstrSyohinData(12, xIdx) >= "199702" And agstrSyohinData(12, xIdx) <= "199999")) Then
                If agstrSyohinData(156, xIdx) = "" Or IsNull(agstrSyohinData(156, xIdx)) Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "販売者名"
                    agstrErrNaiyo(agErrCnt) = "「酒類識別区分」が「0：当該ケースに酒類を含まない」、かつ、「商品種別識別区分」が「1：通常商品（市販用）」または、「4：業務用商品」、かつ"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & " 「ＪＩＣＦＳコード（標準分類）」が「100000～199999（199701は除く）」の場合、未入力はエラーとなります。  "
                    agErrCnt = agErrCnt + 1
                End If
            End If

            '販売者住所
            If agstrSyohinData(112, xIdx) = "0" And (agstrSyohinData(21, xIdx) = "1" Or agstrSyohinData(21, xIdx) = "4") And _
              ((agstrSyohinData(12, xIdx) >= "100000" And agstrSyohinData(12, xIdx) <= "199700") Or (agstrSyohinData(12, xIdx) >= "199702" And agstrSyohinData(12, xIdx) <= "199999")) Then
                If agstrSyohinData(157, xIdx) = "" Or IsNull(agstrSyohinData(157, xIdx)) Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "販売者住所"
                    agstrErrNaiyo(agErrCnt) = "「酒類識別区分」が「0：当該ケースに酒類を含まない」、かつ、「商品種別識別区分」が「1：通常商品（市販用）」または、「4：業務用商品」、かつ"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & " 「ＪＩＣＦＳコード（標準分類）」が「100000～199999（199701は除く）」の場合、未入力はエラーとなります。  "
                    agErrCnt = agErrCnt + 1
                End If
            End If

            '販売者電話番号
            If agstrSyohinData(112, xIdx) = "0" And (agstrSyohinData(21, xIdx) = "1" Or agstrSyohinData(21, xIdx) = "4") And _
              ((agstrSyohinData(12, xIdx) >= "100000" And agstrSyohinData(12, xIdx) <= "199700") Or (agstrSyohinData(12, xIdx) >= "199702" And agstrSyohinData(12, xIdx) <= "199999")) Then
                If agstrSyohinData(158, xIdx) = "" Or IsNull(agstrSyohinData(158, xIdx)) Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "販売者電話番号"
                    agstrErrNaiyo(agErrCnt) = "「酒類識別区分」が「0：当該ケースに酒類を含まない」、かつ、「商品種別識別区分」が「1：通常商品（市販用）」または、「4：業務用商品」、かつ"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & " 「ＪＩＣＦＳコード（標準分類）」が「100000～199999（199701は除く）」の場合、未入力はエラーとなります。  "
                    agErrCnt = agErrCnt + 1
                End If
            End If

            '輸入者名
            If agstrSyohinData(112, xIdx) = "0" And (agstrSyohinData(21, xIdx) = "1" Or agstrSyohinData(21, xIdx) = "4") And _
              ((agstrSyohinData(12, xIdx) >= "100000" And agstrSyohinData(12, xIdx) <= "199700") Or (agstrSyohinData(12, xIdx) >= "199702" And agstrSyohinData(12, xIdx) <= "199999")) Then
                If agstrSyohinData(159, xIdx) = "" Or IsNull(agstrSyohinData(159, xIdx)) Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "輸入者名"
                    agstrErrNaiyo(agErrCnt) = "「酒類識別区分」が「0：当該ケースに酒類を含まない」、かつ、「商品種別識別区分」が「1：通常商品（市販用）」または、「4：業務用商品」、かつ"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & " 「ＪＩＣＦＳコード（標準分類）」が「100000～199999（199701は除く）」の場合、未入力はエラーとなります。  "
                    agErrCnt = agErrCnt + 1
                End If
            End If

            '輸入者住所
            If agstrSyohinData(112, xIdx) = "0" And (agstrSyohinData(21, xIdx) = "1" Or agstrSyohinData(21, xIdx) = "4") And _
              ((agstrSyohinData(12, xIdx) >= "100000" And agstrSyohinData(12, xIdx) <= "199700") Or (agstrSyohinData(12, xIdx) >= "199702" And agstrSyohinData(12, xIdx) <= "199999")) Then
                If agstrSyohinData(160, xIdx) = "" Or IsNull(agstrSyohinData(160, xIdx)) Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "輸入者住所"
                    agstrErrNaiyo(agErrCnt) = "「酒類識別区分」が「0：当該ケースに酒類を含まない」、かつ、「商品種別識別区分」が「1：通常商品（市販用）」または、「4：業務用商品」、かつ"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & " 「ＪＩＣＦＳコード（標準分類）」が「100000～199999（199701は除く）」の場合、未入力はエラーとなります。  "
                    agErrCnt = agErrCnt + 1
                End If
            End If

            '輸入者電話番号
            If agstrSyohinData(112, xIdx) = "0" And (agstrSyohinData(21, xIdx) = "1" Or agstrSyohinData(21, xIdx) = "4") And _
              ((agstrSyohinData(12, xIdx) >= "100000" And agstrSyohinData(12, xIdx) <= "199700") Or (agstrSyohinData(12, xIdx) >= "199702" And agstrSyohinData(12, xIdx) <= "199999")) Then
                If agstrSyohinData(161, xIdx) = "" Or IsNull(agstrSyohinData(161, xIdx)) Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "輸入者電話番号"
                    agstrErrNaiyo(agErrCnt) = "「酒類識別区分」が「0：当該ケースに酒類を含まない」、かつ、「商品種別識別区分」が「1：通常商品（市販用）」または、「4：業務用商品」、かつ"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & " 「ＪＩＣＦＳコード（標準分類）」が「100000～199999（199701は除く）」の場合、未入力はエラーとなります。  "
                    agErrCnt = agErrCnt + 1
                End If
            End If

            '加工者名
            If agstrSyohinData(112, xIdx) = "0" And (agstrSyohinData(21, xIdx) = "1" Or agstrSyohinData(21, xIdx) = "4") And _
              ((agstrSyohinData(12, xIdx) >= "100000" And agstrSyohinData(12, xIdx) <= "199700") Or (agstrSyohinData(12, xIdx) >= "199702" And agstrSyohinData(12, xIdx) <= "199999")) Then
                If agstrSyohinData(162, xIdx) = "" Or IsNull(agstrSyohinData(162, xIdx)) Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "加工者名"
                    agstrErrNaiyo(agErrCnt) = "「酒類識別区分」が「0：当該ケースに酒類を含まない」、かつ、「商品種別識別区分」が「1：通常商品（市販用）」または、「4：業務用商品」、かつ"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & " 「ＪＩＣＦＳコード（標準分類）」が「100000～199999（199701は除く）」の場合、未入力はエラーとなります。  "
                    agErrCnt = agErrCnt + 1
                End If
            End If

            '加工者住所
            If agstrSyohinData(112, xIdx) = "0" And (agstrSyohinData(21, xIdx) = "1" Or agstrSyohinData(21, xIdx) = "4") And _
              ((agstrSyohinData(12, xIdx) >= "100000" And agstrSyohinData(12, xIdx) <= "199700") Or (agstrSyohinData(12, xIdx) >= "199702" And agstrSyohinData(12, xIdx) <= "199999")) Then
                If agstrSyohinData(163, xIdx) = "" Or IsNull(agstrSyohinData(163, xIdx)) Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "加工者住所"
                    agstrErrNaiyo(agErrCnt) = "「酒類識別区分」が「0：当該ケースに酒類を含まない」、かつ、「商品種別識別区分」が「1：通常商品（市販用）」または、「4：業務用商品」、かつ"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & " 「ＪＩＣＦＳコード（標準分類）」が「100000～199999（199701は除く）」の場合、未入力はエラーとなります。  "
                    agErrCnt = agErrCnt + 1
                End If
            End If

            'アレルギー物質：小麦
            If agstrSyohinData(112, xIdx) = "0" And (agstrSyohinData(21, xIdx) = "1" Or agstrSyohinData(21, xIdx) = "4") And _
              ((agstrSyohinData(12, xIdx) >= "100000" And agstrSyohinData(12, xIdx) <= "199700") Or (agstrSyohinData(12, xIdx) >= "199702" And agstrSyohinData(12, xIdx) <= "199999")) Then
                If agstrSyohinData(187, xIdx) = "0" Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "アレルギー物質：小麦"
                    agstrErrNaiyo(agErrCnt) = "「酒類識別区分」が「0：当該ケースに酒類を含まない」、かつ、「商品種別識別区分」が「1：通常商品（市販用）」または、「4：業務用商品」、かつ"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & " 「ＪＩＣＦＳコード（標準分類）」が「100000～199999（199701は除く）」の場合、未入力はエラーとなります。  "
                    agErrCnt = agErrCnt + 1
                End If
            End If

            'アレルギー物質：そば
            If agstrSyohinData(112, xIdx) = "0" And (agstrSyohinData(21, xIdx) = "1" Or agstrSyohinData(21, xIdx) = "4") And _
              ((agstrSyohinData(12, xIdx) >= "100000" And agstrSyohinData(12, xIdx) <= "199700") Or (agstrSyohinData(12, xIdx) >= "199702" And agstrSyohinData(12, xIdx) <= "199999")) Then
                If agstrSyohinData(188, xIdx) = "0" Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "アレルギー物質：そば"
                    agstrErrNaiyo(agErrCnt) = "「酒類識別区分」が「0：当該ケースに酒類を含まない」、かつ、「商品種別識別区分」が「1：通常商品（市販用）」または、「4：業務用商品」、かつ"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & " 「ＪＩＣＦＳコード（標準分類）」が「100000～199999（199701は除く）」の場合、未入力はエラーとなります。  "
                    agErrCnt = agErrCnt + 1
                End If
            End If

            'アレルギー物質：卵
            If agstrSyohinData(112, xIdx) = "0" And (agstrSyohinData(21, xIdx) = "1" Or agstrSyohinData(21, xIdx) = "4") And _
              ((agstrSyohinData(12, xIdx) >= "100000" And agstrSyohinData(12, xIdx) <= "199700") Or (agstrSyohinData(12, xIdx) >= "199702" And agstrSyohinData(12, xIdx) <= "199999")) Then
                If agstrSyohinData(189, xIdx) = "0" Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "アレルギー物質：卵"
                    agstrErrNaiyo(agErrCnt) = "「酒類識別区分」が「0：当該ケースに酒類を含まない」、かつ、「商品種別識別区分」が「1：通常商品（市販用）」または、「4：業務用商品」、かつ"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & " 「ＪＩＣＦＳコード（標準分類）」が「100000～199999（199701は除く）」の場合、未入力はエラーとなります。  "
                    agErrCnt = agErrCnt + 1
                End If
            End If

            'アレルギー物質：乳
            If agstrSyohinData(112, xIdx) = "0" And (agstrSyohinData(21, xIdx) = "1" Or agstrSyohinData(21, xIdx) = "4") And _
              ((agstrSyohinData(12, xIdx) >= "100000" And agstrSyohinData(12, xIdx) <= "199700") Or (agstrSyohinData(12, xIdx) >= "199702" And agstrSyohinData(12, xIdx) <= "199999")) Then
                If agstrSyohinData(190, xIdx) = "0" Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "アレルギー物質：乳"
                    agstrErrNaiyo(agErrCnt) = "「酒類識別区分」が「0：当該ケースに酒類を含まない」、かつ、「商品種別識別区分」が「1：通常商品（市販用）」または、「4：業務用商品」、かつ"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & " 「ＪＩＣＦＳコード（標準分類）」が「100000～199999（199701は除く）」の場合、未入力はエラーとなります。  "
                    agErrCnt = agErrCnt + 1
                End If
            End If

            'アレルギー物質：落花生
            If agstrSyohinData(112, xIdx) = "0" And (agstrSyohinData(21, xIdx) = "1" Or agstrSyohinData(21, xIdx) = "4") And _
              ((agstrSyohinData(12, xIdx) >= "100000" And agstrSyohinData(12, xIdx) <= "199700") Or (agstrSyohinData(12, xIdx) >= "199702" And agstrSyohinData(12, xIdx) <= "199999")) Then
                If agstrSyohinData(191, xIdx) = "0" Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "アレルギー物質：落花生"
                    agstrErrNaiyo(agErrCnt) = "「酒類識別区分」が「0：当該ケースに酒類を含まない」、かつ、「商品種別識別区分」が「1：通常商品（市販用）」または、「4：業務用商品」、かつ"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & " 「ＪＩＣＦＳコード（標準分類）」が「100000～199999（199701は除く）」の場合、未入力はエラーとなります。  "
                    agErrCnt = agErrCnt + 1
                End If
            End If

            'アレルギー物質：あわび
            If agstrSyohinData(112, xIdx) = "0" And (agstrSyohinData(21, xIdx) = "1" Or agstrSyohinData(21, xIdx) = "4") And _
              ((agstrSyohinData(12, xIdx) >= "100000" And agstrSyohinData(12, xIdx) <= "199700") Or (agstrSyohinData(12, xIdx) >= "199702" And agstrSyohinData(12, xIdx) <= "199999")) Then
                If agstrSyohinData(193, xIdx) = "0" Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "アレルギー物質：あわび"
                    agstrErrNaiyo(agErrCnt) = "「酒類識別区分」が「0：当該ケースに酒類を含まない」、かつ、「商品種別識別区分」が「1：通常商品（市販用）」または、「4：業務用商品」、かつ"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & " 「ＪＩＣＦＳコード（標準分類）」が「100000～199999（199701は除く）」の場合、未入力はエラーとなります。  "
                    agErrCnt = agErrCnt + 1
                End If
            End If

            'アレルギー物質：いか
            If agstrSyohinData(112, xIdx) = "0" And (agstrSyohinData(21, xIdx) = "1" Or agstrSyohinData(21, xIdx) = "4") And _
              ((agstrSyohinData(12, xIdx) >= "100000" And agstrSyohinData(12, xIdx) <= "199700") Or (agstrSyohinData(12, xIdx) >= "199702" And agstrSyohinData(12, xIdx) <= "199999")) Then
                If agstrSyohinData(194, xIdx) = "0" Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "アレルギー物質：いか"
                    agstrErrNaiyo(agErrCnt) = "「酒類識別区分」が「0：当該ケースに酒類を含まない」、かつ、「商品種別識別区分」が「1：通常商品（市販用）」または、「4：業務用商品」、かつ"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & " 「ＪＩＣＦＳコード（標準分類）」が「100000～199999（199701は除く）」の場合、未入力はエラーとなります。  "
                    agErrCnt = agErrCnt + 1
                End If
            End If

            'アレルギー物質：いくら
            If agstrSyohinData(112, xIdx) = "0" And (agstrSyohinData(21, xIdx) = "1" Or agstrSyohinData(21, xIdx) = "4") And _
              ((agstrSyohinData(12, xIdx) >= "100000" And agstrSyohinData(12, xIdx) <= "199700") Or (agstrSyohinData(12, xIdx) >= "199702" And agstrSyohinData(12, xIdx) <= "199999")) Then
                If agstrSyohinData(195, xIdx) = "0" Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "アレルギー物質：いくら"
                    agstrErrNaiyo(agErrCnt) = "「酒類識別区分」が「0：当該ケースに酒類を含まない」、かつ、「商品種別識別区分」が「1：通常商品（市販用）」または、「4：業務用商品」、かつ"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & " 「ＪＩＣＦＳコード（標準分類）」が「100000～199999（199701は除く）」の場合、未入力はエラーとなります。  "
                    agErrCnt = agErrCnt + 1
                End If
            End If

            'アレルギー物質：えび
            If agstrSyohinData(112, xIdx) = "0" And (agstrSyohinData(21, xIdx) = "1" Or agstrSyohinData(21, xIdx) = "4") And _
              ((agstrSyohinData(12, xIdx) >= "100000" And agstrSyohinData(12, xIdx) <= "199700") Or (agstrSyohinData(12, xIdx) >= "199702" And agstrSyohinData(12, xIdx) <= "199999")) Then
                If agstrSyohinData(196, xIdx) = "0" Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "アレルギー物質：えび"
                    agstrErrNaiyo(agErrCnt) = "「酒類識別区分」が「0：当該ケースに酒類を含まない」、かつ、「商品種別識別区分」が「1：通常商品（市販用）」または、「4：業務用商品」、かつ"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & " 「ＪＩＣＦＳコード（標準分類）」が「100000～199999（199701は除く）」の場合、未入力はエラーとなります。  "
                    agErrCnt = agErrCnt + 1
                End If
            End If

            'アレルギー物質：オレンジ
            If agstrSyohinData(112, xIdx) = "0" And (agstrSyohinData(21, xIdx) = "1" Or agstrSyohinData(21, xIdx) = "4") And _
              ((agstrSyohinData(12, xIdx) >= "100000" And agstrSyohinData(12, xIdx) <= "199700") Or (agstrSyohinData(12, xIdx) >= "199702" And agstrSyohinData(12, xIdx) <= "199999")) Then
                If agstrSyohinData(197, xIdx) = "0" Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "アレルギー物質：オレンジ"
                    agstrErrNaiyo(agErrCnt) = "「酒類識別区分」が「0：当該ケースに酒類を含まない」、かつ、「商品種別識別区分」が「1：通常商品（市販用）」または、「4：業務用商品」、かつ"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & " 「ＪＩＣＦＳコード（標準分類）」が「100000～199999（199701は除く）」の場合、未入力はエラーとなります。  "
                    agErrCnt = agErrCnt + 1
                End If
            End If

            'アレルギー物質：かに
            If agstrSyohinData(112, xIdx) = "0" And (agstrSyohinData(21, xIdx) = "1" Or agstrSyohinData(21, xIdx) = "4") And _
              ((agstrSyohinData(12, xIdx) >= "100000" And agstrSyohinData(12, xIdx) <= "199700") Or (agstrSyohinData(12, xIdx) >= "199702" And agstrSyohinData(12, xIdx) <= "199999")) Then
                If agstrSyohinData(198, xIdx) = "0" Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "アレルギー物質：かに"
                    agstrErrNaiyo(agErrCnt) = "「酒類識別区分」が「0：当該ケースに酒類を含まない」、かつ、「商品種別識別区分」が「1：通常商品（市販用）」または、「4：業務用商品」、かつ"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & " 「ＪＩＣＦＳコード（標準分類）」が「100000～199999（199701は除く）」の場合、未入力はエラーとなります。  "
                    agErrCnt = agErrCnt + 1
                End If
            End If

            'アレルギー物質：キウイフルーツ
            If agstrSyohinData(112, xIdx) = "0" And (agstrSyohinData(21, xIdx) = "1" Or agstrSyohinData(21, xIdx) = "4") And _
              ((agstrSyohinData(12, xIdx) >= "100000" And agstrSyohinData(12, xIdx) <= "199700") Or (agstrSyohinData(12, xIdx) >= "199702" And agstrSyohinData(12, xIdx) <= "199999")) Then
                If agstrSyohinData(199, xIdx) = "0" Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "アレルギー物質：キウイフルーツ"
                    agstrErrNaiyo(agErrCnt) = "「酒類識別区分」が「0：当該ケースに酒類を含まない」、かつ、「商品種別識別区分」が「1：通常商品（市販用）」または、「4：業務用商品」、かつ"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & " 「ＪＩＣＦＳコード（標準分類）」が「100000～199999（199701は除く）」の場合、未入力はエラーとなります。  "
                    agErrCnt = agErrCnt + 1
                End If
            End If

            'アレルギー物質：牛肉
            If agstrSyohinData(112, xIdx) = "0" And (agstrSyohinData(21, xIdx) = "1" Or agstrSyohinData(21, xIdx) = "4") And _
              ((agstrSyohinData(12, xIdx) >= "100000" And agstrSyohinData(12, xIdx) <= "199700") Or (agstrSyohinData(12, xIdx) >= "199702" And agstrSyohinData(12, xIdx) <= "199999")) Then
                If agstrSyohinData(200, xIdx) = "0" Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "アレルギー物質：牛肉"
                    agstrErrNaiyo(agErrCnt) = "「酒類識別区分」が「0：当該ケースに酒類を含まない」、かつ、「商品種別識別区分」が「1：通常商品（市販用）」または、「4：業務用商品」、かつ"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & " 「ＪＩＣＦＳコード（標準分類）」が「100000～199999（199701は除く）」の場合、未入力はエラーとなります。  "
                    agErrCnt = agErrCnt + 1
                End If
            End If

            'アレルギー物質：くるみ
            If agstrSyohinData(112, xIdx) = "0" And (agstrSyohinData(21, xIdx) = "1" Or agstrSyohinData(21, xIdx) = "4") And _
              ((agstrSyohinData(12, xIdx) >= "100000" And agstrSyohinData(12, xIdx) <= "199700") Or (agstrSyohinData(12, xIdx) >= "199702" And agstrSyohinData(12, xIdx) <= "199999")) Then
                If agstrSyohinData(201, xIdx) = "0" Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "アレルギー物質：くるみ"
                    agstrErrNaiyo(agErrCnt) = "「酒類識別区分」が「0：当該ケースに酒類を含まない」、かつ、「商品種別識別区分」が「1：通常商品（市販用）」または、「4：業務用商品」、かつ"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & " 「ＪＩＣＦＳコード（標準分類）」が「100000～199999（199701は除く）」の場合、未入力はエラーとなります。  "
                    agErrCnt = agErrCnt + 1
                End If
            End If

            'アレルギー物質：さけ
            If agstrSyohinData(112, xIdx) = "0" And (agstrSyohinData(21, xIdx) = "1" Or agstrSyohinData(21, xIdx) = "4") And _
              ((agstrSyohinData(12, xIdx) >= "100000" And agstrSyohinData(12, xIdx) <= "199700") Or (agstrSyohinData(12, xIdx) >= "199702" And agstrSyohinData(12, xIdx) <= "199999")) Then
                If agstrSyohinData(202, xIdx) = "0" Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "アレルギー物質：さけ"
                    agstrErrNaiyo(agErrCnt) = "「酒類識別区分」が「0：当該ケースに酒類を含まない」、かつ、「商品種別識別区分」が「1：通常商品（市販用）」または、「4：業務用商品」、かつ"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & " 「ＪＩＣＦＳコード（標準分類）」が「100000～199999（199701は除く）」の場合、未入力はエラーとなります。  "
                    agErrCnt = agErrCnt + 1
                End If
            End If

            'アレルギー物質：さば
            If agstrSyohinData(112, xIdx) = "0" And (agstrSyohinData(21, xIdx) = "1" Or agstrSyohinData(21, xIdx) = "4") And _
              ((agstrSyohinData(12, xIdx) >= "100000" And agstrSyohinData(12, xIdx) <= "199700") Or (agstrSyohinData(12, xIdx) >= "199702" And agstrSyohinData(12, xIdx) <= "199999")) Then
                If agstrSyohinData(203, xIdx) = "0" Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "アレルギー物質：さば"
                    agstrErrNaiyo(agErrCnt) = "「酒類識別区分」が「0：当該ケースに酒類を含まない」、かつ、「商品種別識別区分」が「1：通常商品（市販用）」または、「4：業務用商品」、かつ"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & " 「ＪＩＣＦＳコード（標準分類）」が「100000～199999（199701は除く）」の場合、未入力はエラーとなります。  "
                    agErrCnt = agErrCnt + 1
                End If
            End If

            'アレルギー物質：大豆
            If agstrSyohinData(112, xIdx) = "0" And (agstrSyohinData(21, xIdx) = "1" Or agstrSyohinData(21, xIdx) = "4") And _
              ((agstrSyohinData(12, xIdx) >= "100000" And agstrSyohinData(12, xIdx) <= "199700") Or (agstrSyohinData(12, xIdx) >= "199702" And agstrSyohinData(12, xIdx) <= "199999")) Then
                If agstrSyohinData(204, xIdx) = "0" Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "アレルギー物質：大豆"
                    agstrErrNaiyo(agErrCnt) = "「酒類識別区分」が「0：当該ケースに酒類を含まない」、かつ、「商品種別識別区分」が「1：通常商品（市販用）」または、「4：業務用商品」、かつ"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & " 「ＪＩＣＦＳコード（標準分類）」が「100000～199999（199701は除く）」の場合、未入力はエラーとなります。  "
                    agErrCnt = agErrCnt + 1
                End If
            End If

            'アレルギー物質：鶏肉
            If agstrSyohinData(112, xIdx) = "0" And (agstrSyohinData(21, xIdx) = "1" Or agstrSyohinData(21, xIdx) = "4") And _
              ((agstrSyohinData(12, xIdx) >= "100000" And agstrSyohinData(12, xIdx) <= "199700") Or (agstrSyohinData(12, xIdx) >= "199702" And agstrSyohinData(12, xIdx) <= "199999")) Then
                If agstrSyohinData(205, xIdx) = "0" Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "アレルギー物質：鶏肉"
                    agstrErrNaiyo(agErrCnt) = "「酒類識別区分」が「0：当該ケースに酒類を含まない」、かつ、「商品種別識別区分」が「1：通常商品（市販用）」または、「4：業務用商品」、かつ"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & " 「ＪＩＣＦＳコード（標準分類）」が「100000～199999（199701は除く）」の場合、未入力はエラーとなります。  "
                    agErrCnt = agErrCnt + 1
                End If
            End If

            'アレルギー物質：豚肉
            If agstrSyohinData(112, xIdx) = "0" And (agstrSyohinData(21, xIdx) = "1" Or agstrSyohinData(21, xIdx) = "4") And _
              ((agstrSyohinData(12, xIdx) >= "100000" And agstrSyohinData(12, xIdx) <= "199700") Or (agstrSyohinData(12, xIdx) >= "199702" And agstrSyohinData(12, xIdx) <= "199999")) Then
                If agstrSyohinData(206, xIdx) = "0" Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "アレルギー物質：豚肉"
                    agstrErrNaiyo(agErrCnt) = "「酒類識別区分」が「0：当該ケースに酒類を含まない」、かつ、「商品種別識別区分」が「1：通常商品（市販用）」または、「4：業務用商品」、かつ"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & " 「ＪＩＣＦＳコード（標準分類）」が「100000～199999（199701は除く）」の場合、未入力はエラーとなります。  "
                    agErrCnt = agErrCnt + 1
                End If
            End If

            'アレルギー物質：まつたけ
            If agstrSyohinData(112, xIdx) = "0" And (agstrSyohinData(21, xIdx) = "1" Or agstrSyohinData(21, xIdx) = "4") And _
              ((agstrSyohinData(12, xIdx) >= "100000" And agstrSyohinData(12, xIdx) <= "199700") Or (agstrSyohinData(12, xIdx) >= "199702" And agstrSyohinData(12, xIdx) <= "199999")) Then
                If agstrSyohinData(207, xIdx) = "0" Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "アレルギー物質：まつたけ"
                    agstrErrNaiyo(agErrCnt) = "「酒類識別区分」が「0：当該ケースに酒類を含まない」、かつ、「商品種別識別区分」が「1：通常商品（市販用）」または、「4：業務用商品」、かつ"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & " 「ＪＩＣＦＳコード（標準分類）」が「100000～199999（199701は除く）」の場合、未入力はエラーとなります。  "
                    agErrCnt = agErrCnt + 1
                End If
            End If

            'アレルギー物質：もも
            If agstrSyohinData(112, xIdx) = "0" And (agstrSyohinData(21, xIdx) = "1" Or agstrSyohinData(21, xIdx) = "4") And _
              ((agstrSyohinData(12, xIdx) >= "100000" And agstrSyohinData(12, xIdx) <= "199700") Or (agstrSyohinData(12, xIdx) >= "199702" And agstrSyohinData(12, xIdx) <= "199999")) Then
                If agstrSyohinData(208, xIdx) = "0" Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "アレルギー物質：もも"
                    agstrErrNaiyo(agErrCnt) = "「酒類識別区分」が「0：当該ケースに酒類を含まない」、かつ、「商品種別識別区分」が「1：通常商品（市販用）」または、「4：業務用商品」、かつ"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & " 「ＪＩＣＦＳコード（標準分類）」が「100000～199999（199701は除く）」の場合、未入力はエラーとなります。  "
                    agErrCnt = agErrCnt + 1
                End If
            End If

            'アレルギー物質：やまいも
            If agstrSyohinData(112, xIdx) = "0" And (agstrSyohinData(21, xIdx) = "1" Or agstrSyohinData(21, xIdx) = "4") And _
              ((agstrSyohinData(12, xIdx) >= "100000" And agstrSyohinData(12, xIdx) <= "199700") Or (agstrSyohinData(12, xIdx) >= "199702" And agstrSyohinData(12, xIdx) <= "199999")) Then
                If agstrSyohinData(209, xIdx) = "0" Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "アレルギー物質：やまいも"
                    agstrErrNaiyo(agErrCnt) = "「酒類識別区分」が「0：当該ケースに酒類を含まない」、かつ、「商品種別識別区分」が「1：通常商品（市販用）」または、「4：業務用商品」、かつ"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & " 「ＪＩＣＦＳコード（標準分類）」が「100000～199999（199701は除く）」の場合、未入力はエラーとなります。  "
                    agErrCnt = agErrCnt + 1
                End If
            End If

            'アレルギー物質：りんご
            If agstrSyohinData(112, xIdx) = "0" And (agstrSyohinData(21, xIdx) = "1" Or agstrSyohinData(21, xIdx) = "4") And _
              ((agstrSyohinData(12, xIdx) >= "100000" And agstrSyohinData(12, xIdx) <= "199700") Or (agstrSyohinData(12, xIdx) >= "199702" And agstrSyohinData(12, xIdx) <= "199999")) Then
                If agstrSyohinData(210, xIdx) = "0" Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "アレルギー物質：りんご"
                    agstrErrNaiyo(agErrCnt) = "「酒類識別区分」が「0：当該ケースに酒類を含まない」、かつ、「商品種別識別区分」が「1：通常商品（市販用）」または、「4：業務用商品」、かつ"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & " 「ＪＩＣＦＳコード（標準分類）」が「100000～199999（199701は除く）」の場合、未入力はエラーとなります。  "
                    agErrCnt = agErrCnt + 1
                End If
            End If

            'アレルギー物質：ゼラチン
            If agstrSyohinData(112, xIdx) = "0" And (agstrSyohinData(21, xIdx) = "1" Or agstrSyohinData(21, xIdx) = "4") And _
              ((agstrSyohinData(12, xIdx) >= "100000" And agstrSyohinData(12, xIdx) <= "199700") Or (agstrSyohinData(12, xIdx) >= "199702" And agstrSyohinData(12, xIdx) <= "199999")) Then
                If agstrSyohinData(211, xIdx) = "0" Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "アレルギー物質：ゼラチン"
                    agstrErrNaiyo(agErrCnt) = "「酒類識別区分」が「0：当該ケースに酒類を含まない」、かつ、「商品種別識別区分」が「1：通常商品（市販用）」または、「4：業務用商品」、かつ"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & " 「ＪＩＣＦＳコード（標準分類）」が「100000～199999（199701は除く）」の場合、未入力はエラーとなります。  "
                    agErrCnt = agErrCnt + 1
                End If
            End If

            'アレルギー物質：バナナ
            If agstrSyohinData(112, xIdx) = "0" And (agstrSyohinData(21, xIdx) = "1" Or agstrSyohinData(21, xIdx) = "4") And _
              ((agstrSyohinData(12, xIdx) >= "100000" And agstrSyohinData(12, xIdx) <= "199700") Or (agstrSyohinData(12, xIdx) >= "199702" And agstrSyohinData(12, xIdx) <= "199999")) Then
                If agstrSyohinData(212, xIdx) = "0" Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "アレルギー物質：バナナ"
                    agstrErrNaiyo(agErrCnt) = "「酒類識別区分」が「0：当該ケースに酒類を含まない」、かつ、「商品種別識別区分」が「1：通常商品（市販用）」または、「4：業務用商品」、かつ"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & " 「ＪＩＣＦＳコード（標準分類）」が「100000～199999（199701は除く）」の場合、未入力はエラーとなります。  "
                    agErrCnt = agErrCnt + 1
                End If
            End If

            '主原料の遺伝子組み換え区分
            If (agstrSyohinData(12, xIdx) >= "100000" And agstrSyohinData(12, xIdx) <= "199999") And _
               agstrSyohinData(21, xIdx) = "4" And agstrSyohinData(112, xIdx) = "0" Then
                If agstrSyohinData(214, xIdx) = "" Or IsNull(agstrSyohinData(214, xIdx)) Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "主原料の遺伝子組み換え区分"
                    agstrErrNaiyo(agErrCnt) = "「酒類識別区分」が「0：当該ケースに酒類を含まない」、かつ、「商品種別識別区分」が「4：業務用商品」、かつ、"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & " 「ＪＩＣＦＳコード（標準分類）」が「100000～199999（酒類・加工食品限定）」の場合、未入力はエラーとなります。 "
                    agErrCnt = agErrCnt + 1
                End If
            End If

            '計算用栄養成分：分析・計算単位
            If (agstrSyohinData(12, xIdx) >= "100000" And agstrSyohinData(12, xIdx) <= "199999") And _
               agstrSyohinData(21, xIdx) = "4" And agstrSyohinData(112, xIdx) = "0" Then
                If agstrSyohinData(217, xIdx) = "" Or IsNull(agstrSyohinData(217, xIdx)) Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "計算用栄養成分：分析・計算単位"
                    agstrErrNaiyo(agErrCnt) = "「酒類識別区分」が「0：当該ケースに酒類を含まない」、かつ、「商品種別識別区分」が「4：業務用商品」、かつ、"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & " 「ＪＩＣＦＳコード（標準分類）」が「100000～199999（酒類・加工食品限定）」の場合、未入力はエラーとなります。 "
                    agErrCnt = agErrCnt + 1
                End If
            End If
            If agstrSyohinData(112, xIdx) = "0" And (agstrSyohinData(21, xIdx) = "1" Or agstrSyohinData(21, xIdx) = "4") And _
              ((agstrSyohinData(12, xIdx) >= "100000" And agstrSyohinData(12, xIdx) <= "199700") Or (agstrSyohinData(12, xIdx) >= "199702" And agstrSyohinData(12, xIdx) <= "199999")) Then
                If agstrSyohinData(217, xIdx) = "" Or IsNull(agstrSyohinData(217, xIdx)) Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "計算用栄養成分：分析・計算単位"
                    agstrErrNaiyo(agErrCnt) = "「酒類識別区分」が「0：当該ケースに酒類を含まない」、かつ、「商品種別識別区分」が「1：通常商品（市販用）」または、「4：業務用商品」、かつ"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & " 「ＪＩＣＦＳコード（標準分類）」が「100000～199999（199701は除く）」の場合、未入力はエラーとなります。  "
                    agErrCnt = agErrCnt + 1
                End If
            End If

            '計算用栄養成分：分析・計算区分（栄養表示基準５項目）
            If (agstrSyohinData(12, xIdx) >= "100000" And agstrSyohinData(12, xIdx) <= "199999") And _
               agstrSyohinData(21, xIdx) = "4" And agstrSyohinData(112, xIdx) = "0" Then
                If agstrSyohinData(218, xIdx) = "" Or IsNull(agstrSyohinData(218, xIdx)) Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "計算用栄養成分：分析・計算区分（栄養表示基準５項目）"
                    agstrErrNaiyo(agErrCnt) = "「酒類識別区分」が「0：当該ケースに酒類を含まない」、かつ、「商品種別識別区分」が「4：業務用商品」、かつ、"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & " 「ＪＩＣＦＳコード（標準分類）」が「100000～199999（酒類・加工食品限定）」の場合、未入力はエラーとなります。 "
                    agErrCnt = agErrCnt + 1
                End If
            End If

            '計算用栄養成分：エネルギー（ｋｃａｌ）
            If (agstrSyohinData(12, xIdx) >= "100000" And agstrSyohinData(12, xIdx) <= "199999") And _
               agstrSyohinData(21, xIdx) = "4" And agstrSyohinData(112, xIdx) = "0" Then
                If agstrSyohinData(219, xIdx) = "" Or IsNull(agstrSyohinData(219, xIdx)) Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "計算用栄養成分：エネルギー（ｋｃａｌ）"
                    agstrErrNaiyo(agErrCnt) = "「酒類識別区分」が「0：当該ケースに酒類を含まない」、かつ、「商品種別識別区分」が「4：業務用商品」、かつ、"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & " 「ＪＩＣＦＳコード（標準分類）」が「100000～199999（酒類・加工食品限定）」の場合、未入力はエラーとなります。 "
                    agErrCnt = agErrCnt + 1
                End If
            End If
            If agstrSyohinData(112, xIdx) = "0" And (agstrSyohinData(21, xIdx) = "1" Or agstrSyohinData(21, xIdx) = "4") And _
              ((agstrSyohinData(12, xIdx) >= "100000" And agstrSyohinData(12, xIdx) <= "199700") Or (agstrSyohinData(12, xIdx) >= "199702" And agstrSyohinData(12, xIdx) <= "199999")) Then
                If agstrSyohinData(219, xIdx) = "" Or IsNull(agstrSyohinData(219, xIdx)) Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "計算用栄養成分：エネルギー（ｋｃａｌ）"
                    agstrErrNaiyo(agErrCnt) = "「酒類識別区分」が「0：当該ケースに酒類を含まない」、かつ、「商品種別識別区分」が「1：通常商品（市販用）」または、「4：業務用商品」、かつ"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & " 「ＪＩＣＦＳコード（標準分類）」が「100000～199999（199701は除く）」の場合、未入力はエラーとなります。  "
                    agErrCnt = agErrCnt + 1
                End If
            End If

            '計算用栄養成分：たんぱく質（ｇ）
            If (agstrSyohinData(12, xIdx) >= "100000" And agstrSyohinData(12, xIdx) <= "199999") And _
               agstrSyohinData(21, xIdx) = "4" And agstrSyohinData(112, xIdx) = "0" Then
                If agstrSyohinData(220, xIdx) = "" Or IsNull(agstrSyohinData(220, xIdx)) Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "計算用栄養成分：たんぱく質（ｇ）"
                    agstrErrNaiyo(agErrCnt) = "「酒類識別区分」が「0：当該ケースに酒類を含まない」、かつ、「商品種別識別区分」が「4：業務用商品」、かつ、"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & " 「ＪＩＣＦＳコード（標準分類）」が「100000～199999（酒類・加工食品限定）」の場合、未入力はエラーとなります。 "
                    agErrCnt = agErrCnt + 1
                End If
            End If
            If agstrSyohinData(112, xIdx) = "0" And (agstrSyohinData(21, xIdx) = "1" Or agstrSyohinData(21, xIdx) = "4") And _
              ((agstrSyohinData(12, xIdx) >= "100000" And agstrSyohinData(12, xIdx) <= "199700") Or (agstrSyohinData(12, xIdx) >= "199702" And agstrSyohinData(12, xIdx) <= "199999")) Then
                If agstrSyohinData(220, xIdx) = "" Or IsNull(agstrSyohinData(220, xIdx)) Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "計算用栄養成分：たんぱく質（ｇ）"
                    agstrErrNaiyo(agErrCnt) = "「酒類識別区分」が「0：当該ケースに酒類を含まない」、かつ、「商品種別識別区分」が「1：通常商品（市販用）」または、「4：業務用商品」、かつ"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & " 「ＪＩＣＦＳコード（標準分類）」が「100000～199999（199701は除く）」の場合、未入力はエラーとなります。  "
                    agErrCnt = agErrCnt + 1
                End If
            End If

            '計算用栄養成分：脂質（ｇ）
            If (agstrSyohinData(12, xIdx) >= "100000" And agstrSyohinData(12, xIdx) <= "199999") And _
               agstrSyohinData(21, xIdx) = "4" And agstrSyohinData(112, xIdx) = "0" Then
                If agstrSyohinData(221, xIdx) = "" Or IsNull(agstrSyohinData(221, xIdx)) Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "計算用栄養成分：脂質（ｇ）"
                    agstrErrNaiyo(agErrCnt) = "「酒類識別区分」が「0：当該ケースに酒類を含まない」、かつ、「商品種別識別区分」が「4：業務用商品」、かつ、"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & " 「ＪＩＣＦＳコード（標準分類）」が「100000～199999（酒類・加工食品限定）」の場合、未入力はエラーとなります。 "
                    agErrCnt = agErrCnt + 1
                End If
            End If
            If agstrSyohinData(112, xIdx) = "0" And (agstrSyohinData(21, xIdx) = "1" Or agstrSyohinData(21, xIdx) = "4") And _
              ((agstrSyohinData(12, xIdx) >= "100000" And agstrSyohinData(12, xIdx) <= "199700") Or (agstrSyohinData(12, xIdx) >= "199702" And agstrSyohinData(12, xIdx) <= "199999")) Then
                If agstrSyohinData(221, xIdx) = "" Or IsNull(agstrSyohinData(221, xIdx)) Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "計算用栄養成分：脂質（ｇ）"
                    agstrErrNaiyo(agErrCnt) = "「酒類識別区分」が「0：当該ケースに酒類を含まない」、かつ、「商品種別識別区分」が「1：通常商品（市販用）」または、「4：業務用商品」、かつ"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & " 「ＪＩＣＦＳコード（標準分類）」が「100000～199999（199701は除く）」の場合、未入力はエラーとなります。  "
                    agErrCnt = agErrCnt + 1
                End If
            End If

            '計算用栄養成分：炭水化物（ｇ）
            If (agstrSyohinData(12, xIdx) >= "100000" And agstrSyohinData(12, xIdx) <= "199999") And _
               agstrSyohinData(21, xIdx) = "4" And agstrSyohinData(112, xIdx) = "0" Then
                If agstrSyohinData(222, xIdx) = "" Or IsNull(agstrSyohinData(222, xIdx)) Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "計算用栄養成分：炭水化物（ｇ）"
                    agstrErrNaiyo(agErrCnt) = "「酒類識別区分」が「0：当該ケースに酒類を含まない」、かつ、「商品種別識別区分」が「4：業務用商品」、かつ、"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & " 「ＪＩＣＦＳコード（標準分類）」が「100000～199999（酒類・加工食品限定）」の場合、未入力はエラーとなります。 "
                    agErrCnt = agErrCnt + 1
                End If
            End If
            If agstrSyohinData(112, xIdx) = "0" And (agstrSyohinData(21, xIdx) = "1" Or agstrSyohinData(21, xIdx) = "4") And _
              ((agstrSyohinData(12, xIdx) >= "100000" And agstrSyohinData(12, xIdx) <= "199700") Or (agstrSyohinData(12, xIdx) >= "199702" And agstrSyohinData(12, xIdx) <= "199999")) Then
                If agstrSyohinData(222, xIdx) = "" Or IsNull(agstrSyohinData(222, xIdx)) Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "計算用栄養成分：炭水化物（ｇ）"
                    agstrErrNaiyo(agErrCnt) = "「酒類識別区分」が「0：当該ケースに酒類を含まない」、かつ、「商品種別識別区分」が「1：通常商品（市販用）」または、「4：業務用商品」、かつ"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & " 「ＪＩＣＦＳコード（標準分類）」が「100000～199999（199701は除く）」の場合、未入力はエラーとなります。  "
                    agErrCnt = agErrCnt + 1
                End If
            End If

            '計算用栄養成分：ナトリウム（ｍｇ）
            If (agstrSyohinData(12, xIdx) >= "100000" And agstrSyohinData(12, xIdx) <= "199999") And _
               agstrSyohinData(21, xIdx) = "4" And agstrSyohinData(112, xIdx) = "0" Then
                If agstrSyohinData(223, xIdx) = "" Or IsNull(agstrSyohinData(223, xIdx)) Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "計算用栄養成分：ナトリウム（ｍｇ）"
                    agstrErrNaiyo(agErrCnt) = "「酒類識別区分」が「0：当該ケースに酒類を含まない」、かつ、「商品種別識別区分」が「4：業務用商品」、かつ、"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & " 「ＪＩＣＦＳコード（標準分類）」が「100000～199999（酒類・加工食品限定）」の場合、未入力はエラーとなります。 "
                    agErrCnt = agErrCnt + 1
                End If
            End If
            If agstrSyohinData(112, xIdx) = "0" And (agstrSyohinData(21, xIdx) = "1" Or agstrSyohinData(21, xIdx) = "4") And _
              ((agstrSyohinData(12, xIdx) >= "100000" And agstrSyohinData(12, xIdx) <= "199700") Or (agstrSyohinData(12, xIdx) >= "199702" And agstrSyohinData(12, xIdx) <= "199999")) Then
                If agstrSyohinData(223, xIdx) = "" Or IsNull(agstrSyohinData(223, xIdx)) Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "計算用栄養成分：ナトリウム（ｍｇ）"
                    agstrErrNaiyo(agErrCnt) = "「酒類識別区分」が「0：当該ケースに酒類を含まない」、かつ、「商品種別識別区分」が「1：通常商品（市販用）」または、「4：業務用商品」、かつ"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & " 「ＪＩＣＦＳコード（標準分類）」が「100000～199999（199701は除く）」の場合、未入力はエラーとなります。  "
                    agErrCnt = agErrCnt + 1
                End If
            End If

            '計算用栄養成分：食塩相当量（ｇ）
            If agstrSyohinData(112, xIdx) = "0" And (agstrSyohinData(21, xIdx) = "1" Or agstrSyohinData(21, xIdx) = "4") And _
              ((agstrSyohinData(12, xIdx) >= "100000" And agstrSyohinData(12, xIdx) <= "199700") Or (agstrSyohinData(12, xIdx) >= "199702" And agstrSyohinData(12, xIdx) <= "199999")) And _
               agstrSyohinData(223, xIdx) = "99999.999" Then
                If agstrSyohinData(264, xIdx) = "" Or IsNull(agstrSyohinData(264, xIdx)) Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "計算用栄養成分：食塩相当量（ｇ）"
                    agstrErrNaiyo(agErrCnt) = "「酒類識別区分」が「0：当該ケースに酒類を含まない」、かつ、「商品種別識別区分」が「1：通常商品（市販用）」または、「4：業務用商品」、かつ、"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & "「ＪＩＣＦＳコード（標準分類）」が「100000～199999（199701は除く）」、かつ、「計算用栄養成分：ナトリウム（ｍｇ）」が「オール9」の場合、 "
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & " 未入力はエラーとなります。"
                    agErrCnt = agErrCnt + 1
                End If
            End If

            '栄養成分表示の有無
            If (agstrSyohinData(12, xIdx) >= "100000" And agstrSyohinData(12, xIdx) <= "199999") And _
               agstrSyohinData(21, xIdx) = "4" And agstrSyohinData(112, xIdx) = "0" Then
                If agstrSyohinData(271, xIdx) = "" Or IsNull(agstrSyohinData(271, xIdx)) Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "栄養成分表示の有無"
                    agstrErrNaiyo(agErrCnt) = "「酒類識別区分」が「0：当該ケースに酒類を含まない」、かつ、「商品種別識別区分」が「4：業務用商品」、かつ、"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & " 「ＪＩＣＦＳコード（標準分類）」が「100000～199999（酒類・加工食品限定）」の場合、未入力はエラーとなります。 "
                    agErrCnt = agErrCnt + 1
                End If
            End If

            '表示栄養成分：分析・計算単位
            If (agstrSyohinData(12, xIdx) >= "100000" And agstrSyohinData(12, xIdx) <= "199999") And _
               agstrSyohinData(21, xIdx) = "4" And _
               agstrSyohinData(112, xIdx) = "0" And _
               agstrSyohinData(271, xIdx) = "1" Then
                If agstrSyohinData(273, xIdx) = "" Or IsNull(agstrSyohinData(273, xIdx)) Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "表示栄養成分：分析・計算単位"
                    agstrErrNaiyo(agErrCnt) = "「酒類識別区分」が「0：当該ケースに酒類を含まない」、かつ、「商品種別識別区分」が「4：業務用商品」、かつ、"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & "「ＪＩＣＦＳコード（標準分類）」が「100000～199999（酒類・加工食品限定）」、かつ、「栄養成分表示の有無」が「1：あり」の場合、未入力はエラーとなります。"
                    agErrCnt = agErrCnt + 1
                End If
            End If

            '表示栄養成分：分析・計算区分
            If (agstrSyohinData(12, xIdx) >= "100000" And agstrSyohinData(12, xIdx) <= "199999") And _
               agstrSyohinData(21, xIdx) = "4" And _
               agstrSyohinData(112, xIdx) = "0" And _
               agstrSyohinData(271, xIdx) = "1" Then
                If agstrSyohinData(274, xIdx) = "" Or IsNull(agstrSyohinData(274, xIdx)) Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "表示栄養成分：分析・計算区分"
                    agstrErrNaiyo(agErrCnt) = "「酒類識別区分」が「0：当該ケースに酒類を含まない」、かつ、「商品種別識別区分」が「4：業務用商品」、かつ、"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & "「ＪＩＣＦＳコード（標準分類）」が「100000～199999（酒類・加工食品限定）」、かつ、「栄養成分表示の有無」が「1：あり」の場合、未入力はエラーとなります。"
                    agErrCnt = agErrCnt + 1
                End If
            End If

            '表示栄養成分：エネルギー
            If (agstrSyohinData(12, xIdx) >= "100000" And agstrSyohinData(12, xIdx) <= "199999") And _
               agstrSyohinData(21, xIdx) = "4" And _
               agstrSyohinData(112, xIdx) = "0" And _
               agstrSyohinData(271, xIdx) = "1" Then
                If agstrSyohinData(275, xIdx) = "" Or IsNull(agstrSyohinData(275, xIdx)) Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "表示栄養成分：エネルギー"
                    agstrErrNaiyo(agErrCnt) = "「酒類識別区分」が「0：当該ケースに酒類を含まない」、かつ、「商品種別識別区分」が「4：業務用商品」、かつ、"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & "「ＪＩＣＦＳコード（標準分類）」が「100000～199999（酒類・加工食品限定）」、かつ、「栄養成分表示の有無」が「1：あり」の場合、未入力はエラーとなります。"
                    agErrCnt = agErrCnt + 1
                End If
            End If

            '表示栄養成分：たんぱく質
            If (agstrSyohinData(12, xIdx) >= "100000" And agstrSyohinData(12, xIdx) <= "199999") And _
               agstrSyohinData(21, xIdx) = "4" And _
               agstrSyohinData(112, xIdx) = "0" And _
               agstrSyohinData(271, xIdx) = "1" Then
                If agstrSyohinData(276, xIdx) = "" Or IsNull(agstrSyohinData(276, xIdx)) Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "表示栄養成分：たんぱく質"
                    agstrErrNaiyo(agErrCnt) = "「酒類識別区分」が「0：当該ケースに酒類を含まない」、かつ、「商品種別識別区分」が「4：業務用商品」、かつ、"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & "「ＪＩＣＦＳコード（標準分類）」が「100000～199999（酒類・加工食品限定）」、かつ、「栄養成分表示の有無」が「1：あり」の場合、未入力はエラーとなります。"
                    agErrCnt = agErrCnt + 1
                End If
            End If

            '表示栄養成分：脂質
            If (agstrSyohinData(12, xIdx) >= "100000" And agstrSyohinData(12, xIdx) <= "199999") And _
               agstrSyohinData(21, xIdx) = "4" And _
               agstrSyohinData(112, xIdx) = "0" And _
               agstrSyohinData(271, xIdx) = "1" Then
                If agstrSyohinData(277, xIdx) = "" Or IsNull(agstrSyohinData(277, xIdx)) Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "表示栄養成分：脂質"
                    agstrErrNaiyo(agErrCnt) = "「酒類識別区分」が「0：当該ケースに酒類を含まない」、かつ、「商品種別識別区分」が「4：業務用商品」、かつ、"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & "「ＪＩＣＦＳコード（標準分類）」が「100000～199999（酒類・加工食品限定）」、かつ、「栄養成分表示の有無」が「1：あり」の場合、未入力はエラーとなります。"
                    agErrCnt = agErrCnt + 1
                End If
            End If

            '表示栄養成分：炭水化物
            If (agstrSyohinData(12, xIdx) >= "100000" And agstrSyohinData(12, xIdx) <= "199999") And _
               agstrSyohinData(21, xIdx) = "4" And _
               agstrSyohinData(112, xIdx) = "0" And _
               agstrSyohinData(271, xIdx) = "1" Then
                If agstrSyohinData(278, xIdx) = "" Or IsNull(agstrSyohinData(278, xIdx)) Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "表示栄養成分：炭水化物"
                    agstrErrNaiyo(agErrCnt) = "「酒類識別区分」が「0：当該ケースに酒類を含まない」、かつ、「商品種別識別区分」が「4：業務用商品」、かつ、"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & "「ＪＩＣＦＳコード（標準分類）」が「100000～199999（酒類・加工食品限定）」、かつ、「栄養成分表示の有無」が「1：あり」の場合、未入力はエラーとなります。"
                    agErrCnt = agErrCnt + 1
                End If
            End If

            '表示栄養成分：ナトリウム
            If (agstrSyohinData(12, xIdx) >= "100000" And agstrSyohinData(12, xIdx) <= "199999") And _
               agstrSyohinData(21, xIdx) = "4" And _
               agstrSyohinData(112, xIdx) = "0" And _
               agstrSyohinData(271, xIdx) = "1" Then
                If agstrSyohinData(279, xIdx) = "" Or IsNull(agstrSyohinData(279, xIdx)) Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "表示栄養成分：ナトリウム"
                    agstrErrNaiyo(agErrCnt) = "「酒類識別区分」が「0：当該ケースに酒類を含まない」、かつ、「商品種別識別区分」が「4：業務用商品」、かつ、"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & "「ＪＩＣＦＳコード（標準分類）」が「100000～199999（酒類・加工食品限定）」、かつ、「栄養成分表示の有無」が「1：あり」の場合、未入力はエラーとなります。"
                    agErrCnt = agErrCnt + 1
                End If
            End If

            '賞味期限・消費期限の表示有無
            If agstrSyohinData(12, xIdx) >= "100000" And agstrSyohinData(12, xIdx) <= "199999" Then
                If agstrSyohinData(330, xIdx) = "" Or IsNull(agstrSyohinData(330, xIdx)) Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "賞味期限・消費期限の表示有無"
                    agstrErrNaiyo(agErrCnt) = "「ＪＩＣＦＳコード（標準分類）」が「100000～199999（酒類・加工食品限定）」の場合、未入力はエラーとなります。 "
                    agErrCnt = agErrCnt + 1
                End If
            End If

            '一括表示：名称区分
            If agstrSyohinData(112, xIdx) = "0" And (agstrSyohinData(21, xIdx) = "1" Or agstrSyohinData(21, xIdx) = "4") And _
              ((agstrSyohinData(12, xIdx) >= "100000" And agstrSyohinData(12, xIdx) <= "199700") Or (agstrSyohinData(12, xIdx) >= "199702" And agstrSyohinData(12, xIdx) <= "199999")) Then
                If agstrSyohinData(334, xIdx) = "" Or IsNull(agstrSyohinData(334, xIdx)) Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "一括表示：名称区分"
                    agstrErrNaiyo(agErrCnt) = "「酒類識別区分」が「0：当該ケースに酒類を含まない」、かつ、「商品種別識別区分」が「1：通常商品（市販用）」または、「4：業務用商品」、かつ"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & " 「ＪＩＣＦＳコード（標準分類）」が「100000～199999（199701は除く）」の場合、未入力はエラーとなります。  "
                    agErrCnt = agErrCnt + 1
                End If
            End If

            '一括表示：名称
            If agstrSyohinData(112, xIdx) = "0" And (agstrSyohinData(21, xIdx) = "1" Or agstrSyohinData(21, xIdx) = "4") And _
              ((agstrSyohinData(12, xIdx) >= "100000" And agstrSyohinData(12, xIdx) <= "199700") Or (agstrSyohinData(12, xIdx) >= "199702" And agstrSyohinData(12, xIdx) <= "199999")) Then
                If agstrSyohinData(335, xIdx) = "" Or IsNull(agstrSyohinData(335, xIdx)) Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "一括表示：名称"
                    agstrErrNaiyo(agErrCnt) = "「酒類識別区分」が「0：当該ケースに酒類を含まない」、かつ、「商品種別識別区分」が「1：通常商品（市販用）」または、「4：業務用商品」、かつ"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & " 「ＪＩＣＦＳコード（標準分類）」が「100000～199999（199701は除く）」の場合、未入力はエラーとなります。  "
                    agErrCnt = agErrCnt + 1
                End If
            End If

            '一括表示：原材料名
            If (agstrSyohinData(12, xIdx) >= "100000" And agstrSyohinData(12, xIdx) <= "199999") And _
               agstrSyohinData(21, xIdx) = "4" And _
               agstrSyohinData(112, xIdx) = "0" Then
                If (agstrSyohinData(336, xIdx) = "" Or IsNull(agstrSyohinData(336, xIdx))) And _
                   (agstrSyohinData(180, xIdx) = "" Or IsNull(agstrSyohinData(180, xIdx))) Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "一括表示：原材料名"
                    agstrErrNaiyo(agErrCnt) = "「酒類識別区分」が「0：当該ケースに酒類を含まない」、かつ、「商品種別識別区分」が「4：業務用商品」、かつ、"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & "「ＪＩＣＦＳコード（標準分類）」が「100000～199999（酒類・加工食品限定）」の場合、 "
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & " 「一括表示：原材料名」と「原材料（個別）」がともに未入力はエラーとなります。"
                    agErrCnt = agErrCnt + 1
                End If
            End If
            If agstrSyohinData(112, xIdx) = "0" And (agstrSyohinData(21, xIdx) = "1" Or agstrSyohinData(21, xIdx) = "4") And _
              ((agstrSyohinData(12, xIdx) >= "100000" And agstrSyohinData(12, xIdx) <= "199700") Or (agstrSyohinData(12, xIdx) >= "199702" And agstrSyohinData(12, xIdx) <= "199999")) Then
                If agstrSyohinData(336, xIdx) = "" Or IsNull(agstrSyohinData(336, xIdx)) Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "一括表示：原材料名"
                    agstrErrNaiyo(agErrCnt) = "「酒類識別区分」が「0：当該ケースに酒類を含まない」、かつ、「商品種別識別区分」が「1：通常商品（市販用）」または、「4：業務用商品」、かつ"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & " 「ＪＩＣＦＳコード（標準分類）」が「100000～199999（199701は除く）」の場合、未入力はエラーとなります。  "
                    agErrCnt = agErrCnt + 1
                End If
            End If

            '一括表示：内容量
            If agstrSyohinData(112, xIdx) = "0" And (agstrSyohinData(21, xIdx) = "1" Or agstrSyohinData(21, xIdx) = "4") And _
              ((agstrSyohinData(12, xIdx) >= "100000" And agstrSyohinData(12, xIdx) <= "199700") Or (agstrSyohinData(12, xIdx) >= "199702" And agstrSyohinData(12, xIdx) <= "199999")) And _
               agstrSyohinData(62, xIdx) = "1" And _
              (agstrSyohinData(24, xIdx) <> "666" And agstrSyohinData(24, xIdx) <> "777") Then
                If agstrSyohinData(337, xIdx) = "" Or IsNull(agstrSyohinData(337, xIdx)) Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "一括表示：内容量"
                    agstrErrNaiyo(agErrCnt) = "「酒類識別区分」が「0：当該ケースに酒類を含まない」、かつ、「商品種別識別区分」が「1：通常商品（市販用）」または、「4：業務用商品」、かつ"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & "「ＪＩＣＦＳコード（標準分類）」が「100000～199999（199701は除く）」、かつ、「定貫/不定貫フラグ」が「1：定貫」の場合、"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & " 未入力はエラーとなります。"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & " ただし、「内容量単位コード」が「666：内容量値なし」または「777：内容量後日登録」の場合は、未入力でも問題ありません。"
                    agErrCnt = agErrCnt + 1
                End If
            End If

            '"一括表示：固形量
            If agstrSyohinData(112, xIdx) = "0" And (agstrSyohinData(21, xIdx) = "1" Or agstrSyohinData(21, xIdx) = "4") And _
              ((agstrSyohinData(12, xIdx) >= "100000" And agstrSyohinData(12, xIdx) <= "199700") Or (agstrSyohinData(12, xIdx) >= "199702" And agstrSyohinData(12, xIdx) <= "199999")) And _
               agstrSyohinData(62, xIdx) = "1" And _
              (agstrSyohinData(24, xIdx) <> "666" And agstrSyohinData(24, xIdx) <> "777") Then
                If agstrSyohinData(339, xIdx) = "" Or IsNull(agstrSyohinData(339, xIdx)) Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "一括表示：固形量"
                    agstrErrNaiyo(agErrCnt) = "「酒類識別区分」が「0：当該ケースに酒類を含まない」、かつ、「商品種別識別区分」が「1：通常商品（市販用）」または、「4：業務用商品」、かつ"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & "「ＪＩＣＦＳコード（標準分類）」が「100000～199999（199701は除く）」、かつ、「定貫/不定貫フラグ」が「1：定貫」の場合、"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & " 未入力はエラーとなります。"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & " ただし、「内容量単位コード」が「666：内容量値なし」または「777：内容量後日登録」の場合は、未入力でも問題ありません。"
                    agErrCnt = agErrCnt + 1
                End If
            End If

            '一括表示：内容総量
            If agstrSyohinData(112, xIdx) = "0" And (agstrSyohinData(21, xIdx) = "1" Or agstrSyohinData(21, xIdx) = "4") And _
              ((agstrSyohinData(12, xIdx) >= "100000" And agstrSyohinData(12, xIdx) <= "199700") Or (agstrSyohinData(12, xIdx) >= "199702" And agstrSyohinData(12, xIdx) <= "199999")) And _
               agstrSyohinData(62, xIdx) = "1" And _
              (agstrSyohinData(24, xIdx) <> "666" And agstrSyohinData(24, xIdx) <> "777") Then
                If agstrSyohinData(340, xIdx) = "" Or IsNull(agstrSyohinData(340, xIdx)) Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "一括表示：内容総量"
                    agstrErrNaiyo(agErrCnt) = "「酒類識別区分」が「0：当該ケースに酒類を含まない」、かつ、「商品種別識別区分」が「1：通常商品（市販用）」または、「4：業務用商品」、かつ"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & "「ＪＩＣＦＳコード（標準分類）」が「100000～199999（199701は除く）」、かつ、「定貫/不定貫フラグ」が「1：定貫」の場合、"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & " 未入力はエラーとなります。"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & " ただし、「内容量単位コード」が「666：内容量値なし」または「777：内容量後日登録」の場合は、未入力でも問題ありません。"
                    agErrCnt = agErrCnt + 1
                End If
            End If

            '一括表示：保存方法
            If agstrSyohinData(112, xIdx) = "0" And (agstrSyohinData(21, xIdx) = "1" Or agstrSyohinData(21, xIdx) = "4") And _
              ((agstrSyohinData(12, xIdx) >= "100000" And agstrSyohinData(12, xIdx) <= "199700") Or (agstrSyohinData(12, xIdx) >= "199702" And agstrSyohinData(12, xIdx) <= "199999")) And _
               agstrSyohinData(62, xIdx) = "1" And _
              (agstrSyohinData(24, xIdx) <> "666" And agstrSyohinData(24, xIdx) <> "777") Then
                If agstrSyohinData(341, xIdx) = "" Or IsNull(agstrSyohinData(341, xIdx)) Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "一括表示：保存方法"
                    agstrErrNaiyo(agErrCnt) = "「酒類識別区分」が「0：当該ケースに酒類を含まない」、かつ、「商品種別識別区分」が「1：通常商品（市販用）」または、「4：業務用商品」、かつ"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & "「ＪＩＣＦＳコード（標準分類）」が「100000～199999（199701は除く）」、かつ、「定貫/不定貫フラグ」が「1：定貫」の場合、"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & " 未入力はエラーとなります。"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & " ただし、「内容量単位コード」が「666：内容量値なし」または「777：内容量後日登録」の場合は、未入力でも問題ありません。"
                    agErrCnt = agErrCnt + 1
                End If
            End If

            '一括表示：原料原産地名
            If agstrSyohinData(112, xIdx) = "0" And (agstrSyohinData(21, xIdx) = "1" Or agstrSyohinData(21, xIdx) = "4") And _
              ((agstrSyohinData(12, xIdx) >= "100000" And agstrSyohinData(12, xIdx) <= "199700") Or (agstrSyohinData(12, xIdx) >= "199702" And agstrSyohinData(12, xIdx) <= "199999")) And _
               agstrSyohinData(62, xIdx) = "1" And _
              (agstrSyohinData(24, xIdx) <> "666" And agstrSyohinData(24, xIdx) <> "777") Then
                If agstrSyohinData(342, xIdx) = "" Or IsNull(agstrSyohinData(342, xIdx)) Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "一括表示：原料原産地名"
                    agstrErrNaiyo(agErrCnt) = "「酒類識別区分」が「0：当該ケースに酒類を含まない」、かつ、「商品種別識別区分」が「1：通常商品（市販用）」または、「4：業務用商品」、かつ"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & "「ＪＩＣＦＳコード（標準分類）」が「100000～199999（199701は除く）」、かつ、「定貫/不定貫フラグ」が「1：定貫」の場合、"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & " 未入力はエラーとなります。"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & " ただし、「内容量単位コード」が「666：内容量値なし」または「777：内容量後日登録」の場合は、未入力でも問題ありません。"
                    agErrCnt = agErrCnt + 1
                End If
            End If

            '一括表示：使用上の注意
            If agstrSyohinData(112, xIdx) = "0" And (agstrSyohinData(21, xIdx) = "1" Or agstrSyohinData(21, xIdx) = "4") And _
              ((agstrSyohinData(12, xIdx) >= "100000" And agstrSyohinData(12, xIdx) <= "199700") Or (agstrSyohinData(12, xIdx) >= "199702" And agstrSyohinData(12, xIdx) <= "199999")) And _
               agstrSyohinData(62, xIdx) = "1" And _
              (agstrSyohinData(24, xIdx) <> "666" And agstrSyohinData(24, xIdx) <> "777") Then
                If agstrSyohinData(343, xIdx) = "" Or IsNull(agstrSyohinData(343, xIdx)) Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "一括表示：使用上の注意"
                    agstrErrNaiyo(agErrCnt) = "「酒類識別区分」が「0：当該ケースに酒類を含まない」、かつ、「商品種別識別区分」が「1：通常商品（市販用）」または、「4：業務用商品」、かつ"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & "「ＪＩＣＦＳコード（標準分類）」が「100000～199999（199701は除く）」、かつ、「定貫/不定貫フラグ」が「1：定貫」の場合、"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & " 未入力はエラーとなります。"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & " ただし、「内容量単位コード」が「666：内容量値なし」または「777：内容量後日登録」の場合は、未入力でも問題ありません。"
                    agErrCnt = agErrCnt + 1
                End If
            End If

            '一括表示：使用方法
            If agstrSyohinData(112, xIdx) = "0" And (agstrSyohinData(21, xIdx) = "1" Or agstrSyohinData(21, xIdx) = "4") And _
              ((agstrSyohinData(12, xIdx) >= "100000" And agstrSyohinData(12, xIdx) <= "199700") Or (agstrSyohinData(12, xIdx) >= "199702" And agstrSyohinData(12, xIdx) <= "199999")) And _
               agstrSyohinData(62, xIdx) = "1" And _
              (agstrSyohinData(24, xIdx) <> "666" And agstrSyohinData(24, xIdx) <> "777") Then
                If agstrSyohinData(344, xIdx) = "" Or IsNull(agstrSyohinData(344, xIdx)) Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "一括表示：使用方法"
                    agstrErrNaiyo(agErrCnt) = "「酒類識別区分」が「0：当該ケースに酒類を含まない」、かつ、「商品種別識別区分」が「1：通常商品（市販用）」または、「4：業務用商品」、かつ"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & "「ＪＩＣＦＳコード（標準分類）」が「100000～199999（199701は除く）」、かつ、「定貫/不定貫フラグ」が「1：定貫」の場合、"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & " 未入力はエラーとなります。"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & " ただし、「内容量単位コード」が「666：内容量値なし」または「777：内容量後日登録」の場合は、未入力でも問題ありません。"
                    agErrCnt = agErrCnt + 1
                End If
            End If

            '一括表示：殺菌方法
            If agstrSyohinData(112, xIdx) = "0" And (agstrSyohinData(21, xIdx) = "1" Or agstrSyohinData(21, xIdx) = "4") And _
              ((agstrSyohinData(12, xIdx) >= "100000" And agstrSyohinData(12, xIdx) <= "199700") Or (agstrSyohinData(12, xIdx) >= "199702" And agstrSyohinData(12, xIdx) <= "199999")) And _
               agstrSyohinData(62, xIdx) = "1" And _
              (agstrSyohinData(24, xIdx) <> "666" And agstrSyohinData(24, xIdx) <> "777") Then
                If agstrSyohinData(345, xIdx) = "" Or IsNull(agstrSyohinData(345, xIdx)) Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "一括表示：殺菌方法"
                    agstrErrNaiyo(agErrCnt) = "「酒類識別区分」が「0：当該ケースに酒類を含まない」、かつ、「商品種別識別区分」が「1：通常商品（市販用）」または、「4：業務用商品」、かつ"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & "「ＪＩＣＦＳコード（標準分類）」が「100000～199999（199701は除く）」、かつ、「定貫/不定貫フラグ」が「1：定貫」の場合、"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & " 未入力はエラーとなります。"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & " ただし、「内容量単位コード」が「666：内容量値なし」または「777：内容量後日登録」の場合は、未入力でも問題ありません。"
                    agErrCnt = agErrCnt + 1
                End If
            End If

            '一括表示：凍結前加熱の有無
            If agstrSyohinData(112, xIdx) = "0" And (agstrSyohinData(21, xIdx) = "1" Or agstrSyohinData(21, xIdx) = "4") And _
              ((agstrSyohinData(12, xIdx) >= "100000" And agstrSyohinData(12, xIdx) <= "199700") Or (agstrSyohinData(12, xIdx) >= "199702" And agstrSyohinData(12, xIdx) <= "199999")) And _
               agstrSyohinData(62, xIdx) = "1" And _
              (agstrSyohinData(24, xIdx) <> "666" And agstrSyohinData(24, xIdx) <> "777") Then
                If agstrSyohinData(346, xIdx) = "" Or IsNull(agstrSyohinData(346, xIdx)) Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "一括表示：凍結前加熱の有無"
                    agstrErrNaiyo(agErrCnt) = "「酒類識別区分」が「0：当該ケースに酒類を含まない」、かつ、「商品種別識別区分」が「1：通常商品（市販用）」または、「4：業務用商品」、かつ"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & "「ＪＩＣＦＳコード（標準分類）」が「100000～199999（199701は除く）」、かつ、「定貫/不定貫フラグ」が「1：定貫」の場合、"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & " 未入力はエラーとなります。"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & " ただし、「内容量単位コード」が「666：内容量値なし」または「777：内容量後日登録」の場合は、未入力でも問題ありません。"
                    agErrCnt = agErrCnt + 1
                End If
            End If

            '一括表示：加熱調理の必要性
            If agstrSyohinData(112, xIdx) = "0" And (agstrSyohinData(21, xIdx) = "1" Or agstrSyohinData(21, xIdx) = "4") And _
              ((agstrSyohinData(12, xIdx) >= "100000" And agstrSyohinData(12, xIdx) <= "199700") Or (agstrSyohinData(12, xIdx) >= "199702" And agstrSyohinData(12, xIdx) <= "199999")) And _
               agstrSyohinData(62, xIdx) = "1" And _
              (agstrSyohinData(24, xIdx) <> "666" And agstrSyohinData(24, xIdx) <> "777") Then
                If agstrSyohinData(347, xIdx) = "" Or IsNull(agstrSyohinData(347, xIdx)) Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "一括表示：加熱調理の必要性"
                    agstrErrNaiyo(agErrCnt) = "「酒類識別区分」が「0：当該ケースに酒類を含まない」、かつ、「商品種別識別区分」が「1：通常商品（市販用）」または、「4：業務用商品」、かつ"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & "「ＪＩＣＦＳコード（標準分類）」が「100000～199999（199701は除く）」、かつ、「定貫/不定貫フラグ」が「1：定貫」の場合、"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & " 未入力はエラーとなります。"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & " ただし、「内容量単位コード」が「666：内容量値なし」または「777：内容量後日登録」の場合は、未入力でも問題ありません。"
                    agErrCnt = agErrCnt + 1
                End If
            End If

            '一括表示：でん粉含有量
            If agstrSyohinData(112, xIdx) = "0" And (agstrSyohinData(21, xIdx) = "1" Or agstrSyohinData(21, xIdx) = "4") And _
              ((agstrSyohinData(12, xIdx) >= "100000" And agstrSyohinData(12, xIdx) <= "199700") Or (agstrSyohinData(12, xIdx) >= "199702" And agstrSyohinData(12, xIdx) <= "199999")) Then
                If agstrSyohinData(348, xIdx) = "" Or IsNull(agstrSyohinData(348, xIdx)) Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "一括表示：でん粉含有量"
                    agstrErrNaiyo(agErrCnt) = "「酒類識別区分」が「0：当該ケースに酒類を含まない」、かつ、「商品種別識別区分」が「1：通常商品（市販用）」または、「4：業務用商品」、かつ"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & " 「ＪＩＣＦＳコード（標準分類）」が「100000～199999（199701は除く）」の場合、未入力はエラーとなります。  "
                    agErrCnt = agErrCnt + 1
                End If
            End If

            '一括表示：無脂乳固形分
            If agstrSyohinData(112, xIdx) = "0" And (agstrSyohinData(21, xIdx) = "1" Or agstrSyohinData(21, xIdx) = "4") And _
              ((agstrSyohinData(12, xIdx) >= "100000" And agstrSyohinData(12, xIdx) <= "199700") Or (agstrSyohinData(12, xIdx) >= "199702" And agstrSyohinData(12, xIdx) <= "199999")) Then
                If agstrSyohinData(349, xIdx) = "" Or IsNull(agstrSyohinData(349, xIdx)) Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "一括表示：無脂乳固形分"
                    agstrErrNaiyo(agErrCnt) = "「酒類識別区分」が「0：当該ケースに酒類を含まない」、かつ、「商品種別識別区分」が「1：通常商品（市販用）」または、「4：業務用商品」、かつ"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & " 「ＪＩＣＦＳコード（標準分類）」が「100000～199999（199701は除く）」の場合、未入力はエラーとなります。  "
                    agErrCnt = agErrCnt + 1
                End If
            End If

            '一括表示：乳脂肪分
            If agstrSyohinData(112, xIdx) = "0" And (agstrSyohinData(21, xIdx) = "1" Or agstrSyohinData(21, xIdx) = "4") And _
              ((agstrSyohinData(12, xIdx) >= "100000" And agstrSyohinData(12, xIdx) <= "199700") Or (agstrSyohinData(12, xIdx) >= "199702" And agstrSyohinData(12, xIdx) <= "199999")) Then
                If agstrSyohinData(350, xIdx) = "" Or IsNull(agstrSyohinData(350, xIdx)) Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "一括表示：乳脂肪分"
                    agstrErrNaiyo(agErrCnt) = "「酒類識別区分」が「0：当該ケースに酒類を含まない」、かつ、「商品種別識別区分」が「1：通常商品（市販用）」または、「4：業務用商品」、かつ"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & " 「ＪＩＣＦＳコード（標準分類）」が「100000～199999（199701は除く）」の場合、未入力はエラーとなります。  "
                    agErrCnt = agErrCnt + 1
                End If
            End If

            '一括表示：期限
            If agstrSyohinData(112, xIdx) = "0" And (agstrSyohinData(21, xIdx) = "1" Or agstrSyohinData(21, xIdx) = "4") And _
              ((agstrSyohinData(12, xIdx) >= "100000" And agstrSyohinData(12, xIdx) <= "199700") Or (agstrSyohinData(12, xIdx) >= "199702" And agstrSyohinData(12, xIdx) <= "199999")) Then
                If agstrSyohinData(351, xIdx) = "" Or IsNull(agstrSyohinData(351, xIdx)) Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "一括表示：期限"
                    agstrErrNaiyo(agErrCnt) = "「酒類識別区分」が「0：当該ケースに酒類を含まない」、かつ、「商品種別識別区分」が「1：通常商品（市販用）」または、「4：業務用商品」、かつ"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & " 「ＪＩＣＦＳコード（標準分類）」が「100000～199999（199701は除く）」の場合、未入力はエラーとなります。  "
                    agErrCnt = agErrCnt + 1
                End If
            End If

            '一括表示：その他表示
            If agstrSyohinData(112, xIdx) = "0" And (agstrSyohinData(21, xIdx) = "1" Or agstrSyohinData(21, xIdx) = "4") And _
              ((agstrSyohinData(12, xIdx) >= "100000" And agstrSyohinData(12, xIdx) <= "199700") Or (agstrSyohinData(12, xIdx) >= "199702" And agstrSyohinData(12, xIdx) <= "199999")) Then
                If agstrSyohinData(352, xIdx) = "" Or IsNull(agstrSyohinData(352, xIdx)) Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "一括表示：その他表示"
                    agstrErrNaiyo(agErrCnt) = "「酒類識別区分」が「0：当該ケースに酒類を含まない」、かつ、「商品種別識別区分」が「1：通常商品（市販用）」または、「4：業務用商品」、かつ"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & " 「ＪＩＣＦＳコード（標準分類）」が「100000～199999（199701は除く）」の場合、未入力はエラーとなります。  "
                    agErrCnt = agErrCnt + 1
                End If
            End If

            '産地表示対象原材料の名称
            If (agstrSyohinData(12, xIdx) >= "100000" And agstrSyohinData(12, xIdx) <= "199999") And _
               agstrSyohinData(21, xIdx) = "4" And _
               agstrSyohinData(112, xIdx) = "0" And _
               agstrSyohinData(353, xIdx) = "1" Then
                If agstrSyohinData(354, xIdx) = "" Or IsNull(agstrSyohinData(354, xIdx)) Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "産地表示対象原材料の名称"
                    agstrErrNaiyo(agErrCnt) = "「酒類識別区分」が「0：当該ケースに酒類を含まない」、かつ、「商品種別識別区分」が「4：業務用商品」、かつ、、"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & "「ＪＩＣＦＳコード（標準分類）」が「100000～199999（酒類・加工食品限定）」、かつ、"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & "「産地表示対象原材料の有無」が「1：あり」の場合、未入力はエラーとなります。"
                    agErrCnt = agErrCnt + 1
                End If
            End If

            '産地表示対象原材料の産地
            If (agstrSyohinData(12, xIdx) >= "100000" And agstrSyohinData(12, xIdx) <= "199999") And _
               agstrSyohinData(21, xIdx) = "4" And _
               agstrSyohinData(112, xIdx) = "0" And _
               agstrSyohinData(353, xIdx) = "1" Then
                If agstrSyohinData(355, xIdx) = "" Or IsNull(agstrSyohinData(355, xIdx)) Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "産地表示対象原材料の産地"
                    agstrErrNaiyo(agErrCnt) = "「酒類識別区分」が「0：当該ケースに酒類を含まない」、かつ、「商品種別識別区分」が「4：業務用商品」、かつ、"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & "「ＪＩＣＦＳコード（標準分類）」が「100000～199999（酒類・加工食品限定）」、かつ、"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & "「産地表示対象原材料の有無」が「1：あり」の場合、未入力はエラーとなります。"
                    agErrCnt = agErrCnt + 1
                End If
            End If


            '原材料（個別）
            If (agstrSyohinData(12, xIdx) >= "100000" And agstrSyohinData(12, xIdx) <= "199999") And _
               agstrSyohinData(21, xIdx) = "4" And _
               agstrSyohinData(112, xIdx) = "0" Then
                If (agstrSyohinData(180, xIdx) = "" Or IsNull(agstrSyohinData(180, xIdx))) And _
                   (agstrSyohinData(336, xIdx) = "" Or IsNull(agstrSyohinData(336, xIdx))) Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "原材料（個別）"
                    agstrErrNaiyo(agErrCnt) = "「酒類識別区分」が「0：当該ケースに酒類を含まない」、かつ、「商品種別識別区分」が「4：業務用商品」、かつ、"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & "「ＪＩＣＦＳコード（標準分類）」が「100000～199999（酒類・加工食品限定）」の場合、 "
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & " 「一括表示：原材料名」と「原材料（個別）」がともに未入力はエラーとなります。"
                    agErrCnt = agErrCnt + 1
                End If
            End If

            'アレルギー物質：カシューナッツ
            If agstrSyohinData(112, xIdx) = "0" And (agstrSyohinData(21, xIdx) = "1" Or agstrSyohinData(21, xIdx) = "4") And _
              ((agstrSyohinData(12, xIdx) >= "100000" And agstrSyohinData(12, xIdx) <= "199700") Or (agstrSyohinData(12, xIdx) >= "199702" And agstrSyohinData(12, xIdx) <= "199999")) Then
                If agstrSyohinData(372, xIdx) = "0" Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "アレルギー物質：カシューナッツ"
                    agstrErrNaiyo(agErrCnt) = "「酒類識別区分」が「0：当該ケースに酒類を含まない」、かつ、「商品種別識別区分」が「1：通常商品（市販用）」または、「4：業務用商品」、かつ"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & " 「ＪＩＣＦＳコード（標準分類）」が「100000～199999（199701は除く）」の場合、未入力はエラーとなります。  "
                    agErrCnt = agErrCnt + 1
                End If
            End If

            'アレルギー物質：ごま
            If agstrSyohinData(112, xIdx) = "0" And (agstrSyohinData(21, xIdx) = "1" Or agstrSyohinData(21, xIdx) = "4") And _
              ((agstrSyohinData(12, xIdx) >= "100000" And agstrSyohinData(12, xIdx) <= "199700") Or (agstrSyohinData(12, xIdx) >= "199702" And agstrSyohinData(12, xIdx) <= "199999")) Then
                If agstrSyohinData(373, xIdx) = "0" Then
                    agstrErrMstKbn(agErrCnt) = 0
                    agstrErrKomoku(agErrCnt) = "アレルギー物質：ごま"
                    agstrErrNaiyo(agErrCnt) = "「酒類識別区分」が「0：当該ケースに酒類を含まない」、かつ、「商品種別識別区分」が「1：通常商品（市販用）」または、「4：業務用商品」、かつ"
                    agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & " 「ＪＩＣＦＳコード（標準分類）」が「100000～199999（199701は除く）」の場合、未入力はエラーとなります。  "
                    agErrCnt = agErrCnt + 1
                End If
            End If
            
            'アレルギー物質：アーモンド ※特定ユーザー時のみ
            If agTokuteiUserFlag Then
                If agstrSyohinData(112, xIdx) = "0" And (agstrSyohinData(21, xIdx) = "1" Or agstrSyohinData(21, xIdx) = "4") And _
                  ((agstrSyohinData(12, xIdx) >= "100000" And agstrSyohinData(12, xIdx) <= "199700") Or (agstrSyohinData(12, xIdx) >= "199702" And agstrSyohinData(12, xIdx) <= "199999")) Then
                    If agstrSyohinData(374, xIdx) = "0" Then
                        agstrErrMstKbn(agErrCnt) = 0
                        agstrErrKomoku(agErrCnt) = "アレルギー物質：アーモンド"
                        agstrErrNaiyo(agErrCnt) = "「酒類識別区分」が「0：当該ケースに酒類を含まない」、かつ、「商品種別識別区分」が「1：通常商品（市販用）」または、「4：業務用商品」、かつ"
                        agstrErrNaiyo(agErrCnt) = agstrErrNaiyo(agErrCnt) & " 「ＪＩＣＦＳコード（標準分類）」が「100000～199999（199701は除く）」の場合、未入力はエラーとなります。  "
                        agErrCnt = agErrCnt + 1
                    End If
                End If
            End If
'2019/11/20 Add End

        Next
    End Select
    ' ---------------------- ●●商品情報 基本●● End ------------------------
            
    ' --- ITFｲﾚｷﾞｭﾗｰﾁｪｯｸ
     If Not afITFIrregularChk(vFlg) Then
        GoTo ErrorHandler
     End If
     
     ' --- 内訳情報ｲﾚｷﾞｭﾗｰﾁｪｯｸ
     If Not afUchiIrregularChk() Then
        GoTo ErrorHandler
     End If
    
    '正常終了
    afIrregularChk = True
    Exit Function

ErrorHandler:
    Call csInsLog(0, xSql, 0, Err.Number, Err.Description, "", "DataChk", False)
    If Err.Number = 0 Then
        If xChkResult = "ERROR" Then
            afIrregularChk = False
        End If
    Else
        afIrregularChk = False
    End If
End Function

Public Function afITFIrregularChk(ByVal vFlg As Integer) As Boolean
'************************************************************************
'*  関数名　　: afITFIrregularChk()
'*  機能概要　: ITFｲﾚｷﾞｭﾗｰﾁｪｯｸ
'*  引数　　　: vFlg : 呼出し元判定ﾌﾗｸﾞ
'*  戻り値　　: なし
'*  更新履歴　: 2010/01/08 新規作成  by 池松
'************************************************************************
    Dim xSql As String
    Dim xITF() As String
    Dim xIdx As Long

On Error GoTo ErrorHandler
    
    afITFIrregularChk = False
    
    ' ITF入力ﾁｪｯｸ --- Start
    xSql = "SELECT * FROM WM_FDBITF情報 "
    xSql = xSql & "WHERE "
    xSql = xSql & "業者CD = " & agGyosyaCd & " "
    xSql = xSql & "AND メーカーコード = '" & agMakerCd & "' "
    xSql = xSql & "AND メーカープライベートコード = '" & agMakerPrvCd & "' "
    xSql = xSql & "AND 共通商品コード = '" & agComItemCd & "' "
    xSql = xSql & "AND SESSIONID = '" & agstrSessionID & "' "
    xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"

    'sql実行
    Select Case cDaoSel2Mem(xSql, xITF())
    Case SQL_NG
        GoTo ErrorHandler
    Case SQL_SUCCESS
        For xIdx = 0 To UBound(xITF, 2)
            'ITFｺｰﾄﾞ識別区分
            If xITF(10, xIdx) = "1" Then
                If Len(xITF(3, xIdx)) = "14" Then
                Else
                    agstrErrMstKbn(agErrCnt) = 1
                    agstrErrKomoku(agErrCnt) = "ITFコード"
                    agstrErrNaiyo(agErrCnt) = "14桁のITFコードを登録してください。（" & xITF(3, xIdx) & "）"
                    agErrCnt = agErrCnt + 1
                End If
            ElseIf xITF(10, xIdx) = "2" Then
                If Len(xITF(3, xIdx)) = "16" Then
                Else
                    agstrErrMstKbn(agErrCnt) = 1
                    agstrErrKomoku(agErrCnt) = "ITFコード"
                    agstrErrNaiyo(agErrCnt) = "16桁のITFコードを登録してください。（" & xITF(3, xIdx) & "）"
                    agErrCnt = agErrCnt + 1
                End If
            End If

            'パック（中装）ＧＴＩＮ
            If xITF(25, xIdx) <> "" Then
                If (xITF(25, xIdx) = xITF(40, xIdx)) Or (xITF(25, xIdx) = xITF(54, xIdx)) Or (xITF(25, xIdx) = xITF(69, xIdx)) Then
                    agstrErrMstKbn(agErrCnt) = 1
                    agstrErrKomoku(agErrCnt) = "パック（中装）ＧＴＩＮ"
                    agstrErrNaiyo(agErrCnt) = "「ケース(外装)ＧＴＩＮ」、または「梱(バンド掛・半裁品)ＧＴＩＮ」「パレットＧＴＩＮ」いづれかと重複しています。（" & xITF(3, xIdx) & "）"
                    agErrCnt = agErrCnt + 1
                End If
                If xITF(25, xIdx) = agstrSyohinData(7, 0) And agstrSyohinData(18, 0) <> "2" Then
                    agstrErrMstKbn(agErrCnt) = 1
                    agstrErrKomoku(agErrCnt) = "パック（中装）ＧＴＩＮ"
                    agstrErrNaiyo(agErrCnt) = "商品情報「ＧＴＩＮ」との重複は、商品情報「単品(個装)・集合包装識別区分」が「2:パック(中装)」の場合に限ります。（" & xITF(3, xIdx) & "）"
                    agErrCnt = agErrCnt + 1
                End If
            End If
                
            'ケース(外装)ＧＴＩＮ
            If xITF(40, xIdx) <> "" Then
                If (xITF(40, xIdx) = xITF(25, xIdx)) Or (xITF(40, xIdx) = xITF(54, xIdx)) Or (xITF(40, xIdx) = xITF(69, xIdx)) Then
                    agstrErrMstKbn(agErrCnt) = 1
                    agstrErrKomoku(agErrCnt) = "ケース(外装)ＧＴＩＮ"
                    agstrErrNaiyo(agErrCnt) = "「パック(中装)ＧＴＩＮ」、または「梱(バンド掛・半裁品)ＧＴＩＮ」「パレットＧＴＩＮ」いづれかと重複しています。（" & xITF(3, xIdx) & "）"
                    agErrCnt = agErrCnt + 1
                End If
                If xITF(40, xIdx) = agstrSyohinData(7, 0) And agstrSyohinData(18, 0) <> "2" Then
                    agstrErrMstKbn(agErrCnt) = 1
                    agstrErrKomoku(agErrCnt) = "ケース(外装)ＧＴＩＮ"
                    agstrErrNaiyo(agErrCnt) = "商品情報「ＧＴＩＮ」との重複は、商品情報「単品(個装)・集合包装識別区分」が「2:パック(中装)」の場合に限ります。（" & xITF(3, xIdx) & "）"
                    agErrCnt = agErrCnt + 1
                End If
            End If
            
            '梱(バンド掛・半裁品)ＧＴＩＮ
            If xITF(54, xIdx) <> "" Then
                If (xITF(54, xIdx) = xITF(25, xIdx)) Or (xITF(54, xIdx) = xITF(40, xIdx)) Or (xITF(54, xIdx) = xITF(69, xIdx)) Then
                    agstrErrMstKbn(agErrCnt) = 1
                    agstrErrKomoku(agErrCnt) = "梱(バンド掛・半裁品)ＧＴＩＮ"
                    agstrErrNaiyo(agErrCnt) = "「パック(中装)ＧＴＩＮ」、または「ケース(外装)ＧＴＩＮ」「パレットＧＴＩＮ」いづれかと重複しています。（" & xITF(3, xIdx) & "）"
                    agErrCnt = agErrCnt + 1
                End If
                If xITF(54, xIdx) = agstrSyohinData(7, 0) And agstrSyohinData(18, 0) <> "2" Then
                    agstrErrMstKbn(agErrCnt) = 1
                    agstrErrKomoku(agErrCnt) = "ケース(外装)ＧＴＩＮ"
                    agstrErrNaiyo(agErrCnt) = "商品情報「ＧＴＩＮ」との重複は、商品情報「単品(個装)・集合包装識別区分」が「2:パック(中装)」の場合に限ります。（" & xITF(3, xIdx) & "）"
                    agErrCnt = agErrCnt + 1
                End If
            End If
    
            'パレットＧＴＩＮ
            If xITF(69, xIdx) <> "" Then
                If (xITF(69, xIdx) = xITF(25, xIdx)) Or (xITF(69, xIdx) = xITF(40, xIdx)) Or (xITF(69, xIdx) = xITF(54, xIdx)) Then
                    agstrErrMstKbn(agErrCnt) = 1
                    agstrErrKomoku(agErrCnt) = "パレットＧＴＩＮ"
                    agstrErrNaiyo(agErrCnt) = "「パック(中装)ＧＴＩＮ」、または「ケース(外装)ＧＴＩＮ」「梱(バンド掛・半裁品)ＧＴＩＮ」いづれかと重複しています。（" & xITF(3, xIdx) & "）"
                    agErrCnt = agErrCnt + 1
                End If
                If xITF(69, xIdx) = agstrSyohinData(7, 0) And agstrSyohinData(18, 0) <> "2" Then
                    agstrErrMstKbn(agErrCnt) = 1
                    agstrErrKomoku(agErrCnt) = "ケース(外装)ＧＴＩＮ"
                    agstrErrNaiyo(agErrCnt) = "商品情報「ＧＴＩＮ」との重複は、商品情報「単品(個装)・集合包装識別区分」が「2:パック(中装)」の場合に限ります。（" & xITF(3, xIdx) & "）"
                    agErrCnt = agErrCnt + 1
                End If
            End If

            'パック（中装）次下位層ＧＴＩＮ
            If xITF(26, xIdx) <> "" Then
                If (xITF(26, xIdx) = xITF(41, xIdx)) Or (xITF(26, xIdx) = xITF(55, xIdx)) Or (xITF(26, xIdx) = xITF(70, xIdx)) Then
                    agstrErrMstKbn(agErrCnt) = 1
                    agstrErrKomoku(agErrCnt) = "パック（中装）次下位層ＧＴＩＮ"
                    agstrErrNaiyo(agErrCnt) = "「ケース(外装)次下位層ＧＴＩＮ」、または「梱(バンド掛・半裁品)次下位層ＧＴＩＮ」「パレット次下位層ＧＴＩＮ」いづれかと重複しています。（" & xITF(3, xIdx) & "）"
                    agErrCnt = agErrCnt + 1
                End If
            End If
                'ケース(外装)次下位層ＧＴＩＮ
                If xITF(41, xIdx) <> "" Then
                    If (xITF(41, xIdx) = xITF(26, xIdx)) Or (xITF(41, xIdx) = xITF(55, xIdx)) Or (xITF(41, xIdx) = xITF(70, xIdx)) Then
                        agstrErrMstKbn(agErrCnt) = 1
                        agstrErrKomoku(agErrCnt) = "ケース(外装)次下位層ＧＴＩＮ"
                        agstrErrNaiyo(agErrCnt) = "「パック(中装)次下位層ＧＴＩＮ」、または「梱(バンド掛・半裁品)次下位層ＧＴＩＮ」「パレット次下位層ＧＴＩＮ」いづれかと重複しています。（" & xITF(3, xIdx) & "）"
                        agErrCnt = agErrCnt + 1
                    End If
                End If
                '梱(バンド掛・半裁品)次下位層ＧＴＩＮ
                If xITF(55, xIdx) <> "" Then
                    If (xITF(55, xIdx) = xITF(26, xIdx)) Or (xITF(55, xIdx) = xITF(41, xIdx)) Or (xITF(55, xIdx) = xITF(70, xIdx)) Then
                        agstrErrMstKbn(agErrCnt) = 1
                        agstrErrKomoku(agErrCnt) = "梱(バンド掛・半裁品)次下位層ＧＴＩＮ"
                        agstrErrNaiyo(agErrCnt) = "「パック(中装)次下位層ＧＴＩＮ」、または「ケース(外装)次下位層ＧＴＩＮ」「パレット次下位層ＧＴＩＮ」いづれかと重複しています。（" & xITF(3, xIdx) & "）"
                        agErrCnt = agErrCnt + 1
                    End If
                End If
                'パレット次下位層ＧＴＩＮ
                If xITF(70, xIdx) <> "" Then
                    If (xITF(70, xIdx) = xITF(26, xIdx)) Or (xITF(70, xIdx) = xITF(41, xIdx)) Or (xITF(70, xIdx) = xITF(55, xIdx)) Then
                        agstrErrMstKbn(agErrCnt) = 1
                        agstrErrKomoku(agErrCnt) = "パレット次下位層ＧＴＩＮ"
                        agstrErrNaiyo(agErrCnt) = "「パック(中装)次下位層ＧＴＩＮ」、または「ケース(外装)次下位層ＧＴＩＮ」「梱(バンド掛・半裁品)次下位層ＧＴＩＮ」いづれかと重複しています。（" & xITF(3, xIdx) & "）"
                        agErrCnt = agErrCnt + 1
                    End If
                End If
                
            'パック（中装）単品入数
            If xITF(27, xIdx) <> "0" Or xITF(27, xIdx) <> "" Then
            Else
                If IsNull(xITF(28, xIdx)) Or xITF(28, xIdx) = "" Then
                    xITF(28, xIdx) = 0
                End If
                If IsNull(xITF(29, xIdx)) Or xITF(29, xIdx) = "" Then
                    xITF(29, xIdx) = 0
                End If
                If IsNull(xITF(30, xIdx)) Or xITF(30, xIdx) = "" Then
                    xITF(30, xIdx) = 0
                End If
                If IsNull(xITF(33, xIdx)) Or xITF(33, xIdx) = "" Then
                    xITF(33, xIdx) = 0
                End If
                If IsNull(xITF(32, xIdx)) Or xITF(32, xIdx) = "" Then
                    xITF(32, xIdx) = 0
                End If
                If xITF(25, xIdx) <> "" Or xITF(26, xIdx) <> "" Or CCur(xITF(28, xIdx)) > 0 Or CCur(xITF(29, xIdx)) > 0 Or CCur(xITF(30, xIdx)) > 0 Or xITF(31, xIdx) <> "" Or CCur(xITF(32, xIdx)) > 0 Or CCur(xITF(33, xIdx)) > 0 Or xITF(34, xIdx) <> "" Or xITF(35, xIdx) <> "" Or xITF(36, xIdx) <> "" Or xITF(37, xIdx) <> "" Or xITF(38, xIdx) <> "" Then
                    agstrErrMstKbn(agErrCnt) = 1
                    agstrErrKomoku(agErrCnt) = "パック（中装）単品入数"
                    agstrErrNaiyo(agErrCnt) = "0(ゼロ)より大きい入数を入力してください。（" & xITF(3, xIdx) & "）"
                    agErrCnt = agErrCnt + 1
                End If
            End If
            'パック（中装）サイズ(縦)
            If xITF(28, xIdx) = "0" And agstrSyohinData(18, 0) = "2" Then
                agstrErrMstKbn(agErrCnt) = 1
                agstrErrKomoku(agErrCnt) = "パック（中装）サイズ(縦)"
                agstrErrNaiyo(agErrCnt) = "商品情報「単品(個装)・集合包装識別区分」が「2:パック(中装)」の場合、0(ゼロ)より大きい入数を入力してください。（" & xITF(3, xIdx) & "）"
                agErrCnt = agErrCnt + 1
            End If
            'パック（中装）サイズ(横)
            If xITF(29, xIdx) = "0" And agstrSyohinData(18, 0) = "2" Then
                agstrErrMstKbn(agErrCnt) = 1
                agstrErrKomoku(agErrCnt) = "パック（中装）サイズ(横)"
                agstrErrNaiyo(agErrCnt) = "商品情報「単品(個装)・集合包装識別区分」が「2:パック(中装)」の場合、0(ゼロ)より大きい入数を入力してください。（" & xITF(3, xIdx) & "）"
                agErrCnt = agErrCnt + 1
            End If
            'パック（中装）サイズ(高さ)
            If xITF(30, xIdx) = "0" And agstrSyohinData(18, 0) = "2" Then
                agstrErrMstKbn(agErrCnt) = 1
                agstrErrKomoku(agErrCnt) = "パック（中装）サイズ(高さ)"
                agstrErrNaiyo(agErrCnt) = "商品情報「単品(個装)・集合包装識別区分」が「2:パック(中装)」の場合、0(ゼロ)より大きい入数を入力してください。（" & xITF(3, xIdx) & "）"
                agErrCnt = agErrCnt + 1
            End If
            'パック（中装）包装区分
            If xITF(31, xIdx) = "" And agstrSyohinData(18, 0) = "2" Then
                agstrErrMstKbn(agErrCnt) = 1
                agstrErrKomoku(agErrCnt) = "パック（中装）包装区分"
                agstrErrNaiyo(agErrCnt) = "商品情報「単品(個装)・集合包装識別区分」が「2:パック(中装)」の場合、包装形態を選択してください。（" & xITF(3, xIdx) & "）"
                agErrCnt = agErrCnt + 1
            End If
            'パック（中装）重量
            If xITF(32, xIdx) = "0" And agstrSyohinData(18, 0) = "2" Then
                agstrErrMstKbn(agErrCnt) = 1
                agstrErrKomoku(agErrCnt) = "パック（中装）重量"
                agstrErrNaiyo(agErrCnt) = "商品情報「単品(個装)・集合包装識別区分」が「2:パック(中装)」の場合、0(ゼロ)より大きい入数を入力してください。（" & xITF(3, xIdx) & "）"
                agErrCnt = agErrCnt + 1
            End If
            'パック（中装）共通商品コード
            If xITF(35, xIdx) = agstrSyohinData(2, 0) And agstrSyohinData(18, 0) <> "2" Then
                agstrErrMstKbn(agErrCnt) = 1
                agstrErrKomoku(agErrCnt) = "パック（中装）共通商品コード"
                agstrErrNaiyo(agErrCnt) = "商品情報「共通商品コード」との重複は、商品情報「単品(個装)・集合包装識別区分」が「2:パック(中装)」の場合に限ります。（" & xITF(3, xIdx) & "）"
                agErrCnt = agErrCnt + 1
            End If
            'ケース（外装）サイズ(縦)
            If xITF(43, xIdx) = "0" And agstrSyohinData(18, 0) = "3" Then
                agstrErrMstKbn(agErrCnt) = 1
                agstrErrKomoku(agErrCnt) = "ケース（外装）サイズ(縦)"
                agstrErrNaiyo(agErrCnt) = "商品情報「単品(個装)・集合包装識別区分」が「3:ケース(外装)」の場合、0(ゼロ)より大きい入数を入力してください。（" & xITF(3, xIdx) & "）"
                agErrCnt = agErrCnt + 1
            End If
            'ケース（外装）サイズ(横)
            If xITF(44, xIdx) = "0" And agstrSyohinData(18, 0) = "3" Then
                agstrErrMstKbn(agErrCnt) = 1
                agstrErrKomoku(agErrCnt) = "ケース（外装）サイズ(横)"
                agstrErrNaiyo(agErrCnt) = "商品情報「単品(個装)・集合包装識別区分」が「3:ケース(外装)」の場合、0(ゼロ)より大きい入数を入力してください。（" & xITF(3, xIdx) & "）"
                agErrCnt = agErrCnt + 1
            End If
            'ケース（外装）サイズ(高さ)
            If xITF(45, xIdx) = "0" And agstrSyohinData(18, 0) = "3" Then
                agstrErrMstKbn(agErrCnt) = 1
                agstrErrKomoku(agErrCnt) = "ケース（外装）サイズ(高さ)"
                agstrErrNaiyo(agErrCnt) = "商品情報「単品(個装)・集合包装識別区分」が「3:ケース(外装)」の場合、0(ゼロ)より大きい入数を入力してください。（" & xITF(3, xIdx) & "）"
                agErrCnt = agErrCnt + 1
            End If
            'ケース（外装）サイズ(重量)
            If xITF(46, xIdx) = "0" And agstrSyohinData(18, 0) = "3" Then
                agstrErrMstKbn(agErrCnt) = 1
                agstrErrKomoku(agErrCnt) = "ケース（外装）サイズ(重量)"
                agstrErrNaiyo(agErrCnt) = "商品情報「単品(個装)・集合包装識別区分」が「3:ケース(外装)」の場合、0(ゼロ)より大きい入数を入力してください。（" & xITF(3, xIdx) & "）"
                agErrCnt = agErrCnt + 1
            End If
            'ケース（外装）共通商品コード
            If xITF(49, xIdx) = agstrSyohinData(2, 0) And agstrSyohinData(18, 0) <> "3" Then
                agstrErrMstKbn(agErrCnt) = 1
                agstrErrKomoku(agErrCnt) = "ケース（外装）共通商品コード"
                agstrErrNaiyo(agErrCnt) = "商品情報「共通商品コード」との重複は、商品情報「単品(個装)・集合包装識別区分」が「3:ケース(外装)」の場合に限ります。（" & xITF(3, xIdx) & "）"
                agErrCnt = agErrCnt + 1
            End If
            '梱（バンド掛・半裁品）単品入数
            If xITF(56, xIdx) = "" Or xITF(56, xIdx) = "0" Then
                If IsNull(xITF(57, xIdx)) Or xITF(57, xIdx) = "" Then
                    xITF(57, xIdx) = 0
                End If
                If IsNull(xITF(58, xIdx)) Or xITF(58, xIdx) = "" Then
                    xITF(58, xIdx) = 0
                End If
                If IsNull(xITF(59, xIdx)) Or xITF(59, xIdx) = "" Then
                    xITF(59, xIdx) = 0
                End If
                If IsNull(xITF(60, xIdx)) Or xITF(60, xIdx) = "" Then
                    xITF(60, xIdx) = 0
                End If
                If IsNull(xITF(61, xIdx)) Or xITF(61, xIdx) = "" Then
                    xITF(61, xIdx) = 0
                End If
                If xITF(54, xIdx) <> "" Or xITF(55, xIdx) <> "" Or CCur(xITF(57, xIdx)) > 0 Or CCur(xITF(58, xIdx)) > 0 Or CCur(xITF(59, xIdx)) > 0 Or CCur(xITF(60, xIdx)) > 0 Or CCur(xITF(61, xIdx)) > 0 Or xITF(62, xIdx) <> "" Or xITF(63, xIdx) <> "" Or xITF(64, xIdx) <> "" Or xITF(65, xIdx) <> "" Or xITF(66, xIdx) <> "" Or xITF(67, xIdx) <> "" Or xITF(68, xIdx) <> "" Then
                    agstrErrMstKbn(agErrCnt) = 1
                    agstrErrKomoku(agErrCnt) = "梱（バンド掛・半裁品）単品入数"
                    agstrErrNaiyo(agErrCnt) = "0(ゼロ)より大きい入数を入力してください。（" & xITF(3, xIdx) & "）"
                    agErrCnt = agErrCnt + 1
                End If
            End If
            '梱（バンド掛・半裁品）サイズ(縦)
            If xITF(57, xIdx) = "0" And agstrSyohinData(18, 0) = "5" Then
                agstrErrMstKbn(agErrCnt) = 1
                agstrErrKomoku(agErrCnt) = "梱（バンド掛・半裁品）サイズ(縦)"
                agstrErrNaiyo(agErrCnt) = "商品情報「単品(個装)・集合包装識別区分」が「5:梱(バンド掛・半裁品)」の場合、0(ゼロ)より大きい入数を入力してください。（" & xITF(3, xIdx) & "）"
                agErrCnt = agErrCnt + 1
            End If
            '梱（バンド掛・半裁品）サイズ(横)
            If xITF(58, xIdx) = "0" And agstrSyohinData(18, 0) = "5" Then
                agstrErrMstKbn(agErrCnt) = 1
                agstrErrKomoku(agErrCnt) = "梱（バンド掛・半裁品）サイズ(横)"
                agstrErrNaiyo(agErrCnt) = "商品情報「単品(個装)・集合包装識別区分」が「5:梱(バンド掛・半裁品)」の場合、0(ゼロ)より大きい入数を入力してください。（" & xITF(3, xIdx) & "）"
                agErrCnt = agErrCnt + 1
            End If
            '梱（バンド掛・半裁品）サイズ(高さ)
            If xITF(59, xIdx) = "0" And agstrSyohinData(18, 0) = "5" Then
                agstrErrMstKbn(agErrCnt) = 1
                agstrErrKomoku(agErrCnt) = "梱（バンド掛・半裁品）サイズ(高さ)"
                agstrErrNaiyo(agErrCnt) = "商品情報「単品(個装)・集合包装識別区分」が「5:梱(バンド掛・半裁品)」の場合、0(ゼロ)より大きい入数を入力してください。（" & xITF(3, xIdx) & "）"
                agErrCnt = agErrCnt + 1
            End If
            '梱（バンド掛・半裁品）サイズ(重量)
            If xITF(60, xIdx) = "0" And agstrSyohinData(18, 0) = "5" Then
                agstrErrMstKbn(agErrCnt) = 1
                agstrErrKomoku(agErrCnt) = "梱（バンド掛・半裁品）サイズ(重量)"
                agstrErrNaiyo(agErrCnt) = "商品情報「単品(個装)・集合包装識別区分」が「5:梱(バンド掛・半裁品)」の場合、0(ゼロ)より大きい入数を入力してください。（" & xITF(3, xIdx) & "）"
                agErrCnt = agErrCnt + 1
            End If
            '梱（バンド掛・半裁品）共通商品コード
            If xITF(63, xIdx) = agstrSyohinData(2, 0) And agstrSyohinData(18, 0) <> "5" Then
                agstrErrMstKbn(agErrCnt) = 1
                agstrErrKomoku(agErrCnt) = "梱（バンド掛・半裁品）共通商品コード"
                agstrErrNaiyo(agErrCnt) = "商品情報「共通商品コード」との重複は、商品情報「単品(個装)・集合包装識別区分」が「5:梱(バンド掛・半裁品))」の場合に限ります。（" & xITF(3, xIdx) & "）"
                agErrCnt = agErrCnt + 1
            End If
            
            'バンド掛・半裁品区分
            If xITF(56, xIdx) = "" Or IsNull(xITF(56, xIdx)) Then
                xITF(56, xIdx) = 0
            End If
            If CCur(xITF(56, xIdx)) > 1 And (xITF(68, xIdx) = "" Or IsNull(xITF(68, xIdx))) Then
                agstrErrMstKbn(agErrCnt) = 1
                agstrErrKomoku(agErrCnt) = "バンド掛・半裁品区分"
                agstrErrNaiyo(agErrCnt) = "「梱（バンド掛・半裁品）単品入数」が１以上の場合、選択してください。（" & xITF(3, xIdx) & "）"
                agErrCnt = agErrCnt + 1
            End If
            
            '以下、パレット関連項目は、fmp020の時のみチェック
            If vFlg = P_CON_FLG_FMP020 Then
                'パレット単品入数
                If xITF(71, xIdx) = "" Or xITF(71, xIdx) = "0" Then
                    If IsNull(xITF(72, xIdx)) Or xITF(72, xIdx) = "" Then
                        xITF(72, xIdx) = 0
                    End If
                    If IsNull(xITF(73, xIdx)) Or xITF(73, xIdx) = "" Then
                        xITF(73, xIdx) = 0
                    End If
                    If IsNull(xITF(74, xIdx)) Or xITF(74, xIdx) = "" Then
                        xITF(74, xIdx) = 0
                    End If
                    If IsNull(xITF(75, xIdx)) Or xITF(75, xIdx) = "" Then
                        xITF(75, xIdx) = 0
                    End If
                    If IsNull(xITF(76, xIdx)) Or xITF(76, xIdx) = "" Then
                        xITF(76, xIdx) = 0
                    End If
                    If xITF(69, xIdx) <> "" Or xITF(70, xIdx) <> "" Or CCur(xITF(72, xIdx)) > 0 Or CCur(xITF(73, xIdx)) > 0 Or CCur(xITF(74, xIdx)) > 0 Or CCur(xITF(75, xIdx)) > 0 Or CCur(xITF(76, xIdx)) > 0 Or xITF(77, xIdx) <> "" Or xITF(78, xIdx) <> "" Or xITF(86, xIdx) <> "" Or xITF(87, xIdx) <> "" Then
                        agstrErrMstKbn(agErrCnt) = 1
                        agstrErrKomoku(agErrCnt) = "パレット単品入数"
                        agstrErrNaiyo(agErrCnt) = "0(ゼロ)より大きい入数を入力してください。（" & xITF(3, xIdx) & "）"
                        agErrCnt = agErrCnt + 1
                    End If
                End If
                'パレットサイズ(縦)
                If xITF(72, xIdx) = "0" And agstrSyohinData(18, 0) = "6" Then
                    agstrErrMstKbn(agErrCnt) = 1
                    agstrErrKomoku(agErrCnt) = "パレットサイズ(縦)"
                    agstrErrNaiyo(agErrCnt) = "商品情報「単品(個装)・集合包装識別区分」が「6:パレット」の場合、0(ゼロ)より大きい入数を入力してください。（" & xITF(3, xIdx) & "）"
                    agErrCnt = agErrCnt + 1
                End If
                'パレットサイズ(横)
                If xITF(73, xIdx) = "0" And agstrSyohinData(18, 0) = "6" Then
                    agstrErrMstKbn(agErrCnt) = 1
                    agstrErrKomoku(agErrCnt) = "パレットサイズ(横)"
                    agstrErrNaiyo(agErrCnt) = "商品情報「単品(個装)・集合包装識別区分」が「6:パレット」の場合、0(ゼロ)より大きい入数を入力してください。（" & xITF(3, xIdx) & "）"
                    agErrCnt = agErrCnt + 1
                End If
                'パレットサイズ(高さ)
                If xITF(74, xIdx) = "0" And agstrSyohinData(18, 0) = "6" Then
                    agstrErrMstKbn(agErrCnt) = 1
                    agstrErrKomoku(agErrCnt) = "パレットサイズ(高さ)"
                    agstrErrNaiyo(agErrCnt) = "商品情報「単品(個装)・集合包装識別区分」が「6:パレット」の場合、0(ゼロ)より大きい入数を入力してください。（" & xITF(3, xIdx) & "）"
                    agErrCnt = agErrCnt + 1
                End If
                'パレット重量
                If xITF(75, xIdx) = "0" And agstrSyohinData(18, 0) = "6" Then
                    agstrErrMstKbn(agErrCnt) = 1
                    agstrErrKomoku(agErrCnt) = "パレット重量"
                    agstrErrNaiyo(agErrCnt) = "商品情報「単品(個装)・集合包装識別区分」が「6:パレット」の場合、0(ゼロ)より大きい入数を入力してください。（" & xITF(3, xIdx) & "）"
                    agErrCnt = agErrCnt + 1
                End If
                
                'パレット当たり積載数量
                If xITF(71, xIdx) = "" Or IsNull(xITF(71, xIdx)) Then
                    xITF(71, xIdx) = 0
                End If
                If CCur(xITF(71, xIdx)) > 1 And (xITF(85, xIdx) = "" Or IsNull(xITF(85, xIdx))) Then
                    agstrErrMstKbn(agErrCnt) = 1
                    agstrErrKomoku(agErrCnt) = "パレット当たり積載数量"
                    agstrErrNaiyo(agErrCnt) = "「パレット単品入数」が１以上の場合、登録してください。（" & xITF(3, xIdx) & "）"
                    agErrCnt = agErrCnt + 1
                End If
            End If
            
            '単品(個装)共通商品コード
            If xITF(93, xIdx) = agstrSyohinData(2, 0) And Not (agstrSyohinData(18, 0) = "1" Or agstrSyohinData(18, 0) = "4") Then
                agstrErrMstKbn(agErrCnt) = 1
                agstrErrKomoku(agErrCnt) = "単品(個装)共通商品コード"
                agstrErrNaiyo(agErrCnt) = "商品情報「共通商品コード」との重複は、商品情報「単品(個装)・集合包装識別区分」が「1:単品(個装)」「4:セット(ギフト商品)」の場合に限ります。（" & xITF(3, xIdx) & "）"
                agErrCnt = agErrCnt + 1
            End If
        Next
    End Select
    ' ITF入力ﾁｪｯｸ --- End
    
    '正常終了
    afITFIrregularChk = True
    Exit Function

ErrorHandler:

End Function

Public Function afUchiIrregularChk() As Boolean
'************************************************************************
'*  関数名　　: afUchiIrregularChk()
'*  機能概要　: 内訳情報ｲﾚｷﾞｭﾗｰﾁｪｯｸ
'*  引数　　　: なし
'*  戻り値　　: なし
'*  更新履歴　: 2010/01/08 新規作成  by 池松
'*          　: 2010/07/12 Rev 10.7.1 チェック変更  by M.Iiduka
'************************************************************************
    Dim xSql As String
    Dim xData() As String
    Dim xSyohin() As String
    Dim xIdx As Long
    Dim xErrFlg As Boolean
    
    Const CON_MPCD = 2         'メーカープライベートコード項目連番
    Const CON_UCHIMPCD = 4     '内訳情報のメーカープライベートコード項目連番
    Const CON_COMITEMCD = 3    '共通商品コード項目連番
    Const CON_UCHICITEMCD = 5  '内訳情報の共通商品コード項目連番

On Error GoTo ErrorHandler
    
    afUchiIrregularChk = False
    
    '初期値設定
    xErrFlg = False
    
    xSql = "SELECT "
    xSql = xSql & "ﾒｰｶｰｺｰﾄﾞ区分, メーカーコード, メーカープライベートコード, "
    xSql = xSql & "共通商品コード, 内訳商品のメーカープライベートコード, 内訳商品の共通商品コード, 個入数 "
    xSql = xSql & "FROM WM_FDB内訳情報 "
    xSql = xSql & "WHERE "
    xSql = xSql & "業者CD = " & agGyosyaCd & " "
    xSql = xSql & "AND メーカーコード = '" & agMakerCd & "' "
    xSql = xSql & "AND メーカープライベートコード = '" & agMakerPrvCd & "' "
    xSql = xSql & "AND 共通商品コード = '" & agComItemCd & "' "
    xSql = xSql & "AND SESSIONID = '" & agstrSessionID & "' "
    xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"

    'sql実行
    Select Case cDaoSel2Mem(xSql, xData())
    Case SQL_NG
        GoTo ErrorHandler
    Case SQL_SUCCESS
        'ﾃﾞｰﾀがある場合、ｲﾚｷﾞｭﾗｰﾁｪｯｸを行う
        For xIdx = 0 To UBound(xData, 2)
            'ｲﾚｷﾞｭﾗｰ1 : 共通商品ｺｰﾄﾞ、ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞと内訳情報の●●が同一の場合
            If CStr(xData(CON_MPCD, xIdx) & xData(CON_COMITEMCD, xIdx)) = CStr(xData(CON_UCHIMPCD, xIdx) & xData(CON_UCHICITEMCD, xIdx)) Then
                agstrErrMstKbn(agErrCnt) = 2
                agstrErrKomoku(agErrCnt) = "内訳情報のメーカープライベートコード"
                agstrErrNaiyo(agErrCnt) = "メーカープライベートコード + 共通商品コード と 内訳情報のメーカープライベートコード + 内訳情報の共通商品コード が重複しています。"
                agErrCnt = agErrCnt + 1
            End If

            'ｲﾚｷﾞｭﾗｰ2 : 内訳情報の共通商品ｺｰﾄﾞ、ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞを持つ商品が商品基本にない場合
            If agTblFlg = 0 Then
                xSql = "SELECT COUNT(*) FROM M_FDB商品情報_商品基本他 "
            Else
                xSql = "SELECT COUNT(*) FROM M_FDB商品情報_商品基本他_企業 "
            End If
            
            xSql = xSql & "WHERE "
            xSql = xSql & "共通商品コード = '" & xData(CON_UCHICITEMCD, xIdx) & "' AND "
            xSql = xSql & "メーカープライベートコード = '" & xData(CON_UCHIMPCD, xIdx) & "' "
            
            'SQL実行
            Select Case cDaoSel2Mem(xSql, xSyohin())
            Case SQL_NG
                GoTo ErrorHandler
            Case SQL_DATA_NONE
                xErrFlg = True
            Case SQL_SUCCESS
                If CLng(xSyohin(0, 0)) <= 0 Then
                    xErrFlg = True
                End If
            End Select
            
            If xErrFlg = True Then
                'ﾒｯｾｰｼﾞ設定 -> 内訳の共通商品ｺｰﾄﾞ・ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞは、ｴﾗｰではなく警告としてﾒｯｾｰｼﾞ表示
                agstrWarnMstKbn(agWarnCnt) = 2
                agstrWarnKomoku(agWarnCnt) = "内訳情報の共通商品コード"
                agstrWarnNaiyo(agWarnCnt) = "該当のメーカープライベートコードと共通商品コードを持つ商品が存在しません。（" & xData(CON_UCHIMPCD, xIdx) & "）"
                agWarnCnt = agWarnCnt + 1
            End If
        Next
    End Select
    
    '正常終了
    afUchiIrregularChk = True
    Exit Function

ErrorHandler:
    afUchiIrregularChk = False
End Function

Public Function afChkList() As Boolean
'************************************************************************
'*  関数名　　: Function afChkList
'*  機能概要　: リストの一致する項目か否かをチェックする
'*  引数　　　: なし
'*  戻り値　　: true(正常) or false（異常終了)
'*  更新履歴　: 2010/01/09 新規作成  by 池松
'************************************************************************
    Dim xSql As String
    Dim xSyohin() As String
    Dim xKoumokuNm() As String
    Dim xMstKoumokuNm() As String
    Dim xIdx As Long
    Dim xCnt As Long
    Dim xCnt2 As Long
    Dim xChkFlg As Boolean
    Dim xErrFlg As Boolean

On Error GoTo ErrorHandler
    
    afChkList = False
    
    '初期値設定
    xErrFlg = False

    'ﾁｪｯｸ対象項目取得
    xSql = ""
    xSql = xSql & "SELECT 項目名, Replace(登録ﾃｰﾌﾞﾙ名, '_特定ﾕｰｻﾞ専用', '') AS 登録ﾃｰﾌﾞﾙ名, ﾏｽﾀ識別CD, 項目連番 "
    xSql = xSql & "  FROM (SELECT * FROM M_FDBﾏｽﾀ項目名管理 "
    If agTokuteiUserFlag Then
        xSql = xSql & "         UNION ALL "
        xSql = xSql & "        SELECT * FROM M_FDBﾏｽﾀ項目名管理_特定ﾕｰｻﾞ専用 "
    End If
    xSql = xSql & "       ) AS M_FDBﾏｽﾀ項目名管理"
    xSql = xSql & " WHERE 要素 = 1"
    xSql = xSql & " ORDER BY ﾏｽﾀ識別CD"
    'SQL実行
    Select Case cDaoSel2Mem(xSql, xKoumokuNm())
    Case SQL_NG
        GoTo ErrorHandler
    Case SQL_SUCCESS
        'チェック対象情報取得
        xSql = "SELECT "
        For xIdx = 0 To UBound(xKoumokuNm, 2)
            If InStr(xKoumokuNm(0, xIdx), "：") <> 0 Or InStr(xKoumokuNm(0, xIdx), "（") <> 0 Or InStr(xKoumokuNm(0, xIdx), "）") <> 0 _
                Or InStr(xKoumokuNm(0, xIdx), "＜") <> 0 Or InStr(xKoumokuNm(0, xIdx), "＞") <> 0 Or InStr(xKoumokuNm(0, xIdx), "/") <> 0 _
                Or InStr(xKoumokuNm(0, xIdx), "・") <> 0 Or InStr(xKoumokuNm(0, xIdx), "－") <> 0 Or InStr(xKoumokuNm(0, xIdx), "、") <> 0 _
                Or InStr(xKoumokuNm(0, xIdx), "＋") <> 0 Then
                xSql = xSql & "W" & xKoumokuNm(1, xIdx) & ".[" & xKoumokuNm(0, xIdx) & "]"
            Else
                xSql = xSql & "W" & xKoumokuNm(1, xIdx) & "." & xKoumokuNm(0, xIdx)
            End If
            If xIdx <> UBound(xKoumokuNm, 2) Then
                xSql = xSql & ","
            End If
        Next
        xSql = xSql & " ,WM_FDBITF情報.業者CD, WM_FDB内訳情報.業者CD,WM_FDB画像情報.業者CD"
        xSql = xSql & " FROM WM_FDB商品情報_商品基本他 "
        xSql = xSql & agKihonSQL & " " & agITFSQL & " " & agUchiSQL & " " & agGazouSQL
        xSql = xSql & "WHERE "
        xSql = xSql & "WM_FDB商品情報_商品基本他.業者CD = " & agGyosyaCd & " "
        xSql = xSql & "AND WM_FDB商品情報_商品基本他.メーカーコード = '" & agMakerCd & "' "
        xSql = xSql & "AND WM_FDB商品情報_商品基本他.メーカープライベートコード = '" & agMakerPrvCd & "' "
        xSql = xSql & "AND WM_FDB商品情報_商品基本他.共通商品コード = '" & agComItemCd & "' "
        xSql = xSql & "AND WM_FDB商品情報_商品基本他.SESSIONID = '" & agstrSessionID & "' "
        xSql = xSql & "AND WM_FDB商品情報_商品基本他.作成日時 = '" & agstrWkTime & "'"
        
        'SQL実行
        Select Case cDaoSel2Mem(xSql, xSyohin)
        Case SQL_NG
            GoTo ErrorHandler
        Case SQL_SUCCESS
            For xIdx = 0 To UBound(xSyohin, 1) - 3
                xChkFlg = True
                '商品情報_基本以外は設定があるもののみﾁｪｯｸ
                Select Case xKoumokuNm(1, xIdx)
                Case "M_FDBITF情報"
                    If IsNull(xSyohin(UBound(xKoumokuNm, 2) + 1, 0)) Or xSyohin(UBound(xKoumokuNm, 2) + 1, 0) = "" Then
                        xChkFlg = False
                    End If
                Case "M_FDB内訳情報"
                    If IsNull(xSyohin(UBound(xKoumokuNm, 2) + 2, 0)) Or xSyohin(UBound(xKoumokuNm, 2) + 2, 0) = "" Then
                        xChkFlg = False
                    End If
                
                Case "M_FDB画像情報"
                    If IsNull(xSyohin(UBound(xKoumokuNm, 2) + 3, 0)) Or xSyohin(UBound(xKoumokuNm, 2) + 3, 0) = "" Then
                        xChkFlg = False
                    End If
                End Select
                
                If xChkFlg = True Then
                    
                    '項目がnullでなければ実行する
                    If xSyohin(xIdx, 0) <> "" Then
                    
                        'ﾏｽﾀｺｰﾄﾞﾘｽﾄより、ｺｰﾄﾞﾘｽﾄ取得
                        xSql = "SELECT "
                        xSql = xSql & "ｺｰﾄﾞ値 FROM M_FDBﾏｽﾀｺｰﾄﾞﾘｽﾄ "
                        xSql = xSql & "WHERE "
                        xSql = xSql & "ﾏｽﾀ識別CD = " & xKoumokuNm(2, xIdx)
                        xSql = xSql & " AND "
                        xSql = xSql & "項目連番 = " & xKoumokuNm(3, xIdx)
                        
                        'sql実行
                        Select Case cDaoSel2Mem(xSql, xMstKoumokuNm)
                        Case SQL_NG
                            GoTo ErrorHandler
                        Case SQL_SUCCESS
                            For xCnt2 = 0 To UBound(xMstKoumokuNm, 2)
                                If xSyohin(xIdx, 0) = xMstKoumokuNm(0, xCnt2) Then
                                    xErrFlg = False
                                    Exit For
                                Else
                                    xErrFlg = True
                                End If
                            Next
                        End Select
                        
                        
                        If xErrFlg = True Then
                            agstrErrMstKbn(agErrCnt) = xKoumokuNm(2, xCnt2)
                            agstrErrKomoku(agErrCnt) = xKoumokuNm(0, xIdx)
                            agstrErrNaiyo(agErrCnt) = "選択できない値です。リストの項目から選択してください。"
                            agErrCnt = agErrCnt + 1
                        End If
                    End If
                End If
            Next
        End Select
    End Select
    
    '正常終了
    afChkList = True
    Exit Function

ErrorHandler:
    afChkList = False
End Function


Public Function chkUseSource(ByVal vInputData As String) As String
'************************************************************************
'*  関数名　　: Function chkUseSource
'*  機能概要　: 使用資材の入力チェック
'*  引数　　　: なし
'*  戻り値　　: OK: ﾁｪｯｸOK / NG：ﾁｪｯｸNG / ERROR : ﾁｪｯｸｴﾗｰ
'*  更新履歴　: 2010/01/18 新規作成  by 池松
'************************************************************************
Dim xSql As String
Dim xMasterList() As String
Dim xIdx As Long
Dim xIdx2 As Long
Dim xChkData As String
Dim xChkFlg As Boolean
Dim strSplit() As String

    '# エラートラップを設定する
     On Error GoTo ErrorHandler
    
    '初期値設定
    chkUseSource = "NG"
    
    '空文字の場合はOK
    If IsNull(vInputData) Or Trim(vInputData) = "" Then
        chkUseSource = "OK"
        Exit Function
    End If
    

    '区切り文字で分割
    xChkFlg = False
    strSplit = Split(vInputData, P_CON_CHAR_DELIMITER)
    
    'ﾘｽﾄをﾏｽﾀより取得
    xSql = "SELECT ｺｰﾄﾞ値 FROM M_FDBﾏｽﾀｺｰﾄﾞﾘｽﾄ"
    xSql = xSql & " WHERE ﾏｽﾀ識別CD=0 AND 項目連番=309 "
    xSql = xSql & " ORDER BY ｺｰﾄﾞ値"
    
    'sql実行
    Select Case cDaoSel2Mem(xSql, xMasterList())
    Case SQL_NG
        GoTo ErrorHandler
    Case SQL_SUCCESS
        'ﾘｽﾄﾁｪｯｸ
        For xIdx = 0 To UBound(strSplit)
            xChkFlg = False
            For xIdx2 = 0 To UBound(xMasterList, 2)
            
                '入力値が空の場合($$)、ﾁｪｯｸOK
                If strSplit(xIdx) = "" Then
                    xChkFlg = True
                    Exit For
                End If
            
                If strSplit(xIdx) = xMasterList(0, xIdx2) Then
                    xChkFlg = True
                    Exit For
                End If
            Next
            
            '入力値がﾘｽﾄと一致してる場合、次の値のﾁｪｯｸを行う
            If xChkFlg = False Then
                Exit For
            End If
        Next
    End Select
    
    
    '返り値設定
    If xChkFlg = True Then
        chkUseSource = "OK"
    End If
    
Exit Function

'# エラートラップ
ErrorHandler:
'# 戻り値
    chkUseSource = "ERROR"

End Function







Public Function afErrTblInsert() As Boolean
'************************************************************************
'*  関数名　　: Function afErrTblInsert
'*  機能概要　: WM_FDB商品情報登録エラーにエラー情報を登録する
'*  引数　　　: なし
'*  戻り値　　: true(正常) or false（異常終了)
'*  更新履歴　: 2010/01/05 新規作成  by 池松
'************************************************************************
    Dim xSql As String
    Dim xIdx As Long

On Error GoTo ErrorHandler
    
    afErrTblInsert = False
    
    '同一のエラー情報を削除する
    xSql = ""
    xSql = xSql & "DELETE FROM WM_FDB商品情報登録ｴﾗｰ "
    xSql = xSql & " WHERE SESSIONID = '" & agstrSessionID & "' "
    xSql = xSql & "   AND 作成日時 = '" & agstrWkTime & "'"
    'SQL実行
    adoConn.Execute xSql
    If Err <> 0 Then
        GoTo ErrorHandler
    End If
    
    'トランザクション
    adoConn.BeginTrans
        
    'エラー内容登録
    For xIdx = 0 To UBound(agstrErrMstKbn)
        If agstrErrMstKbn(xIdx) = "" Then
            Exit For
        End If
        xSql = "INSERT INTO WM_FDB商品情報登録ｴﾗｰ VALUES('" & agstrSessionID & "', '"
        xSql = xSql & agstrWkTime & "', " & Int(agstrErrMstKbn(xIdx)) & ", '"
        xSql = xSql & agstrErrKomoku(xIdx) & "', '" & agstrErrNaiyo(xIdx) & "', 0)"
        'SQL実行
        adoConn.Execute xSql
        If Err <> 0 Then
            'エラー発生時、ロールバックする
            adoConn.RollbackTrans
            GoTo ErrorHandler
        End If
    Next
    
    '警告内容登録(警告ﾌﾗｸﾞに1をセット)
    For xIdx = 0 To UBound(agstrWarnMstKbn)
        If agstrWarnMstKbn(xIdx) = "" Then
            Exit For
        End If
        xSql = "INSERT INTO WM_FDB商品情報登録ｴﾗｰ VALUES('" & agstrSessionID & "', '"
        xSql = xSql & agstrWkTime & "', " & Int(agstrWarnMstKbn(xIdx)) & ", '"
        xSql = xSql & agstrWarnKomoku(xIdx) & "', '" & agstrWarnNaiyo(xIdx) & "', 1)"
        'SQL実行
        adoConn.Execute xSql
        If Err <> 0 Then
            'エラー発生時、ロールバックする
            adoConn.RollbackTrans
            GoTo ErrorHandler
        End If
    Next

    'コミット
    adoConn.CommitTrans
    
    '正常終了
    afErrTblInsert = True
    Exit Function

ErrorHandler:
    
End Function

Public Function afLUpdTblInsert() As Boolean
'************************************************************************
'*  関数名　　: Function afLUpdTblInsert
'*  機能概要　: L_FDB商品情報アップデートに結果を登録する
'*  引数　　　: なし
'*  戻り値　　: true(正常) or false（異常終了)
'*  更新履歴　: 2010/01/06 新規作成  by 池松
'************************************************************************
    Dim xSql As String
    Dim xSql2 As String
    Dim xData() As String
    Dim xErrMsg As String
    Dim xExistFlg As Boolean
    Dim xIdx As Long

On Error GoTo ErrorHandler
    
    afLUpdTblInsert = False
    
    '既存のテーブルデータを取得する
    xSql = "SELECT COUNT(行番号) FROM L_FDB商品情報ｱｯﾌﾟﾛｰﾄﾞ結果 "
    If agKanrenUserID <> "" Then
        xSql = xSql & " WHERE ﾕｰｻﾞID = '" & agKanrenUserID & "'"
        xSql = xSql & " AND 企業CD = " & agKanrenKigyoCd
    Else
        xSql = xSql & " WHERE ﾕｰｻﾞID = '" & agstrLogonID & "'"
        xSql = xSql & " AND 企業CD = " & agstrWkComCd
    End If
    'SQL実行
    Select Case cDaoSel2Mem(xSql, xData)
        Case SQL_NG
            GoTo ErrorHandler
    End Select
    
    
    'SQL共通部分を作成しておく
    xSql = "INSERT INTO L_FDB商品情報ｱｯﾌﾟﾛｰﾄﾞ結果 "
    xSql = xSql & " ( ﾕｰｻﾞID,企業CD,行番号,ﾒｯｾｰｼﾞ,作成日付)"
    xSql = xSql & " VALUES ("
    If agKanrenUserID <> "" Then
        xSql = xSql & "'" & agKanrenUserID & "',"
        xSql = xSql & agKanrenKigyoCd & ", "
    Else
        xSql = xSql & "'" & agstrLogonID & "',"
        xSql = xSql & agstrWkComCd & ","
    End If
    
    'トランザクション
    adoConn.BeginTrans
    
    If agErrCnt = 0 Then
        '共通チェックでエラーなし、かつ既存データも0件なら、"正常終了"を登録
        If xData(0, 0) = 0 Then
            xSql2 = 1 & ", "
            xSql2 = xSql2 & "'正常終了',"
            xSql2 = xSql2 & "'" & agstrWkTime & "')"
            'SQL実行
            adoConn.Execute xSql & xSql2
            If Err <> 0 Then
                'エラー発生時、ロールバックする
                adoConn.RollbackTrans
                GoTo ErrorHandler
            End If
        Else
            '共通チェックでエラー無しのため、Insert処理を行わない(VB側でｴﾗｰあり)
            afLUpdTblInsert = True
            Exit Function
        End If
    Else
        'エラー内容登録処理
        For xIdx = 0 To UBound(agstrErrMstKbn)
            If agstrErrMstKbn(xIdx) = "" Then
                Exit For
            End If
            xSql2 = xData(0, 0) + xIdx + 1 & ", "
            xSql2 = xSql2 & "'" & agstrErrKomoku(xIdx) & "：" & agstrErrNaiyo(xIdx) & "',"
            xSql2 = xSql2 & "'" & agstrWkTime & "')"
            'SQL実行
            adoConn.Execute xSql & xSql2
            If Err <> 0 Then
                'エラー発生時、ロールバックする
                adoConn.RollbackTrans
                GoTo ErrorHandler
            End If
        Next
    End If
    
    'コミット
    adoConn.CommitTrans
    
    '正常終了
    afLUpdTblInsert = True
    Exit Function

ErrorHandler:
    
End Function

