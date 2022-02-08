Attribute VB_Name = "ggp110"
'************************************************************************
'   プログラム名 ：売上出庫処理(GGP110)
'************************************************************************
Option Explicit
Option Base 0

Dim agLogFlg As String                'ﾛｸﾞ吐出しﾌﾗｸﾞ(INIより取得)
Dim apstrStartTime As String          '処理開始時間
Dim apstrEndTime As String            '処理終了時間
Dim apKigyoKikanSta As String         '企業ごとの期間開始日
Dim apstrTaisyobiTbl() As String
Dim apstrTaisyobi As String           '処理対象日
Dim apstrKikanSta As String           '期間開始日
Dim apstrKikanEnd As String           '期間終了日
Dim apintResult As Integer            '処理店舗件数
Dim apintDateIdx As Integer           '日付ループ用index
Dim apblnZaikoFlg As Boolean          'G_在庫F 有無ﾌﾗｸﾞ(true;有 false;無)
Dim apblnTenpoSyokuzaiFlg As Boolean  'VM_企業店舗食材 有無ﾌﾗｸﾞ(true;有 false;無)
Dim apstrNengetuFrZCtrl As String     'M_在庫ｺﾝﾄﾛｰﾙの締年月より求めた年月
Dim apstrYokuShimebiFrZCtrl As String 'M_在庫ｺﾝﾄﾛｰﾙの締年月より求めた翌締日
Dim apstrYokuShimebi As String        '翌締日

Dim apShimebi As Integer              '決算日
Dim apGatsudoFlg As Integer           '月度ﾌﾗｸﾞ
Dim apintTenpoTanka As Double        'VM_企業店舗食材の店舗単価
Dim apintHonbuTanka As Double        'VM_企業店舗食材の本部単価

'対象企業・店舗格納配列
Dim apKigyoTenpoTbl() As String
'　index = 1次元
Const COL_KIGYOCD As Integer = 0
Const COL_TENPOCD As Integer = 1
Const COL_SHIMENENGETU As Integer = 2
Const COL_TANKAKBN As Integer = 3     '単価計算区分(0:最終仕入単価 1;現移動平均単価)
'　index = 2次元
Dim apintTenpoIdx As Integer

'ﾒﾆｭｰ格納配列
Dim apstrMenuTbl() As String
'　index = 1次元
Const COLM_MENUCD As Integer = 0
'　index = 2次元
Dim apintMenuIdx As Integer

'ﾚｼﾋﾟ格納配列
Dim apstrRecipeTbl() As String
'　index = 1次元
Const COLR_SYOKUZAICD As Integer = 0
Const COLR_SURYO As Integer = 1
'　index = 2次元
Dim apintRecipeIdx As Integer

'G_在庫F格納配列
Dim apstrZaikoTbl() As String
'　index = 1次元
Const COLZ_NENGETSU As Integer = 0
Const COLZ_TOUGETUSAISYUTANKA As Integer = 1
Const COLZ_YOKUGETUSAISYUTANKA As Integer = 2
Const COLZ_GENIDOUTANKA As Integer = 3


Private Sub Main()
'************************************************************************
'* 関数名　　: Private Sub Main()
'* 版数　　　: 001
'* 機能概要　: 売上出庫更新
'* 引数　　　: なし
'* 戻り値　　: なし
'* 備考　　　:
'* 更新履歴　: 2002/02/01 Ver 001 版数を001とする  by 田代
'* 更新履歴　: 2008/01/08 Ver 8.1.8 M_店舗ﾚｼﾋﾟ・M_基本食材対応、ｽﾄｱﾄﾞ→VBに改修　by 大庭
'*         　: Rev 15.4.24 新在庫棚卸管理対応(旧モジュール使用企業 かつ 在庫締め処理中以外の企業が対象)  by 土井
'*         　: Rev 15.10.8 ポケットフーズ(80098520)のみデータ移行済=1でも処理対象とする(新在庫旧レシピ対応) by tamura
'*         　: Rev 18.4.24  サーバー移行によるタイムアウト対応 by tamura
'*         　: Rev 22.2.8   No.213 ポケットフーズ様専用画面ブラウザ対応（s-1090）ポケットフーズ暫定対応解除 by tamura
'************************************************************************
Dim xWKigyoCd As String  '企業ブレーク判定用
Dim xSql As String
Dim xDataTbl(5, 0) As String
Dim xIdx As Integer
Dim xDateIdx As Long
Dim xDataFlg As Boolean
Dim xTempRecipeTbl() As String

 On Error GoTo Error_Proc
 

    '二重起動チェック
    If Not cAppDupChk() Then
        End
    End If
    
    '処理開始時間取得
    apstrStartTime = Format(Now, "yyyy/mm/dd hh:nn:ss")

    'INIﾌｧｲﾙより
    '--ﾛｸﾞ吐き出しﾌﾗｸﾞ取得
    agLogFlg = Trim(INIGetSettingString("LOG", "ggp110", CurDir & "\CONST.INI"))
    If agLogFlg = "" Then agLogFlg = "0"
 
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("Main", "処理開始", "ggp110", CInt(agLogFlg))

    'ﾃﾞｰﾀﾍﾞｰｽ接続
    If Not cfConnectDatabase() Then
        Call csPutLog("Main", "ﾃﾞｰﾀﾍﾞｰｽ接続失敗", "Err_ggp110")
        End
    End If
    
    '対象の企業・店舗の取得
    xSql = "select M_在庫ｺﾝﾄﾛｰﾙ.企業CD, M_店舗.店舗CD, M_在庫ｺﾝﾄﾛｰﾙ.締年月, M_在庫ｺﾝﾄﾛｰﾙ.単価計算区分 "
    xSql = xSql & "from M_在庫ｺﾝﾄﾛｰﾙ "
    xSql = xSql & "left join M_店舗 "
    xSql = xSql & "  on M_在庫ｺﾝﾄﾛｰﾙ.企業CD=M_店舗.企業CD "
    xSql = xSql & " where M_在庫ｺﾝﾄﾛｰﾙ.企業CD in (select 企業CD from M_ﾚｼﾋﾟ Union select 企業CD from M_店舗ﾚｼﾋﾟ)"
    xSql = xSql & "  and M_在庫ｺﾝﾄﾛｰﾙ.売上出庫ﾌﾗｸﾞ=0"
    xSql = xSql & "  and M_在庫ｺﾝﾄﾛｰﾙ.ﾃﾞｰﾀ移行済ﾌﾗｸﾞ=0"
    xSql = xSql & "  and not exists (select * from G_在庫締管理F where 企業CD=M_在庫ｺﾝﾄﾛｰﾙ.企業CD and 処理ｽﾃｰﾀｽ=1)"
    
    If Command() <> "" Then
        xSql = xSql & " and M_在庫ｺﾝﾄﾛｰﾙ.企業CD=" & Command
    End If
    
    Select Case cDaoSel2Mem(xSql, apKigyoTenpoTbl())
    
        Case SQL_DATA_NONE    'ﾃﾞｰﾀ無し
            GoTo End_Proc
        Case SQL_NG           'ｴﾗｰ
            Call csPutLog("Main", dbErrDescription, "Err_ggp110")
            GoTo Error_Proc
    End Select
    
    
    '対象店舗分ループ
    xWKigyoCd = ""
    For apintTenpoIdx = 0 To UBound(apKigyoTenpoTbl, 2)
    
        'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
        Call csPutLog("Main", "処理対象企業【" & apKigyoTenpoTbl(COL_KIGYOCD, apintTenpoIdx) & "】" & _
                                      "店舗【" & apKigyoTenpoTbl(COL_TENPOCD, apintTenpoIdx) & "】", "ggp110", CInt(agLogFlg))
      
        '企業ブレイク時
        If xWKigyoCd <> apKigyoTenpoTbl(COL_KIGYOCD, apintTenpoIdx) Then
        
            '企業ごとに対象期間開始日・終了日取得
            If Not afGetKikan() Then GoTo Error_Proc

            xWKigyoCd = apKigyoTenpoTbl(COL_KIGYOCD, apintTenpoIdx)
            
        End If
    
        '店舗毎にG_売上出庫管理Fの売上日から対象期間開始日を取得
        If Not afGetTenpoKikan() Then GoTo Error_Proc


        '対象データの有無チェック
        If Not afChkMenu(xDataFlg) Then GoTo Error_Proc


        If xDataFlg = True Then  ' データ有り
        
            '★データがある日付でループ
            For xDateIdx = 0 To UBound(apstrTaisyobiTbl, 2)
           
                apstrTaisyobi = apstrTaisyobiTbl(0, xDateIdx) '対象日
                
                'トランザクション開始
                adoConn.BeginTrans
            
                '対象日に既に存在する出庫FをDelete,在庫Fﾏｲﾅｽ
                If Not afDelSyukoF() Then GoTo Error_Proc
            
            
                '日別ﾒﾆｭｰFから対象ﾒﾆｭｰを取得
                Select Case afGetMenu()
                Case SQL_NG          'ｴﾗｰ
                    GoTo Error_Proc
                
                Case SQL_DATA_NONE   'ﾃﾞｰﾀ無し→次の日へ
                
                Case SQL_SUCCESS     'ﾃﾞｰﾀ有り
                    
                    
                    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
                    Call csPutLog("Main", "G_出庫F･G_在庫F更新", "ggp110", CInt(agLogFlg))
                
                    '★取得したﾒﾆｭｰ毎に処理
                    For apintMenuIdx = 0 To UBound(apstrMenuTbl, 2)
                    
                        'cfExpandMenuの引数用に、配列xDataTblに1ﾚｺｰﾄﾞ分ﾃﾞｰﾀを移す
                        For xIdx = 0 To 5
                            xDataTbl(xIdx, 0) = apstrMenuTbl(xIdx, apintMenuIdx)
                        Next
                        
                        'ﾚｼﾋﾟ展開して食材単位に分解
                        '引数→①企業CD
                        '　　　②ﾒﾆｭｰ配列(ﾒﾆｭｰCD,数量,ﾒﾆｭｰ区分(0:ﾒﾆｭｰ,1:半製品),新旧区分(0:共通,1:旧ﾒﾆｭｰ,2:新ﾒﾆｭｰ),業態CD,店舗CD),
                        '　　　③結果格納配列
                        Erase apstrRecipeTbl
                        Erase xTempRecipeTbl
                        If Not cfExpandMenu(apKigyoTenpoTbl(COL_KIGYOCD, apintTenpoIdx), xDataTbl, xTempRecipeTbl) Then
                            GoTo Error_Proc
                        End If
                        
                        '一旦WKに入れて、データを再抽出
                        If Not afInsWkRecipe(xTempRecipeTbl) Then GoTo Error_Proc
                                            
                        
                        '★取得したﾚｼﾋﾟ毎に処理
                        For apintRecipeIdx = 0 To cGetArrayCount(apstrRecipeTbl) - 1
                        
                        
                            '食材CDが取得されなかったデータは処理なし
                            If apstrRecipeTbl(COLR_SYOKUZAICD, apintRecipeIdx) <> "" Then
                            
                                'G_在庫F存在ﾁｪｯｸ
                                If Not afChkZaikoF(apstrRecipeTbl(COLR_SYOKUZAICD, apintRecipeIdx)) Then GoTo Error_Proc
                                
                                'G_在庫Fがない場合→VM_企業店舗食材より単価を取得
                                If apblnZaikoFlg = False Then
                                    If Not afGetSyokuzaiTanka() Then GoTo Error_Proc
                                End If
    
                                'VM_企業店舗食材にもﾃﾞｰﾀがない場合は、処理なし
                                If Not (apblnZaikoFlg = False And apblnTenpoSyokuzaiFlg = False) Then
                                
                                    'G_出庫F登録
                                    If Not afInsSyukoF() Then GoTo Error_Proc
            
                                    'G_在庫F登録・更新
                                    If Not afUpdZaikoF(apstrMenuTbl(COLM_MENUCD, apintMenuIdx), _
                                                       apstrRecipeTbl(COLR_SYOKUZAICD, apintRecipeIdx)) Then GoTo Error_Proc
        
                                End If
                                
    
                            End If
    
                        Next apintRecipeIdx
    
                    Next apintMenuIdx
                
                    
                    'G_売上出庫管理F更新
                    If Not afUpdKanriF() Then GoTo Error_Proc
                            
                End Select
    
                'ｺﾐｯﾄ
                adoConn.CommitTrans
        
            Next xDateIdx
        
        End If
        
    
        '処理店舗件数カウントUP
        apintResult = apintResult + 1
    
    Next apintTenpoIdx
    
    

'===== 終了処理 =====
End_Proc:
    apstrEndTime = Format(Now, "yyyy/mm/dd hh:nn:ss")

    Call csInsBatchLog("ggp110", apstrStartTime, apstrEndTime, "正常終了")  'ﾊﾞｯﾁ管理F登録
    Call asSetLogData               'Lﾒｰﾙ用ﾒｯｾｰｼﾞ作成
    Call csLMailSet(agstrLogData()) 'Lﾒｰﾙ登録

    'データベース切断
    Call cfCloseDatabase

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("Main", "処理終了", "ggp110", CInt(agLogFlg))

Exit Sub


'===== 異常処理 =====
Error_Proc:

    If dbErrDescription = "" Then
        dbErrDescription = Err.Description
    End If
    Call asErrorSet(dbErrDescription)
    dbErrDescription = Replace(dbErrDescription, "'", "")
    apstrEndTime = Format(Now, "yyyy/mm/dd hh:nn:ss")
    Call csInsBatchLog("ggp110", apstrStartTime, apstrEndTime, CStr(dbErrDescription))  'ﾊﾞｯﾁ管理F登録
    Call asSetLogData                 'Lﾒｰﾙ用ﾒｯｾｰｼﾞ作成
    Call csLMailSet(agstrLogData())   'Lﾒｰﾙ登録
    
    'データベース切断
    Call cfCloseDatabase

End Sub


Private Function afGetKikan() As Boolean
'************************************************************************
'* 関数名　　: afGetKikan
'* 機能概要　: 企業毎に対象期間開始日・終了日・対象年月・翌締日を取得
'* 引数　　　:
'* 戻り値　　: true 成功  false 失敗
'* 備考　　　:
'* 更新履歴　: 2008/01/08 新規作成  by 大庭
'************************************************************************
Dim xSql As String
Dim xTemp As String
Dim xDataTbl() As String
Dim xGatsudo As String

On Error GoTo ErrProc

afGetKikan = False

    '対象企業の月度情報取得
    xSql = "select 決算日, 月度ﾌﾗｸﾞ "
    xSql = xSql & "from M_企業 "
    xSql = xSql & "where 企業CD=" & apKigyoTenpoTbl(COL_KIGYOCD, apintTenpoIdx)

    Select Case cDaoSel2Mem(xSql, xDataTbl)
    
    Case SQL_NG
        GoTo ErrProc
    
    Case SQL_DATA_NONE
        dbErrDescription = "M_企業データ無し"
        Exit Function
        
    Case SQL_SUCCESS
    
        apShimebi = CInt(xDataTbl(0, 0))    '決算日
        apGatsudoFlg = CInt(xDataTbl(1, 0)) '月度ﾌﾗｸﾞ
        
        'M_在庫ｺﾝﾄﾛｰﾙの締年月が存在する場合
        If apKigyoTenpoTbl(COL_SHIMENENGETU, apintTenpoIdx) <> "" Then
            
            '対象期間開始日→締年月+1ヶ月の月度開始日取得
            Call csGetGetudoDate(DateAdd("m", 1, apKigyoTenpoTbl(COL_SHIMENENGETU, apintTenpoIdx)), apShimebi, apGatsudoFlg, apKigyoKikanSta, xTemp)
        
            '対象期間終了日→締年月+2ヶ月の月度終了日取得
            Call csGetGetudoDate(DateAdd("m", 2, apKigyoTenpoTbl(COL_SHIMENENGETU, apintTenpoIdx)), apShimebi, apGatsudoFlg, xTemp, apstrKikanEnd)
        
            'ｼｽﾃﾑ日付<上で求めた期間終了日→ｼｽﾃﾑ日付が期間終了日
            If Format(Now, "yyyy/mm/dd") < apstrKikanEnd Then
                apstrKikanEnd = Format(Now, "yyyy/mm/dd")
            End If
        
            '対象年月
            apstrNengetuFrZCtrl = Format(DateAdd("m", 1, apKigyoTenpoTbl(COL_SHIMENENGETU, apintTenpoIdx)), "yyyy/mm")
            
            '翌締日
            Call csGetGetudoDate(apstrNengetuFrZCtrl, apShimebi, apGatsudoFlg, xTemp, apstrYokuShimebiFrZCtrl)
            
        Else
            '対象年月→ｼｽﾃﾑ日付-1ヶ月の月度
            Call csGetGetudo(Format(DateAdd("m", -1, Now), "yyyy/mm/dd"), apShimebi, apGatsudoFlg, apstrNengetuFrZCtrl)
            
            '対象期間開始日→ｼｽﾃﾑ日付-1ヶ月の月度開始日を取得 / 翌締日取得
            Call csGetGetudoDate(apstrNengetuFrZCtrl, apShimebi, apGatsudoFlg, apKigyoKikanSta, apstrYokuShimebiFrZCtrl)
        
            '対象期間終了日→ｼｽﾃﾑ日付
            apstrKikanEnd = Format(Now, "yyyy/mm/dd")
            
        End If

    End Select
        
afGetKikan = True
   
Exit Function
           
'===== 異常処理 =====
ErrProc:
    If dbErrDescription = "" Then
        dbErrDescription = Err.Description
    End If
    Call csPutLog("afGetKikan", dbErrDescription, "Err_ggp110")

End Function


Private Function afGetTenpoKikan() As Boolean
'************************************************************************
'* 関数名　　: afGetKikan
'* 機能概要　: 店舗毎にG_売上出庫管理Fの売上日から対象期間開始日を取得
'* 引数　　　:
'* 戻り値　　: true 成功  false 失敗
'* 備考　　　:
'* 更新履歴　: 2008/01/08 新規作成  by 大庭
'************************************************************************
Dim xSql As String
Dim xDataTbl() As String

On Error GoTo ErrProc

afGetTenpoKikan = False

    xSql = "select 売上日 from G_売上出庫管理F "
    xSql = xSql & "where 企業CD=" & apKigyoTenpoTbl(COL_KIGYOCD, apintTenpoIdx)
    xSql = xSql & "  and 店舗CD=" & apKigyoTenpoTbl(COL_TENPOCD, apintTenpoIdx)
    
    Select Case cDaoSel2Mem(xSql, xDataTbl)

    Case SQL_SUCCESS
        If apKigyoKikanSta < xDataTbl(0, 0) Then
            apstrKikanSta = DateAdd("d", 1, xDataTbl(0, 0))
        Else
            apstrKikanSta = apKigyoKikanSta
        End If
    Case SQL_DATA_NONE
        apstrKikanSta = apKigyoKikanSta
    Case SQL_NG
        GoTo ErrProc
    End Select
   
afGetTenpoKikan = True

Exit Function
           
'===== 異常処理 =====
ErrProc:
    If dbErrDescription = "" Then
        dbErrDescription = Err.Description
    End If
    Call csPutLog("afGetKikan", dbErrDescription, "Err_ggp110")

End Function

Private Function afChkMenu(ByRef vbln As Boolean) As Boolean
'************************************************************************
'* 関数名　　: afChkMenu
'* 機能概要　: 対象データの有無をチェック
'* 引数　　　: vbln(out)  true データ有り false データ無し
'* 戻り値　　: true 成功  false 失敗
'* 備考　　　:
'* 更新履歴　: 2008/01/08 新規作成  by 大庭
'************************************************************************
afChkMenu = False
Dim xSql As String

On Error GoTo ErrProc

    If apstrKikanSta > apstrKikanEnd Then
        vbln = False
        afChkMenu = True
        Exit Function
    End If

    xSql = "select distinct 売上日 from A_日別ﾒﾆｭｰF "
    xSql = xSql & "Where A_日別ﾒﾆｭｰF.企業CD=" & apKigyoTenpoTbl(COL_KIGYOCD, apintTenpoIdx)
    xSql = xSql & "  and A_日別ﾒﾆｭｰF.店舗CD=" & apKigyoTenpoTbl(COL_TENPOCD, apintTenpoIdx)
    xSql = xSql & "  and A_日別ﾒﾆｭｰF.売上日 between '" & apstrKikanSta & "' and '" & apstrKikanEnd & "'"
    Select Case cDaoSel2Mem(xSql, apstrTaisyobiTbl)

    Case SQL_NG           'ｴﾗｰ
        GoTo ErrProc
        
    Case SQL_DATA_NONE
        Call csPutLog("afChkMenu", apstrKikanSta & "～" & apstrKikanEnd & "データ無し", "ggp110", CInt(agLogFlg))
        vbln = False
    
    Case SQL_SUCCESS
        vbln = True
        
    End Select

afChkMenu = True

Exit Function
           
'===== 異常処理 =====
ErrProc:
    
    If dbErrDescription = "" Then
        dbErrDescription = Err.Description
    End If
    Call csPutLog("afChkMenu", dbErrDescription, "Err_ggp110")

End Function


Private Function afDelSyukoF() As Boolean
'************************************************************************
'* 関数名　　: afDelSyukoF
'* 機能概要　: 対象売上日の出庫FをDelete、在庫Fよりﾏｲﾅｽ
'* 引数　　　:
'* 戻り値　　: true 成功  false 失敗
'* 備考　　　:
'* 更新履歴　: 2008/01/08 新規作成  by 大庭
'************************************************************************
Dim xSql As String
Dim xIdx As Long
Dim xDataTbl() As String
Const COL_MENUCD As Integer = 0
Const COL_SYOKUZAICD As Integer = 1

afDelSyukoF = False

On Error GoTo ErrProc


    'G_出庫Fの存在チェック
    
    xSql = "select ﾒﾆｭｰCD,企業食材CD from G_出庫F "
    xSql = xSql & "where 企業CD=" & apKigyoTenpoTbl(COL_KIGYOCD, apintTenpoIdx)
    xSql = xSql & "  and 店舗CD=" & apKigyoTenpoTbl(COL_TENPOCD, apintTenpoIdx)
    xSql = xSql & "  and 出庫日='" & apstrTaisyobi & "'"
    xSql = xSql & "  and 出庫区分=0"
    
    Select Case cDaoSel2Mem(xSql, xDataTbl)
    
    Case SQL_NG           'ｴﾗｰ
        GoTo ErrProc
    
    Case SQL_SUCCESS      'ﾃﾞｰﾀ有り
        
        'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
        Call csPutLog("afInsSyukoF", apstrTaisyobi & " 出庫F削除･G_在庫Fﾏｲﾅｽ", "ggp110", CInt(agLogFlg))
    
        For xIdx = 0 To UBound(xDataTbl, 2)
        
            'G_在庫F存在ﾁｪｯｸ
            If Not afChkZaikoF(xDataTbl(COL_SYOKUZAICD, xIdx)) Then GoTo ErrProc
        
            'G_在庫Fよりdelete分をﾏｲﾅｽ
            If Not afUpdZaikoF(xDataTbl(COL_MENUCD, xIdx), xDataTbl(COL_SYOKUZAICD, xIdx), "-") Then
                Exit Function
            End If
        Next
        
        'G_出庫F delete
        xSql = "delete from G_出庫F "
        xSql = xSql & "where 企業CD=" & apKigyoTenpoTbl(COL_KIGYOCD, apintTenpoIdx)
        xSql = xSql & "  and 店舗CD=" & apKigyoTenpoTbl(COL_TENPOCD, apintTenpoIdx)
        xSql = xSql & "  and 出庫日='" & apstrTaisyobi & "'"
        xSql = xSql & "  and 出庫区分=0"
    
        'SQL実行
        adoConn.Execute xSql

    End Select

afDelSyukoF = True

Exit Function
           
'===== 異常処理 =====
ErrProc:
    'ﾛｰﾙﾊﾞｯｸ
    adoConn.RollbackTrans
    
    If dbErrDescription = "" Then
        dbErrDescription = Err.Description
    End If
    Call csPutLog("afDelSyukoF", dbErrDescription & "【SQL】" & xSql, "Err_ggp110")

End Function


Private Function afGetMenu()
'************************************************************************
'* 関数名　　: afGetMenu
'* 機能概要　: 日別ﾒﾆｭｰFから対象ﾒﾆｭｰを取得
'* 引数　　　:
'* 戻り値　　: SQL_SUCCESS 成功  SQL_NG 失敗  SQL_DATA_NONE ﾃﾞｰﾀ無し
'* 備考　　　:
'* 更新履歴　: 2008/01/08 新規作成  by 大庭
'*         　: Rev 18.4.24  サーバー移行によるタイムアウト対応 by tamura
'************************************************************************
Dim xSql As String
Dim xDataTbl() As String

afGetMenu = False

On Error GoTo ErrProc
                           
    xSql = "select A_日別ﾒﾆｭｰF.ﾒﾆｭｰCD,"
    xSql = xSql & "A_日別ﾒﾆｭｰF.数量,"
    xSql = xSql & "0,"
    xSql = xSql & "VM_店舗使用ﾒﾆｭｰ.新旧区分,"
    xSql = xSql & "VM_店舗使用ﾒﾆｭｰ.業態CD,"
    xSql = xSql & "A_日別ﾒﾆｭｰF.店舗CD "
    xSql = xSql & "from A_日別ﾒﾆｭｰF "
    xSql = xSql & "left loop join VM_店舗使用ﾒﾆｭｰ"
    xSql = xSql & "  on  A_日別ﾒﾆｭｰF.企業CD=VM_店舗使用ﾒﾆｭｰ.企業CD"
    xSql = xSql & "  and A_日別ﾒﾆｭｰF.店舗CD=VM_店舗使用ﾒﾆｭｰ.店舗CD"
    xSql = xSql & "  and A_日別ﾒﾆｭｰF.ﾒﾆｭｰCD=VM_店舗使用ﾒﾆｭｰ.ﾒﾆｭｰCD "
    xSql = xSql & "left join (    "
    xSql = xSql & "  select distinct 業態CD,ﾒﾆｭｰCD from M_ﾚｼﾋﾟ with(nolock) "
    xSql = xSql & "  Where 企業CD=" & apKigyoTenpoTbl(COL_KIGYOCD, apintTenpoIdx)
    xSql = xSql & "    and ﾒﾆｭｰ区分=0"
    xSql = xSql & ")M_ﾚｼﾋﾟ"
    xSql = xSql & "  on  A_日別ﾒﾆｭｰF.ﾒﾆｭｰCD=M_ﾚｼﾋﾟ.ﾒﾆｭｰCD"
    xSql = xSql & "  and VM_店舗使用ﾒﾆｭｰ.業態CD=M_ﾚｼﾋﾟ.業態CD "
    xSql = xSql & "left join ("
    xSql = xSql & "  select distinct ﾒﾆｭｰCD from M_店舗ﾚｼﾋﾟ with(nolock) "
    xSql = xSql & "  Where 企業CD=" & apKigyoTenpoTbl(COL_KIGYOCD, apintTenpoIdx)
    xSql = xSql & "    and 店舗CD=" & apKigyoTenpoTbl(COL_TENPOCD, apintTenpoIdx)
    xSql = xSql & "    and ﾒﾆｭｰ区分=0"
    xSql = xSql & ")M_店舗ﾚｼﾋﾟ"
    xSql = xSql & "  on  A_日別ﾒﾆｭｰF.ﾒﾆｭｰCD=M_店舗ﾚｼﾋﾟ.ﾒﾆｭｰCD "
    xSql = xSql & "Where A_日別ﾒﾆｭｰF.企業CD=" & apKigyoTenpoTbl(COL_KIGYOCD, apintTenpoIdx)
    xSql = xSql & "  and A_日別ﾒﾆｭｰF.店舗CD=" & apKigyoTenpoTbl(COL_TENPOCD, apintTenpoIdx)
    xSql = xSql & "  and A_日別ﾒﾆｭｰF.売上日='" & apstrTaisyobi & "'"
    xSql = xSql & "  and VM_店舗使用ﾒﾆｭｰ.ﾒﾆｭｰ開始日<=A_日別ﾒﾆｭｰF.売上日"
    xSql = xSql & "  and VM_店舗使用ﾒﾆｭｰ.ﾒﾆｭｰ終了日>=A_日別ﾒﾆｭｰF.売上日"
    xSql = xSql & "  and (M_ﾚｼﾋﾟ.ﾒﾆｭｰCD is not null or M_店舗ﾚｼﾋﾟ.ﾒﾆｭｰCD is not null)"  'ﾚｼﾋﾟ登録があるもののみ対象
                
    adoConn.CommandTimeout = 60
    Select Case cDaoSel2Mem(xSql, apstrMenuTbl)
    
    Case SQL_SUCCESS
        'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
        Call csPutLog("afGetMenu", apstrTaisyobi & " 対象ﾃﾞｰﾀ取得", "ggp110", CInt(agLogFlg))
    
        afGetMenu = SQL_SUCCESS
        
    Case SQL_DATA_NONE
        'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
        Call csPutLog("afGetMenu", apstrTaisyobi & " 対象ﾃﾞｰﾀ取得 ﾃﾞｰﾀ無し", "ggp110", CInt(agLogFlg))
    
        afGetMenu = SQL_DATA_NONE
    
    Case SQL_NG
        GoTo ErrProc
    End Select

    adoConn.CommandTimeout = 30

Exit Function
           
'===== 異常処理 =====
ErrProc:
    afGetMenu = SQL_NG
    
    'ﾛｰﾙﾊﾞｯｸ
    adoConn.RollbackTrans
    
    If dbErrDescription = "" Then
        dbErrDescription = Err.Description
    End If
    Call csPutLog("afGetMenu", dbErrDescription & "【SQL】" & xSql, "Err_ggp110")

End Function

Private Function afInsWkRecipe(ByRef vRecipeTbl() As String) As Boolean
'************************************************************************
'* 関数名　　: afInsWkRecipe
'* 機能概要　: 一旦WKに入れて、データを再抽出
'* 引数　　　:
'* 戻り値　　: true 成功  false 失敗
'* 備考　　　:
'* 更新履歴　: 2008/02/28 var 8.2.28  新規作成  by 大庭
'************************************************************************
Dim xSql As String
Dim xIdx As Long
Dim xCnt As Integer
Dim xSysDate As String

afInsWkRecipe = False

On Error GoTo ErrProc

    If cGetArrayCount(vRecipeTbl) = 0 Then
        afInsWkRecipe = True
        Exit Function
    End If

    xSysDate = Format(Now, "yyyy/mm/dd hh:nn:ss")

    xSql = "delete from WG_ﾚｼﾋﾟ展開 "
    xSql = xSql & "where SESSIONID =''"
    xSql = xSql & "  and 作成日時='" & xSysDate & "'"
    
    'SQL実行
    adoConn.Execute xSql

    'WKにinsert
    For xIdx = 0 To UBound(vRecipeTbl, 2)
        
        xSql = "insert into WG_ﾚｼﾋﾟ展開 values ("
        xSql = xSql & "'', '" & xSysDate & "', "
        xSql = xSql & "'" & vRecipeTbl(0, xIdx) & "', "
        xSql = xSql & vRecipeTbl(1, xIdx) & ", "
        xSql = xSql & vRecipeTbl(2, xIdx) & ", "
        xSql = xSql & vRecipeTbl(3, xIdx) & ", "
        xSql = xSql & "'" & vRecipeTbl(4, xIdx) & "', "
        xSql = xSql & "'" & vRecipeTbl(5, xIdx) & "', "
        xSql = xSql & vRecipeTbl(6, xIdx) & ", "
        xSql = xSql & vRecipeTbl(7, xIdx) & ")"
    
        'SQL実行
        adoConn.Execute xSql
        
    Next
    
    'データ抽出
    xSql = "select 企業食材CD,"
    xSql = xSql & "round(sum(case when 調理倍率=0 then 0 else 廃棄率込み数量/調理倍率 end),3) "
    xSql = xSql & "from WG_ﾚｼﾋﾟ展開 "
    xSql = xSql & "where SESSIONID=''"
    xSql = xSql & "  and 作成日時='" & xSysDate & "'"
    xSql = xSql & "group by 企業食材CD"

    Select Case cDaoSel2Mem(xSql, apstrRecipeTbl)
        Case SQL_DATA_NONE
            dbErrDescription = "ﾚｼﾋﾟ展開失敗"
            GoTo ErrProc
            
        Case SQL_NG
            GoTo ErrProc
    End Select
    
afInsWkRecipe = True


Exit Function
           
'===== 異常処理 =====
ErrProc:

    'ﾛｰﾙﾊﾞｯｸ
    adoConn.RollbackTrans
    
    If dbErrDescription = "" Then
        dbErrDescription = Err.Description
    End If
    Call csPutLog("afInsWkRecipe", dbErrDescription, "Err_ggp110")

End Function

Private Function afChkZaikoF(ByVal vSyokuzaiCd As String) As Boolean
'************************************************************************
'* 関数名　　: afChkZaikoF
'* 機能概要　: G_在庫F存在ﾁｪｯｸ
'* 引数　　　:
'* 戻り値　　: true 成功  false 失敗
'* 備考　　　:
'* 更新履歴　: 2008/01/08 新規作成  by 大庭
'************************************************************************
Dim xSql As String
Dim xTemp As String

afChkZaikoF = False

On Error GoTo ErrProc

    'G_在庫Fの存在チェック
    
    xSql = "select 年月,当月末最終仕入単価,翌月末最終仕入単価,現移動平均単価 from G_在庫F "
    xSql = xSql & "where 企業CD=" & apKigyoTenpoTbl(COL_KIGYOCD, apintTenpoIdx)
    xSql = xSql & "  and 店舗CD=" & apKigyoTenpoTbl(COL_TENPOCD, apintTenpoIdx)
    xSql = xSql & "  and 部門CD=0"
    xSql = xSql & "  and 企業食材CD='" & vSyokuzaiCd & "'"
    
    Select Case cDaoSel2Mem(xSql, apstrZaikoTbl)
    
    Case SQL_SUCCESS
        apblnZaikoFlg = True      'ﾌﾗｸﾞｾｯﾄ(有)
        
        '翌締日取得
         Call csGetGetudoDate(apstrZaikoTbl(COLZ_NENGETSU, 0), apShimebi, apGatsudoFlg, xTemp, apstrYokuShimebi)
        
    Case SQL_DATA_NONE
        apblnZaikoFlg = False     'ﾌﾗｸﾞｾｯﾄ(無)
    
    Case SQL_NG
        GoTo ErrProc
    End Select

afChkZaikoF = True
    
Exit Function
           
'===== 異常処理 =====
ErrProc:
    
    'ﾛｰﾙﾊﾞｯｸ
    adoConn.RollbackTrans

    If dbErrDescription = "" Then
        dbErrDescription = Err.Description
    End If
    Call csPutLog("afChkZaikoF", dbErrDescription, "Err_ggp110")

End Function


Private Function afGetSyokuzaiTanka() As Boolean
'************************************************************************
'* 関数名　　: afGetSyokuzaiTanka
'* 機能概要　: VM_企業店舗食材より単価を取得(G_在庫F無しの場合)
'* 引数　　　:
'* 戻り値　　: true 成功  false 失敗
'* 備考　　　:
'* 更新履歴　: 2008/01/08 新規作成  by 大庭
'***********************************************************************
Dim xSql As String
Dim xTankaTbl() As String

afGetSyokuzaiTanka = False

On Error GoTo ErrProc

    xSql = "select case when 半製品区分=0 then"
    xSql = xSql & "  case when '" & apstrTaisyobi & "'<新仕入先開始日"
    xSql = xSql & "    then Case when '" & apstrTaisyobi & "'>=新単価開始日   then 店舗新売価   else 店舗旧売価   end "
    xSql = xSql & "    else Case when '" & apstrTaisyobi & "'>=新新単価開始日 then 新店舗新売価 else 新店舗旧売価 end "
    xSql = xSql & "  end "
    xSql = xSql & "else "
    xSql = xSql & "  半製品原価 "
    xSql = xSql & "end, "
    xSql = xSql & "case when 半製品区分=0 then"
    xSql = xSql & "  case when '" & apstrTaisyobi & "'<新仕入先開始日"
    xSql = xSql & "    then Case when '" & apstrTaisyobi & "'>=新単価開始日   then 本部新売価   else 本部旧売価   end "
    xSql = xSql & "    else Case when '" & apstrTaisyobi & "'>=新新単価開始日 then 新本部新売価 else 新本部旧売価 end "
    xSql = xSql & "  end "
    xSql = xSql & "else "
    xSql = xSql & "  半製品原価 "
    xSql = xSql & "end "
    xSql = xSql & "From VM_企業店舗食材 "
    xSql = xSql & "Where 企業CD=" & apKigyoTenpoTbl(COL_KIGYOCD, apintTenpoIdx)
    xSql = xSql & "  and 店舗CD=" & apKigyoTenpoTbl(COL_TENPOCD, apintTenpoIdx)
    xSql = xSql & "  and 企業食材CD='" & apstrRecipeTbl(COLR_SYOKUZAICD, apintRecipeIdx) & "'"
    
    Select Case cDaoSel2Mem(xSql, xTankaTbl)

    Case SQL_NG           'ｴﾗｰ
        GoTo ErrProc
        
    Case SQL_DATA_NONE    'ﾃﾞｰﾀ無し→ｴﾗｰ
        apblnTenpoSyokuzaiFlg = False
               
    Case SQL_SUCCESS
        apintTenpoTanka = CCur(xTankaTbl(0, 0))  '店舗単価
        apintHonbuTanka = CCur(xTankaTbl(1, 0))  '本部単価
            
        apblnTenpoSyokuzaiFlg = True
        
    End Select

afGetSyokuzaiTanka = True

Exit Function
           
'===== 異常処理 =====
ErrProc:

    'ﾛｰﾙﾊﾞｯｸ
    adoConn.RollbackTrans
    
    If dbErrDescription = "" Then
        dbErrDescription = Err.Description
    End If
    Call csPutLog("afGetSyokuzaiTanka", dbErrDescription, "Err_ggp110")

End Function



Private Function afInsSyukoF() As Boolean
'************************************************************************
'* 関数名　　: afInsSyukoF
'* 機能概要　: G_出庫F登録
'* 引数　　　:
'* 戻り値　　: true 成功  false 失敗
'* 備考　　　:
'* 更新履歴　: 2008/01/08 新規作成  by 大庭
'*           : Rev 12.5.18 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'************************************************************************
Dim xSql As String
Dim xDataTbl() As String


afInsSyukoF = False

On Error GoTo ErrProc

    'G_出庫F insert
    xSql = "insert into G_出庫F values ("
    xSql = xSql & apKigyoTenpoTbl(COL_KIGYOCD, apintTenpoIdx) & ","            '企業CD
    xSql = xSql & apKigyoTenpoTbl(COL_TENPOCD, apintTenpoIdx) & ",0,"          '店舗CD,部門CD                                                       '
    xSql = xSql & "'" & apstrTaisyobi & "',0,'"                                 '出庫日,出庫区分                                               '
    xSql = xSql & apstrMenuTbl(COLM_MENUCD, apintMenuIdx) & "',"                'ﾒﾆｭｰCD
    xSql = xSql & "'" & apstrRecipeTbl(COLR_SYOKUZAICD, apintRecipeIdx) & "'," '企業食材CD
    xSql = xSql & apstrRecipeTbl(COLR_SURYO, apintRecipeIdx) & ","             '出庫数量
        
    '出庫金額・出庫単価
    If apblnZaikoFlg = True Then
    
      '◎G_在庫F有り
'        If apKigyoTenpoTbl(COL_TANKAKBN, apintTenpoIdx) = "0" Then
        '○単価計算区分=0(最終仕入単価)の場合
         
            If apstrTaisyobi <= apstrYokuShimebi Then
                '--当月末仕入単価を使用
                xSql = xSql & Round2(CCur(apstrZaikoTbl(COLZ_TOUGETUSAISYUTANKA, 0)) * CCur(apstrRecipeTbl(COLR_SURYO, apintRecipeIdx)), 0) & ","
                xSql = xSql & apstrZaikoTbl(COLZ_TOUGETUSAISYUTANKA, 0) & ","
            Else
                '--翌月末仕入単価を使用
                xSql = xSql & Round2(CCur(apstrZaikoTbl(COLZ_YOKUGETUSAISYUTANKA, 0)) * CCur(apstrRecipeTbl(COLR_SURYO, apintRecipeIdx)), 0) & ","
                xSql = xSql & apstrZaikoTbl(COLZ_YOKUGETUSAISYUTANKA, 0) & ","
            End If
'暫定処理
'        Else
'        '○単価計算区分=1(月別総平均単価)の場合
'            '--現移動平均単価を使用
'            xSql = xSql & Round2(CCur(apstrZaikoTbl(COLZ_GENIDOUTANKA, 0)) * CCur(apstrRecipeTbl(COLR_SURYO, apintRecipeIdx)), 0) & ","
'            xSql = xSql & apstrZaikoTbl(COLZ_GENIDOUTANKA, 0) & ","
'            Call csPutLog("afInsSyukoF", CCur(apstrZaikoTbl(COLZ_GENIDOUTANKA, 0)) & ":" & CCur(apstrRecipeTbl(COLR_SURYO, apintRecipeIdx)), "Err_ggp110")
'        End If
    Else
      '◎G_在庫F無し
        '--VM_企業店舗食材より求めた単価を使用
        xSql = xSql & Round2(apintTenpoTanka * CCur(apstrRecipeTbl(COLR_SURYO, apintRecipeIdx)), 0) & ","
        xSql = xSql & apintTenpoTanka & ","
    End If
    
    xSql = xSql & "'ggp110','" & Format(Now, "yyyy/mm/dd hh:nn:ss") & "') "
    
    'SQL実行
    adoConn.Execute xSql
    
    
afInsSyukoF = True
    
Exit Function
           
'===== 異常処理 =====
ErrProc:
    'ﾛｰﾙﾊﾞｯｸ
    adoConn.RollbackTrans
    
    If dbErrDescription = "" Then
        dbErrDescription = Err.Description
    End If
    Call csPutLog("afInsSyukoF", dbErrDescription & "【SQL】" & xSql, "Err_ggp110")

End Function


Private Function afUpdZaikoF(ByVal vMenuCd As String, ByVal vShokuzaiCd As String, Optional ByVal vMinus As String = "") As Boolean
'************************************************************************
'* 関数名　　: afUpdZaikoF
'* 機能概要　: G_在庫F登録・更新
'* 引数　　　: vMenuCd　　 対象ﾒﾆｭｰCD
'*     　　　: vShokuzaiCd 対象食材CD
'*     　　　: vMinus      ﾏｲﾅｽ出庫時は"-(ﾏｲﾅｽ)"が渡される
'* 戻り値　　: true 成功   false 失敗
'* 備考　　　:
'* 更新履歴　: 2008/01/08 新規作成  by 大庭
'* 更新履歴　: 2011/12/26 エラーログ追加 by M.Iiduka
'*           : Rev 12.5.18 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'************************************************************************
Dim xSql As String
Dim xMinus As String
Dim xNengappi() As String
Dim xTanaFlg As Integer   '(0;棚卸前 1;棚卸前)

afUpdZaikoF = False

On Error GoTo ErrProc
    
    'G_棚卸Fの最新年月日を取得→棚卸済かどうか判定
    xSql = "select isnull(max(年月日),'0000/00/00') from G_棚卸F "
    xSql = xSql & "where 企業CD=" & apKigyoTenpoTbl(COL_KIGYOCD, apintTenpoIdx)
    xSql = xSql & "  and 店舗CD=" & apKigyoTenpoTbl(COL_TENPOCD, apintTenpoIdx)
    xSql = xSql & "  and 部門CD=0"
    xSql = xSql & "  and 企業食材CD='" & vShokuzaiCd & "'"
        
    Select Case cDaoSel2Mem(xSql, xNengappi())
        
        Case SQL_NG           'ｴﾗｰ
            GoTo ErrProc
        
        Case SQL_DATA_NONE
            xTanaFlg = 0      '棚卸前
            
        Case SQL_SUCCESS
            If xNengappi(0, 0) >= apstrTaisyobi Then
                xTanaFlg = 1  '棚卸済
            Else
                xTanaFlg = 0  '棚卸前
            End If
    End Select
    
    '★G_在庫F有り
    If apblnZaikoFlg = True Then
    
        'G_在庫F Update
        xSql = "update G_在庫F set "
        
        If xTanaFlg = 0 Then  '棚卸前→現在在庫の情報を更新
            xSql = xSql & "現在庫数=現在庫数-(" & vMinus & "G_出庫F.出庫数量),"
            xSql = xSql & "現在庫金額=現在庫金額-(" & vMinus & "G_出庫F.出庫金額),"
        Else
                              '棚卸済→棚卸出庫情報を更新
            If apstrYokuShimebi >= apstrTaisyobi Then      '当月
                xSql = xSql & "当月棚卸出庫数=当月棚卸出庫数-(" & vMinus & "G_出庫F.出庫数量),"
                xSql = xSql & "当月棚卸出庫金額=当月棚卸出庫金額-(" & vMinus & "G_出庫F.出庫金額),"
            Else                                           '翌月
                xSql = xSql & "翌月棚卸出庫数=翌月棚卸出庫数-(" & vMinus & "G_出庫F.出庫数量),"
                xSql = xSql & "翌月棚卸出庫金額=翌月棚卸出庫金額-(" & vMinus & "G_出庫F.出庫金額),"
            End If
        End If
        If apstrYokuShimebi >= apstrTaisyobi Then          '当月
            xSql = xSql & "当月売上出庫数=当月売上出庫数+(" & vMinus & "G_出庫F.出庫数量),"
            xSql = xSql & "当月売上出庫金額=当月売上出庫金額+(" & vMinus & "G_出庫F.出庫金額) "
        Else                                               '翌月
            xSql = xSql & "翌月売上出庫数=翌月売上出庫数+(" & vMinus & "G_出庫F.出庫数量),"
            xSql = xSql & "翌月売上出庫金額 =翌月売上出庫金額+(" & vMinus & "G_出庫F.出庫金額) "
        End If
        xSql = xSql & "from(select * from G_出庫F"
        xSql = xSql & "     Where 企業CD=" & apKigyoTenpoTbl(COL_KIGYOCD, apintTenpoIdx)
        xSql = xSql & "       and 店舗CD=" & apKigyoTenpoTbl(COL_TENPOCD, apintTenpoIdx)
        xSql = xSql & "       and 部門CD=0"
        xSql = xSql & "       and 出庫日='" & apstrTaisyobi & "'"
        xSql = xSql & "       and 出庫区分=0"
        xSql = xSql & "       and ﾒﾆｭｰCD='" & vMenuCd & "'"
        xSql = xSql & "       and 企業食材CD='" & vShokuzaiCd & "' "
        xSql = xSql & "    ) as G_出庫F "
        xSql = xSql & "Where G_在庫F.企業CD=" & apKigyoTenpoTbl(COL_KIGYOCD, apintTenpoIdx)
        xSql = xSql & "  and G_在庫F.店舗CD=" & apKigyoTenpoTbl(COL_TENPOCD, apintTenpoIdx)
        xSql = xSql & "  and G_在庫F.部門CD=0"
        xSql = xSql & "  and G_在庫F.企業食材CD='" & vShokuzaiCd & "'"
        
    Else
    
    '★G_在庫F無し

        'G_在庫F insert
        xSql = "insert into G_在庫F ("
        xSql = xSql & "企業CD,店舗CD,部門CD,企業食材CD,年月,"
        xSql = xSql & "現在庫数,現在庫金額,現移動平均単価,"
        
        If apstrYokuShimebiFrZCtrl >= apstrTaisyobi Then   '当月
            xSql = xSql & "当月売上出庫数,当月売上出庫金額,"
        Else                                               '翌月
            xSql = xSql & "翌月売上出庫数,翌月売上出庫金額,"
        End If
        xSql = xSql & "当月末最終仕入単価,当月末本部最終仕入単価,"
        xSql = xSql & "翌月末最終仕入単価,翌月末本部最終仕入単価,"
        xSql = xSql & "ﾕｰｻﾞID,更新日付"
        xSql = xSql & ") "
        xSql = xSql & "select 企業CD,店舗CD,0,企業食材CD,'" & apstrNengetuFrZCtrl & "',"
        xSql = xSql & "       -(" & vMinus & "出庫数量),-(" & vMinus & "出庫金額),出庫単価,"
        xSql = xSql & "        " & vMinus & "出庫数量," & vMinus & "出庫金額,"
        xSql = xSql & "        出庫単価, " & apintHonbuTanka & ",出庫単価, " & apintHonbuTanka & ", "
        xSql = xSql & "       'ggp110','" & Format(Now, "yyyy/mm/dd hh:nn:ss") & "' "
        xSql = xSql & "   from G_出庫F"
        xSql = xSql & "   Where 企業CD=" & apKigyoTenpoTbl(COL_KIGYOCD, apintTenpoIdx)
        xSql = xSql & "     and 店舗CD=" & apKigyoTenpoTbl(COL_TENPOCD, apintTenpoIdx)
        xSql = xSql & "     and 部門CD=0"
        xSql = xSql & "     and 出庫日='" & apstrTaisyobi & "'"
        xSql = xSql & "     and 出庫区分=0"
        xSql = xSql & "     and ﾒﾆｭｰCD='" & vMenuCd & "'"
        xSql = xSql & "     and 企業食材CD='" & vShokuzaiCd & "' "
        
        apblnZaikoFlg = True
        
    End If
    
    'SQL実行
    adoConn.Execute xSql


afUpdZaikoF = True

Exit Function
           
'===== 異常処理 =====
ErrProc:

    'ﾛｰﾙﾊﾞｯｸ
    adoConn.RollbackTrans
    
    If dbErrDescription = "" Then
        dbErrDescription = Err.Description
    End If
    Call csPutLog("afUpdZaikoF", "エラーＳＱＬ：" & xSql, "Err_ggp110")
    Call csPutLog("afUpdZaikoF", dbErrDescription, "Err_ggp110")
    
End Function


Private Function afUpdKanriF() As Boolean
'************************************************************************
'* 関数名　　: afUpdKanriF
'* 機能概要　: G_売上出庫管理Fを更新
'* 引数　　　:
'* 戻り値　　: true 成功  false 失敗
'* 備考　　　:
'* 更新履歴　: 2008/01/08 新規作成  by 大庭
'************************************************************************
Dim xSql As String
Dim xDataTbl() As String

afUpdKanriF = False

On Error GoTo ErrProc

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afUpdKanriF", "G_売上出庫管理F更新", "ggp110", CInt(agLogFlg))

    '存在ﾁｪｯｸ
    xSql = "select 売上日 from G_売上出庫管理F "
    xSql = xSql & "Where 企業CD=" & apKigyoTenpoTbl(COL_KIGYOCD, apintTenpoIdx)
    xSql = xSql & "  and 店舗CD=" & apKigyoTenpoTbl(COL_TENPOCD, apintTenpoIdx)
        
    Select Case cDaoSel2Mem(xSql, xDataTbl())
        
    Case SQL_NG           'ｴﾗｰ
        GoTo ErrProc
    
    Case SQL_DATA_NONE    'ﾃﾞｰﾀ無し
        
        'insert
        xSql = "insert into G_売上出庫管理F values ("
        xSql = xSql & apKigyoTenpoTbl(COL_KIGYOCD, apintTenpoIdx) & ","
        xSql = xSql & apKigyoTenpoTbl(COL_TENPOCD, apintTenpoIdx) & ","
        xSql = xSql & "'" & apstrTaisyobi & "',"
        xSql = xSql & "'ggp110','" & Format(Now, "yyyy/mm/dd hh:nn:ss") & "') "
        
    Case SQL_SUCCESS      'ﾃﾞｰﾀ有り
    
        'update
        xSql = "update G_売上出庫管理F set "
        xSql = xSql & "売上日='" & apstrTaisyobi & "',"
        xSql = xSql & "ﾕｰｻﾞID='ggp110',"
        xSql = xSql & "更新日付='" & Format(Now, "yyyy/mm/dd hh:nn:ss") & "' "
        xSql = xSql & "Where 企業CD=" & apKigyoTenpoTbl(COL_KIGYOCD, apintTenpoIdx)
        xSql = xSql & "  and 店舗CD=" & apKigyoTenpoTbl(COL_TENPOCD, apintTenpoIdx)
    
    End Select
    
    'SQL実行
    adoConn.Execute xSql

afUpdKanriF = True

Exit Function
           
'===== 異常処理 =====
ErrProc:
    'ﾛｰﾙﾊﾞｯｸ
    adoConn.RollbackTrans
    
    If dbErrDescription = "" Then
        dbErrDescription = Err.Description
    End If
    Call csPutLog("afUpdKanriF", dbErrDescription, "Err_ggp110")
    
End Function


Private Sub asSetLogData()
'************************************************************************
'* 関数名　　: asSetLogData()
'* 機能概要　: ﾒｯｾｰｼﾞ作成
'* 引数　　　: なし
'* 戻り値　　: なし
'* 備考　　　:
'* 更新履歴　: 2008/01/08 新規作成  by 大庭
'************************************************************************
Dim xIdx As Long
Dim xstrMail As String
Dim xCnt As Long

    xCnt = cGetArrayCount2(agstrError)
    
    Call cDaoGetData("M_ｺﾝﾄﾛｰﾙ", "ASP担当ﾒｰﾙｱﾄﾞﾚｽ", "ID=1", xstrMail)
    
    If xCnt <> 0 Then
        ReDim Preserve agstrLogData(6, xCnt + 4)
        For xIdx = 0 To UBound(agstrLogData, 2)
            agstrLogData(0, xIdx) = "GGP110"   'ﾌﾟﾛｸﾞﾗﾑID
            agstrLogData(1, xIdx) = xstrMail   'ﾒｰﾙｱﾄﾞﾚｽ
            agstrLogData(2, xIdx) = ""         'ﾌｧｲﾙ名
            agstrLogData(3, xIdx) = xIdx       '行番号
            agstrLogData(4, xIdx) = ""         '企業名
            agstrLogData(5, xIdx) = ""         '営業所名
            
            'ﾒｯｾｰｼﾞ
            Select Case xIdx
            Case 0
                agstrLogData(6, xIdx) = "～売上出庫処理_異常終了～"   'subject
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
            agstrLogData(0, xIdx) = "GGP110"   'ﾌﾟﾛｸﾞﾗﾑID
            agstrLogData(1, xIdx) = xstrMail   'ﾒｰﾙｱﾄﾞﾚｽ
            agstrLogData(2, xIdx) = ""         'ﾌｧｲﾙ名
            agstrLogData(3, xIdx) = xIdx       '行番号
            agstrLogData(4, xIdx) = ""         '企業名
            agstrLogData(5, xIdx) = ""         '営業所名
            'ﾒｯｾｰｼﾞ
            Select Case xIdx
            Case 0
                agstrLogData(6, xIdx) = "～売上出庫処理_結果報告～"   'subject
            Case 1
                agstrLogData(6, xIdx) = "正常終了"
            Case 2
                agstrLogData(6, xIdx) = "処理開始時間：" & apstrStartTime
            Case 3
                agstrLogData(6, xIdx) = "更新対象店舗数：" & CStr(apintResult) & "件"
            Case Else
                agstrLogData(6, xIdx) = "処理終了時間：" & apstrEndTime
                agstrLogData(3, xIdx) = 99999      '行番号
            End Select
        Next
    End If
    
End Sub

Sub asErrorSet(apstrMsg As Variant)
'********************************************************************************
'*  関数名　　: asErrorSet
'*  機能概要　: ｴﾗｰﾒｯｾｰｼﾞｾｯﾄ
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴  : 2008/01/08 新規作成  by 大庭
'********************************************************************************
Dim xIdx As Long
    
    xIdx = cGetArrayCount2(agstrError)
    ReDim Preserve agstrError(xIdx)
    agstrError(xIdx) = Replace(apstrMsg, "'", "")
    
End Sub
