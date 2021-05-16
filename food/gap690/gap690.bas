Attribute VB_Name = "gap690p"
Option Explicit
'************************************************************************
'*  ファイル名　  : gap690
'*  版数　　　　　: 8.9.10
'*  機能概要　　　: 売上データ取込
'*  備考　　　　　:
'*  更新履歴　　　: 2007/11/26 新規作成  by 大庭
'*                : 2008/05/13 Rev 8.5.13 日別POST状況F作成時に削除日付設定分を除外するように変更 by 安倍
'*                : 2008/09/10 Rev 8.9.10 棚卸単位変換対応 by 大庭
'*                : 2009/03/15 Rev 9.3.15 複数棚卸単位対応 by 大庭
'*           　　 : 2009/06/25 Ver 9.6.25 在庫F更新時、当月棚卸出庫数のバグ修正
'*　　　　　　　　:　　　　　　　　　　（本部移動入庫分が加味されない。翌月在庫変更がある場合に値がずれる） by 大庭
'* 　　　　　　　 : 2009/07/17 Rev 9.7.17 2次ﾌｪｰｽﾞ(値割引実績MF取込処理追加) by 大庭
'*                : 2011/08/30 Rev11.8.30 WA_売上日別F に端数値引きが追加になったための処理追加 by　東嶋
'*                : Rev 12.12.3 PF T-Point対応(A_宅配支払明細F,A_履歴_宅配支払明細F,A_日別売上支払明細Fの取込対応)  by 高木
'*  　　　　　　　: Rev 13.6.7 アイビー向け開発 A_日別ﾒﾆｭｰ登録時にｽﾄｱﾄﾞﾌﾟﾛｼｰｼﾞｬ(PG_売上出庫対象登録)を実行 by 江崎
'*                : Rev 17.9.5 【保守対応】(20170810 返品伝票加算調査)返品伝票が加算されてしまうバグを修正 by 藤本
'*                : Rev 18.3.19 No.18_005 宅配システム売上取込タイムアウトエラー改善(s-828)対応 by tamura
'*                : Rev 19.3.26  No.18_054  宅配システム楽天連携(s-896) by 末永
'*                : Rev 19.6.11  No.18_055  宅配システム軽減税率対応(s-888) by 力久
'*                : Rev 19.10.15 仕入数量×単価≠金額の場合、出金入力画面での入力金額を優先するよう修正 by 末永
'*                : Rev 21.5.16 No.226 宅配システム 新サイトデータ連携対応 by tamura
'************************************************************************

'「待ち」を入れるためのAPI
Private Declare Sub Sleep Lib "kernel32" (ByVal DWMILLISECONDS As Long)
' CAB圧縮API
Private Declare Function Cab Lib "cab32" (ByVal hwnd As Long, ByVal pszCmdLine As String, ByVal pszOutput As String, ByVal dwSize As Long) As Long
'ﾌﾟﾛｾｽIDの取得
Private Declare Function GetCurrentProcessId Lib "kernel32" () As Long
'ﾐﾘ秒取得用
Private Declare Sub GetSystemTime Lib "kernel32" (lpSystemTime As SYSTEMTIME)
Private Type SYSTEMTIME
    wYear As Integer
    wMonth As Integer
    wDayOfWeek As Integer
    wDay As Integer
    wHour As Integer
    wMinute As Integer
    wSecond As Integer
    wMilliseconds As Integer
End Type

'変数宣言
Dim apstrCreateDatetime As String 'ワーク用作成日時(基本的にはapstrStartTimeと大体同じ中身)
Dim apstrAspitID As String        'AspitID(PC名 + プロセスID + スレッドID)
Dim agLogFlg As String            'ﾛｸﾞ吐出しﾌﾗｸﾞ(INIより取得)
Dim apstrStartTime As String      '処理開始時間
Dim apstrEndTime As String        '処理終了時間
Dim apstrUpdTime As String        '更新処理時間(処理店舗毎に取得)
Dim apintResult As Integer        '処理件数
Dim apCabHozonSu As String        'cab最大保存数
Dim apstrCsvData() As String      'csvﾃﾞｰﾀ格納配列
Dim apTankaKeisanKbn As String    '単価計算区分
Dim apstrYokuShimebi As String
Dim apstrDateFrm As String
Dim apstrYokuYokuShimebi As String
Dim apNengetu As String
Dim apShimebi As Integer
Dim apGatsudoflg As Integer
Dim apintShiireFlg As Integer
Dim apintTanaoroshiFlg As Integer
Dim apintCabIdoFlg As Integer
Dim apintTaisyoGaiFlg As Integer
Dim apstrUriagebiTbl() As String
Dim apcurHonbuTanka As Currency

'対象店舗格納配列
Dim apTenpoTbl() As String
'　index = 1次元
Const COL_KIGYOCD As Integer = 0
Const COL_TENPOCD As Integer = 1
Const COL_PATH As Integer = 2
Const COL_KIGYONM As Integer = 3
Const COL_TENPONM As Integer = 4

'　index = 2次元
Dim apintIdx As Integer

'cabﾌｧｲﾙ名格納配列
Dim apCabNmTbl() As String

'Q_日別POST状況集計用配列
Dim apTaisyobi() As String

'仕入伝票作成用配列
Dim apShiireDataTbl() As String
'　index = 1次元
Const COL_NENGAPPI As Integer = 0
Const COL_KAMOKUCD As Integer = 1
Const COL_SYOKUZAICD As Integer = 2
Const COL_TANKA As Integer = 3
Const COL_KINGAKU As Integer = 4
Const COL_ZEI As Integer = 5
Const COL_SU As Integer = 6
Const COL_SIIRESAKICD As Integer = 7
Const COL_GYOSYASYOKUZAICD As Integer = 8
Const COL_ZEI_KUBUN As Integer = 9                              '
Const COL_SHIME_DAY As Integer = 10                             '締日
Const COL_ZEI_CALCULATE_METHOD_CHANGE_GATSUDO As Integer = 11   '消費税計算方法切替月度
Const COL_ZEI_CALCULATE_METHOD_KUBUN As Integer = 12            '消費税計算方法区分

'棚卸用IDX
Const CT_KIGYO As Integer = 0
Const CT_TENPO As Integer = 1
Const CT_BUMON As Integer = 2
Const CT_NENGAPPI As Integer = 3
Const CT_SYOKU As Integer = 4
Const CT_TANASU As Integer = 5
Const CT_TANAKIN As Integer = 6
Const CT_TANATANKA As Integer = 7

Private Const CON_ORIGIN_TIMEOUT = 600


Private Sub Main()
'************************************************************************
'*  関数名　　: function Main()
'*  機能概要　: メイン処理
'*  引数　　　: なし
'*  戻り値　　: なし
'*  更新履歴　: 2007/11/26 新規作成  by 大庭
'*          　: Rev 12.12.3 PF T-Point対応(A_宅配支払明細F,A_履歴_宅配支払明細Fの取込対応)  by 高木
'************************************************************************
Dim xSql As String
Dim xIdx As Integer
Dim blnCabExist As Boolean

    '二重起動チェック
    If Not cAppDupChk() Then
        End
    End If
    
    '処理開始時間取得
    apstrStartTime = Format(Now, "yyyy/mm/dd hh:nn:ss")
    
    'ワーク用作成時間取得(ミリ秒まで)
    Dim xTime As SYSTEMTIME
     GetSystemTime xTime
    apstrCreateDatetime = Format(Now, "yyyy/mm/dd hh:nn:ss") + "." + CStr(xTime.wMilliseconds)
    
    'アスピットID取得
    apstrAspitID = cGetPcName() + "_" + CStr(GetCurrentProcessId) + "_" + CStr(App.ThreadID) 'PC名_プロセスID_スレッドID

    'INIﾌｧｲﾙより
    '--ﾛｸﾞ吐き出しﾌﾗｸﾞ取得
    agLogFlg = Trim(INIGetSettingString("LOG", "gap690", CurDir & "\CONST.INI"))
    If agLogFlg = "" Then agLogFlg = "0"
    '--Cab最大保存数取得
    apCabHozonSu = Trim(INIGetSettingString("CABHOZON", "LOCALMASTER", CurDir & "\CONST.INI"))
    If apCabHozonSu = "" Then apCabHozonSu = "10"

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("Main", "処理開始", "gap690", CInt(agLogFlg))
    
    'ﾃﾞｰﾀﾍﾞｰｽ接続
    If Not (cfConnectDatabase) Then
        Call csPutLog("Main", "ﾃﾞｰﾀﾍﾞｰｽ接続ｴﾗｰ", "Err_gap690")
        End
    End If
    
    adoConn.CommandTimeout = 120
    
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("Main", "対象店舗取得", "gap690", CInt(agLogFlg))

    '対象の企業・店舗の取得
    xSql = "select M_宅配ｼｽﾃﾑ管理.企業CD, M_宅配ｼｽﾃﾑ管理.店舗CD, 取込ﾊﾟｽ, 企業略称, 店舗名称 "
    xSql = xSql & "from M_宅配ｼｽﾃﾑ管理 "
    xSql = xSql & "left join M_企業"
    xSql = xSql & "  on  M_宅配ｼｽﾃﾑ管理.企業CD=M_企業.企業CD "
    xSql = xSql & "left join M_店舗"
    xSql = xSql & "  on  M_宅配ｼｽﾃﾑ管理.企業CD=M_店舗.企業CD"
    xSql = xSql & "  and M_宅配ｼｽﾃﾑ管理.店舗CD=M_店舗.店舗CD"
    
    Select Case cDaoSel2Mem(xSql, apTenpoTbl())
        Case SQL_DATA_NONE    'ﾃﾞｰﾀ無し
            GoTo End_Proc
        Case SQL_NG           'ｴﾗｰ
            Call csPutLog("Main", dbErrDescription, "Err_gap690", CInt(agLogFlg))
            GoTo Error_Proc
    End Select
    
    ReDim apstrUriagebiTbl(2, UBound(apTenpoTbl, 2)) '対象売上日格納用ﾃｰﾌﾞﾙ
    
    '店舗毎に処理実行
    For apintIdx = 0 To UBound(apTenpoTbl, 2)
    
        'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
        Call csPutLog("Main", "処理対象企業【" & apTenpoTbl(COL_KIGYOCD, apintIdx) & "】" & _
                      "店舗【" & apTenpoTbl(COL_TENPOCD, apintIdx) & "】", "gap690", CInt(agLogFlg))
      
        apintTaisyoGaiFlg = 0   'ﾌﾗｸﾞ初期化
        apintCabIdoFlg = 0
        
        '取込ﾊﾟｽを調べて対象のcab名を取得
        If afChkDir(blnCabExist) = False Then GoTo Error_Proc

        'cabﾌｧｲﾙが存在した場合のみ処理
        If blnCabExist = True Then

            'cabﾌｧｲﾙ分ﾙｰﾌﾟ
            For xIdx = 0 To UBound(apCabNmTbl)
             
                'cabﾌｧｲﾙ 解凍
                If afCabKaitou(apCabNmTbl(xIdx)) = False Then GoTo Error_Proc
          
          
                'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
                Call csPutLog("Main", "各csvﾌｧｲﾙをDBへ取込", "gap690", CInt(agLogFlg))
                
                'ﾃｰﾌﾞﾙに取込（宅配売上伝票HF,MF 履歴HF,履歴MF,宅配支払明細F,履歴宅配支払明細F）
                If afImportTakuhaiF() = False Then GoTo Error_Proc
          
                'ﾃｰﾌﾞﾙに取込（ﾜｰｸﾃｰﾌﾞﾙ使用のもの）
                If afImportUsingWkTbl() = False Then GoTo Error_Proc
                          
                'ﾃｰﾌﾞﾙに取込（その他 DELETE/INSERTのもの）
                If afImportByDelIns() = False Then GoTo Error_Proc
                
                'ﾃｰﾌﾞﾙに取込（UPDATE/INSERTのもの）
                If afImportByUpdIns() = False Then GoTo Error_Proc
                
                'ﾃｰﾌﾞﾙに取込（ネットオーダー連携データのもの）
                If afImportNetOrder() = False Then GoTo Error_Proc
                
                If Dir(apTenpoTbl(COL_PATH, apintIdx) & "Q_販促実績F.csv") <> "" Then
                    'Q_日別POST状況F集計
                    If afHibetuPostF() = False Then GoTo Error_Proc
                End If
                
                'M_企業の締日情報, M_在庫ｺﾝﾄﾛｰﾙの情報取得
                If afGetZaikoCon = False Then GoTo Error_Proc

                
                '仕入・経費関係
                If Dir(apTenpoTbl(COL_PATH, apintIdx) & "P_出金明細F.csv") <> "" Then

                    'トランザクション開始
                    adoConn.BeginTrans

                    '仕入伝票HF、仕入伝票MF起票。仕入からのG_在庫Fの登録・更新
                    If afMakeSiireDenpyo() = False Then GoTo Error_Proc

                    'ｺﾐｯﾄ
                    adoConn.CommitTrans

                    'F_経費実績F 登録
                    If afMakeKeihiJisseki() = False Then GoTo Error_Proc

                End If


                '棚卸関係
                If Dir(apTenpoTbl(COL_PATH, apintIdx) & "G_棚卸F.csv") <> "" _
                    And apTankaKeisanKbn <> 9 Then         'M_在庫ｺﾝﾄﾛｰﾙ無し→在庫処理無し

                        
                    'トランザクション開始
                    adoConn.BeginTrans

                    'WG_棚卸Fを作成　棚卸からG_在庫Fの登録・更新
                    If afTanaoroshiZaiko() = False Then GoTo Error_Proc
                    
                    'G_棚卸F 登録・更新
                    If afTanaoroshiUpd() = False Then GoTo Error_Proc
                    
                    'G_中間棚卸F 登録更新
                    If afChukanTanaUpd = False Then GoTo Error_Proc

                    'ｺﾐｯﾄ
                    adoConn.CommitTrans

                End If


                'B_勤怠F 登録・更新
                If afKintaiUpd() = False Then GoTo Error_Proc

                'L_宅配システム操作ログ 登録
                If afInsLogF() = False Then GoTo Error_Proc
                
                'cabﾌｧｲﾙ退避、csv,logﾌｧｲﾙの削除
                If afDelFiles(xIdx) = False Then GoTo Error_Proc

                'M_宅配ｼｽﾃﾑ管理のﾛｰｶﾙﾃﾞｰﾀ取込時間を更新
                If afUpdEndTime() = False Then GoTo Error_Proc
                
                '対象売上日を配列に格納（L_ﾒｰﾙ用）
                If afSetUriagebi() = False Then GoTo Error_Proc
               
            Next
            
        Else
            'cabﾌｧｲﾙ無し
            If afSetUriagebi("cabﾌｧｲﾙ無し") = False Then GoTo Error_Proc
            
        End If
        
    Next


'===== 終了処理 =====
End_Proc:
    apstrEndTime = Format(Now, "yyyy/mm/dd hh:nn:ss")

    Call csInsBatchLog("gap690", apstrStartTime, apstrEndTime, "正常終了")  'ﾊﾞｯﾁ管理F登録
    Call asSetLogData               'Lﾒｰﾙ用ﾒｯｾｰｼﾞ作成
    Call csLMailSet(agstrLogData()) 'Lﾒｰﾙ登録

    'データベース切断
    Call cfCloseDatabase

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("Main", "処理終了", "gap690", CInt(agLogFlg))

Exit Sub


'===== 異常処理 =====
Error_Proc:

    If dbErrDescription = "" Then
        dbErrDescription = Err.Description
    End If
    Call asErrorSet(dbErrDescription)
    dbErrDescription = Replace(dbErrDescription, "'", "")
    apstrEndTime = Format(Now, "yyyy/mm/dd hh:nn:ss")
    Call csInsBatchLog("gap690", apstrStartTime, apstrEndTime, CStr(dbErrDescription))  'ﾊﾞｯﾁ管理F登録
    Call asSetLogData                 'Lﾒｰﾙ用ﾒｯｾｰｼﾞ作成
    Call csLMailSet(agstrLogData())   'Lﾒｰﾙ登録
    
    'データベース切断
    Call cfCloseDatabase

End Sub


Private Function afChkDir(ByRef rbln As Boolean) As Boolean
'************************************************************************
'* 関数名　　: afChkDir
'* 機能概要　: 取込ﾊﾟｽを調べて存在するcab名全てを取得する
'* 引数　　　: rbln (out) cabﾌｧｲﾙがあったとき→true / なかったとき→false
'* 戻り値　　: true 成功  false 失敗
'* 備考　　　:
'* 更新履歴　: 2007/11/26 新規作成  by 大庭
'************************************************************************
Dim xIdx As Integer
Dim xFile As File
    
afChkDir = False
    
On Error GoTo ErrProc
               
    Erase apCabNmTbl
    
    'フォルダ存在チェック
    Call cMakeAllDir(apTenpoTbl(COL_PATH, apintIdx))
        
    'FileSystemObjectの新しいインスタンスを生成する
    Dim xFso As FileSystemObject
    Set xFso = New FileSystemObject

    'Folder オブジェクトを取得する
    Dim xFolder As Folder
    Set xFolder = xFso.GetFolder(apTenpoTbl(COL_PATH, apintIdx))

    'すべてのcabﾌｧｲﾙ名を配列に保存
    xIdx = 0
    rbln = False
    For Each xFile In xFolder.Files
        If Right(xFile.Path, 3) = "cab" Then
            ReDim Preserve apCabNmTbl(xIdx)
            apCabNmTbl(xIdx) = xFile.Path
            rbln = True
            xIdx = xIdx + 1
        End If
    Next xFile

    '参照を解放
    Set xFso = Nothing
    Set xFolder = Nothing
    Set xFile = Nothing
    
afChkDir = True

Exit Function
    
'===== 異常処理 =====
ErrProc:
    dbErrDescription = Err.Description
    Call csPutLog("afChkDir", Err.Description, "Err_gap690")

End Function

Private Function afCabKaitou(ByVal vCabNm As String) As Boolean
'************************************************************************
'* 関数名　　: afCabKaitou()
'* 機能概要　: cabﾌｧｲﾙ解凍
'* 引数　　　: vCabNm (in) 解凍するcabﾌｧｲﾙ名
'* 戻り値　　: true 成功  false 失敗
'* 備考　　　:
'* 更新履歴　: 2007/11/26 新規作成  by 大庭
'************************************************************************

On Error GoTo ErrProc
    
    afCabKaitou = False
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afCabKaitou", "cabﾌｧｲﾙ解凍(" & Right(vCabNm, 29) & ")", "gap690", CInt(agLogFlg))
     
    '取込ﾊﾟｽ･･･右端に'\'がないとき→'\'付加
    If Right(apTenpoTbl(COL_PATH, apintIdx), 1) <> "\" Then
        apTenpoTbl(COL_PATH, apintIdx) = apTenpoTbl(COL_PATH, apintIdx) & "\"
    End If
    
    'もしcsv,logﾌｧｲﾙが残っていたら削除
    If Dir(apTenpoTbl(COL_PATH, apintIdx) & "*.csv") <> "" Then
        Kill (apTenpoTbl(COL_PATH, apintIdx) & "*.csv")
    End If
    If Dir(apTenpoTbl(COL_PATH, apintIdx) & "*.log") <> "" Then
        Kill (apTenpoTbl(COL_PATH, apintIdx) & "*.log")
    End If
    
    'cabﾌｧｲﾙ 解凍
     Cab 0, "-x -o -i " & vCabNm & " " & apTenpoTbl(COL_PATH, apintIdx) & "\", "", 0
     
afCabKaitou = True

Exit Function

'===== 異常処理 =====
ErrProc:
    dbErrDescription = Err.Description
    Call csPutLog("afCabKaitou", Err.Description, "Err_gap690")
        
End Function


Private Function afImportTakuhaiF() As Boolean
'************************************************************************
'*  関数名　　: afimportTakuhaiF()
'*  機能概要　: ﾃｰﾌﾞﾙに取込（宅配売上伝票HF,MF 履歴HF,履歴MF）
'*  引数　　　: なし
'*  戻り値　　: true 成功  false 失敗
'*  備考　　　:
'*  更新履歴　: 2007/11/26 新規作成  by 大庭
'*  更新履歴　: 2009/07/17 Rev 9.7.17 2次ﾌｪｰｽﾞ by 大庭
'*          　: Rev 12.12.3 PF T-Point対応(A_宅配支払明細F,A_履歴_宅配支払明細Fの取込対応)  by 高木
'*            : Rev 18.3.19 No.18_005 宅配システム売上取込タイムアウトエラー改善(s-828)対応 ログ出力追加 by tamura
'************************************************************************
Dim xSql As String
Dim xIdx As Integer

Dim xTblNm As String      'ﾃｰﾌﾞﾙ名
Dim xRireki As String
Dim xCnt As Integer

afImportTakuhaiF = False
On Error GoTo ErrProc

    'トランザクション開始
    adoConn.BeginTrans

    For xIdx = 0 To 7
           
        Select Case xIdx
            Case 0
                xTblNm = "A_宅配売上伝票HF"
            Case 1
                xTblNm = "A_履歴_宅配売上伝票HF"
            '[add-sta]Rev 9.7.17 by Oba
            Case 2
                xTblNm = "A_宅配売上伝票_値割引実績MF"
            Case 3
                xTblNm = "A_履歴_宅配売上伝票_値割引実績MF"
            '[add-end]Rev 9.7.17 by Oba
            Case 4
                xTblNm = "A_宅配売上伝票MF"
                xRireki = ""
            Case 5
                xTblNm = "A_履歴_宅配売上伝票MF"
                xRireki = "履歴_"
            Case 6
                xTblNm = "A_宅配支払明細F"
                xRireki = ""
            Case 7
                xTblNm = "A_履歴_宅配支払明細F"
                xRireki = "履歴_"
        End Select
        
        Call csPutLog("afImportTakuhaiF", "  取込処理開始：" & xTblNm, "gap690", CInt(agLogFlg))
        
        'CSVﾌｧｲﾙがある場合のみ処理
        If Dir(apTenpoTbl(COL_PATH, apintIdx) & xTblNm & ".csv") <> "" Then
             
            'CSV → 配列
            If afCsvToArray(xTblNm & ".csv") = False Then Exit Function
                        
            'ﾜｰｸﾃｰﾌﾞﾙを一旦DELETE
            xSql = "Delete from W" & xTblNm
            
            'SQL実行
            adoConn.Execute xSql
                       
            '配列 → ﾜｰｸﾃｰﾌﾞﾙ
            If afArrayToTbl("W" & xTblNm) = False Then Exit Function
            
            '[add-sta]Rev 9.7.17 by Oba---【ﾁﾗｼ識別番号のUPDATE】ﾛｰｶﾙにはそのままのﾃﾞｰﾀを残しておきたいため、当ﾌﾟﾛｸﾞﾗﾑにてUPDATE処理を行う
            Select Case xIdx
            Case 4, 5
            
                'MFのﾁﾗｼ識別番号がﾏｲﾅｽのもの(契約分)を0にUPDATE
                xSql = "Update WA_" & xRireki & "宅配売上伝票MF"
                xSql = xSql & " Set チラシ識別番号 = 0"
                xSql = xSql & " From WA_" & xRireki & "宅配売上伝票MF"
                xSql = xSql & " Where WA_" & xRireki & "宅配売上伝票MF.チラシ識別番号<0"
                
                'SQL実行
                adoConn.Execute xSql, xCnt
            
            
                '値割引MFのﾁﾗｼ識別番号（ｸｰﾎﾟﾝが紐づくﾁﾗｼの情報）をMFにUPDATE
                '（値割引MFの押下順最小のﾁﾗｼ識別番号をｾｯﾄ。MFのﾁﾗｼ識別番号=0の場合のみ。）
            
                xSql = "Update WA_" & xRireki & "宅配売上伝票MF"
                xSql = xSql & " Set チラシ識別番号 = IsNull(WA_" & xRireki & "宅配売上伝票_値割引実績MF.チラシ識別番号, 0)"
                xSql = xSql & " From WA_" & xRireki & "宅配売上伝票MF"
                xSql = xSql & " left join ("
                xSql = xSql & "    select ﾁﾗｼ識別番号,売上伝票番号,行番号,ｻﾌﾞ行番号,"
                xSql = xSql & "    row_number() OVER(partition by 売上伝票番号,行番号,ｻﾌﾞ行番号 order by 押下順) 順番"
                xSql = xSql & "    From WA_" & xRireki & "宅配売上伝票_値割引実績MF"
                xSql = xSql & "    Where チラシ識別番号<>0"
                xSql = xSql & " ) WA_" & xRireki & "宅配売上伝票_値割引実績MF"
                xSql = xSql & "    on WA_" & xRireki & "宅配売上伝票MF.売上伝票番号=WA_" & xRireki & "宅配売上伝票_値割引実績MF.売上伝票番号"
                xSql = xSql & "    and WA_" & xRireki & "宅配売上伝票MF.行番号=WA_" & xRireki & "宅配売上伝票_値割引実績MF.行番号"
                xSql = xSql & "    and WA_" & xRireki & "宅配売上伝票MF.ｻﾌﾞ行番号=WA_" & xRireki & "宅配売上伝票_値割引実績MF.ｻﾌﾞ行番号"
                xSql = xSql & "    and WA_" & xRireki & "宅配売上伝票_値割引実績MF.順番=1"
                xSql = xSql & " Where WA_" & xRireki & "宅配売上伝票MF.チラシ識別番号=0"
            
                'SQL実行
                adoConn.Execute xSql, xCnt
            
            End Select
            '[add-end]Rev 9.7.17 by Oba---------------------------------------------------------------------------
            
            
            '対象売上日のﾃﾞｰﾀをdelete
            xSql = "delete from " & xTblNm
            xSql = xSql & " where 企業CD=" & apTenpoTbl(COL_KIGYOCD, apintIdx)
            xSql = xSql & "   and 店舗CD=" & apTenpoTbl(COL_TENPOCD, apintIdx)
            xSql = xSql & "   and 売上日 in "
            xSql = xSql & "   (select distinct 売上日 from W" & xTblNm & ")"
            
            'SQL実行
            adoConn.Execute xSql
                        
            'ﾜｰｸからﾃｰﾌﾞﾙにINSERT
            xSql = "insert into " & xTblNm
            xSql = xSql & " select * from W" & xTblNm
            
            'SQL実行
            adoConn.Execute xSql
            
        End If
    Next
 
    'ｺﾐｯﾄ
    adoConn.CommitTrans
  
afImportTakuhaiF = True

Exit Function

'===== 異常処理 =====
ErrProc:
    'ﾛｰﾙﾊﾞｯｸ
    adoConn.RollbackTrans
    dbErrDescription = Err.Description
    Call csPutLog("afimportTakuhaiF", Err.Description, "Err_gap690")
    
End Function

Private Function afImportUsingWkTbl() As Boolean
'************************************************************************
'*  関数名　　: afimportUsingWkTbl()
'*  機能概要　: ﾃｰﾌﾞﾙに取込（ﾜｰｸﾃｰﾌﾞﾙ使用のもの）
'*  引数　　　: なし
'*  戻り値　　: true 成功  false 失敗
'*  備考　　　:
'*  更新履歴　: 2007/11/26 新規作成  by 大庭
'*  更新履歴  : 2008/05/30 A_日別売上Fの曜日区分を取込処理で修正するよう変更 by大庭
'*            : Rev 12.12.3 PF T-Point対応(A_日別売上支払明細Fの取込対応)  by 高木
'*            : Rev 18.3.19 No.18_005 宅配システム売上取込タイムアウトエラー改善(s-828)対応 by tamura
'************************************************************************
Dim xSql As String
Dim xIdx As Integer
Dim xIdx2 As Integer

Dim xTblNm(11) As String

Const X_CON_BULKINSERT_TABLE_IDX_1 As Integer = 9   'A_地域別配達状況F


afImportUsingWkTbl = False
On Error GoTo ErrProc

    xTblNm(0) = "A_配達実績F"
    xTblNm(1) = "A_履歴_配達実績F"
    xTblNm(2) = "A_日次締F"
    xTblNm(3) = "A_ﾄﾞﾗｲﾊﾞｰ精算F"
    xTblNm(4) = "A_日別売上F"
    xTblNm(5) = "A_日別時間売上F"
    xTblNm(6) = "A_日別時間別ﾒﾆｭｰF"
    xTblNm(7) = "A_日別ﾒﾆｭｰF"
    xTblNm(8) = "A_日別配達状況F"
    xTblNm(9) = "A_地域別配達状況F"
    xTblNm(10) = "P_出金明細F"
    xTblNm(11) = "A_日別売上支払明細F"

       
    For xIdx = 0 To UBound(xTblNm)
    
        Call csPutLog("afImportUsingWkTbl", "  取込処理開始：" & xTblNm(xIdx), "gap690", CInt(agLogFlg))
        'トランザクション開始
        adoConn.BeginTrans
        
        'CSVﾌｧｲﾙがある場合のみ処理
        If Dir(apTenpoTbl(COL_PATH, apintIdx) & xTblNm(xIdx) & ".csv") <> "" Then
            
            'BULK INSERT判断
            If xIdx = X_CON_BULKINSERT_TABLE_IDX_1 Then
                '□BULK INSERT対象
                'ﾜｰｸﾃｰﾌﾞﾙを一旦DELETE
                xSql = "Delete from W" & xTblNm(xIdx)
                
                'SQL実行
                adoConn.Execute xSql
                
                'BULK INSERT
                If afBulkInsert(xTblNm(xIdx), True) = False Then
                    Exit Function
                End If
            
            Else
                'CSV → 配列
                If afCsvToArray(xTblNm(xIdx) & ".csv") = False Then Exit Function
                
                'add-str 20080530　曜日区分を置き換え
                If xTblNm(xIdx) = "A_日別売上F" Then
                    For xIdx2 = 0 To UBound(apstrCsvData, 2)
                        apstrCsvData(5, xIdx2) = Format(CDate(apstrCsvData(2, xIdx2)), "w", vbSunday)
                    Next
                End If
                'add-end
                
                'ﾜｰｸﾃｰﾌﾞﾙを一旦DELETE
                xSql = "Delete from W" & xTblNm(xIdx)
                
                'SQL実行
                adoConn.Execute xSql
                
                '配列 → ﾜｰｸﾃｰﾌﾞﾙ
                If afArrayToTbl("W" & xTblNm(xIdx)) = False Then Exit Function
                
            End If
            
            '対象売上日のﾃﾞｰﾀをdelete
            xSql = "delete from " & xTblNm(xIdx)
            xSql = xSql & " where 企業CD=" & apTenpoTbl(COL_KIGYOCD, apintIdx)
            xSql = xSql & "   and 店舗CD=" & apTenpoTbl(COL_TENPOCD, apintIdx)
            If xTblNm(xIdx) <> "A_地域別配達状況F" Then
            '（A_地域別配達状況Fは店舗毎に全ﾃﾞｰﾀdelete）
                If xTblNm(xIdx) = "P_出金明細F" Then
                    '（P_出金明細Fは対象年月日毎に全ﾃﾞｰﾀdelete）
                    xSql = xSql & "   and 年月日 in "
                    xSql = xSql & "   (select distinct 年月日 from W" & xTblNm(xIdx) & ")"
                Else
                    xSql = xSql & "   and 売上日 in "
                    xSql = xSql & "   (select distinct 売上日 from W" & xTblNm(xIdx) & ")"
                End If
            End If
                        
            'SQL実行
            adoConn.Execute xSql
                            
            'ﾜｰｸからﾃｰﾌﾞﾙにINSERT
            xSql = "insert into " & xTblNm(xIdx)
            xSql = xSql & " select * from W" & xTblNm(xIdx)
                       
            'SQL実行
            adoConn.Execute xSql
            
            'A_日別ﾒﾆｭｰFのときのみ
            If xTblNm(xIdx) = "A_日別ﾒﾆｭｰF" Then
                If afExecuteProcedure() = False Then GoTo ErrProc
            End If
        End If
        
        'ｺﾐｯﾄ
        adoConn.CommitTrans
    Next
 

afImportUsingWkTbl = True

Exit Function

'===== 異常処理 =====
ErrProc:
    'ﾛｰﾙﾊﾞｯｸ
    adoConn.RollbackTrans
    dbErrDescription = Err.Description
    Call csPutLog("afImportUsingWkTbl", xTblNm(xIdx) & ";" & Err.Description, "Err_gap690")
    
End Function

Private Function afImportByDelIns() As Boolean
'************************************************************************
'*  関数名　　: afImportByDelIns()
'*  機能概要　: ﾃｰﾌﾞﾙに取込（DELETE/INSERTのもの）
'*  引数　　　: なし
'*  戻り値　　: true 成功  false 失敗
'*  備考　　　:
'*  更新履歴　: 2007/11/26 新規作成  by 大庭
'*            : Rev 18.3.19 No.18_005 宅配システム売上取込タイムアウトエラー改善(s-828)対応 by tamura
'************************************************************************
Dim xSql As String
Dim xIdx As Integer

Dim xTblNm(6) As String

Const X_CON_BULKINSERT_TABLE_IDX_1 As Integer = 0   'I_顧客
Const X_CON_BULKINSERT_TABLE_IDX_2 As Integer = 1   'I_顧客ｻﾌﾞ
Const X_CON_BULKINSERT_TABLE_IDX_3 As Integer = 3   'I_顧客実績


afImportByDelIns = False

On Error GoTo ErrProc

    xTblNm(0) = "I_顧客"
    xTblNm(1) = "I_顧客ｻﾌﾞ"
    xTblNm(2) = "I_顧客客層"
    xTblNm(3) = "I_顧客実績"
    
    xTblNm(4) = "P_支払先"
    xTblNm(5) = "P_配布業者"
    xTblNm(6) = "P_権限"

             
    For xIdx = 0 To UBound(xTblNm)
    
        Call csPutLog("afImportByDelIns", "  取込処理開始：" & xTblNm(xIdx), "gap690", CInt(agLogFlg))
        'トランザクション開始
        adoConn.BeginTrans
        
        'CSVﾌｧｲﾙがある場合のみ処理
        If Dir(apTenpoTbl(COL_PATH, apintIdx) & xTblNm(xIdx) & ".csv") <> "" Then
        
            '対象店舗のﾃﾞｰﾀをdelete
            xSql = "delete from " & xTblNm(xIdx)
            xSql = xSql & " where 企業CD=" & apTenpoTbl(COL_KIGYOCD, apintIdx)
            xSql = xSql & "   and 店舗CD=" & apTenpoTbl(COL_TENPOCD, apintIdx)
            
             '（P_権限 adminのﾃﾞｰﾀは削除対象外）
            If xTblNm(xIdx) = "P_権限" Then
                xSql = xSql & "   and not 権限区分=9"
            End If
            
            'SQL実行
            adoConn.Execute xSql
                
            'BULK INSERT判断
            Select Case xIdx
            Case X_CON_BULKINSERT_TABLE_IDX_1, X_CON_BULKINSERT_TABLE_IDX_2, X_CON_BULKINSERT_TABLE_IDX_3
                '□BULK INSERT対象
                'BULK INSERT
                If afBulkInsert(xTblNm(xIdx)) = False Then
                    Exit Function
                End If
            
            Case Else
                'CSV → 配列
                If afCsvToArray(xTblNm(xIdx) & ".csv") = False Then Exit Function
                               
                '配列 → ﾃｰﾌﾞﾙへinsert
                If afArrayToTbl(xTblNm(xIdx)) = False Then Exit Function
                       
            End Select
        End If
        
        'ｺﾐｯﾄ
        adoConn.CommitTrans
    Next
  
  
afImportByDelIns = True

Exit Function

'===== 異常処理 =====
ErrProc:
    'ﾛｰﾙﾊﾞｯｸ
    adoConn.RollbackTrans
    dbErrDescription = Err.Description
    Call csPutLog("afImportByDelIns", xTblNm(xIdx) & ";" & Err.Description, "Err_gap690")
    
End Function


Private Function afImportByUpdIns() As Boolean
'************************************************************************
'*  関数名　　: afImportByUpdIns()
'*  機能概要　: ﾃｰﾌﾞﾙに取込（UPDATE/INSERTのもの）
'*  引数　　　: なし
'*  戻り値　　: true 成功  false 失敗
'*  備考　　　:
'*  更新履歴　: 2007/11/26 新規作成  by 大庭
'*            : Rev 18.3.19 No.18_005 宅配システム売上取込タイムアウトエラー改善(s-828)対応 by tamura
'************************************************************************
Dim xSql As String
Dim xIdx As Long
Dim xIdxS As Long
Dim xRowIdx As Long
Dim xWDate As String

Dim xTblNm(10) As String

Const X_CON_BULKINSERT_TABLE_IDX_1 As Integer = 0   'I_顧客実績月別推移

afImportByUpdIns = False

On Error GoTo ErrProc

    xTblNm(0) = "I_顧客実績月別推移"
    xTblNm(1) = "I_ｸﾚｰﾑ区分履歴"
    xTblNm(2) = "I_ｸﾚｰﾑ対応履歴"
    xTblNm(3) = "I_ｸﾚｰﾑ履歴"
    xTblNm(4) = "I_ﾃﾞｼﾙ分析結果"
    xTblNm(5) = "I_削除_顧客"
    xTblNm(6) = "I_削除_顧客ｻﾌﾞ"
    xTblNm(7) = "I_削除_顧客客層"
    xTblNm(8) = "Q_販促計画F"
    xTblNm(9) = "Q_販促実績F"
    xTblNm(10) = "I_顧客履歴"

    
    For xIdx = 0 To UBound(xTblNm)
       
        Call csPutLog("afImportByUpdIns", "  取込処理開始：" & xTblNm(xIdx), "gap690", CInt(agLogFlg))
        'CSVﾌｧｲﾙがある場合のみ処理
        If Dir(apTenpoTbl(COL_PATH, apintIdx) & xTblNm(xIdx) & ".csv") <> "" Then
            
            'トランザクション開始
            adoConn.BeginTrans
            
            'BULK INSERT判断
            If xIdx = X_CON_BULKINSERT_TABLE_IDX_1 Then
                '□BULK INSERT対象
                'ﾜｰｸﾃｰﾌﾞﾙを一旦DELETE
                xSql = "Delete from W" & xTblNm(xIdx)
                
                'SQL実行
                adoConn.Execute xSql
                
                If afBulkInsert(xTblNm(xIdx), True) = False Then
                    Exit Function
                End If
                
                'Sql文作成
                xSql = afSetDelSql(xTblNm(xIdx), xRowIdx)
                'SQL実行
                adoConn.Execute xSql
                     
                'ﾜｰｸからﾃｰﾌﾞﾙにINSERT
                xSql = "insert into " & xTblNm(xIdx)
                xSql = xSql & " select * from W" & xTblNm(xIdx)
                           
                'SQL実行
                adoConn.Execute xSql
                
            Else
            
                 'CSV → 配列
                 If afCsvToArray(xTblNm(xIdx) & ".csv") = False Then Exit Function
        
                 'Key項目にてDelete
                 For xRowIdx = 0 To UBound(apstrCsvData, 2)
                 
                     'Sql文作成
                     xSql = afSetDelSql(xTblNm(xIdx), xRowIdx)
                     'SQL実行
                     adoConn.Execute xSql
                     
                     'Q_日別POST状況集計用に、Q_販促実績Fより対象日を配列に保存
                     If xTblNm(xIdx) = "Q_販促実績F" Then
                         If xWDate <> apstrCsvData(6, xRowIdx) Then
                             ReDim Preserve apTaisyobi(xIdxS)
                             apTaisyobi(xIdxS) = apstrCsvData(6, xRowIdx)
                             xWDate = apstrCsvData(6, xRowIdx)
                             xIdxS = xIdxS + 1
                         End If
                     End If
                 Next
            
                '配列 → ﾃｰﾌﾞﾙへinsert
                If afArrayToTbl(xTblNm(xIdx)) = False Then Exit Function
                
            End If
            'ｺﾐｯﾄ
            adoConn.CommitTrans
                
        End If
                
    Next

afImportByUpdIns = True

Exit Function

'===== 異常処理 =====
ErrProc:
    'ﾛｰﾙﾊﾞｯｸ
    adoConn.RollbackTrans
    dbErrDescription = Err.Description
    Call csPutLog("afImportByUpdIns", xTblNm(xIdx) & ";" & Err.Description, "Err_gap690")
    
End Function

Private Function afImportNetOrder() As Boolean
'************************************************************************
'*  関数名　　: afImportNetOrder()
'*  機能概要　: ネットオーダー連携データ 登録
'*  引数　　　: なし
'*  戻り値　　: true 成功  false 失敗
'*  備考　　　:
'*  更新履歴　: Rev 19.3.26  No.18_054  宅配システム楽天連携(s-896) by 末永
'*            : Rev 21.5.16 No.226 宅配システム 新サイトデータ連携対応 by tamura
'************************************************************************
    Dim xSql As String
    Dim xTblNm(1) As String
    Dim xIdx As Long
    Dim xRowIdx As Long
    Dim xNetKihonOldFlg As Boolean
    Dim hFso As FileSystemObject
    Dim xArrData() As String     '項目数確認用一時配列
    Dim hFsoTS As TextStream

afImportNetOrder = False
    
On Error GoTo ErrProc

    xTblNm(0) = "NET_基本情報部"
    xTblNm(1) = "NET_注文ﾃﾞｰﾀ"
        

    For xIdx = 0 To UBound(xTblNm)
       
        Call csPutLog("afImportNetOrder", "  取込処理開始：" & xTblNm(xIdx), "gap690", CInt(agLogFlg))
        'NET_基本情報部旧使用フラグ クリア
        xNetKihonOldFlg = False
        
        'csvファイルが存在する場合のみ登録処理を実施
        If Dir(apTenpoTbl(COL_PATH, apintIdx) & xTblNm(xIdx) & ".csv") <> "" Then
            'NET_基本情報部旧使用 判断
            If xTblNm(xIdx) = "NET_基本情報部" Then
                Set hFso = New FileSystemObject
                Set hFsoTS = hFso.OpenTextFile(apTenpoTbl(COL_PATH, apintIdx) & xTblNm(xIdx) & ".csv", ForReading)
                '一行データを読み込み、カンマ区切りで配列に変換
                xArrData = Split(hFsoTS.ReadLine, ",")
                If UBound(xArrData) + 1 = 23 Then
                    xNetKihonOldFlg = True
                End If
                hFsoTS.Close
                Set hFsoTS = Nothing
            End If
            
            'トランザクション開始
            adoConn.BeginTrans
            
            'ﾜｰｸﾃｰﾌﾞﾙを一旦DELETE
            If xNetKihonOldFlg Then
                xSql = "Delete from W" & xTblNm(xIdx) & "_旧"
            Else
                xSql = "Delete from W" & xTblNm(xIdx)
            End If
            xSql = xSql & " where 企業CD=" & apTenpoTbl(COL_KIGYOCD, apintIdx)
            xSql = xSql & "   and 店舗CD=" & apTenpoTbl(COL_TENPOCD, apintIdx)
            
            'SQL実行
            adoConn.Execute xSql
                        
            If xNetKihonOldFlg Then
                If afBulkInsertNetKihonOld() = False Then
                    Exit Function
                End If
            Else
                If afBulkInsert(xTblNm(xIdx), True) = False Then
                    Exit Function
                End If
            End If
            
            'Sql文作成
            xSql = afSetDelSql(xTblNm(xIdx), xRowIdx, xNetKihonOldFlg)
            'SQL実行
            adoConn.Execute xSql
                
            'ﾜｰｸからﾃｰﾌﾞﾙにINSERT
            xSql = "insert into " & xTblNm(xIdx)
            If xNetKihonOldFlg Then
                xSql = xSql & " select "
                xSql = xSql & " [企業CD],[店舗CD],[連携元区分],[注文ID],[お客様名称]"
                xSql = xSql & ",[連絡先情報],[住所],[ﾋﾞﾙ名],[注文区分],[配達時刻]"
                xSql = xSql & ",[支払方法種別],[請求金額],[値引き金額],[端数金額],[送料金額]"
                xSql = xSql & ",[ﾎﾟｲﾝﾄ利用数],[領収書宛名],[顧客入力備考],[注文時刻],[お客様名称よみ]"
                xSql = xSql & ",[ﾙｰﾄ番号],[送信元端末]"
                xSql = xSql & ",'' as 取引情報,[更新日付]"
                xSql = xSql & " from W" & xTblNm(xIdx) & "_旧"
            Else
                xSql = xSql & " select * from W" & xTblNm(xIdx)
            End If
            xSql = xSql & " where 企業CD=" & apTenpoTbl(COL_KIGYOCD, apintIdx)
            xSql = xSql & "   and 店舗CD=" & apTenpoTbl(COL_TENPOCD, apintIdx)
                                   
            'SQL実行
            adoConn.Execute xSql
                        
            'ｺﾐｯﾄ
            adoConn.CommitTrans
    
        End If
    Next
    
afImportNetOrder = True
    
Exit Function

'===== 異常処理 =====
ErrProc:
    'ﾛｰﾙﾊﾞｯｸ
    adoConn.RollbackTrans
    If dbErrDescription = "" Then
        dbErrDescription = Err.Description
    End If
    Call csPutLog("afImportNetOrder", dbErrDescription, "Err_gap690")
End Function

Private Function afSetDelSql(ByVal vTblNm As String, ByVal vRowIdx As Long, Optional ByVal vNetKihonOldFlg As Boolean = False) As String
'************************************************************************
'*  関数名　　: afSetDelSql()
'*  機能概要　: key項目にてdeleteするSql文を作成
'*  引数　　　: vTblNm（in）テーブル名   vRowIdx（in）行ｲﾝﾃﾞｯｸｽ  vNetKihonOldFlg NET_基本情報部旧使用フラグ
'*  戻り値　　: Sql文
'*  備考　　　:
'*  更新履歴　: 2007/11/26 新規作成  by 大庭
'*            : Rev 18.3.19 No.18_005 宅配システム売上取込タイムアウトエラー改善(s-828)対応 by tamura
'*            : Rev 19.3.26  No.18_054  宅配システム楽天連携(s-896) by 末永
'*            : Rev 21.5.16 No.226 宅配システム 新サイトデータ連携対応 by tamura
'************************************************************************
Dim xSql As String

    On Error GoTo ErrProc

        
    xSql = "delete from " & vTblNm
    xSql = xSql & " where 企業CD=" & apstrCsvData(0, vRowIdx)
    xSql = xSql & "   and 店舗CD=" & apstrCsvData(1, vRowIdx)
    
    Select Case vTblNm
        Case "I_顧客実績月別推移"
            xSql = xSql & " and exists (select * from WI_顧客実績月別推移  "
            xSql = xSql & "     where WI_顧客実績月別推移.企業CD=I_顧客実績月別推移.企業CD "
            xSql = xSql & "     and WI_顧客実績月別推移.店舗CD=I_顧客実績月別推移.店舗CD "
            xSql = xSql & "     and WI_顧客実績月別推移.顧客CD=I_顧客実績月別推移.顧客CD "
            xSql = xSql & "     and WI_顧客実績月別推移.年月日=I_顧客実績月別推移.年月日 "
            xSql = xSql & " ) "

        Case "I_ｸﾚｰﾑ区分履歴"
            xSql = xSql & " and 売上伝票番号=" & apstrCsvData(2, vRowIdx)
            xSql = xSql & " and 顧客CD=" & apstrCsvData(3, vRowIdx)
            xSql = xSql & " and 日付='" & apstrCsvData(4, vRowIdx) & "'"
            xSql = xSql & " and ｸﾚｰﾑ区分=" & apstrCsvData(5, vRowIdx)
            
        Case "I_ｸﾚｰﾑ対応履歴"
            xSql = xSql & " and 売上伝票番号=" & apstrCsvData(2, vRowIdx)
            xSql = xSql & " and 顧客CD=" & apstrCsvData(3, vRowIdx)
            xSql = xSql & " and 日付='" & apstrCsvData(4, vRowIdx) & "'"
            xSql = xSql & " and 対応ID=" & apstrCsvData(5, vRowIdx)
            xSql = xSql & " and 対応日付='" & apstrCsvData(6, vRowIdx) & "'"
    
        Case "I_ｸﾚｰﾑ履歴"
            xSql = xSql & " and 売上伝票番号=" & apstrCsvData(2, vRowIdx)
            xSql = xSql & " and 顧客CD=" & apstrCsvData(3, vRowIdx)
            xSql = xSql & " and 日付='" & apstrCsvData(4, vRowIdx) & "'"
   
        Case "I_ﾃﾞｼﾙ分析結果"
            
        Case "Q_販促計画F"
            'xSql = xSql & " and 配布計画CD=" & apstrCsvData(2, vRowIdx)
            xSql = xSql & " and 地域CD=" & apstrCsvData(3, vRowIdx)
            xSql = xSql & " and 配布方法区分=" & apstrCsvData(4, vRowIdx)
            xSql = xSql & " and ﾁﾗｼ識別CD=" & apstrCsvData(5, vRowIdx)
            xSql = xSql & " and 予定日='" & apstrCsvData(6, vRowIdx) & "'"
            xSql = xSql & " and 配布担当者CD=" & apstrCsvData(9, vRowIdx)
            
        Case "Q_販促実績F"
            'xSql = xSql & " and 配布計画CD=" & apstrCsvData(2, vRowIdx)
            xSql = xSql & " and 地域CD=" & apstrCsvData(3, vRowIdx)
            xSql = xSql & " and 配布方法区分=" & apstrCsvData(4, vRowIdx)
            xSql = xSql & " and ﾁﾗｼ識別CD=" & apstrCsvData(5, vRowIdx)
            xSql = xSql & " and 年月日='" & apstrCsvData(6, vRowIdx) & "'"
            xSql = xSql & " and 配布開始時刻='" & apstrCsvData(7, vRowIdx) & "'"
            xSql = xSql & " and 配布担当者CD=" & apstrCsvData(10, vRowIdx)
            
        Case "I_顧客履歴"
            xSql = xSql & " and 顧客CD=" & apstrCsvData(2, vRowIdx)
            
            
        Case "NET_基本情報部"
            If vNetKihonOldFlg Then
                xSql = xSql & " and exists (select * from WNET_基本情報部_旧  "
                xSql = xSql & "     where WNET_基本情報部_旧.企業CD=NET_基本情報部.企業CD "
                xSql = xSql & "     and WNET_基本情報部_旧.店舗CD=NET_基本情報部.店舗CD "
                xSql = xSql & "     and WNET_基本情報部_旧.連携元区分=NET_基本情報部.連携元区分 "
                xSql = xSql & "     and WNET_基本情報部_旧.注文ID=NET_基本情報部.注文ID "
                xSql = xSql & " ) "
            Else
                xSql = xSql & " and exists (select * from WNET_基本情報部  "
                xSql = xSql & "     where WNET_基本情報部.企業CD=NET_基本情報部.企業CD "
                xSql = xSql & "     and WNET_基本情報部.店舗CD=NET_基本情報部.店舗CD "
                xSql = xSql & "     and WNET_基本情報部.連携元区分=NET_基本情報部.連携元区分 "
                xSql = xSql & "     and WNET_基本情報部.注文ID=NET_基本情報部.注文ID "
                xSql = xSql & " ) "
            End If
        
        Case "NET_注文ﾃﾞｰﾀ"
            xSql = xSql & " and exists (select * from WNET_注文ﾃﾞｰﾀ  "
            xSql = xSql & "     where WNET_注文ﾃﾞｰﾀ.企業CD=NET_注文ﾃﾞｰﾀ.企業CD "
            xSql = xSql & "     and WNET_注文ﾃﾞｰﾀ.店舗CD=NET_注文ﾃﾞｰﾀ.店舗CD "
            xSql = xSql & "     and WNET_注文ﾃﾞｰﾀ.連携元区分=NET_注文ﾃﾞｰﾀ.連携元区分 "
            xSql = xSql & "     and WNET_注文ﾃﾞｰﾀ.注文ID=NET_注文ﾃﾞｰﾀ.注文ID "
            xSql = xSql & " ) "
            
        Case Else
            xSql = "delete from " & vTblNm
            xSql = xSql & " where 企業CD=" & apstrCsvData(1, vRowIdx)
            xSql = xSql & "   and 店舗CD=" & apstrCsvData(2, vRowIdx)
            xSql = xSql & "   and 顧客CD=" & apstrCsvData(3, vRowIdx)
        
            Select Case vTblNm
                Case "I_削除_顧客"

                Case "I_削除_顧客ｻﾌﾞ"
                    xSql = xSql & " and 電話番号='" & apstrCsvData(4, vRowIdx) & "'"
                    
                Case "I_削除_顧客客層"
                    xSql = xSql & " and 客層CD=" & apstrCsvData(4, vRowIdx)
            End Select

    End Select
    
    '戻り値セット
    afSetDelSql = xSql
    
Exit Function

'===== 異常処理 =====
ErrProc:
    'ﾛｰﾙﾊﾞｯｸ
    adoConn.RollbackTrans
    dbErrDescription = Err.Description
    Call csPutLog("afSetDelSql", dbErrDescription, "Err_gap690")

End Function
    

Private Function afCsvToArray(ByVal vFile As String) As Boolean
'************************************************************************
'*  関数名　　: afCsvToArray()
'*  機能概要　: CSV → 配列
'*  引数　　　: vFile（in）処理対象ﾌｧｲﾙ
'*  戻り値　　: true 成功  false 失敗
'*  備考　　　:
'*  更新履歴　: 2007/11/26 新規作成  by 大庭
'************************************************************************
Dim xFreefile As Integer    'ﾌｧｲﾙﾅﾝﾊﾞｰ
Dim xIdx As Long         'ｶｳﾝﾀ
Dim xIdxS As Long        'ｶｳﾝﾀ
Dim xFileNm As String       'ﾌｧｲﾙ名称
Dim xTempStr As String
Dim xRecCnt As Long
Dim xFldCnt As Long
Dim xData As String
Dim xHeaderData() As String

    
afCsvToArray = False

On Error GoTo Error_Proc

    Erase apstrCsvData

    xTempStr = ""
    xRecCnt = 0  '行数
    xFldCnt = 0  '列数

    xFreefile = FreeFile
    xFileNm = apTenpoTbl(COL_PATH, apintIdx) & vFile  'ﾌｧｲﾙ名

    Open xFileNm For Input As xFreefile               'ｼｰｹﾝｼｬﾙ入力ﾓｰﾄﾞで開く

    '1行目読み込み(フィールド数を確定させる)
    Line Input #xFreefile, xData
    xTempStr = ""
    xFldCnt = 0
    ReDim xHeaderData(xFldCnt)
    
    For xIdx = 1 To Len(xData)
        
        Select Case Mid(xData, xIdx, 1)
            Case Chr(34)    'ダブルクォーテーション
                For xIdxS = xIdx + 1 To Len(xData)
                    If Mid(xData, xIdxS, 1) = Chr(34) Then
                        xIdxS = xIdxS + 1
                        If xIdxS <= Len(xData) Then
                            If Mid(xData, xIdxS, 1) = Chr(34) Then
                                'ダブルクォーテーションを加える
                                xTempStr = xTempStr & Chr(34)
                            Else
                                '現フィールド終了
                                xHeaderData(xFldCnt) = xTempStr
                                xFldCnt = xFldCnt + 1
                                ReDim Preserve xHeaderData(xFldCnt)
                                xTempStr = ""
                                xIdx = xIdxS
                                Exit For
                            End If
                        Else
                            '現フィールド終了
                            xHeaderData(xFldCnt) = xTempStr
                            xFldCnt = xFldCnt + 1
                            ReDim Preserve xHeaderData(xFldCnt)
                            xTempStr = ""
                            xIdx = xIdxS
                            Exit For
                        End If
                    Else
                        xTempStr = xTempStr & Mid(xData, xIdxS, 1)
                    End If
                Next
            Case Chr(44)    'カンマ
                xHeaderData(xFldCnt) = xTempStr
                xFldCnt = xFldCnt + 1
                ReDim Preserve xHeaderData(xFldCnt)
                xTempStr = ""
            Case Else
                'その他
                xTempStr = xTempStr & Mid(xData, xIdx, 1)
        End Select
    Next

    xHeaderData(xFldCnt) = xTempStr
    
    '1行目をグローバル配列の１行目に格納
    ReDim apstrCsvData(xFldCnt, 0)
    For xIdx = 0 To xFldCnt
       apstrCsvData(xIdx, 0) = xHeaderData(xIdx)
    Next
                                
    xRecCnt = xRecCnt + 1

    '読み終わるまでループ
    Do Until EOF(xFreefile) = True

        '次行読込
        Line Input #xFreefile, xData
        xTempStr = ""
        xFldCnt = 0
        ReDim Preserve apstrCsvData(UBound(xHeaderData), xRecCnt)
        For xIdx = 1 To Len(xData)
                    
            Select Case Mid(xData, xIdx, 1)
                Case Chr(34)    'ダブルクォーテーション
                    For xIdxS = xIdx + 1 To Len(xData)
                        If Mid(xData, xIdxS, 1) = Chr(34) Then
                            xIdxS = xIdxS + 1
                            If xIdxS <= Len(xData) Then
                                If Mid(xData, xIdxS, 1) = Chr(34) Then
                                    'ダブルクォーテーションを加える
                                    xTempStr = xTempStr & Chr(34)
                                Else
                                    '現フィールド終了
                                    apstrCsvData(xFldCnt, xRecCnt) = xTempStr
                                    xFldCnt = xFldCnt + 1
                                    xTempStr = ""
                                    xIdx = xIdxS
                                    Exit For
                                End If
                            Else
                                '現フィールド終了
                                apstrCsvData(xFldCnt, xRecCnt) = xTempStr
                                xFldCnt = xFldCnt + 1
                                xTempStr = ""
                                xIdx = xIdxS
                                Exit For
                            End If
                        Else
                            xTempStr = xTempStr & Mid(xData, xIdxS, 1)
                        End If
                    Next
                Case Chr(44)    'カンマ
                    apstrCsvData(xFldCnt, xRecCnt) = xTempStr
                    xFldCnt = xFldCnt + 1
                    xTempStr = ""
                Case Else
                    'その他
                    xTempStr = xTempStr & Mid(xData, xIdx, 1)
            End Select
        Next

        apstrCsvData(xFldCnt, xRecCnt) = xTempStr
        xRecCnt = xRecCnt + 1

    Loop
    
    Close #xFreefile

afCsvToArray = True

Exit Function

'===== 異常処理 =====
Error_Proc:
    dbErrDescription = Err.Description
    Call csPutLog("afCsvToArray", Err.Description, "Err_gap690")

End Function


Private Function afArrayToTbl(ByVal vTblNm As String)
'************************************************************************
'*  関数名　　: afArrayToTbl()
'*  機能概要　: 配列 → ﾃｰﾌﾞﾙ
'*  引数　　　: vTblNm（in）処理対象ﾃｰﾌﾞﾙ名
'*  戻り値　　: true 成功  false 失敗
'*  備考　　　:
'*  更新履歴　: 2007/11/26 新規作成  by 大庭
'*          　: Rev 19.6.11  No.18_055  宅配システム軽減税率対応(s-888) by 力久
'************************************************************************
Dim xSql As String
Dim xColIdx As Long
Dim xRowIdx As Long
Dim xTypeTbl() As String
Dim xQuot As String
Dim xComma As String

afArrayToTbl = False

On Error GoTo ErrProc
  
  
    'システムテーブルより列のタイプを取得
    xSql = "SELECT dbo.syscolumns.xtype "
    xSql = xSql & " , dbo.syscolumns.name "
    xSql = xSql & "FROM dbo.sysobjects LEFT JOIN dbo.syscolumns ON "
    xSql = xSql & "dbo.sysobjects.id = dbo.syscolumns.id "
    xSql = xSql & "WHERE dbo.sysobjects.name='" & vTblNm & "'"
    xSql = xSql & " ORDER BY colid"
    
    Select Case cDaoSel2Mem(xSql, xTypeTbl())
        Case SQL_DATA_NONE    'ﾃﾞｰﾀ無し
            dbErrDescription = vTblNm & "の列タイプ取得ができませんでした"
            GoTo ErrProc
        Case SQL_NG           'ｴﾗｰ
            GoTo ErrProc
    End Select
    
    Select Case vTblNm
        Case "WA_日別売上F"
            '[WA_日別売上F]用登録処理
            If Not afInsertWorkDailySalesFile(vTblNm, xTypeTbl) Then
                GoTo ErrProc
            End If
            
        Case "WA_宅配売上伝票HF", "WA_履歴_宅配売上伝票HF", _
             "WA_宅配売上伝票MF", "WA_履歴_宅配売上伝票MF", _
             "WP_出金明細F"
            If Not afInsertWorkAddColumn(vTblNm, xTypeTbl) Then
                GoTo ErrProc
            End If
            
        Case Else
    
            '１行ずつINSERT
            xSql = "insert into " & vTblNm & " values "
            '=================登録処理====================
            Call asInsertValueCsvToWork(xSql, xTypeTbl)
        
    End Select
    
afArrayToTbl = True

Exit Function

'===== 異常処理 =====
ErrProc:

    'ﾛｰﾙﾊﾞｯｸ
    adoConn.RollbackTrans
    If dbErrDescription = "" Then
        dbErrDescription = Err.Description
    End If
    Call csPutLog("afArrayToTbl", vTblNm & ";" & dbErrDescription, "Err_gap690")
    
End Function

Private Function afInsertWorkDailySalesFile(ByVal vTableName As String, ByRef vTypeTbl() As String) As Boolean
'************************************************************************
'* 関数名　　: afInsertWB_Hibetsu_Uriage()
'* 機能概要　: [WA_日別売上F]用登録処理
'* 引数　　　: vTableName 処理対象ﾃｰﾌﾞﾙ名
'*     　　　: vTypeTbl   {0 => 処理対象ﾃｰﾌﾞﾙ各項目型
'*     　　　:             1 => 処理対象ﾃｰﾌﾞﾙ各項目名称}
'* 戻り値　　: true 成功  false 失敗
'* 備考　　　: [WB_日別売上F]はCSVにない項目(「値割引税」)を登録したり、
'*     　　　: CSVにない項目がある状態でも(「外税対象売上_標準税率分」以下項目)、登録を正常に終了するような処理を行うので、この関数で行う
'*     　　　: [WB_日別売上F]は特殊なので、基本的にこの関数を使用する
'* 更新履歴　: Rev 19.6.11  No.18_055  宅配システム軽減税率対応(s-888) by 力久
'************************************************************************
    afInsertWorkDailySalesFile = False

On Error GoTo ErrProc

    Dim xSql As String
    Dim xResultTbl() As String

    '=================項目チェック====================
    Dim xExistNewaribikiTax As Boolean    '[値割引税]がCSVに存在するか
    Dim xExistNewTaxAddColumn As Boolean  '[更新日付]以下の[外税対象売上_標準税率分]などがCSVに存在するか
    Dim xCsvColumnCount As Long           'Csv項目数
    xExistNewaribikiTax = True
    xExistNewTaxAddColumn = True
    xCsvColumnCount = UBound(apstrCsvData, 1) + 1
    'チェック①[値割引税]がCSVに存在するか否か.
    If xCsvColumnCount > 69 Then
        If Not IsDate(apstrCsvData(69, 0)) Then
            '[値割引税]がなければ、70番目は[外税対象売上_標準税率分]なので、日付型に変換は恐らく不可能.
            '[値割引税]があれば、70番目は[更新日付]なので、日付型に変換可能.
            If IsDate(apstrCsvData(68, 0)) Then
                '一応69番目もチェック.
                '[値割引税]がなければ、69番目は[更新日付]なので、日付型に変換可能.
                '[値割引税]があれば、69番目は[ﾕｰｻﾞID]なので、日付型に変換は恐らく不可能.
                
                xExistNewaribikiTax = False
            End If
        End If
    Else
        'CSVが69項目しかないのであれば、[値割引税]はなく、[外税対象売上_標準税率分]などもない
        xExistNewaribikiTax = False
        xExistNewTaxAddColumn = False
    End If
    
    'システムテーブルより列のカウントを取得
    xSql = "SELECT count(*)"
    xSql = xSql & "FROM dbo.sysobjects LEFT JOIN dbo.syscolumns ON "
    xSql = xSql & "dbo.sysobjects.id = dbo.syscolumns.id "
    xSql = xSql & "WHERE dbo.sysobjects.name='" & vTableName & "'"
    
    Select Case cDaoSel2Mem(xSql, xResultTbl())
        Case SQL_DATA_NONE    'ﾃﾞｰﾀ無し
            dbErrDescription = vTableName & "の列数取得ができませんでした"
            GoTo ErrProc
        Case SQL_NG           'ｴﾗｰ
         GoTo ErrProc
    End Select
    
    'チェック②[更新日付]以下の[外税対象売上_標準税率分]などがCSVに存在するか否か.
    If xExistNewTaxAddColumn Then
        '既にFalseの場合チェックする必要なし

        If CLng(xResultTbl(0, 0)) > 70 Then
            'A_日別売上Fの項目が軽減税率対応されている場合
            If xExistNewaribikiTax Then
                '[値割引税]があれば、項目数は70か78以上.
                If xCsvColumnCount = 70 Then
                    '70であれば、追加項目なし
                    xExistNewTaxAddColumn = False
                End If
            Else
                '[値割引税]がなければ、項目数は69か77以上.
                If xCsvColumnCount = 69 Then
                    '69であれば、追加項目なし
                    xExistNewTaxAddColumn = False
                End If
            End If
        Else
            'A_日別売上Fの項目が軽減税率対応されていなければ、CSVに軽減税率項目があっても取り込まない
            xExistNewTaxAddColumn = False
        End If
    End If

    '=================登録項目代入====================
    Dim xIdx As Integer
    Dim xInsertColumn As String '「INSERT INTO WA_日別売上F (項目1, 項目2, ...) VALUES」
    xInsertColumn = "INSERT INTO " & vTableName & " ( "
    For xIdx = 0 To UBound(vTypeTbl, 2)
        If Not xExistNewaribikiTax And vTypeTbl(1, xIdx) = "値割引税" Then
            '値割引税が不要の場合、代入しない.
            vTypeTbl(1, xIdx) = Empty
        ElseIf Not xExistNewTaxAddColumn And _
         ((xExistNewaribikiTax And xIdx > 70) Or (Not xExistNewaribikiTax And xIdx > 69)) Then
            '追加項目が不要の場合、代入しない.
            vTypeTbl(1, xIdx) = Empty
        Else
            If xIdx <> 0 Then
                xInsertColumn = xInsertColumn & " ,"
            End If
            xInsertColumn = xInsertColumn & vTypeTbl(1, xIdx)
        End If
    Next
    xInsertColumn = xInsertColumn & " ) VALUES "
    
    
    '=================登録処理====================
    Call asInsertValueCsvToWork(xInsertColumn, vTypeTbl)

    afInsertWorkDailySalesFile = True
    
    
Exit Function

'===== 異常処理 =====
ErrProc:
    If dbErrDescription = "" Then
        dbErrDescription = Err.Description
    End If
    Call csPutLog("afArrayToTbl", vTableName & ";" & dbErrDescription, "Err_gap690")
End Function

Private Function afInsertWorkAddColumn(ByVal vTableName As String, ByRef vTypeTbl() As String) As Boolean
'************************************************************************
'* 関数名　　: afInsertWorkAddColumn()
'* 機能概要　: 追加項目有無別登録処理
'* 引数　　　: vTableName 処理対象ﾃｰﾌﾞﾙ名
'*     　　　: vTypeTbl   {0 => 処理対象ﾃｰﾌﾞﾙ各項目型
'*     　　　:             1 => 処理対象ﾃｰﾌﾞﾙ各項目名称}
'* 戻り値　　: true 成功  false 失敗
'* 備考　　　: 実装の関係上、店舗によってDBの構成が違う(新項目がない)可能性があるので、
'*     　　　: CSVの項目が足りなくても、正常に動作するような処理をする関数
'* 更新履歴　: Rev 19.6.11  No.18_055  宅配システム軽減税率対応(s-888) by 力久
'************************************************************************
    afInsertWorkAddColumn = False

    Dim xSql As String
    Dim xTableCloumnCount As Integer
    Dim xTableMode As Integer '1:追加項目が四つの方 2:追加項目が一つの方
    Const X_CON_SHORI_MODE_HEADER = 1
    Const X_CON_SHORI_MODE_MEISAI = 2
    
    Const X_CON_TABLE_COLUMN_COUNT_TAKUHAI_HEADER = 32   '少ないと32多いと36
    Const X_CON_TABLE_COLUMN_COUNT_TAKUHAI_MEISAI = 31   '少ないと31多いと32
    Const X_CON_TABLE_COLUMN_COUNT_PAY_MONEY_MEISAI = 17 '少ないと17多いと18
    Dim xRirekiUpper As Integer
    xRirekiUpper = IIf(InStr(1, vTableName, "履歴") <> 0, 1, 0)
    Select Case vTableName
        Case "WA_宅配売上伝票HF", "WA_履歴_宅配売上伝票HF"
            '標準内税消費税
            '標準消費税
            '軽減内税消費税
            '軽減消費税
            xTableCloumnCount = X_CON_TABLE_COLUMN_COUNT_TAKUHAI_HEADER + xRirekiUpper
            xTableMode = X_CON_SHORI_MODE_HEADER
            
        Case "WA_宅配売上伝票MF", "WA_履歴_宅配売上伝票MF"
            '消費税率区分
            xTableCloumnCount = X_CON_TABLE_COLUMN_COUNT_TAKUHAI_MEISAI + xRirekiUpper
            xTableMode = X_CON_SHORI_MODE_MEISAI
        
        Case "WP_出金明細F"
            '消費税率区分
            xTableCloumnCount = X_CON_TABLE_COLUMN_COUNT_PAY_MONEY_MEISAI
            xTableMode = X_CON_SHORI_MODE_MEISAI
            
    End Select

    '=================項目チェック====================
    Dim xExistAddColumn As Boolean    '追加がCSVに存在するか
    Dim xCsvColumnCount As Long       'Csv項目数
    xCsvColumnCount = UBound(apstrCsvData, 1) + 1
    If xCsvColumnCount > xTableCloumnCount Then
        xExistAddColumn = True
    Else
        xExistAddColumn = False
    End If

    '=================登録項目代入====================
    Dim xIdx As Integer
    Dim xInsertColumn As String
    xInsertColumn = "INSERT INTO " & vTableName & " ( "
    For xIdx = 0 To UBound(vTypeTbl, 2)
        If xTableMode = X_CON_SHORI_MODE_HEADER And Not xExistAddColumn And _
        (vTypeTbl(1, xIdx) = "標準内税消費税" Or vTypeTbl(1, xIdx) = "標準消費税" Or vTypeTbl(1, xIdx) = "軽減内税消費税" Or vTypeTbl(1, xIdx) = "軽減消費税") Then
            '追加項目が不要の場合、代入しない.
        ElseIf xTableMode = X_CON_SHORI_MODE_MEISAI And Not xExistAddColumn And vTypeTbl(1, xIdx) = "消費税率区分" Then
            '追加項目が不要の場合、代入しない.
            
        Else
            If xIdx <> 0 Then
                xInsertColumn = xInsertColumn & " ,"
            End If
            xInsertColumn = xInsertColumn & vTypeTbl(1, xIdx)
        End If
    Next
    xInsertColumn = xInsertColumn & " ) VALUES "
    
    '=================登録処理====================
    Call asInsertValueCsvToWork(xInsertColumn, vTypeTbl)

    afInsertWorkAddColumn = True

End Function

Private Sub asInsertValueCsvToWork(ByVal vInsertColumn As String, ByRef vTypeTbl() As String)
'************************************************************************
'* 関数名　　: asInsertValueCsvToWork()
'* 機能概要　: CSVから値を受け取りテーブルに登録
'* 引数　　　: vInsertColumn 登録SQL項目部分
'*     　　　: vTypeTbl      {0 => 処理対象ﾃｰﾌﾞﾙ各項目型
'*     　　　:                1 => 処理対象ﾃｰﾌﾞﾙ各項目名称}
'* 戻り値　　: true 成功  false 失敗
'* 備考　　　: 実装の関係上、店舗によってDBの構成が違う(新項目がない)可能性があるので、
'*     　　　: CSVの項目が足りなくても、正常に動作するような処理をする関数
'* 更新履歴　: Rev 19.6.11  No.18_055  宅配システム軽減税率対応(s-888) by 力久
'************************************************************************

    '=================登録値代入====================
    Dim xSql As String
    Dim xColIdx As Long
    Dim xRowIdx As Long
    Dim xIdx As Long
    Dim xQuot As String
    Dim xComma As String
    xSql = "" '「(項目値1, 項目値2,...)
    '１行ずつINSERT
    For xRowIdx = 0 To UBound(apstrCsvData, 2)
        xSql = "("
        xIdx = 0
        For xColIdx = 0 To UBound(vTypeTbl, 2)
            If vTypeTbl(1, xColIdx) <> Empty And xIdx <= UBound(apstrCsvData, 1) Then
                'カンマ
                If xIdx <> UBound(apstrCsvData, 1) And xColIdx <> UBound(vTypeTbl, 2) Then
                    xComma = ","  '最終行以外
                Else
                    xComma = ")"  '最終行
                End If
                
                'シングルクォートでくくるか？
                If CInt(vTypeTbl(0, xIdx)) = 167 Then
                    xQuot = "'"   '文字列
                Else
                    xQuot = ""    '数値
                End If
                
                xSql = xSql & xQuot & Replace(Replace(apstrCsvData(xIdx, xRowIdx), "'", "''"), "++CrLf", Chr(13) & Chr(10)) & xQuot & xComma
                xIdx = xIdx + 1
            End If
        Next
        'SQL実行
        adoConn.Execute vInsertColumn & xSql
        
    Next

End Sub

Private Function afHibetuPostF(Optional ByVal vFunTani As Integer = 1, Optional ByVal vSyosuFlg As Integer = 0) As Boolean
'************************************************************************
'* 関数名　　: afHibetuPostF()
'* 機能概要　: Q_日別POST状況F 集計
'* 引数　　　: vFunTani (in) 何分以上配布したら配布人数にカウントするか 　default=1分
'*           : vSyosuFlg(in) 配布人数を小数で算出するか、整数で算出するか default=0;整数
'*           : ※仕様変更時のため、引数で指定
'* 戻り値　　: true 成功  false 失敗
'* 備考　　　:
'* 更新履歴　: 2007/11/26 新規作成  by 大庭
'*           : 2008/05/13 削除日付が考慮されていない不具合に対応 by 安倍
'************************************************************************
Dim xSql As String
Dim xIdx As Long
Dim xDateIdx As Integer
Dim xTimeIdx As Integer

Dim xSoujikan As Integer
Dim xStrHH As Integer
Dim xStrMM As Integer
Dim xEndHH As Integer
Dim xEndMM As Integer
Dim xTempStr As Integer
Dim xTempEnd As Integer

Dim xDatatbl() As String
Const COL_STR = 0
Const COL_END = 1

Dim xTotalTbl(1, 23) As Integer
Const COL_NINZU = 0
Const COL_JIKAN = 1


afHibetuPostF = False

On Error GoTo ErrProc

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afHibetuPostF", "Q_日別POST状況F 集計", "gap690", CInt(agLogFlg))
    
                
    'トランザクション開始
    adoConn.BeginTrans
    
    '対象日分ループ
    For xDateIdx = 0 To UBound(apTaisyobi)

        xSql = "select 配布開始時刻,配布終了時刻 "
        xSql = xSql & "from Q_販促実績F "
        xSql = xSql & "left join M_ﾁﾗｼ配布方法 "
        xSql = xSql & "  on  Q_販促実績F.企業CD=M_ﾁﾗｼ配布方法.企業CD "
        xSql = xSql & "  and Q_販促実績F.配布方法区分=M_ﾁﾗｼ配布方法.配布方法区分 "
        xSql = xSql & "where Q_販促実績F.企業CD=" & apTenpoTbl(COL_KIGYOCD, apintIdx)
        xSql = xSql & "  and Q_販促実績F.店舗CD=" & apTenpoTbl(COL_TENPOCD, apintIdx)
        xSql = xSql & "  and Q_販促実績F.年月日='" & apTaisyobi(xDateIdx) & "'"
        xSql = xSql & "  and M_ﾁﾗｼ配布方法.業者区分=0"
'' add-sta 2008/05/13
        xSql = xSql & "  and (isnull(Q_販促実績F.削除日付, '') = '') "
'' add-end 2008/05/13
    
        Select Case cDaoSel2Mem(xSql, xDatatbl())
        
        Case SQL_NG           'ｴﾗｰ
            GoTo ErrProc
            
        Case SQL_SUCCESS      'データあり
                
          
            Erase xTotalTbl
            For xIdx = 0 To UBound(xDatatbl, 2)
                        
                xStrHH = CInt(Left(xDatatbl(COL_STR, xIdx), 2))
                xStrMM = CInt(Right(xDatatbl(COL_STR, xIdx), 2))
                xEndHH = CInt(Left(xDatatbl(COL_END, xIdx), 2))
                xEndMM = CInt(Right(xDatatbl(COL_END, xIdx), 2))
            
                For xTimeIdx = 0 To 23
    
                   If (xStrHH <= xTimeIdx And (60 - xStrMM) >= vFunTani) And _
                      ((xEndHH > xTimeIdx) Or (xEndHH = xTimeIdx And xEndMM >= vFunTani)) Then
    
    
                       '配布時間
                        If xStrHH < xTimeIdx Or (xStrHH = xTimeIdx And xStrMM = 0) Then
                            xTempStr = 0
                        Else
                            xTempStr = xStrMM
                        End If
                        If xEndHH > xTimeIdx Then
                            xTempEnd = 60
                        Else
                            xTempEnd = xEndMM
                        End If
                        xSoujikan = xTempEnd - xTempStr
                        xTotalTbl(COL_JIKAN, xTimeIdx) = CInt(xTotalTbl(COL_JIKAN, xTimeIdx)) + xSoujikan
    
                        '配布人数
                        If vSyosuFlg = 0 Then  '整数値で算出
                            xTotalTbl(COL_NINZU, xTimeIdx) = CLng(xTotalTbl(COL_NINZU, xTimeIdx)) + 1
                        Else                   '小数値で算出
                            xTotalTbl(COL_NINZU, xTimeIdx) = CLng(xTotalTbl(COL_NINZU, xTimeIdx)) + (xSoujikan / 60)
                        End If
                    End If
    
                Next xTimeIdx
            Next xIdx
            
            'delete
            xSql = "delete from Q_日別POST状況F "
            xSql = xSql & "where 企業CD=" & apTenpoTbl(COL_KIGYOCD, apintIdx)
            xSql = xSql & "  and 店舗CD=" & apTenpoTbl(COL_TENPOCD, apintIdx)
            xSql = xSql & "  and 年月日='" & apTaisyobi(xDateIdx) & "'"
            
            'SQL実行
            adoConn.Execute xSql
            
            'insert
            For xTimeIdx = 0 To 23
                
                '配布実績のあがった時間帯のみinsert
                If xTotalTbl(COL_NINZU, xTimeIdx) <> 0 Or xTotalTbl(COL_JIKAN, xTimeIdx) <> 0 Then
                
                    xSql = "insert into Q_日別POST状況F values ("
                    xSql = xSql & apTenpoTbl(COL_KIGYOCD, apintIdx) & ", "
                    xSql = xSql & apTenpoTbl(COL_TENPOCD, apintIdx) & ", "
                    xSql = xSql & "'" & apTaisyobi(xDateIdx) & "',"
                    xSql = xSql & xTimeIdx & ", 0, "
                    xSql = xSql & xTotalTbl(COL_NINZU, xTimeIdx) & ", "
                    xSql = xSql & xTotalTbl(COL_JIKAN, xTimeIdx) & ", "
                    xSql = xSql & "'GAP690', "
                    xSql = xSql & "'" & Format(Now, "yyyy/mm/dd hh:nn:ss") & "')"
                    
                    'SQL実行
                    adoConn.Execute xSql
                End If
            
            Next xTimeIdx
            
        End Select
    
    Next xDateIdx
    
    'ｺﾐｯﾄ
    adoConn.CommitTrans

    
    afHibetuPostF = True

Exit Function

'===== 異常処理 =====
ErrProc:

    'ﾛｰﾙﾊﾞｯｸ
    adoConn.RollbackTrans

    If dbErrDescription = "" Then
        dbErrDescription = Err.Description
    End If
    Call csPutLog("afHibetuPostF", dbErrDescription, "Err_gap690")
End Function


Private Function afGetZaikoCon()
'************************************************************************
'*  関数名　　: afGetZaikoCon()
'*  機能概要　: M_企業の締日情報, M_在庫ｺﾝﾄﾛｰﾙの情報取得
'*  引数　　　: なし
'*  戻り値　　: true 成功  false 失敗
'*  備考　　　:
'*  更新履歴　: 2007/11/26 新規作成  by 大庭
'************************************************************************
Dim xDatatbl() As String
Dim xShimebiData() As String
Dim xTemp As String
Dim xTempGatsudo As String
Dim xSql As String

afGetZaikoCon = False

On Error GoTo ErrProc
    
    'M_企業より決算日、月度フラグのの取得
    xSql = "select 決算日, 月度ﾌﾗｸﾞ from M_企業"
    xSql = xSql & " where 企業CD=" & apTenpoTbl(COL_KIGYOCD, apintIdx)
    
    Select Case cDaoSel2Mem(xSql, xShimebiData())
        Case SQL_NG           'ｴﾗｰ
            GoTo ErrProc
        Case SQL_DATA_NONE
            dbErrDescription = "M_企業 ﾃﾞｰﾀなし"
            GoTo ErrProc
    End Select
    
    apShimebi = xShimebiData(0, 0)
    apGatsudoflg = xShimebiData(1, 0)
    
    'M_在庫ｺﾝﾄﾛｰﾙより単価計算区分・締年月を取得
    xSql = "select 単価計算区分, 締年月 from M_在庫ｺﾝﾄﾛｰﾙ"
    xSql = xSql & " where 企業CD=" & apTenpoTbl(COL_KIGYOCD, apintIdx)
    Select Case cDaoSel2Mem(xSql, xDatatbl())
        Case SQL_NG           'ｴﾗｰ
            GoTo ErrProc
        Case SQL_DATA_NONE

            '在庫ｺﾝﾄﾛｰﾙ登録なし
            apTankaKeisanKbn = 9
            'cab移動しない
            apintCabIdoFlg = 1
            
        Case SQL_SUCCESS
            If xDatatbl(1, 0) = "" Then
                '締年月が空の場合
                Call csGetGetudo(Format(Now, "yyyy/mm/dd"), apShimebi, apGatsudoflg, xTempGatsudo)
                apNengetu = Format(DateAdd("m", -1, xTempGatsudo), "yyyy/mm")
            Else
                apNengetu = Format(DateAdd("m", 1, xDatatbl(1, 0)), "yyyy/mm")
            End If
            '単価計算区分
            apTankaKeisanKbn = xDatatbl(0, 0)
    
    
            '翌締日を取得
            Call csGetGetudoDate(apNengetu, apShimebi, apGatsudoflg, apstrDateFrm, apstrYokuShimebi)
            
            '翌翌締日を取得
            Call csGetGetudoDate(DateAdd("m", 1, apNengetu), apShimebi, apGatsudoflg, xTemp, apstrYokuYokuShimebi)

    End Select

afGetZaikoCon = True

Exit Function

'===== 異常処理 =====
ErrProc:

    If dbErrDescription = "" Then
        dbErrDescription = Err.Description
    End If
    Call csPutLog("afGetZaikoCon", dbErrDescription, "Err_gap690")
End Function


Private Function afMakeSiireDenpyo() As Boolean
'************************************************************************
'*  関数名　　: afMakeSiireDenpyo()
'*  機能概要　: 仕入伝票を起票
'*  引数　　　: なし
'*  戻り値　　: true 成功  false 失敗
'*  備考　　　:
'*  更新履歴　: 2007/11/26 新規作成  by 大庭
'*            : Rev 19.6.11  No.18_055  宅配システム軽減税率対応(s-888) by 力久
'*            : Rev 19.10.15 仕入数量×単価≠金額の場合、出金入力画面での入力金額を優先するよう修正 by 末永
'************************************************************************
Dim xSql As String
Dim xIdx As Long
Dim xTemp() As String
Dim xSaisyuDenpNo As Long
Dim xMeisaiCnt As Integer
Dim xWNengappi As String
Dim xWShiiresakiCd As String
Dim xWKamokuCd As String
Dim xZeiKei As Long
Dim xKinKei As Long

afMakeSiireDenpyo = False

On Error GoTo ErrProc

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afMakeSiireDenpyo", "仕入・経費データ 集計", "gap690", CInt(agLogFlg))


    '★WP_出金明細F 対象データ抽出-------------------------------------------------
    xSql = "select WP_出金明細F.年月日,"
    xSql = xSql & "WP_出金明細F.科目CD,"
    xSql = xSql & "WP_出金明細F.食材CD,"
    xSql = xSql & "WP_出金明細F.単価,"
    xSql = xSql & "sum(WP_出金明細F.金額),"
    xSql = xSql & "sum(WP_出金明細F.消費税),"
    xSql = xSql & "sum(WP_出金明細F.数量),"
    xSql = xSql & "case when VM_企業店舗食材.新取扱開始日<=WP_出金明細F.年月日"
    xSql = xSql & "  then VM_企業店舗食材.新仕入先CD"
    xSql = xSql & "  else VM_企業店舗食材.仕入先CD end as ord仕入先,"
    xSql = xSql & "case when VM_企業店舗食材.新取扱開始日<=WP_出金明細F.年月日"
    xSql = xSql & "  then VM_企業店舗食材.新業者食材CD"
    xSql = xSql & "  else VM_企業店舗食材.業者食材CD end,  "
    xSql = xSql & "WP_出金明細F.消費税率区分, "
    xSql = xSql & "M_企業仕入先.締日, "
    xSql = xSql & "M_企業仕入先.消費税計算方法切替月度, "
    xSql = xSql & "M_企業仕入先.消費税計算方法区分 "
    xSql = xSql & "from WP_出金明細F WITH(NOLOCK) "
    xSql = xSql & "inner Join VM_企業店舗食材 WITH(NOLOCK) "
    xSql = xSql & "  on  WP_出金明細F.企業CD=VM_企業店舗食材.企業CD"
    xSql = xSql & "  and WP_出金明細F.店舗CD=VM_企業店舗食材.店舗CD"
    xSql = xSql & "  and WP_出金明細F.食材CD=VM_企業店舗食材.企業食材CD "
    xSql = xSql & "INNER JOIN M_企業仕入先 WITH(NOLOCK) "
    xSql = xSql & "   ON M_企業仕入先.企業CD = WP_出金明細F.企業CD"
    xSql = xSql & "  AND M_企業仕入先.仕入先CD = CASE WHEN VM_企業店舗食材.新取扱開始日<=WP_出金明細F.年月日"
    xSql = xSql & "                                   THEN VM_企業店舗食材.新仕入先CD"
    xSql = xSql & "                                   ELSE VM_企業店舗食材.仕入先CD "
    xSql = xSql & "                              END "
    xSql = xSql & "where WP_出金明細F.経費区分=0 "
    xSql = xSql & "group by"
    xSql = xSql & "  WP_出金明細F.年月日,"
    xSql = xSql & "  WP_出金明細F.科目CD,"
    xSql = xSql & "  WP_出金明細F.食材CD,"
    xSql = xSql & "  WP_出金明細F.単価,"
    xSql = xSql & "  case when VM_企業店舗食材.新取扱開始日<=WP_出金明細F.年月日"
    xSql = xSql & "    then VM_企業店舗食材.新仕入先CD"
    xSql = xSql & "    else VM_企業店舗食材.仕入先CD end,"
    xSql = xSql & "  case when VM_企業店舗食材.新取扱開始日<=WP_出金明細F.年月日"
    xSql = xSql & "    then VM_企業店舗食材.新業者食材CD"
    xSql = xSql & "    else VM_企業店舗食材.業者食材CD end,  "
    xSql = xSql & "  WP_出金明細F.消費税率区分, "
    xSql = xSql & "  M_企業仕入先.締日, "
    xSql = xSql & "  M_企業仕入先.消費税計算方法切替月度, "
    xSql = xSql & "  M_企業仕入先.消費税計算方法区分 "
    xSql = xSql & "order by"
    xSql = xSql & "  WP_出金明細F.年月日,"
    xSql = xSql & "  ord仕入先,"
    xSql = xSql & "  WP_出金明細F.科目CD"
    
    Select Case cDaoSel2Mem(xSql, apShiireDataTbl())
        Case SQL_DATA_NONE    'ﾃﾞｰﾀ無し
            afMakeSiireDenpyo = True
            Exit Function
        Case SQL_NG           'ｴﾗｰ
            GoTo ErrProc
    End Select
    
    
    '★最終伝票番号の取得-------------------------------------------------
    xSql = "select 仕入最終伝票番号 from M_企業"
    xSql = xSql & " where 企業CD=" & apTenpoTbl(COL_KIGYOCD, apintIdx)
    
    Select Case cDaoSel2Mem(xSql, xTemp())
        Case SQL_DATA_NONE    'ﾃﾞｰﾀ無し
            dbErrDescription = "M_企業ﾃﾞｰﾀ無し"
            GoTo ErrProc
        Case SQL_NG           'ｴﾗｰ
            GoTo ErrProc
    End Select
    xSaisyuDenpNo = xTemp(0, 0)
        
    xWNengappi = apShiireDataTbl(COL_NENGAPPI, 0)
    xWShiiresakiCd = apShiireDataTbl(COL_SIIRESAKICD, 0)
    xWKamokuCd = apShiireDataTbl(COL_KAMOKUCD, 0)
    
    '伝票・在庫ﾏｲﾅｽ処理
    If afShiireZaikoMinus(xWShiiresakiCd, xWNengappi) = False Then Exit Function
    
    '☆W_消費税計算_伝票単位MF　登録前ワーク削除処理
    xSql = ""
    xSql = xSql & " DELETE FROM [W_消費税計算_伝票単位MF]"
    xSql = xSql & " WHERE [W_消費税計算_伝票単位MF].[作成日時] = '" & apstrCreateDatetime & "' "
    xSql = xSql & "   AND [W_消費税計算_伝票単位MF].[AspitID] ='" & apstrAspitID & "' "
                
    'SQL実行
    adoConn.Execute xSql
    
    
    '☆W_消費税計算_伝票単位HF　登録前ワーク削除処理
    xSql = ""
    xSql = xSql & " DELETE FROM [W_消費税計算_伝票単位HF]"
    xSql = xSql & " WHERE [W_消費税計算_伝票単位HF].[作成日時] = '" & apstrCreateDatetime & "' "
    xSql = xSql & "   AND [W_消費税計算_伝票単位HF].[AspitID] ='" & apstrAspitID & "' "
                
    'SQL実行
    adoConn.Execute xSql
    
    '★データ行数分ﾙｰﾌﾟして仕入伝票起票------------------------------------
    
    Dim xProcedureFlag As Boolean '登録がなかった場合、プロシージャ実行しない.
    xProcedureFlag = False
    Do While xIdx <= UBound(apShiireDataTbl, 2)
       
        '☆最終伝票番号の更新
        xSaisyuDenpNo = xSaisyuDenpNo + 1   '最終伝票番号+1
        
        xSql = "update M_企業 set 仕入最終伝票番号=" & xSaisyuDenpNo
        xSql = xSql & " where 企業CD=" & apTenpoTbl(COL_KIGYOCD, apintIdx)
        
        'SQL実行
        adoConn.Execute xSql
        
        '初期化処理
        xMeisaiCnt = 1
        xKinKei = 0
        xZeiKei = 0
           
        '☆明細は最大６行
        Do While xMeisaiCnt <= 6
            
            If xIdx > UBound(apShiireDataTbl, 2) Then
                Exit Do
            End If
            
            '☆年月日、仕入先CDが変わったら別伝票
            If xWShiiresakiCd <> apShiireDataTbl(COL_SIIRESAKICD, xIdx) Or _
               xWNengappi <> apShiireDataTbl(COL_NENGAPPI, xIdx) Then
                
               xWShiiresakiCd = apShiireDataTbl(COL_SIIRESAKICD, xIdx)
               xWNengappi = apShiireDataTbl(COL_NENGAPPI, xIdx)
                
                '伝票・在庫ﾏｲﾅｽ処理
                If apTankaKeisanKbn <> 9 Then   'M_在庫ｺﾝﾄﾛｰﾙ無し→在庫処理無し
                    If afShiireZaikoMinus(xWShiiresakiCd, xWNengappi) = False Then
                        Exit Function
                    End If
                End If
                
                Exit Do
            End If
            
            '☆科目CDが変わったら別伝票
            If xWKamokuCd <> apShiireDataTbl(COL_KAMOKUCD, xIdx) Then
                xWKamokuCd = apShiireDataTbl(COL_KAMOKUCD, xIdx)
                Exit Do
            End If
            
            '☆G_在庫F 登録・更新
            If apTankaKeisanKbn <> 9 Then   'M_在庫ｺﾝﾄﾛｰﾙ無し→在庫処理無し
                If afShiireZaikoUpd(xIdx) = False Then Exit Function
            End If
            
            '--在庫処理対象期間外→伝票起票無し
            apintShiireFlg = 0
            If apintShiireFlg = 0 Then
                
                '☆W_消費税計算_伝票単位MF　insert
                xSql = ""
                xSql = xSql & " INSERT INTO [W_消費税計算_伝票単位MF] ( "
                xSql = xSql & "   作成日時 "
                xSql = xSql & "   , [AspitID] "
                xSql = xSql & "   , [IN_伝票種類区分] "
                xSql = xSql & "   , [IN_企業CD] "
                xSql = xSql & "   , [IN_企業伝票番号] "
                xSql = xSql & "   , [IN_行番号] "
                xSql = xSql & "   , [IN_企業食材CD] "
                xSql = xSql & "   , [IN_業者食材CD] "
                xSql = xSql & "   , [IN_仕入数量] "
                xSql = xSql & "   , [IN_店舗単価] "
                xSql = xSql & "   , [IN_単価] "
                xSql = xSql & "   , [IN_消費税区分] "
                xSql = xSql & "   , [IN_消費税率区分] "
                xSql = xSql & " ) "
                xSql = xSql & " VALUES ( "
                xSql = xSql & "   '" & apstrCreateDatetime & "' "
                xSql = xSql & "   , '" & apstrAspitID & "' "
                xSql = xSql & "   , 3 "                                                     'IN_伝票種類区分(3：仕入伝票)
                xSql = xSql & "   , " & apTenpoTbl(COL_KIGYOCD, apintIdx) & " "             'IN_企業CD
                xSql = xSql & "   , " & xSaisyuDenpNo & " "                                 'IN_企業伝票番号
                xSql = xSql & "   , " & xMeisaiCnt & " "                                    'IN_行番号
                xSql = xSql & "   , '" & apShiireDataTbl(COL_SYOKUZAICD, xIdx) & "' "       'IN_企業食材CD
                xSql = xSql & "   , '" & apShiireDataTbl(COL_GYOSYASYOKUZAICD, xIdx) & "' " 'IN_業者食材CD
                If Round2(apShiireDataTbl(COL_SU, xIdx) * apShiireDataTbl(COL_TANKA, xIdx), 0) = apShiireDataTbl(COL_KINGAKU, xIdx) Then
                    '仕入数量×単価＝金額の場合はそのまま計算
                    xSql = xSql & "   , " & apShiireDataTbl(COL_SU, xIdx) & " "                 'IN_仕入数量
                    xSql = xSql & "   , " & apShiireDataTbl(COL_TANKA, xIdx) & " "              'IN_店舗単価
                    xSql = xSql & "   , " & apShiireDataTbl(COL_TANKA, xIdx) & " "              'IN_単価
                Else
                    '仕入数量×単価≠金額の場合は数量:1、金額を単価とする（宅配システムでの手入力値優先）
                    xSql = xSql & "   , 1 "                                                     'IN_仕入数量
                    xSql = xSql & "   , " & apShiireDataTbl(COL_KINGAKU, xIdx) & " "            'IN_店舗単価
                    xSql = xSql & "   , " & apShiireDataTbl(COL_KINGAKU, xIdx) & " "            'IN_単価
                End If

                xSql = xSql & "   , 0 "                                                     'IN_消費税区分(0:外税固定)
                xSql = xSql & "   , " & apShiireDataTbl(COL_ZEI_KUBUN, xIdx) & " "          'IN_消費税率区分
                xSql = xSql & " ) "
               
                'SQL実行
                adoConn.Execute xSql
                            
                '☆金額・消費税を集計
                xKinKei = xKinKei + CLng(apShiireDataTbl(COL_KINGAKU, xIdx))
                xZeiKei = xZeiKei + CLng(apShiireDataTbl(COL_ZEI, xIdx))
            
                '明細行数+1
                xMeisaiCnt = xMeisaiCnt + 1
                
            End If
            
            xIdx = xIdx + 1
            
        Loop
        
        '1明細でもできていたらHF作成
        If xMeisaiCnt <> 1 Then
        
            '☆W_消費税計算_伝票単位HF　insert
            xSql = ""
            xSql = xSql & " INSERT INTO [W_消費税計算_伝票単位HF] ( "
            xSql = xSql & "   作成日時 "
            xSql = xSql & "   , [AspitID] "
            xSql = xSql & "   , [IN_伝票種類区分] "
            xSql = xSql & "   , [IN_企業CD] "
            xSql = xSql & "   , [IN_企業伝票番号] "
            xSql = xSql & "   , [IN_店舗CD] "
            xSql = xSql & "   , [IN_仕入先CD] "
            xSql = xSql & "   , [IN_仕入先営業所CD] "
            xSql = xSql & "   , [IN_科目CD] "
            xSql = xSql & "   , [IN_基準日] "
            xSql = xSql & "   , [IN_伝票区分] "
            xSql = xSql & "   , [IN_返品元年月] "
            xSql = xSql & "   , [IN_旧税率フラグ] "
            xSql = xSql & "   , [IN_M企業仕入先_締日] "
            xSql = xSql & "   , [IN_M企業仕入先_消費税端数桁数] "
            xSql = xSql & "   , [IN_M企業仕入先_消費税端数処理区分] "
            xSql = xSql & "   , [IN_M企業仕入先_合計端数桁数] "
            xSql = xSql & "   , [IN_M企業仕入先_合計端数処理区分] "
            xSql = xSql & "   , [IN_M企業仕入先_消費税計算方法切替月度] "
            xSql = xSql & "   , [IN_M企業仕入先_消費税計算方法区分] "
            xSql = xSql & " ) VALUES "
            xSql = xSql & " ( "
            xSql = xSql & "   '" & apstrCreateDatetime & "' "
            xSql = xSql & "   , '" & apstrAspitID & "' "
            xSql = xSql & "   , 3 "                                                                             'IN_伝票種類区分(3：仕入伝票)
            xSql = xSql & "   , " & apTenpoTbl(COL_KIGYOCD, apintIdx) & " "                                     'IN_企業CD
            xSql = xSql & "   , " & xSaisyuDenpNo & " "                                                         'IN_企業伝票番号
            xSql = xSql & "   , " & apTenpoTbl(COL_TENPOCD, apintIdx) & " "                                     'IN_店舗CD
            xSql = xSql & "   , " & apShiireDataTbl(COL_SIIRESAKICD, xIdx - 1) & " "                            'IN_仕入先CD
            xSql = xSql & "   , 0 "                                                                             'IN_仕入先営業所CD
            xSql = xSql & "   , " & apShiireDataTbl(COL_KAMOKUCD, xIdx - 1) & " "                               'IN_科目CD
            xSql = xSql & "   , '" & apShiireDataTbl(COL_NENGAPPI, xIdx - 1) & "' "                             'IN_基準日
            xSql = xSql & "   , 0 "                                                                             'IN_伝票区分
            xSql = xSql & "   , '' "                                                                            'IN_返品元年月
            xSql = xSql & "   , 0 "                                                                             'IN_旧税率フラグ
            xSql = xSql & "   , " & apShiireDataTbl(COL_SHIME_DAY, xIdx - 1) & " "                              'IN_M企業仕入先_締日
            xSql = xSql & "   , 1 "                                                                             'IN_M企業仕入先_消費税端数桁数(1:1円)
            xSql = xSql & "   , 1 "                                                                             'IN_M企業仕入先_消費税端数処理区分(1:四捨五入)
            xSql = xSql & "   , 1 "                                                                             'IN_M企業仕入先_合計端数桁数(1:1円)
            xSql = xSql & "   , 1 "                                                                             'IN_M企業仕入先_合計端数処理区分(1:四捨五入)
            xSql = xSql & "   , '" & apShiireDataTbl(COL_ZEI_CALCULATE_METHOD_CHANGE_GATSUDO, xIdx - 1) & "' "  'IN_M企業仕入先_消費税計算方法切替月度
            xSql = xSql & "   , " & apShiireDataTbl(COL_ZEI_CALCULATE_METHOD_KUBUN, xIdx - 1) & " "             'IN_M企業仕入先_消費税計算方法区分
            xSql = xSql & " ) "
            
           
            'SQL実行
            adoConn.Execute xSql
            
            xProcedureFlag = True '登録があったので、プロシージャ実行する.
        
        Else
            
            '結局伝票を作らなかった場合→最終伝票番号-1
            xSql = "update M_企業 set 仕入最終伝票番号=" & xSaisyuDenpNo - 1
            xSql = xSql & " where 企業CD=" & apTenpoTbl(COL_KIGYOCD, apintIdx)
            
            'SQL実行
            adoConn.Execute xSql
            
        End If
        
    Loop
    
    If xProcedureFlag Then
    
        'プロシージャ呼び出し
        If Not afExeProcedureCalculateTax_Denpyo() Then
            GoTo ErrProc
        End If
        
        '[S_仕入伝票HF]登録
        If Not afInsertShiireDenpyoHF() Then
            GoTo ErrProc
        End If
        
        '[S_仕入伝票ｻﾌﾞHF]
        If Not afInsertShiireDenpyoSubHF() Then
            GoTo ErrProc
        End If
        
        '[S_仕入伝票MF]登録
        If Not afInsertShiireDenpyoMF() Then
            GoTo ErrProc
        End If
        
    End If
    
afMakeSiireDenpyo = True
    
Exit Function

'===== 異常処理 =====
ErrProc:
    'ﾛｰﾙﾊﾞｯｸ
    adoConn.RollbackTrans
    
    If dbErrDescription = "" Then
        dbErrDescription = Err.Description
    End If
    Call csPutLog("afMakeSiireDenpyo", dbErrDescription & xSql, "Err_gap690")
End Function

Private Function afExeProcedureCalculateTax_Denpyo() As Boolean
'************************************************************************
'*  関数名　　: afExeProcedureCalculateTax_Denpyo()
'*  機能概要　: [PW_消費税計算_伝票単位]実行処理
'*  引数　　　: なし
'*  戻り値　　: true 成功  false 失敗
'*  備考　　　:
'*  更新履歴　: Rev 19.6.11  No.18_055  宅配システム軽減税率対応(s-888) by 力久
'************************************************************************
    afExeProcedureCalculateTax_Denpyo = False
    
    Call csPutLog("afExeProcedureCalculateTax_Denpyo", "PW_消費税計算_伝票単位", "gap690", CInt(agLogFlg))
    
    Dim xError As Integer
    With adoCmd
        'ｺﾈｸﾄ
        .ActiveConnection = adoConn
        'ｺﾏﾝﾄﾞﾀｲﾌﾟをｽﾄｱﾄﾞに設定
        .CommandType = adCmdStoredProc
        'ｽﾄｱﾄﾞ名設定
        .CommandText = "PW_消費税計算_伝票単位"
        .CommandTimeout = 300
        'ﾊﾟﾗﾒｰﾀ設定
        .Parameters.Append .CreateParameter("R_value", 3, 4)                          '実行結果
        .Parameters.Append .CreateParameter("varCreateDateTime", 200, 1, 26, apstrCreateDatetime)
        .Parameters.Append .CreateParameter("varAspitId", 200, 1, 60, apstrAspitID)
        
        '実行
        .Execute
        
        'ｴﾗｰｺｰﾄﾞｾｯﾄ
        If .Parameters("R_Value").Value = "" Then
            xError = 99
        Else
            xError = .Parameters("R_Value").Value
        End If
        If xError <> 0 Then
            '2003    --デッドロック
            '2002    --タイムアウト
            '2001    --その他エラー
            Call csPutLog("afExeProcedureCalculateTax_Denpyo", "エラーコード：[" & CStr(xError) & "] " & dbErrDescription, "Err_gap690")
            Set adoCmd = Nothing
            Exit Function
        End If
        
    End With
    adoCmd.Parameters.Delete ("R_value")
    adoCmd.Parameters.Delete ("varCreateDateTime")
    adoCmd.Parameters.Delete ("varAspitId")

    afExeProcedureCalculateTax_Denpyo = True
End Function

Private Function afInsertShiireDenpyoHF() As Boolean
'************************************************************************
'*  関数名　　: afInsertShiireDenpyoHF()
'*  機能概要　: [S_仕入伝票HF]登録処理
'*  引数　　　: なし
'*  戻り値　　: true 成功  false 失敗
'*  備考　　　:
'*  更新履歴　: Rev 19.6.11  No.18_055  宅配システム軽減税率対応(s-888) by 力久
'************************************************************************
Dim xSql As String

    afInsertShiireDenpyoHF = False

    xSql = xSql & " INSERT INTO [S_仕入伝票HF] ( "
    xSql = xSql & "   企業CD "
    xSql = xSql & "   , [企業伝票番号] "
    xSql = xSql & "   , [元企業伝票番号] "
    xSql = xSql & "   , [仕入先伝票番号] "
    xSql = xSql & "   , [店舗CD] "
    xSql = xSql & "   , [部門CD] "
    xSql = xSql & "   , [仕入先CD] "
    xSql = xSql & "   , [仕入先営業所CD] "
    xSql = xSql & "   , [科目CD] "
    xSql = xSql & "   , [発注日] "
    xSql = xSql & "   , [仕入日] "
    xSql = xSql & "   , [精算仕入日] "
    xSql = xSql & "   , [検品区分] "
    xSql = xSql & "   , [伝票区分] "
    xSql = xSql & "   , [支払区分] "
    xSql = xSql & "   , [店舗伝票合計金額] "
    xSql = xSql & "   , [店舗伝票外税対象金額] "
    xSql = xSql & "   , [店舗伝票外税消費税金額] "
    xSql = xSql & "   , [伝票合計金額] "
    xSql = xSql & "   , [伝票外税対象金額] "
    xSql = xSql & "   , [伝票外税消費税金額] "
    xSql = xSql & "   , [検品日時] "
    xSql = xSql & "   , [更新ﾌﾗｸﾞ] "
    xSql = xSql & "   , [伝票発行区分] "
    xSql = xSql & "   , [備考] "
    xSql = xSql & "   , [摘要設定] "
    xSql = xSql & "   , [ﾕｰｻﾞID] "
    xSql = xSql & "   , [更新日付] "
    xSql = xSql & "   , [返品元年月] "
    xSql = xSql & "   , [旧税率ﾌﾗｸﾞ] "
    xSql = xSql & "   , [店舗伝票外税対象金額_標準税率対象] "
    xSql = xSql & "   , [店舗伝票外税対象金額_軽減税率対象] "
    xSql = xSql & "   , [店舗伝票外税消費税金額_標準税率対象] "
    xSql = xSql & "   , [店舗伝票外税消費税金額_軽減税率対象] "
    xSql = xSql & "   , [伝票外税対象金額_標準税率対象] "
    xSql = xSql & "   , [伝票外税対象金額_軽減税率対象] "
    xSql = xSql & "   , [伝票外税消費税金額_標準税率対象] "
    xSql = xSql & "   , [伝票外税消費税金額_軽減税率対象] "
    xSql = xSql & " ) "
    xSql = xSql & " SELECT "
    xSql = xSql & " W_消費税計算_伝票単位HF.IN_企業CD "
    xSql = xSql & " , W_消費税計算_伝票単位HF.IN_企業伝票番号 "
    xSql = xSql & " , 0 AS 元企業伝票番号 "
    xSql = xSql & " , 0 AS 仕入先伝票番号 "
    xSql = xSql & " , W_消費税計算_伝票単位HF.IN_店舗CD "
    xSql = xSql & " , 0 AS 部門CD "
    xSql = xSql & " , W_消費税計算_伝票単位HF.IN_仕入先CD "
    xSql = xSql & " , W_消費税計算_伝票単位HF.IN_仕入先営業所CD "
    xSql = xSql & " , W_消費税計算_伝票単位HF.IN_科目CD "
    xSql = xSql & " , '' AS 発注日 "
    xSql = xSql & " , W_消費税計算_伝票単位HF.IN_基準日 "
    xSql = xSql & " , W_消費税計算_伝票単位HF.IN_基準日 "
    xSql = xSql & " , 0 AS 検品区分 "
    xSql = xSql & " , W_消費税計算_伝票単位HF.IN_伝票区分 "
    xSql = xSql & " , 1 AS 支払区分 "
    xSql = xSql & " , W_消費税計算_伝票単位HF.OUT_店舗伝票合計金額 "
    xSql = xSql & " , W_消費税計算_伝票単位HF.OUT_店舗伝票外税対象金額 "
    xSql = xSql & " , W_消費税計算_伝票単位HF.OUT_店舗伝票外税消費税金額 "
    xSql = xSql & " , W_消費税計算_伝票単位HF.OUT_伝票合計金額 "
    xSql = xSql & " , W_消費税計算_伝票単位HF.OUT_伝票外税対象金額 "
    xSql = xSql & " , W_消費税計算_伝票単位HF.OUT_伝票外税消費税金額 "
    xSql = xSql & " , REPLACE(CONVERT(VARCHAR, GETDATE(), 120), '-', '/') AS 検品日時 "
    xSql = xSql & " , 9 AS 更新ﾌﾗｸﾞ "
    xSql = xSql & " , 1 AS 伝票発行区分 "
    xSql = xSql & " , '' AS 備考 "
    xSql = xSql & " , 0 AS 摘要設定 "
    xSql = xSql & " , 'GAP690' AS ﾕｰｻﾞID "
    xSql = xSql & " , REPLACE(CONVERT(VARCHAR, GETDATE(), 120), '-', '/') AS 更新日付 "
    xSql = xSql & " , W_消費税計算_伝票単位HF.IN_返品元年月 "
    xSql = xSql & " , W_消費税計算_伝票単位HF.OUT_旧税率フラグ "
    xSql = xSql & " , W_消費税計算_伝票単位HF.OUT_店舗伝票外税対象金額_標準税率対象 "
    xSql = xSql & " , W_消費税計算_伝票単位HF.OUT_店舗伝票外税対象金額_軽減税率対象 "
    xSql = xSql & " , W_消費税計算_伝票単位HF.OUT_店舗伝票外税消費税金額_標準税率対象 "
    xSql = xSql & " , W_消費税計算_伝票単位HF.OUT_店舗伝票外税消費税金額_軽減税率対象 "
    xSql = xSql & " , W_消費税計算_伝票単位HF.OUT_伝票外税対象金額_標準税率対象 "
    xSql = xSql & " , W_消費税計算_伝票単位HF.OUT_伝票外税対象金額_軽減税率対象 "
    xSql = xSql & " , W_消費税計算_伝票単位HF.OUT_伝票外税消費税金額_標準税率対象 "
    xSql = xSql & " , W_消費税計算_伝票単位HF.OUT_伝票外税消費税金額_軽減税率対象 "
    xSql = xSql & " FROM W_消費税計算_伝票単位HF WITH(NOLOCK) "
    xSql = xSql & "WHERE W_消費税計算_伝票単位HF.作成日時 = '" & apstrCreateDatetime & "' "
    xSql = xSql & "  AND W_消費税計算_伝票単位HF.AspitID ='" & apstrAspitID & "' "

    'SQL実行
    adoConn.Execute xSql

    afInsertShiireDenpyoHF = True
End Function

Private Function afInsertShiireDenpyoSubHF() As Boolean
'************************************************************************
'*  関数名　　: afInsertShiireDenpyoSubHF()
'*  機能概要　: [S_仕入伝票ｻﾌﾞHF]登録処理
'*  引数　　　: なし
'*  戻り値　　: true 成功  false 失敗
'*  備考　　　:
'*  更新履歴　: Rev 19.6.11  No.18_055  宅配システム軽減税率対応(s-888) by 力久
'************************************************************************
Dim xSql As String

    afInsertShiireDenpyoSubHF = False
    
    xSql = xSql & " INSERT INTO [S_仕入伝票ｻﾌﾞHF] ( "
    xSql = xSql & "   企業CD "
    xSql = xSql & "   , [企業伝票番号] "
    xSql = xSql & "   , [配送ﾊﾟﾀｰﾝCD] "
    xSql = xSql & "   , [消費税率] "
    xSql = xSql & "   , [伝票内税消費税金額] "
    xSql = xSql & "   , [店舗伝票内税消費税金額] "
    xSql = xSql & "   , [ﾕｰｻﾞID] "
    xSql = xSql & "   , [更新日付] "
    xSql = xSql & "   , [消費税率_軽減] "
    xSql = xSql & "   , [店舗伝票内税対象金額] "
    xSql = xSql & "   , [店舗伝票内税対象金額_標準税率対象] "
    xSql = xSql & "   , [店舗伝票内税対象金額_軽減税率対象] "
    xSql = xSql & "   , [店舗伝票内税消費税金額_標準税率対象] "
    xSql = xSql & "   , [店舗伝票内税消費税金額_軽減税率対象] "
    xSql = xSql & "   , [伝票内税対象金額] "
    xSql = xSql & "   , [伝票内税対象金額_標準税率対象] "
    xSql = xSql & "   , [伝票内税対象金額_軽減税率対象] "
    xSql = xSql & "   , [伝票内税消費税金額_標準税率対象] "
    xSql = xSql & "   , [伝票内税消費税金額_軽減税率対象] "
    xSql = xSql & "   , [伝票非課税対象金額] "
    xSql = xSql & "   , [店舗伝票非課税対象金額] "
    xSql = xSql & " ) "
    xSql = xSql & " SELECT "
    xSql = xSql & " W_消費税計算_伝票単位HF.IN_企業CD "
    xSql = xSql & " , W_消費税計算_伝票単位HF.IN_企業伝票番号 "
    xSql = xSql & " , 0 AS 配送ﾊﾟﾀｰﾝCD "
    xSql = xSql & " , W_消費税計算_伝票単位HF.OUT_消費税率 "
    xSql = xSql & " , W_消費税計算_伝票単位HF.OUT_伝票内税消費税金額 "
    xSql = xSql & " , W_消費税計算_伝票単位HF.OUT_店舗伝票内税対象金額 "
    xSql = xSql & " , 'GAP690' AS ﾕｰｻﾞID "
    xSql = xSql & " , REPLACE(CONVERT(VARCHAR, GETDATE(), 120), '-', '/') AS 更新日付 "
    xSql = xSql & " , W_消費税計算_伝票単位HF.OUT_消費税率_軽減 "
    xSql = xSql & " , W_消費税計算_伝票単位HF.OUT_店舗伝票内税対象金額 "
    xSql = xSql & " , W_消費税計算_伝票単位HF.OUT_店舗伝票内税対象金額_標準税率対象 "
    xSql = xSql & " , W_消費税計算_伝票単位HF.OUT_店舗伝票内税対象金額_軽減税率対象 "
    xSql = xSql & " , W_消費税計算_伝票単位HF.OUT_店舗伝票内税消費税金額_標準税率対象 "
    xSql = xSql & " , W_消費税計算_伝票単位HF.OUT_店舗伝票内税消費税金額_軽減税率対象 "
    xSql = xSql & " , W_消費税計算_伝票単位HF.OUT_伝票内税対象金額 "
    xSql = xSql & " , W_消費税計算_伝票単位HF.OUT_伝票内税対象金額_標準税率対象 "
    xSql = xSql & " , W_消費税計算_伝票単位HF.OUT_伝票内税対象金額_軽減税率対象 "
    xSql = xSql & " , W_消費税計算_伝票単位HF.OUT_伝票内税消費税金額_標準税率対象 "
    xSql = xSql & " , W_消費税計算_伝票単位HF.OUT_伝票内税消費税金額_軽減税率対象 "
    xSql = xSql & " , W_消費税計算_伝票単位HF.OUT_伝票非課税対象金額 "
    xSql = xSql & " , W_消費税計算_伝票単位HF.OUT_店舗伝票非課税対象金額 "
    xSql = xSql & " FROM W_消費税計算_伝票単位HF WITH(NOLOCK) "
    xSql = xSql & "WHERE W_消費税計算_伝票単位HF.作成日時 = '" & apstrCreateDatetime & "' "
    xSql = xSql & "  AND W_消費税計算_伝票単位HF.AspitID ='" & apstrAspitID & "' "


    'SQL実行
    adoConn.Execute xSql

    afInsertShiireDenpyoSubHF = True
End Function

Private Function afInsertShiireDenpyoMF() As Boolean
'************************************************************************
'*  関数名　　: afInsertShiireDenpyoMF()
'*  機能概要　: [S_仕入伝票MF]登録処理
'*  引数　　　: なし
'*  戻り値　　: true 成功  false 失敗
'*  備考　　　:
'*  更新履歴　: Rev 19.6.11  No.18_055  宅配システム軽減税率対応(s-888) by 力久
'************************************************************************
Dim xSql As String

    afInsertShiireDenpyoMF = False

    xSql = xSql & " INSERT "
    xSql = xSql & " INTO [dbo].[S_仕入伝票MF] ( "
    xSql = xSql & "   企業CD "
    xSql = xSql & "   , [企業伝票番号] "
    xSql = xSql & "   , [行番号] "
    xSql = xSql & "   , [企業食材CD] "
    xSql = xSql & "   , [業者食材CD] "
    xSql = xSql & "   , [発注数量] "
    xSql = xSql & "   , [出荷数量] "
    xSql = xSql & "   , [仕入数量] "
    xSql = xSql & "   , [店舗仕入単価] "
    xSql = xSql & "   , [店舗仕入金額] "
    xSql = xSql & "   , [仕入単価] "
    xSql = xSql & "   , [仕入金額] "
    xSql = xSql & "   , [摘要CD] "
    xSql = xSql & "   , [摘要文言] "
    xSql = xSql & "   , [ﾕｰｻﾞID] "
    xSql = xSql & "   , [更新日付] "
    xSql = xSql & "   , [消費税区分] "
    xSql = xSql & "   , [消費税率区分] "
    xSql = xSql & "   , [税抜単価] "
    xSql = xSql & "   , [店舗税抜単価] "
    xSql = xSql & "   , [単価消費税] "
    xSql = xSql & "   , [店舗単価消費税] "
    xSql = xSql & " ) "
    xSql = xSql & " SELECT "
    xSql = xSql & " W_消費税計算_伝票単位MF.IN_企業CD "
    xSql = xSql & " , W_消費税計算_伝票単位MF.IN_企業伝票番号 "
    xSql = xSql & " , W_消費税計算_伝票単位MF.IN_行番号 "
    xSql = xSql & " , W_消費税計算_伝票単位MF.IN_企業食材CD "
    xSql = xSql & " , W_消費税計算_伝票単位MF.IN_業者食材CD "
    xSql = xSql & " , 0 AS 発注数量 "
    xSql = xSql & " , 0 AS 出荷数量 "
    xSql = xSql & " , W_消費税計算_伝票単位MF.IN_仕入数量 "
    xSql = xSql & " , W_消費税計算_伝票単位MF.IN_店舗単価 "
    xSql = xSql & " , W_消費税計算_伝票単位MF.OUT_店舗仕入金額 "
    xSql = xSql & " , W_消費税計算_伝票単位MF.IN_単価 "
    xSql = xSql & " , W_消費税計算_伝票単位MF.OUT_仕入金額 "
    xSql = xSql & " , 0 AS 摘要CD "
    xSql = xSql & " , '' AS 摘要文言 "
    xSql = xSql & " , 'GAP690' AS ﾕｰｻﾞID "
    xSql = xSql & " , REPLACE(CONVERT(VARCHAR, GETDATE(), 120), '-', '/') AS 更新日付 "
    xSql = xSql & " , W_消費税計算_伝票単位MF.IN_消費税区分 "
    xSql = xSql & " , W_消費税計算_伝票単位MF.IN_消費税率区分 "
    xSql = xSql & " , W_消費税計算_伝票単位MF.OUT_税抜単価 "
    xSql = xSql & " , W_消費税計算_伝票単位MF.OUT_店舗税抜単価 "
    xSql = xSql & " , W_消費税計算_伝票単位MF.OUT_単価消費税 "
    xSql = xSql & " , W_消費税計算_伝票単位MF.OUT_店舗単価消費税 "
    xSql = xSql & " FROM W_消費税計算_伝票単位MF WITH(NOLOCK) "
    xSql = xSql & "WHERE W_消費税計算_伝票単位MF.作成日時 = '" & apstrCreateDatetime & "' "
    xSql = xSql & "  AND W_消費税計算_伝票単位MF.AspitID = '" & apstrAspitID & "' "

    'SQL実行
    adoConn.Execute xSql

    afInsertShiireDenpyoMF = True
End Function

Private Function afShiireZaikoMinus(ByVal vShiiresakiCd As String, vNengappi As String) As Boolean
'************************************************************************
'*  関数名　　: afShiireZaikoMinus()
'*  機能概要　: 伝票・在庫ﾏｲﾅｽ処理
'*  引数　　　: なし
'*  戻り値　　: true 成功  false 失敗
'*  備考　　　:
'*  更新履歴　: 2007/11/26 新規作成  by 大庭
'*            : Rev 17.9.5 【保守対応】(20170810 返品伝票加算調査)返品伝票が加算されてしまうバグを修正 by 藤本
'************************************************************************
Dim xSql As String
Dim xDenpSum() As String
Const XCOL_SHOKUSAICD = 0
Const XCOL_SU = 1
Const XCOL_TENPOKIN = 2
Const XCOL_KIN = 3
Dim xYokuShimebi As String
Dim xZaikoData() As String
Dim xNengappi() As String
Dim xTemp As String

Dim xIdx As Long
Dim xTanaFlg As Integer '(0=棚卸前、1=棚卸済)

afShiireZaikoMinus = False

On Error GoTo ErrProc

    '対象ﾃﾞｰﾀ抽出
    xSql = "select S_仕入伝票MF.企業食材CD,"
    xSql = xSql & "isnull(sum(CASE S_仕入伝票HF.伝票区分 WHEN 1 THEN -1 ELSE 1 END * S_仕入伝票MF.仕入数量),0), "
    xSql = xSql & "isnull(sum(CASE S_仕入伝票HF.伝票区分 WHEN 1 THEN -1 ELSE 1 END * S_仕入伝票MF.店舗仕入金額),0), "
    xSql = xSql & "isnull(sum(CASE S_仕入伝票HF.伝票区分 WHEN 1 THEN -1 ELSE 1 END * S_仕入伝票MF.仕入金額),0)"
    xSql = xSql & "from S_仕入伝票MF "

    xSql = xSql & "left join S_仕入伝票HF"
    xSql = xSql & "  on  S_仕入伝票MF.企業CD=S_仕入伝票HF.企業CD"
    xSql = xSql & "  and S_仕入伝票MF.企業伝票番号=S_仕入伝票HF.企業伝票番号 "
    xSql = xSql & "left join M_企業仕入先"
    xSql = xSql & "  on  M_企業仕入先.企業CD=S_仕入伝票HF.企業CD"
    xSql = xSql & "  and M_企業仕入先.仕入先CD= S_仕入伝票HF.仕入先CD "
    xSql = xSql & "where S_仕入伝票MF.企業CD=" & apTenpoTbl(COL_KIGYOCD, apintIdx)
    xSql = xSql & "  and S_仕入伝票HF.店舗CD=" & apTenpoTbl(COL_TENPOCD, apintIdx)
    xSql = xSql & "  and S_仕入伝票HF.仕入先CD=" & vShiiresakiCd
    xSql = xSql & "  and M_企業仕入先.発注区分=4"
    xSql = xSql & "  and S_仕入伝票HF.精算仕入日='" & vNengappi & "' "
    xSql = xSql & "group by S_仕入伝票MF.企業食材CD"
    
    Select Case cDaoSel2Mem(xSql, xDenpSum())
        Case SQL_NG           'ｴﾗｰ
            GoTo ErrProc
        Case SQL_DATA_NONE
            afShiireZaikoMinus = True
            Exit Function
    End Select
    
    '食材毎に在庫ﾌｧｲﾙをﾏｲﾅｽ更新
    For xIdx = 0 To UBound(xDenpSum, 2)
        
        'G_棚卸Fの最新年月日を取得→棚卸済かどうか判定
        xSql = "select max(年月日) from G_棚卸F "
        xSql = xSql & "where 企業CD=" & apTenpoTbl(COL_KIGYOCD, apintIdx)
        xSql = xSql & "  and 店舗CD=" & apTenpoTbl(COL_TENPOCD, apintIdx)
        xSql = xSql & "  and 部門CD=0"
        xSql = xSql & "  and 企業食材CD='" & xDenpSum(XCOL_SHOKUSAICD, xIdx) & "'"
            
        Select Case cDaoSel2Mem(xSql, xNengappi())
            Case SQL_NG           'ｴﾗｰ
                GoTo ErrProc
            Case SQL_DATA_NONE
                xTanaFlg = 0      '棚卸前
            Case SQL_SUCCESS
                If xNengappi(0, 0) >= vNengappi Then
                    xTanaFlg = 1  '棚卸済
                Else
                    xTanaFlg = 0  '棚卸前
                End If
        End Select
        
        '現在の在庫ﾃﾞｰﾀ抽出
        xSql = "select 年月,"
        xSql = xSql & "企業食材CD,"
        xSql = xSql & "現在庫数,"
        xSql = xSql & "現在庫金額,"
        xSql = xSql & "現移動平均単価,"
        xSql = xSql & "当月仕入入庫数,"
        xSql = xSql & "当月仕入入庫金額,"
        xSql = xSql & "当月本部仕入入庫金額,"
        xSql = xSql & "当月棚卸出庫数,"
        xSql = xSql & "当月棚卸出庫金額,"
        xSql = xSql & "翌月仕入入庫数,"
        xSql = xSql & "翌月仕入入庫金額,"
        xSql = xSql & "翌月本部仕入入庫金額,"
        xSql = xSql & "翌月棚卸出庫数,"
        xSql = xSql & "翌月棚卸出庫金額 "
        xSql = xSql & "from G_在庫F "
        xSql = xSql & "where 企業CD=" & apTenpoTbl(COL_KIGYOCD, apintIdx)
        xSql = xSql & "  and 店舗CD=" & apTenpoTbl(COL_TENPOCD, apintIdx)
        xSql = xSql & "  and 部門CD=0"
        xSql = xSql & "  and 企業食材CD='" & xDenpSum(XCOL_SHOKUSAICD, xIdx) & "'"

        Select Case cDaoSel2Mem(xSql, xZaikoData())
            Case SQL_NG           'ｴﾗｰ
                GoTo ErrProc
            Case SQL_DATA_NONE    'ﾃﾞｰﾀ無し
                xYokuShimebi = apstrYokuShimebi
                
                
                
            Case SQL_SUCCESS      'ﾃﾞｰﾀ有り
            
                '翌締日取得
                Call csGetGetudoDate(xZaikoData(0, 0), apShimebi, apGatsudoflg, xTemp, xYokuShimebi)
           
                '数値をﾏｲﾅｽ
                If xTanaFlg = 0 Then  '棚卸前
                    xZaikoData(2, 0) = CCur(xZaikoData(2, 0)) - CCur(xDenpSum(XCOL_SU, xIdx))       '現在庫数
                    xZaikoData(3, 0) = CCur(xZaikoData(3, 0)) - CCur(xDenpSum(XCOL_TENPOKIN, xIdx)) '現在庫金額
                    If CCur(xZaikoData(2, 0)) = 0 Then '現移動平均単価
                        xZaikoData(4, 0) = 0
                    Else
                        xZaikoData(4, 0) = Round2(CCur(xZaikoData(3, 0)) / CCur(xZaikoData(2, 0)), 0)
                    End If
                End If
                
                If xYokuShimebi >= vNengappi Then
                    '当月
                    xZaikoData(5, 0) = CCur(xZaikoData(5, 0)) - CCur(xDenpSum(XCOL_SU, xIdx))       '当月仕入入庫数
                    xZaikoData(6, 0) = CCur(xZaikoData(6, 0)) - CCur(xDenpSum(XCOL_TENPOKIN, xIdx)) '当月仕入入庫金額
                    xZaikoData(7, 0) = CCur(xZaikoData(7, 0)) - CCur(xDenpSum(XCOL_KIN, xIdx))      '当月本部仕入入庫金額
                    If xTanaFlg = 1 Then   '棚卸済
                        xZaikoData(8, 0) = CCur(xZaikoData(8, 0)) - CCur(xDenpSum(XCOL_SU, xIdx))       '当月棚卸出庫数
                        xZaikoData(9, 0) = CCur(xZaikoData(9, 0)) - CCur(xDenpSum(XCOL_TENPOKIN, xIdx)) '当月棚卸出庫金額
                    End If
                Else
                    '翌月
                    xZaikoData(10, 0) = CCur(xZaikoData(10, 0)) - CCur(xDenpSum(XCOL_SU, xIdx))       '翌月仕入入庫数
                    xZaikoData(11, 0) = CCur(xZaikoData(11, 0)) - CCur(xDenpSum(XCOL_TENPOKIN, xIdx)) '翌月仕入入庫金額
                    xZaikoData(12, 0) = CCur(xZaikoData(12, 0)) - CCur(xDenpSum(XCOL_KIN, xIdx))      '翌月本部仕入入庫金額
                    If xTanaFlg = 1 Then   '棚卸済
                        xZaikoData(13, 0) = CCur(xZaikoData(13, 0)) - CCur(xDenpSum(XCOL_SU, xIdx))       '翌月棚卸出庫数
                        xZaikoData(14, 0) = CCur(xZaikoData(14, 0)) - CCur(xDenpSum(XCOL_TENPOKIN, xIdx)) '翌月棚卸出庫金額
                    End If
                End If
                
                'update
                xSql = "update G_在庫F set "
                If xTanaFlg = 0 Then  '棚卸前
                    xSql = xSql & "現在庫数=" & xZaikoData(2, 0) & ","
                    xSql = xSql & "現在庫金額=" & xZaikoData(3, 0) & ","
                    xSql = xSql & "現移動平均単価=" & xZaikoData(4, 0) & ","
                End If
                If xYokuShimebi >= vNengappi Then
                    '当月
                    xSql = xSql & "当月仕入入庫数=" & xZaikoData(5, 0) & ","
                    xSql = xSql & "当月仕入入庫金額=" & xZaikoData(6, 0) & ","
                    xSql = xSql & "当月本部仕入入庫金額=" & xZaikoData(7, 0) & ","
                    If xTanaFlg = 1 Then   '棚卸済
                        xSql = xSql & "当月棚卸出庫数=" & xZaikoData(8, 0) & ","
                        xSql = xSql & "当月棚卸出庫金額=" & xZaikoData(9, 0) & ","
                    End If
                Else
                    '翌月
                    xSql = xSql & "翌月仕入入庫数=" & xZaikoData(10, 0) & ","
                    xSql = xSql & "翌月仕入入庫金額=" & xZaikoData(11, 0) & ","
                    xSql = xSql & "翌月本部仕入入庫金額=" & xZaikoData(12, 0) & ","
                    If xTanaFlg = 1 Then   '棚卸済
                        xSql = xSql & "翌月棚卸出庫数=" & xZaikoData(13, 0) & ","
                        xSql = xSql & "翌月棚卸出庫金額=" & xZaikoData(14, 0) & ","
                    End If
                End If
                xSql = xSql & "ﾕｰｻﾞID='gap690',"
                xSql = xSql & "更新日付='" & Format(Now, "yyyy/mm/dd hh:nn:ss") & "' "
                
                xSql = xSql & "where 企業CD=" & apTenpoTbl(COL_KIGYOCD, apintIdx)
                xSql = xSql & "  and 店舗CD=" & apTenpoTbl(COL_TENPOCD, apintIdx)
                xSql = xSql & "  and 部門CD=0"
                xSql = xSql & "  and 企業食材CD='" & xDenpSum(XCOL_SHOKUSAICD, xIdx) & "'"
                
                'SQL実行
                adoConn.Execute xSql
                
        End Select
  
    Next
    
    '対象伝票の数量・金額を０で更新
    'MF
    xSql = "update S_仕入伝票MF set "
    xSql = xSql & "仕入数量=0,"
    xSql = xSql & "店舗仕入金額=0,"
    xSql = xSql & "仕入金額=0 "
    
    xSql = xSql & "where 企業CD=" & apTenpoTbl(COL_KIGYOCD, apintIdx)
    xSql = xSql & "  and 企業伝票番号 in ("

    xSql = xSql & "select distinct S_仕入伝票HF.企業伝票番号 "
    xSql = xSql & "from S_仕入伝票MF "
    xSql = xSql & "left join S_仕入伝票HF"
    xSql = xSql & "  on  S_仕入伝票MF.企業CD=S_仕入伝票HF.企業CD"
    xSql = xSql & "  and S_仕入伝票MF.企業伝票番号=S_仕入伝票HF.企業伝票番号 "
    xSql = xSql & "left join M_企業仕入先"
    xSql = xSql & "  on  M_企業仕入先.企業CD=S_仕入伝票HF.企業CD"
    xSql = xSql & "  and M_企業仕入先.仕入先CD= S_仕入伝票HF.仕入先CD "
    xSql = xSql & "where S_仕入伝票MF.企業CD=" & apTenpoTbl(COL_KIGYOCD, apintIdx)
    xSql = xSql & "  and S_仕入伝票HF.店舗CD=" & apTenpoTbl(COL_TENPOCD, apintIdx)
    xSql = xSql & "  and S_仕入伝票HF.仕入先CD=" & vShiiresakiCd
    xSql = xSql & "  and M_企業仕入先.発注区分=4"
    xSql = xSql & "  and S_仕入伝票HF.仕入日='" & vNengappi & "')"
        
    'SQL実行
    adoConn.Execute xSql
    
    'HF
    xSql = "update S_仕入伝票HF set "
    xSql = xSql & "店舗伝票合計金額=0,"
    xSql = xSql & "店舗伝票外税対象金額=0,"
    xSql = xSql & "店舗伝票外税消費税金額=0,"
    xSql = xSql & "伝票合計金額=0,"
    xSql = xSql & "伝票外税対象金額=0,"
    xSql = xSql & "伝票外税消費税金額=0 "
    
    xSql = xSql & "where 企業CD=" & apTenpoTbl(COL_KIGYOCD, apintIdx)
    xSql = xSql & "  and 企業伝票番号 in ("

    xSql = xSql & "select distinct S_仕入伝票HF.企業伝票番号 "
    xSql = xSql & "from S_仕入伝票MF "
    xSql = xSql & "left join S_仕入伝票HF"
    xSql = xSql & "  on  S_仕入伝票MF.企業CD=S_仕入伝票HF.企業CD"
    xSql = xSql & "  and S_仕入伝票MF.企業伝票番号=S_仕入伝票HF.企業伝票番号 "
    xSql = xSql & "left join M_企業仕入先"
    xSql = xSql & "  on  M_企業仕入先.企業CD=S_仕入伝票HF.企業CD"
    xSql = xSql & "  and M_企業仕入先.仕入先CD= S_仕入伝票HF.仕入先CD "
    xSql = xSql & "where S_仕入伝票MF.企業CD=" & apTenpoTbl(COL_KIGYOCD, apintIdx)
    xSql = xSql & "  and S_仕入伝票HF.店舗CD=" & apTenpoTbl(COL_TENPOCD, apintIdx)
    xSql = xSql & "  and S_仕入伝票HF.仕入先CD=" & vShiiresakiCd
    xSql = xSql & "  and M_企業仕入先.発注区分=4"
    xSql = xSql & "  and S_仕入伝票HF.仕入日='" & vNengappi & "')"
        
    'SQL実行
    adoConn.Execute xSql
    
    
afShiireZaikoMinus = True

Exit Function

'===== 異常処理 =====
ErrProc:
    'ﾛｰﾙﾊﾞｯｸ
    adoConn.RollbackTrans
    If dbErrDescription = "" Then
        dbErrDescription = Err.Description
    End If
    Call csPutLog("afShiireZaikoMinus", dbErrDescription, "Err_gap690")
End Function


Private Function afShiireZaikoUpd(vIdx)
'************************************************************************
'*  関数名　　: afShiireZaikoUpd()
'*  機能概要　: 仕入ﾃﾞｰﾀからG_在庫F 登録・更新
'*  引数　　　: vIdx 対象行のｲﾝﾃﾞｯｸｽ
'*  戻り値　　: true 成功  false 失敗
'*  備考　　　:
'*  更新履歴　: 2007/11/26 新規作成  by 大庭
'*            : 2008/09/10 G_在庫F更新部ﾊﾞｸﾞ修正 by 大庭
'************************************************************************
Dim xZaikoData() As String
Dim xNengappi() As String
Dim xTanaFlg As Integer
Dim xSql As String
Dim xTemp As String
Dim xYokuShimebi As String
Dim xYokuYokuShimebi As String

afShiireZaikoUpd = False

On Error GoTo ErrProc

    'G_棚卸Fの最新年月日を取得→棚卸済かどうか判定
    xSql = "select max(年月日) from G_棚卸F "
    xSql = xSql & "where 企業CD=" & apTenpoTbl(COL_KIGYOCD, apintIdx)
    xSql = xSql & "  and 店舗CD=" & apTenpoTbl(COL_TENPOCD, apintIdx)
    xSql = xSql & "  and 部門CD=0"
    xSql = xSql & "  and 企業食材CD='" & apShiireDataTbl(COL_SYOKUZAICD, vIdx) & "'"
        
    Select Case cDaoSel2Mem(xSql, xNengappi())
        Case SQL_NG           'ｴﾗｰ
            GoTo ErrProc
        Case SQL_DATA_NONE
            xTanaFlg = 0      '棚卸前
        Case SQL_SUCCESS
            If xNengappi(0, 0) >= apShiireDataTbl(COL_NENGAPPI, vIdx) Then
                xTanaFlg = 1  '棚卸済
            Else
                xTanaFlg = 0  '棚卸前
            End If
    End Select

    '現在の在庫ﾃﾞｰﾀ抽出
    xSql = "select 年月,"
    xSql = xSql & "企業食材CD,"
    xSql = xSql & "現在庫数,"
    xSql = xSql & "現在庫金額,"
    xSql = xSql & "現移動平均単価,"
    xSql = xSql & "当月仕入入庫数,"
    xSql = xSql & "当月仕入入庫金額,"
    xSql = xSql & "当月本部仕入入庫金額,"
    xSql = xSql & "当月棚卸出庫数,"
    xSql = xSql & "当月棚卸出庫金額,"
    xSql = xSql & "当月末最終仕入日,"
    xSql = xSql & "当月末最終仕入単価,"
    xSql = xSql & "当月末本部最終仕入単価,"
    xSql = xSql & "翌月仕入入庫数,"
    xSql = xSql & "翌月仕入入庫金額,"
    xSql = xSql & "翌月本部仕入入庫金額,"
    xSql = xSql & "翌月棚卸出庫数,"
    xSql = xSql & "翌月棚卸出庫金額,"
    xSql = xSql & "翌月末最終仕入日,"
    xSql = xSql & "翌月末最終仕入単価,"
    xSql = xSql & "翌月末本部最終仕入単価 "
    xSql = xSql & "from G_在庫F "
    xSql = xSql & "where 企業CD=" & apTenpoTbl(COL_KIGYOCD, apintIdx)
    xSql = xSql & "  and 店舗CD=" & apTenpoTbl(COL_TENPOCD, apintIdx)
    xSql = xSql & "  and 部門CD=0"
    xSql = xSql & "  and 企業食材CD='" & apShiireDataTbl(COL_SYOKUZAICD, vIdx) & "'"
    
    Select Case cDaoSel2Mem(xSql, xZaikoData())
        Case SQL_NG           'ｴﾗｰ
            GoTo ErrProc
            
        Case SQL_DATA_NONE    'ﾃﾞｰﾀ無し
        
            '翌翌締日以降のﾃﾞｰﾀはｴﾗｰ
            If apShiireDataTbl(COL_NENGAPPI, vIdx) > apstrYokuYokuShimebi Then
                Call csPutLog("afTanaoroshiZaiko", "企業;" & apTenpoTbl(COL_KIGYOCD, apintIdx) & " 店舗CD;" & apTenpoTbl(COL_TENPOCD, apintIdx) & " 在庫締処理を行ってください", "Err_gap690")
                apintShiireFlg = 1
                apintCabIdoFlg = 1    'cabF移動しない
                afShiireZaikoUpd = True
                Exit Function
            Else
          
                If apShiireDataTbl(COL_NENGAPPI, vIdx) <= DateAdd("m", -2, apstrYokuYokuShimebi) Then
                    '当月対象期間より前のデータは対象外
                    apintShiireFlg = 1
                    apintTaisyoGaiFlg = 1
                    afShiireZaikoUpd = True
                    Exit Function
                Else
                    apintShiireFlg = 0
                End If
            End If
        
            'insert-------------------------------------------------------------
            
            xSql = "insert into G_在庫F ("
            xSql = xSql & "企業CD, 店舗CD, 部門CD, 企業食材CD, 年月, "
            xSql = xSql & "現在庫数, 現在庫金額, 現移動平均単価, "
            '翌締日>=出金明細の年月日の場合
            If apstrYokuShimebi >= apShiireDataTbl(COL_NENGAPPI, vIdx) Then
                xSql = xSql & "当月仕入入庫数,"
                xSql = xSql & "当月仕入入庫金額,"
                xSql = xSql & "当月本部仕入入庫金額,"
            Else
                xSql = xSql & "翌月仕入入庫数,"
                xSql = xSql & "翌月仕入入庫金額,"
                xSql = xSql & "翌月本部仕入入庫金額,"
            End If
            xSql = xSql & "当月末最終仕入日,"
            xSql = xSql & "翌月末最終仕入日,"
            xSql = xSql & "当月末最終仕入単価,"
            xSql = xSql & "当月末本部最終仕入単価,"
            xSql = xSql & "翌月末最終仕入単価,"
            xSql = xSql & "翌月末本部最終仕入単価,"
            xSql = xSql & "ﾕｰｻﾞID, 更新日付"
            xSql = xSql & ") values ("
            xSql = xSql & apTenpoTbl(COL_KIGYOCD, apintIdx) & ","
            xSql = xSql & apTenpoTbl(COL_TENPOCD, apintIdx) & ", 0, "
            xSql = xSql & "'" & apShiireDataTbl(COL_SYOKUZAICD, vIdx) & "',"
            xSql = xSql & "'" & apNengetu & "',"
            xSql = xSql & apShiireDataTbl(COL_SU, vIdx) & ","
            xSql = xSql & apShiireDataTbl(COL_KINGAKU, vIdx) & ","
            If CLng(apShiireDataTbl(COL_SU, vIdx)) = 0 Then
                xSql = xSql & "0,"
            Else
                xSql = xSql & Round2(CLng(apShiireDataTbl(COL_KINGAKU, vIdx)) / CLng(apShiireDataTbl(COL_SU, vIdx)), 0) & ","
            End If
            xSql = xSql & apShiireDataTbl(COL_SU, vIdx) & ","
            xSql = xSql & apShiireDataTbl(COL_KINGAKU, vIdx) & ","
            xSql = xSql & apShiireDataTbl(COL_KINGAKU, vIdx) & ","
            xSql = xSql & "'" & apShiireDataTbl(COL_NENGAPPI, vIdx) & "',"
            xSql = xSql & "'" & apShiireDataTbl(COL_NENGAPPI, vIdx) & "',"
            xSql = xSql & apShiireDataTbl(COL_TANKA, vIdx) & ","
            xSql = xSql & apShiireDataTbl(COL_TANKA, vIdx) & ","
            xSql = xSql & apShiireDataTbl(COL_TANKA, vIdx) & ","
            xSql = xSql & apShiireDataTbl(COL_TANKA, vIdx) & ","
            xSql = xSql & "'gap690',"
            xSql = xSql & "'" & Format(Now, "yyyy/mm/dd hh:nn:ss") & "') "

            'SQL実行
            adoConn.Execute xSql
            
            
        Case SQL_SUCCESS      'ﾃﾞｰﾀ有り
        
            'update-------------------------------------------------------------
            
            '翌締日取得
            Call csGetGetudoDate(xZaikoData(0, 0), apShimebi, apGatsudoflg, xTemp, xYokuShimebi)
            
            '翌翌締日を取得
            Call csGetGetudoDate(DateAdd("m", 1, xZaikoData(0, 0)), apShimebi, apGatsudoflg, xTemp, xYokuYokuShimebi)
            
            '翌翌締日以降のﾃﾞｰﾀはｴﾗｰ
            If apShiireDataTbl(COL_NENGAPPI, vIdx) > xYokuYokuShimebi Then
                Call csPutLog("afTanaoroshiZaiko", "企業;" & apTenpoTbl(COL_KIGYOCD, apintIdx) & " 店舗CD;" & apTenpoTbl(COL_TENPOCD, apintIdx) & " 在庫締処理を行ってください", "Err_gap690")
                apintShiireFlg = 1
                apintCabIdoFlg = 1
                afShiireZaikoUpd = True
                Exit Function
            Else

                If apShiireDataTbl(COL_NENGAPPI, vIdx) <= DateAdd("m", -2, xYokuYokuShimebi) Then
                    '当月対象期間より前のデータは対象外
                    apintShiireFlg = 1
                    apintTaisyoGaiFlg = 1
                    afShiireZaikoUpd = True
                    Exit Function
                Else
                    apintShiireFlg = 0
                End If
            End If
            
            If xTanaFlg = 0 Then  '棚卸前
                xZaikoData(2, 0) = CCur(xZaikoData(2, 0)) + CCur(apShiireDataTbl(COL_SU, vIdx))       '現在庫数
                xZaikoData(3, 0) = CCur(xZaikoData(3, 0)) + CCur(apShiireDataTbl(COL_KINGAKU, vIdx))  '現在庫金額
            
                If CCur(xZaikoData(2, 0)) = 0 Then '現移動平均単価
                    xZaikoData(4, 0) = 0
                Else
                    xZaikoData(4, 0) = Round2(CCur(xZaikoData(3, 0)) / CCur(xZaikoData(2, 0)), 0)
                End If
            End If
                
            If xYokuShimebi >= apShiireDataTbl(COL_NENGAPPI, vIdx) Then
                '当月
                xZaikoData(5, 0) = CCur(xZaikoData(5, 0)) + CCur(apShiireDataTbl(COL_SU, vIdx))      '当月仕入入庫数
                xZaikoData(6, 0) = CCur(xZaikoData(6, 0)) + CCur(apShiireDataTbl(COL_KINGAKU, vIdx)) '当月仕入入庫金額
                xZaikoData(7, 0) = CCur(xZaikoData(7, 0)) + CCur(apShiireDataTbl(COL_KINGAKU, vIdx)) '当月本部仕入入庫金額
                If xTanaFlg = 1 Then   '棚卸済
                    xZaikoData(8, 0) = CCur(xZaikoData(8, 0)) + CCur(apShiireDataTbl(COL_SU, vIdx))      '当月棚卸出庫数
                    xZaikoData(9, 0) = CCur(xZaikoData(9, 0)) + CCur(apShiireDataTbl(COL_KINGAKU, vIdx)) '当月棚卸出庫金額
                End If
            Else
                '翌月
                xZaikoData(13, 0) = CCur(xZaikoData(13, 0)) + CCur(apShiireDataTbl(COL_SU, vIdx))      '翌月仕入入庫数
                xZaikoData(14, 0) = CCur(xZaikoData(14, 0)) + CCur(apShiireDataTbl(COL_KINGAKU, vIdx)) '翌月仕入入庫金額
                xZaikoData(15, 0) = CCur(xZaikoData(15, 0)) + CCur(apShiireDataTbl(COL_KINGAKU, vIdx)) '翌月本部仕入入庫金額
                If xTanaFlg = 1 Then   '棚卸済
                    xZaikoData(16, 0) = CCur(xZaikoData(16, 0)) + CCur(apShiireDataTbl(COL_SU, vIdx))      '翌月棚卸出庫数
                    xZaikoData(17, 0) = CCur(xZaikoData(17, 0)) + CCur(apShiireDataTbl(COL_KINGAKU, vIdx)) '翌月棚卸出庫金額
                End If
            End If
          
            
            'update
            xSql = "update G_在庫F set "
            If xTanaFlg = 0 Then  '棚卸前
                xSql = xSql & "現在庫数=" & xZaikoData(2, 0) & ","
                xSql = xSql & "現在庫金額=" & xZaikoData(3, 0) & ","
                xSql = xSql & "現移動平均単価=" & xZaikoData(4, 0) & ","
            End If
            If xYokuShimebi >= apShiireDataTbl(COL_NENGAPPI, vIdx) Then
                '当月
                xSql = xSql & "当月仕入入庫数=" & xZaikoData(5, 0) & ","
                xSql = xSql & "当月仕入入庫金額=" & xZaikoData(6, 0) & ","
                xSql = xSql & "当月本部仕入入庫金額=" & xZaikoData(7, 0) & ","
                If xTanaFlg = 1 Then   '棚卸済
                    xSql = xSql & "当月棚卸出庫数=" & xZaikoData(8, 0) & ","
                    xSql = xSql & "当月棚卸出庫金額=" & xZaikoData(9, 0) & ","
                End If
                '当月末最終仕入日<出金明細の年月日の場合のみ
                If xZaikoData(10, 0) < apShiireDataTbl(COL_NENGAPPI, vIdx) Then
                    xSql = xSql & "当月末最終仕入日='" & apShiireDataTbl(COL_NENGAPPI, vIdx) & "',"
                    xSql = xSql & "当月末最終仕入単価=" & apShiireDataTbl(COL_TANKA, vIdx) & ","
                    xSql = xSql & "当月末本部最終仕入単価=" & apShiireDataTbl(COL_TANKA, vIdx) & ","
                End If
                '翌月末最終仕入日<出金明細の年月日の場合のみ
                If xZaikoData(18, 0) < apShiireDataTbl(COL_NENGAPPI, vIdx) Then
                    xSql = xSql & "翌月末最終仕入日='" & apShiireDataTbl(COL_NENGAPPI, vIdx) & "',"
                    xSql = xSql & "翌月末最終仕入単価=" & apShiireDataTbl(COL_TANKA, vIdx) & ","
                    xSql = xSql & "翌月末本部最終仕入単価=" & apShiireDataTbl(COL_TANKA, vIdx) & ","
                End If
            Else
                '翌月
                xSql = xSql & "翌月仕入入庫数=" & xZaikoData(13, 0) & ","
                xSql = xSql & "翌月仕入入庫金額=" & xZaikoData(14, 0) & ","
                xSql = xSql & "翌月本部仕入入庫金額=" & xZaikoData(15, 0) & ","
                If xTanaFlg = 1 Then   '棚卸済
                    xSql = xSql & "翌月棚卸出庫数=" & xZaikoData(16, 0) & ","
                    xSql = xSql & "翌月棚卸出庫金額=" & xZaikoData(17, 0) & ","
                End If
                '翌月末最終仕入日<出金明細の年月日の場合のみ
                If xZaikoData(18, 0) < apShiireDataTbl(COL_NENGAPPI, vIdx) Then
                    xSql = xSql & "翌月末最終仕入日='" & apShiireDataTbl(COL_NENGAPPI, vIdx) & "',"
                    xSql = xSql & "翌月末最終仕入単価=" & apShiireDataTbl(COL_TANKA, vIdx) & ","
                    xSql = xSql & "翌月末本部最終仕入単価=" & apShiireDataTbl(COL_TANKA, vIdx) & ","
                End If
            End If
            xSql = xSql & "ﾕｰｻﾞID='gap690',"
            xSql = xSql & "更新日付='" & Format(Now, "yyyy/mm/dd hh:nn:ss") & "' "
            
            xSql = xSql & "where 企業CD=" & apTenpoTbl(COL_KIGYOCD, apintIdx)
            xSql = xSql & "  and 店舗CD=" & apTenpoTbl(COL_TENPOCD, apintIdx)
            xSql = xSql & "  and 部門CD=0"
            xSql = xSql & "  and 企業食材CD='" & apShiireDataTbl(COL_SYOKUZAICD, vIdx) & "'"
                        
            'SQL実行
            adoConn.Execute xSql
            
    End Select

afShiireZaikoUpd = True

Exit Function

'===== 異常処理 =====
ErrProc:
    'ﾛｰﾙﾊﾞｯｸ
    adoConn.RollbackTrans
    If dbErrDescription = "" Then
        dbErrDescription = Err.Description
    End If
    Call csPutLog("afShiireZaikoUpd", dbErrDescription, "Err_gap690")

End Function


Private Function afMakeKeihiJisseki() As Boolean
'************************************************************************
'*  関数名　　: afMakeKeihiJisseki()
'*  機能概要　: F_経費実績F 登録
'*  引数　　　: なし
'*  戻り値　　: true 成功  false 失敗
'*  備考　　　:
'*  更新履歴　: 2007/11/26 新規作成  by 大庭
'************************************************************************
   Dim xSql As String
    
afMakeKeihiJisseki = False

On Error GoTo ErrProc

    'トランザクション開始
    adoConn.BeginTrans

    xSql = "delete from F_経費実績F"
    xSql = xSql & " where 企業CD=" & apTenpoTbl(COL_KIGYOCD, apintIdx)
    xSql = xSql & "   and 店舗CD=" & apTenpoTbl(COL_TENPOCD, apintIdx)
    xSql = xSql & "   and 年月日 in "
    xSql = xSql & "   (select distinct 年月日 from WP_出金明細F where 経費区分=1)"

    'SQL実行
    adoConn.Execute xSql
        
    xSql = "insert into F_経費実績F select "
    xSql = xSql & apTenpoTbl(COL_KIGYOCD, apintIdx) & ", "
    xSql = xSql & apTenpoTbl(COL_TENPOCD, apintIdx) & ", "
    xSql = xSql & "年月日, 科目CD, 補助科目CD, sum(金額+消費税), 0, "
    xSql = xSql & "'gap690', "
    xSql = xSql & "'" & Format(Now, "yyyy/mm/dd hh:nn:ss") & "' "
    xSql = xSql & "from WP_出金明細F "
    xSql = xSql & "where 経費区分=1 "
    xSql = xSql & "group by 年月日, 科目CD, 補助科目CD"

    'SQL実行
    adoConn.Execute xSql
    
    'ｺﾐｯﾄ
    adoConn.CommitTrans

afMakeKeihiJisseki = True
    
Exit Function

'===== 異常処理 =====
ErrProc:
    'ﾛｰﾙﾊﾞｯｸ
    adoConn.RollbackTrans
    dbErrDescription = Err.Description
    Call csPutLog("afMakeKeihiJisseki", Err.Description, "Err_gap690")
End Function

Private Function afTanaoroshiZaiko() As Boolean
'************************************************************************
'*  関数名　　: afTanaoroshiZaiko()
'*  機能概要　: WG_棚卸Fを作成して在庫Fを更新
'*  引数　　　: なし
'*  戻り値　　: true 成功  false 失敗
'*  備考　　　:
'*  更新履歴　: 2007/11/26 新規作成  by 大庭
'************************************************************************
Dim xRowIdx As Long
Dim xColIdx As Long
Dim xSql As String
Dim xTankaKbn() As String
Dim xShimebiData() As String
Dim xZaikoData() As String
Dim xSyokuzaiData() As String

Dim xTemp As String
Dim xZaikoFlg As Integer  '在庫F存在ﾌﾗｸﾞ(0:無し, 1:当月, 2:翌月)
Dim xDateFrm As String
Dim xYokuShimebi As String
Dim xYokuYokuShimebi As String
Dim xTempTbl() As String
Dim xMaxTanaorosi As String

Dim xQuot As String
Dim xComma As String


afTanaoroshiZaiko = False

On Error GoTo ErrProc

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afTanaoroshiZaiko", "棚卸データ 集計", "gap690", CInt(agLogFlg))
         
    '☆CSV → 配列
    If afCsvToArray("G_棚卸F.csv") = False Then Exit Function
    
    '☆WG_棚卸Fを一旦DELETE
    xSql = "Delete from WG_棚卸F "
    
    'SQL実行
    adoConn.Execute xSql
                
    For xRowIdx = 0 To UBound(apstrCsvData, 2)
                
        'G_在庫Fの存在チェック
        xSql = "select 年月, 当月末最終仕入単価, 翌月末最終仕入単価, 現移動平均単価 "
        xSql = xSql & "from G_在庫F "
        xSql = xSql & "where 企業CD=" & apTenpoTbl(COL_KIGYOCD, apintIdx)
        xSql = xSql & "  and 店舗CD=" & apTenpoTbl(COL_TENPOCD, apintIdx)
        xSql = xSql & "  and 部門CD=" & apstrCsvData(CT_BUMON, xRowIdx)
        xSql = xSql & "  and 企業食材CD='" & apstrCsvData(CT_SYOKU, xRowIdx) & "' "
        
        Select Case cDaoSel2Mem(xSql, xZaikoData())
        Case SQL_NG           'ｴﾗｰ
            GoTo ErrProc
        
        Case SQL_SUCCESS      '在庫ﾃﾞｰﾀ有り
        
            '翌在庫締日を取得
            Call csGetGetudoDate(xZaikoData(0, 0), apShimebi, apGatsudoflg, xDateFrm, xYokuShimebi)
            
            '翌翌締日を取得
            Call csGetGetudoDate(DateAdd("m", 1, xZaikoData(0, 0)), apShimebi, apGatsudoflg, xTemp, xYokuYokuShimebi)
            
            '翌翌締日以降のﾃﾞｰﾀはｴﾗｰ
            If apstrCsvData(3, xRowIdx) > xYokuYokuShimebi Then
                Call csPutLog("afTanaoroshiZaiko", "企業;" & apTenpoTbl(COL_KIGYOCD, apintIdx) & " 店舗CD;" & apTenpoTbl(COL_TENPOCD, apintIdx) & " 在庫締処理を行ってください", "Err_gap690")
                apintTanaoroshiFlg = 1
                apintCabIdoFlg = 1        'cabF移動しない
                afTanaoroshiZaiko = True
                Exit Function
            Else
            
                If apstrCsvData(3, xRowIdx) <= DateAdd("m", -2, xYokuYokuShimebi) Then
                    '当月対象期間より前のデータは対象外
                    apintTanaoroshiFlg = 1
                    apintTaisyoGaiFlg = 1
                Else
                    apintTanaoroshiFlg = 0
                End If
            End If
                           
            '対象期間内だった場合
            If apintTanaoroshiFlg = 0 Then
            
                '★棚卸単価を計算し配列にセット
                   '単価計算区分=0･･･最終仕入単価の場合    --20080910 現移動平均を使わないよう変更　by大庭
'                   If apTankaKeisanKbn = "0" Then
                                            
                       '棚卸日<=翌在庫締日
                       If apstrCsvData(CT_NENGAPPI, xRowIdx) <= xYokuShimebi Then
                           '[棚卸単価]=当月末最終仕入単価
                           apstrCsvData(CT_TANATANKA, xRowIdx) = xZaikoData(1, 0)
                       Else
                           '[棚卸単価]=翌月末最終仕入単価
                           apstrCsvData(CT_TANATANKA, xRowIdx) = xZaikoData(2, 0)
                       End If
                       
'                   Else
'                   '単価計算区分=1･･･月別総平均単価の場合
'                       '[棚卸単価]=現移動平均単価
'                       apstrCsvData(CT_TANATANKA, xRowIdx) = xZaikoData(3, 0)
'                   End If
                   
                   '棚卸単位変換    --add 20080910 by ooba　--del 20090227 by ohba
                   'If afTanniHenkan(xRowIdx) = False Then Exit Function
                   
                   '[棚卸金額］=棚卸単価×棚卸数量
                   apstrCsvData(CT_TANAKIN, xRowIdx) = FormatNumber(CCur(apstrCsvData(CT_TANATANKA, xRowIdx)) * CCur(apstrCsvData(CT_TANASU, xRowIdx)), 0, -1, 0, False)
                   
                   
                '★在庫Fの更新用
                                 
                   '棚卸日<=翌締日
                   If apstrCsvData(CT_NENGAPPI, xRowIdx) <= xYokuShimebi Then
                       xZaikoFlg = 1   '当月
                   Else
                       xZaikoFlg = 2   '翌月
                   End If
            End If
            
        Case SQL_DATA_NONE    '在庫ﾃﾞｰﾀ無し
        
            '翌翌締日以降のﾃﾞｰﾀはｴﾗｰ
            If apstrCsvData(3, xRowIdx) > apstrYokuYokuShimebi Then
                Call csPutLog("afTanaoroshiZaiko", "企業;" & apTenpoTbl(COL_KIGYOCD, apintIdx) & " 店舗CD;" & apTenpoTbl(COL_TENPOCD, apintIdx) & " 在庫締処理を行ってください", "Err_gap690")
                apintTanaoroshiFlg = 1
                apintCabIdoFlg = 1        'cabF移動しない
            Else
            
                If apstrCsvData(3, xRowIdx) < DateAdd("m", -2, apstrYokuYokuShimebi) Then
                    '当月対象期間より前のデータは対象外
                    apintTanaoroshiFlg = 1
                    apintTaisyoGaiFlg = 1
                Else
                    apintTanaoroshiFlg = 0
                End If
            End If
            
            '対象期間内だった場合
            If apintTanaoroshiFlg = 0 Then
                '★棚卸単価を計算し配列にセット
                '在庫ﾃﾞｰﾀ無しの場合→VM_企業店舗食材よりﾃﾞｰﾀ取得
                
                xSql = "select CASE WHEN 配送部門CD<>0 THEN"
                xSql = xSql & "  case when 新振替単価開始日>'" & apstrCsvData(CT_NENGAPPI, xRowIdx) & "' THEN"
                xSql = xSql & "    CASE 振替単価適用区分"
                xSql = xSql & "      WHEN 0 THEN"
                xSql = xSql & "        ROUND((振替単価/100+1) * case when VM_企業店舗食材.新仕入先開始日 > '" & apstrCsvData(CT_NENGAPPI, xRowIdx) & "' AND VM_企業店舗食材.仕入先CD Is Not Null  or VM_企業店舗食材.新仕入先CD is null"
                xSql = xSql & "            then CASE WHEN VM_企業店舗食材.新単価開始日  > '" & apstrCsvData(CT_NENGAPPI, xRowIdx) & "' THEN VM_企業店舗食材.店舗旧売価 ELSE VM_企業店舗食材.店舗新売価 END"
                xSql = xSql & "            else CASE WHEN VM_企業店舗食材.新新単価開始日 > '" & apstrCsvData(CT_NENGAPPI, xRowIdx) & "' THEN VM_企業店舗食材.新店舗旧売価 ELSE VM_企業店舗食材.新店舗新売価 END end,2)"
                xSql = xSql & "      WHEN 1 THEN"
                xSql = xSql & "        振替単価 + CASE WHEN VM_企業店舗食材.新仕入先開始日 > '" & apstrCsvData(CT_NENGAPPI, xRowIdx) & "' AND VM_企業店舗食材.仕入先CD Is Not Null  or VM_企業店舗食材.新仕入先CD is null"
                xSql = xSql & "            then CASE WHEN VM_企業店舗食材.新単価開始日  > '" & apstrCsvData(CT_NENGAPPI, xRowIdx) & "' THEN VM_企業店舗食材.店舗旧売価 ELSE VM_企業店舗食材.店舗新売価 END"
                xSql = xSql & "            else CASE WHEN VM_企業店舗食材.新新単価開始日 > '" & apstrCsvData(CT_NENGAPPI, xRowIdx) & "' THEN VM_企業店舗食材.新店舗旧売価 ELSE VM_企業店舗食材.新店舗新売価 END end"
                xSql = xSql & "      ELSE 振替単価 END"
                xSql = xSql & "   else"
                xSql = xSql & "     CASE 新振替単価適用区分"
                xSql = xSql & "       WHEN 0 THEN"
                xSql = xSql & "         ROUND((新振替単価/100+1) * case when VM_企業店舗食材.新仕入先開始日 > '" & apstrCsvData(CT_NENGAPPI, xRowIdx) & "' AND VM_企業店舗食材.仕入先CD Is Not Null or VM_企業店舗食材.新仕入先CD is null"
                xSql = xSql & "            then CASE WHEN VM_企業店舗食材.新単価開始日  > '" & apstrCsvData(CT_NENGAPPI, xRowIdx) & "' THEN VM_企業店舗食材.店舗旧売価 ELSE VM_企業店舗食材.店舗新売価 END"
                xSql = xSql & "            else CASE WHEN VM_企業店舗食材.新新単価開始日 > '" & apstrCsvData(CT_NENGAPPI, xRowIdx) & "' THEN VM_企業店舗食材.新店舗旧売価 ELSE VM_企業店舗食材.新店舗新売価 END end,2)"
                xSql = xSql & "       WHEN 1 THEN"
                xSql = xSql & "         新振替単価 + CASE WHEN VM_企業店舗食材.新仕入先開始日 > '" & apstrCsvData(CT_NENGAPPI, xRowIdx) & "' AND VM_企業店舗食材.仕入先CD Is Not Null or VM_企業店舗食材.新仕入先CD is null "
                xSql = xSql & "            then CASE WHEN VM_企業店舗食材.新単価開始日  > '" & apstrCsvData(CT_NENGAPPI, xRowIdx) & "' THEN VM_企業店舗食材.店舗旧売価 ELSE VM_企業店舗食材.店舗新売価 END"
                xSql = xSql & "            else CASE WHEN VM_企業店舗食材.新新単価開始日 > '" & apstrCsvData(CT_NENGAPPI, xRowIdx) & "' THEN VM_企業店舗食材.新店舗旧売価 ELSE VM_企業店舗食材.新店舗新売価 END end"
                xSql = xSql & "       ELSE 新振替単価 END"
                xSql = xSql & "   end "
                xSql = xSql & "ELSE "
                xSql = xSql & "   case when '" & apstrCsvData(CT_NENGAPPI, xRowIdx) & "'<新仕入先開始日"
                xSql = xSql & "       then CASE WHEN '" & apstrCsvData(CT_NENGAPPI, xRowIdx) & "'>=新単価開始日   THEN 店舗新売価   ELSE 店舗旧売価   END "
                xSql = xSql & "       else CASE WHEN '" & apstrCsvData(CT_NENGAPPI, xRowIdx) & "'>=新新単価開始日 THEN 新店舗新売価 ELSE 新店舗旧売価 END "
                xSql = xSql & "   end "
                xSql = xSql & "END, "
                xSql = xSql & "   case when '" & apstrCsvData(CT_NENGAPPI, xRowIdx) & "'<新仕入先開始日"
                xSql = xSql & "       then CASE WHEN '" & apstrCsvData(CT_NENGAPPI, xRowIdx) & "'>=新単価開始日   THEN 本部新売価   ELSE 本部旧売価   END "
                xSql = xSql & "       else CASE WHEN '" & apstrCsvData(CT_NENGAPPI, xRowIdx) & "'>=新新単価開始日 THEN 新本部新売価 ELSE 新本部旧売価 END "
                xSql = xSql & "   end "
                xSql = xSql & "from VM_企業店舗食材 "
                xSql = xSql & "where 企業CD=" & apTenpoTbl(COL_KIGYOCD, apintIdx)
                xSql = xSql & "  and 店舗CD=" & apTenpoTbl(COL_TENPOCD, apintIdx)
                xSql = xSql & "  and 企業食材CD='" & apstrCsvData(CT_SYOKU, xRowIdx) & "'"
                
                Select Case cDaoSel2Mem(xSql, xSyokuzaiData())
                Case SQL_NG           'ｴﾗｰ
                    GoTo ErrProc
                Case SQL_DATA_NONE
                    dbErrDescription = "食材マスタ【" & apstrCsvData(CT_SYOKU, xRowIdx) & "】が削除されています"
                    GoTo ErrProc
                End Select
                
                '[棚卸単価]
                apstrCsvData(CT_TANATANKA, xRowIdx) = xSyokuzaiData(0, 0)
    
                ''棚卸単位変換  --add 20080910 by ooba --del 20090227 by ohba
                'If afTanniHenkan(xRowIdx) = False Then Exit Function
                
                '[棚卸金額］=棚卸単価×棚卸数量
                apstrCsvData(CT_TANAKIN, xRowIdx) = FormatNumber(CCur(apstrCsvData(CT_TANATANKA, xRowIdx)) * CCur(apstrCsvData(CT_TANASU, xRowIdx)), 0, -1, 0, False)
                
                '本部単価を変数にセット
                apcurHonbuTanka = xSyokuzaiData(1, 0)
                
               '★在庫Fの更新用
                xZaikoFlg = 0
                xDateFrm = apstrDateFrm
                xYokuShimebi = apstrYokuShimebi
            
            End If
            
        End Select
        
        
      '☆在庫F更新====================================================================
        
        '対象期間内だった場合
        If apintTanaoroshiFlg = 0 Then
        
            '最新棚卸日取得
            xSql = "SELECT MAX(年月日)"
            xSql = xSql & " FROM G_棚卸F"
            xSql = xSql & " WHERE 企業CD = " & apTenpoTbl(COL_KIGYOCD, apintIdx)
            xSql = xSql & "   AND 店舗CD = " & apTenpoTbl(COL_TENPOCD, apintIdx)
            xSql = xSql & "   AND 部門CD = " & apstrCsvData(CT_BUMON, xRowIdx)
            xSql = xSql & "   AND 企業食材CD = '" & apstrCsvData(CT_SYOKU, xRowIdx) & "'"
            xSql = xSql & " GROUP BY 企業CD,店舗CD,部門CD,企業食材CD"
            
            Select Case cDaoSel2Mem(xSql, xTempTbl())
            Case SQL_SUCCESS
                xMaxTanaorosi = xTempTbl(0, 0)
            
            Case SQL_DATA_NONE
                xMaxTanaorosi = apstrCsvData(CT_NENGAPPI, xRowIdx)
            
            Case SQL_NG
                GoTo ErrProc
            End Select
            
            If apstrCsvData(CT_NENGAPPI, xRowIdx) >= xMaxTanaorosi Then
            '入力データが最新棚卸日となる場合
                '在庫F更新
                If Not (afZaikoDataUpd(xZaikoFlg, xRowIdx)) Then
                    Exit Function
                End If
            Else
            '入力データが最新棚卸日でない場合
                If xZaikoFlg = 0 Then
                    If apstrCsvData(CT_NENGAPPI, xRowIdx) <= apstrYokuShimebi Then
                        xZaikoFlg = 1
                    Else
                        xZaikoFlg = 2
                    End If
                End If
                
                If xZaikoFlg = 1 Then
                '当月の場合→棚卸日が当月の最終棚卸日より新しい日付かどうか判定
                    
                    xSql = "SELECT MAX(年月日)"
                    xSql = xSql & " FROM G_棚卸F"
                    xSql = xSql & " WHERE 企業CD = " & apTenpoTbl(COL_KIGYOCD, apintIdx)
                    xSql = xSql & "   AND 店舗CD = " & apTenpoTbl(COL_TENPOCD, apintIdx)
                    xSql = xSql & "   AND 部門CD = " & apstrCsvData(CT_BUMON, xRowIdx)
                    xSql = xSql & "   AND 企業食材CD = '" & apstrCsvData(CT_SYOKU, xRowIdx) & "'"
                    xSql = xSql & "   AND 年月日 >= '" & xDateFrm & "'"
                    xSql = xSql & "   AND 年月日 <= '" & xYokuShimebi & "'"
                    xSql = xSql & " GROUP BY 企業CD,店舗CD,部門CD,企業食材CD"
                    Select Case cDaoSel2Mem(xSql, xTempTbl())
                    Case SQL_SUCCESS
                        xMaxTanaorosi = xTempTbl(0, 0)
                    Case SQL_DATA_NONE
                        xMaxTanaorosi = apstrCsvData(CT_NENGAPPI, xRowIdx)
                    Case SQL_NG
                        GoTo ErrProc
                    End Select
        
                    If apstrCsvData(CT_NENGAPPI, xRowIdx) >= xMaxTanaorosi Then
                        '在庫F更新
                        If Not (afZaikoDataUpd(xZaikoFlg, xRowIdx, xDateFrm)) Then
                            Exit Function
                        End If
                    End If
                End If
            End If
            
            'WG_棚卸Fにinsert
            xSql = "insert into WG_棚卸F values ("
            For xColIdx = 0 To UBound(apstrCsvData, 1)
            
               'シングルクォートでくくるか？
                Select Case xColIdx
                Case 3, 4, 8, 9
                    xQuot = "'"   '文字列
                Case Else
                    xQuot = ""    '数値
                End Select
           
                'カンマ
                If xColIdx <> UBound(apstrCsvData, 1) Then
                    xComma = ","  '最終行以外
                Else
                    xComma = ")"  '最終行
                End If
                
                xSql = xSql & xQuot & Replace(Replace(apstrCsvData(xColIdx, xRowIdx), "'", "''"), "++CrLf", Chr(13) & Chr(10)) & xQuot & xComma

            Next
            
            'SQL実行
            adoConn.Execute xSql
        End If
    
    Next
  
    
afTanaoroshiZaiko = True

Exit Function

'===== 異常処理 =====
ErrProc:
    'ﾛｰﾙﾊﾞｯｸ
    adoConn.RollbackTrans
    If dbErrDescription = "" Then
        dbErrDescription = Err.Description
    End If
    Call csPutLog("afTanaoroshiZaiko", dbErrDescription, "Err_gap690")
End Function
'
'Function afTanniHenkan(ByVal vRowIdx As Long) As Boolean
''************************************************************************
''*  関数名　　: afTanniHenkan()
''*  機能概要　: 棚卸単位変換
''*  引数　　　: vRowIdx (in) 対象ﾃﾞｰﾀの行ｲﾝﾃﾞｯｸｽ
''*  戻り値　　: true 成功  false 失敗
''*  備考　　　:
''*  更新履歴　: 2008/09/10 新規作成  by 大庭
''*            : 2009/02/27 ﾛｰｶﾙに変換単位を持つため、当ロジック削除　by 大庭
''************************************************************************
'Dim xSql As String
'Dim xTempTbl() As String
'Dim xBairitsu As Currency
'Dim xChukanTanka As Currency
'Dim xChukanKin As Currency
'Dim xCnt As Integer
'
'On Error GoTo ErrProc
'
'    afTanniHenkan = False
'
'    xSql = "select isnull(M_棚卸単位変換.変換倍率,1) from "
'    xSql = xSql & "(select * from VM_企業店舗食材"
'    xSql = xSql & " where 企業CD=" & apTenpoTbl(COL_KIGYOCD, apintIdx)
'    xSql = xSql & "   and 店舗CD=" & apTenpoTbl(COL_TENPOCD, apintIdx)
'    xSql = xSql & "   and 企業食材CD='" & apstrCsvData(CT_SYOKU, vRowIdx) & "'"
'    xSql = xSql & " ) VM_企業店舗食材 "
'    xSql = xSql & "left join M_棚卸単位変換"
'    xSql = xSql & "  on VM_企業店舗食材.企業CD=M_棚卸単位変換.企業CD"
'    xSql = xSql & "  and VM_企業店舗食材.企業食材CD=M_棚卸単位変換.企業食材CD"
'    xSql = xSql & "  and VM_企業店舗食材.配送部門CD=M_棚卸単位変換.配送部門CD"
'    xSql = xSql & "  and case when 新仕入先開始日>'" & apstrCsvData(CT_NENGAPPI, vRowIdx) & "'"
'    xSql = xSql & "        then VM_企業店舗食材.業者食材CD"
'    xSql = xSql & "        else VM_企業店舗食材.新業者食材CD"
'    xSql = xSql & "      end =M_棚卸単位変換.業者食材CD"
'    xSql = xSql & "  and case when 新仕入先開始日>'" & apstrCsvData(CT_NENGAPPI, vRowIdx) & "'"
'    xSql = xSql & "        then VM_企業店舗食材.仕入先CD"
'    xSql = xSql & "        else VM_企業店舗食材.新仕入先CD"
'    xSql = xSql & "      end =M_棚卸単位変換.仕入先CD"
'    xSql = xSql & "  and case when 新仕入先開始日>'" & apstrCsvData(CT_NENGAPPI, vRowIdx) & "'"
'    xSql = xSql & "        then VM_企業店舗食材.単価単位"
'    xSql = xSql & "        else VM_企業店舗食材.新単価単位"
'    xSql = xSql & "      end =M_棚卸単位変換.単価単位"
'
'    Select Case cDaoSel2Mem(xSql, xTempTbl())
'    Case SQL_SUCCESS
'        xBairitsu = CCur(xTempTbl(0, 0))
'    Case SQL_DATA_NONE
'    '本来ないはず？！
'        dbErrDescription = "食材マスタ【" & apstrCsvData(CT_SYOKU, vRowIdx) & "】が削除されています"
'        GoTo ErrProc
'    Case SQL_NG
'        GoTo ErrProc
'    End Select
'
'    If xBairitsu <> 1 Then  '変換倍率が1以外のとき
'        '中間棚卸F登録
''       xChukanTanka = FormatNumber(CCur(apstrCsvData(CT_TANATANKA, vRowIdx)) / xBairitsu, 2)
'        xChukanTanka = CCur(apstrCsvData(CT_TANATANKA, vRowIdx)) / xBairitsu
'        xChukanKin = FormatNumber(CCur(apstrCsvData(CT_TANASU, vRowIdx)) * xChukanTanka, 0, -1, 0, False)
'
'        xSql = "update G_中間棚卸F set "
'        xSql = xSql & " 棚卸数=" & apstrCsvData(CT_TANASU, vRowIdx)
'        xSql = xSql & ",棚卸金額=" & xChukanKin
'        xSql = xSql & ",棚卸単価=" & xChukanTanka
'        xSql = xSql & ",変換倍率=" & xBairitsu
'        xSql = xSql & ",ﾕｰｻﾞID='" & apstrCsvData(8, vRowIdx) & "'"
'        xSql = xSql & ",更新日付= '" & apstrCsvData(9, vRowIdx) & "'"
'        xSql = xSql & " where 企業CD=" & apTenpoTbl(COL_KIGYOCD, apintIdx)
'        xSql = xSql & "   and 店舗CD=" & apTenpoTbl(COL_TENPOCD, apintIdx)
'        xSql = xSql & "   and 部門CD=" & apstrCsvData(CT_BUMON, vRowIdx)
'        xSql = xSql & "   and 年月日='" & apstrCsvData(CT_NENGAPPI, vRowIdx) & "'"
'        xSql = xSql & "   and 企業食材CD='" & apstrCsvData(CT_SYOKU, vRowIdx) & "'"
'        '実行
'        adoConn.Execute xSql, xCnt
'
'        If xCnt = 0 Then
'
'            xSql = "insert into G_中間棚卸F(企業CD,店舗CD,部門CD,年月日,企業食材CD,"
'            xSql = xSql & "棚卸数,棚卸金額,棚卸単価,変換倍率,ﾕｰｻﾞID,更新日付) values ("
'            xSql = xSql & apTenpoTbl(COL_KIGYOCD, apintIdx) & "," & apTenpoTbl(COL_TENPOCD, apintIdx) & ","
'            xSql = xSql & apstrCsvData(CT_BUMON, vRowIdx) & ",'" & apstrCsvData(CT_NENGAPPI, vRowIdx) & "',"
'            xSql = xSql & "'" & apstrCsvData(CT_SYOKU, vRowIdx) & "',"
'            xSql = xSql & apstrCsvData(CT_TANASU, vRowIdx) & "," & xChukanKin & "," & xChukanTanka & ","
'            xSql = xSql & xBairitsu & ",'" & apstrCsvData(8, vRowIdx) & "','" & apstrCsvData(9, vRowIdx) & "')"
'            '実行
'            adoConn.Execute xSql, xCnt
'
'        End If
'
'        '数量変換
'        apstrCsvData(CT_TANASU, vRowIdx) = FormatNumber(CCur(apstrCsvData(CT_TANASU, vRowIdx)) / xBairitsu, 3, -1, 0, False)
'
'    End If
'
'
'    afTanniHenkan = True
'
'Exit Function
'
'ErrProc:
'    'ﾛｰﾙﾊﾞｯｸ
'    adoConn.RollbackTrans
'    If dbErrDescription = "" Then
'        dbErrDescription = Err.Description
'    End If
'    Call csPutLog("afTanniHenkan", dbErrDescription, "Err_gap690")
'End Function

Function afZaikoDataUpd(ByRef vFlg As Integer, ByVal vRowIdx As Long, Optional ByVal vFromDay As String) As Boolean
'************************************************************************
'*  関数名　　: afZaikoDataUpd()
'*  機能概要　: 棚卸ﾃﾞｰﾀからのG_在庫F 更新処理
'*  引数　　　: vFlg    (in) 在庫F存在ﾌﾗｸﾞ(0:無し, 1:当月, 2:翌月)
'*  　　　　　: vRowIdx (in) 対象ﾃﾞｰﾀの行ｲﾝﾃﾞｯｸｽ
'*  　　　　　: vFromDay(in) 当月の月度開始日(opt)
'*  戻り値　　: true 成功  false 失敗
'*  備考　　　:
'*  更新履歴　: 2007/11/26 新規作成  by 大庭
'*            : 2008/09/10 G_在庫F登録部ﾊﾞｸﾞ修正 by 大庭
'*            : 2009/06/25 Ver 9.6.25 在庫F更新時、当月棚卸出庫数のバグ修正
'*　　　　　　:　　　　　　　　　　（本部移動入庫分が加味されない。翌月在庫変更がある場合に値がずれる） by 大庭
'************************************************************************
Dim xRiron As Currency              '理論在庫数
Dim xRironKin As Currency           '理論在庫金額
Dim xTanasu As Currency             '当月棚卸出庫数
Dim xTanaKin As Currency            '当月棚卸金額
Dim xSql As String
Dim xTempTbl() As String


On Error GoTo ErrProc

afZaikoDataUpd = False

    xSql = "SELECT IsNull(移動出庫数,0) 移動出庫数,IsNull(移動出庫金額,0) 移動出庫金額"
    xSql = xSql & ",IsNull(出庫数,0) 出庫数,IsNull(出庫金額,0) 出庫金額"
    xSql = xSql & ",IsNull(廃棄数,0) 廃棄数,IsNull(廃棄金額,0) 移動入庫金額"
    xSql = xSql & ",IsNull(移動入庫数,0) 移動入庫数,IsNull(移動入庫金額,0) 移動入庫金額"
    xSql = xSql & ",IsNull(仕入数量,0) 仕入数,IsNull(仕入金額,0) 仕入金額"
    xSql = xSql & ",IsNull(当月棚卸出庫数,0) 当月棚卸出庫数,IsNull(当月棚卸出庫金額,0) 当月棚卸出庫金額"
    xSql = xSql & " FROM (SELECT 企業CD,企業食材CD FROM M_企業食材"
    xSql = xSql & "       WHERE 企業CD=" & apTenpoTbl(COL_KIGYOCD, apintIdx)
    xSql = xSql & "         AND 企業食材CD='" & apstrCsvData(CT_SYOKU, vRowIdx) & "') TMP_食材"
    xSql = xSql & " LEFT JOIN (SELECT 企業CD,企業食材CD,SUM(振替数量) 移動出庫数,SUM(振替金額) 移動出庫金額 FROM G_振替F"
    xSql = xSql & "            WHERE 企業CD=" & apTenpoTbl(COL_KIGYOCD, apintIdx)
    xSql = xSql & "              AND 振替元店舗CD=" & apTenpoTbl(COL_TENPOCD, apintIdx)
    xSql = xSql & "              AND 振替元部門CD=" & apstrCsvData(CT_BUMON, vRowIdx)
    xSql = xSql & "              AND 企業食材CD='" & apstrCsvData(CT_SYOKU, vRowIdx) & "'"
    If vFromDay = "" Then
        xSql = xSql & "          AND 振替日 > '" & apstrCsvData(CT_NENGAPPI, vRowIdx) & "'"
    Else
        xSql = xSql & "          AND 振替日 > '" & vFromDay & "'"
        xSql = xSql & "          AND 振替日 <= '" & apstrCsvData(CT_NENGAPPI, vRowIdx) & "'"
    End If
    xSql = xSql & "             GROUP BY 企業CD,企業食材CD) TMP_棚卸前振替出庫"
    xSql = xSql & "   ON TMP_食材.企業CD=TMP_棚卸前振替出庫.企業CD AND TMP_食材.企業食材CD=TMP_棚卸前振替出庫.企業食材CD"
    xSql = xSql & " LEFT JOIN (SELECT 企業CD,企業食材CD,SUM(振替数量) 移動入庫数,SUM(振替金額) 移動入庫金額 FROM G_振替F"
    xSql = xSql & "            WHERE 企業CD=" & apTenpoTbl(COL_KIGYOCD, apintIdx)
    xSql = xSql & "              AND 振替先店舗CD=" & apTenpoTbl(COL_TENPOCD, apintIdx)
    xSql = xSql & "              AND 振替先部門CD=" & apstrCsvData(CT_BUMON, vRowIdx)
    xSql = xSql & "              AND 企業食材CD='" & apstrCsvData(CT_SYOKU, vRowIdx) & "'"
    If vFromDay = "" Then
        xSql = xSql & "          AND 振替日 > '" & apstrCsvData(CT_NENGAPPI, vRowIdx) & "'"
    Else
        xSql = xSql & "          AND 振替日 > '" & vFromDay & "'"
        xSql = xSql & "          AND 振替日 <= '" & apstrCsvData(CT_NENGAPPI, vRowIdx) & "'"
    End If
    xSql = xSql & "             GROUP BY 企業CD,企業食材CD) TMP_棚卸前振替入庫"
    xSql = xSql & "   ON TMP_食材.企業CD=TMP_棚卸前振替入庫.企業CD AND TMP_食材.企業食材CD=TMP_棚卸前振替入庫.企業食材CD"
    xSql = xSql & " LEFT JOIN (SELECT 企業CD,企業食材CD,SUM(出庫数量) 出庫数,SUM(出庫金額) 出庫金額 FROM G_出庫F"
    xSql = xSql & "            WHERE 企業CD=" & apTenpoTbl(COL_KIGYOCD, apintIdx)
    xSql = xSql & "              AND 店舗CD=" & apTenpoTbl(COL_TENPOCD, apintIdx)
    xSql = xSql & "              AND 部門CD=" & apstrCsvData(CT_BUMON, vRowIdx)
    xSql = xSql & "              AND 企業食材CD='" & apstrCsvData(CT_SYOKU, vRowIdx) & "'"
    If vFromDay = "" Then
        xSql = xSql & "          AND 出庫日 > '" & apstrCsvData(CT_NENGAPPI, vRowIdx) & "'"
    Else
        xSql = xSql & "          AND 出庫日 > '" & vFromDay & "'"
        xSql = xSql & "          AND 出庫日 <= '" & apstrCsvData(CT_NENGAPPI, vRowIdx) & "'"
    End If
    xSql = xSql & "             GROUP BY 企業CD,企業食材CD) TMP_棚卸前出庫"
    xSql = xSql & "   ON TMP_食材.企業CD=TMP_棚卸前出庫.企業CD AND TMP_食材.企業食材CD=TMP_棚卸前出庫.企業食材CD"
    xSql = xSql & " LEFT JOIN (SELECT 企業CD,企業食材CD,SUM(廃棄数量) 廃棄数,SUM(廃棄金額) 廃棄金額 FROM G_食材廃棄F"
    xSql = xSql & "            WHERE 企業CD=" & apTenpoTbl(COL_KIGYOCD, apintIdx)
    xSql = xSql & "              AND 店舗CD=" & apTenpoTbl(COL_TENPOCD, apintIdx)
    xSql = xSql & "              AND 部門CD=" & apstrCsvData(CT_BUMON, vRowIdx)
    xSql = xSql & "              AND 企業食材CD='" & apstrCsvData(CT_SYOKU, vRowIdx) & "'"
    If vFromDay = "" Then
        xSql = xSql & "          AND 廃棄日 > '" & apstrCsvData(CT_NENGAPPI, vRowIdx) & "'"
    Else
        xSql = xSql & "          AND 廃棄日 > '" & vFromDay & "'"
        xSql = xSql & "          AND 廃棄日 <= '" & apstrCsvData(CT_NENGAPPI, vRowIdx) & "'"
    End If
    xSql = xSql & "             GROUP BY 企業CD,企業食材CD) TMP_棚卸前廃棄"
    xSql = xSql & "   ON TMP_食材.企業CD=TMP_棚卸前廃棄.企業CD AND TMP_食材.企業食材CD=TMP_棚卸前廃棄.企業食材CD"
    xSql = xSql & " LEFT JOIN (SELECT WK_HF.企業CD,企業食材CD"
    xSql = xSql & "           ,SUM(CASE WHEN 伝票区分=1 THEN -仕入数量 ELSE 仕入数量 END) 仕入数量"
    xSql = xSql & "           ,SUM(CASE WHEN 伝票区分=1 THEN -店舗仕入金額 ELSE 店舗仕入金額 END) 仕入金額"
    xSql = xSql & "            FROM (SELECT 企業CD,店舗CD,部門CD,伝票区分,企業伝票番号 FROM S_仕入伝票HF"
    xSql = xSql & "                  WHERE 企業CD=" & apTenpoTbl(COL_KIGYOCD, apintIdx)
    xSql = xSql & "                    AND 店舗CD=" & apTenpoTbl(COL_TENPOCD, apintIdx)
    xSql = xSql & "                    AND 部門CD=" & apstrCsvData(CT_BUMON, vRowIdx)
    If vFromDay = "" Then
        xSql = xSql & "                AND 精算仕入日 > '" & apstrCsvData(CT_NENGAPPI, vRowIdx) & "'"
    Else
        xSql = xSql & "                AND 精算仕入日 > '" & vFromDay & "'"
        xSql = xSql & "                AND 精算仕入日 <= '" & apstrCsvData(CT_NENGAPPI, vRowIdx) & "'"
    End If
    xSql = xSql & "            ) WK_HF"
    xSql = xSql & "            INNER JOIN S_仕入伝票MF"
    xSql = xSql & "               ON WK_HF.企業CD=S_仕入伝票MF.企業CD AND WK_HF.企業伝票番号=S_仕入伝票MF.企業伝票番号"
    xSql = xSql & "            GROUP BY WK_HF.企業CD,企業食材CD) TMP_棚卸前仕入"
    xSql = xSql & "   ON TMP_食材.企業CD=TMP_棚卸前仕入.企業CD AND TMP_食材.企業食材CD=TMP_棚卸前仕入.企業食材CD"
    xSql = xSql & " LEFT JOIN (SELECT * FROM G_在庫F"
    xSql = xSql & "            WHERE 企業CD=" & apTenpoTbl(COL_KIGYOCD, apintIdx)
    xSql = xSql & "              AND 店舗CD=" & apTenpoTbl(COL_TENPOCD, apintIdx)
    xSql = xSql & "              AND 部門CD=" & apstrCsvData(CT_BUMON, vRowIdx)
    xSql = xSql & "            ) TMP_在庫"
    xSql = xSql & "   ON TMP_食材.企業CD=TMP_在庫.企業CD"
    xSql = xSql & "  AND TMP_食材.企業食材CD=TMP_在庫.企業食材CD"
    Select Case cDaoSel2Mem(xSql, xTempTbl())
    Case SQL_SUCCESS
        '理論在庫数=棚卸数+移動入庫数+仕入入庫数-移動出庫数-出庫数-廃棄数
        xRiron = CCur(xTempTbl(6, 0)) + CCur(xTempTbl(8, 0)) - CCur(xTempTbl(0, 0)) - CCur(xTempTbl(2, 0)) - CCur(xTempTbl(4, 0))
        xRironKin = CCur(xTempTbl(7, 0)) + CCur(xTempTbl(9, 0)) - CCur(xTempTbl(1, 0)) - CCur(xTempTbl(3, 0)) - CCur(xTempTbl(5, 0))
        xTanasu = CCur(xTempTbl(10, 0))
        xTanaKin = CCur(xTempTbl(11, 0))
    Case SQL_DATA_NONE
    '本来ないはず？！
        dbErrDescription = "食材マスタ【" & apstrCsvData(CT_SYOKU, vRowIdx) & "】が削除されています"
        GoTo ErrProc
    Case SQL_NG
        GoTo ErrProc
    End Select
    
    If vFlg = 0 Then
        
        '棚卸日<=翌締日
        If apstrCsvData(CT_NENGAPPI, vRowIdx) <= apstrYokuShimebi Then
            vFlg = 1   '当月
        Else
            vFlg = 2   '翌月
        End If
        
        xSql = "INSERT INTO G_在庫F ("
        xSql = xSql & " 企業CD"
        xSql = xSql & ",店舗CD"
        xSql = xSql & ",部門CD"
        xSql = xSql & ",企業食材CD"
        xSql = xSql & ",年月"
        xSql = xSql & ",現在庫数"
        xSql = xSql & ",現在庫金額"
        xSql = xSql & ",現移動平均単価"
        If vFlg = 1 Then
            xSql = xSql & ",当月棚卸出庫数"
            xSql = xSql & ",当月棚卸出庫金額"
            xSql = xSql & ",当月末棚卸数"
            xSql = xSql & ",当月末棚卸金額"
        Else
            xSql = xSql & ",翌月棚卸出庫数"
            xSql = xSql & ",翌月棚卸出庫金額"
            xSql = xSql & ",翌月末棚卸数"
            xSql = xSql & ",翌月末棚卸金額"
        End If
        xSql = xSql & ",当月末最終仕入単価"
        xSql = xSql & ",当月末本部最終仕入単価"
        xSql = xSql & ",翌月末最終仕入単価"
        xSql = xSql & ",翌月末本部最終仕入単価"
        xSql = xSql & ",ﾕｰｻﾞID"
        xSql = xSql & ",更新日付"
        xSql = xSql & ") VALUES ("
        xSql = xSql & apTenpoTbl(COL_KIGYOCD, apintIdx)
        xSql = xSql & "," & apTenpoTbl(COL_TENPOCD, apintIdx)
        xSql = xSql & "," & apstrCsvData(CT_BUMON, vRowIdx)
        xSql = xSql & ",'" & apstrCsvData(CT_SYOKU, vRowIdx) & "'"
        xSql = xSql & ",'" & apNengetu & "'"
        xSql = xSql & "," & xRiron + CCur(apstrCsvData(CT_TANASU, vRowIdx))                  '現在庫
        xSql = xSql & "," & xRironKin + Round2(CCur(apstrCsvData(CT_TANAKIN, vRowIdx)), 0)   '現在庫金額
        xSql = xSql & "," & apstrCsvData(CT_TANATANKA, vRowIdx)                              '現移動平均単価
        xSql = xSql & "," & -apstrCsvData(CT_TANASU, vRowIdx)                     '棚卸出庫数
        xSql = xSql & "," & -Round2(CCur(apstrCsvData(CT_TANAKIN, vRowIdx)), 0)   '棚卸出庫金額
        xSql = xSql & "," & apstrCsvData(CT_TANASU, vRowIdx)                      '月末棚卸数
        xSql = xSql & "," & Round2(CCur(apstrCsvData(CT_TANAKIN, vRowIdx)), 0)    '月末棚卸金額
        xSql = xSql & "," & apstrCsvData(CT_TANATANKA, vRowIdx)                   '最終仕入単価
        xSql = xSql & "," & apcurHonbuTanka                                       '最終本部仕入単価
        xSql = xSql & "," & apstrCsvData(CT_TANATANKA, vRowIdx)                   '最終仕入単価
        xSql = xSql & "," & apcurHonbuTanka                                       '最終本部仕入単価
        xSql = xSql & ",'gap690'"
        xSql = xSql & ",'" & Format(Now, "yyyy/mm/dd hh:nn:ss") & "'"
        xSql = xSql & ")"

    Else
        'G_在庫F更新
        xSql = " UPDATE G_在庫F SET"
        If vFromDay = "" Then
            xSql = xSql & " 現在庫数=" & xRiron + CCur(apstrCsvData(CT_TANASU, vRowIdx))
            xSql = xSql & ",現在庫金額=" & xRironKin + CCur(Round2(CCur(apstrCsvData(7, vRowIdx)) * CCur(apstrCsvData(CT_TANASU, vRowIdx)), 0))
            If vFlg = 1 Then
                xSql = xSql & ",当月棚卸出庫数=前月末棚卸数+当月仕入入庫数+当月移動入庫数+当月本部移動入庫数-当月移動出庫数-当月入力出庫数-当月売上出庫数-当月ﾒﾆｭｰ廃棄数-当月食材廃棄数-(" & (xRiron + CCur(apstrCsvData(CT_TANASU, vRowIdx))) & ")"
                xSql = xSql & "                            +翌月仕入入庫数+翌月移動入庫数+翌月本部移動入庫数-翌月移動出庫数-翌月入力出庫数-翌月入力出庫数-翌月ﾒﾆｭｰ廃棄数-翌月食材廃棄数 "
                xSql = xSql & ",当月棚卸出庫金額=前月末棚卸金額+当月仕入入庫金額+当月移動入庫金額+当月本部移動入庫金額-当月移動出庫金額-当月入力出庫金額-当月売上出庫金額-当月ﾒﾆｭｰ廃棄金額-当月食材廃棄金額-(" & (xRironKin + CCur(Round2(CCur(apstrCsvData(CT_TANATANKA, vRowIdx)) * CCur(apstrCsvData(CT_TANASU, vRowIdx)), 0))) & ")"
                xSql = xSql & "                                +翌月仕入入庫金額+翌月本部移動入庫金額+翌月移動入庫金額-翌月移動出庫金額-翌月入力出庫金額-翌月入力出庫金額-翌月ﾒﾆｭｰ廃棄金額-翌月食材廃棄金額"
                xSql = xSql & ",当月末棚卸数=" & CCur(apstrCsvData(CT_TANASU, vRowIdx))
                xSql = xSql & ",当月末棚卸金額=" & Round2(CCur(apstrCsvData(CT_TANATANKA, vRowIdx)) * CCur(apstrCsvData(CT_TANASU, vRowIdx)), 0)
            Else
                xSql = xSql & ",翌月棚卸出庫数=前月末棚卸数+当月仕入入庫数+当月移動入庫数+当月本部移動入庫数-当月移動出庫数-当月入力出庫数-当月売上出庫数-当月ﾒﾆｭｰ廃棄数-当月食材廃棄数-当月棚卸出庫数+翌月仕入入庫数+翌月移動入庫数+翌月本部移動入庫数-翌月移動出庫数-翌月入力出庫数-翌月売上出庫数-翌月ﾒﾆｭｰ廃棄数-翌月食材廃棄数-(" & (xRiron + CCur(apstrCsvData(CT_TANASU, vRowIdx))) & ")"
                xSql = xSql & ",翌月棚卸出庫金額=前月末棚卸金額+当月仕入入庫金額+当月移動入庫金額+当月本部移動入庫金額-当月移動出庫金額-当月入力出庫金額-当月売上出庫金額-当月ﾒﾆｭｰ廃棄金額-当月食材廃棄金額-当月棚卸出庫金額+翌月仕入入庫金額+翌月移動入庫金額+翌月本部移動入庫金額-翌月移動出庫金額-翌月入力出庫金額-翌月売上出庫金額-翌月ﾒﾆｭｰ廃棄金額-翌月食材廃棄金額-(" & (xRironKin + CCur(Round2(CCur(apstrCsvData(CT_TANATANKA, vRowIdx)) * CCur(apstrCsvData(CT_TANASU, vRowIdx)), 0))) & ")"
                xSql = xSql & ",翌月末棚卸数=" & CCur(apstrCsvData(CT_TANASU, vRowIdx))
                xSql = xSql & ",翌月末棚卸金額=" & Round2(CCur(apstrCsvData(CT_TANATANKA, vRowIdx)) * CCur(apstrCsvData(CT_TANASU, vRowIdx)), 0)
            End If
        Else
            xSql = xSql & " 翌月棚卸出庫数=翌月棚卸出庫数-前月末棚卸数-(" & (xRiron - (CCur(apstrCsvData(CT_TANASU, vRowIdx)) + xTanasu)) & ")"
            xSql = xSql & ",翌月棚卸出庫金額=翌月棚卸出庫金額-前月末棚卸金額-(" & (xRironKin - (CCur(Round2(CCur(apstrCsvData(CT_TANATANKA, vRowIdx)) * CCur(apstrCsvData(CT_TANASU, vRowIdx)), 0)) + xTanaKin)) & ")"
            xSql = xSql & ",当月棚卸出庫数=前月末棚卸数+(" & (xRiron - CCur(apstrCsvData(CT_TANASU, vRowIdx))) & ")"
            xSql = xSql & ",当月棚卸出庫金額=前月末棚卸金額+(" & (xRironKin - CCur(Round2(CCur(apstrCsvData(CT_TANATANKA, vRowIdx)) * CCur(apstrCsvData(CT_TANASU, vRowIdx)), 0))) & ")"
            xSql = xSql & ",当月末棚卸数=" & CCur(apstrCsvData(CT_TANASU, vRowIdx))
            xSql = xSql & ",当月末棚卸金額=" & Round2(CCur(apstrCsvData(CT_TANATANKA, vRowIdx)) * CCur(apstrCsvData(CT_TANASU, vRowIdx)), 0)
        End If
        xSql = xSql & ",ﾕｰｻﾞID='gap690'"
        xSql = xSql & ",更新日付='" & Format(Now, "yyyy/mm/dd hh:nn:ss") & "'"
        xSql = xSql & " WHERE 企業CD = " & apTenpoTbl(COL_KIGYOCD, apintIdx)
        xSql = xSql & "   AND 店舗CD = " & apTenpoTbl(COL_TENPOCD, apintIdx)
        xSql = xSql & "   AND 部門CD = " & apstrCsvData(CT_BUMON, vRowIdx)
        xSql = xSql & "   AND 企業食材CD = '" & apstrCsvData(CT_SYOKU, vRowIdx) & "'"
    End If
    
    adoConn.Execute xSql
        
afZaikoDataUpd = True
    
Exit Function

ErrProc:
    'ﾛｰﾙﾊﾞｯｸ
    adoConn.RollbackTrans
    If dbErrDescription = "" Then
        dbErrDescription = Err.Description
    End If
    Call csPutLog("afZaikoDataUpd", dbErrDescription, "Err_gap690")

End Function

Private Function afTanaoroshiUpd() As Boolean
'************************************************************************
'*  関数名　　: afTanaoroshiUpd()
'*  機能概要　: G_棚卸F 登録・更新
'*  引数　　　: なし
'*  戻り値　　: true 成功  false 失敗
'*  備考　　　:
'*  更新履歴　: 2007/11/26 新規作成  by 大庭
'************************************************************************
Dim xRowIdx As Long
Dim xColIdx As Long
Dim xSql As String
Dim xQuot As String
Dim xComma As String

afTanaoroshiUpd = False

On Error GoTo ErrProc

          
    'ﾜｰｸﾃｰﾌﾞﾙからﾃﾞｰﾀ抽出
    xSql = "select * from WG_棚卸F"
    
    Select Case cDaoSel2Mem(xSql, apstrCsvData())
    Case SQL_NG           'ｴﾗｰ
        GoTo ErrProc
    Case SQL_DATA_NONE
        afTanaoroshiUpd = True
        Exit Function
    End Select
        
        
    'Key項目にてDelete
    For xRowIdx = 0 To UBound(apstrCsvData, 2)
        
        xSql = "delete from G_棚卸F "
        xSql = xSql & "where 企業CD=" & apstrCsvData(CT_KIGYO, xRowIdx)
        xSql = xSql & "  and 店舗CD=" & apstrCsvData(CT_TENPO, xRowIdx)
        xSql = xSql & "  and 部門CD=" & apstrCsvData(CT_BUMON, xRowIdx)
        xSql = xSql & "  and 年月日='" & apstrCsvData(CT_NENGAPPI, xRowIdx) & "'"
        xSql = xSql & "  and 企業食材CD='" & apstrCsvData(CT_SYOKU, xRowIdx) & "'"
        
        'SQL実行
        adoConn.Execute xSql

        xSql = "insert into G_棚卸F values ("
        For xColIdx = 0 To UBound(apstrCsvData, 1)
        
            'シングルクォートでくくるか？
            Select Case xColIdx
            Case 3, 4, 8, 9
                xQuot = "'"   '文字列
            Case Else
                xQuot = ""    '数値
            End Select
            
            'カンマ
            If xColIdx <> UBound(apstrCsvData, 1) Then
                xComma = ","  '最終行以外
            Else
                xComma = ")"  '最終行
            End If
            
            xSql = xSql & xQuot & Replace(Replace(apstrCsvData(xColIdx, xRowIdx), "'", "''"), "++CrLf", Chr(13) & Chr(10)) & xQuot & xComma

        Next
    
        'SQL実行
        adoConn.Execute xSql
    
    Next

    
afTanaoroshiUpd = True

Exit Function

'===== 異常処理 =====
ErrProc:
    'ﾛｰﾙﾊﾞｯｸ
    adoConn.RollbackTrans
    If dbErrDescription = "" Then
        dbErrDescription = Err.Description
    End If
    Call csPutLog("afTanaoroshiUpd", dbErrDescription, "Err_gap690")
End Function

Private Function afChukanTanaUpd()
'************************************************************************
'*  関数名　　: afChukanTanaUpd()
'*  機能概要　: G_中間棚卸Fの更新
'*  引数　　　: なし
'*  戻り値　　: true 成功  false 失敗
'*  備考　　　:
'*  更新履歴  : 2009/03/15 Rev 9.3.15 複数棚卸単位対応 by 大庭
'************************************************************************
Dim xSql As String
Dim xRowIdx As Long
Dim xColIdx As Long
Dim xQuot As String
Dim xComma As String
Dim xCnt As Integer
Dim xTemp() As String

    afChukanTanaUpd = False

On Error GoTo ErrProc
    

    'CSVﾌｧｲﾙがある場合のみ処理
    If Dir(apTenpoTbl(COL_PATH, apintIdx) & "G_中間棚卸F.csv") <> "" Then
            
           
        'CSV → 配列
        If afCsvToArray("G_中間棚卸F.csv") = False Then Exit Function

        'ﾜｰｸDELETE
        xSql = "DELETE FROM WG_中間棚卸F "
        xSql = xSql & "WHERE SESSIONID='' AND 作成日時=''"

        'SQL実行
        adoConn.Execute xSql
    

        For xRowIdx = 0 To UBound(apstrCsvData, 2)
            
            '１行ずつﾜｰｸにINSERT
            xSql = "INSERT INTO WG_中間棚卸F (SESSIONID,作成日時,企業CD,店舗CD,部門CD,年月日,"
            xSql = xSql & "企業食材CD,棚卸数,棚卸金額,棚卸単価,変換倍率,単位CD,ﾕｰｻﾞID,更新日付) values ("
            xSql = xSql & "'','',"
            For xColIdx = 0 To UBound(apstrCsvData, 1)
                
                'カンマ
                If xColIdx <> UBound(apstrCsvData, 1) Then
                    xComma = ","  '最終行以外
                Else
                    xComma = ")"  '最終行
                End If
                
                'シングルクォートでくくるか？
                Select Case xColIdx
                Case 3, 4, 10, 11
                    xQuot = "'"   '文字列
                Case Else
                    xQuot = ""    '数値
                End Select
                
                xSql = xSql & xQuot & Replace(Replace(apstrCsvData(xColIdx, xRowIdx), "'", "''"), "++CrLf", Chr(13) & Chr(10)) & xQuot & xComma
    
            Next
        
            'SQL実行
            adoConn.Execute xSql
        
        Next
        
        '今回変更分を抽出
        xSql = "SELECT WG_中間棚卸F.企業CD,WG_中間棚卸F.店舗CD,WG_中間棚卸F.部門CD,WG_中間棚卸F.年月日,WG_中間棚卸F.企業食材CD "
        xSql = xSql & "FROM WG_中間棚卸F "
        xSql = xSql & "left join WG_棚卸F G_棚卸F "
        xSql = xSql & "  on  G_棚卸F.企業CD=WG_中間棚卸F.企業CD"
        xSql = xSql & "  and G_棚卸F.店舗CD=WG_中間棚卸F.店舗CD"
        xSql = xSql & "  and G_棚卸F.部門CD=WG_中間棚卸F.部門CD"
        xSql = xSql & "  and G_棚卸F.年月日=WG_中間棚卸F.年月日"
        xSql = xSql & "  and G_棚卸F.企業食材CD=WG_中間棚卸F.企業食材CD "
        xSql = xSql & "WHERE SESSIONID='' and 作成日時='' "
        xSql = xSql & "  and G_棚卸F.企業CD is not null"  '棚卸対象外を除く
        
        Select Case cDaoSel2Mem(xSql, xTemp())
        Case SQL_NG           'ｴﾗｰ
           GoTo ErrProc
           
        Case SQL_DATA_NONE    'ﾃﾞｰﾀ無し
        
        Case SQL_SUCCESS
        
            '今回挿入分の食材の G_中間棚卸FをDELETE
            For xRowIdx = 0 To UBound(xTemp, 2)
        
                xSql = "DELETE FROM G_中間棚卸F "
                xSql = xSql & "WHERE 企業CD=" & xTemp(0, xRowIdx)
                xSql = xSql & "  AND 店舗CD=" & xTemp(1, xRowIdx)
                xSql = xSql & "  AND 部門CD=" & xTemp(2, xRowIdx)
                xSql = xSql & "  AND 年月日='" & xTemp(3, xRowIdx) & "'"
                xSql = xSql & "  AND 企業食材CD='" & xTemp(4, xRowIdx) & "'"
                
                'SQL実行
                adoConn.Execute xSql
            
            Next
            
            'G_中間棚卸F INSERT
            xSql = "INSERT INTO G_中間棚卸F (企業CD,店舗CD,部門CD,年月日,"
            xSql = xSql & "企業食材CD,棚卸数,棚卸金額,棚卸単価,変換倍率,単位CD,ﾕｰｻﾞID,更新日付) "
            xSql = xSql & "select WG_中間棚卸f.企業CD,WG_中間棚卸f.店舗CD,WG_中間棚卸f.部門CD,"
            xSql = xSql & "WG_中間棚卸f.年月日,WG_中間棚卸f.企業食材CD,WG_中間棚卸f.棚卸数,"
            xSql = xSql & "round(G_棚卸F.棚卸単価/WG_中間棚卸f.変換倍率*WG_中間棚卸f.棚卸数,0) 棚卸金額,"
            xSql = xSql & "G_棚卸F.棚卸単価/WG_中間棚卸f.変換倍率 棚卸単価,"
            xSql = xSql & "WG_中間棚卸f.変換倍率 , WG_中間棚卸f.単位CD,"
            xSql = xSql & "WG_中間棚卸f.ﾕｰｻﾞID,WG_中間棚卸f.更新日付 "
            xSql = xSql & "from WG_中間棚卸f "
            xSql = xSql & "left join WG_棚卸F G_棚卸F "
            xSql = xSql & "  on  G_棚卸F.企業CD=WG_中間棚卸F.企業CD"
            xSql = xSql & "  and G_棚卸F.店舗CD=WG_中間棚卸F.店舗CD"
            xSql = xSql & "  and G_棚卸F.部門CD=WG_中間棚卸F.部門CD"
            xSql = xSql & "  and G_棚卸F.年月日=WG_中間棚卸F.年月日"
            xSql = xSql & "  and G_棚卸F.企業食材CD=WG_中間棚卸F.企業食材CD "
            xSql = xSql & "WHERE SESSIONID='' and 作成日時='' "
            xSql = xSql & "  and G_棚卸F.企業CD is not null"  '棚卸対象外を除く
            
            'SQL実行
            adoConn.Execute xSql, xCnt
         
        
        End Select
        
    End If
    
    afChukanTanaUpd = True
    
Exit Function

'===== 異常処理 =====
ErrProc:
    'ﾛｰﾙﾊﾞｯｸ
    adoConn.RollbackTrans
    If dbErrDescription = "" Then
        dbErrDescription = Err.Description
    End If
    Call csPutLog("afChukanTanaUpd", dbErrDescription, "Err_gap690")

End Function

Private Function afKintaiUpd()
'************************************************************************
'*  関数名　　: afKintaiUpd()
'*  機能概要　: B_勤怠F 登録・更新
'*  引数　　　: なし
'*  戻り値　　: true 成功  false 失敗
'*  備考　　　:
'*  更新履歴　: 2007/11/26 新規作成  by 大庭
'************************************************************************
Dim xRowIdx As Long
Dim xColIdx As Long
Dim xSql As String
Dim xKintaiTbl() As String

Dim xQuot As String
Dim xComma As String

afKintaiUpd = False

On Error GoTo ErrProc

    'CSVﾌｧｲﾙがある場合のみ処理
    If Dir(apTenpoTbl(COL_PATH, apintIdx) & "B_勤怠F.csv") <> "" Then
            
        'トランザクション開始
        adoConn.BeginTrans
           
        'CSV → 配列
        If afCsvToArray("B_勤怠F.csv") = False Then Exit Function

        'Key項目にてDelete
        For xRowIdx = 0 To UBound(apstrCsvData, 2)
       
            xSql = "select 更新日付 from B_勤怠F "
            xSql = xSql & "where 企業CD=" & apstrCsvData(0, xRowIdx)
            xSql = xSql & "  and 社員CD=" & apstrCsvData(1, xRowIdx)
            xSql = xSql & "  and 年月日='" & apstrCsvData(2, xRowIdx) & "'"
           
            Select Case cDaoSel2Mem(xSql, xKintaiTbl())
            Case SQL_NG           'ｴﾗｰ
                GoTo ErrProc
                
                
            Case SQL_DATA_NONE    'ﾃﾞｰﾀ無し
                
                'insert
                xSql = "insert into B_勤怠F values ("
                For xColIdx = 0 To UBound(apstrCsvData, 1)
                    
                    'シングルクォートでくくるか？
                     Select Case xColIdx
                     Case 2, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 19, 20, 21, 48, 49, 50
                         xQuot = "'"   '文字列
                     Case Else
                         xQuot = ""    '数値
                     End Select
                
                     'カンマ
                     If xColIdx <> UBound(apstrCsvData, 1) Then
                         xComma = ","  '最終行以外
                     Else
                         xComma = ")"  '最終行
                     End If
                     
                     xSql = xSql & xQuot & Replace(Replace(apstrCsvData(xColIdx, xRowIdx), "'", "''"), "++CrLf", Chr(13) & Chr(10)) & xQuot & xComma
                                        
                Next
                
                'SQL実行
                adoConn.Execute xSql
                    
                    
            Case SQL_SUCCESS      'ﾃﾞｰﾀ有り
            
                '更新日が既存のﾃﾞｰﾀより新しい場合のみ更新
                If xKintaiTbl(0, 0) < apstrCsvData(50, xRowIdx) Then
                    
                    'delete
                    xSql = "delete from B_勤怠F "
                    xSql = xSql & "where 企業CD=" & apstrCsvData(0, xRowIdx)
                    xSql = xSql & "  and 社員CD=" & apstrCsvData(1, xRowIdx)
                    xSql = xSql & "  and 年月日='" & apstrCsvData(2, xRowIdx) & "'"
                    
                    'SQL実行
                    adoConn.Execute xSql
                    
                    'insert
                    xSql = "insert into B_勤怠F values ("
                    For xColIdx = 0 To UBound(apstrCsvData, 1)
                    
                        'シングルクォートでくくるか？
                        Select Case xColIdx
                        Case 2, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 19, 20, 21, 48, 49, 50
                            xQuot = "'"   '文字列
                        Case Else
                            xQuot = ""    '数値
                        End Select
                        
                        'カンマ
                        If xColIdx <> UBound(apstrCsvData, 1) Then
                            xComma = ","  '最終行以外
                        Else
                            xComma = ")"  '最終行
                        End If
                        
                        xSql = xSql & xQuot & Replace(Replace(apstrCsvData(xColIdx, xRowIdx), "'", "''"), "++CrLf", Chr(13) & Chr(10)) & xQuot & xComma
                      
                    Next
            
                    'SQL実行
                    adoConn.Execute xSql
                    
                End If
            End Select
           
        Next
        
        'ｺﾐｯﾄ
        adoConn.CommitTrans
 
    End If
    
afKintaiUpd = True

Exit Function

'===== 異常処理 =====
ErrProc:
    'ﾛｰﾙﾊﾞｯｸ
    adoConn.RollbackTrans
    If dbErrDescription = "" Then
        dbErrDescription = Err.Description
    End If
    Call csPutLog("afKintaiUpd", dbErrDescription, "Err_gap690")

End Function


Private Function afInsLogF()
'************************************************************************
'*  関数名　　: afInsLogF()
'*  機能概要　: 各ﾛｸﾞﾌｧｲﾙからL_宅配ｼｽﾃﾑ操作ﾛｸﾞに登録
'*  引数　　　: なし
'*  戻り値　　: true 成功  false 失敗
'*  備考　　　:
'*  更新履歴　: 2007/11/26 新規作成  by 大庭
'************************************************************************
Dim xSql As String
Dim xIdx As Long
Dim xRowIdx As Long
Dim xColIdx As Long
Dim xFile As File
Dim xLogNm() As String
Dim xblnFlg As Boolean
Dim xTranFlg As Boolean

Dim xComma As String

afInsLogF = False
xTranFlg = False

On Error Resume Next


    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afInsLogF", "L_宅配ｼｽﾃﾑ操作ﾛｸﾞ登録", "gap690", CInt(agLogFlg))

    'FileSystemObjectの新しいインスタンスを生成する
    Dim xFso As FileSystemObject
    Set xFso = New FileSystemObject

    'Folder オブジェクトを取得する
    Dim xFolder As Folder
    Set xFolder = xFso.GetFolder(apTenpoTbl(COL_PATH, apintIdx))

    'logﾌｧｲﾙ名(ｴﾗｰﾛｸﾞは除く)を配列に保存
    xIdx = 0
    xblnFlg = False
    For Each xFile In xFolder.Files
        If Mid(xFile.Path, Len(xFile.Path) - 18, 7) = "sys_del" And Right(xFile.Path, 3) = "log" Then
            ReDim Preserve xLogNm(xIdx)
            xLogNm(xIdx) = Right(xFile.Path, 22)
            xblnFlg = True
            xIdx = xIdx + 1
        End If
    Next xFile

    '参照を解放
    Set xFso = Nothing
    Set xFolder = Nothing
    Set xFile = Nothing
    
    If xblnFlg = True Then
        
        'ﾛｸﾞﾌｧｲﾙの数分ﾙｰﾌﾟ
        For xIdx = 0 To UBound(xLogNm)
            'CSV → 配列
            If afCsvToArray(xLogNm(xIdx)) = False Then Exit Function
            
            'トランザクション開始
            adoConn.BeginTrans
                    
            xTranFlg = True

            xSql = "delete from L_宅配ｼｽﾃﾑ操作ﾛｸﾞ "
            xSql = xSql & "where 企業CD=" & apTenpoTbl(COL_KIGYOCD, apintIdx)
            xSql = xSql & "  and 店舗CD=" & apTenpoTbl(COL_TENPOCD, apintIdx)
            xSql = xSql & "  and ﾛｸﾞ名称='" & Left(xLogNm(xIdx), 18) & "'"

            'SQL実行
            adoConn.Execute xSql

            '１行ずつINSERT
            For xRowIdx = 1 To UBound(apstrCsvData, 2)
                
                xSql = "insert into L_宅配ｼｽﾃﾑ操作ﾛｸﾞ ("
                xSql = xSql & "企業CD,店舗CD,ﾛｸﾞ名称,ProgramID,日付,時間,PCIP,"
                xSql = xSql & "処理ID,処理名称,ｱｸｼｮﾝ,担当者,備考"
                xSql = xSql & ") values ("
                xSql = xSql & apTenpoTbl(COL_KIGYOCD, apintIdx) & ","
                xSql = xSql & apTenpoTbl(COL_TENPOCD, apintIdx) & ",'" & Left(xLogNm(xIdx), 18) & "','gap690',"
               
                For xColIdx = 0 To UBound(apstrCsvData, 1)
               
                     'カンマ
                     If xColIdx <> UBound(apstrCsvData, 1) Then
                         xComma = ","  '最終行以外
                     Else
                         xComma = ")"  '最終行
                     End If
                     
                     xSql = xSql & "'" & Replace(Replace(apstrCsvData(xColIdx, xRowIdx), "'", "''"), "++CrLf", Chr(13) & Chr(10)) & "'" & xComma
                      
                Next xColIdx
                
                'SQL実行
                adoConn.Execute xSql
                
                If Err <> 0 Then
                    'エラー時→ﾛｸﾞは吐くが処理続行
                    Call csPutLog("afInsLogF", Err.Description, "Err_gap690")
                End If
                
            Next xRowIdx

            'ｺﾐｯﾄ
            adoConn.CommitTrans
            
        Next xIdx

    End If

afInsLogF = True

'Exit Function

'===== 異常処理 =====
'ErrProc:
'    'ﾛｰﾙﾊﾞｯｸ
'    If xTranFlg = True Then
'        adoConn.RollbackTrans
'    End If
'    If dbErrDescription = "" Then
'        dbErrDescription = Err.Description
'    End If
'    Call csPutLog("afInsLogF", dbErrDescription, "Err_gap690")

End Function


Private Function afDelFiles(ByVal vIdx As Long) As Boolean
'************************************************************************
'* 関数名　　: afDelFiles()
'* 機能概要　: cabﾌｧｲﾙをﾊﾞｯｸｱｯﾌﾟﾌｫﾙﾀﾞに移動,csv,logﾌｧｲﾙの削除
'* 引数　　　: なし
'* 戻り値　　: true 成功  false 失敗
'* 備考　　　:
'* 更新履歴　: 2007/11/26 新規作成  by 大庭
'************************************************************************
Dim xIdx As Integer
Dim xBkupDir As String
Dim xFile As File
Dim xCabNm() As String
Dim xblnFlg As Boolean

afDelFiles = False

On Error GoTo ErrProc
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afDelFiles", "cabﾌｧｲﾙをﾊﾞｯｸｱｯﾌﾟﾌｫﾙﾀﾞに移動・各ﾌｧｲﾙ削除", "gap690", CInt(agLogFlg))
    
    '全csv,logﾌｧｲﾙ削除
    If Dir(apTenpoTbl(COL_PATH, apintIdx) & "*.csv") <> "" Then
        Kill (apTenpoTbl(COL_PATH, apintIdx) & "*.csv")
    End If
    If Dir(apTenpoTbl(COL_PATH, apintIdx) & "*.log") <> "" Then
        Kill (apTenpoTbl(COL_PATH, apintIdx) & "*.log")
    End If
    
    '仕入処理、棚卸処理が完了していない場合は、Cabの移動を行わない
    If apintCabIdoFlg = 1 Then
        afDelFiles = True
        Exit Function
    End If
      
    xBkupDir = apTenpoTbl(COL_PATH, apintIdx) & "bkup"
    
    'ﾊﾞｯｸｱｯﾌﾟﾌｫﾙﾀﾞの存在チェック→なければ作成
    Call cMakeAllDir(xBkupDir)
    
    'cabﾌｧｲﾙをﾊﾞｯｸｱｯﾌﾟﾌｫﾙﾀﾞに移動
    If Dir(xBkupDir & Right(apCabNmTbl(vIdx), 29)) <> "" Then
        Kill (xBkupDir & Right(apCabNmTbl(vIdx), 29))
    End If
    Name apCabNmTbl(vIdx) As xBkupDir & Right(apCabNmTbl(vIdx), 29)
        

    
    'FileSystemObjectの新しいインスタンスを生成する
    Dim xFso As FileSystemObject
    Set xFso = New FileSystemObject

    'Folder オブジェクトを取得する
    Dim xFolder As Folder
    Set xFolder = xFso.GetFolder(xBkupDir)

    'ﾊﾞｯｸｱｯﾌﾟﾌｫﾙﾀﾞ内の全cabﾌｧｲﾙ名を配列に保存
    xIdx = 0
    xblnFlg = False
    For Each xFile In xFolder.Files
        ReDim Preserve xCabNm(xIdx)
        xCabNm(xIdx) = xFile.Path
        xblnFlg = True
        xIdx = xIdx + 1
    Next xFile

    '参照を解放
    Set xFso = Nothing
    Set xFolder = Nothing
    Set xFile = Nothing
    
    'ﾊﾞｯｸｱｯﾌﾟﾌｫﾙﾀﾞ内のcabﾌｧｲﾙの数が、ﾌｧｲﾙ保存数を超えている場合
    If xblnFlg = True Then
        If apCabHozonSu <= UBound(xCabNm) Then
            '超えている数だけ古いほうから削除
            For xIdx = 0 To UBound(xCabNm) - apCabHozonSu
                Kill (xCabNm(xIdx))
            Next
        End If
    End If

afDelFiles = True

Exit Function

'===== 異常処理 =====
ErrProc:
    If dbErrDescription = "" Then
       dbErrDescription = Err.Description
    End If
    Call csPutLog("afDelFiles", dbErrDescription, "Err_gap690")
End Function

Private Function afUpdEndTime() As Boolean
'************************************************************************
'* 関数名　　: afUpdEndTime()
'* 機能概要　: M_宅配ｼｽﾃﾑ管理のﾛｰｶﾙﾃﾞｰﾀ取込時間を更新
'* 引数　　　: なし
'* 戻り値　　: true 成功  false 失敗
'* 備考　　　:
'* 更新履歴　: 2007/11/26 新規作成  by 大庭
'************************************************************************
Dim xSql As String

afUpdEndTime = False

On Error GoTo ErrProc
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afUpdEndTime", "M_宅配ｼｽﾃﾑ管理 ﾛｰｶﾙﾃﾞｰﾀ取込時間更新", "gap690", CInt(agLogFlg))
 
    xSql = "update M_宅配ｼｽﾃﾑ管理 set "
    xSql = xSql & "ﾛｰｶﾙﾃﾞｰﾀ取込時間='" & Format(Now, "yyyy/mm/dd hh:nn:ss") & "' "
    xSql = xSql & "where 企業CD=" & apTenpoTbl(COL_KIGYOCD, apintIdx)
    xSql = xSql & "  and 店舗CD=" & apTenpoTbl(COL_TENPOCD, apintIdx)
 
    'SQL実行
    adoConn.Execute xSql
 
 
afUpdEndTime = True

Exit Function

'===== 異常処理 =====
ErrProc:
    'ﾛｰﾙﾊﾞｯｸ
    'adoConn.RollbackTrans
    If dbErrDescription = "" Then
       dbErrDescription = Err.Description
    End If
    Call csPutLog("afUpdEndTime", dbErrDescription, "Err_gap690")
End Function


Private Function afSetUriagebi(Optional ByVal vMsg As String = "") As Boolean
'************************************************************************
'* 関数名　　: afSetUriagebi()
'* 機能概要　: 対象売上日を配列に格納（L_ﾒｰﾙ用）
'* 引数　　　: なし
'* 戻り値　　: true 成功  false 失敗
'* 備考　　　:
'* 更新履歴　: 2007/11/26 新規作成  by 大庭
'************************************************************************
Dim xSql As String
Dim xDatatbl() As String

afSetUriagebi = False

On Error GoTo ErrProc

    If vMsg <> "" Then
        'cabﾌｧｲﾙ無し
        apstrUriagebiTbl(0, apintIdx) = vMsg
    Else
    
        xSql = "select min(売上日), max(売上日) from WA_日別売上F "
        
        Select Case cDaoSel2Mem(xSql, xDatatbl())
        Case SQL_NG           'ｴﾗｰ
            GoTo ErrProc
        End Select
        
        If apstrUriagebiTbl(0, apintIdx) = "" Then
            '初
            apstrUriagebiTbl(0, apintIdx) = xDatatbl(0, 0)
            apstrUriagebiTbl(1, apintIdx) = xDatatbl(1, 0)
        Else
            '既にﾃﾞｰﾀ有り
            If apstrUriagebiTbl(0, apintIdx) > xDatatbl(0, 0) Then
                apstrUriagebiTbl(0, apintIdx) = xDatatbl(0, 0)
            End If
            If apstrUriagebiTbl(1, apintIdx) < xDatatbl(1, 0) Then
                apstrUriagebiTbl(1, apintIdx) = xDatatbl(1, 0)
            End If
        End If
        
        If apintCabIdoFlg = 1 Then
            apstrUriagebiTbl(2, apintIdx) = " 在庫締処理を行ってください"
        End If
        
        If apintTaisyoGaiFlg = 1 Then
            apstrUriagebiTbl(2, apintIdx) = " 在庫処理期間外のデータがあります"
        End If
                
        If apTankaKeisanKbn = 9 Then
            apstrUriagebiTbl(2, apintIdx) = " 在庫ｺﾝﾄﾛｰﾙﾏｽﾀの登録がありません"
        End If
        
        
    End If

afSetUriagebi = True

Exit Function

'===== 異常処理 =====
ErrProc:
    'ﾛｰﾙﾊﾞｯｸ
    If dbErrDescription = "" Then
       dbErrDescription = Err.Description
    End If
    Call csPutLog("afSetUriagebi", dbErrDescription, "Err_gap690")


End Function

Sub asSetLogData()
'************************************************************************
'* 関数名　　: asSetLogData()
'* 機能概要　: ﾒｯｾｰｼﾞ作成
'* 引数　　　: なし
'* 戻り値　　: なし
'* 備考　　　:
'* 更新履歴　: 2007/11/26 新規作成  by 大庭
'************************************************************************
Dim xIdx As Long
Dim xIdx_S As Long
Dim xstrMail As String
Dim xCnt As Long
Dim xTenpoCnt As Long
Dim xMsg As String
Dim xNoCnt As Long

    On Error GoTo ErrProc

    xCnt = cGetArrayCount2(agstrError)
    xTenpoCnt = cGetArrayCount(apTenpoTbl)
        
    
    Call cDaoGetData("M_ｺﾝﾄﾛｰﾙ", "ASP担当ﾒｰﾙｱﾄﾞﾚｽ", "ID=1", xstrMail)
    
    If xCnt <> 0 Then
        ReDim Preserve agstrLogData(6, xCnt + 4)
        For xIdx = 0 To UBound(agstrLogData, 2)
            agstrLogData(0, xIdx) = "GAP690"   'ﾌﾟﾛｸﾞﾗﾑID
            agstrLogData(1, xIdx) = xstrMail   'ﾒｰﾙｱﾄﾞﾚｽ
            agstrLogData(2, xIdx) = ""         'ﾌｧｲﾙ名
            agstrLogData(3, xIdx) = xIdx       '行番号
            agstrLogData(4, xIdx) = ""         '企業名
            agstrLogData(5, xIdx) = ""         '営業所名
            
            'ﾒｯｾｰｼﾞ
            Select Case xIdx
            Case 0
                agstrLogData(6, xIdx) = "～売上データ取込_異常終了～"   'subject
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
        ReDim Preserve agstrLogData(6, xTenpoCnt + 4)
        For xIdx = 0 To 3
            agstrLogData(0, xIdx) = "GAP690"   'ﾌﾟﾛｸﾞﾗﾑID
            agstrLogData(1, xIdx) = xstrMail   'ﾒｰﾙｱﾄﾞﾚｽ
            agstrLogData(2, xIdx) = ""         'ﾌｧｲﾙ名
            agstrLogData(3, xIdx) = xIdx       '行番号
            agstrLogData(4, xIdx) = ""         '企業名
            agstrLogData(5, xIdx) = ""         '営業所名
            'ﾒｯｾｰｼﾞ
            Select Case xIdx
            Case 0
                agstrLogData(6, xIdx) = "～売上データ取込_結果報告～"   'subject
            Case 1
                agstrLogData(6, xIdx) = "正常終了"
            Case 2
                agstrLogData(6, xIdx) = "処理開始時間：" & apstrStartTime
            Case 3
                agstrLogData(6, xIdx) = "処理終了時間：" & apstrEndTime
                
            End Select
        Next

        For xIdx_S = 0 To xTenpoCnt
            agstrLogData(0, xIdx_S + 4) = "GAP690"   'ﾌﾟﾛｸﾞﾗﾑID
            agstrLogData(1, xIdx_S + 4) = xstrMail   'ﾒｰﾙｱﾄﾞﾚｽ
            agstrLogData(2, xIdx_S + 4) = ""         'ﾌｧｲﾙ名
            agstrLogData(4, xIdx_S + 4) = ""         '企業名
            agstrLogData(5, xIdx_S + 4) = ""         '営業所名
            
            If xIdx_S <> xTenpoCnt Then
                agstrLogData(3, xIdx_S + 4) = xIdx_S + 4 '行番号
                Select Case apstrUriagebiTbl(0, xIdx_S)
                Case ""
                    xMsg = " 売上ﾃﾞｰﾀ無し"
                    xNoCnt = xNoCnt + 1
                Case "cabﾌｧｲﾙ無し"
                    xMsg = " cabﾌｧｲﾙ無し"
                    xNoCnt = xNoCnt + 1
                Case Else
                    xMsg = " (売上日)"
                    If apstrUriagebiTbl(0, xIdx_S) = apstrUriagebiTbl(1, xIdx_S) Then
                        xMsg = xMsg & apstrUriagebiTbl(0, xIdx_S)
                    Else
                        xMsg = xMsg & apstrUriagebiTbl(0, xIdx_S) & "～" & apstrUriagebiTbl(1, xIdx_S)
                    End If
                    If apstrUriagebiTbl(2, xIdx_S) = "" Then
                        xMsg = xMsg & " 済"
                    Else
                        agstrLogData(6, 0) = "～売上データ取込_異常終了～"
                        If Len(agstrLogData(6, 1)) = 4 Then
                           agstrLogData(6, 1) = agstrLogData(6, 1) & " （※在庫処理が未完了の店舗があります）"
                        End If
                        xMsg = xMsg & " " & apstrUriagebiTbl(2, xIdx_S)
                    End If
                End Select
                
                agstrLogData(6, xIdx_S + 4) = "(企業名)" & apTenpoTbl(COL_KIGYOCD, xIdx_S) & ":" & apTenpoTbl(COL_KIGYONM, xIdx_S) & _
                                       " (店舗名)" & apTenpoTbl(COL_TENPOCD, xIdx_S) & ":" & apTenpoTbl(COL_TENPONM, xIdx_S) & xMsg
        
            Else
                agstrLogData(6, xTenpoCnt + 4) = "対象店舗数：" & xTenpoCnt & "件 処理店舗数：" & xTenpoCnt - xNoCnt & "件"
                agstrLogData(3, xTenpoCnt + 4) = 99999      '行番号
            End If
            
        Next
        
    End If
    
Exit Sub

'===== 異常処理 =====
ErrProc:
    'ﾛｰﾙﾊﾞｯｸ
    If dbErrDescription = "" Then
       dbErrDescription = Err.Description
    End If
    Call csPutLog("asSetLogData", dbErrDescription, "Err_gap690")
    
End Sub

Sub asErrorSet(apstrMsg As Variant)
'********************************************************************************
'*  関数名　　: asErrorSet
'*  機能概要　: ｴﾗｰﾒｯｾｰｼﾞｾｯﾄ
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2007/11/26 新規作成  by 大庭
'********************************************************************************
Dim xIdx As Long
    
    xIdx = cGetArrayCount2(agstrError)
    ReDim Preserve agstrError(xIdx)
    agstrError(xIdx) = Replace(apstrMsg, "'", "")
    
End Sub

Private Function afExecuteProcedure() As Boolean
'************************************************************************
'*  関数名　　: afExecuteProcedure
'*  版数　　　: 001
'*  機能概要　: ﾌﾟﾛｼｰｼﾞｬ[PG_売上出庫対象登録]を起動
'*  引数　　　:
'*  戻り値　　: True:処理成功 / False:処理失敗
'*  備考　　　:
'*  更新履歴　: 2013/06/07 新規作成 by 江崎
'************************************************************************
Dim xSql        As String  'SQL文字列
Dim xObjCommand As Variant 'ｺﾏﾝﾄﾞ
Dim xErrCd      As Integer 'ｴﾗｰCD
Dim xDatatbl()  As String  '対象ﾃﾞｰﾀ
Dim xIdx        As Integer 'ｶｳﾝﾀ
Dim xstrLog     As String  'ﾛｸﾞ

On Error GoTo ErrorHandler

    afExecuteProcedure = False
    
    '登録対象データの取得
    xSql = ""
    xSql = xSql & "   SELECT "
    xSql = xSql & "          企業CD"
    xSql = xSql & "         ,店舗CD"
    xSql = xSql & "         ,売上日"
    xSql = xSql & "     FROM WA_日別ﾒﾆｭｰF "
    xSql = xSql & " GROUP BY"
    xSql = xSql & "          企業CD"
    xSql = xSql & "         ,店舗CD"
    xSql = xSql & "         ,売上日"
    
    Select Case cDaoSel2Mem(xSql, xDatatbl())
        Case SQL_NG           'ｴﾗｰ
            GoTo ErrorHandler
    End Select
    
    'ストアド実行
    For xIdx = 0 To UBound(xDatatbl, 2)
        xstrLog = "ﾌﾟﾛｼｰｼﾞｬ実行"
        xstrLog = xstrLog & "【企業CD】:" & xDatatbl(0, xIdx) & "【店舗CD】:" & xDatatbl(1, xIdx) & "【売上日】:" & xDatatbl(2, xIdx)

        Call csPutLog("afImportUsingWkTbl", xstrLog, "gap690", CInt(agLogFlg))
        
        'ｵﾌﾞｼﾞｪｸﾄ生成
        Set xObjCommand = CreateObject("ADODB.Command")
        
        'PG_売上出庫対象登録
        With xObjCommand
            'ｺﾈｸﾄ
            Set .ActiveConnection = adoConn
            'TimeOut時間の設定
            .CommandTimeout = TIME_OUT
            'ｺﾏﾝﾄﾞﾀｲﾌﾟをｽﾄｱﾄﾞに設定
            .CommandType = 4
            'ｽﾄｱﾄﾞ名設定
            .CommandText = "PG_売上出庫対象登録"
            'ﾊﾟﾗﾒｰﾀ設定
            .Parameters.Append .CreateParameter("Return_Value", 3, 4)                                   '結果戻り値
            .Parameters.Append .CreateParameter("intKigyoCd", 3, 1, 8, CLng(xDatatbl(0, xIdx)))         '企業CD
            .Parameters.Append .CreateParameter("intTenpoCd", 3, 1, 4, CLng(xDatatbl(1, xIdx)))         '店舗CD
            .Parameters.Append .CreateParameter("strUriageDate", 200, 1, 10, CStr(xDatatbl(2, xIdx)))   '売上日
            
            '実行
            .Execute
    
        End With
            
        'ｴﾗｰｺｰﾄﾞｾｯﾄ
        xErrCd = xObjCommand.Parameters("Return_Value").Value
    
        'ｴﾗｰﾁｪｯｸ
        If xErrCd <> 0 Then
            xstrLog = "ﾌﾟﾛｼｰｼﾞｬ[PG_売上出庫対象登録]の起動に失敗しました"
            xstrLog = xstrLog & "【企業CD】:" & xDatatbl(0, xIdx) & "【店舗CD】:" & xDatatbl(1, xIdx) & "【売上日】:" & xDatatbl(2, xIdx)
            Call csPutLog("afExecuteProcedure", xstrLog, "Err_gap690")
            Exit Function
        End If

    Next

    afExecuteProcedure = True
    
    Exit Function

'*------------------*
'*   異常終了処理   *
'*------------------*
ErrorHandler:
    If dbErrDescription = "" Then
        dbErrDescription = Replace(Err.Description, "'", "")
    End If
    Call csPutLog("afExecuteProcedure", Err.Description, "Err_gap690")
    
    On Error GoTo 0

End Function

Private Function afBulkInsert(ByVal vTblNm As String, Optional ByVal vWkInsFlg As Boolean = False)
'************************************************************************
'*  関数名　　: afBulkInsert()
'*  機能概要　: BULK INSERT によるデータ登録
'*  引数　　　: vTblNm     処理対象ﾃｰﾌﾞﾙ名
'*      　　　: vWkInsFlg  ﾜｰｸﾃｰﾌﾞﾙ登録判断ﾌﾗｸﾞ
'*  戻り値　　: true 成功  false 失敗
'*  備考　　　:
'*  更新履歴　: Rev 18.3.19 新規作成 by tamura
'************************************************************************
Dim hFso As FileSystemObject
Set hFso = New FileSystemObject

Dim xServerNM    As String  'ｻｰﾊﾞｰ名
Dim xDataBase    As String  'DB名
Dim xSql As String
                     

    afBulkInsert = False
    
    On Error GoTo ErrProc
      
        Call csPutLog("afBulkInsert", "   BULK INSERT：" & vTblNm, "gap690", CInt(agLogFlg))
      
        'ｻｰﾊﾞｰ名
        xServerNM = Trim(INIGetSettingString("SQLSERVER", "SERVER", CurDir & "\CONST.INI"))
        'DB名
        xDataBase = Trim(INIGetSettingString("SQLSERVER", "DATABASE", CurDir & "\CONST.INI"))
        
        'csvﾌｧｲﾙをｻｰﾊﾞｰに移動
        If Dir("\\" & xServerNM & "\d$\" & vTblNm & ".csv") <> "" Then
            Kill ("\\" & xServerNM & "\d$\" & vTblNm & ".csv")
        End If
        Call hFso.MoveFile(apTenpoTbl(COL_PATH, apintIdx) & vTblNm & ".csv", "\\" & xServerNM & "\d$\" & vTblNm & ".csv")
        Set hFso = Nothing
        'ﾜｰｸﾃｰﾌﾞﾙ/実ﾃｰﾌﾞﾙ登録判断
        If vWkInsFlg Then
            xSql = "BULK INSERT " & xDataBase & ".dbo.[W" & vTblNm & "] "
        Else
            xSql = "BULK INSERT " & xDataBase & ".dbo.[" & vTblNm & "] "
        End If
        xSql = xSql & "FROM '\\" & xServerNM & "\d$\" & vTblNm & ".csv' "
        xSql = xSql & " WITH  ( "
        xSql = xSql & " FIELDTERMINATOR = ',',"
        xSql = xSql & " ROWTERMINATOR = '\n' )"
        
        'SQL実行
        adoConn.Execute xSql
        
        If Dir("\\" & xServerNM & "\d$\" & vTblNm & ".csv") <> "" Then
            Kill ("\\" & xServerNM & "\d$\" & vTblNm & ".csv")
        End If
        
    afBulkInsert = True

Exit Function

'===== 異常処理 =====
ErrProc:

    'ﾛｰﾙﾊﾞｯｸ
    adoConn.RollbackTrans
    If dbErrDescription = "" Then
        dbErrDescription = Err.Description
    End If
    Call csPutLog("afBulkInsert", vTblNm & ";" & dbErrDescription, "Err_gap690")
    
End Function

Private Function afBulkInsertNetKihonOld()
'************************************************************************
'*  関数名　　: afBulkInsertNetKihonOld()
'*  機能概要　: BULK INSERT によるデータ登録 (NET_基本情報部)
'*  引数　　　:
'*  戻り値　　: true 成功  false 失敗
'*  備考　　　:
'*  更新履歴　: Rev 21.5.16 No.226 宅配システム 新サイトデータ連携 by tamura
'************************************************************************
Dim hFso As FileSystemObject
Set hFso = New FileSystemObject

Dim xServerNM    As String  'ｻｰﾊﾞｰ名
Dim xDataBase    As String  'DB名
Dim xSql As String
Dim xTblNm       As String  'テーブル名 NET_基本情報部
                     

    afBulkInsertNetKihonOld = False
    
    On Error GoTo ErrProc
      
        Call csPutLog("afBulkInsertNetKihonOld", "   BULK INSERT：NET_基本情報部(旧)", "gap690", CInt(agLogFlg))
        
        'ｻｰﾊﾞｰ名
        xServerNM = Trim(INIGetSettingString("SQLSERVER", "SERVER", CurDir & "\CONST.INI"))
        'DB名
        xDataBase = Trim(INIGetSettingString("SQLSERVER", "DATABASE", CurDir & "\CONST.INI"))
        
        'csvﾌｧｲﾙをｻｰﾊﾞｰに移動
        If Dir("\\" & xServerNM & "\d$\NET_基本情報部.csv") <> "" Then
            Kill ("\\" & xServerNM & "\d$\NET_基本情報部.csv")
        End If
        Call hFso.MoveFile(apTenpoTbl(COL_PATH, apintIdx) & "NET_基本情報部.csv", "\\" & xServerNM & "\d$\NET_基本情報部.csv")
        Set hFso = Nothing
        xSql = "BULK INSERT " & xDataBase & ".dbo.[WNET_基本情報部_旧] "
        xSql = xSql & "FROM '\\" & xServerNM & "\d$\NET_基本情報部.csv' "
        xSql = xSql & " WITH  ( "
        xSql = xSql & " FIELDTERMINATOR = ',',"
        xSql = xSql & " ROWTERMINATOR = '\n' )"
        
        'SQL実行
        adoConn.Execute xSql
        
        If Dir("\\" & xServerNM & "\d$\NET_基本情報部.csv") <> "" Then
            Kill ("\\" & xServerNM & "\d$\NET_基本情報部.csv")
        End If
        
    afBulkInsertNetKihonOld = True

Exit Function

'===== 異常処理 =====
ErrProc:

    'ﾛｰﾙﾊﾞｯｸ
    adoConn.RollbackTrans
    If dbErrDescription = "" Then
        dbErrDescription = Err.Description
    End If
    Call csPutLog("afBulkInsertNetKihonOld", "NET_基本情報部;" & dbErrDescription, "Err_gap690")
    
End Function

