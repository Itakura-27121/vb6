Attribute VB_Name = "gmp990"
'************************************************************************
'   プログラム名 ：CSV店舗メニューアップロード(gmp990)
'   Revision 1.0.0          2002/09/17 miyagi
'   Revision 4.2.10         2004/02/10 yamamura ﾈｯﾄﾜｰｸﾄﾞﾗｲﾌﾞを使用しないように変更
'   Revision 4.7.30         2004/07/30 toho大森 FC対応
'   Revision 4.12.27        2004/12/27 原価，売価 正の整数ﾁｪｯｸ
'   Revision 6.7.13         2006/07/13 アップロードファイル項目追加対応(発注ﾘｰﾄﾞﾀｲﾑ,消費税区分) by 安倍
'   Revision 9.6.3          2009/06/03 ログ出力追加 by 北原
'   Revision 10.7.28        2010/07/28 メニュー名称のデータ長を50に変更 by 鈴木
'   Revision 12.4.24　　　  2012/04/24 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'   Revision 19.9.19　　　  2019/09/19 No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 白水
'   Revision 24.3.29　　　  2024/03/29 V2A9-492 メニューマスタ画面統合と原価小数点対応（s-1223） by 白水
'************************************************************************
Option Explicit
Option Base 0

Const agintCSVCnt = 12  ' CSV処理項目数(カンマの数) 予約日,ﾒﾆｭｰ部門CD,ﾒﾆｭｰCD,ﾒﾆｭｰ名称
                        ' ,売価,原価,原価率,発注ﾘｰﾄﾞﾀｲﾑ,消費税区分,消費税率区分,分類設定区分,ﾒﾆｭｰ分類1,メニュー分類2

Const xMaxFld = 17      '企業CD,業態CD,店舗CD,予約日,
                        'ﾒﾆｭｰ部門CD,ﾒﾆｭｰCD,ﾒﾆｭｰ名称,売価,原価,原価率,
                        '発注ﾘｰﾄﾞﾀｲﾑ,消費税区分,消費税率区分,ﾕｰｻﾞID,更新日付,分類設定区分,ﾒﾆｭｰ分類1,ﾒﾆｭｰ分類2
Const KigyoCD = 0
Const GyotaiCD = 1
Const TenpoCD = 2
Const YoyakuYMD = 3
Const MenuBCD = 4
Const MenuCD = 5
Const MenuNM = 6
Const Baika = 7
Const Genka = 8
Const GenkaRitu = 9
Const LeadTime = 10
Const ZeiKubun = 11
Const ZeiritsuKubun = 12
Const UserID = 13
Const KoushinYMD = 14
Const MenuBunruiKubun = 15
Const MenuBunruiCD1 = 16
Const MenuBunruiCD2 = 17

Private agFileNM                As String       '対象ファイル名(引数でGET)
Private agDataTable()           As String       '更新用データ格納配列(サーバーのTBLと同じフォーマット)
Private agIdx                   As Long         'カウンタ
Private agDataIdx               As Integer      'データ配列カウンタ
Private agPath                  As String       'ファイルのパス
Private agPath_cp               As String       'コピーファイルのパス
Private agPath_bk               As String
Private agKoushinTime           As String       '更新日付
Private agErrMsg                As String       'エラーメッセージ
Private agTopFlg                As Boolean      '先頭行フラグ
Private agMailAdd               As String       'メールアドレス
Private agFileName              As String       'ファイル名
Private agErrMsg_Mail           As String       'エラーメッセージ(メール送信用)
Private agErrMsg_ASPIT          As String       'エラーメッセージ(ASPITメール送信用)
Private xComtype                As Integer      'ログインユーザ判別フラグ
Private aglngNyuryokuCnt        As Long         '入力カウンタ
Private aglngKoushinCnt         As Long         '更新カウンタ
Private aglngMisyoriCnt         As Long         '未処理カウンタ
Private aglngTenpoMisyoriCnt    As Long         '店舗未処理カウンタ
Private aglngErrorCnt           As Long         'エラー処理カウンタ
Private agintEndFlg             As Boolean      '処理終了フラグ
Private agFlgBagu               As Integer      '未知のエラーフラグ 1*:項目数エラー(カンマの数異常) 2:eの場所異常
Private agKigyocd               As Long         '引継ぎ企業CD
Private agSessionID             As String       '引継セッションID
Private agSakuseiDate           As String       '引継作成日付
Private agarrTenpo()            As String       '選択店舗CD格納配列
Private aglngTenpoCnt           As Long         '選択店舗数
Private StartChk                As Boolean      '初回フラグ
Private agstrStartTime          As String       '起動時間
Private agstrEndTime            As String       '終了時間
Private agExistTaxRateKubun     As Boolean      '税率区分 True:存在する, False:存在しない
Private agExistMenuBunruiKubun  As Boolean      '分類設定区分   True:存在する, False:存在しない
Private agExistMenuBunrui1      As Boolean      'ﾒﾆｭｰ分類1      True:存在する, False:存在しない
Private agExistMenuBunrui2      As Boolean      'ﾒﾆｭｰ分類2      True:存在する, False:存在しない
Private agMenuGenkaDecimalFlg   As Long         'メニュー原価小数入力フラグ
Private agMenuBunruiTable()     As String       'ﾒﾆｭｰ分類用データ格納配列
Private aglngMenuBunruiCnt      As Long         'ﾒﾆｭｰ分類数
Private aglngMenuBunrui1Cnt   As Long           'ﾒﾆｭｰ分類1数
Private aglngMenuBunrui2Cnt   As Long           'ﾒﾆｭｰ分類2数

Private agstrUser               As String
Private agWTKigyocd             As Long         'WT内企業CD
Private agLogFlg As String                      'ﾛｸﾞ吐出しﾌﾗｸﾞ(INIより取得)
Private agstrErrorMsg           As String       'エラーログ
Private agPosExeID As String                    'EXEID

Private Sub Main()
'************************************************************************
'* 関数名　　: Main()
'* 版数　　　: 001
'* 機能概要　: 店舗メニューマスタ更新
'* 引数　　　:
'* 戻り値　　:
'* 備考　　　:
'* 更新履歴　: 2002/09/17 Ver 001 版数を001とする  by 宮城
'*         　: 2009/06/03 Revision 9.6.3ログ出力追加 by 北原
'*           : 2019/09/19 No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 白水
'*           : 2024/04/02 V2A9-492 メニューマスタ画面統合と原価小数点対応（s-1223） by 白水
'************************************************************************
    Dim xFreefile       As Integer
    Dim xFreefile_cp    As Integer
    Dim xGyoStr         As String
    Dim xTempTbl()      As String
    Dim xRs             As New Recordset
    Dim xHikisu         As String
    Dim xobj            As Object
    Dim xTemp           As String
    Dim xTempM          As String
    
    'ネットワークドライブ割り当て用変数
    Dim WshNetwork
    Dim xDriveFlg
    Dim xTime
    Dim xCnt
    Dim xEndTime        As String
    Dim xDriveName      As String
    Dim dbErrDescription As String
    Dim pNow            As String
    Dim pFilePath       As String
    
    Dim apAspitType     As Integer
    
    'FC対応 → 追加
    Dim apstrMail       As String
    
    agLogFlg = Trim(INIGetSettingString("LOG", "GMP990", CurDir & "\CONST.INI"))
    If agLogFlg = "" Then agLogFlg = "0"
    agPosExeID = "gmp990"

    '起動元判断ﾌﾗｸﾞ(1),ComType(1),セッションIDの長さ(2),セッションID(20)
    ',ワーク作成日付(19),企業CD(8),対象ファイル名(tenpomenu20020917101352.csv)(27)
    xHikisu = Command()
     
    '----------★★★★★★★テスト用★★★★★★★--------
'    xHikisu = "F:\aspit\Tmpfile\apcsv1402400309000000000004464877892004021017332811"
'    xHikisu = "C:\Inetpub\wwwroot\aspit\Tmpfile\apcsv0045061508000000000000812131322004080417151211   omori"
'    フォルダパス + "apcsv" + 企業CD(0埋め8桁) + SESSEIONID長(0埋め桁) + SESSEIONID(0埋め20桁) + 作成日時(YYYYMMDDHHNNSS) + Session("ComType") + ASPIT_TYPE + ユーザID(空白埋め8桁)
'    Session("ComType") : 1:ASPIT管理者 2:仕入先 3:企業(本部) 4:企業(店舗)
'    ASPIT_TYPE         : 1:本番 2:デモ 3:テスト
'                      +----+----1----+----2----+----3----+----4----+----5----+----6----+
'' xHikisu = "D:\Temp\apcsv7910398009000000000002589816732006071015192411 abehiro"
    '----------★★★★★★★テスト用★★★★★★★--------
     
    '起動元判断
    apAspitType = Left(Right(xHikisu, 9), 1)    'FC対応 → 変更
    agstrUser = LTrim(Right(xHikisu, 8))        'FC対応 → 追加

    'ﾃﾞｰﾀﾍﾞｰｽ接続
    If Not (cfConnectDatabase2(apAspitType)) Then Exit Sub
        
    On Error GoTo ErrorHandler
       
    Erase agstrError
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("Main", "開始", agPosExeID, CInt(agLogFlg))
    
    agstrStartTime = Format(Now, "yyyy/mm/dd hh:nn:ss") '起動時間取得
       
    '更新時間取得
    agKoushinTime = cSetTime
    
    'Comtype取得
    xComtype = Mid(xHikisu, Len(xHikisu) - 9, 1)    'FC対応 → 変更
   
    '引継ぎSESSIONID
    agSessionID = Right(Mid(xHikisu, Len(xHikisu) - 43, 20), Mid(xHikisu, Len(xHikisu) - 45, 2))    'FC対応 → 変更

    '引継ぎ作成日付
    agSakuseiDate = Mid(xHikisu, Len(xHikisu) - 23, 14)     'FC対応 → 変更
    agSakuseiDate = Left(agSakuseiDate, 4) & "/" & Mid(agSakuseiDate, 5, 2) & "/" & Mid(agSakuseiDate, 7, 2) & " " & Mid(agSakuseiDate, 9, 2) & ":" & Mid(agSakuseiDate, 11, 2) & ":" & Right(agSakuseiDate, 2)
    
    '引継ぎ企業CD
    agKigyocd = Mid(xHikisu, Len(xHikisu) - 53, 8)          'FC対応 → 変更

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("Main", "①cDaoGetData処理", agPosExeID, CInt(agLogFlg))
    'FC対応 → 追加
    Call cDaoGetData("WM_店舗ﾒﾆｭｰｱｯﾌﾟﾛｰﾄﾞ", _
                     "企業CD", "SESSIONID = '" & agSessionID & "'" & _
                     " AND 作成日付='" & agSakuseiDate & "'", agWTKigyocd)

    'テーブル再定義
    ReDim Preserve agDataTable(xMaxFld, 0)
        
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("Main", "②ファイルのパスを取得", agPosExeID, CInt(agLogFlg))
    'ファイルのパスを取得
    dbSQL = "SELECT 処理済相対ﾊﾟｽ FROM Z_ﾌｧｲﾙ移動管理 WHERE 移動区分 = 2"
    Select Case cDaoSel2Mem(dbSQL, xTempTbl())
        Case SQL_SUCCESS
                    
            agPath = Left(xHikisu, Len(xHikisu) - 8) & "\"
            agPath_cp = Left(Left(agPath, Len(agPath) - 52) & Right(agPath, 50), Len(agPath) - 3)
            agPath_bk = agPath_cp & "\" & xTempTbl(0, 0)
            agFileNM = "tenpomenu.csv"
            
        'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
        Call csPutLog("Main", "②-1・" & agPath & agFileNM & " ⇒ " & Left(agFileNM, Len(agFileNM) - 4) & Mid(xHikisu, Len(xHikisu) - 23, 14) & ".csv", agPosExeID, CInt(agLogFlg))

            Name agPath & agFileNM As agPath & Left(agFileNM, Len(agFileNM) - 4) & Mid(xHikisu, Len(xHikisu) - 23, 14) & ".csv"     'FC対応 → 変更
        
        Call csPutLog("Main", "②-2", agPosExeID, CInt(agLogFlg))
            agFileNM = Dir(agPath)
        Case SQL_DATA_NONE
            agErrMsg_Mail = "ファイルパスが指定されていません"
            agErrMsg_ASPIT = agErrMsg_Mail
            Call csPutLog("Main", agErrMsg_ASPIT, "Err_gmp990")
            GoTo ErrorHandler
        Case SQL_NG
            agErrMsg_Mail = "ファイルパス取得時にエラーが起こりました"
            agErrMsg_ASPIT = agErrMsg_Mail
            Call csPutLog("Main", agErrMsg_ASPIT, "Err_gmp990")
            GoTo ErrorHandler
    End Select
        
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("Main", "③選択店舗データを取得", agPosExeID, CInt(agLogFlg))
    '選択店舗データを取得
    dbSQL = "SELECT WM_店舗ﾒﾆｭｰｱｯﾌﾟﾛｰﾄﾞ.店舗CD,M_店舗.店舗名称,0 FROM WM_店舗ﾒﾆｭｰｱｯﾌﾟﾛｰﾄﾞ"
    dbSQL = dbSQL & " INNER JOIN M_店舗 ON WM_店舗ﾒﾆｭｰｱｯﾌﾟﾛｰﾄﾞ.企業CD = M_店舗.企業CD"
    dbSQL = dbSQL & " AND WM_店舗ﾒﾆｭｰｱｯﾌﾟﾛｰﾄﾞ.店舗CD = M_店舗.店舗CD"
    dbSQL = dbSQL & " WHERE WM_店舗ﾒﾆｭｰｱｯﾌﾟﾛｰﾄﾞ.SESSIONID = '" & agSessionID & "'"
    dbSQL = dbSQL & " AND WM_店舗ﾒﾆｭｰｱｯﾌﾟﾛｰﾄﾞ.作成日付 = '" & agSakuseiDate & "'"
    dbSQL = dbSQL & " ORDER BY WM_店舗ﾒﾆｭｰｱｯﾌﾟﾛｰﾄﾞ.店舗CD "
    Select Case cDaoSel2Mem(dbSQL, agarrTenpo())
    Case SQL_SUCCESS
        aglngTenpoCnt = UBound(agarrTenpo, 2) + 1
    Case SQL_DATA_NONE
        agErrMsg_ASPIT = "店舗マスタが存在しません"
        Call csPutLog("Main", agErrMsg_ASPIT, "Err_gmp990")
        GoTo ErrorHandler
    Case SQL_NG
        agErrMsg_ASPIT = "選択店舗データ取得時にエラーが起こりました"
        Call csPutLog("Main", agErrMsg_ASPIT, "Err_gmp990")
        GoTo ErrorHandler
    End Select

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("Main", "④メニュー原価小数入力フラグを取得", agPosExeID, CInt(agLogFlg))

    If cDaoGetData("M_企業修正", "メニュー原価小数入力フラグ", "企業CD = " & agKigyocd, agMenuGenkaDecimalFlg) = False Then
        agErrMsg_ASPIT = "メニュー原価小数入力フラグ取得時にエラーが起こりました"
        Call csPutLog("Main", agErrMsg_ASPIT, "Err_gmp990")
        GoTo ErrorHandler
    End If

    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("Main", "⑤メニュー分類を取得", agPosExeID, CInt(agLogFlg))

    dbSQL = "SELECT ﾒﾆｭｰ分類区分,ﾒﾆｭｰ分類CD FROM M_ﾒﾆｭｰ分類 WHERE 企業CD = " & agKigyocd & " AND ﾒﾆｭｰ分類区分 IN (1,2)"
    Select Case cDaoSel2Mem(dbSQL, agMenuBunruiTable())
    Case SQL_SUCCESS
        aglngMenuBunruiCnt = UBound(agMenuBunruiTable, 2)
        
    Case SQL_DATA_NONE
        aglngMenuBunruiCnt = -1
    
    Case SQL_NG
        agErrMsg_ASPIT = "ﾒﾆｭｰ分類データ取得時にエラーが起こりました"
        Call csPutLog("Main", agErrMsg_ASPIT, "Err_gmp990")
        GoTo ErrorHandler
    End Select
        
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("Main", "ファイル処理開始", agPosExeID, CInt(agLogFlg))
    
    'ファイルが存在している間繰り返す
    Do Until agPath = ""
        'フリーファイルナンバー取得
        xFreefile = FreeFile
        
        'ファイル名取得
        agFileName = agFileNM
        
        If agFileName = "" Then
            agErrMsg_ASPIT = "対象ファイル名称が取得できていません"
            Call csPutLog("Main", agErrMsg_ASPIT, "Err_gmp990")
            GoTo ErrorHandler
        End If
        
        'ファイル存在チェック(処理終了時はループ離脱)
        If Dir(agPath & agFileNM) = "" Then
            If agintEndFlg = False Then
                agErrMsg_ASPIT = "処理対象ファイル「" & agFileNM & "」が指定フォルダに存在しません"
                Call csPutLog("Main", agErrMsg_ASPIT, "Err_gmp990")
                GoTo ErrorHandler
            Else
                Exit Do
            End If
        End If
      
        'ファイルオープン
        Open agPath & agFileName For Input As xFreefile
        
        'コピー先フリーファイルナンバー取得
        xFreefile_cp = FreeFile
        
        'ファイルオープン
        Open agPath & "T" & agFileName For Binary Access Write As xFreefile_cp
        
        aglngNyuryokuCnt = 0    '入力件数クリア
        aglngErrorCnt = 0       'エラー発生件数クリア
        aglngKoushinCnt = 0     '更新件数クリア
        aglngMisyoriCnt = 0     '未処理件数クリア
        aglngTenpoMisyoriCnt = 0 '店舗未処理クリア
        agTopFlg = True         '先頭行フラグクリア
        agintEndFlg = False     '最終行フラグクリア
        agMailAdd = ""          'メールアドレスクリア
        
''        adoConn.BeginTrans      'トランザクション開始
''        StartChk = True         'トランザクションフラグ
        
        'ファイル読み込み開始
        Do While Not EOF(1)
            Line Input #xFreefile, xGyoStr
            agErrMsg = ""
            If agTopFlg = False Then
                '入力件数カウント
                aglngNyuryokuCnt = aglngNyuryokuCnt + 1
                '★★★★★★★★項目数チェック
                If afChkGyo(xGyoStr) = True Then
                    '★★★★★★行データを各データに分割
                    If afDataSet(xGyoStr) = True Then
                        '★★★★各データチェック
                        If afCheckData = True Then
                            '★★データ登録
                            If afDataTouroku = False Then GoTo ErrorHandler
                        End If
                    End If
                End If
            Else
                'ヘッダー項目チェック
                If afChkHedder(xGyoStr) = False Then
                    aglngErrorCnt = aglngErrorCnt + 1
                    If afCopyCsv(xGyoStr, xFreefile_cp) = False Then GoTo ErrorHandler
                    agErrMsg = ""
                    Do While Not EOF(1)
                        Line Input #xFreefile, xGyoStr
                        If afCopyCsv(xGyoStr, xFreefile_cp) = False Then GoTo ErrorHandler
                    Loop
                    GoTo ErrorHandler
                End If
                '存在チェック
                If InStr(xGyoStr, "消費税率区分") = 0 Then
                    agExistTaxRateKubun = False
                Else
                    agExistTaxRateKubun = True
                End If
                If InStr(xGyoStr, "分類設定区分") = 0 Then
                    agExistMenuBunruiKubun = False
                Else
                    agExistMenuBunruiKubun = True
                End If
                If InStr(xGyoStr, "ﾒﾆｭｰ分類1") = 0 Then
                    agExistMenuBunrui1 = False
                Else
                    agExistMenuBunrui1 = True
                End If
                If InStr(xGyoStr, "ﾒﾆｭｰ分類2") = 0 Then
                    agExistMenuBunrui2 = False
                Else
                    agExistMenuBunrui2 = True
                End If
            End If
            
            If (agErrMsg <> "" And agMailAdd = "") Then
                'エラー件数カウント
                aglngErrorCnt = aglngErrorCnt + 1
            End If
            
            'ファイルの行をコピー先テキストにコピー(全件)
            If afCopyCsv(xGyoStr, xFreefile_cp) = False Then GoTo ErrorHandler
        Loop
        
''        adoConn.CommitTrans                                                     'コミット
''        StartChk = False                                                        'トランザクションフラグ
        
        Close xFreefile
        Close xFreefile_cp
               
        'バックアップとして元CSVファイルの移動
        Set xobj = CreateObject("Scripting.FileSystemObject")
        If Not xobj.FolderExists(agPath_cp) Then
            xobj.CreateFolder (agPath_cp) '親ﾃﾞｨﾚｸﾄﾘ(mst)の作成
        End If
        If Not xobj.FolderExists(agPath_bk) Then
            xobj.CreateFolder (agPath_bk) '親ﾃﾞｨﾚｸﾄﾘ(mst\backup)の作成
        End If
        ' バックアップ先はバックアップディレクトリの配下の自企業CD名ディレクトリ
''        agPath_bk = agPath_bk & "\K" & Right("00000000" & agWTKigyocd, 8)
        If Not xobj.FolderExists(agPath_bk & "\K" & Right("00000000" & agWTKigyocd, 8)) Then
            ' バックアップディレクトリに自企業CDのディレクトリが無ければ作成
            xobj.CreateFolder (agPath_bk & "\K" & Right("00000000" & agWTKigyocd, 8))
        End If

        'エラーデータがない時にエラー用ファイルの消去
        If aglngErrorCnt = 0 Then
            Kill agPath & "T" & agFileName & "*"
        End If

        Do Until Dir(agPath & "T" & agFileName & "*") = ""
            ' エラーファイルをバックアップディレクトリに移動
            xobj.movefile agPath & Dir(agPath & "T" & agFileName & "*"), agPath_bk & "\" & Dir(agPath & "T" & agFileName & "*")
        Loop
        
        Do Until Dir(agPath) = ""
            xobj.movefile agPath & Dir(agPath), agPath_bk & "\K" & Right("00000000" & agWTKigyocd, 8) & "\" & Dir(agPath)
        Loop
        Set xobj = Nothing

        agintEndFlg = True                                                      '終了ﾌﾗｸﾞON
    Loop
    
    agstrEndTime = Format(Now, "yyyy/mm/dd hh:nn:ss")                       '終了時間取得
    Call csInsBatchLog("gmp990", agstrStartTime, agstrEndTime, "正常終了")   'バッチ管理ログ出力
    Call asSetLogData(agFileNM)                                             '配列にLメール用データ格納
    Call csLMailSet(agstrLogData())                                         'L_メールF更新
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("Main", "正常終了", agPosExeID, CInt(agLogFlg))
    
    Call cfCloseDatabase                                                    'ﾃﾞｰﾀﾍﾞｰｽ接続解除
    
Exit Sub
'*------------------*
'*   異常終了処理    *
'*------------------*
ErrorHandler:
    agstrErrorMsg = Err.Description
    Close xFreefile
    Close xFreefile_cp
''    If StartChk = True Then
''        adoConn.RollbackTrans                                               'ロールバック
''    End If
    
    'バックアップとして元CSVファイルの移動
    Set xobj = CreateObject("Scripting.FileSystemObject")
    If Not xobj.FolderExists(agPath_cp) Then
        xobj.CreateFolder (agPath_cp) '親ﾃﾞｨﾚｸﾄﾘ(mst)の作成
    End If
    If Not xobj.FolderExists(agPath_bk) Then
        xobj.CreateFolder (agPath_bk) '親ﾃﾞｨﾚｸﾄﾘ(mst\backup)の作成
    End If
    
    ' バックアップ先はバックアップディレクトリの配下の自企業CD名ディレクトリ
''    agPath_bk = agPath_bk & "\K" & Right("00000000" & agWTKigyocd, 8)
    If Not xobj.FolderExists(agPath_bk & "\K" & Right("00000000" & agWTKigyocd, 8)) Then
        ' バックアップディレクトリに自企業CDのディレクトリが無ければ作成
        xobj.CreateFolder (agPath_bk & "\K" & Right("00000000" & agWTKigyocd, 8))
    End If
    
    Do Until Dir(agPath & "T" & agFileName & "*") = ""
        ' エラーファイルをバックアップディレクトリに移動
        xobj.movefile agPath & Dir(agPath & "T" & agFileName & "*"), agPath_bk & "\" & Dir(agPath & "T" & agFileName & "*")
    Loop
    Do Until Dir(agPath) = ""
        xobj.movefile agPath & Dir(agPath), agPath_bk & "\K" & Right("00000000" & agWTKigyocd, 8) & "\" & Dir(agPath)
    Loop
    
    Set xobj = Nothing
    If agErrMsg_ASPIT = "" Then agErrMsg_ASPIT = "異常終了"
    agstrEndTime = Format(Now, "yyyy/mm/dd hh:nn:ss")                                '終了時間取得
    Call csInsBatchLog("gmp990", agstrStartTime, agstrEndTime, CStr(agErrMsg_ASPIT)) 'バッチ管理ログ出力
    Call asSetLogData(agFileNM)                                                      '配列にLメール用データ格納
    Call csLMailSet(agstrLogData())                                                  'L_メールF更新
    Call csPutLog("Main", agstrErrorMsg, "Err_gmp990")                                  'エラーログ出力
    Call cfCloseDatabase                                                             'ﾃﾞｰﾀﾍﾞｰｽ接続解除
    
End Sub

Private Function afChkHedder(ByVal xGyoStr As String) As Boolean
'************************************************************************
'*  関数名　　: Private Function afChkHedder() As Boolean
'*  版数　　　: 001
'*  機能概要　: 見出しをチェック
'*  引数　　　: xGyoStr As String 行文字列
'*  戻り値　　: True : 成功 ,False : 異常終了
'*  備考　　　: 並びは固定。原価率以降に項目が在る場合は無視
'*  更新履歴　: 2002/09/17 Ver 001 版数を001とする  by 宮城
'************************************************************************
    Dim apstrGyo

    afChkHedder = False

    apstrGyo = Left(xGyoStr, 36)
    ' 旧フォーマットとの互換性を持たせるため、発注ﾘｰﾄﾞﾀｲﾑと消費税区分はなくても良いものとする
    If apstrGyo <> "予約日,ﾒﾆｭｰ部門CD,ﾒﾆｭｰCD,ﾒﾆｭｰ名称,売価,原価,原価率" Then
        agErrMsg_ASPIT = "見出しのフォーマット、またはファイル形式が定められたものと異なります"
        agErrMsg = "見出しのフォーマット、またはファイル形式が定められたものと異なります"
        Exit Function
    End If
    
    afChkHedder = True

End Function

Private Function afChkGyo(ByVal xGyoStr As String) As Boolean
'************************************************************************
'*  関数名　　: Private Function afChkGyo() As Boolean
'*  版数　　　: 001
'*  機能概要　: 行データの項目数をチェックする
'*  引数　　　: xGyoStr As String 行文字列
'*  戻り値　　: True : 成功 ,False : 異常終了
'*  備考　　　:
'*  更新履歴　: 2002/09/17 Ver 001 版数を001とする  by 宮城
'************************************************************************
    Dim xcount      As Integer
    Dim apstrDate   As String
    Dim apintIdx    As Integer
    Dim Echk        As Integer
    Dim wFlg        As Long

    afChkGyo = False
    apstrDate = xGyoStr
    xcount = 0
    agFlgBagu = 0
    
    For apintIdx = 1 To Len(xGyoStr)
''        '"一個目は：１ 二個目で：０ 繰り返し・・・
''        If Left(apstrDate, 1) = Chr(34) Then
''            If xcount = 0 Then
''                xcount = 1
''            Else
''                xcount = 0
''            End If
''        End If
        If Left(apstrDate, 1) = "," Then
''            '★★★""の中で","があれば フォーマットエラー
''            If xcount <> 1 Then
''                xcount = 0
''            Else
''                agFlgBagu = 13
''                Exit Function
''            End If
            wFlg = wFlg + 1
        End If
        apstrDate = Right(apstrDate, Len(apstrDate) - 1)
    Next
    
    '項目数をチェック
    Select Case wFlg
    Case Is < agintCSVCnt
        '★★★項目数が少ない 規定値未達成 無視
        'agErrMsg = "CSVファイルの項目数が規定値に達していません"
        For apintIdx = 0 To CCur(agintCSVCnt - wFlg)
            xGyoStr = xGyoStr & ","
        Next
        afChkGyo = True
    Case Is = agintCSVCnt
        '★★★正常
        afChkGyo = True
    Case Is > agintCSVCnt
        '★★★項目数が多い 規定値ｵｰﾊﾞｰ無視
        afChkGyo = True
    Case Else
        agErrMsg = "フォーマットエラー"
    End Select
    
End Function

Private Function afDataSet(ByVal xGyoStr As String) As Boolean
'************************************************************************
'*  関数名　　: Private Function afDataSet() As Boolean
'*  版数　　　: 001
'*  機能概要　: 行データを更新用データ配列に分ける
'*  引数　　　: xGyoStr As String 行文字列
'*  戻り値　　: True : 成功 ,False : 異常終了
'*  備考　　　:
'*  更新履歴　: 2002/09/17 Ver 001 版数を001とする  by 宮城
'*         　 : 2009/06/03 Revision 9.6.3ログ出力追加 by 北原
'*            : 2019/09/19 No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 白水
'*            : 2024/04/02 V2A9-492 メニューマスタ画面統合と原価小数点対応（s-1223） by 白水
'************************************************************************
    Dim xDataStr    As String
    Dim x1Str       As String
    Dim xcount      As Integer
    Dim i           As Integer
    Dim xExistFlag  As Boolean

On Error GoTo ErrorHandler
    afDataSet = False
    aglngMenuBunrui1Cnt = -1
    aglngMenuBunrui2Cnt = -1
    
    For agIdx = 0 To xMaxFld
        xDataStr = ""       'クリア
        xcount = -1
        
        Select Case agIdx
        '企業CD
        Case KigyoCD
'            agDataTable(agIdx, 0) = agKigyocd
            'FC対応 → 追加：ここでの企業CDはDB値[WTの企業CD](通常は利用企業CD、FCはザー企業CD)
            agDataTable(agIdx, 0) = agWTKigyocd
        '業態CD,店舗CD
        Case GyotaiCD, TenpoCD
            agDataTable(agIdx, 0) = ""
        'ユーザID
        Case UserID
            agDataTable(agIdx, 0) = "gmp990"
        '更新日付
        Case KoushinYMD
            agDataTable(agIdx, 0) = agKoushinTime
        '消費税率区分
        Case ZeiritsuKubun
            If agExistTaxRateKubun = True Then
                'カンマがくるまで回す
                Do Until Left(xGyoStr, 1) = "," Or Left(xGyoStr, 1) = ""
                    xDataStr = xDataStr & Left(xGyoStr, 1)
                    xGyoStr = Right(xGyoStr, Len(xGyoStr) - 1)
                Loop
                
                agDataTable(agIdx, 0) = xDataStr
                
                If xGyoStr <> "" Then
                    xGyoStr = Right(xGyoStr, Len(xGyoStr) - 1)      '「 , 」を飛ばす
                End If
                
            Else
                agDataTable(agIdx, 0) = "1"
            End If
        '分類設定区分
        Case MenuBunruiKubun
            If agExistMenuBunruiKubun Then
                'カンマがくるまで回す
                Do Until Left(xGyoStr, 1) = "," Or Left(xGyoStr, 1) = ""
                    xDataStr = xDataStr & Left(xGyoStr, 1)
                    xGyoStr = Right(xGyoStr, Len(xGyoStr) - 1)
                Loop
                
                agDataTable(agIdx, 0) = xDataStr
                
                If xGyoStr <> "" Then
                    xGyoStr = Right(xGyoStr, Len(xGyoStr) - 1)      '「 , 」を飛ばす
                End If
                
            Else
                agDataTable(agIdx, 0) = ""
            End If
        'ﾒﾆｭｰ分類1
        Case MenuBunruiCD1, MenuBunruiCD2
            If (agExistMenuBunrui1 And agIdx = MenuBunruiCD1) Or (agExistMenuBunrui2 And agIdx = MenuBunruiCD2) Then
                'カンマがくるまで回す
                Do Until Left(xGyoStr, 1) = "," Or Left(xGyoStr, 1) = ""

                   If Left(xGyoStr, 1) <> ";" Then
                       xDataStr = xDataStr & Left(xGyoStr, 1)
                       xGyoStr = Right(xGyoStr, Len(xGyoStr) - 1)
                   End If
                   
                   '「；」が来たら分割する
                    If Left(xGyoStr, 1) = ";" Then
                        xGyoStr = Right(xGyoStr, Len(xGyoStr) - 1)      '「 ; 」を飛ばす
                        If xDataStr <> "" Then
                            If Not (aglngMenuBunruiCnt = -1 And xcount >= 0) Then 'ﾒﾆｭｰ分類マスタにデータ無しの場合でCSVファイルにデータあるとエラーになるため、不要な取得は省く
                                xExistFlag = False
                                '初回は処理しない
                                If xcount <> -1 Then
                                    '同じ値が存在するかチェック
                                    For i = 0 To xcount
                                        If agDataTable(agIdx, i) = xDataStr Then
                                            xExistFlag = True    '同じ値が存在する
                                            Exit For
                                        End If
                                    Next
                                End If
                                        
                                '同じ値が存在する場合は除く
                                If xExistFlag = False Then
                                    xcount = xcount + 1                               'カウントアップ
                                    If UBound(agDataTable, 2) < xcount Then
                                        ReDim Preserve agDataTable(xMaxFld, xcount)   'テーブル再定義（追加）
                                    End If
                                    agDataTable(agIdx, xcount) = xDataStr
                                End If
                            End If
                        End If
                        xDataStr = ""                                   '変数初期化
                    End If
                Loop
                
                If xDataStr <> "" Then
                    If Not (aglngMenuBunruiCnt = -1 And xcount >= 0) Then      'ﾒﾆｭｰ分類マスタにデータ無しの場合でCSVファイルにデータあるとエラーになるため、不要な取得は省く
                        xExistFlag = False
                        '初回は処理しない
                        If xcount <> -1 Then
                            '同じ値が存在するかチェック
                            For i = 0 To xcount
                                If agDataTable(agIdx, i) = xDataStr Then
                                    xExistFlag = True    '同じ値が存在する
                                    Exit For
                                End If
                            Next
                        End If
                                        
                        '同じ値が存在する場合は除く
                        If xExistFlag = False Then
                            xcount = xcount + 1                               'カウントアップ
                            If UBound(agDataTable, 2) < xcount Then
                                ReDim Preserve agDataTable(xMaxFld, xcount)   'テーブル再定義（追加）
                            End If
                            agDataTable(agIdx, xcount) = xDataStr
                        End If
                    End If
                End If
                
                If agIdx = MenuBunruiCD1 Then
                    aglngMenuBunrui1Cnt = xcount                        'ﾒﾆｭｰ分類1の個数を設定
                Else
                    aglngMenuBunrui2Cnt = xcount                        'ﾒﾆｭｰ分類2の個数を設定
                End If
                                
                If xGyoStr <> "" Then
                    xGyoStr = Right(xGyoStr, Len(xGyoStr) - 1)      '「 , 」を飛ばす
                End If
            End If
        Case Else
            'カンマがくるまで回す
            Do Until Left(xGyoStr, 1) = "," Or Left(xGyoStr, 1) = ""
                xDataStr = xDataStr & Left(xGyoStr, 1)
                xGyoStr = Right(xGyoStr, Len(xGyoStr) - 1)
            Loop
            
            agDataTable(agIdx, 0) = xDataStr
            
            If xGyoStr <> "" Then
                xGyoStr = Right(xGyoStr, Len(xGyoStr) - 1)      '「 , 」を飛ばす
            End If
        End Select
    Next
    
    afDataSet = True
    
Exit Function
'*------------------*
'*   異常終了処理    *
'*------------------*
ErrorHandler:
    Call asErrorSet("ファイルに不正なデータが含まれています")
    Call csPutLog("afDataSet", Err.Description, "Err_gmp990")
    On Error GoTo 0

End Function

Private Function afCheckData() As Boolean
'************************************************************************
'*  関数名　　: Private Function afCheckData() As Boolean
'*  版数　　　: 001
'*  機能概要　: データチェック
'*  引数　　　:
'*  戻り値　　: True : 成功 ,False : 異常終了
'*  備考　　　:
'*  更新履歴　: 2002/09/17 Ver 001 版数を001とする  by 宮城
'*            : 2019/09/19 No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 白水
'*            : 2024/04/02 V2A9-492 メニューマスタ画面統合と原価小数点対応（s-1223） by 白水
'************************************************************************
    Dim xRs         As New Recordset
    Dim xFlg        As Boolean
    Dim xIdx        As Integer
    Dim xTempY      As String
    Dim xTempM      As String
    Dim xSyoriFlg   As Integer
    Dim xCheckErorrFlg As Boolean
    Dim xIdx2       As Integer
    Dim xIsNumericErorrCnt As Integer
    Dim xDigitErorrCnt As Integer
    Dim xMenuBunrui1ExistCnt As Integer
    Dim xMenuBunrui2ExistCnt As Integer
    
On Error GoTo ErrorHandler

    afCheckData = False
    xCheckErorrFlg = False
    xMenuBunrui1ExistCnt = 0
    xMenuBunrui2ExistCnt = 0
        
    '予約日
    If agDataTable(YoyakuYMD, 0) = "" Then
        Call asErrorSet("予約日は必須項目です")
    Else
        If agDataTable(YoyakuYMD, 0) <> "0000/00/00" Then
            If IsDate(agDataTable(YoyakuYMD, 0)) = False Then
                Call asErrorSet("予約日に日付以外が入力されています")
            Else
                agDataTable(YoyakuYMD, 0) = Format(agDataTable(YoyakuYMD, 0), "yyyy/mm/dd")
            End If
'        Else
            If agDataTable(YoyakuYMD, 0) > Format(DateAdd("d", 180, Now), "yyyy/mm/dd") Then
                Call asErrorSet("予約日はシステム日付から１８０日の間で設定して下さい")
            End If
        End If
    End If
    
    'メニュー部門コード
    If agDataTable(MenuBCD, 0) = "" Then
        Call asErrorSet("メニュー部門コードは必須項目です")
    Else
        If IsNumeric(agDataTable(MenuBCD, 0)) = False Then
            Call asErrorSet("メニュー部門コードに数値以外が入力されています")
        Else
            If Len(agDataTable(MenuBCD, 0)) > 4 Or agDataTable(MenuBCD, 0) > 9999 Then
                Call asErrorSet("メニュー部門コードは4桁以内です")
            End If
        End If
    End If
    
    'メニューコード
    If agDataTable(MenuCD, 0) = "" Then
        Call asErrorSet("メニューコードは必須項目です")
    Else
        If Len(agDataTable(MenuCD, 0)) > 14 Or agDataTable(MenuCD, 0) > "ZZZZZZZZZZZZZZ" Then
            Call asErrorSet("メニューコードは14桁以内です")
        End If
    End If
    
    'メニュー名称
    If agDataTable(MenuNM, 0) = "" Then
        Call asErrorSet("メニュー名称は必須項目です")
    Else
        If StrCount2(agDataTable(MenuNM, 0), True) > 50 Then
            Call asErrorSet("メニュー名称は50桁以内です")
        End If
         If Replace(Replace(agDataTable(MenuNM, 0), "'", ""), """", "") <> agDataTable(MenuNM, 0) Then
            Call asErrorSet("メニュー名称は半角の「""」・「’」使用できません")
        End If
   End If
    
    '売価
    If IsNumeric(agDataTable(Baika, 0)) = False Then
        If agDataTable(Baika, 0) = "" Then
            agDataTable(Baika, 0) = 0
        Else
            Call asErrorSet("売価に数値以外が入力されています")
        End If
    Else
        If Len(agDataTable(Baika, 0)) > 8 Or agDataTable(Baika, 0) > 99999999 Then
            Call asErrorSet("売価は8桁以内です")
        End If
        If agDataTable(Baika, 0) < 0 Or Format(agDataTable(Baika, 0), "#######0") <> CCur(agDataTable(Baika, 0)) Then
'        If agDataTable(Baika, 0) < 0 Or Format(agDataTable(Baika, 0), "#######0") <> agDataTable(Baika, 0) Then
            Call asErrorSet("売価は正の整数を設定して下さい")
        End If
    End If
    
    '原価
    If IsNumeric(agDataTable(Genka, 0)) = False Then
        If agDataTable(Genka, 0) = "" Then
            agDataTable(Genka, 0) = 0
        Else
            Call asErrorSet("原価に数値以外が入力されています")
        End If
    Else
'        If Len(agDataTable(Genka, 0)) > 8 Or agDataTable(Genka, 0) > 99999999 Then
'            Call asErrorSet("原価は8桁以内です")
'        End If
        '桁数チェック
        If agMenuGenkaDecimalFlg Then
            If Len(agDataTable(Genka, 0)) > 9 Or InStr(1, agDataTable(Genka, 0), ".") > 7 _
            Or Len(agDataTable(Genka, 0)) - IIf(InStr(1, agDataTable(Genka, 0), ".") = 0, Len(agDataTable(Genka, 0)), InStr(1, agDataTable(Genka, 0), ".")) > 2 _
            Or CDbl(agDataTable(Genka, 0)) >= 1000000 Then
                Call asErrorSet("原価は整数6桁、小数2桁以内です")
            End If
        Else
            If Len(agDataTable(Genka, 0)) > 6 Or agDataTable(Genka, 0) > 999999 Then
                Call asErrorSet("原価は6桁以内です")
            End If
        End If

        '正数チェック
        If agMenuGenkaDecimalFlg Then
            If agDataTable(Genka, 0) < 0 Then
                xCheckErorrFlg = True
            End If
        Else
            If agDataTable(Genka, 0) < 0 Or Format(agDataTable(Genka, 0), "#####0") <> CCur(agDataTable(Genka, 0)) Then
  '          If agDataTable(Genka, 0) < 0 Or Format(agDataTable(Genka, 0), "#######0") <> agDataTable(Genka, 0) Then
                xCheckErorrFlg = True
            End If
        End If
        If xCheckErorrFlg Then
            Call asErrorSet("原価は正の整数を設定して下さい")
        End If
    End If
    
    '原価率
    If IsNumeric(agDataTable(GenkaRitu, 0)) = False Then
        If agDataTable(GenkaRitu, 0) = "" Then
            agDataTable(GenkaRitu, 0) = "0.00"
        Else
            Call asErrorSet("原価率に数値以外が入力されています")
        End If
    Else
        If Len(agDataTable(GenkaRitu, 0)) > 6 Or InStr(1, agDataTable(GenkaRitu, 0), ".") > 4 _
        Or Len(agDataTable(GenkaRitu, 0)) - IIf(InStr(1, agDataTable(GenkaRitu, 0), ".") = 0, Len(agDataTable(GenkaRitu, 0)), InStr(1, agDataTable(GenkaRitu, 0), ".")) > 2 _
        Or CDbl(agDataTable(GenkaRitu, 0)) >= 1000 Then
            Call asErrorSet("原価率は整数3桁、小数2桁以内です")
        End If
        If agDataTable(GenkaRitu, 0) < 0 Then
            Call asErrorSet("原価率は正の数を設定して下さい")
        End If
    End If

    ' 発注リードタイム
    If IsNumeric(agDataTable(LeadTime, 0)) = False Then
        If CStr(agDataTable(LeadTime, 0)) = "" Then
            agDataTable(LeadTime, 0) = "0"
        Else
            Call asErrorSet("発注ﾘｰﾄﾞﾀｲﾑに数値以外が入力されています")
        End If
    Else
        If Len(CStr(agDataTable(LeadTime, 0))) > 1 Then
            Call asErrorSet("発注ﾘｰﾄﾞﾀｲﾑは1桁以内です")
        End If

        If CInt(agDataTable(LeadTime, 0)) < 0 Or CInt(agDataTable(LeadTime, 0)) > 9 Then
            Call asErrorSet("発注ﾘｰﾄﾞﾀｲﾑは0～9の整数を設定してください")
        End If
    End If

    ' 消費税区分
    If IsNumeric(agDataTable(ZeiKubun, 0)) = False Then
        If CStr(agDataTable(ZeiKubun, 0)) = "" Then
            ' 空白時は初期値(内税)を設定
            agDataTable(ZeiKubun, 0) = "1"
        Else
            Call asErrorSet("消費税区分に数値以外が入力されています")
        End If
    Else
        If Len(CStr(agDataTable(ZeiKubun, 0))) > 1 Then
            Call asErrorSet("消費税区分は1桁以内です")
        End If

        If CInt(agDataTable(ZeiKubun, 0)) < 0 Or CInt(agDataTable(ZeiKubun, 0)) > 2 Then
            Call asErrorSet("消費税区分は0～2の整数を設定してください")
        End If
    End If

    ' 消費税率区分
    If IsNumeric(agDataTable(ZeiritsuKubun, 0)) = False Then
        If CStr(agDataTable(ZeiritsuKubun, 0)) = "" Then
            ' 空白時は初期値(標準税率)を設定
            agDataTable(ZeiritsuKubun, 0) = "1"
        Else
            Call asErrorSet("消費税率区分に数値以外が入力されています")
        End If
    Else
        If Len(CStr(agDataTable(ZeiritsuKubun, 0))) > 1 Then
            Call asErrorSet("消費税率区分は1桁以内です")
        End If

        If CInt(agDataTable(ZeiritsuKubun, 0)) < 0 Or CInt(agDataTable(ZeiritsuKubun, 0)) > 1 Then
            Call asErrorSet("消費税率区分は0～1の整数を設定してください")
        End If
    End If
    
    ' 分類設定区分
    If agExistMenuBunruiKubun Then
        If IsNumeric(agDataTable(MenuBunruiKubun, 0)) = False Then
            Call asErrorSet("分類設定区分に数値以外が入力されています")
        Else
            If Len(CStr(agDataTable(MenuBunruiKubun, 0))) > 1 Then
                Call asErrorSet("分類設定区分は1桁以内です")
            End If

            If CInt(agDataTable(MenuBunruiKubun, 0)) <> 1 And CInt(agDataTable(MenuBunruiKubun, 0)) <> 2 Then
                Call asErrorSet("店舗メニューの分類設定区分は1:共通か2:店舗を選択してください")
            End If
        End If
    End If
    
    ' 変数初期化
    xIsNumericErorrCnt = 0
    xDigitErorrCnt = 0
    
    ' ﾒﾆｭｰ分類1
    For xIdx = 0 To aglngMenuBunrui1Cnt
        If IsNumeric(agDataTable(MenuBunruiCD1, xIdx)) = False Then
            xIsNumericErorrCnt = xIsNumericErorrCnt + 1    ' カウントアップ（エラー数）
        Else
            If Len(CStr(agDataTable(MenuBunruiCD1, xIdx))) > 4 Then
                xDigitErorrCnt = xDigitErorrCnt + 1    ' カウントアップ（エラー数）
            End If
        End If
    Next
    'エラーがある場合、エラーメッセージを出す
    If xIsNumericErorrCnt <> 0 Then
         Call asErrorSet("メニュー分類1に数値以外が入力されています")
    End If
    If xDigitErorrCnt <> 0 Then
         Call asErrorSet("メニュー分類1は4桁以内です")
    End If
    If agExistMenuBunruiKubun = False And aglngMenuBunrui1Cnt > -1 Then
         Call asErrorSet("メニュー分類1を指定する場合は分類設定区分も指定してください")
    End If
    
     ' 変数初期化
    xIsNumericErorrCnt = 0
    xDigitErorrCnt = 0
    
    ' ﾒﾆｭｰ分類2
    For xIdx = 0 To aglngMenuBunrui2Cnt
        If IsNumeric(agDataTable(MenuBunruiCD2, xIdx)) = False Then
            xIsNumericErorrCnt = xIsNumericErorrCnt + 1    ' カウントアップ（エラー数）
        Else
            If Len(CStr(agDataTable(MenuBunruiCD2, xIdx))) > 4 Then
                xDigitErorrCnt = xDigitErorrCnt + 1    ' カウントアップ（エラー数）
                
            End If
        End If
    Next
    'エラーがある場合、エラーメッセージを出す
    If xIsNumericErorrCnt <> 0 Then
         Call asErrorSet("メニュー分類2に数値以外が入力されています")
    End If
    If xDigitErorrCnt <> 0 Then
         Call asErrorSet("メニュー分類2は4桁以内です")
    End If
    If agExistMenuBunruiKubun = False And aglngMenuBunrui2Cnt > -1 Then
         Call asErrorSet("メニュー分類2を指定する場合は分類設定区分も指定してください")
    End If
  
    ' ﾒﾆｭｰ分類マスタ存在チェック
    If aglngMenuBunruiCnt <> -1 Then
        For xIdx = 0 To aglngMenuBunruiCnt
            ' ﾒﾆｭｰ分類1
            If CInt(agMenuBunruiTable(0, xIdx)) = 1 Then
                For xIdx2 = 0 To aglngMenuBunrui1Cnt
                    If CInt(agMenuBunruiTable(1, xIdx)) = CInt(agDataTable(MenuBunruiCD1, xIdx2)) Then
                        xMenuBunrui1ExistCnt = xMenuBunrui1ExistCnt + 1    ' カウントアップ（存在数）
                        Exit For
                    End If
                Next
            End If
            ' ﾒﾆｭｰ分類2
            If CInt(agMenuBunruiTable(0, xIdx)) = 2 Then
                For xIdx2 = 0 To aglngMenuBunrui2Cnt
                    If CInt(agMenuBunruiTable(1, xIdx)) = CInt(agDataTable(MenuBunruiCD2, xIdx2)) Then
                        xMenuBunrui2ExistCnt = xMenuBunrui2ExistCnt + 1    ' カウントアップ（存在数）
                        Exit For
                    End If
                Next
            End If
        Next
    End If
    
    '存在しない値があるとエラー
    If (aglngMenuBunrui1Cnt + 1 <> xMenuBunrui1ExistCnt) Or (aglngMenuBunrui2Cnt + 1 <> xMenuBunrui2ExistCnt) Then
        Call asErrorSet("存在しないメニュー分類が指定されています")
    End If
    
    If agErrMsg = "" Then
        If agDataTable(Genka, 0) = 0 Then
            If agDataTable(Baika, 0) > 0 And CDbl(agDataTable(GenkaRitu, 0)) > 0 Then
                agDataTable(Genka, 0) = Format(agDataTable(Baika, 0) * CDbl(agDataTable(GenkaRitu, 0)) / 100, "#######0")
            Else
                agDataTable(Genka, 0) = "0"
            End If
        End If
        If CDbl(agDataTable(GenkaRitu, 0)) = 0 Then
            If agDataTable(Baika, 0) > 0 And agDataTable(Genka, 0) > 0 Then
                agDataTable(GenkaRitu, 0) = Format(agDataTable(Genka, 0) / agDataTable(Baika, 0) * 100, "##0.00")
            Else
                agDataTable(GenkaRitu, 0) = "0.00"
            End If
        End If
        afCheckData = True
    End If

    Exit Function
'*------------------*
'*   異常終了処理    *
'*------------------*
ErrorHandler:
    agErrMsg_ASPIT = Err.Description
    Call csPutLog("afCheckData", agErrMsg_ASPIT, "Err_gmp990")
    On Error GoTo 0

End Function

Private Function afDataTouroku() As Boolean
'************************************************************************
'*  関数名　　: Private Function afDataTouroku() As Boolean
'*  版数　　　: 001
'*  機能概要　: M_店舗ﾒﾆｭｰにデータ登録
'*  引数　　　:
'*  戻り値　　: True : 成功 ,False : 異常終了
'*  備考　　　:
'*  更新履歴　: 2002/09/17 Ver 001 版数を001とする  by 宮城
'*         　 : 2009/06/03 Revision 9.6.3ログ出力追加 by 北原
'*  更新履歴　: 2012/04/24 Revision 12.4.24 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'*            : 2024/04/02 V2A9-492 メニューマスタ画面統合と原価小数点対応（s-1223） by 白水
'************************************************************************
    Dim xRs     As New Recordset
    Dim i       As Integer
    Dim xFlg    As Integer

On Error GoTo ErrorHandler
    afDataTouroku = False
    xFlg = 0
    
    '選択店舗でループ
    For i = 0 To UBound(agarrTenpo, 2)
        agDataTable(GyotaiCD, 0) = ""
        agDataTable(TenpoCD, 0) = ""
        
        dbSQL = "SELECT M_店舗.企業CD,M_店舗.業態CD,M_店舗.店舗CD,M_店舗.店舗名称,M_店舗ﾒﾆｭｰ部門.ﾒﾆｭｰ部門CD "
        dbSQL = dbSQL & " FROM M_店舗 "
        dbSQL = dbSQL & " LEFT JOIN (select * from M_店舗ﾒﾆｭｰ部門 where ﾒﾆｭｰ部門CD = " & agDataTable(MenuBCD, 0) & ") as M_店舗ﾒﾆｭｰ部門 "
        dbSQL = dbSQL & " ON M_店舗ﾒﾆｭｰ部門.企業CD = M_店舗.企業CD "
        dbSQL = dbSQL & " AND M_店舗ﾒﾆｭｰ部門.店舗CD = M_店舗.店舗CD "
        dbSQL = dbSQL & " WHERE M_店舗.企業CD = " & agDataTable(KigyoCD, 0)
        dbSQL = dbSQL & " AND M_店舗.店舗CD = " & agarrTenpo(0, i)
        xRs.ActiveConnection = adoConn
        xRs.Source = dbSQL
        xRs.CursorType = adOpenKeyset
        xRs.LockType = adLockOptimistic
        xRs.Open
        
        If xRs.EOF = True Then
            Call asErrorSet("店舗コード「" & agarrTenpo(0, i) & "」未更新(店舗マスタ不備のため)")
            Call csPutLog("afDataTouroku", "店舗コード「" & agarrTenpo(0, i) & "」未更新(店舗マスタ不備のため);" & dbSQL, "Err_gmp990")
            xRs.Close
            Set xRs = Nothing
        Else
            If IsNull(xRs("ﾒﾆｭｰ部門CD")) = True Or xRs("ﾒﾆｭｰ部門CD") = "" Then
                Call asErrorSet("店舗コード「" & agarrTenpo(0, i) & "」未更新(店舗メニュー部門不備のため)")
                Call csPutLog("afDataTouroku", "店舗コード「" & agarrTenpo(0, i) & "」未更新(店舗マスタ不備のため);" & dbSQL, "Err_gmp990")
                xRs.Close
                Set xRs = Nothing
            Else
                agDataTable(GyotaiCD, 0) = xRs("業態CD")
                agDataTable(TenpoCD, 0) = xRs("店舗CD")
                xRs.Close
                Set xRs = Nothing
                
                adoConn.BeginTrans      'トランザクション開始
                StartChk = True         'トランザクションフラグ

                dbSQL = "SELECT * FROM M_店舗ﾒﾆｭｰ "
                dbSQL = dbSQL & " WHERE 企業CD = " & agDataTable(KigyoCD, 0)
                dbSQL = dbSQL & " AND 店舗CD = " & agDataTable(TenpoCD, 0)
                dbSQL = dbSQL & " AND ﾒﾆｭｰCD = '" & agDataTable(MenuCD, 0) & "' "
                xRs.ActiveConnection = adoConn
                xRs.Source = dbSQL
                xRs.CursorType = adOpenKeyset
                xRs.LockType = adLockOptimistic
                xRs.Open
                If xRs.EOF = True Then
                    'INSERT
                    xRs.Close
                    Set xRs = Nothing
                    dbSQL = "insert into M_店舗ﾒﾆｭｰ (企業CD,業態CD,店舗CD,ﾒﾆｭｰ部門CD,ﾒﾆｭｰCD,ﾒﾆｭｰ名称 "
                    dbSQL = dbSQL & ", 売価,原価,原価率,終了日,予約日,新予約日 "
                    dbSQL = dbSQL & ", 発注ﾘｰﾄﾞﾀｲﾑ, 消費税区分,消費税率区分 "
                    dbSQL = dbSQL & ", ﾕｰｻﾞID,更新日付) "
                    dbSQL = dbSQL & " values "
                    dbSQL = dbSQL & " (" & agDataTable(KigyoCD, 0)
                    dbSQL = dbSQL & ", " & agDataTable(GyotaiCD, 0)
                    dbSQL = dbSQL & ", " & agDataTable(TenpoCD, 0)
                    dbSQL = dbSQL & ", " & agDataTable(MenuBCD, 0)
                    dbSQL = dbSQL & ", '" & agDataTable(MenuCD, 0) & "' "
                    dbSQL = dbSQL & ", '" & agDataTable(MenuNM, 0) & "' "
                    dbSQL = dbSQL & ", " & agDataTable(Baika, 0)
                    dbSQL = dbSQL & ", " & agDataTable(Genka, 0)
                    dbSQL = dbSQL & ", " & agDataTable(GenkaRitu, 0)
                    dbSQL = dbSQL & ", '9999/99/99'"
                    dbSQL = dbSQL & ", '" & agDataTable(YoyakuYMD, 0) & "' "
                    dbSQL = dbSQL & ", '9999/99/99' "
                    dbSQL = dbSQL & ", " & agDataTable(LeadTime, 0)
                    dbSQL = dbSQL & ", " & agDataTable(ZeiKubun, 0)
                    dbSQL = dbSQL & ", " & agDataTable(ZeiritsuKubun, 0)
                    dbSQL = dbSQL & ", '" & agDataTable(UserID, 0) & "' "
                    dbSQL = dbSQL & ", '" & agDataTable(KoushinYMD, 0) & "')"
                Else
                    'UPDATE
                    If agDataTable(YoyakuYMD, 0) <= xRs("予約日") Then
                        '現
                        dbSQL = "UPDATE M_店舗ﾒﾆｭｰ SET "
                        dbSQL = dbSQL & " 予約日 = '" & agDataTable(YoyakuYMD, 0) & "' "
                        dbSQL = dbSQL & ", ﾒﾆｭｰ名称 = '" & agDataTable(MenuNM, 0) & "' "
                        dbSQL = dbSQL & ", ﾒﾆｭｰ部門CD = " & agDataTable(MenuBCD, 0)
                        dbSQL = dbSQL & ", 売価 = " & agDataTable(Baika, 0)
                        dbSQL = dbSQL & ", 原価 = " & agDataTable(Genka, 0)
                        dbSQL = dbSQL & ", 原価率 = " & agDataTable(GenkaRitu, 0)
                        dbSQL = dbSQL & ", 発注ﾘｰﾄﾞﾀｲﾑ = " & agDataTable(LeadTime, 0)
                        dbSQL = dbSQL & ", 消費税区分 = " & agDataTable(ZeiKubun, 0)
                        dbSQL = dbSQL & ", 消費税率区分 = " & agDataTable(ZeiritsuKubun, 0)
                        dbSQL = dbSQL & ", ﾕｰｻﾞID = '" & agDataTable(UserID, 0) & "' "
                        dbSQL = dbSQL & ", 更新日付 = '" & agDataTable(KoushinYMD, 0) & "' "
                        dbSQL = dbSQL & " WHERE 企業CD = " & agDataTable(KigyoCD, 0)
                        dbSQL = dbSQL & " AND 店舗CD = " & agDataTable(TenpoCD, 0)
                        dbSQL = dbSQL & " AND ﾒﾆｭｰCD = '" & agDataTable(MenuCD, 0) & "' "
                    Else
                        '新
                        dbSQL = "UPDATE M_店舗ﾒﾆｭｰ SET "
                        dbSQL = dbSQL & " 新予約日 = '" & agDataTable(YoyakuYMD, 0) & "' "
                        dbSQL = dbSQL & ", 新ﾒﾆｭｰ名称 = '" & agDataTable(MenuNM, 0) & "' "
                        dbSQL = dbSQL & ", 新ﾒﾆｭｰ部門CD = " & agDataTable(MenuBCD, 0)
                        dbSQL = dbSQL & ", 新売価 = " & agDataTable(Baika, 0)
                        dbSQL = dbSQL & ", 新原価 = " & agDataTable(Genka, 0)
                        dbSQL = dbSQL & ", 新原価率 = " & agDataTable(GenkaRitu, 0)
                        dbSQL = dbSQL & ", 新発注ﾘｰﾄﾞﾀｲﾑ = " & agDataTable(LeadTime, 0)
                        dbSQL = dbSQL & ", 新消費税区分 = " & agDataTable(ZeiKubun, 0)
                        dbSQL = dbSQL & ", 新消費税率区分 = " & agDataTable(ZeiritsuKubun, 0)
                        dbSQL = dbSQL & ", ﾕｰｻﾞID = '" & agDataTable(UserID, 0) & "' "
                        dbSQL = dbSQL & ", 更新日付 = '" & agDataTable(KoushinYMD, 0) & "' "
                        dbSQL = dbSQL & " WHERE 企業CD = " & agDataTable(KigyoCD, 0)
                        dbSQL = dbSQL & " AND 店舗CD = " & agDataTable(TenpoCD, 0)
                        dbSQL = dbSQL & " AND ﾒﾆｭｰCD = '" & agDataTable(MenuCD, 0) & "' "
                    End If
                    xRs.Close
                    Set xRs = Nothing
                End If
  
                If cAdoExecSql(dbSQL, False) = False Then GoTo ErrorHandler
                
                'M_ﾒﾆｭｰ分類選択の登録
                If agExistMenuBunruiKubun Then
                    If afMenuBunruiSentakuTouroku() = False Then GoTo ErrorHandler
                End If

                adoConn.CommitTrans                                                     'コミット
                StartChk = False                                                        'トランザクションフラグ

                '更新ﾌﾗｸﾞON
                xFlg = 1
                '店舗毎更新件数カウント
                agarrTenpo(2, i) = CLng(agarrTenpo(2, i)) + 1
            End If
        End If
    Next
    
    '更新対象件数
    aglngKoushinCnt = aglngKoushinCnt + 1
    
    If xFlg = 0 Then
        '未更新件数
        aglngMisyoriCnt = aglngMisyoriCnt + 1
    End If
    
    If agErrMsg <> "" Then
        'いずれかの店舗の未処理件数(未更新含む)
        aglngTenpoMisyoriCnt = aglngTenpoMisyoriCnt + 1
    End If
    
    afDataTouroku = True
       
    Exit Function
'*------------------*
'*   異常終了処理    *
'*------------------*
ErrorHandler:
    agErrMsg_ASPIT = Err.Description
    Call csPutLog("afDataTouroku", agErrMsg_ASPIT & " ;" & dbSQL, "Err_gmp990")
    If StartChk = True Then
        adoConn.RollbackTrans                                               'ロールバック
    End If
End Function

Private Function afCopyCsv(xGyoStr As String, xFreefile_cp As Integer) As Boolean
'************************************************************************
'*  関数名　　: Private Function afMakeFile_Head() As Boolean
'*  版数　　　: 001
'*  機能概要　: CSVファイルのコピー(1行ごと)(エラーのみ)
'*  引数　　　: xGyoStr As String 行文字列
'*  引数　　　: xFreefile_cp As Integer ファイル番号
'*  戻り値　　: True : 成功 ,False : 異常終了
'*  備考　　　: 項目が多いものに関しては切捨て
'*  更新履歴　: 2002/09/17 Ver 001 版数を001とする  by みやぎ
'************************************************************************
    Dim xFilelength As Long
    Dim xDataStr    As String
    Dim xCnt        As Integer
    Dim xCSVCnt     As Integer
    Dim xQuote      As Integer

    afCopyCsv = False
On Error GoTo ErrorHandler
  
    xDataStr = ""
    xCnt = 0
    
    '企業CDがNULLの場合
    If xGyoStr <> "" And Left(xGyoStr, 1) <> "," Then
        xCSVCnt = agintCSVCnt
    Else
        xCSVCnt = agintCSVCnt - 1
    End If
    
    If agFlgBagu = 13 Then
        xDataStr = xGyoStr  'ファーマットエラー
    Else
        For xCnt = 0 To xCSVCnt
            If Left(xGyoStr, 1) = "" And xCnt <= agintCSVCnt + 1 Then
                 xDataStr = xDataStr & ","
            Else
                xDataStr = xDataStr & Left(xGyoStr, 1)
                xGyoStr = Right(xGyoStr, Len(xGyoStr) - 1)
                Do Until Left(xGyoStr, 1) = "," Or Left(xGyoStr, 1) = ""
                    '項目が少ない場合はカンマを足す
                    xDataStr = xDataStr & Left(xGyoStr, 1)
                    xGyoStr = Right(xGyoStr, Len(xGyoStr) - 1)
                    If Left(xGyoStr, 1) = Chr(34) Then
                        If xQuote = 1 Then
                            xQuote = 0
                        Else
                            xQuote = 1
                        End If
                    End If
                Loop
            End If
        Next
    End If
    
    xGyoStr = xDataStr
    
    'ファイルサイズ取得
    xFilelength = LOF(xFreefile_cp)
    
    If agTopFlg = True Then
        xGyoStr = xGyoStr & ",ｴﾗｰﾒｯｾｰｼﾞ," & Chr(13) & Chr(10)
        Put xFreefile_cp, xFilelength + 1, xGyoStr
        agTopFlg = False
    Else
        'エラーメッセージ追加
        xGyoStr = xGyoStr & "," & agErrMsg & "," & Chr(13) & Chr(10)
        Put xFreefile_cp, xFilelength + 1, xGyoStr
    End If
    
    afCopyCsv = True
    Exit Function
'*------------------*
'*   異常終了処理    *
'*------------------*
ErrorHandler:
    agErrMsg_ASPIT = Err.Description
    Call csPutLog("afDataTouroku", agErrMsg_ASPIT & " ;" & xGyoStr, "Err_gmp990")
    On Error GoTo 0

End Function

Private Function StrCount2(xStr As String, ByRef xZenkakuFlg As Boolean) As Integer
'************************************************************************
'*  関数名　　: Public Function StrCount() As Integer
'*  版数　　　: 001
'*  機能概要　: 文字列の文字数をカウント(両端のスペースは除く)
'*  引数　　　: xStr As String : 対象文字列
'*  引数　　　: xZenkakuFlg As Boolean) : 全角文字含,True 無,False
'*  戻り値　　: 文字数
'*  備考　　　:
'*  更新履歴　: 2002/09/17 Ver 001 版数を001とする  by 志藤
'************************************************************************
    Dim i       As Integer
    Dim xResult As Integer
    
    If IsNull(xStr) Then
        StrCount2 = 0
        Exit Function
    End If
    
    xZenkakuFlg = False
    xResult = 0
    xStr = Trim(xStr)
    For i = 1 To Len(xStr)
        If Asc(Mid(xStr, i, 1)) >= 0 And Asc(Mid(xStr, i, 1)) <= &HFF Then
        '半角文字
            xResult = xResult + 1
        Else
        '全角文字
            xResult = xResult + 2
            xZenkakuFlg = True
        End If
    Next
    StrCount2 = xResult

End Function

Sub asErrorSet(Msg As String)
'********************************************************************************
'*  関数名　　: asErrorSet
'*  版数　　　: 001
'*  機能概要　: ｴﾗｰﾒｯｾｰｼﾞｾｯﾄ
'*  引数　　　: Msg:エラーメッセージ
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2002/09/17 Ver 001 版数を001とする  by 宮城
'********************************************************************************
    If agErrMsg <> "" Then
        agErrMsg = agErrMsg & "・" & Msg
    Else
        agErrMsg = Msg
    End If

End Sub

Sub asSetLogData(xFileName As String)
'************************************************************************
'* 関数名　　: asSetLogData()
'* 版数　　　: 001
'* 機能概要　: ﾒｯｾｰｼﾞ作成
'* 引数　　　: xFileName: ファイル名
'* 戻り値　　:
'* 備考　　　:
'* 更新履歴　: 2002/09/17 Ver 001 版数を001とする  by 宮城
'************************************************************************
    Dim apIdx       As Long
    Dim apstrMail   As String
    Dim aplngCnt    As Long
    Dim xKigyo      As String
    Dim xFile       As String
    Dim xobj        As Object
    
    On Error Resume Next
    
    aplngCnt = aglngErrorCnt          'エラーor未処理の有無
    
    If xComtype = 3 Then    'ログインユーザが企業時
        'FC対応 → 追加：ここでの企業CDはセッション変数値(通常もFCも利用企業CDとなる)
        Call cDaoGetData("M_ユーザ", "ﾒｰﾙｱﾄﾞﾚｽ", "企業CD = " & agKigyocd & " AND ﾕｰｻﾞID='" & agstrUser & "'", apstrMail)
        If apstrMail = "" Then
            Call cDaoGetData("M_企業", "ASP担当窓口ﾒｰﾙｱﾄﾞﾚｽ", "企業CD = " & agKigyocd & "", apstrMail)
        End If
        'ここまで
        Call cDaoGetData("M_企業", "企業略称", "企業CD = " & agKigyocd & "", xKigyo)
    Else                    'ログインユーザがASPIT時
        'FC対応 → 追加
        Call cDaoGetData("M_ユーザ", "ﾒｰﾙｱﾄﾞﾚｽ", "利用者区分=1 AND ﾕｰｻﾞID='" & agstrUser & "'", apstrMail)
        If apstrMail = "" Then
            Call cDaoGetData("M_ｺﾝﾄﾛｰﾙ", "CSV更新送信ｱﾄﾞﾚｽ", "ID=1", apstrMail)
        End If
        'ここまで
        xKigyo = ""
    End If
    
    xFile = xFileName
    '更新前処理中のエラー、システムエラー時は「else」へ
    If agTopFlg = False And CStr(agErrMsg_ASPIT) = "" Then
        ReDim Preserve agstrLogData(6, 3 + UBound(agarrTenpo, 2))
        For apIdx = 0 To UBound(agstrLogData, 2)
            agstrLogData(0, apIdx) = "gmp990"   'ﾌﾟﾛｸﾞﾗﾑID
            agstrLogData(1, apIdx) = apstrMail  'ﾒｰﾙｱﾄﾞﾚｽ
            If aplngCnt <> 0 Then
                agstrLogData(2, apIdx) = "T" & xFile      'ﾌｧｲﾙ名
            Else
                agstrLogData(2, apIdx) = ""               'ﾌｧｲﾙ名
            End If
            
            If UBound(agstrLogData, 2) = apIdx Then
                agstrLogData(3, apIdx) = 99999      '行番号
            Else
                agstrLogData(3, apIdx) = apIdx      '行番号
            End If
            
            agstrLogData(4, apIdx) = xKigyo     '企業名
            agstrLogData(5, apIdx) = ""         '営業所名
            If (aplngCnt - aglngTenpoMisyoriCnt) <> 0 Then
                'エラー有り
                'ﾒｯｾｰｼﾞ
                Select Case apIdx
                Case 0
                    agstrLogData(6, apIdx) = "～店舗メニュー更新_異常終了～"   'subject
                Case 1
                    agstrLogData(6, apIdx) = "データ更新処理でエラーが発生しました"
                End Select
            Else
                '正常終了
                'ﾒｯｾｰｼﾞ
                Select Case apIdx
                Case 0
                    agstrLogData(6, apIdx) = "～店舗メニュー_結果報告～"   'subject
                Case 1
                    agstrLogData(6, apIdx) = "正常終了"
                End Select
            End If
            
            If apIdx = 2 Then
                agstrLogData(6, apIdx) = "入力件数 =" & aglngNyuryokuCnt & "件 更新対象件数=" & aglngKoushinCnt & "件"
                If aglngMisyoriCnt <> 0 Then
                    '未更新有り
                    agstrLogData(6, apIdx) = agstrLogData(6, apIdx) & " 未更新件数 = " & aglngMisyoriCnt & "件"
                End If
                If aglngErrorCnt - aglngTenpoMisyoriCnt <> 0 Then
                    'エラー有り
                    agstrLogData(6, apIdx) = agstrLogData(6, apIdx) & " 発生エラー件数 = " & aglngErrorCnt - aglngTenpoMisyoriCnt & "件"
                End If
            End If
            
            '店舗毎の更新件数
            If apIdx > 2 Then
                agstrLogData(6, apIdx) = "店舗 " & agarrTenpo(0, apIdx - 3) & "：" & agarrTenpo(1, apIdx - 3) & " 更新件数 = " & agarrTenpo(2, apIdx - 3) & "件"
            End If
        Next
    Else
        ReDim Preserve agstrLogData(6, 2)
        For apIdx = 0 To UBound(agstrLogData, 2)
            agstrLogData(0, apIdx) = "gmp990"   'ﾌﾟﾛｸﾞﾗﾑID
            agstrLogData(1, apIdx) = apstrMail  'ﾒｰﾙｱﾄﾞﾚｽ
            agstrLogData(2, apIdx) = "T" & xFile      'ﾌｧｲﾙ名
            agstrLogData(3, apIdx) = apIdx      '行番号
            agstrLogData(4, apIdx) = xKigyo     '企業名
            agstrLogData(5, apIdx) = ""         '営業所名
            'ﾒｯｾｰｼﾞ
            Select Case apIdx
            Case 0
                agstrLogData(6, apIdx) = "～店舗メニュー_異常終了～"   'subject
            Case 1
                agstrLogData(6, apIdx) = "データ読み込み処理でエラーが発生しました"
            Case 2
                agstrLogData(6, apIdx) = agErrMsg_ASPIT
                agstrLogData(3, apIdx) = 99999      '行番号
            End Select
        Next
        
        Set xobj = Nothing
    End If
    
End Sub

Private Function GetUnusedDrive(xChoseDrive As String, ByRef xResultDrive As String) As Boolean
'************************************************************************
'*  関数名　　: Private Function GetUnusedDrive(xChoseDrive As String) As String
'*  版数　　　: 001
'*  機能概要　: 空きドライブを取得
'*  引数　　　: xChoseDrive As String 初回検索時指定ドライブ("X:")
'*  　　　　　: xResultDrive As String 検索結果ドライブ("X:")
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　: xChoseDriveは空文字でも可
'*  更新履歴　:
'************************************************************************
    Dim FS                      'FileSystemObject
    Dim i           As Integer
    Dim xDrive(20)  As String

    GetUnusedDrive = False
    xResultDrive = ""
    Set FS = CreateObject("Scripting.FileSystemObject")
    
    If xChoseDrive <> "" And Len(xChoseDrive) = 2 Then
    '指定ドライブを検索
        If Not FS.DriveExists(xChoseDrive) Then
            xResultDrive = xChoseDrive
            Set FS = Nothing
            GetUnusedDrive = True
            Exit Function
        End If
    End If
    
    xDrive(0) = "O:"
    xDrive(1) = "P:"
    xDrive(2) = "Q:"
    xDrive(3) = "R:"
    xDrive(4) = "S:"
    xDrive(5) = "T:"
    xDrive(6) = "U:"
    xDrive(7) = "V:"
    xDrive(8) = "W:"
    xDrive(9) = "X:"
    xDrive(10) = "Y:"
    xDrive(11) = "Z:"
    xDrive(12) = "F:"
    xDrive(13) = "G:"
    xDrive(14) = "H:"
    xDrive(15) = "I:"
    xDrive(16) = "J:"
    xDrive(17) = "K:"
    xDrive(18) = "L:"
    xDrive(19) = "M:"
    xDrive(20) = "N:"

    For i = 0 To UBound(xDrive, 1)
        If Not FS.DriveExists(xDrive(i)) Then
            xResultDrive = xDrive(i)
            Set FS = Nothing
            GetUnusedDrive = True
            Err.Clear
            Exit Function
        End If
    Next
    Set FS = Nothing

End Function

Private Function afMenuBunruiSentakuTouroku() As Boolean
'************************************************************************
'*  関数名　　: Private Function afMenuBunruiSentakuTouroku() As Boolean
'*  版数　　　: 001
'*  機能概要　: M_ﾒﾆｭｰ分類選択にデータ登録
'*  引数　　　:
'*  戻り値　　: True : 成功 ,False : 異常終了
'*  備考　　　:
'*  更新履歴　: 2024/04/02 Ver 001 版数を001とする V2A9-492 メニューマスタ画面統合と原価小数点対応（s-1223）  by 白水
'************************************************************************
    Dim xIdx      As Integer

On Error GoTo ErrorHandler
    afMenuBunruiSentakuTouroku = False
    
    Select Case CInt(agDataTable(MenuBunruiKubun, 0))
    Case 2 '店舗
        '事前削除
        dbSQL = " DELETE FROM M_ﾒﾆｭｰ分類選択 WHERE 企業CD = " & agDataTable(KigyoCD, 0)
        dbSQL = dbSQL & " AND Key区分 = 1 "
        dbSQL = dbSQL & " AND KeyCD = " & agDataTable(TenpoCD, 0)
        dbSQL = dbSQL & " AND ﾒﾆｭｰCD = '" & agDataTable(MenuCD, 0) & "' "
        
        If cAdoExecSql(dbSQL, False) = False Then GoTo ErrorHandler
        
        'ﾒﾆｭｰ分類1(空の場合、登録しない)
        If aglngMenuBunrui1Cnt <> -1 Then
            
            For xIdx = 0 To aglngMenuBunrui1Cnt
                dbSQL = " insert into M_ﾒﾆｭｰ分類選択 (企業CD,ﾒﾆｭｰ分類区分,ﾒﾆｭｰ分類CD,Key区分,KeyCD,ﾒﾆｭｰCD,ﾕｰｻﾞID,更新日付) "
                dbSQL = dbSQL & " values "
                dbSQL = dbSQL & " (" & agDataTable(KigyoCD, 0)
                dbSQL = dbSQL & ",1 "
                dbSQL = dbSQL & ", " & agDataTable(MenuBunruiCD1, xIdx)
                dbSQL = dbSQL & ",1 "
                dbSQL = dbSQL & ", " & agDataTable(TenpoCD, 0)
                dbSQL = dbSQL & ", " & agDataTable(MenuCD, 0)
                dbSQL = dbSQL & ", '" & agDataTable(UserID, 0) & "' "
                dbSQL = dbSQL & ", '" & agDataTable(KoushinYMD, 0) & "')"
                
                If cAdoExecSql(dbSQL, False) = False Then GoTo ErrorHandler
            Next
        End If
        
        'ﾒﾆｭｰ分類2(空の場合、登録しない)
        If aglngMenuBunrui2Cnt <> -1 Then
            
            For xIdx = 0 To aglngMenuBunrui2Cnt
                dbSQL = " insert into M_ﾒﾆｭｰ分類選択 (企業CD,ﾒﾆｭｰ分類区分,ﾒﾆｭｰ分類CD,Key区分,KeyCD,ﾒﾆｭｰCD,ﾕｰｻﾞID,更新日付) "
                dbSQL = dbSQL & " values "
                dbSQL = dbSQL & " (" & agDataTable(KigyoCD, 0)
                dbSQL = dbSQL & ",2 "
                dbSQL = dbSQL & ", " & agDataTable(MenuBunruiCD2, xIdx)
                dbSQL = dbSQL & ",1 "
                dbSQL = dbSQL & ", " & agDataTable(TenpoCD, 0)
                dbSQL = dbSQL & ", " & agDataTable(MenuCD, 0)
                dbSQL = dbSQL & ", '" & agDataTable(UserID, 0) & "' "
                dbSQL = dbSQL & ", '" & agDataTable(KoushinYMD, 0) & "')"
                
                If cAdoExecSql(dbSQL, False) = False Then GoTo ErrorHandler
            Next
        End If
        
        '[M_ﾒﾆｭｰ]でも[M_店舗ﾒﾆｭｰ]でも未使用ならKey区分＝2のDELETEを実行
        dbSQL = " DELETE FROM M_ﾒﾆｭｰ分類選択 WHERE 企業CD = " & agDataTable(KigyoCD, 0)
        dbSQL = dbSQL & " AND ﾒﾆｭｰ分類区分 IN (1,2) "
        dbSQL = dbSQL & " AND KeyCD = (SELECT [業態CD] FROM [M_店舗] WHERE [企業CD] = " & agDataTable(KigyoCD, 0) & " AND [店舗CD] = " & agDataTable(TenpoCD, 0) & ")"
        dbSQL = dbSQL & " AND ﾒﾆｭｰCD = '" & agDataTable(MenuCD, 0) & "' "
        dbSQL = dbSQL & " AND Key区分      = 2 "
        dbSQL = dbSQL & " AND ( "
        dbSQL = dbSQL & "  SELECT COUNT(*) FROM M_ﾒﾆｭｰ "
        dbSQL = dbSQL & "  WHERE M_ﾒﾆｭｰ.企業CD = M_ﾒﾆｭｰ分類選択.企業CD"
        dbSQL = dbSQL & "  AND M_ﾒﾆｭｰ.業態CD = M_ﾒﾆｭｰ分類選択.KeyCD"
        dbSQL = dbSQL & "  AND M_ﾒﾆｭｰ.ﾒﾆｭｰCD =M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰCD"
        dbSQL = dbSQL & " ) = ("
        dbSQL = dbSQL & "  SELECT COUNT(DISTINCT TMP.[KeyCD])"
        dbSQL = dbSQL & "  FROM [M_ﾒﾆｭｰ分類選択] AS TMP "
        dbSQL = dbSQL & "  WHERE TMP.企業CD = M_ﾒﾆｭｰ分類選択.企業CD"
        dbSQL = dbSQL & "  AND TMP.KeyCD = M_ﾒﾆｭｰ分類選択.KeyCD"
        dbSQL = dbSQL & "  AND TMP.ﾒﾆｭｰCD =M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰCD"
        dbSQL = dbSQL & "  AND TMP.[Key区分] = 0"
        dbSQL = dbSQL & " ) "
        dbSQL = dbSQL & " AND ( "
        dbSQL = dbSQL & "  SELECT COUNT(*) FROM M_店舗ﾒﾆｭｰ "
        dbSQL = dbSQL & "  WHERE M_店舗ﾒﾆｭｰ.企業CD = M_ﾒﾆｭｰ分類選択.企業CD"
        dbSQL = dbSQL & "  AND M_店舗ﾒﾆｭｰ.業態CD = M_ﾒﾆｭｰ分類選択.KeyCD"
        dbSQL = dbSQL & "  AND M_店舗ﾒﾆｭｰ.ﾒﾆｭｰCD =M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰCD"
        dbSQL = dbSQL & " ) = ("
        dbSQL = dbSQL & "  SELECT COUNT(DISTINCT TMP.[KeyCD])"
        dbSQL = dbSQL & "  FROM [M_ﾒﾆｭｰ分類選択] AS TMP "
        dbSQL = dbSQL & "  INNER JOIN M_店舗ﾒﾆｭｰ"
        dbSQL = dbSQL & "  ON M_店舗ﾒﾆｭｰ.企業CD = TMP.企業CD"
        dbSQL = dbSQL & "  AND M_店舗ﾒﾆｭｰ.ﾒﾆｭｰCD =TMP.ﾒﾆｭｰCD"
        dbSQL = dbSQL & "  AND M_店舗ﾒﾆｭｰ.店舗CD = TMP.KeyCD"
        dbSQL = dbSQL & "  AND M_店舗ﾒﾆｭｰ.業態CD = M_ﾒﾆｭｰ分類選択.KeyCD"
        dbSQL = dbSQL & "  WHERE TMP.企業CD = M_ﾒﾆｭｰ分類選択.企業CD"
        dbSQL = dbSQL & "  AND TMP.ﾒﾆｭｰCD =M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰCD"
        dbSQL = dbSQL & "  AND TMP.[Key区分] = 1"
        dbSQL = dbSQL & " )"

        If cAdoExecSql(dbSQL, False) = False Then GoTo ErrorHandler
    
    Case 1 '共通
        '事前削除
        dbSQL = " DELETE FROM M_ﾒﾆｭｰ分類選択 WHERE 企業CD = " & agDataTable(KigyoCD, 0)
        dbSQL = dbSQL & " AND Key区分 = 1 "
        dbSQL = dbSQL & " AND KeyCD = " & agDataTable(TenpoCD, 0)
        dbSQL = dbSQL & " AND ﾒﾆｭｰCD = '" & agDataTable(MenuCD, 0) & "' "
        
        If cAdoExecSql(dbSQL, False) = False Then GoTo ErrorHandler
        
        'ﾒﾆｭｰ分類1(空の場合、登録しない)
        If aglngMenuBunrui1Cnt <> -1 Then
            '事前削除
            dbSQL = " DELETE FROM M_ﾒﾆｭｰ分類選択 WHERE 企業CD = " & agDataTable(KigyoCD, 0)
            dbSQL = dbSQL & " AND Key区分 = 2 "
            dbSQL = dbSQL & " AND KeyCD = " & agDataTable(GyotaiCD, 0)
            dbSQL = dbSQL & " AND ﾒﾆｭｰCD = '" & agDataTable(MenuCD, 0) & "' "
            dbSQL = dbSQL & " AND ﾒﾆｭｰ分類区分 = 1 "
        
            If cAdoExecSql(dbSQL, False) = False Then GoTo ErrorHandler
        
            For xIdx = 0 To aglngMenuBunrui1Cnt
                dbSQL = " insert into M_ﾒﾆｭｰ分類選択 (企業CD,ﾒﾆｭｰ分類区分,ﾒﾆｭｰ分類CD,Key区分,KeyCD,ﾒﾆｭｰCD,ﾕｰｻﾞID,更新日付) "
                dbSQL = dbSQL & " values "
                dbSQL = dbSQL & " (" & agDataTable(KigyoCD, 0)
                dbSQL = dbSQL & ",1 "
                dbSQL = dbSQL & ", " & agDataTable(MenuBunruiCD1, xIdx)
                dbSQL = dbSQL & ",2 "
                dbSQL = dbSQL & ", " & agDataTable(GyotaiCD, 0)
                dbSQL = dbSQL & ", " & agDataTable(MenuCD, 0)
                dbSQL = dbSQL & ", '" & agDataTable(UserID, 0) & "' "
                dbSQL = dbSQL & ", '" & agDataTable(KoushinYMD, 0) & "')"
            
                If cAdoExecSql(dbSQL, False) = False Then GoTo ErrorHandler
            Next
        End If
        
        'ﾒﾆｭｰ分類2(空の場合、登録しない)
        If aglngMenuBunrui2Cnt <> -1 Then
        
            '事前削除
            dbSQL = " DELETE FROM M_ﾒﾆｭｰ分類選択 WHERE 企業CD = " & agDataTable(KigyoCD, 0)
            dbSQL = dbSQL & " AND Key区分 = 2 "
            dbSQL = dbSQL & " AND KeyCD = " & agDataTable(GyotaiCD, 0)
            dbSQL = dbSQL & " AND ﾒﾆｭｰCD = '" & agDataTable(MenuCD, 0) & "' "
            dbSQL = dbSQL & " AND ﾒﾆｭｰ分類区分 = 2 "
        
            If cAdoExecSql(dbSQL, False) = False Then GoTo ErrorHandler
           
            For xIdx = 0 To aglngMenuBunrui2Cnt
                dbSQL = " insert into M_ﾒﾆｭｰ分類選択 (企業CD,ﾒﾆｭｰ分類区分,ﾒﾆｭｰ分類CD,Key区分,KeyCD,ﾒﾆｭｰCD,ﾕｰｻﾞID,更新日付) "
                dbSQL = dbSQL & " values "
                dbSQL = dbSQL & " (" & agDataTable(KigyoCD, 0)
                dbSQL = dbSQL & ",2 "
                dbSQL = dbSQL & ", " & agDataTable(MenuBunruiCD2, xIdx)
                dbSQL = dbSQL & ",2 "
                dbSQL = dbSQL & ", " & agDataTable(GyotaiCD, 0)
                dbSQL = dbSQL & ", " & agDataTable(MenuCD, 0)
                dbSQL = dbSQL & ", '" & agDataTable(UserID, 0) & "' "
                dbSQL = dbSQL & ", '" & agDataTable(KoushinYMD, 0) & "')"
            
                If cAdoExecSql(dbSQL, False) = False Then GoTo ErrorHandler
            Next
        End If
        
    End Select

    afMenuBunruiSentakuTouroku = True
       
    Exit Function
'*------------------*
'*   異常終了処理    *
'*------------------*
ErrorHandler:
    agErrMsg_ASPIT = dbErrDescription
    Call csPutLog("afMenuBunruiSentakuTouroku", agErrMsg_ASPIT & " ;" & dbSQL, "Err_gmp990")
End Function







