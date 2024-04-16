Attribute VB_Name = "gmpd80"
'************************************************************************
'   プログラム名 ：CSVメニューアップロード(gmpd80)
'   2006/08/25  Revision 6.8.29     新規作成 by 安倍
'   2013/05/21  Revision 13.5.15    アップロード項目追加対応（終了日） by 江崎
'   2019/09/19  Revision 19.9.19    No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 白水
'   2024/04/04  Revision 24.4.4     V2A9-492 メニューマスタ画面統合と原価小数点対応（s-1223） by 白水
'************************************************************************
Option Explicit
Option Base 0

'upd sta Revision 24.4.4
Const agintCSVCnt = 15   ' CSV処理項目数(カンマの数) 予約日,ﾒﾆｭｰ部門CD,ﾒﾆｭｰCD,ﾒﾆｭｰ名称
                        ' ,売価,原価,原価率,発注ﾘｰﾄﾞﾀｲﾑ,ABC区分,消費税区分,消費税率区分,終了日,分類設定区分,ﾒﾆｭｰ分類1,ﾒﾆｭｰ分類2
'Const agintCSVCnt = 8
'upd end Revision 24.4.4

'upd end Revision 24.4.4
Const xMaxFld = 18      ' 企業CD,業態CD,予約日,
                        ' ﾒﾆｭｰ部門CD,ﾒﾆｭｰCD,ﾒﾆｭｰ名称,売価,原価,原価率,
                        ' 発注ﾘｰﾄﾞﾀｲﾑ,ABC区分,消費税区分,消費税率区分,ﾕｰｻﾞID,更新日付,分類設定区分,ﾒﾆｭｰ分類1,ﾒﾆｭｰ分類2
'Const xMaxFld = 13
'upd end Revision 24.4.4

Const KigyoCD = 0
Const GyotaiCD = 1
Const YoyakuYMD = 2
Const MenuBCD = 3
Const MenuCD = 4
Const MenuNM = 5
Const Baika = 6
Const Genka = 7
Const GenkaRitu = 8
Const LeadTime = 9
Const ABCKubun = 10
Const ZeiKubun = 11
Const ZeiritsuKubun = 12
'add sta Revision 13.5.15
Const SyuryoYMD = 13
'add end Revision 13.5.15
'upd sta Revision 13.5.15
'Const UserID = 12
'Const KoushinYMD = 13
Const UserID = 14
Const KoushinYMD = 15
'upd end Revision 13.5.15
Const MenuBunruiKubun = 16
Const MenuBunruiCD1 = 17
Const MenuBunruiCD2 = 18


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
Private aglngGyotaiMisyoriCnt    As Long         '業態未処理カウンタ
Private aglngErrorCnt           As Long         'エラー処理カウンタ
Private agintEndFlg             As Boolean      '処理終了フラグ
Private agFlgBagu               As Integer      '未知のエラーフラグ 1*:項目数エラー(カンマの数異常) 2:eの場所異常
Private agKigyocd               As Long         '引継ぎ企業CD
Private agSessionID             As String       '引継セッションID
Private agSakuseiDate           As String       '引継作成日付
Private agarrGyotai()            As String       '選択業態CD格納配列
Private aglngGyotaiCnt           As Long         '選択業態数
Private StartChk                As Boolean      '初回フラグ
Private agstrStartTime          As String       '起動時間
Private agstrEndTime            As String       '終了時間
Private agExistTaxRateKubun     As Boolean      '税率区分 True:存在する, False:存在しない
Private agMenuGenkaDecimalFlg   As Long         'メニュー原価小数入力フラグ
Private agMenuBunruiTable()     As String       'ﾒﾆｭｰ分類用データ格納配列
Private aglngMenuBunruiCnt      As Long         'ﾒﾆｭｰ分類数
Private aglngMenuBunrui1Cnt   As Long           'ﾒﾆｭｰ分類1数
Private aglngMenuBunrui2Cnt   As Long           'ﾒﾆｭｰ分類2数
Private agExistMenuBunruiKubun As Boolean       '分類設定区分 True:存在する, False:存在しない

Private agstrUser               As String
Private agWTKigyocd             As Long         'WT内企業CD
Private agLogFlg As String                      'ﾛｸﾞ吐出しﾌﾗｸﾞ(INIより取得)
Private agstrErrorMsg           As String       'エラーログ
Private agPosExeID As String                    'EXEID

'add sta Revision 13.5.15
Private agFileHeader()          As String       'ファイルヘッダ【インデックス…1番目:ヘッダの順番、2番目:複数チェック用、3番目:1(数値)2(文字)】
Private agarrHeaderStr()        As String       'CSVファイルのヘッダ
Private agarrGyoStr()           As String       'CSVデータ
'add emd Revision 13.5.15

Private Sub Main()
'************************************************************************
'* 関数名　　: Main()
'* 版数　　　: 001
'* 機能概要　: メニューマスタ更新
'* 引数　　　:
'* 戻り値　　:
'* 備考　　　:
'* 更新履歴　: 2006/08/25 Rev6.8.29 新規作成 by 安倍
'*  　　　 　: 2013/05/21 Rev13.5.15 アップロード項目追加対応（終了日） by 江崎
'*           : 2019/09/19 Rev19.9.19 No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 白水
'*           : 2024/04/04 Rev24.4.4  V2A9-492 メニューマスタ画面統合と原価小数点対応（s-1223） by 白水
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
    Dim apstrMail       As String

    agLogFlg = Trim(INIGetSettingString("LOG", "GMPD80", CurDir & "\CONST.INI"))
    If agLogFlg = "" Then agLogFlg = "0"
    agPosExeID = "gmpd80"
    
    '起動元判断ﾌﾗｸﾞ(1),ComType(1),セッションIDの長さ(2),セッションID(20)
    ',ワーク作成日付(19),企業CD(8),対象ファイル名(menu20020917101352.csv)(27)
    xHikisu = Command()

    '----------★★★★★★★テスト用★★★★★★★--------
'    フォルダパス + "apcsv" + 企業CD(0埋め8桁) + SESSEIONID長(0埋め桁) + SESSEIONID(0埋め20桁) + 作成日時(YYYYMMDDHHNNSS) + Session("ComType") + ASPIT_TYPE + ユーザID(空白埋め8桁)
'    Session("ComType") : 1:ASPIT管理者 2:仕入先 3:企業(本部) 4:企業(店舗)
'    ASPIT_TYPE         : 1:本番 2:デモ 3:テスト
'                                  +----+----1----+----2----+----3----+----4----+----5----+----6----+
' c:\inetpub\wwwroot\aspit\Tmpfile\apcsv7910398009992006083010064311 abehiro
''              xHikisu = "D:\Temp\apcsv7910398009000000000008495833962006082515295211 abehiro"
    
    'xHikisu = "D:\project\ZADC\csv\apcsv7900000009000000000009979000002013052314054411 abehiro"
    '----------★★★★★★★テスト用★★★★★★★--------

    '起動元判断
    apAspitType = Left(Right(xHikisu, 9), 1)
    agstrUser = LTrim(Right(xHikisu, 8))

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
    xComtype = Mid(xHikisu, Len(xHikisu) - 9, 1)

    '引継ぎSESSIONID
    agSessionID = Right(Mid(xHikisu, Len(xHikisu) - 43, 20), Mid(xHikisu, Len(xHikisu) - 45, 2))

    '引継ぎ作成日付
    agSakuseiDate = Mid(xHikisu, Len(xHikisu) - 23, 14)
    agSakuseiDate = Left(agSakuseiDate, 4) & "/" & Mid(agSakuseiDate, 5, 2) & "/" & Mid(agSakuseiDate, 7, 2) & " " & Mid(agSakuseiDate, 9, 2) & ":" & Mid(agSakuseiDate, 11, 2) & ":" & Right(agSakuseiDate, 2)

    '引継ぎ企業CD
    agKigyocd = Mid(xHikisu, Len(xHikisu) - 53, 8)

    Call cDaoGetData("WM_ﾒﾆｭｰｱｯﾌﾟﾛｰﾄﾞ", _
            "企業CD", "SESSIONID = '" & agSessionID & "' AND 作成日付='" & agSakuseiDate & "'", agWTKigyocd)

    '----------------add sta Rev13.5.15
    'ファイルヘッダ定義
    Call asGetFileHeader
    '----------------add end Rev13.5.15

    'テーブル再定義
    ReDim Preserve agDataTable(xMaxFld, 0)

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("Main", "①ファイルのパスを取得", agPosExeID, CInt(agLogFlg))
    
    'ファイルのパスを取得
    dbSQL = "SELECT 処理済相対ﾊﾟｽ FROM Z_ﾌｧｲﾙ移動管理 WHERE 移動区分 = 2"
    Select Case cDaoSel2Mem(dbSQL, xTempTbl())
        Case SQL_SUCCESS
            agPath = Left(xHikisu, Len(xHikisu) - 8) & "\"      ''\"" エスケープシーケンスをごまかすためだけのコメント
            agPath_cp = Left(Left(agPath, Len(agPath) - 52) & Right(agPath, 50), Len(agPath) - 3)
            agPath_bk = agPath_cp & "\" & xTempTbl(0, 0)        ''\"" エスケープシーケンスをごまかすためだけのコメント
            agFileNM = "menu.csv"

            'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
            Call csPutLog("Main", "①-1・" & agPath & agFileNM & " ⇒ " & Left(agFileNM, Len(agFileNM) - 4) & Mid(xHikisu, Len(xHikisu) - 23, 14) & ".csv", agPosExeID, CInt(agLogFlg))
            
            Name agPath & agFileNM As agPath & Left(agFileNM, Len(agFileNM) - 4) & Mid(xHikisu, Len(xHikisu) - 23, 14) & ".csv"
        
            agFileNM = Dir(agPath)
        Case SQL_DATA_NONE
            agErrMsg_Mail = "ファイルパスが指定されていません"
            agErrMsg_ASPIT = agErrMsg_Mail
            Call csPutLog("Main", agErrMsg_ASPIT, "Err_gmpd80")
            GoTo ErrorHandler
        Case SQL_NG
            agErrMsg_Mail = "ファイルパス取得時にエラーが起こりました"
            agErrMsg_ASPIT = agErrMsg_Mail
            Call csPutLog("Main", agErrMsg_ASPIT, "Err_gmpd80")
            GoTo ErrorHandler
    End Select

    'マスタ更新済みファイルのエラーTempファイルを削除
    If Dir(agPath & "T" & agFileNM & ".csv") <> "" Then
        Kill agPath & "T" & agFileNM & ".csv"
    End If

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("Main", "②選択店舗データを取得", agPosExeID, CInt(agLogFlg))
    
    '選択業態データを取得
    dbSQL = "select WM_ﾒﾆｭｰｱｯﾌﾟﾛｰﾄﾞ.業態CD, M_業態.業態名称, 0 from WM_ﾒﾆｭｰｱｯﾌﾟﾛｰﾄﾞ "
    dbSQL = dbSQL & " inner join M_業態 on "
    dbSQL = dbSQL & " WM_ﾒﾆｭｰｱｯﾌﾟﾛｰﾄﾞ.企業CD = M_業態.企業CD "
    dbSQL = dbSQL & " and WM_ﾒﾆｭｰｱｯﾌﾟﾛｰﾄﾞ.業態CD = M_業態.業態CD "
    dbSQL = dbSQL & " where WM_ﾒﾆｭｰｱｯﾌﾟﾛｰﾄﾞ.SESSIONID = '" & agSessionID & "' "
    dbSQL = dbSQL & " and WM_ﾒﾆｭｰｱｯﾌﾟﾛｰﾄﾞ.作成日付 = '" & agSakuseiDate & "' "
    dbSQL = dbSQL & " order by WM_ﾒﾆｭｰｱｯﾌﾟﾛｰﾄﾞ.業態CD "
    Select Case cDaoSel2Mem(dbSQL, agarrGyotai())
        Case SQL_SUCCESS
            aglngGyotaiCnt = UBound(agarrGyotai, 2) + 1
        Case SQL_DATA_NONE
            agErrMsg_ASPIT = "業態マスタが存在しません"
            Call csPutLog("Main", agErrMsg_ASPIT, "Err_gmpd80")
            GoTo ErrorHandler
        Case SQL_NG
            agErrMsg_ASPIT = "選択業態データ取得時にエラーが起こりました"
            Call csPutLog("Main", agErrMsg_ASPIT, "Err_gmpd80")
            GoTo ErrorHandler
    End Select

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("Main", "③メニュー原価小数入力フラグを取得", agPosExeID, CInt(agLogFlg))
    
    'メニュー原価小数入力フラグ取得
    If cDaoGetData("M_企業修正", "メニュー原価小数入力フラグ", "企業CD = " & agKigyocd, agMenuGenkaDecimalFlg) = False Then
        agErrMsg_ASPIT = "メニュー原価小数入力フラグ取得時にエラーが起こりました"
        Call csPutLog("Main", agErrMsg_ASPIT, "Err_gmpd80")
        GoTo ErrorHandler
    End If

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("Main", "④メニュー分類を取得", agPosExeID, CInt(agLogFlg))
    
    'ﾒﾆｭｰ分類を取得
    dbSQL = "SELECT ﾒﾆｭｰ分類区分,ﾒﾆｭｰ分類CD FROM M_ﾒﾆｭｰ分類 WHERE 企業CD = " & agKigyocd & " AND ﾒﾆｭｰ分類区分 IN (1,2)"
    Select Case cDaoSel2Mem(dbSQL, agMenuBunruiTable())
    Case SQL_SUCCESS
        aglngMenuBunruiCnt = UBound(agMenuBunruiTable, 2)
        
    Case SQL_DATA_NONE
        aglngMenuBunruiCnt = -1
    
    Case SQL_NG
        agErrMsg_ASPIT = "ﾒﾆｭｰ分類データ取得時にエラーが起こりました"
        Call csPutLog("Main", agErrMsg_ASPIT, "Err_gmpd80")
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
            Call csPutLog("Main", agErrMsg_ASPIT, "Err_gmpd80")
            GoTo ErrorHandler
        End If

        'ファイル存在チェック(処理終了時はループ離脱)
        If Dir(agPath & agFileNM) = "" Then
            If agintEndFlg = False Then
                agErrMsg_ASPIT = "処理対象ファイル「" & agFileNM & "」が指定フォルダに存在しません"
                Call csPutLog("Main", agErrMsg_ASPIT, "Err_gmpd80")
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
        aglngGyotaiMisyoriCnt = 0 '業態未処理クリア
        agTopFlg = True         '先頭行フラグクリア
        agintEndFlg = False     '最終行フラグクリア
        agMailAdd = ""          'メールアドレスクリア

        'ファイル読み込み開始
        Do While Not EOF(1)
            Line Input #xFreefile, xGyoStr
            '----------------add sta Rev13.5.15
            agarrGyoStr = Split(xGyoStr, ",")
            ''----------------add end Rev13.5.15
            agErrMsg = ""
            If agTopFlg = False Then
                '入力件数カウント
                aglngNyuryokuCnt = aglngNyuryokuCnt + 1
                '項目数チェック
                If afChkGyo(xGyoStr) = True Then
                    '行データを各データに分割
                    If afDataSet(xGyoStr) = True Then
                        '各データチェック
                        If afCheckData = True Then
                            'データ登録
                            If afDataTouroku = False Then GoTo ErrorHandler
                        End If
                    End If
                End If
            Else
                'ヘッダー項目チェック
                If afCheckHeadder(xGyoStr) = False Then
                    aglngErrorCnt = aglngErrorCnt + 1
                    If afCopyCsv(xGyoStr, xFreefile_cp) = False Then GoTo ErrorHandler

                    agErrMsg = ""
                    Do While Not EOF(1)
                        Line Input #xFreefile, xGyoStr
                        If afCopyCsv(xGyoStr, xFreefile_cp) = False Then GoTo ErrorHandler
                    Loop
                    GoTo ErrorHandler
                End If
                If InStr(xGyoStr, "消費税率区分") = 0 Then
                    agExistTaxRateKubun = False
                Else
                    agExistTaxRateKubun = True
                End If
          End If

            If (agErrMsg <> "" And agMailAdd = "") Then
                'エラー件数カウント
                aglngErrorCnt = aglngErrorCnt + 1
            End If

            'ファイルの行をコピー先テキストにコピー(全件)
            If afCopyCsv(xGyoStr, xFreefile_cp) = False Then GoTo ErrorHandler
        Loop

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
            xobj.movefile agPath & Dir(agPath & "T" & agFileName & "*"), agPath_bk & "\" & Dir(agPath & "T" & agFileName & "*")     ''"
        Loop

        Do Until Dir(agPath) = ""
            xobj.movefile agPath & Dir(agPath), agPath_bk & "\K" & Right("00000000" & agWTKigyocd, 8) & "\" & Dir(agPath)           ''"
        Loop
        Set xobj = Nothing

        agintEndFlg = True                                                      '終了ﾌﾗｸﾞON
    Loop

    agstrEndTime = Format(Now, "yyyy/mm/dd hh:nn:ss")                       '終了時間取得
    Call csInsBatchLog("gmpd80", agstrStartTime, agstrEndTime, "正常終了")   'バッチ管理ログ出力
    Call asSetLogData(agFileNM)                                             '配列にLメール用データ格納
    Call csLMailSet(agstrLogData())                                         'L_メールF更新
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("Main", "正常終了", agPosExeID, CInt(agLogFlg))
    Call cfCloseDatabase                                                    'ﾃﾞｰﾀﾍﾞｰｽ接続解除

    Exit Sub

ErrorHandler:
    agstrErrorMsg = Err.Description
    Close xFreefile
    Close xFreefile_cp

'----------------del sta Rev13.5.15   不具合発生のためコメント化(複数回起動した場合、VBのエラー発生！)
    'バックアップとして元CSVファイルの移動
'    Set xobj = CreateObject("Scripting.FileSystemObject")
'    If Not xobj.FolderExists(agPath_cp) Then
'        xobj.CreateFolder (agPath_cp) '親ﾃﾞｨﾚｸﾄﾘ(mst)の作成
'    End If
'    If Not xobj.FolderExists(agPath_bk) Then
'        xobj.CreateFolder (agPath_bk) '親ﾃﾞｨﾚｸﾄﾘ(mst\backup)の作成
'    End If

'    ' バックアップ先はバックアップディレクトリの配下の自企業CD名ディレクトリ
'    If Not xobj.FolderExists(agPath_bk & "\K" & Right("00000000" & agWTKigyocd, 8)) Then
'        ' バックアップディレクトリに自企業CDのディレクトリが無ければ作成
'        xobj.CreateFolder (agPath_bk & "\K" & Right("00000000" & agWTKigyocd, 8))
'    End If

'    Do Until Dir(agPath & "T" & agFileName & "*") = ""
'        ' エラーファイルをバックアップディレクトリに移動
'        xobj.movefile agPath & Dir(agPath & "T" & agFileName & "*"), agPath_bk & "\" & Dir(agPath & "T" & agFileName & "*")     ''"
'    Loop
'    Do Until Dir(agPath) = ""
'        xobj.movefile agPath & Dir(agPath), agPath_bk & "\K" & Right("00000000" & agWTKigyocd, 8) & "\" & Dir(agPath)       ''"
'    Loop

'    Set xobj = Nothing
'----------------del end Rev13.5.15   不具合発生のためコメント化(複数回起動した場合、VBのエラー発生！)
    
    If agErrMsg_ASPIT = "" Then agErrMsg_ASPIT = "異常終了"

    agstrEndTime = Format(Now, "yyyy/mm/dd hh:nn:ss")                                '終了時間取得
    Call csInsBatchLog("gmpd80", agstrStartTime, agstrEndTime, CStr(agErrMsg_ASPIT)) 'バッチ管理ログ出力
    Call asSetLogData(agFileNM)                                                      '配列にLメール用データ格納
    Call csLMailSet(agstrLogData())                                                  'L_メールF更新
    Call csPutLog("Main", agstrErrorMsg, "Err_gmpd80")                               'エラーログ出力
    Call cfCloseDatabase                                                             'ﾃﾞｰﾀﾍﾞｰｽ接続解除

End Sub

Private Function afCheckHeadder(ByVal xGyoStr As String) As Boolean
'************************************************************************
'*  関数名　　: Private Function afCheckHeadder() As Boolean
'*  版数　　　: 001
'*  機能概要　: 見出しをチェック
'*  引数　　　: xGyoStr As String 行文字列
'*  戻り値　　: True : 成功 ,False : 異常終了
'*  備考　　　: 並びは固定。原価率以降に項目が在る場合は無視
'*  更新履歴　: 2006/08/25 Rev6.8.29 新規作成 by 安倍
'*  　　　　　: 2013/05/21 Rev13.5.15 アップロード項目追加対応（終了日） by 江崎
'************************************************************************
    Dim apstrGyo
    Dim xHIndex        As Integer 'ヘッダインデックス
    Dim xCIndex        As Integer '比較インデックス
    Dim xblnCheckOk    As Boolean '項目が存在するかどうかのフラグ

    afCheckHeadder = False

    'add sta Rev13.5.15
    agarrHeaderStr = Split(xGyoStr, ",")
    
    '必須項目チェック
    '予約日
    'ﾒﾆｭｰ部門CD
    'ﾒﾆｭｰCD
    'ﾒﾆｭｰ名称
    For xHIndex = 0 To 3
        xblnCheckOk = False
        For xCIndex = 0 To UBound(agarrHeaderStr)
            If agFileHeader(xHIndex, 0) = agarrHeaderStr(xCIndex) Then
                xblnCheckOk = True
                Exit For
            End If
        Next
        If xblnCheckOk = False Then GoTo ErrorHandler
    Next
    'add end Rev13.5.15
    
    
    
    'upd sta Rev13.5.15
    For xCIndex = 0 To UBound(agarrHeaderStr)
        xblnCheckOk = False
        For xHIndex = 0 To UBound(agFileHeader)
            If agarrHeaderStr(xCIndex) = "" Then
                xblnCheckOk = True
                Exit For
            Else
                If agFileHeader(xHIndex, 0) = agarrHeaderStr(xCIndex) Then
                    If agFileHeader(xHIndex, 1) = "1" Then
                        'エラー(重複)
                        agFileHeader(xHIndex, 1) = "2"
                        GoTo ErrorHandler
                    Else
                        agFileHeader(xHIndex, 1) = "1"
                        xblnCheckOk = True
                        Exit For
                    End If
                End If
            End If
        Next
        If xblnCheckOk = False Then
            'ヘッダの名前エラー
            GoTo ErrorHandler
        End If
    Next    'apstrGyo = Left(xGyoStr, 36)
    'If apstrGyo <> "予約日,ﾒﾆｭｰ部門CD,ﾒﾆｭｰCD,ﾒﾆｭｰ名称,売価,原価,原価率" Then
    '    agErrMsg_ASPIT = "見出しのフォーマット、またはファイル形式が定められたものと異なります"
    '    agErrMsg = "見出しのフォーマット、またはファイル形式が定められたものと異なります"
    '    Exit Function
    'End If
    
    
    'upd end Rev13.5.15

    afCheckHeadder = True
    Exit Function

ErrorHandler:
    agErrMsg_ASPIT = "見出しのフォーマット、またはファイル形式が定められたものと異なります"
    agErrMsg = "見出しのフォーマット、またはファイル形式が定められたものと異なります"

End Function

Private Function afChkGyo(ByVal xGyoStr As String) As Boolean
'************************************************************************
'*  関数名　　: Private Function afChkGyo() As Boolean
'*  版数　　　: 001
'*  機能概要　: 行データの項目数をチェックする
'*  引数　　　: xGyoStr As String 行文字列
'*  戻り値　　: True : 成功 ,False : 異常終了
'*  備考　　　:
'*  更新履歴　: 2006/08/25 Rev6.8.29 新規作成 by 安倍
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
        If Left(apstrDate, 1) = "," Then
            wFlg = wFlg + 1
        End If
        apstrDate = Right(apstrDate, Len(apstrDate) - 1)
    Next

    '項目数をチェック
    Select Case wFlg
        Case Is < agintCSVCnt
            '項目数が少ない 規定値未達成 無視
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
'*  更新履歴　: 2006/08/25 Rev6.8.29 新規作成 by 安倍
'*  　　　　　: 2013/05/21 Rev13.5.15 アップロード項目追加対応（終了日） by 江崎
'*            : 2019/09/19 Rev19.9.19 No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 白水
'*            : 2024/04/04 Rev24.4.4  V2A9-492 メニューマスタ画面統合と原価小数点対応（s-1223） by 白水
'************************************************************************
    Dim xDataStr    As String
    Dim x1Str       As String
    Dim xcount      As Integer
    '----------------upd sta Rev13.5.15
    Dim xHIndex         'ヘッダインデックス
    Dim xDIndex         'データインデックス
    Dim xCIndex         '比較インデックス
    Dim xblnChkFlg      'データをセットしたかどうかのフラグ
    '----------------upd end Rev13.5.15
    Dim xIdx                 As Integer
    Dim agarrMenuBunruiCDStr() As String
    Dim i                      As Integer
    Dim xExistFlag             As Boolean
    aglngMenuBunrui1Cnt = -1
    aglngMenuBunrui2Cnt = -1
    agExistMenuBunruiKubun = False
    
    On Error GoTo ErrorHandler
    afDataSet = False
    
    '----------------add sta Rev13.5.15
    xDIndex = 0
    '----------------add end Rev13.5.15
    
    '----------------upd sta Rev13.5.15
    agIdx = 0
    Do
    'For agIdx = 0 To xMaxFld
    '----------------upd end Rev13.5.15
       xDataStr = ""       'クリア
        xcount = -1
        
        Select Case agIdx
            Case KigyoCD
                '企業CD
                agDataTable(agIdx, 0) = agWTKigyocd
            Case GyotaiCD
                '業態CD
                agDataTable(agIdx, 0) = ""
            Case UserID
                'ユーザID
                agDataTable(agIdx, 0) = "gmpd80"
            Case KoushinYMD
                '更新日付
                agDataTable(agIdx, 0) = agKoushinTime
            Case Else
                
               '----------------upd sta Rev13.5.15
                If agFileHeader(xDIndex, 0) <> "ｴﾗｰﾒｯｾｰｼﾞ" Then
                    xblnChkFlg = False
                    For xHIndex = xDIndex To UBound(agFileHeader)
                        If agFileHeader(xHIndex, 1) = "1" Then
                            For xCIndex = 0 To UBound(agarrHeaderStr)
                                If agFileHeader(xHIndex, 0) = agarrHeaderStr(xCIndex) Then
                                    If agarrHeaderStr(xCIndex) = "分類設定区分" Then
                                        agExistMenuBunruiKubun = True             '分類設定区分が存在する
                                    End If

                                    If UBound(agarrGyoStr) >= xCIndex Then
                                        xDataStr = agarrGyoStr(xCIndex)
                                    End If
                                    xDIndex = xHIndex + 1
                                    xblnChkFlg = True
                                    Exit For
                                End If
                            Next
                        Else
                            xblnChkFlg = True
                            xDIndex = xHIndex + 1
                        End If
                        If xblnChkFlg = True Then Exit For
                    Next
                End If
               
                'カンマがくるまで回す
                'Do Until Left(xGyoStr, 1) = "," Or Left(xGyoStr, 1) = ""
                '    xDataStr = xDataStr & Left(xGyoStr, 1)
                '    xGyoStr = Right(xGyoStr, Len(xGyoStr) - 1)
                'Loop
                '----------------upd end Rev13.5.15

                If agIdx <> MenuNM Then
                    '消費税率区分の場合
                    If agIdx = ZeiritsuKubun Then
                        If agExistTaxRateKubun = True Then
                            '全角文字を半角文字に変換した上で設定
                            agDataTable(agIdx, 0) = StrConv(xDataStr, vbNarrow)
                        Else
                            agDataTable(agIdx, 0) = "1"
                        End If
                    Else
                        If (agIdx = MenuBunruiCD1 Or agIdx = MenuBunruiCD2) And xDataStr <> "" Then
                            agarrMenuBunruiCDStr = Split(xDataStr, ";")
                            For xIdx = 0 To UBound(agarrMenuBunruiCDStr)
                                xExistFlag = False
                                If agarrMenuBunruiCDStr(xIdx) <> "" Then
                                    If Not (aglngMenuBunruiCnt = -1 And xcount >= 0) Then 'ﾒﾆｭｰ分類マスタにデータ無しの場合でCSVファイルにデータあるとエラーになるため、不要な取得は省く
                                        '初回は処理しない
                                        If xcount <> -1 Then
                                            '同じ値が存在するかチェック
                                            For i = 0 To xcount
                                                If agDataTable(agIdx, i) = agarrMenuBunruiCDStr(xIdx) Then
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
                                            agDataTable(agIdx, xcount) = agarrMenuBunruiCDStr(xIdx)
                                        End If
                                    End If
                                End If
                            Next
                            If agIdx = MenuBunruiCD1 Then
                                aglngMenuBunrui1Cnt = xcount                        'ﾒﾆｭｰ分類1の個数を設定
                            Else
                                aglngMenuBunrui2Cnt = xcount                        'ﾒﾆｭｰ分類2の個数を設定
                            End If
                        Else
                            '全角文字を半角文字に変換した上で設定
                            agDataTable(agIdx, 0) = StrConv(xDataStr, vbNarrow)
                       End If
                        
                    End If
                Else
                    ' ﾒﾆｭｰ名称の場合
                    agDataTable(agIdx, 0) = xDataStr
                End If

                If xGyoStr <> "" Then
                    xGyoStr = Right(xGyoStr, Len(xGyoStr) - 1)      '「 , 」を飛ばす
                End If
        End Select
        
        '----------------add sta Rev13.5.15
        If agIdx = KigyoCD Or _
            agIdx = GyotaiCD Or _
            agIdx = UserID Or _
            agIdx = KoushinYMD Or _
            xblnChkFlg = True Then
            agIdx = agIdx + 1
        End If
        '----------------add end Rev13.5.15
        
    '----------------upd sta Rev13.5.15
    'Next
    Loop Until agIdx > xMaxFld
    '----------------upd end Rev13.5.15

    afDataSet = True
    Exit Function

ErrorHandler:
    Call asErrorSet("ファイルに不正なデータが含まれています")
    Call csPutLog("afDataSet", Err.Description, "Err_gmpd80")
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
'*  更新履歴　: 2006/08/25 Rev6.8.29 新規作成 by 安倍
'*          　: 2012/05/29 Rev 12.5.29 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'*  　　　　　: 2013/05/21 Rev13.5.15 アップロード項目追加対応（終了日） by 江崎
'*            : 2019/09/19 Rev 19.9.19 No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 白水
'*            : 2024/04/04 Rev 24.4.4  V2A9-492 メニューマスタ画面統合と原価小数点対応（s-1223） by 白水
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
        If Replace(Replace(agDataTable(MenuCD, 0), "'", ""), """", "") <> agDataTable(MenuCD, 0) Then
            Call asErrorSet("メニューコードは半角の「""」・「’」使用できません")
        End If
        If Len(agDataTable(MenuCD, 0)) > 14 Then
            Call asErrorSet("メニューコードは14桁以内です")
        End If
    End If

    'メニュー名称
    If agDataTable(MenuNM, 0) = "" Then
        Call asErrorSet("メニュー名称は必須項目です")
    Else
        '----------------upd sta Rev13.5.15
        'If StrCount2(agDataTable(MenuNM, 0), True) > 30 Then
        '    Call asErrorSet("メニュー名称は30桁以内です")
        'End If
        If StrCount2(agDataTable(MenuNM, 0), True) > 50 Then
            Call asErrorSet("メニュー名称は50桁以内です")
        End If
        '----------------upd end Rev13.5.15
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
        If Len(agDataTable(Baika, 0)) > 6 Or agDataTable(Baika, 0) > 999999 Then
            Call asErrorSet("売価は6桁以内です")
        End If
        If agDataTable(Baika, 0) < 0 Or Format(agDataTable(Baika, 0), "#######0") <> CCur(agDataTable(Baika, 0)) Then
            Call asErrorSet("売価は正の整数を設定して下さい")
        End If
    End If

    '原価
    If IsNumeric(agDataTable(Genka, 0)) = False Then
        If agDataTable(Genka, 0) = "" Then
            '----------------upd sta Rev13.5.15
            'agDataTable(Genka, 0) = 0
            agDataTable(Genka, 0) = "0.00"
            '----------------upd sta Rev13.5.15
        Else
            Call asErrorSet("原価に数値以外が入力されています")
        End If
    Else
        '----------------upd sta Rev13.5.15
        'If Len(agDataTable(Genka, 0)) > 6 Or agDataTable(Genka, 0) > 999999 Then
        '    Call asErrorSet("原価は6桁以内です")
        'End If
        'If agDataTable(Genka, 0) < 0 Or Format(agDataTable(Genka, 0), "#######0") <> CCur(agDataTable(Genka, 0)) Then
        '    Call asErrorSet("原価は正の整数を設定して下さい")
        'End If
        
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
                xCheckErorrFlg = True
            End If
        End If
        If xCheckErorrFlg Then
            Call asErrorSet("原価は正の整数を設定して下さい")
        End If
        'If agDataTable(Genka, 0) < 0 Then
        '    Call asErrorSet("原価は正の数を設定して下さい")
        'End If
        '----------------upd end Rev13.5.15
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

    'ABC区分
    If IsNumeric(agDataTable(ABCKubun, 0)) = False Then
        If CStr(agDataTable(ABCKubun, 0)) = "" Then
            ' 空白時は初期値(商品別集計)を設定
            agDataTable(ABCKubun, 0) = "0"
        Else
            Call asErrorSet("ABC区分に数値以外が入力されています")
        End If
    Else
        If Len(CStr(agDataTable(ABCKubun, 0))) > 1 Then
            Call asErrorSet("ABC区分は1桁以内です")
        End If

        If CInt(agDataTable(ABCKubun, 0)) < 0 Or CInt(agDataTable(ABCKubun, 0)) > 1 Then
            Call asErrorSet("ABC区分は0～1の整数を設定してください")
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
    
    '----------------add sta Rev13.5.15
    ' 終了日
    If agDataTable(SyuryoYMD, 0) <> "" Then
        If agDataTable(SyuryoYMD, 0) <> "9999/99/99" Then
            If IsDate(agDataTable(SyuryoYMD, 0)) = False Then
                Call asErrorSet("終了日に日付以外が入力されています")
            Else
                agDataTable(SyuryoYMD, 0) = Format(agDataTable(SyuryoYMD, 0), "yyyy/mm/dd")
            End If
        End If
    Else
        ' 空白時は初期値(9999/99/99)を設定
        agDataTable(SyuryoYMD, 0) = "9999/99/99"
    End If
    
    '----------------add end Rev13.5.15
    
    ' 分類設定区分(存在する場合、チェックする)
    If agExistMenuBunruiKubun Then
        If IsNumeric(agDataTable(MenuBunruiKubun, 0)) = False Then
            Call asErrorSet("分類設定区分に数値以外が入力されています")
        Else
            If Len(CStr(agDataTable(MenuBunruiKubun, 0))) > 1 Then
                Call asErrorSet("分類設定区分は1桁以内です")
            End If

            If CInt(agDataTable(MenuBunruiKubun, 0)) <> 1 And CInt(agDataTable(MenuBunruiKubun, 0)) <> 2 Then
                Call asErrorSet("業態メニューの分類設定区分は1:共通か2:業態を選択してください")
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
        ' エラーが発生していない場合
        If CDbl(agDataTable(Genka, 0)) = 0 Then
            ' 原価が0であったので売価と原価率から原価を計算
            If agDataTable(Baika, 0) > 0 And CDbl(agDataTable(GenkaRitu, 0)) > 0 Then
                agDataTable(Genka, 0) = Format(agDataTable(Baika, 0) * CDbl(agDataTable(GenkaRitu, 0)) / 100, "#######0")
            Else
                agDataTable(Genka, 0) = "0"
            End If
        End If

        If CDbl(agDataTable(GenkaRitu, 0)) = 0 Then
            ' 原価率が0であったので売価と原価から原価率を計算
            If agDataTable(Baika, 0) > 0 And agDataTable(Genka, 0) > 0 Then
                agDataTable(GenkaRitu, 0) = Format(agDataTable(Genka, 0) / agDataTable(Baika, 0) * 100, "##0.00")
            Else
                agDataTable(GenkaRitu, 0) = "0.00"
            End If
        End If
        afCheckData = True
    End If

    Exit Function

ErrorHandler:
    agErrMsg_ASPIT = Err.Description
    Call csPutLog("afDataSet", agErrMsg_ASPIT, "Err_gmp990")
    On Error GoTo 0

End Function

Private Function afDataTouroku() As Boolean
'************************************************************************
'*  関数名　　: Private Function afDataTouroku() As Boolean
'*  版数　　　: 001
'*  機能概要　: M_ﾒﾆｭｰにデータ登録
'*  引数　　　:
'*  戻り値　　: True : 成功 ,False : 異常終了
'*  備考　　　:
'*  更新履歴　: 2006/08/25 Rev6.8.29 新規作成 by 安倍
'*          　: 2012/05/29 Rev 12.5.29 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'*  　　　　　: 2013/05/21 Rev13.5.15 アップロード項目追加対応（終了日）
'*  　　　　　:                       TMP_レシピ展開_メニュー のデータ削除 by 江崎
'*            : 2019/09/19 Rev 19.9.19 No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 白水
'*            : 2024/04/04 Rev 24.4.4  V2A9-492 メニューマスタ画面統合と原価小数点対応（s-1223） by 白水
'************************************************************************
    Dim xRs     As New Recordset
    Dim i       As Integer
    Dim xFlg    As Integer
    
'----------------add sta Rev13.5.15
    Dim xIndex As Integer
    Dim xHIndex As Integer
    Dim xblnUpdateChk As Boolean        'TMP_レシピ展開_メニューの削除対象チェック
    Dim xstrNewColomn                   '「新」の場合の初期値セット用
'----------------add end Rev13.5.15
    
    On Error GoTo ErrorHandler
    afDataTouroku = False
    xFlg = 0

    '選択業態でループ
    For i = 0 To UBound(agarrGyotai, 2)
        agDataTable(GyotaiCD, 0) = ""
        xblnUpdateChk = False

        ' データ存在チェック
        dbSQL = "select M_業態.企業CD, M_業態.業態CD ,M_業態.業態名称, M_ﾒﾆｭｰ部門.ﾒﾆｭｰ部門CD "
        dbSQL = dbSQL & " from M_業態 left join ( "
        dbSQL = dbSQL & " select * from M_ﾒﾆｭｰ部門 where ﾒﾆｭｰ部門CD = " & agDataTable(MenuBCD, 0)
        dbSQL = dbSQL & " ) as M_ﾒﾆｭｰ部門 on "
        dbSQL = dbSQL & " M_ﾒﾆｭｰ部門.企業CD = M_業態.企業CD and M_ﾒﾆｭｰ部門.業態CD = M_業態.業態CD "
        dbSQL = dbSQL & " where M_業態.企業CD = " & agDataTable(KigyoCD, 0)
        dbSQL = dbSQL & " and M_業態.業態CD = " & agarrGyotai(0, i)
        xRs.ActiveConnection = adoConn
        xRs.Source = dbSQL
        xRs.CursorType = adOpenKeyset
        xRs.LockType = adLockOptimistic
        xRs.Open

        If xRs.EOF = True Then
            Call asErrorSet("業態コード「" & agarrGyotai(0, i) & "」未更新(業態マスタ不備のため)")
            Call csPutLog("afDataTouroku", "業態コード「" & agarrGyotai(0, i) & "」未更新(業態マスタ不備のため);" & dbSQL, "Err_gmpd80")
           xRs.Close
            Set xRs = Nothing
        Else
            If IsNull(xRs("ﾒﾆｭｰ部門CD")) = True Or xRs("ﾒﾆｭｰ部門CD") = "" Then
                Call asErrorSet("業態コード「" & agarrGyotai(0, i) & "」未更新(メニュー部門不備のため)")
                Call csPutLog("afDataTouroku", "業態コード「" & agarrGyotai(0, i) & "」未更新(メニュー部門不備のため);" & dbSQL, "Err_gmp990")
                xRs.Close
                Set xRs = Nothing
            Else
                agDataTable(GyotaiCD, 0) = xRs("業態CD")
                xRs.Close
                Set xRs = Nothing

                adoConn.BeginTrans      'トランザクション開始
                StartChk = True         'トランザクションフラグ

                ' メニューが既に登録されているか調べる
                dbSQL = "SELECT * FROM M_ﾒﾆｭｰ "
                dbSQL = dbSQL & " WHERE 企業CD = " & agDataTable(KigyoCD, 0)
                dbSQL = dbSQL & " and 業態CD = " & agDataTable(GyotaiCD, 0)
                dbSQL = dbSQL & " AND ﾒﾆｭｰCD = '" & agDataTable(MenuCD, 0) & "'"
                xRs.ActiveConnection = adoConn
                xRs.Source = dbSQL
                xRs.CursorType = adOpenKeyset
                xRs.LockType = adLockOptimistic
                xRs.Open

                If xRs.EOF = True Then
                    ' 新規登録時処理
                    xRs.Close
                    Set xRs = Nothing
                    dbSQL = "insert into M_ﾒﾆｭｰ (企業CD,業態CD,ﾒﾆｭｰ部門CD,ﾒﾆｭｰCD,ﾒﾆｭｰCDX,ﾒﾆｭｰ名称 "
                    dbSQL = dbSQL & ", 売価,原価,原価率,終了日,予約日,新予約日 "
                    dbSQL = dbSQL & ", 発注ﾘｰﾄﾞﾀｲﾑ, ABC区分, 消費税区分, 消費税率区分 "
                    dbSQL = dbSQL & ", ﾕｰｻﾞID,更新日付) "
                    dbSQL = dbSQL & " values "
                    dbSQL = dbSQL & " (" & agDataTable(KigyoCD, 0)
                    dbSQL = dbSQL & ", " & agDataTable(GyotaiCD, 0)
                    dbSQL = dbSQL & ", " & agDataTable(MenuBCD, 0)
                    dbSQL = dbSQL & ", '" & agDataTable(MenuCD, 0) & "' "
                    dbSQL = dbSQL & ", '" & agDataTable(MenuCD, 0) & "' "
                    dbSQL = dbSQL & ", '" & agDataTable(MenuNM, 0) & "' "
                    dbSQL = dbSQL & ", " & agDataTable(Baika, 0)
                    dbSQL = dbSQL & ", " & agDataTable(Genka, 0)
                    dbSQL = dbSQL & ", " & agDataTable(GenkaRitu, 0)
                    
'----------------upd sta Rev13.5.15
                    'dbSQL = dbSQL & ", '9999/99/99' "
                    dbSQL = dbSQL & ", '" & agDataTable(SyuryoYMD, 0) & "' "
'----------------upd end Rev13.5.15
                    
                    dbSQL = dbSQL & ", '" & agDataTable(YoyakuYMD, 0) & "' "
                    dbSQL = dbSQL & ", '9999/99/99' "
                    dbSQL = dbSQL & ", " & agDataTable(LeadTime, 0)
                    dbSQL = dbSQL & ", " & agDataTable(ABCKubun, 0)
                    dbSQL = dbSQL & ", " & agDataTable(ZeiKubun, 0)
                    dbSQL = dbSQL & ", " & agDataTable(ZeiritsuKubun, 0)
                    dbSQL = dbSQL & ", '" & agDataTable(UserID, 0) & "' "
                    dbSQL = dbSQL & ", '" & agDataTable(KoushinYMD, 0) & "')"
                Else
                    'UPDATE
                    If agDataTable(YoyakuYMD, 0) <= xRs("予約日") Then
                        '現
'----------------upd sta Rev13.5.15
                        'dbSQL = "UPDATE M_ﾒﾆｭｰ SET "
                        'dbSQL = dbSQL & " 予約日 = '" & agDataTable(YoyakuYMD, 0) & "' "
                        'dbSQL = dbSQL & ", ﾒﾆｭｰ名称 = '" & agDataTable(MenuNM, 0) & "' "
                        'dbSQL = dbSQL & ", ﾒﾆｭｰ部門CD = " & agDataTable(MenuBCD, 0)
                        'dbSQL = dbSQL & ", 売価 = " & agDataTable(Baika, 0)
                        'dbSQL = dbSQL & ", 原価 = " & agDataTable(Genka, 0)
                        'dbSQL = dbSQL & ", 原価率 = " & agDataTable(GenkaRitu, 0)
                        'dbSQL = dbSQL & ", 発注ﾘｰﾄﾞﾀｲﾑ = " & agDataTable(LeadTime, 0)
                        'dbSQL = dbSQL & ", ABC区分 = " & agDataTable(ABCKubun, 0)
                        'dbSQL = dbSQL & ", 消費税区分 = " & agDataTable(ZeiKubun, 0)
                        'dbSQL = dbSQL & ", ﾕｰｻﾞID = '" & agDataTable(UserID, 0) & "' "
                        'dbSQL = dbSQL & ", 更新日付 = '" & agDataTable(KoushinYMD, 0) & "' "
                        'dbSQL = dbSQL & " WHERE 企業CD = " & agDataTable(KigyoCD, 0)
                        'dbSQL = dbSQL & " AND 業態CD = " & agDataTable(GyotaiCD, 0)
                        'dbSQL = dbSQL & " AND ﾒﾆｭｰCD = '" & agDataTable(MenuCD, 0) & "'"
                    
                        dbSQL = "UPDATE M_ﾒﾆｭｰ SET "
                        dbSQL = dbSQL & "  ﾕｰｻﾞID = '" & agDataTable(UserID, 0) & "' "
                        dbSQL = dbSQL & ", 更新日付 = '" & agDataTable(KoushinYMD, 0) & "' "
                        xHIndex = 2
                        For xIndex = 0 To UBound(agFileHeader)
                            'CSVに存在するヘッダのみ対象
                            If agFileHeader(xIndex, 1) = "1" And _
                               agFileHeader(xIndex, 3) = "0" And _
                               agFileHeader(xIndex, 0) <> "ﾒﾆｭｰCD" And _
                               agFileHeader(xIndex, 0) <> "ｴﾗｰﾒｯｾｰｼﾞ" Then
                                dbSQL = dbSQL & ","
                                dbSQL = dbSQL & agFileHeader(xIndex, 0)
                                dbSQL = dbSQL & " = "
                                '--------文字項目についてはシングルクォーテーションを付加
                                If agFileHeader(xIndex, 2) = "2" Then
                                    dbSQL = dbSQL & "'"
                                End If
                                dbSQL = dbSQL & agDataTable(xHIndex, 0)
                                '--------文字項目についてはシングルクォーテーションを付加
                                If agFileHeader(xIndex, 2) = "2" Then
                                    dbSQL = dbSQL & "'"
                                End If
                            End If
                            xHIndex = xHIndex + 1
                        Next
                        dbSQL = dbSQL & " WHERE 企業CD = " & agDataTable(KigyoCD, 0)
                        dbSQL = dbSQL & " AND 業態CD = " & agDataTable(GyotaiCD, 0)
                        dbSQL = dbSQL & " AND ﾒﾆｭｰCD = '" & agDataTable(MenuCD, 0) & "'"
                        
                        'TMP_レシピ展開_メニューの削除対象チェック
                        If agDataTable(YoyakuYMD, 0) <> xRs("予約日") Or _
                           agDataTable(SyuryoYMD, 0) <> xRs("終了日") Then
                            xblnUpdateChk = True
                        End If
'----------------upd end Rev13.5.15
                    
                    Else
                        '新
'----------------upd sta Rev13.5.15
                        'dbSQL = "UPDATE M_ﾒﾆｭｰ SET "
                        'dbSQL = dbSQL & " 新予約日 = '" & agDataTable(YoyakuYMD, 0) & "' "
                        'dbSQL = dbSQL & ", 新ﾒﾆｭｰ名称 = '" & agDataTable(MenuNM, 0) & "' "
                        'dbSQL = dbSQL & ", 新ﾒﾆｭｰ部門CD = " & agDataTable(MenuBCD, 0)
                        'dbSQL = dbSQL & ", 新売価 = " & agDataTable(Baika, 0)
                        'dbSQL = dbSQL & ", 新原価 = " & agDataTable(Genka, 0)
                        'dbSQL = dbSQL & ", 新原価率 = " & agDataTable(GenkaRitu, 0)
                        'dbSQL = dbSQL & ", 新発注ﾘｰﾄﾞﾀｲﾑ = " & agDataTable(LeadTime, 0)
                        'dbSQL = dbSQL & ", 新ABC区分 = " & agDataTable(ABCKubun, 0)
                        'dbSQL = dbSQL & ", 新消費税区分 = " & agDataTable(ZeiKubun, 0)
                        'dbSQL = dbSQL & ", ﾕｰｻﾞID = '" & agDataTable(UserID, 0) & "' "
                        'dbSQL = dbSQL & ", 更新日付 = '" & agDataTable(KoushinYMD, 0) & "' "
                        'dbSQL = dbSQL & " WHERE 企業CD = " & agDataTable(KigyoCD, 0)
                        'dbSQL = dbSQL & " AND 業態CD = " & agDataTable(GyotaiCD, 0)
                        'dbSQL = dbSQL & " AND ﾒﾆｭｰCD = '" & agDataTable(MenuCD, 0) & "'"
                    
                        dbSQL = "UPDATE M_ﾒﾆｭｰ SET "
                        dbSQL = dbSQL & "  ﾕｰｻﾞID = '" & agDataTable(UserID, 0) & "' "
                        dbSQL = dbSQL & ", 更新日付 = '" & agDataTable(KoushinYMD, 0) & "' "
                        xHIndex = 2
                        For xIndex = 0 To UBound(agFileHeader)
                            
                            '更新カラムセット
                            xstrNewColomn = agFileHeader(xIndex, 0)
                            If agFileHeader(xIndex, 0) <> "終了日" Then
                                '「終了日」項目以外は「新」を付加
                                xstrNewColomn = "新" & xstrNewColomn
                            End If
                            
                            'CSVに存在するヘッダのみ対象
                            If agFileHeader(xIndex, 1) = "1" And _
                               agFileHeader(xIndex, 3) = "0" And _
                               agFileHeader(xIndex, 0) <> "ﾒﾆｭｰCD" And _
                               agFileHeader(xIndex, 0) <> "ｴﾗｰﾒｯｾｰｼﾞ" Then
                                
                                dbSQL = dbSQL & ","
                                dbSQL = dbSQL & xstrNewColomn
                                dbSQL = dbSQL & " = "
                                '--------文字項目についてはシングルクォーテーションを付加
                                If agFileHeader(xIndex, 2) = "2" Then
                                    dbSQL = dbSQL & "'"
                                End If
                                
                                dbSQL = dbSQL & agDataTable(xHIndex, 0)
                                '--------文字項目についてはシングルクォーテーションを付加
                                If agFileHeader(xIndex, 2) = "2" Then
                                    dbSQL = dbSQL & "'"
                                End If
                            Else
                                If agFileHeader(xIndex, 1) = "0" And _
                                   agFileHeader(xIndex, 3) = "0" And _
                                   agFileHeader(xIndex, 0) <> "ﾒﾆｭｰCD" And _
                                   agFileHeader(xIndex, 0) <> "ｴﾗｰﾒｯｾｰｼﾞ" Then
                                   
                                   Select Case xstrNewColomn
                                   Case "新原価"
                                        '原価が計算されている場合は計算されている原価を使用
                                        If xstrNewColomn = "新原価" And CDbl(agDataTable(Genka, 0)) <> 0 Then
                                            dbSQL = dbSQL & "," & xstrNewColomn & " = " & agDataTable(Genka, 0)
                                        Else
                                            dbSQL = dbSQL & "," & xstrNewColomn & " = 0"
                                        End If
                                   Case "新原価率"
                                        '原価率が計算されている場合は計算されている原価率を使用
                                        If xstrNewColomn = "新原価率" And CDbl(agDataTable(GenkaRitu, 0)) <> 0 Then
                                            dbSQL = dbSQL & "," & xstrNewColomn & " = " & agDataTable(GenkaRitu, 0)
                                        Else
                                            dbSQL = dbSQL & "," & xstrNewColomn & " = 0"
                                        End If
                                   Case Else
                                        'NULLの場合は初期値をセット
                                        If IsNull(xRs(xstrNewColomn)) Then
                                            Select Case xstrNewColomn
                                            Case "新売価", "新発注ﾘｰﾄﾞﾀｲﾑ", "新ABC区分"
                                                dbSQL = dbSQL & "," & xstrNewColomn & " = 0"
                                            Case "新消費税区分", "新消費税率区分"
                                                dbSQL = dbSQL & "," & xstrNewColomn & " = 1"
                                            Case "終了日"
                                                 dbSQL = dbSQL & "," & xstrNewColomn & " = '9999/99/99'"
                                            End Select
                                        End If
                                    End Select
                                End If

                            End If
                            xHIndex = xHIndex + 1
                        Next
                        dbSQL = dbSQL & " WHERE 企業CD = " & agDataTable(KigyoCD, 0)
                        dbSQL = dbSQL & " AND 業態CD = " & agDataTable(GyotaiCD, 0)
                        dbSQL = dbSQL & " AND ﾒﾆｭｰCD = '" & agDataTable(MenuCD, 0) & "'"
                        
                        'TMP_レシピ展開_メニューの削除対象チェック
                        If agDataTable(YoyakuYMD, 0) <> xRs("新予約日") Or _
                           agDataTable(SyuryoYMD, 0) <> xRs("終了日") Then
                            xblnUpdateChk = True
                        End If
'----------------upd end Rev13.5.15
                    End If
                   
                    xRs.Close
                    Set xRs = Nothing
                End If

                If cAdoExecSql(dbSQL, False) = False Then GoTo ErrorHandler
                
                'M_ﾒﾆｭｰ分類選択の登録
                If agExistMenuBunruiKubun Then
                    If afMenuBunruiSentakuTouroku() = False Then GoTo ErrorHandler
                End If
                    
'----------------add sta Rev13.5.15
                '予約日または新予約日または終了日の変更があった場合
                If xblnUpdateChk = True Then
                    
                    'TMP_レシピ展開_メニュー のデータ削除
                    dbSQL = "DELETE FROM TMP_レシピ展開_メニュー "
                    dbSQL = dbSQL & " WHERE 企業CD = " & agDataTable(KigyoCD, 0)
                    dbSQL = dbSQL & " AND 業態CD   = " & agDataTable(GyotaiCD, 0)
                    dbSQL = dbSQL & " AND ﾒﾆｭｰCD   = '" & agDataTable(MenuCD, 0) & "'"
                    dbSQL = dbSQL & " AND NOT EXISTS ( "
                    dbSQL = dbSQL & "                 SELECT 店舗CD FROM M_店舗ﾒﾆｭｰ "
                    dbSQL = dbSQL & "                  WHERE M_店舗ﾒﾆｭｰ.企業CD = TMP_レシピ展開_メニュー.企業CD "
                    dbSQL = dbSQL & "                    AND M_店舗ﾒﾆｭｰ.店舗CD = TMP_レシピ展開_メニュー.店舗CD "
                    dbSQL = dbSQL & "                ) "
                    
                    If cAdoExecSql(dbSQL, False) = False Then GoTo ErrorHandler
                End If
'----------------add end Rev13.5.15
                
                adoConn.CommitTrans
                StartChk = False

                '更新ﾌﾗｸﾞON
                xFlg = 1
                '業態毎更新件数カウント
                agarrGyotai(2, i) = CLng(agarrGyotai(2, i)) + 1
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
        'いずれかの業態の未処理件数(未更新含む)
        aglngGyotaiMisyoriCnt = aglngGyotaiMisyoriCnt + 1
    End If

    afDataTouroku = True
    Exit Function

ErrorHandler:
    agErrMsg_ASPIT = Err.Description
    Call csPutLog("afDataTouroku", agErrMsg_ASPIT & " ;" & dbSQL, "Err_gmpd80")
    If StartChk = True Then
        adoConn.RollbackTrans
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
'*  更新履歴　: 2006/08/25 Rev6.8.29 新規作成 by 安倍
'************************************************************************
    Dim xFilelength As Long
    Dim xDataStr    As String
    Dim xCnt        As Integer
    Dim xCSVCnt     As Integer
    Dim xQuote      As Integer

    On Error GoTo ErrorHandler
    afCopyCsv = False

    xDataStr = ""
    xCnt = 0

    '企業CDがNULLの場合
    If xGyoStr <> "" And Left(xGyoStr, 1) <> "," Then
        xCSVCnt = agintCSVCnt
    Else
        xCSVCnt = agintCSVCnt - 1
    End If

    If agFlgBagu = 13 Then
        'フォーマットエラー
        xDataStr = xGyoStr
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

ErrorHandler:
    agErrMsg_ASPIT = Err.Description
    Call csPutLog("afDataTouroku", agErrMsg_ASPIT & " ;" & xGyoStr, "Err_gmpd80")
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
'*  更新履歴　: 2006/08/25 Rev6.8.29 新規作成 by 安倍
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
'*  更新履歴　: 2006/08/25 Rev6.8.29 新規作成 by 安倍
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
'* 更新履歴　: 2006/08/25 Rev6.8.29 新規作成 by 安倍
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
        Call cDaoGetData("M_ユーザ", "ﾒｰﾙｱﾄﾞﾚｽ", "企業CD = " & agKigyocd & " AND ﾕｰｻﾞID='" & agstrUser & "'", apstrMail)
        If apstrMail = "" Then
            Call cDaoGetData("M_企業", "ASP担当窓口ﾒｰﾙｱﾄﾞﾚｽ", "企業CD = " & agKigyocd & "", apstrMail)
        End If

        Call cDaoGetData("M_企業", "企業略称", "企業CD = " & agKigyocd & "", xKigyo)
    Else                    'ログインユーザがASPIT時
        Call cDaoGetData("M_ユーザ", "ﾒｰﾙｱﾄﾞﾚｽ", "利用者区分=1 AND ﾕｰｻﾞID='" & agstrUser & "'", apstrMail)
        If apstrMail = "" Then
            Call cDaoGetData("M_ｺﾝﾄﾛｰﾙ", "CSV更新送信ｱﾄﾞﾚｽ", "ID=1", apstrMail)
        End If

        xKigyo = ""
    End If

    xFile = xFileName
    '更新前処理中のエラー、システムエラー時は「else」へ
    If agTopFlg = False And CStr(agErrMsg_ASPIT) = "" Then
        ReDim Preserve agstrLogData(6, 3 + UBound(agarrGyotai, 2))
        For apIdx = 0 To UBound(agstrLogData, 2)
            agstrLogData(0, apIdx) = "gmpd80"   'ﾌﾟﾛｸﾞﾗﾑID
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

            If (aplngCnt - aglngGyotaiMisyoriCnt) <> 0 Then
                'エラー有り
                Select Case apIdx
                    Case 0
                        agstrLogData(6, apIdx) = "～メニュー更新_異常終了～"   'subject
                    Case 1
                        agstrLogData(6, apIdx) = "データ更新処理でエラーが発生しました"
                End Select
            Else
                '正常終了
                Select Case apIdx
                    Case 0
                        agstrLogData(6, apIdx) = "～メニュー_結果報告～"   'subject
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

                If aglngErrorCnt - aglngGyotaiMisyoriCnt <> 0 Then
                    'エラー有り
                    agstrLogData(6, apIdx) = agstrLogData(6, apIdx) & " 発生エラー件数 = " & aglngErrorCnt - aglngGyotaiMisyoriCnt & "件"
                End If
            End If

            '業態毎の更新件数
            If apIdx > 2 Then
                agstrLogData(6, apIdx) = "業態 " & agarrGyotai(0, apIdx - 3) & "：" & agarrGyotai(1, apIdx - 3) & " 更新件数 = " & agarrGyotai(2, apIdx - 3) & "件"
            End If
        Next
    Else
        ReDim Preserve agstrLogData(6, 2)
        For apIdx = 0 To UBound(agstrLogData, 2)
            agstrLogData(0, apIdx) = "gmpd80"   'ﾌﾟﾛｸﾞﾗﾑID
            agstrLogData(1, apIdx) = apstrMail  'ﾒｰﾙｱﾄﾞﾚｽ
            agstrLogData(2, apIdx) = "T" & xFile      'ﾌｧｲﾙ名
            agstrLogData(3, apIdx) = apIdx      '行番号
            agstrLogData(4, apIdx) = xKigyo     '企業名
            agstrLogData(5, apIdx) = ""         '営業所名

            Select Case apIdx
                Case 0
                    agstrLogData(6, apIdx) = "～メニュー_異常終了～"   'subject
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

Private Sub asGetFileHeader()
'************************************************************************
'*  関数名　　: Private Sub asGetFileHeader()
'*  版数　　　: 001
'*  機能概要　: ファイルヘッダを設定
'*  引数　　　:
'*  戻り値　　:
'*  備考　　　: 【インデックス…1番目:ヘッダの順番、2番目:複数チェック用、3番目:1(数値)2(文字)、4番目:登録テーブル　0（M_ﾒﾆｭｰ）、1（M_ﾒﾆｭｰ分類選択）】
'* 更新履歴　 : 2013/05/21 Rev13.5.15 新規作成 by 江崎
'*            : 2019/09/19 Rev 19.9.19 No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 白水
'*            : 2024/04/04 Rev 24.4.4  V2A9-492 メニューマスタ画面統合と原価小数点対応（s-1223） by 白水
'************************************************************************

    Dim i           As Integer
    ReDim agFileHeader(15, 3) As String
    
    agFileHeader(0, 0) = "予約日"
    agFileHeader(1, 0) = "ﾒﾆｭｰ部門CD"
    agFileHeader(2, 0) = "ﾒﾆｭｰCD"
    agFileHeader(3, 0) = "ﾒﾆｭｰ名称"
    agFileHeader(4, 0) = "売価"
    agFileHeader(5, 0) = "原価"
    agFileHeader(6, 0) = "原価率"
    agFileHeader(7, 0) = "発注ﾘｰﾄﾞﾀｲﾑ"
    agFileHeader(8, 0) = "ABC区分"
    agFileHeader(9, 0) = "消費税区分"
    agFileHeader(10, 0) = "消費税率区分"
    agFileHeader(11, 0) = "終了日"
    agFileHeader(12, 0) = "分類設定区分"
    agFileHeader(13, 0) = "ﾒﾆｭｰ分類1"
    agFileHeader(14, 0) = "ﾒﾆｭｰ分類2"
    agFileHeader(15, 0) = "ｴﾗｰﾒｯｾｰｼﾞ"

    agFileHeader(0, 1) = "0"
    agFileHeader(1, 1) = "0"
    agFileHeader(2, 1) = "0"
    agFileHeader(3, 1) = "0"
    agFileHeader(4, 1) = "0"
    agFileHeader(5, 1) = "0"
    agFileHeader(6, 1) = "0"
    agFileHeader(7, 1) = "0"
    agFileHeader(8, 1) = "0"
    agFileHeader(9, 1) = "0"
    agFileHeader(10, 1) = "0"
    agFileHeader(11, 1) = "0"
    agFileHeader(12, 1) = "0"
    agFileHeader(13, 1) = "0"
    agFileHeader(14, 1) = "0"
    agFileHeader(15, 1) = "0"

    agFileHeader(0, 2) = "2"
    agFileHeader(1, 2) = "1"
    agFileHeader(2, 2) = "2"
    agFileHeader(3, 2) = "2"
    agFileHeader(4, 2) = "1"
    agFileHeader(5, 2) = "1"
    agFileHeader(6, 2) = "1"
    agFileHeader(7, 2) = "1"
    agFileHeader(8, 2) = "1"
    agFileHeader(9, 2) = "1"
    agFileHeader(10, 2) = "1"
    agFileHeader(11, 2) = "2"
    agFileHeader(12, 2) = "1"
    agFileHeader(13, 2) = "1"
    agFileHeader(14, 2) = "1"
    agFileHeader(15, 2) = "2"

    For i = 0 To UBound(agFileHeader)
        If i = 12 Or i = 13 Or i = 14 Then
            agFileHeader(i, 3) = "1"    'M_ﾒﾆｭｰ分類選択
        Else
            agFileHeader(i, 3) = "0"    'M_ﾒﾆｭｰ
        End If
    Next
End Sub

Private Function afMenuBunruiSentakuTouroku() As Boolean
'************************************************************************
'*  関数名　　: Private Function afMenuBunruiSentakuTouroku() As Boolean
'*  版数　　　: 001
'*  機能概要　: M_ﾒﾆｭｰ分類選択にデータ登録
'*  引数　　　:
'*  戻り値　　: True : 成功 ,False : 異常終了
'*  備考　　　:
'*  更新履歴　: 2024/04/04 Ver 001 版数を001とする V2A9-492 メニューマスタ画面統合と原価小数点対応（s-1223）  by 白水
'************************************************************************
    Dim xIdx      As Integer

On Error GoTo ErrorHandler
    afMenuBunruiSentakuTouroku = False
    
    Select Case CInt(agDataTable(MenuBunruiKubun, 0))
    Case 2 '業態
        '事前削除
        dbSQL = " DELETE FROM M_ﾒﾆｭｰ分類選択 WHERE 企業CD = " & agDataTable(KigyoCD, 0)
        dbSQL = dbSQL & " AND Key区分 = 0 "
        dbSQL = dbSQL & " AND KeyCD = " & agDataTable(GyotaiCD, 0)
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
                dbSQL = dbSQL & ",0 "
                dbSQL = dbSQL & ", " & agDataTable(GyotaiCD, 0)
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
                dbSQL = dbSQL & ",0 "
                dbSQL = dbSQL & ", " & agDataTable(GyotaiCD, 0)
                dbSQL = dbSQL & ", " & agDataTable(MenuCD, 0)
                dbSQL = dbSQL & ", '" & agDataTable(UserID, 0) & "' "
                dbSQL = dbSQL & ", '" & agDataTable(KoushinYMD, 0) & "')"
                
                If cAdoExecSql(dbSQL, False) = False Then GoTo ErrorHandler
            Next
        End If
        
        '[M_店舗ﾒﾆｭｰ]で未使用ならKey区分＝2のDELETEを実行
        dbSQL = " DELETE FROM M_ﾒﾆｭｰ分類選択 WHERE 企業CD = " & agDataTable(KigyoCD, 0)
        dbSQL = dbSQL & " AND ﾒﾆｭｰ分類区分 IN (1,2) "
        dbSQL = dbSQL & " AND KeyCD = " & agDataTable(GyotaiCD, 0)
        dbSQL = dbSQL & " AND ﾒﾆｭｰCD = '" & agDataTable(MenuCD, 0) & "' "
        dbSQL = dbSQL & " AND Key区分      = 2 "
        dbSQL = dbSQL & " AND NOT EXISTS ("
        dbSQL = dbSQL & "  SELECT * FROM M_店舗ﾒﾆｭｰ "
        dbSQL = dbSQL & "  INNER JOIN M_店舗"
        dbSQL = dbSQL & "  ON M_店舗.企業CD = M_店舗ﾒﾆｭｰ.企業CD"
        dbSQL = dbSQL & "  AND M_店舗.店舗CD = M_店舗ﾒﾆｭｰ.店舗CD"
        dbSQL = dbSQL & "  WHERE M_ﾒﾆｭｰ分類選択.企業CD = M_店舗ﾒﾆｭｰ.企業CD"
        dbSQL = dbSQL & "  AND M_ﾒﾆｭｰ分類選択.KeyCD = M_店舗.業態CD"
        dbSQL = dbSQL & "  AND M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰCD = M_店舗ﾒﾆｭｰ.ﾒﾆｭｰCD"
        dbSQL = dbSQL & "  AND NOT EXISTS ("
        dbSQL = dbSQL & "   SELECT * FROM M_ﾒﾆｭｰ分類選択 AS TMP"
        dbSQL = dbSQL & "   WHERE TMP.企業CD = M_ﾒﾆｭｰ分類選択.企業CD"
        dbSQL = dbSQL & "   AND TMP.KeyCD = M_店舗ﾒﾆｭｰ.店舗CD"
        dbSQL = dbSQL & "   AND TMP.ﾒﾆｭｰCD = M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰCD"
        dbSQL = dbSQL & "   AND TMP.ﾒﾆｭｰ分類区分 = M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰ分類区分"
        dbSQL = dbSQL & "   AND TMP.Key区分 = 1"
        dbSQL = dbSQL & "  )"
        dbSQL = dbSQL & " )"
        
        If cAdoExecSql(dbSQL, False) = False Then GoTo ErrorHandler
        
    Case 1 '共通
        '事前削除
        dbSQL = " DELETE FROM M_ﾒﾆｭｰ分類選択 WHERE 企業CD = " & agDataTable(KigyoCD, 0)
        dbSQL = dbSQL & " AND Key区分 = 0 "
        dbSQL = dbSQL & " AND KeyCD = " & agDataTable(GyotaiCD, 0)
        dbSQL = dbSQL & " AND ﾒﾆｭｰCD = '" & agDataTable(MenuCD, 0) & "' "
        
        If cAdoExecSql(dbSQL, False) = False Then GoTo ErrorHandler
        
        '事前削除
        dbSQL = " DELETE FROM M_ﾒﾆｭｰ分類選択 WHERE 企業CD = " & agDataTable(KigyoCD, 0)
        dbSQL = dbSQL & " AND Key区分 = 2 "
        dbSQL = dbSQL & " AND KeyCD = " & agDataTable(GyotaiCD, 0)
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
    agErrMsg_ASPIT = Err.Description
    Call csPutLog("afMenuBunruiSentakuTouroku", agErrMsg_ASPIT & " ;" & dbSQL, "Err_gmpd80")
End Function





