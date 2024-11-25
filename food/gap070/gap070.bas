Attribute VB_Name = "gap070"
'************************************************************************
'*  ファイル名  : gap070
'*  機能概要    : ASP送信ﾃﾞｰﾀ更新
'*  備考        :
'*  更新履歴    : 2001/08/07 Ver 1.0.0 版数を1.0.0とする  by 志藤
'*              : 2002/03/05 Ver 1.4.2 同時実行等による更新失敗対策  by 志藤
'*              : 2002/08/26 Ver 2.4.2 ｻﾝｴﾊﾞｰｱｯﾌﾟﾛｰﾄﾞ対応、不要部分削除('')  by 山村
'*              : 2002/09/11 Ver 2.6.3 勤怠Fの退勤時間を自動入力 by 宮城
'*              : 2002/09/24 Ver 2.6.3 日別ﾒﾆｭｰFの名称付け替え追加 by 宮城
'*              : 2002/10/24 Ver 2.8.3 日別ﾒﾆｭｰFの名称付け替え変更 by 宮城
'*              : 2003/02/14 Ver 2.8.3 CSV/DBチェック・保留テーブル登録 by 不老
'*              : 2003/03/10 Ver 2.8.4 AK_日別売上Fに登録するデータはﾁｹｯﾄ・ﾒﾆｭｰ・時間Fにも登録 by 不老
'*              : 2003/03/13 Ver 2.8.4 要保留テーブル登録時、AK_履歴Fを参照し売上額が同じならば保留テーブル登録なし by 不老
'*              : 2003/03/17 Ver 2.8.4 既存データを削除して登録する　ｻﾝｴﾊﾞｰはCSV/DBチェックしない by 不老
'*              : 2003/06/04 Rev 3.6.4 売上系はWKを使用するように変更 by 山村
'*              : 2003/07/14 Rev 3.7.14 ロックフォルダが３０分以上存在する場合は削除 by 藤田
'*              : 2003/08/11 Rev 3.8.11 サンエバーＰＯＳ対応 by 藤田
'*              : 2003/12/23 Rev 3.12.23 サンエバー入力社員対応 by 山村
'*              : 2004/10/28 Rev 4.10.28 サンエバーＰＯＳ対応、及び コメント部一部削除(ソースを見やすく．．．。) by 山村
'*              : 2005/03/18 Rev 5.3.18  B_勤怠Fのレイアウト変更(新旧両方に対応) by 土谷
'*              : 2005/06/02 Rev 5.6.2  B_勤怠Fのエラーデータも処理するように修正 by 山村
'*              : 2005/09/26 Rev 5.9.26  勤怠制御マスタによる入力制御(取込制御) by 山村
'*              : 2007/02/16 Rev 7.2.16  日給,単価1～単価4UP対応 by 山村
'*              : 2009/01/13 Rev 9.1.13  勤怠 B_応援F作成機能追加対応 by 大庭
'*              : 2009/08/07 Rev 9.8.7  ファイルサーバアクセス不可障害時、エラーログ追加 by M.Iiduka
'*              : 2010/01/05 Rev 10.1.5 休憩自動打刻対応 by M.Iiduka
'*              : 2010/11/19 Rev 10.11.19 静紋データ取込、勤怠修正判断 by Yamamura
'*              : 2010/12/27 Rev 10.12.27 実働時間計算判断、バグ対応 by 土井
'*              : 2011/05/17 Rev 11.5.17 ﾌﾟﾛｼｰｼﾞｬ[PB_勤怠ｻﾌﾞ更新]の追加 by 神田
'*              : Rev 11.7.19 券売機対応 by oisi
'*              : Rev 11.8.5 勤怠バグ対応 by oisi
'*              : Rev 11.9.9 勤怠応援先人件費対応 by M.Iiduka
'*              : Rev 12.9.11 勤怠データ取込時に休憩時間が不正の場合はエラーデータとするよう修正 by 鈴木
'*              : Rev 12.10.11 券売機消費税取込み対応 by 土井
'*  　　　　　　: Rev 12.11.20 B_勤怠FのUpdateで修正ﾃﾞｰﾀの更新日付が加味されていないバグ修正 by 土井
'*  　　　　　　: 2013/05/28 Revision 13.5.28 一意制約エラー回避・G_売上出庫対象F登録処理追加 by 江崎
'*              : 2013/06/07 Rev 13.6.7 券売機取込　来店客数が0の時に販売枚数を来店客数とするロジックをコメント by 山内
'*              : Rev 14.10.27 PAの勤怠入力制御の設定処理のバグ対応 by 土井
'************************************************************************
Option Explicit

'CAB解凍API
Private Declare Function Cab Lib "cab32" (ByVal hwnd As Long, ByVal pszCmdLine As String, ByVal pszOutput As String, _
                                        ByVal dwSize As Long) As Long
'「待ち」を入れるためのAPI
Private Declare Sub Sleep Lib "Kernel32" _
     (ByVal DWMILLISECONDS As Long)
                                                                               
Dim pTime As Long
Dim pNow As String
Dim pFilePath As String
Dim pKigyoCd As String
Dim pTenpoCd As String
Dim pKbn As Integer
Dim pKoushinDataTbl() As String
Dim pLogCnt As Integer
Dim pKoushinResult As Boolean

Dim xStartTime As String
Dim xEndTime As String

Dim pNoComp As Boolean
Dim pNoCompFlg As Boolean
Dim pCabCnt As Integer

Dim agSpanDay As String

Dim pApkickFolda As String
Dim pApkickDoneFolda As String

Dim pLogNm As String

'勤怠時間計算用定数
Const ROW_TANKA As Integer = 0
Const ROW_KINMU As Integer = 1
Const ROW_REST1 As Integer = 2
Const ROW_REST2 As Integer = 3
Const ROW_REST3 As Integer = 4
Dim apstrtan() As String            '単価時間
Dim aparyWorkTime() As Currency     '計算時間
Dim agintTimeTable(95, 4) As Integer     'ﾀｲﾑﾃｰﾌﾞﾙ
Dim xFreefile As Integer
Dim aglngSuneverCD As Long          'サンエバーの企業CD
Dim agintTenpoError As Integer
Dim agintCsvDbError As Integer      '2003/02/14 ADD
Dim agintDBerrorFlg As Integer
Dim aglngErrorNumber As Currency
Dim agstrKey() As String            '2003/03/10 ADD
Dim aglngKey As Long                '2003/03/10 ADD

'*** INS-BEGIN Rev3.8.11 ***
'Dim agstr_SUNEVER_TnpoCD() As String   'サンエバー店舗ＣＤ（ＰＯＳを使用する店舗）
'*** INS-END Rev3.8.11 ***

Dim agblnCommitFlg As Boolean
Dim xLogPath As String

Private apUpdFlg As Integer         '人件費再計算ﾌﾗｸﾞ（引数から判定）

Dim apLngCommand As String
'---  2005/03/14 By土谷 Start -------------------------------------------
Const NEW_KINTAIF As Integer = 51       '新B_勤怠F項目数
Const OLD_KINTAIF As Integer = 40       '旧B_勤怠F項目数
Dim xBKintVer As Integer                'B_勤怠Fのバージョン 0:新ﾊﾞｰｼﾞｮﾝ,1:旧ﾊﾞｰｼﾞｮﾝ
Dim aparyUp() As Variant
Dim aparyTanka() As String            '単価(0:(新)基本単価,1:(新)単価1,2:(新)単価2,3:(新)単価1,4:(新)単価4,5:基本勤務時間X)
Private Zan(3) As Currency              '単価時間毎の残業時間
Private Marume As Integer               '人件費まるめ区分
'--- End-----------------------------------------------------------------

Dim apintTaikinkbn As Long          '退勤時間設定区分(0:設定無し 1:従業員 2:シフト)
Dim CngTime As String               '日付切替時間
Dim apintHasu As Integer            '端数
Dim apOuenTaiou As Integer          '勤怠応援区分(0:最新応援ﾃﾞｰﾀ優先 1:勤怠休憩含 2:前応援込 3:後応援込)
Dim apJinkenhiUpdateFlg As Integer  '人件費計算を行うか判定用ﾌﾗｸﾞ
Dim apOuenFUpdateFlg As Integer     '応援F作成を行うか判定用ﾌﾗｸﾞ

'券売機用変数 by oisi
Dim apZeiritsu As Currency          '消費税率
Dim apZeiKbn As Integer             '消費税端数区分
Dim apCfg() As String               '券売機設定

'■BT-4000用変数
Dim apstrBT4000MovePath As String   '-- BT-4000売上ﾃﾞｰﾀ移動先ﾊﾟｽ

Dim apstrPOSDataGetPath As String   '-- POSﾃﾞｰﾀ受信ﾊﾟｽ（M_ｺﾝﾄﾛｰﾙ）


Private Sub Main()
Dim apintAspitType As Integer

    xStartTime = Format(Now, "yyyy/mm/dd hh:nn:ss")
    pNoCompFlg = True
    pCabCnt = 0
    pLogNm = Format(Now, "yyyymmddhhnnss") & ".log"
    
    agLogFlg = Trim(INIGetSettingString("LOG", "GAP070", CurDir & "\CONST.INI"))
    If agLogFlg = "" Then agLogFlg = "0"
    Call csPutLog("Main", "処理開始", "gap070", CInt(agLogFlg))

    apLngCommand = Command()
                
    Call csPutLog("Main", "引数取得:" & apLngCommand, "gap070", CInt(agLogFlg))
                
    Select Case Len(apLngCommand)
    Case Is <= 1    'バッチ
        'ﾃﾞｰﾀﾍﾞｰｽ接続
        If Not (cfConnectDatabase) Then
            End
        End If
    Case Else      'キック
        apintAspitType = Right(apLngCommand, 1)
        'ﾃﾞｰﾀﾍﾞｰｽ接続
        If Not (cfConnectDatabase2(apintAspitType)) Then
            End
        End If
    End Select
    
    'タイムアウト設定
    adoConn.CommandTimeout = 300
    
    Call sasSubMain
    
    Call csPutLog("Main", "処理終了", "gap070", CInt(agLogFlg))

End Sub

Private Sub sasSubMain()

Dim xRs As New Recordset
Dim xPath As String
Dim xCsvNm() As String
Dim xTaisyoTbl() As String
Dim xKigyoTenpoTbl() As String
Dim i As Integer
Dim j As Integer
Dim xMailLogTbl() As String
Dim xMailLogTbl_tmp() As String
Dim xLogGyoCnt As Integer
Dim xCabNm As String
Dim xMailLogFlg As Boolean
Dim xHikisu As String
Dim xBatchFlg As Boolean
Dim xFileData As String
Dim FSO

Dim xKigyo As String
Dim xTenpo As String

Dim xTryCnt As Integer

'ネットワークドライブ割り当て用変数
Dim WshNetwork
Dim xDriveFlg
Dim xTime
Dim xCnt
Dim xDriveName As String
Dim xHeadFlg As Boolean

Dim xTranFlg As Boolean

Dim ErrorFlg As Integer

Dim sTemp As String

Dim xFileName As String
Dim xFileNameParts() As String
Dim xGokiNum As String
Dim xUriageDate As String
Dim xSeisanCount As String


On Error GoTo ErrorHandler

    Select Case Len(apLngCommand)
    Case Is <= 1
    'ﾊﾞｯﾁ処理
        If apLngCommand = "b" Or apLngCommand = "B" Or apLngCommand = "" Then
            If apLngCommand = "" Then
                apUpdFlg = 1        '人件費再計算ﾌﾗｸﾞOn（旧勤怠→新勤怠への移行時用ロジック･･･無条件に人件費を再計算する）
            Else
                apUpdFlg = 0        '人件費再計算ﾌﾗｸﾞOff
            End If
            apLngCommand = ""
            xBatchFlg = True
        Else
            End
            Exit Sub
        End If
    Case Else
    'キック処理
        xBatchFlg = False
    End Select
       
    xDriveFlg = False
    xCnt = 0
    xTime = ""
    
    If xBatchFlg = False Then
    End If

    Call csPutLog("sasSubMain", "集信対象企業取得", "gap070", CInt(agLogFlg))

    '集信FILE保存先PATHの取得
    dbSQL = "SELECT 集信FILE保存先PATH FROM Z_店舗管理CONTROLM WHERE RECKEY = 1"
    Select Case cDaoSel2Mem(dbSQL, xTaisyoTbl())
    Case SQL_SUCCESS
        If Right(xTaisyoTbl(0, 0), 1) = "\" Then
            pFilePath = xTaisyoTbl(0, 0)
        Else
            pFilePath = xTaisyoTbl(0, 0) & "\"
        End If
    Case SQL_DATA_NONE
        dbErrDescription = "Z_店舗管理CONTROLMが設定されていません"
        GoTo ErrorHandler
    Case SQL_NG
        GoTo ErrorHandler
    End Select

    If xBatchFlg <> False Then
        dbSQL = "SELECT M_店舗.企業CD,M_店舗.店舗CD,M_企業.企業略称,M_企業.ASP担当窓口ﾒｰﾙｱﾄﾞﾚｽ"
        dbSQL = dbSQL & ",M_店舗.店舗名称,M_配置ﾌｧｲﾙ.配置ﾌｧｲﾙ区分 "
        dbSQL = dbSQL & " FROM M_企業 INNER JOIN M_店舗"
        dbSQL = dbSQL & " ON M_企業.企業CD = M_店舗.企業CD "
        dbSQL = dbSQL & " INNER JOIN M_企業店舗別配置ﾌｧｲﾙ情報"
        dbSQL = dbSQL & " ON M_店舗.企業CD = M_企業店舗別配置ﾌｧｲﾙ情報.企業CD "
        dbSQL = dbSQL & " AND M_店舗.店舗CD = M_企業店舗別配置ﾌｧｲﾙ情報.店舗CD "
        dbSQL = dbSQL & " INNER JOIN M_配置ﾌｧｲﾙ"
        dbSQL = dbSQL & " ON M_企業店舗別配置ﾌｧｲﾙ情報.配置ﾌｧｲﾙCD=M_配置ﾌｧｲﾙ.配置ﾌｧｲﾙCD "
        dbSQL = dbSQL & " ORDER BY M_店舗.企業CD,M_店舗.店舗CD"
        Select Case cDaoSel2Mem(dbSQL, xKigyoTenpoTbl())
        Case SQL_SUCCESS
        Case SQL_DATA_NONE
            dbErrDescription = "処理対象店舗が登録されていません"
            GoTo ErrorHandler
        Case SQL_NG
            GoTo ErrorHandler
        End Select
    Else
    '指定企業店舗のみ
        '企業CD,店舗CDの取得
        xKigyo = Mid(apLngCommand, Len(apLngCommand) - 27, 8)
        xTenpo = Mid(apLngCommand, Len(apLngCommand) - 19, 4)
        
        dbSQL = "SELECT M_店舗.企業CD,M_店舗.店舗CD,M_企業.企業略称,M_企業.ASP担当窓口ﾒｰﾙｱﾄﾞﾚｽ"
        dbSQL = dbSQL & ",M_店舗.店舗名称,M_配置ﾌｧｲﾙ.配置ﾌｧｲﾙ区分 "
        dbSQL = dbSQL & " FROM M_企業 INNER JOIN M_店舗"
        dbSQL = dbSQL & " ON M_企業.企業CD = M_店舗.企業CD "
        dbSQL = dbSQL & " INNER JOIN M_企業店舗別配置ﾌｧｲﾙ情報"
        dbSQL = dbSQL & " ON M_店舗.企業CD = M_企業店舗別配置ﾌｧｲﾙ情報.企業CD "
        dbSQL = dbSQL & " AND M_店舗.店舗CD = M_企業店舗別配置ﾌｧｲﾙ情報.店舗CD "
        dbSQL = dbSQL & " INNER JOIN M_配置ﾌｧｲﾙ"
        dbSQL = dbSQL & " ON M_企業店舗別配置ﾌｧｲﾙ情報.配置ﾌｧｲﾙCD=M_配置ﾌｧｲﾙ.配置ﾌｧｲﾙCD "
        dbSQL = dbSQL & " WHERE M_店舗.企業CD = " & CLng(xKigyo) & " AND M_店舗.店舗CD = " & CLng(xTenpo)
        dbSQL = dbSQL & " ORDER BY M_店舗.企業CD,M_店舗.店舗CD"
        Select Case cDaoSel2Mem(dbSQL, xKigyoTenpoTbl())
        Case SQL_SUCCESS
        Case SQL_DATA_NONE
            dbErrDescription = "指定された企業もしくは店舗が登録されていません"
            GoTo ErrorHandler
        Case SQL_NG
            GoTo ErrorHandler
        End Select
    End If

    '■POSﾃﾞｰﾀ受信ﾊﾟｽ取得 Rev 12.6.26 BT-4000用の処理追加 by 高木
    Call cDaoGetData("M_ｺﾝﾄﾛｰﾙ", "POSﾃﾞｰﾀ受信ﾊﾟｽ", "ID=1", apstrPOSDataGetPath)

    'CSVファイル名指定&フィールド数指定
    aglngSuneverCD = Trim(INIGetSettingString("SUNEVER", "COMCD ", CurDir & "\CONST.INI"))
    '取込み期間の取得
    agSpanDay = Trim(INIGetSettingString("CABHOZON", "SPAN", CurDir & "\CONST.INI"))
    If agSpanDay = "" Then
        agSpanDay = 7
    End If
    
    ReDim xCsvNm(2, 15)
    
'処理順位,更新ﾃｰﾌﾞﾙの変更 2003/05/29 --s

    xCsvNm(0, 0) = "MTMENUF.csv"
    xCsvNm(2, 0) = "M_店舗ﾒﾆｭｰ"
    xCsvNm(1, 0) = 10

    xCsvNm(0, 1) = "MMBUMON.csv"
    xCsvNm(2, 1) = "M_店舗ﾒﾆｭｰ部門"
    xCsvNm(1, 1) = 6

    xCsvNm(0, 2) = "ADURIF.csv"
    xCsvNm(2, 2) = "WA_POS日別売上F"
    xCsvNm(1, 2) = 68
    
    xCsvNm(0, 3) = "ADTIKF.csv"
    xCsvNm(2, 3) = "WA_POS日別ﾁｹｯﾄ売上F"
    xCsvNm(1, 3) = 8
    
    xCsvNm(0, 4) = "ADTIMEF.csv"
    xCsvNm(2, 4) = "WA_POS日別時間売上F"
    xCsvNm(1, 4) = 12
    
    xCsvNm(0, 5) = "ADMENUF.csv"
    xCsvNm(2, 5) = "WA_POS日別ﾒﾆｭｰF"
    xCsvNm(1, 5) = 15
    
    xCsvNm(0, 6) = "BDKINF.csv"
    xCsvNm(2, 6) = "B_勤怠F"
    xCsvNm(1, 6) = NEW_KINTAIF
    
'ｻﾝｴﾊﾞｰ用CSV
    xCsvNm(0, 7) = "SUNURIF.csv"
    xCsvNm(2, 7) = "A_ｻﾝｴﾊﾞｰ会計F"
    xCsvNm(1, 7) = 5
    xCsvNm(0, 8) = "SUNHEDF.csv"
    xCsvNm(2, 8) = "A_ｻﾝｴﾊﾞｰ売上伝票HF"
    xCsvNm(1, 8) = 13
    xCsvNm(0, 9) = "SUNMEIF.csv"
    xCsvNm(2, 9) = "A_ｻﾝｴﾊﾞｰ売上伝票MF"
    xCsvNm(1, 9) = 20
    
    xCsvNm(0, 10) = "SUNNIPF.csv"
    xCsvNm(2, 10) = "A_ｻﾝｴﾊﾞｰ日報報告F"
    xCsvNm(1, 10) = 11

'2010/11/19 yamamura -s
    xCsvNm(0, 11) = "MJOMYAKU.csv"
    xCsvNm(2, 11) = "M_静紋"
    xCsvNm(1, 11) = 4
'2010/11/19 yamamura -e

'2011/07/19 by oisi
    xCsvNm(0, 12) = "TIME.csv"
    xCsvNm(2, 12) = "WA_POS日別売上F"
    xCsvNm(1, 12) = 68
    xCsvNm(0, 13) = "MENU.csv"
    xCsvNm(2, 13) = "WA_POS日別ﾒﾆｭｰF"
    xCsvNm(1, 13) = 15
    xCsvNm(0, 14) = "TIME.csv"
    xCsvNm(2, 14) = "WA_POS日別時間売上F"
    xCsvNm(1, 14) = 12
    xCsvNm(0, 15) = "TIME.csv"
    xCsvNm(2, 15) = "WA_POS日別売上支払明細F"
    xCsvNm(1, 15) = 48
'2011/07/19 by oisi
    
    agintDBerrorFlg = 0
    pKigyoCd = 0
    agblnCommitFlg = False
    
    For i = 0 To UBound(xKigyoTenpoTbl, 2)

        '企業CD,店舗CDの設定
        pKigyoCd = xKigyoTenpoTbl(0, i)
        pTenpoCd = xKigyoTenpoTbl(1, i)
        pKbn = CInt(xKigyoTenpoTbl(5, i))
        
        'フォルダパスの作成
        If xBatchFlg = False Then
            xPath = apLngCommand & "\"
            pApkickFolda = apLngCommand
            pApkickDoneFolda = Left(Left(xPath, Len(xPath) - 36) & Right(xPath, 34), Len(xPath) - 3)
        Else
            xPath = pFilePath & xKigyoTenpoTbl(0, i) & "\" & xKigyoTenpoTbl(1, i) & "\"
        End If
        xCnt = 0
        
        '処理作業中か確認(LockFolderファイルが存在すれば作業中)
        If Dir(xPath & "LockFolder") = "" And Dir(xPath, vbDirectory) <> "" Then
        
            '処理作業中はフォルダ以下をロックする
            xFreefile = FreeFile
            Open xPath & "LockFolder" For Append Shared As #xFreefile
            Write #xFreefile, Format(Now, "yyyy/mm/dd hh:mm:ss")
            Close #xFreefile
            
            '解凍
            Do While Dir(xPath & "LocalMaster*.cab") <> ""
            
            Call csPutLog("sasSubMain", "企業:" & xKigyoTenpoTbl(0, i) & ",店舗:" & xKigyoTenpoTbl(1, i) & "の" & Dir(xPath & "LocalMaster*.cab") & "データ更新", "gap070", CInt(agLogFlg))
        
            'cabﾌｧｲﾙがなくなるまで処理を続ける
                pKoushinResult = True   '更新成功フラグ
                xHeadFlg = True
                ErrorFlg = 0
                xCabNm = Dir(xPath & "LocalMaster*.cab")
                xFreefile = FreeFile
                Cab xFreefile, "-x -o -i " & xPath & xCabNm & " " & xPath, "", 0

                '-- ▽ Rev 12.6.26 BT-4000用の処理追加 by 高木
                '--    BT-4000用のファイルをファイルを移動（コピー⇒削除）
                Dim xMovePath As String
                apstrBT4000MovePath = Trim(INIGetSettingString("CASIOBT4000", "PATH ", CurDir & "\CONST.INI"))
                Call afSetYenMark(apstrBT4000MovePath)
                xMovePath = apstrPOSDataGetPath & apstrBT4000MovePath
                
                '-- ファイルコピー
                If Not (afFileCopy(xPath, xMovePath)) Then
                    Exit Sub
                End If
                '-- ファイル削除
                If Not (afFileDelete(xPath)) Then Exit Sub
                '-- △

                aglngKey = 0
                Erase agstrKey
                
'店舗ﾒﾆｭｰ・店舗ﾒﾆｭｰ部門
                xTranFlg = True
                adoConn.BeginTrans
                agblnCommitFlg = True
                Call asErrorLog_gap070(xPath, 0, "Menu BeginTran", pLogNm)
                
                For j = 0 To 1
                    
                    If CSVtoBuf(xCsvNm(0, j), xPath, CInt(xCsvNm(1, j))) = True Then
                        'ファイル存在時テーブルに登録
                        xTryCnt = 0
                        If BuftoDB(xCsvNm(2, j), CInt(xCsvNm(1, j))) = True Then
                         '正常処理
                             'L_メール用データ配列作成
                             pLogCnt = pLogCnt + 1
                             xLogGyoCnt = xLogGyoCnt + 1
                             xTryCnt = 9999                  'SQLリトライ必要なし
                        End If
                        
                        If xTryCnt = 9999 Then
                           
                            'エラーデータが存在していればCABファイルを残す(店舗混在エラー)
                            If agintTenpoError = 1 Then
                                Call asErrorSet("【企業CD:" & pKigyoCd & ",店舗CD:" & pTenpoCd & ",File:" & xCabNm & " " & xCsvNm(0, j) & "】店舗コードが異なっています")
                                Call csPutLog("sasSubMain", "企業CD:" & pKigyoCd & ",店舗CD:" & pTenpoCd & ",File:" & xCabNm & " " & xCsvNm(0, j) & "の店舗コードが異なっています", "Err_gap070")
                                pKoushinResult = False
                                ErrorFlg = 1
                            End If
                            
                        Else
                        '更新失敗(CSV→DB更新が1つでも失敗したらCABファイルを残す)(DB_ERROR)
                            xTranFlg = False
                            
                            If aglngErrorNumber <> -2147217871 And aglngErrorNumber <> -2147467259 Then
                                agintDBerrorFlg = 1     'エラー異常終了
                            End If
                            
                            Call asErrorSet("【企業CD:" & pKigyoCd & ",店舗CD:" & pTenpoCd & ",File:" & xCabNm & " " & xCsvNm(0, j) & "】 " & Replace(dbErrDescription, "'", ""))
                            pKoushinResult = False
                            If ErrorFlg <> 1 Then
                                ErrorFlg = 2
                            End If
                            Exit For
                        End If
                    End If
                    
                    If Dir(xPath & xCsvNm(0, j)) <> "" Then
                    'CSVファイルを削除
                        Kill xPath & xCsvNm(0, j)
                    End If
                Next
                
                If xTranFlg = True Then
                    adoConn.CommitTrans
                    agblnCommitFlg = False
                    Call asErrorLog_gap070(xPath, 0, "Menu CommitTran", pLogNm)
                Else
                    adoConn.RollbackTrans
                    agblnCommitFlg = False
                    Call asErrorLog_gap070(xPath, 0, "Menu RollbackTrans", pLogNm)
                End If
                
                
'日別売上・日別ﾁｹｯﾄ売上・日別時間別売上・日別ﾒﾆｭｰ売上
                xTranFlg = True
                adoConn.BeginTrans
                agblnCommitFlg = True
                Call asErrorLog_gap070(xPath, 0, "Uriage BeginTran", pLogNm)
                
                For j = 2 To 5
                    
                    If CSVtoBuf(xCsvNm(0, j), xPath, CInt(xCsvNm(1, j))) = True Then
                        'ファイル存在時テーブルに登録
                        xTryCnt = 0
                        If BuftoDB(xCsvNm(2, j), CInt(xCsvNm(1, j))) = True Then
                         '正常処理
                             'L_メール用データ配列作成
                             pLogCnt = pLogCnt + 1
                             xLogGyoCnt = xLogGyoCnt + 1
                             xTryCnt = 9999                  'SQLリトライ必要なし
                        End If
                        
                        If xTryCnt = 9999 Then
                           
                            'エラーデータが存在していればCABファイルを残す(店舗混在エラー)
                            If agintTenpoError = 1 Then
                                Call asErrorSet("【企業CD:" & pKigyoCd & ",店舗CD:" & pTenpoCd & ",File:" & xCabNm & " " & xCsvNm(0, j) & "】店舗コードが異なっています")
                                Call csPutLog("sasSubMain", "企業CD:" & pKigyoCd & ",店舗CD:" & pTenpoCd & ",File:" & xCabNm & " " & xCsvNm(0, j) & "の店舗コードが異なっています", "Err_gap070")
                                pKoushinResult = False
                                ErrorFlg = 1
'                                agintDBerrorFlg = 1     'エラー異常終了
                            End If
                            
                        Else
                        '更新失敗(CSV→DB更新が1つでも失敗したらCABファイルを残す)(DB_ERROR)
                            xTranFlg = False
                            
                            If aglngErrorNumber <> -2147217871 And aglngErrorNumber <> -2147467259 Then
                                agintDBerrorFlg = 1     'エラー異常終了
                            End If
                            
                            Call asErrorSet("【企業CD:" & pKigyoCd & ",店舗CD:" & pTenpoCd & ",File:" & xCabNm & " " & xCsvNm(0, j) & "】 " & Replace(dbErrDescription, "'", ""))
                            pKoushinResult = False
                            If ErrorFlg <> 1 Then
                                ErrorFlg = 2
                            End If
                            Exit For
                        End If
                    End If
                    
                    If Dir(xPath & xCsvNm(0, j)) <> "" Then
                    'CSVファイルを削除
                        Kill xPath & xCsvNm(0, j)
                    End If
                Next
                
                If xTranFlg = True Then
                    adoConn.CommitTrans
                    agblnCommitFlg = False
                    Call asErrorLog_gap070(xPath, 0, "Uriage CommitTran", pLogNm)
                Else
                    adoConn.RollbackTrans
                    agblnCommitFlg = False
                    Call asErrorLog_gap070(xPath, 0, "Uriage RollbackTrans", pLogNm)
                End If
                
                xTranFlg = True
                adoConn.BeginTrans
                agblnCommitFlg = True
                Call asErrorLog_gap070(xPath, 0, "Kintai BeginTran", pLogNm)


'勤怠
                For j = 6 To 6
                    
                    If CSVtoBufB_Kin(xCsvNm(0, j), xPath, CInt(xCsvNm(1, j))) = True Then
                        'ファイル存在時テーブルに登録
                        xTryCnt = 0
'                        If BuftoDB(xCsvNm(2, j), CInt(xCsvNm(1, j))) = True Then
                        If BuftoDB(xCsvNm(2, j), CInt(UBound(pKoushinDataTbl, 1))) = True Then
                         '正常処理
                             'L_メール用データ配列作成
                             pLogCnt = pLogCnt + 1
                             xLogGyoCnt = xLogGyoCnt + 1
                             xTryCnt = 9999                  'SQLリトライ必要なし
                        End If
                        
                        If xTryCnt = 9999 Then
                           
                            'エラーデータが存在していればCABファイルを残す(店舗混在エラー)
                            If agintTenpoError = 1 Then
                                Call asErrorSet("【企業CD:" & pKigyoCd & ",店舗CD:" & pTenpoCd & ",File:" & xCabNm & " " & xCsvNm(0, j) & "】店舗コードが異なっています")
                                Call csPutLog("sasSubMain", "企業CD:" & pKigyoCd & ",店舗CD:" & pTenpoCd & ",File:" & xCabNm & " " & xCsvNm(0, j) & "の店舗コードが異なっています", "Err_gap070")
                                pKoushinResult = False
                                ErrorFlg = 1
'                                agintDBerrorFlg = 1     'エラー異常終了
                            End If
                            
                        Else
                        '更新失敗(CSV→DB更新が1つでも失敗したらCABファイルを残す)(DB_ERROR)
                            xTranFlg = False
                            
                            If aglngErrorNumber <> -2147217871 And aglngErrorNumber <> -2147467259 Then
                                agintDBerrorFlg = 1     'エラー異常終了
                            End If
                            
                            Call asErrorSet("【企業CD:" & pKigyoCd & ",店舗CD:" & pTenpoCd & ",File:" & xCabNm & " " & xCsvNm(0, j) & "】 " & Replace(dbErrDescription, "'", ""))
                            pKoushinResult = False
                            If ErrorFlg <> 1 Then
                                ErrorFlg = 2
                            End If
                            Exit For
                        End If
                    End If
                    
                    If Dir(xPath & xCsvNm(0, j)) <> "" Then
                    'CSVファイルを削除
                        Kill xPath & xCsvNm(0, j)
                    End If
                Next
                
                If xTranFlg = True Then
                    adoConn.CommitTrans
                    agblnCommitFlg = False
                    Call asErrorLog_gap070(xPath, 0, "Kintai CommitTran", pLogNm)
                Else
                    adoConn.RollbackTrans
                    agblnCommitFlg = False
                    Call asErrorLog_gap070(xPath, 0, "Kintai RollbackTrans", pLogNm)
                End If
                

'ｻﾝｴﾊﾞｰ会計・ｻﾝｴﾊﾞｰ売上伝票HF・ｻﾝｴﾊﾞｰ売上伝票MF
                xTranFlg = True
                adoConn.BeginTrans
                agblnCommitFlg = True
                Call asErrorLog_gap070(xPath, 0, "Sunever BeginTran", pLogNm)

                For j = 7 To 10
                    
                    If CSVtoBuf(xCsvNm(0, j), xPath, CInt(xCsvNm(1, j))) = True Then
                        'ファイル存在時テーブルに登録
                        xTryCnt = 0
                        If BuftoDB(xCsvNm(2, j), CInt(xCsvNm(1, j))) = True Then
                         '正常処理
                             'L_メール用データ配列作成
                             pLogCnt = pLogCnt + 1
                             xLogGyoCnt = xLogGyoCnt + 1
                             xTryCnt = 9999                  'SQLリトライ必要なし
                        End If
                        
                        If xTryCnt = 9999 Then
                           
                            'エラーデータが存在していればCABファイルを残す(店舗混在エラー)
                            If agintTenpoError = 1 Then
                                Call asErrorSet("【企業CD:" & pKigyoCd & ",店舗CD:" & pTenpoCd & ",File:" & xCabNm & " " & xCsvNm(0, j) & "】店舗コードが異なっています")
                                Call csPutLog("sasSubMain", "企業CD:" & pKigyoCd & ",店舗CD:" & pTenpoCd & ",File:" & xCabNm & " " & xCsvNm(0, j) & "の店舗コードが異なっています", "Err_gap070")
                                pKoushinResult = False
                                ErrorFlg = 1
                            End If
                            
                        Else
                        '更新失敗(CSV→DB更新が1つでも失敗したらCABファイルを残す)(DB_ERROR)
                            xTranFlg = False
                            
                            If aglngErrorNumber <> -2147217871 And aglngErrorNumber <> -2147467259 Then
                                agintDBerrorFlg = 1     'エラー異常終了
                            End If
                            
                            Call asErrorSet("【企業CD:" & pKigyoCd & ",店舗CD:" & pTenpoCd & ",File:" & xCabNm & " " & xCsvNm(0, j) & "】 " & Replace(dbErrDescription, "'", ""))
                            pKoushinResult = False
                            If ErrorFlg <> 1 Then
                                ErrorFlg = 2
                            End If
                            Exit For
                        End If
                    End If
                    
                    If Dir(xPath & xCsvNm(0, j)) <> "" Then
                    'CSVファイルを削除
                        Kill xPath & xCsvNm(0, j)
                    End If
                Next
                
                If xTranFlg = True Then
                    adoConn.CommitTrans
                    agblnCommitFlg = False
                    Call asErrorLog_gap070(xPath, 0, "Sunever CommitTran", pLogNm)
                Else
                    adoConn.RollbackTrans
                    agblnCommitFlg = False
                    Call asErrorLog_gap070(xPath, 0, "Sunever RollbackTrans", pLogNm)
                End If
                
'静紋ﾃﾞｰﾀ
                xTranFlg = True
                adoConn.BeginTrans
                agblnCommitFlg = True
                Call asErrorLog_gap070(xPath, 0, "Jomon BeginTran", pLogNm)

                If j = 11 Then
                    
                    If CSVtoBuf(xCsvNm(0, j), xPath, CInt(xCsvNm(1, j))) = True Then
                        'ファイル存在時テーブルに登録
                        xTryCnt = 0
                        If BuftoDB(xCsvNm(2, j), CInt(xCsvNm(1, j))) = True Then
                         '正常処理
                             'L_メール用データ配列作成
                             pLogCnt = pLogCnt + 1
                             xLogGyoCnt = xLogGyoCnt + 1
                             xTryCnt = 9999                  'SQLリトライ必要なし
                        End If
                        
                        If xTryCnt = 9999 Then
                           
                            'エラーデータが存在していればCABファイルを残す(店舗混在エラー)
                            If agintTenpoError = 1 Then
                                Call asErrorSet("【企業CD:" & pKigyoCd & ",店舗CD:" & pTenpoCd & ",File:" & xCabNm & " " & xCsvNm(0, j) & "】店舗コードが異なっています")
                                Call csPutLog("sasSubMain", "企業CD:" & pKigyoCd & ",店舗CD:" & pTenpoCd & ",File:" & xCabNm & " " & xCsvNm(0, j) & "の店舗コードが異なっています", "Err_gap070")
                                pKoushinResult = False
                                ErrorFlg = 1
                            End If
                            
                        Else
                        '更新失敗(CSV→DB更新が1つでも失敗したらCABファイルを残す)(DB_ERROR)
                            xTranFlg = False
                            
                            If aglngErrorNumber <> -2147217871 And aglngErrorNumber <> -2147467259 Then
                                agintDBerrorFlg = 1     'エラー異常終了
                            End If
                            
                            Call asErrorSet("【企業CD:" & pKigyoCd & ",店舗CD:" & pTenpoCd & ",File:" & xCabNm & " " & xCsvNm(0, j) & "】 " & Replace(dbErrDescription, "'", ""))
                            pKoushinResult = False
                            If ErrorFlg <> 1 Then
                                ErrorFlg = 2
                            End If
                            Exit For
                        End If
                    End If
                    
                    If Dir(xPath & xCsvNm(0, j)) <> "" Then
                    'CSVファイルを削除
                        Kill xPath & xCsvNm(0, j)
                    End If
                End If
                
                If xTranFlg = True Then
                    adoConn.CommitTrans
                    agblnCommitFlg = False
                    Call asErrorLog_gap070(xPath, 0, "Jomon CommitTran", pLogNm)
                Else
                    adoConn.RollbackTrans
                    agblnCommitFlg = False
                    Call asErrorLog_gap070(xPath, 0, "Jomon RollbackTrans", pLogNm)
                End If
                
'券売機ﾒﾆｭｰ別集計、券売機時間別集計
                xTranFlg = True
                adoConn.BeginTrans
                agblnCommitFlg = True
                Call asErrorLog_gap070(xPath, 0, "Kenbaiki BeginTran", pLogNm)

                If afGetKenbaikiCfg(apCfg, pKigyoCd, pTenpoCd) Then
                    For j = 12 To 13
                        If j = 12 Or j = 13 Then
                            'ワークテーブル初期化
                            xUriageDate = ""
                            If j = 12 Then
                                dbSQL = "DELETE FROM WA_券売機時間別集計F"
                            ElseIf j = 13 Then
                                dbSQL = "DELETE FROM WA_券売機ﾒﾆｭｰF"
                            End If
                            dbSQL = dbSQL & " WHERE 企業CD = " & pKigyoCd
                            dbSQL = dbSQL & " AND 店舗CD = " & pTenpoCd
                            adoConn.Execute dbSQL
                            
                            'ﾌｧｲﾙは券売機数分存在する、企業CD(8)_店舗CD(4)_号機番号(2)_yyyymmdd_(TIME or MENU).csv
                            Do While Dir(xPath & "*" & xCsvNm(0, j)) <> ""
                                'CSVﾌｧｲﾙ名称取得
                                xFileName = Dir(xPath & "*" & xCsvNm(0, j))
                                xFileNameParts = Split(xFileName, "_")
                                xKigyo = CLng(xFileNameParts(0))
                                xTenpo = CLng(xFileNameParts(1))
                                '号機番号
                                xGokiNum = xFileNameParts(2)
                                '売上日
                                xUriageDate = Mid(xFileNameParts(3), 1, 4) & "/" & Mid(xFileNameParts(3), 5, 2) & "/" & Mid(xFileNameParts(3), 7, 2)
                                '清算回数
                                xSeisanCount = Mid(xFileNameParts(3), 9, 1)
                                If CSVtoBuf(xFileName, xPath, 73) = True Then
                                    'ファイル存在時ワークテーブルに登録
                                    If BuftoWork_Kenbaiki(pKoushinDataTbl, j, xKigyo, xTenpo, xGokiNum, xUriageDate, xSeisanCount) = True Then
                                     '正常処理
                                         'L_メール用データ配列作成
                                         pLogCnt = pLogCnt + 1
                                         xLogGyoCnt = xLogGyoCnt + 1
                                         xTryCnt = 9999                  'SQLリトライ必要なし
                                    End If
                                    
                                    If xTryCnt = 9999 Then
                                    
                                        'エラーデータが存在していればCABファイルを残す(店舗混在エラー)
                                        If agintTenpoError = 1 Then
                                            Call asErrorSet("【企業CD:" & pKigyoCd & ",店舗CD:" & pTenpoCd & ",File:" & xCabNm & " " & xFileName & "】店舗コードが異なっています")
                                            Call csPutLog("sasSubMain", "企業CD:" & pKigyoCd & ",店舗CD:" & pTenpoCd & ",File:" & xCabNm & " " & xFileName & "の店舗コードが異なっています", "Err_gap070")
                                            pKoushinResult = False
                                            ErrorFlg = 1
                                        End If
                                        
                                    Else
                                    '更新失敗(CSV→DB更新が1つでも失敗したらCABファイルを残す)(DB_ERROR)
                                        xTranFlg = False
                                        
                                        If aglngErrorNumber <> -2147217871 And aglngErrorNumber <> -2147467259 Then
                                            agintDBerrorFlg = 1     'エラー異常終了
                                        End If
                                        
                                        Call asErrorSet("【企業CD:" & pKigyoCd & ",店舗CD:" & pTenpoCd & ",File:" & xCabNm & " " & xFileName & "】 " & Replace(dbErrDescription, "'", ""))
                                        pKoushinResult = False
                                        If ErrorFlg <> 1 Then
                                            ErrorFlg = 2
                                        End If
                                        Exit For
                                    End If
                                End If
                                
                                If Dir(xPath & xFileName) <> "" Then
                                    'CSVファイルを削除
                                    Kill xPath & xFileName
                                End If
                            Loop
                        End If
                    Next
                    
                    For j = 12 To 15
                        If IsDate(xUriageDate) And agintTenpoError = 0 Then
                            'ワークテーブルを集計して配列にする
                            If WorktoBuf_Kenbaiki(j, pKigyoCd, pTenpoCd, xUriageDate) = True Then
                                xTryCnt = 0
                                If BuftoDB(xCsvNm(2, j), CInt(xCsvNm(1, j))) = True Then
                                 '正常処理
                                     'L_メール用データ配列作成
                                     pLogCnt = pLogCnt + 1
                                     xLogGyoCnt = xLogGyoCnt + 1
                                     xTryCnt = 9999                  'SQLリトライ必要なし
                                End If
                                
                                If xTryCnt = 9999 Then
                                
                                    'エラーデータが存在していればCABファイルを残す(店舗混在エラー)
                                    If agintTenpoError = 1 Then
                                        Call asErrorSet("【企業CD:" & pKigyoCd & ",店舗CD:" & pTenpoCd & ",File:" & xCabNm & " " & xFileName & "】店舗コードが異なっています")
                                        Call csPutLog("sasSubMain", "企業CD:" & pKigyoCd & ",店舗CD:" & pTenpoCd & ",File:" & xCabNm & " " & xFileName & "の店舗コードが異なっています", "Err_gap070")
                                        pKoushinResult = False
                                        ErrorFlg = 1
                                    End If
                                    
                                Else
                                '更新失敗(CSV→DB更新が1つでも失敗したらCABファイルを残す)(DB_ERROR)
                                    xTranFlg = False
                                    
                                    If aglngErrorNumber <> -2147217871 And aglngErrorNumber <> -2147467259 Then
                                        agintDBerrorFlg = 1     'エラー異常終了
                                    End If
                                    
                                    Call asErrorSet("【企業CD:" & pKigyoCd & ",店舗CD:" & pTenpoCd & ",File:" & xCabNm & " " & xFileName & "】 " & Replace(dbErrDescription, "'", ""))
                                    pKoushinResult = False
                                    If ErrorFlg <> 1 Then
                                        ErrorFlg = 2
                                    End If
                                    Exit For
                                End If
                            End If
                        End If
                    Next
                End If
                
                If xTranFlg = True Then
                    adoConn.CommitTrans
                    agblnCommitFlg = False
                    Call asErrorLog_gap070(xPath, 0, "Kenbaiki CommitTran", pLogNm)
                Else
                    adoConn.RollbackTrans
                    agblnCommitFlg = False
                    Call asErrorLog_gap070(xPath, 0, "Kenbaiki RollbackTrans", pLogNm)
                End If

'ここまで
                
                If pKoushinResult = True Then  '2002/03/05
                '更新成功　CABファイルをバックアップに移動する
                    If Dir(xPath & "bkup\", vbDirectory) = "" Then
                        MkDir xPath & "bkup\"
                    End If
                    FileCopy xPath & xCabNm, xPath & "bkup\" & xCabNm
                    Kill xPath & xCabNm
                    pCabCnt = pCabCnt + 1
                Else
                '更新に失敗したファイルがあるのでCABファイルは残しておく
                    If ErrorFlg = 2 Then
                        Name xPath & xCabNm As xPath & "temp" & xCabNm
                    Else
                        Name xPath & xCabNm As xPath & "Err_" & xCabNm
                        pCabCnt = pCabCnt + 1
                    End If
                End If
            Loop
            
            'バックアップファイル削除 2001/11/22 by Shido.
            If DeleteBkupFile(xPath & "bkup\") = False Then
            End If
            
            '更新失敗したCABファイルの名前を元に戻す  2002/03/05
            Do While Dir(xPath & "tempLocalMaster*.cab") <> ""
                xCabNm = Dir(xPath & "tempLocalMaster*.cab")
                Name xPath & xCabNm As xPath & Right(xCabNm, Len(xCabNm) - 4)
            Loop
            
            '使用確認ファイルを削除
            If Dir(xPath & "LockFolder") <> "" Then
                Kill xPath & "LockFolder"
            End If
        
            'LOGファイルを削除
            If Dir(xPath & pLogNm) <> "" Then
                Kill xPath & pLogNm
            End If
            
        Else
            If Dir(xPath, vbDirectory) <> "" Then
                '３０分すぎてたら使用確認ファイルを削除
                xFreefile = FreeFile
                Open xPath & "LockFolder" For Input Shared As #xFreefile
                Line Input #xFreefile, xFileData
                Close #xFreefile
                If Mid(xFileData, 2, 19) <= Format(DateAdd("n", -30, Format(Now, "yyyy/mm/dd hh:mm:ss")), "yyyy/mm/dd hh:mm:ss") Then
                    '３０分すぎてたら使用確認ファイルを削除
                    If Dir(xPath & "LockFolder") <> "" Then
                        Kill xPath & "LockFolder"
                    End If
                End If
            End If
        End If
    Next
    
    If xBatchFlg = False Then
        Set FSO = CreateObject("Scripting.FileSystemObject")
        FSO.CopyFolder pApkickFolda, pApkickDoneFolda
        Set FSO = Nothing
    End If
    
    xPath = Trim(INIGetSettingString("NETWORKDRIVE", "CURDIR", CurDir & "\CONST.INI"))
    If Right(xPath, 1) <> "\" Then
        xPath = xPath & "\"
    End If

    Call afWkToDB(0, CCur(aglngSuneverCD))
    
    xEndTime = Format(Now, "yyyy/mm/dd hh:nn:ss") '終了時間取得
    If dbErrDescription = "" Then
        dbErrDescription = "正常終了"
    Else
        dbErrDescription = LeftB(dbErrDescription, 1000)
    End If
    
    Call csInsBatchLog("gap070", xStartTime, xEndTime, CStr(dbErrDescription))
    Call asSetLogData(xStartTime, xEndTime)
    Call csLMailSet(agstrLogData())
    
    Call cfCloseDatabase        'ﾃﾞｰﾀﾍﾞｰｽ接続解除
    
    Exit Sub
ErrorHandler:
'On Error Resume Next
    
    If agblnCommitFlg = True Then
        adoConn.RollbackTrans
    End If
    Call asErrorLog_gap070(xPath, j, "ErrorHandler RollbackTrans", pLogNm)

    If Err.Description <> "" Then
        dbErrDescription = Replace(Err.Description, "'", "")
    Else
        If dbErrDescription = "" Then
            dbErrDescription = "異常終了"
        End If
    End If
    
    Call csPutLog("sasSubMain", CStr(dbErrDescription) & "【企業CD】:" & pKigyoCd & ",【店舗CD】:" & pTenpoCd, "Err_gap070")
    xEndTime = Format(Now, "yyyy/mm/dd hh:nn:ss") '終了時間取得
    Call csInsBatchLog("gap070", xStartTime, xEndTime, CStr(Replace(dbErrDescription, "'", "")))
    Call asSetLogData(xStartTime, xEndTime)
    Call csLMailSet(agstrLogData())
    Call cfCloseDatabase        'ﾃﾞｰﾀﾍﾞｰｽ接続解除
    
    If xBatchFlg = False And pApkickFolda <> "" And pApkickDoneFolda <> "" Then
        Set FSO = CreateObject("Scripting.FileSystemObject")
        FSO.CopyFolder pApkickFolda, pApkickDoneFolda
        Set FSO = Nothing
    End If

End Sub

Private Function CSVtoBuf(xCsvNm As String, xCSVPath As String, xFldNum As Integer) As Boolean
'************************************************************************
'*  関数名　　: Private Function CSVtoBuf() As Boolean
'*  版数　　　: 001
'*  機能概要　: CSVﾌｧｲﾙﾃﾞｰﾀをSQLServerに更新する
'*  引数　　　: xCSVNm      ファイル名
'*  　　　　　: xCSVPath    パス名
'*  　　　　　: xFldNum    フィールド数
'*  戻り値　　: True : 成功 ,False : 異常終了
'*  備考　　　:
'*  更新履歴　: 2001/08/07 Ver 001 版数を001とする  by 志藤
'************************************************************************
Dim i As Integer
Dim j As Integer
Dim xFreefile As Integer
Dim xFilelength As Long
Dim xBuf As String
Dim xTempStr As String
Dim xRecCnt As Long
Dim xFldCnt As Integer

On Error GoTo ErrorHandler

    CSVtoBuf = False

    'ﾌｧｲﾙの存在チェック
    If Dir(xCSVPath & xCsvNm) = "" Then Exit Function
    
    'フリーファイルナンバー取得
    xFreefile = FreeFile

    Open xCSVPath & xCsvNm For Input As #FreeFile
    
    'ファイルサイズ取得
    xFilelength = LOF(xFreefile)
    
    'データ存在チェック
    If xFilelength = 0 Then
        Close #xFreefile
        Exit Function
    End If
    
    Call csPutLog("CSVtoBuf", "データの取得(CSV → SQLServer)", "gap070", CInt(agLogFlg))

    Erase pKoushinDataTbl
    xRecCnt = 0
    Do While Not EOF(xFreefile)
        '1行読込
        Line Input #xFreefile, xBuf
        ReDim Preserve pKoushinDataTbl(xFldNum, xRecCnt)
        xTempStr = ""
        xFldCnt = 0
        For i = 1 To Len(xBuf)
            Select Case Mid(xBuf, i, 1)
            Case Chr(34)
            'ダブルクォーテーション
                For j = i + 1 To Len(xBuf)
                    If Mid(xBuf, j, 1) = Chr(34) Then
                        j = j + 1
                        If j <= Len(xBuf) Then
                            If Mid(xBuf, j, 1) = Chr(34) Then
                            'ダブルクォーテーションを加える
                                xTempStr = xTempStr & Chr(34)
                            Else
                            '現フィールド終了
                                pKoushinDataTbl(xFldCnt, xRecCnt) = xTempStr
                                xFldCnt = xFldCnt + 1
                                xTempStr = ""
                                i = j
                                Exit For
                            End If
                        Else
                        '現フィールド終了
                            pKoushinDataTbl(xFldCnt, xRecCnt) = xTempStr
                            xFldCnt = xFldCnt + 1
                            xTempStr = ""
                            i = j
                            Exit For
                        End If
                    Else
                        xTempStr = xTempStr & Mid(xBuf, j, 1)
                    End If
                Next
            Case Chr(44)
            'カンマ
                pKoushinDataTbl(xFldCnt, xRecCnt) = xTempStr
                xFldCnt = xFldCnt + 1
                xTempStr = ""
            Case Else
            'その他
                xTempStr = xTempStr & Mid(xBuf, i, 1)
            End Select
        Next
        pKoushinDataTbl(xFldCnt, xRecCnt) = xTempStr
        xRecCnt = xRecCnt + 1
    Loop
   
    Close #xFreefile
    CSVtoBuf = True
    Exit Function
ErrorHandler:
'    Call cEMsg("ASP送信ファイルが存在しない可能性があります")
'--- Logの出力修正 2005/04/15 By土谷 Start ------------------------------
'    Call asErrorLog_text(1, Format(Now, "yyyy/mm/dd hh:nn:ss") & ":" & Err.Description, "Err_gap070")
    Call csPutLog("CSVtoBuf", Err.Description, "Err_gap070")
'--- End-----------------------------------------------------------------
End Function

Private Function CSVtoBufB_Kin(xCsvNm As String, xCSVPath As String, xFldNum As Integer) As Boolean
'************************************************************************
'*  関数名　　: Private Function CSVtoBufB_Kin() As Boolean
'*  版数　　　: 001
'*  機能概要　: CSVﾌｧｲﾙﾃﾞｰﾀをSQLServerに更新する(B_勤怠用(新旧のテーブルに対応するため))
'*  引数　　　: xCSVNm      ファイル名
'*  　　　　　: xCSVPath    パス名
'*  　　　　　: xFldNum    フィールド数
'*  戻り値　　: True : 成功 ,False : 異常終了
'*  備考　　　:
'*  更新履歴　: 2005/03/17 Ver 001 版数を001とする  by 土谷
'************************************************************************
Dim i As Integer
Dim j As Integer
Dim xFreefile As Integer
Dim xFilelength As Long
Dim xBuf As String
Dim xTempStr As String
Dim xRecCnt As Long
Dim xFldCnt As Integer
Dim xKomokuCnt As Integer           '項目数

On Error GoTo ErrorHandler

    CSVtoBufB_Kin = False

    'ﾌｧｲﾙの存在チェック
    If Dir(xCSVPath & xCsvNm) = "" Then Exit Function
    
    'フリーファイルナンバー取得
    xFreefile = FreeFile

    Open xCSVPath & xCsvNm For Input As #FreeFile
    
    'ファイルサイズ取得
    xFilelength = LOF(xFreefile)
    
    'データ存在チェック
    If xFilelength = 0 Then
        Close #xFreefile
        Exit Function
    End If
        
    Call csPutLog("CSVtoBufB_Kin", "データの取得(CSV → SQLServer)", "gap070", CInt(agLogFlg))
    
    Erase pKoushinDataTbl
    xRecCnt = 0
    Do While Not EOF(xFreefile)
        '1行読込
        Line Input #xFreefile, xBuf
        
        If xRecCnt = 0 Then
            '新旧チェック(項目数による)
            xKomokuCnt = 0
'            Line Input #xFreefile, xBuf
            For i = 1 To Len(xBuf)
                Select Case Mid(xBuf, i, 1)
                Case Chr(44)
                'カンマ
                    xKomokuCnt = xKomokuCnt + 1
                End Select
            Next i
            xKomokuCnt = xKomokuCnt + 1
            
            Select Case xKomokuCnt
            Case NEW_KINTAIF
                xBKintVer = 0
            Case OLD_KINTAIF
                xBKintVer = 1
            Case Else
                Exit Function
            End Select
        End If

        ReDim Preserve pKoushinDataTbl(xFldNum, xRecCnt)
        xTempStr = ""
        xFldCnt = 0
        xKomokuCnt = 0
        For i = 1 To Len(xBuf)
            Select Case Mid(xBuf, i, 1)
            Case Chr(34)
            'ダブルクォーテーション
                For j = i + 1 To Len(xBuf)
                    If Mid(xBuf, j, 1) = Chr(34) Then
                        j = j + 1
                        If j <= Len(xBuf) Then
                            If Mid(xBuf, j, 1) = Chr(34) Then
                            'ダブルクォーテーションを加える
                                xTempStr = xTempStr & Chr(34)
                            Else
                            '現フィールド終了
                                pKoushinDataTbl(xFldCnt, xRecCnt) = xTempStr
                                xFldCnt = xFldCnt + 1
                                xKomokuCnt = xKomokuCnt + 1
                                xTempStr = ""
                                i = j
                                Exit For
                            End If
                        Else
                        '現フィールド終了
                            pKoushinDataTbl(xFldCnt, xRecCnt) = xTempStr
                            xFldCnt = xFldCnt + 1
                            xKomokuCnt = xKomokuCnt + 1
                            xTempStr = ""
                            i = j
                            Exit For
                        End If
                    Else
                        xTempStr = xTempStr & Mid(xBuf, j, 1)
                    End If
                Next
            Case Chr(44)
            'カンマ
                '追加した項目の分は飛ばして配列に登録
                If xBKintVer = 1 Then
                    If xKomokuCnt = 30 Then
                        xFldCnt = xFldCnt + 5
                    ElseIf xKomokuCnt = 31 Or xKomokuCnt = 33 Then
                        xFldCnt = xFldCnt + 1
                    ElseIf xKomokuCnt = 37 Then
                        xFldCnt = xFldCnt + 4
                    End If
                End If
                
                pKoushinDataTbl(xFldCnt, xRecCnt) = xTempStr
                xFldCnt = xFldCnt + 1
                xKomokuCnt = xKomokuCnt + 1
                xTempStr = ""
            Case Else
            'その他
                xTempStr = xTempStr & Mid(xBuf, i, 1)
            End Select
        Next
        pKoushinDataTbl(xFldCnt, xRecCnt) = xTempStr
        xRecCnt = xRecCnt + 1
    Loop
   
    Close #xFreefile
    CSVtoBufB_Kin = True
    Exit Function
ErrorHandler:
    Call csPutLog("CSVtoBufB_Kin", Err.Description, "Err_gap070")
'--- End-----------------------------------------------------------------
End Function

Private Function BuftoDB(xTblNm As String, xMaxFld As Integer) As Boolean
'************************************************************************
'*  関数名　　: Private Function BuftoDB() As Boolean
'*  版数　　　: 001
'*  機能概要　: データを対象テーブルに更新
'*  引数　　　: xTblNm:テーブル名
'*  　　　　　: xMaxFld:フィールド数
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: 2001/08/07 Ver 001 版数を001とする  by 志藤
'*  更新履歴　: 2010/01/05 Rev 10.1.5 休憩自動打刻対応 by M.Iiduka
'*  更新履歴　: Rev 12.11.20 修正ﾃﾞｰﾀの更新日付が加味されていないバグ修正 by 土井
'************************************************************************
Dim i As Integer
Dim j As Integer
Dim l As Integer
Dim xRs As New Recordset
Dim xTempStr As String
Dim apstrTempTbl() As String
Dim xSql As String
Dim xTempDay As String
Dim KeyCDErrFlg As Integer
Dim pCnt As Long
Dim tCnt As Long
Dim gCnt As Long
Dim MenuUpKbn As Integer
Dim xKousinTime As String
Dim KaishiStr As String
Dim YoyakuStr As String
Dim KaishiDate As String
Dim GyotaiCD As Integer
Dim xCnt As Long
Dim agstrHiduke() As String
Dim xSetTbl() As String
Dim xSelect As String
Dim xFlg_Chk As Boolean      '2003/02/14 ADD
Dim xIdx As Long             '2003/03/10 ADD
Dim xUpdTblNm As String
Dim xDelFlg As Long
Dim PosFlg As Integer
Dim xValue As Variant
Dim xSunTbl As String
Dim xErrFlg As Boolean

'-------------------add-sta Revision 13.5.28
Dim xWhereStr As String
'-------------------add-end Revision 13.5.28


    BuftoDB = False
    
    xKousinTime = Format(Now, "yyyy/mm/dd hh:nn:ss")
    
    On Error GoTo ErrorHandler
    
    agintTenpoError = 0
    agintCsvDbError = 0     '2003/02/14 ADD

'※※※※※※※※※※※※※※※※※※※※※
'              売上共通処理
'Update  :2002/10/16 miyagi
'function:CSVから登録対象となる日付の抽出
'※※※※※※※※※※※※※※※※※※※※※
    '初回判断用--02/10/16 miyagi
    pCnt = 99999999
        
    If xTblNm = "WA_POS日別ﾁｹｯﾄ売上F" Or xTblNm = "WA_POS日別時間売上F" Or xTblNm = "WA_POS日別ﾒﾆｭｰF" Or xTblNm = "WA_POS日別売上支払明細F" Then
        ReDim Preserve agstrHiduke(0)
        agstrHiduke(0) = "0000/00/00"
        
        '読込日付を配列に保存
        For j = 0 To UBound(pKoushinDataTbl, 2)
           '配置ﾊﾟｽﾁｪｯｸ
            If pKigyoCd <> pKoushinDataTbl(0, j) Or pTenpoCd <> pKoushinDataTbl(1, j) Then
            Else
                '〓〓〓売上日を配列に保存
                  If pCnt = 99999999 Then
                      pCnt = 0
                       ReDim Preserve agstrHiduke(pCnt)
                      agstrHiduke(pCnt) = pKoushinDataTbl(2, j)
                  End If
                  
                  gCnt = 0
                  
                  For tCnt = 0 To UBound(agstrHiduke)
                      If agstrHiduke(tCnt) = pKoushinDataTbl(2, j) Then
                          gCnt = 1
                          Exit For
                      End If
                  Next
                  
                  If gCnt = 0 Then
                      pCnt = pCnt + 1
                      ReDim Preserve agstrHiduke(pCnt)
                      agstrHiduke(pCnt) = pKoushinDataTbl(2, j)
                  End If
                  '〓〓〓 END
            End If
        Next
        
'2003/03/18 ADD_S ｻﾝｴﾊﾞｰの場合、CSVの企業・店舗・売上日分を削除し、後に全データ登録
'              その他企業の場合、新規の売上日分のみ登録
'        If (pKigyoCd = aglngSuneverCD) And (PosFlg = 0) Then
        If pKbn = 1 Then
            For tCnt = 0 To UBound(agstrHiduke)
                dbSQL = "DELETE FROM " & xTblNm & " " & _
                        "WHERE 企業CD = " & pKigyoCd & " AND 店舗CD = " & pTenpoCd & _
                        " AND 売上日 = '" & agstrHiduke(tCnt) & "'"
                adoConn.Execute dbSQL
            Next
            j = 1
        Else
'2003/03/18 ADD_E ｲﾝﾃﾞﾝﾄ→修正 開始

            '登録対象日付の確認
            j = 0
            For tCnt = 0 To UBound(agstrHiduke)
                xCnt = 0
                dbSQL = "SELECT 企業CD FROM " & xTblNm & " " & _
                        "WHERE 企業CD = " & pKigyoCd & " AND 店舗CD = " & pTenpoCd & _
                        " AND 売上日 = '" & agstrHiduke(tCnt) & "'"
                adoConn.Execute dbSQL, xCnt
    
                If xCnt <> 0 Then
    
    '2003/03/10 ADD_S AK_日別売上Fに登録したキー分も登録対象
                    xFlg_Chk = False
                    For xIdx = 0 To (aglngKey - 1)
                        If agstrKey(0, xIdx) = pKigyoCd And agstrKey(1, xIdx) = pTenpoCd And agstrKey(2, xIdx) = agstrHiduke(tCnt) Then
                            j = 1
                            xFlg_Chk = True
                            Exit For
                        End If
                    Next xIdx
                    If xFlg_Chk = False Then
    '2003/03/10 ADD_E
    
                        '既に登録済みのため処理無し
                        agstrHiduke(tCnt) = "0000/00/00"
    
    '2003/03/10 ADD_S
                    End If
    '2003/03/10 ADD_E
    
                Else
                    j = 1
                End If
            Next
        
'2003/03/18 ADD_S ｲﾝﾃﾞﾝﾄ→修正 終了
        End If
'2003/03/18 ADD_E
    
    End If
'※※※※※※※※※※※※※※※※※※※※※
'※※※※※※※※※※※※※※※※※※※※※

    Select Case xTblNm
    Case "WA_POS日別売上F"
        For j = 0 To UBound(pKoushinDataTbl, 2)
            '配置ﾊﾟｽﾁｪｯｸ
            If pKigyoCd <> pKoushinDataTbl(0, j) Or pTenpoCd <> pKoushinDataTbl(1, j) Then
                agintTenpoError = 1
            Else
                
'2003/02/14 ADD_S CSV/DBチェック
                If pKbn = 1 Then
                    xUpdTblNm = "WA_POS日別売上F"
                    Call asInsRegit(pKoushinDataTbl(0, j), pKoushinDataTbl(1, j), pKoushinDataTbl(2, j), 0)
                Else
                    xUpdTblNm = afChk_CsvDb(xTblNm, j, xMaxFld, xDelFlg)
                End If

                If xUpdTblNm <> "" Then
'2003/02/14 ADD_E ｲﾝﾃﾞﾝﾄ→修正 開始
                    'DELETE
                    dbSQL = "DELETE FROM " & xUpdTblNm & " " & _
                            "WHERE 企業CD = " & pKoushinDataTbl(0, j) & _
                            " AND 店舗CD = " & pKoushinDataTbl(1, j) & _
                            " AND 売上日 = '" & pKoushinDataTbl(2, j) & "'"
                    adoConn.Execute dbSQL
                    If Left(xUpdTblNm, 3) = "WAK" Then
                        xSunTbl = "AK_ｻﾝｴﾊﾞｰ会計F"
                    Else
                        xSunTbl = "A_ｻﾝｴﾊﾞｰ会計F"
                    End If
'                    If aglngSuneverCD = pKigyoCd And PosFlg <> 1 Then
                    If pKbn = 1 Or pKbn = 2 Then
                        xValue = ""
                        Call cDaoGetData(xSunTbl, "企業CD", "企業CD = " & pKigyoCd & " AND 店舗CD = " & pTenpoCd & " AND 売上日 = '" & pKoushinDataTbl(2, j) & "'", xValue)
                        If xValue = "" Then
                            dbSQL = " INSERT INTO " & xSunTbl & " (企業CD,店舗CD,売上日,送料,社員CD,ﾕｰｻﾞID,更新日付) " & _
                                    " VALUES (" & pKigyoCd & "," & pTenpoCd & ",'" & pKoushinDataTbl(2, j) & "'" & _
                                    ",0," & pKoushinDataTbl(53, j) & _
                                    ",'" & pKoushinDataTbl(xMaxFld - 1, j) & "','" & xKousinTime & "')"
                        Else
                            dbSQL = " UPDATE " & xSunTbl & " SET 社員CD = " & pKoushinDataTbl(53, j) & _
                                    ",ﾕｰｻﾞID = '" & pKoushinDataTbl(xMaxFld - 1, j) & "',更新日付='" & xKousinTime & "'" & _
                                    " WHERE 企業CD = " & pKigyoCd & " AND 店舗CD = " & pTenpoCd & _
                                    " AND 売上日 = '" & pKoushinDataTbl(2, j) & "'"
                        End If
                        adoConn.Execute dbSQL
                        pKoushinDataTbl(53, j) = 0  '仕入準備金
                    End If
                    
                   'SQL文に変更 2002/08/26
                        xSql = "INSERT INTO " & xUpdTblNm & " (" & _
                               "企業CD,店舗CD,売上日,売上年度,週CD,曜日区分,休日区分,天候,総売上," & _
                               "割引件数,割引金額,値引件数,値引金額,販促券件数,販促券金額,ｻｰﾋﾞｽ料,純売上," & _
                               "外税対象売上,内税対象売上,非課税対象売上,消費税,内税消費税,組数,客数," & _
                               "現金売上件数,現金売上金額,ｸﾚｼﾞｯﾄ売上件数,ｸﾚｼﾞｯﾄ売上金額,金券売上件数,金券売上金額," & _
                               "ｸｰﾎﾟﾝ売上釣銭あり件数,ｸｰﾎﾟﾝ売上釣銭あり金額,ｸｰﾎﾟﾝ売上釣銭なし件数,ｸｰﾎﾟﾝ売上釣銭なし金額," & _
                               "掛売売上件数,掛売売上金額,端数値引件数,端数値引金額,戻し件数,戻し金額,訂正件数,訂正金額," & _
                               "準備金,入金件数,入金金額,出金件数,出金金額,返金件数,返金金額,ﾚｼﾞ残高,銀行入金額," & _
                               "釣銭回収額,過不足,仕入準備金,仕入金,繰越準備金,入金後過不足," & _
                               "金種10000,金種5000,金種2000,金種1000,金種500,金種100,金種50," & _
                               "金種10,金種5,金種1,ﾕｰｻﾞID,更新日付) "
                        xSql = xSql & _
                               "VALUES (" & pKoushinDataTbl(0, j) & "," & pKoushinDataTbl(1, j) & _
                               ",'" & pKoushinDataTbl(2, j) & "'," & pKoushinDataTbl(3, j)
                        For i = 4 To xMaxFld - 2
                            xSql = xSql & "," & pKoushinDataTbl(i, j)
                        Next
    
                        xSql = xSql & ",'" & pKoushinDataTbl(xMaxFld - 1, j) & "','" & xKousinTime & "')"
                        adoConn.Execute xSql
                End If
            End If
        Next
    Case "WA_POS日別ﾁｹｯﾄ売上F"
        If j = 1 Then
            For j = 0 To UBound(pKoushinDataTbl, 2)
               '配置ﾊﾟｽﾁｪｯｸ
                If pKigyoCd <> pKoushinDataTbl(0, j) Or pTenpoCd <> pKoushinDataTbl(1, j) Then
                    agintTenpoError = 1
                Else
                        xUpdTblNm = afChk_CsvDb(xTblNm, j, xMaxFld, xDelFlg)
                        If xUpdTblNm <> "" Then
                            If CInt(agstrKey(4, xDelFlg)) = 0 Then
                                agstrKey(4, xDelFlg) = 1
                                dbSQL = "DELETE FROM " & xUpdTblNm & " " & _
                                        "WHERE 企業CD = " & pKoushinDataTbl(0, j) & _
                                        " AND 店舗CD = " & pKoushinDataTbl(1, j) & _
                                        " AND 売上日 = '" & pKoushinDataTbl(2, j) & "'"
                                adoConn.Execute dbSQL
                            End If
                           
                            '-------------------add-sta Revision 13.5.28
                            xWhereStr = " 企業CD = " & pKoushinDataTbl(0, j)
                            xWhereStr = xWhereStr & " AND 店舗CD = " & pKoushinDataTbl(1, j)
                            xWhereStr = xWhereStr & " AND 売上日 = '" & pKoushinDataTbl(2, j) & "'"
                            xWhereStr = xWhereStr & " AND ﾁｹｯﾄCD = " & pKoushinDataTbl(3, j)
                            
                            If cDaoGetData(xUpdTblNm, "企業CD", xWhereStr) = False Then
                            '-------------------add-end Revision 13.5.28
                           
                                xSql = "INSERT INTO " & xUpdTblNm & " (" & _
                                       "企業CD,店舗CD,売上日,ﾁｹｯﾄCD,ﾁｹｯﾄ名称,件数,金額,ﾕｰｻﾞID,更新日付) VALUES (" & _
                                       pKoushinDataTbl(0, j) & "," & pKoushinDataTbl(1, j) & ",'" & _
                                       pKoushinDataTbl(2, j) & "'," & pKoushinDataTbl(3, j) & ",'" & _
                                       pKoushinDataTbl(4, j) & "'," & pKoushinDataTbl(5, j) & "," & _
                                       pKoushinDataTbl(6, j) & ",'" & _
                                       pKoushinDataTbl(7, j) & "','" & xKousinTime & "')"
                                adoConn.Execute xSql
                            
                            '-------------------add-sta Revision 13.5.28
                            End If
                            '-------------------add-end Revision 13.5.28
                    End If

                End If
            Next
        End If
    Case "WA_POS日別時間売上F"
        If j = 1 Then
            For j = 0 To UBound(pKoushinDataTbl, 2)
               '配置ﾊﾟｽﾁｪｯｸ
                If pKigyoCd <> pKoushinDataTbl(0, j) Or pTenpoCd <> pKoushinDataTbl(1, j) Then
                    agintTenpoError = 1
                Else
                        xUpdTblNm = afChk_CsvDb(xTblNm, j, xMaxFld, xDelFlg)
                        If xUpdTblNm <> "" Then
                            If CInt(agstrKey(5, xDelFlg)) = 0 Then
                                agstrKey(5, xDelFlg) = 1
                                dbSQL = "DELETE FROM " & xUpdTblNm & " " & _
                                        "WHERE 企業CD = " & pKoushinDataTbl(0, j) & _
                                        " AND 店舗CD = " & pKoushinDataTbl(1, j) & _
                                        " AND 売上日 = '" & pKoushinDataTbl(2, j) & "'"
                                adoConn.Execute dbSQL
                            End If
                           
                            '-------------------add-sta Revision 13.5.28
                            xWhereStr = " 企業CD = " & pKoushinDataTbl(0, j)
                            xWhereStr = xWhereStr & " AND 店舗CD = " & pKoushinDataTbl(1, j)
                            xWhereStr = xWhereStr & " AND 売上日 = '" & pKoushinDataTbl(2, j) & "'"
                            xWhereStr = xWhereStr & " AND 時間 = " & pKoushinDataTbl(3, j)
                            xWhereStr = xWhereStr & " AND 分 = " & pKoushinDataTbl(4, j)
                            
                            If cDaoGetData(xUpdTblNm, "企業CD", xWhereStr) = False Then
                            '-------------------add-end Revision 13.5.28
                               
                                xSql = "INSERT INTO " & xUpdTblNm & " (" & _
                                       "企業CD,店舗CD,売上日,時間,分,O組数,O客数,O金額,S組数,S客数,S金額,ﾕｰｻﾞID,更新日付) VALUES (" & _
                                       pKoushinDataTbl(0, j) & "," & pKoushinDataTbl(1, j) & ",'" & pKoushinDataTbl(2, j) & "'," & _
                                       pKoushinDataTbl(3, j) & "," & pKoushinDataTbl(4, j) & "," & _
                                       pKoushinDataTbl(5, j) & "," & pKoushinDataTbl(6, j) & "," & pKoushinDataTbl(7, j) & "," & _
                                       pKoushinDataTbl(8, j) & "," & pKoushinDataTbl(9, j) & "," & pKoushinDataTbl(10, j) & ",'" & _
                                       pKoushinDataTbl(11, j) & "','" & xKousinTime & "')"
                                adoConn.Execute xSql
                            
                            '-------------------add-sta Revision 13.5.28
                            End If
                            '-------------------add-end Revision 13.5.28
                        End If
                End If
            Next
        End If
    Case "WA_POS日別売上支払明細F"
    '▼Rev 11.7.19 ADD by oisi
        If j = 1 Then
            For j = 0 To UBound(pKoushinDataTbl, 2)
               '配置ﾊﾟｽﾁｪｯｸ
                If pKigyoCd <> pKoushinDataTbl(0, j) Or pTenpoCd <> pKoushinDataTbl(1, j) Then
                    agintTenpoError = 1
                Else
                        xUpdTblNm = afChk_CsvDb(xTblNm, j, xMaxFld, xDelFlg)
                        If xUpdTblNm <> "" Then
                            If CInt(agstrKey(9, xDelFlg)) = 0 Then
                                agstrKey(9, xDelFlg) = 1
                                dbSQL = "DELETE FROM " & xUpdTblNm & " " & _
                                        "WHERE 企業CD = " & pKoushinDataTbl(0, j) & _
                                        " AND 店舗CD = " & pKoushinDataTbl(1, j) & _
                                        " AND 売上日 = '" & pKoushinDataTbl(2, j) & "'"
                                adoConn.Execute dbSQL
                            End If
                           
                            '-------------------add-sta Revision 13.5.28
                            xWhereStr = " 企業CD = " & pKoushinDataTbl(0, j)
                            xWhereStr = xWhereStr & " AND 店舗CD = " & pKoushinDataTbl(1, j)
                            xWhereStr = xWhereStr & " AND 売上日 = '" & pKoushinDataTbl(2, j) & "'"
                            
                            If cDaoGetData(xUpdTblNm, "企業CD", xWhereStr) = False Then
                            '-------------------add-end Revision 13.5.28
                           
                                xSql = "INSERT INTO " & xUpdTblNm & " (" & _
                                       "企業CD,店舗CD,売上日,計0回数,計0金額,計1回数,計1金額,計2回数,計2金額,計3回数,計3金額,ﾕｰｻﾞID,更新日付) VALUES (" & _
                                       pKoushinDataTbl(0, j) & "," & pKoushinDataTbl(1, j) & ",'" & pKoushinDataTbl(2, j) & "'," & _
                                       pKoushinDataTbl(3, j) & "," & pKoushinDataTbl(4, j) & "," & _
                                       pKoushinDataTbl(5, j) & "," & pKoushinDataTbl(6, j) & "," & _
                                       pKoushinDataTbl(7, j) & "," & pKoushinDataTbl(8, j) & "," & _
                                       pKoushinDataTbl(9, j) & "," & pKoushinDataTbl(10, j) & ",'" & _
                                       pKoushinDataTbl(11, j) & "','" & xKousinTime & "')"
                                adoConn.Execute xSql
                            
                            '-------------------add-sta Revision 13.5.28
                            End If
                            '-------------------add-end Revision 13.5.28
                    End If

                End If
            Next
        End If
    '▲Rev 11.7.19 ADD by oisi
    Case "WA_POS日別ﾒﾆｭｰF"
        If j = 1 Then
            KaishiDate = ""
            
            For j = 0 To UBound(pKoushinDataTbl, 2)
                If pKigyoCd <> pKoushinDataTbl(0, j) Or pTenpoCd <> pKoushinDataTbl(1, j) Then
                    agintTenpoError = 1
                Else
                        xUpdTblNm = afChk_CsvDb(xTblNm, j, xMaxFld, xDelFlg)
                        If xUpdTblNm <> "" Then
                            
                            If CInt(agstrKey(6, xDelFlg)) = 0 Then
                                agstrKey(6, xDelFlg) = 1
                                dbSQL = "DELETE FROM " & xUpdTblNm & " " & _
                                        "WHERE 企業CD = " & pKoushinDataTbl(0, j) & _
                                        " AND 店舗CD = " & pKoushinDataTbl(1, j) & _
                                        " AND 売上日 = '" & pKoushinDataTbl(2, j) & "'"
                                adoConn.Execute dbSQL
                            End If
                           
                            '-------------------add-sta Revision 13.5.28
                            xWhereStr = " 企業CD = " & pKoushinDataTbl(0, j)
                            xWhereStr = xWhereStr & " AND 店舗CD = " & pKoushinDataTbl(1, j)
                            xWhereStr = xWhereStr & " AND 売上日 = '" & pKoushinDataTbl(2, j) & "'"
                            xWhereStr = xWhereStr & " AND ﾒﾆｭｰｸﾞﾙｰﾌﾟCD = " & pKoushinDataTbl(3, j)
                            xWhereStr = xWhereStr & " AND ﾒﾆｭｰ部門CD = " & pKoushinDataTbl(4, j)
                            xWhereStr = xWhereStr & " AND ﾒﾆｭｰCD = " & pKoushinDataTbl(5, j)
                            xWhereStr = xWhereStr & " AND 売価 = " & pKoushinDataTbl(10, j)
                            xWhereStr = xWhereStr & " AND 原価 = " & pKoushinDataTbl(11, j)
                            
                            If cDaoGetData(xUpdTblNm, "企業CD", xWhereStr) = False Then
                            '-------------------add-end Revision 13.5.28
                           
                                xSql = "INSERT INTO " & xUpdTblNm & " (" & _
                                       "企業CD,店舗CD,売上日,ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,ﾒﾆｭｰ部門CD,ﾒﾆｭｰCD," & _
                                       "ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称,ﾒﾆｭｰ部門名称,ﾒﾆｭｰ名称," & _
                                       "数量,売価,原価,売価金額,原価金額,ﾕｰｻﾞID,更新日付) VALUES (" & _
                                       pKoushinDataTbl(0, j) & "," & pKoushinDataTbl(1, j) & ",'" & pKoushinDataTbl(2, j) & "'," & _
                                       pKoushinDataTbl(3, j) & "," & pKoushinDataTbl(4, j) & "," & pKoushinDataTbl(5, j) & ",'" & _
                                       pKoushinDataTbl(6, j) & "','" & pKoushinDataTbl(7, j) & "','" & pKoushinDataTbl(8, j) & "'," & _
                                       pKoushinDataTbl(9, j) & "," & pKoushinDataTbl(10, j) & "," & pKoushinDataTbl(11, j) & "," & _
                                       pKoushinDataTbl(12, j) & "," & pKoushinDataTbl(13, j) & ",'" & _
                                       pKoushinDataTbl(14, j) & "','" & xKousinTime & "')"
                                adoConn.Execute xSql
                            
                            '-------------------add-sta Revision 13.5.28
                            End If
                            '-------------------add-end Revision 13.5.28
                        
                        End If

                End If
            Next

'∇∇∇∇∇∇∇∇∇∇∇2002/09/24-メニュー名称・原価・原価金額追加--宮城---start
            'メニュー更新区分=Web優先時(1)
            If MenuUpKbn = 1 Then
                For tCnt = 0 To UBound(agstrHiduke)
                    If agstrHiduke(tCnt) <> "0000/00/00" Then
                    
'2003/03/11 ADD_S WA_POS日別ﾒﾆｭｰF/AK_日別ﾒﾆｭｰF判定
                        xFlg_Chk = True
                        xUpdTblNm = "WA_POS日別ﾒﾆｭｰF"
                        For xIdx = 0 To (aglngKey - 1)
                            If agstrKey(0, xIdx) = pKigyoCd And agstrKey(1, xIdx) = pTenpoCd And agstrKey(2, xIdx) = agstrHiduke(tCnt) Then
                                xFlg_Chk = False
                                xUpdTblNm = "WAK_POS日別ﾒﾆｭｰF"
                                Exit For
                            End If
                        Next xIdx
'2003/03/11 ADD_E
                    
                    End If
                Next
            End If
        End If
'∇∇∇∇∇∇∇∇∇∇∇----------------------------------------end
    Case "M_店舗ﾒﾆｭｰ"
        
        'ﾒﾆｭｰ更新区分取得
        If cDaoGetData("M_企業修正", "ﾒﾆｭｰ設定区分", "企業CD=" & pKigyoCd, MenuUpKbn) = False Then
            MenuUpKbn = "0"
        End If
        'メニュー更新区分=Local優先時(0)
        If MenuUpKbn = 0 Then
            'データを削除
            dbSQL = "DELETE FROM M_店舗ﾒﾆｭｰ WHERE 企業CD = " & pKigyoCd & " AND 店舗CD = " & pTenpoCd
            adoConn.Execute dbSQL
            
            For j = 0 To UBound(pKoushinDataTbl, 2)
               '配置ﾊﾟｽﾁｪｯｸ
                If pKigyoCd <> pKoushinDataTbl(0, j) Or pTenpoCd <> pKoushinDataTbl(2, j) Then
                    agintTenpoError = 1
                Else
                    xSql = "INSERT INTO M_店舗ﾒﾆｭｰ (" & _
                           "企業CD,業態CD,店舗CD,ﾒﾆｭｰ部門CD,ﾒﾆｭｰCD,ﾒﾆｭｰ名称,売価,原価,原価率,ﾕｰｻﾞID,更新日付) VALUES (" & _
                           pKoushinDataTbl(0, j) & "," & pKoushinDataTbl(1, j) & "," & pKoushinDataTbl(2, j) & "," & _
                           pKoushinDataTbl(3, j) & "," & pKoushinDataTbl(4, j) & ",'" & _
                           pKoushinDataTbl(5, j) & "'," & _
                           pKoushinDataTbl(6, j) & "," & pKoushinDataTbl(7, j) & "," & pKoushinDataTbl(8, j) & ",'" & _
                           pKoushinDataTbl(9, j) & "','" & pKoushinDataTbl(10, j) & "')"
                    adoConn.Execute xSql
                End If
            Next
        End If
    Case "B_勤怠F"

        Dim apstrShimeM As String
        Dim apstrGetudoSDay As String
        Dim apstrGetudoEDay As String
        Dim apstrShimeMPA As String
        Dim apstrGetudoSDayPA As String
        Dim apstrGetudoEDayPA As String
        Dim apstrTaikinTime As String
        Dim apstrSyukusai As String
        Dim apintYoubiKbn As Integer
        Dim apintResult As Integer
        Dim idx As Integer
        Dim apstrSyukinTime As String       '出勤時間
        Dim apintSyuTaikin As Integer       '出退勤区分
        Dim apstrTime(7) As String          '時間
        Dim WorkTime(4) As Currency         '勤務時間
        Dim RestTime(4) As Currency         '休憩時間
        Dim Jinkenhi As Currency            '人件費
        Dim Zangyo As Currency              '残業
        Dim SinyaT As Currency              '深夜時間
        Dim SinyaZangyo As Currency         '深夜残業時間
        Dim Hayade As Currency              '早出時間
        Dim KihonKaisi As String            '基本開始時間0～7
        Dim KihonSyuryo As String           '基本終了時間0～7
        Dim KihonUp(1) As Currency          '0:基本単価UP設定,1:基本単価UP設定区分
        Dim apAryTankaTime(3) As String
        Dim xSyaKbn As Variant              '社員区分
        Dim xUpdFlg As Integer              '勤怠取込ﾌﾗｸﾞ (1:取込)
        Dim xControlDay As String
        Dim xControlDayPa As String
        Dim xTankaSettei() As String
        Dim xSelRow As Integer
        Dim xRestIdx As Integer
        Dim xAllImportData() As String
        Dim xSyuseiResult As Boolean
        Dim xSyukkinMarumeTani As Integer
        Dim xRestMarumeTani As Integer
        Dim xZinkenhiTekiyouKubun As Integer
        Dim xDakokuFlg As Integer
        Dim xSyuseiFlg As Integer
        
        apintTaikinkbn = 0
        apintSyuTaikin = 0
        
        For j = 0 To UBound(pKoushinDataTbl, 2)
            
            '祝祭日かどうか
            If cDaoGetData("M_祝祭日", "年月日", "年月日='" & pKoushinDataTbl(2, j) & "'", apstrSyukusai) = False Then
                 apintYoubiKbn = Weekday(pKoushinDataTbl(2, j)) - 1
            Else
                 apintYoubiKbn = 7
            End If
            
            xUpdFlg = 1
            
 'M_社員に何度もアクセスしている為、無駄をなくす
            Select Case cfGetSyainMData(pKoushinDataTbl(2, j), CCur(pKoushinDataTbl(0, j)), CLng(pKoushinDataTbl(3, j)), CLng(pKoushinDataTbl(1, j)), apintYoubiKbn, aparyTanka)
            Case SQL_SUCCESS
                xSyaKbn = aparyTanka(PUB_SYA_SYAKBN)            '社員区分
                apintSyuTaikin = aparyTanka(PUB_SYA_KANRI)      '出退勤管理区分
            Case SQL_DATA_NONE
                ReDim aparyTanka(PUB_SYA_LAST)
                xUpdFlg = 0
            Case SQL_NG
                Call csPutLog("afGetSyainM_S", dbErrDescription, "Err_gap070")
            Exit Function
            End Select
           
           '配置ﾊﾟｽﾁｪｯｸ
            If pKigyoCd <> pKoushinDataTbl(0, j) Or pTenpoCd <> pKoushinDataTbl(42, j) Then
                agintTenpoError = 1
            Else
                dbSQL = "SELECT IsNull(WK_勤怠締_店舗.締年月度,WK_勤怠締_企業.締年月度)"
                dbSQL = dbSQL & ",締日"
                dbSQL = dbSQL & ",月度ﾌﾗｸﾞ"
                dbSQL = dbSQL & ",IsNull(WK_勤怠締_店舗.締年月度PA,WK_勤怠締_企業.締年月度PA)"
                dbSQL = dbSQL & ",締日PA"
                dbSQL = dbSQL & ",月度ﾌﾗｸﾞPA"
                dbSQL = dbSQL & ",単価1開始時間"
                dbSQL = dbSQL & ",単価2開始時間"
                dbSQL = dbSQL & ",単価3開始時間"
                dbSQL = dbSQL & ",単価4開始時間"
                dbSQL = dbSQL & ",金額計算端数"
                dbSQL = dbSQL & ",人件費まるめ区分"
                dbSQL = dbSQL & ",深夜区分1"
                dbSQL = dbSQL & ",深夜区分2"
                dbSQL = dbSQL & ",深夜区分3"
                dbSQL = dbSQL & ",深夜区分4"
                dbSQL = dbSQL & ",IsNull(WK_勤怠制御_店舗.区分,WK_勤怠制御_企業.区分)"
                dbSQL = dbSQL & ",IsNull(WK_勤怠制御_店舗.日数,WK_勤怠制御_企業.日数)"
                dbSQL = dbSQL & ",IsNull(WK_勤怠制御_店舗.日付,WK_勤怠制御_企業.日付)"
                dbSQL = dbSQL & ",IsNull(WK_勤怠制御_店舗PA.区分,WK_勤怠制御_企業PA.区分)"
                dbSQL = dbSQL & ",IsNull(WK_勤怠制御_店舗PA.日数,WK_勤怠制御_企業PA.日数)"
                dbSQL = dbSQL & ",IsNull(WK_勤怠制御_店舗PA.日付,WK_勤怠制御_企業PA.日付)"
                dbSQL = dbSQL & ",退勤時間設定区分"
                dbSQL = dbSQL & ",日付切替時刻"
                dbSQL = dbSQL & ",出勤時間"
                dbSQL = dbSQL & ",休憩時間"
                dbSQL = dbSQL & ",人件費適用区分"
                dbSQL = dbSQL & " FROM M_勤怠基本"
                dbSQL = dbSQL & " LEFT JOIN (SELECT * FROM B_勤怠締F WHERE 企業CD=" & pKoushinDataTbl(0, j) & " AND 店舗CD=0) WK_勤怠締_企業"
                dbSQL = dbSQL & " ON M_勤怠基本.企業CD = WK_勤怠締_企業.企業CD"
                dbSQL = dbSQL & " LEFT JOIN (SELECT * FROM B_勤怠締F WHERE 企業CD=" & pKoushinDataTbl(0, j) & " AND 店舗CD=" & pKoushinDataTbl(3, j) & ") WK_勤怠締_店舗"
                dbSQL = dbSQL & " ON M_勤怠基本.企業CD = WK_勤怠締_店舗.企業CD"
                dbSQL = dbSQL & " LEFT JOIN (SELECT * FROM M_勤怠ｺﾝﾄﾛｰﾙ WHERE 企業CD=" & pKoushinDataTbl(0, j) & " AND 店舗CD=0 AND PA識別ﾌﾗｸﾞ=0) WK_勤怠制御_企業"
                dbSQL = dbSQL & " ON M_勤怠基本.企業CD = WK_勤怠制御_企業.企業CD"
                dbSQL = dbSQL & " LEFT JOIN (SELECT * FROM M_勤怠ｺﾝﾄﾛｰﾙ WHERE 企業CD=" & pKoushinDataTbl(0, j) & " AND 店舗CD=" & pKoushinDataTbl(3, j) & " AND PA識別ﾌﾗｸﾞ=0) WK_勤怠制御_店舗"
                dbSQL = dbSQL & " ON M_勤怠基本.企業CD = WK_勤怠制御_店舗.企業CD"
                dbSQL = dbSQL & " LEFT JOIN (SELECT * FROM M_勤怠ｺﾝﾄﾛｰﾙ WHERE 企業CD=" & pKoushinDataTbl(0, j) & " AND 店舗CD=0 AND PA識別ﾌﾗｸﾞ=1) WK_勤怠制御_企業PA"
                dbSQL = dbSQL & " ON M_勤怠基本.企業CD = WK_勤怠制御_企業.企業CD"
                dbSQL = dbSQL & " LEFT JOIN (SELECT * FROM M_勤怠ｺﾝﾄﾛｰﾙ WHERE 企業CD=" & pKoushinDataTbl(0, j) & " AND 店舗CD=" & pKoushinDataTbl(3, j) & " AND PA識別ﾌﾗｸﾞ=1) WK_勤怠制御_店舗PA"
                dbSQL = dbSQL & " ON M_勤怠基本.企業CD = WK_勤怠制御_店舗.企業CD"
                dbSQL = dbSQL & " WHERE M_勤怠基本.企業CD = " & pKoushinDataTbl(0, j)
                Select Case cDaoSel2Mem(dbSQL, apstrTempTbl)
                Case SQL_NG, SQL_DATA_NONE
                'エラー
                    Call csPutLog("BuftoDB", dbErrDescription & " 【SQL】" & dbSQL, "Err_gap070")
                    Exit Function
                Case SQL_DATA_NONE
                    Call csPutLog("BuftoDB", "勤怠基本マスタが設定されていません。企業[" & pKoushinDataTbl(0, j) & "]", "gap070")
                    Exit Function
                Case SQL_SUCCESS
                    CngTime = apstrTempTbl(23, 0)
                    If IsNull(apstrTempTbl(0, 0)) Or apstrTempTbl(0, 0) = "" Then
                        apstrShimeM = "1900/01"
                    Else
                        apstrShimeM = apstrTempTbl(0, 0)
                    End If
                    
                    '勤怠制御日付取得
                    Select Case apstrTempTbl(16, 0)
                    Case "1"
                        xControlDay = Format(DateAdd("d", -CCur(apstrTempTbl(17, 0)), Now), "yyyy/mm/dd")
                    Case "2"
                        xControlDay = apstrTempTbl(18, 0)
                    Case Else
                        xControlDay = ""
                    End Select
                    
                    If IsNull(apstrTempTbl(3, 0)) Or apstrTempTbl(3, 0) = "" Then
                        apstrShimeMPA = "1900/01"
                    Else
                        apstrShimeMPA = apstrTempTbl(3, 0)
                    End If

                    '勤怠制御日付取得
                    Select Case apstrTempTbl(19, 0)
                    Case "1"
                        xControlDayPa = Format(DateAdd("d", -CCur(apstrTempTbl(20, 0)), Now), "yyyy/mm/dd")
                    Case "2"
                        xControlDayPa = apstrTempTbl(21, 0)
                    Case Else
                        xControlDayPa = ""
                    End Select
                
                    apintTaikinkbn = CInt(apstrTempTbl(22, 0))      '退勤時間設定区分
                    
                    xSyukkinMarumeTani = CInt(apstrTempTbl(24, 0))  '出勤時間
                    xRestMarumeTani = CInt(apstrTempTbl(25, 0))     '休憩時間
                    xZinkenhiTekiyouKubun = CInt(apstrTempTbl(26, 0)) '休憩時間
                    
                End Select
                            
                ReDim aparyUp(20)
                               
                xSelRow = 0
                '設定ﾁｪｯｸ(配列に無ければ取得する)
                xCnt = cGetArrayCount(xTankaSettei)
                For xSelRow = 0 To xCnt - 1
                    If CCur(xTankaSettei(PUB_TAN_KIGYO, xSelRow)) = CCur(pKoushinDataTbl(0, j)) And CCur(xTankaSettei(PUB_TAN_TENPO, xSelRow)) = CCur(pKoushinDataTbl(3, j)) And xTankaSettei(PUB_TAN_DATE, xSelRow) = Format(pKoushinDataTbl(2, j), "YYYY/MM/DD") Then Exit For
                Next
                If xSelRow >= xCnt Then
                    xSelRow = xCnt
                    Select Case cfGetTankaJikan(CCur(pKoushinDataTbl(0, j)), CLng(pKoushinDataTbl(3, j)), Format(pKoushinDataTbl(2, j), "YYYY/MM/DD"), "1", xTankaSettei)
                    Case SQL_SUCCESS
                    Case SQL_DATA_NONE
                        Call csPutLog("BuftoDB", "勤怠基本マスタが設定されていません。企業[" & pKoushinDataTbl(0, j) & "]", "gap070")
                        Exit Function
                    Case SQL_NG
                        Exit Function
                    End Select
                End If
                                  
                 '人件費まるめ区分
                 Marume = apstrTempTbl(11, 0)
                 
                 '金額計算端数の取得
                 apintHasu = apstrTempTbl(10, 0)
    
                Call csGetGetudoDate(apstrShimeM, CInt(apstrTempTbl(1, 0)), CInt(apstrTempTbl(2, 0)), apstrGetudoSDay, apstrGetudoEDay)
                Call csGetGetudoDate(apstrShimeMPA, CInt(apstrTempTbl(4, 0)), CInt(apstrTempTbl(5, 0)), apstrGetudoSDayPA, apstrGetudoEDayPA)
                
                'ﾌﾗｸﾞ初期化
                apJinkenhiUpdateFlg = 0 '人件費計算を行うか判定用
                apOuenFUpdateFlg = 0    '応援F作成を行うか判定用
                
                If ((pKoushinDataTbl(2, j) > apstrGetudoEDay And pKoushinDataTbl(2, j) > xControlDay And xSyaKbn = 0) _
                   Or (pKoushinDataTbl(2, j) > apstrGetudoEDayPA And pKoushinDataTbl(2, j) > xControlDayPa And xSyaKbn <> 0)) And xUpdFlg = 1 Then
                    
                    '勤怠応援区分取得（0:最新応援ﾃﾞｰﾀ優先,1:勤怠休憩含,2:前応援込3:後応援込）
                    If cDaoGetData("M_企業修正", "勤怠応援区分", "企業CD=" & pKoushinDataTbl(0, j), apOuenTaiou) = False Then
                        apOuenTaiou = 0
                    End If
                    
                    '人件費計算のための、ﾃﾞｰﾀをセット

                    '単価設定
                    If CInt(aparyTanka(PUB_SYA_KYUKBN)) = 1 Then
                    '日給
                        For i = 0 To 4
                            aparyTanka(PUB_SYA_BASETAN + i) = 0
                        Next
                    Else
                        '基本単価(0でない場合)
                        If aparyTanka(PUB_SYA_BASETAN) <> 0 Then
                            If CInt(xTankaSettei(PUB_TAN_BASEUPKBN, xSelRow)) = 0 Then 'UP額
                                aparyTanka(PUB_SYA_BASETAN) = CCur(aparyTanka(PUB_SYA_BASETAN)) + CCur(xTankaSettei(PUB_TAN_BASEUP, xSelRow))
                            Else    'UP率
                                aparyTanka(PUB_SYA_BASETAN) = CCur(aparyTanka(PUB_SYA_BASETAN)) * (1 + CCur(xTankaSettei(PUB_TAN_BASEUP, xSelRow)))
                            End If
                        End If
                        
                        If (CInt(xTankaSettei(PUB_TAN_TOKUTANUP, xSelRow)) = 1 And CInt(aparyTanka(PUB_SYA_TEKIYO)) = 0) Or CInt(aparyTanka(PUB_SYA_TEKIYO)) = 1 Then
                        '単価1～4UP適用時
                            For i = 0 To 3
                                If aparyTanka(PUB_SYA_TANKA1 + i) <> 0 Then
                                    If CInt(xTankaSettei(PUB_TAN_BASEUPKBN, xSelRow)) = 0 Then 'UP額
                                        aparyTanka(PUB_SYA_TANKA1 + i) = CCur(aparyTanka(PUB_SYA_TANKA1 + i)) + CCur(xTankaSettei(PUB_TAN_BASEUP, xSelRow))
                                    Else    'UP率
                                        aparyTanka(PUB_SYA_TANKA1 + i) = CCur(aparyTanka(PUB_SYA_TANKA1 + i)) * (1 + CCur(xTankaSettei(PUB_TAN_BASEUP, xSelRow)))
                                    End If
                                End If
                            Next
                        End If
                    End If
                    
                    For i = 0 To 3
                        aparyUp(i * 3 + 1) = xTankaSettei(0 + i, xSelRow)   '単価開始時間
                        aparyUp(i * 3 + 2) = xTankaSettei(9 + i, xSelRow)   '単価UP
                        aparyUp(i * 3 + 3) = xTankaSettei(15 + i, xSelRow)  '単価UP区分
                    Next
                    aparyUp(0) = xTankaSettei(PUB_TAN_TEKIYO, xSelRow)      '適用区分
                    aparyUp(13) = xTankaSettei(PUB_TAN_ZANUP, xSelRow)      '残業UP
                    aparyUp(14) = xTankaSettei(PUB_TAN_ZANUPKBN, xSelRow)   '残業UP区分
                    aparyUp(15) = xTankaSettei(PUB_TAN_DATEFROM, xSelRow)   '特殊FROM
                    aparyUp(16) = xTankaSettei(PUB_TAN_DATETO, xSelRow)     '特殊TO
                    
                    aparyUp(17) = xTankaSettei(PUB_TAN_SINYA1, xSelRow)     '深夜区分1
                    aparyUp(18) = xTankaSettei(PUB_TAN_SINYA2, xSelRow)     '深夜区分2
                    aparyUp(19) = xTankaSettei(PUB_TAN_SINYA3, xSelRow)     '深夜区分3
                    aparyUp(20) = xTankaSettei(PUB_TAN_SINYA4, xSelRow)     '深夜区分4
                    
                    If apOuenTaiou <> 0 Then '勤怠応援区分<>0

                        '出勤管理で、出勤or退勤のみしか入っていない場合
                        If (((pKoushinDataTbl(14, j) <> "" And pKoushinDataTbl(15, j) = "") Or (pKoushinDataTbl(14, j) = "" And pKoushinDataTbl(15, j) <> "")) And apintTaikinkbn <> 0 And apintSyuTaikin = 1) Then
                            
                            'シフト or 社員マスタから、出勤時間・退勤時間を自動セット
                            If afSetSyuTaikin(pKoushinDataTbl(), j, xUpdFlg, apstrSyukinTime, apstrTaikinTime) = False Then
                                Exit Function
                            End If
                            If apstrSyukinTime <> "" And apstrTaikinTime <> "" And apstrSyukinTime <> apstrTaikinTime Then
                                pKoushinDataTbl(14, j) = apstrSyukinTime
                                pKoushinDataTbl(15, j) = apstrTaikinTime
                            End If
                        End If
                                               
                        'B_勤怠ｴﾗｰFに登録
                        If afInsertErrorF(pKoushinDataTbl(), j, xMaxFld) = False Then
                            Exit Function
                        End If
                               
                        '該当社員、年月日の全取込ﾃﾞｰﾀ取得
                        If afGetAllImportData(pKoushinDataTbl(), j, xAllImportData) = False Then
                            Exit Function
                        End If
                               
                        'ｴﾗｰ判定、勤怠F更新
                        If afJudgeImport(pKoushinDataTbl(), j, xMaxFld, xAllImportData) = False Then
                            Exit Function
                        End If
                               
                    Else                    '勤怠応援区分=0
                        dbSQL = "DELETE FROM B_勤怠F WHERE 企業CD = " & pKoushinDataTbl(0, j) & " And 社員CD = " & pKoushinDataTbl(1, j) & " AND 年月日 = '" & pKoushinDataTbl(2, j) & "' AND 更新日付 < '" & pKoushinDataTbl(xMaxFld - 1, j) & "'"
                        adoConn.Execute dbSQL
                    
                        dbSQL = "SELECT 企業CD FROM B_勤怠F WHERE 企業CD = " & pKoushinDataTbl(0, j) & " AND 社員CD = " & pKoushinDataTbl(1, j) & " AND 年月日 = '" & pKoushinDataTbl(2, j) & "'"
                        adoConn.Execute dbSQL, apintResult
                        
                        If apintResult = 0 Then
                            xSql = "INSERT INTO B_勤怠F (" & _
                                   "企業CD,社員CD,年月日,店舗CD,部署CD,勤務区分," & _
                                   "打刻出勤時間,打刻退勤時間,打刻休憩1開始時間,打刻休憩1終了時間," & _
                                   "打刻休憩2開始時間,打刻休憩2終了時間,打刻休憩3開始時間,打刻休憩3終了時間," & _
                                   "出勤時間,退勤時間,休憩1開始時間,休憩1終了時間," & _
                                   "休憩2開始時間,休憩2終了時間,休憩3開始時間,休憩3終了時間," & _
                                   "実労働時間,単価1時間,単価2時間,単価3時間,単価4時間," & _
                                   "休憩1時間,休憩2時間,休憩3時間," & _
                                   "残業時間,単価1残業時間,単価2残業時間,単価3残業時間,単価4残業時間," & _
                                   "普通残業時間,深夜時間,深夜残業時間,休出残業時間,早出時間,遅刻時間,早退時間," & _
                                   "入力店舗CD,応援ﾌﾗｸﾞ,人件費,ｶｳﾝﾄ1,ｶｳﾝﾄ2,ｶｳﾝﾄ3,備考," & _
                                   "ﾕｰｻﾞID,更新日付) " & _
                                   "VALUES(" & _
                                   ""
                            xSql = xSql & _
                                pKoushinDataTbl(0, j) & "," & pKoushinDataTbl(1, j) & ",'" & pKoushinDataTbl(2, j) & "'," & _
                                pKoushinDataTbl(3, j) & "," & pKoushinDataTbl(4, j) & "," & pKoushinDataTbl(5, j) & ",'"
                                
                            For i = 6 To 18 Step 2
                               xSql = xSql & pKoushinDataTbl(i, j) & "','" & pKoushinDataTbl(i + 1, j) & "','"
                            Next
                           
                            xSql = xSql & pKoushinDataTbl(20, j) & "','" & pKoushinDataTbl(21, j) & "'"
                            
                            For i = 22 To 47
                               xSql = xSql & "," & IIf(pKoushinDataTbl(i, j) = "", 0, pKoushinDataTbl(i, j))
                            Next
                                
                            xSql = xSql & ",'" & _
                                pKoushinDataTbl(xMaxFld - 3, j) & "','" & _
                                pKoushinDataTbl(xMaxFld - 2, j) & "','" & pKoushinDataTbl(xMaxFld - 1, j) & "')"
                            
                            'SQL実行
                            adoConn.Execute xSql
                            
                            pCnt = pCnt + 1
                            
                            If (xBKintVer = 1 And pKoushinDataTbl(14, j) <> "" And pKoushinDataTbl(15, j) <> "") Or _
                               (((pKoushinDataTbl(14, j) <> "" And pKoushinDataTbl(15, j) = "") Or (pKoushinDataTbl(14, j) = "" And pKoushinDataTbl(15, j) <> "")) And apintTaikinkbn <> 0) Or _
                               apUpdFlg = 1 Then
                                apstrTaikinTime = ""
                                '変数クリア
                                KihonKaisi = ""
                                KihonSyuryo = ""
                                
                                '旧勤怠
                                If xBKintVer = 1 And pKoushinDataTbl(14, j) <> "" And pKoushinDataTbl(15, j) <> "" Then
                                    apstrSyukinTime = pKoushinDataTbl(14, j)
                                    apstrTaikinTime = pKoushinDataTbl(15, j)
                                    KihonKaisi = aparyTanka(PUB_SYA_KINMUSTA)
                                    KihonSyuryo = aparyTanka(PUB_SYA_KINMUEND)
                                
                                '出勤管理で、出勤or退勤のみしか入っていない場合
                                ElseIf (((pKoushinDataTbl(14, j) <> "" And pKoushinDataTbl(15, j) = "") Or (pKoushinDataTbl(14, j) = "" And pKoushinDataTbl(15, j) <> "")) And apintTaikinkbn <> 0 And apintSyuTaikin = 1) Then
                                
                                    'シフト or 社員マスタから、出勤時間・退勤時間を自動セット
                                    If afSetSyuTaikin(pKoushinDataTbl(), j, xUpdFlg, apstrSyukinTime, apstrTaikinTime) = False Then
                                        Exit Function
                                    End If
                                Else
                                    apstrSyukinTime = pKoushinDataTbl(14, j)
                                    apstrTaikinTime = pKoushinDataTbl(15, j)
                                End If
                                
                                
                                
                                '退勤時間が取得できていれば、人件費計算ﾌﾗｸﾞを立てる
                                If apstrSyukinTime <> "" And apstrTaikinTime <> "" And apstrSyukinTime <> apstrTaikinTime And xUpdFlg = 1 Then
                                    apJinkenhiUpdateFlg = 1
                                    
                                    '出退勤時間セット
                                    pKoushinDataTbl(14, j) = apstrSyukinTime
                                    pKoushinDataTbl(15, j) = apstrTaikinTime
                                    
                                End If
                            End If
                            
                        End If
                    End If
                    
                    '休憩時間の不正チェック
                    If cfIsNotReigaiData(pKoushinDataTbl(14, j), pKoushinDataTbl(15, j), pKoushinDataTbl(16, j), pKoushinDataTbl(17, j), pKoushinDataTbl(18, j), pKoushinDataTbl(19, j), pKoushinDataTbl(20, j), pKoushinDataTbl(21, j)) = False Then
                        apJinkenhiUpdateFlg = 0
                        Call csPutLog("BuftoDB", "勤怠エラーデータ 企業CD:" & pKoushinDataTbl(0, j) & " 社員CD:" & pKoushinDataTbl(1, j) & " 年月日:" & pKoushinDataTbl(2, j), "Err_gap070")
                        '実績数量をクリア
                        xSql = ""
                        xSql = xSql & "UPDATE B_勤怠F"
                        xSql = xSql & "   SET 実労働時間 = 0"
                        xSql = xSql & "     , 単価1時間 = 0"
                        xSql = xSql & "     , 単価2時間 = 0"
                        xSql = xSql & "     , 単価3時間 = 0"
                        xSql = xSql & "     , 単価4時間 = 0"
                        xSql = xSql & "     , 休憩1時間 = 0"
                        xSql = xSql & "     , 休憩2時間 = 0"
                        xSql = xSql & "     , 休憩3時間 = 0"
                        xSql = xSql & "     , 残業時間 = 0"
                        xSql = xSql & "     , 単価1残業時間 = 0"
                        xSql = xSql & "     , 単価2残業時間 = 0"
                        xSql = xSql & "     , 単価3残業時間 = 0"
                        xSql = xSql & "     , 単価4残業時間 = 0"
                        xSql = xSql & "     , 普通残業時間 = 0"
                        xSql = xSql & "     , 深夜時間 = 0"
                        xSql = xSql & "     , 深夜残業時間 = 0"
                        xSql = xSql & "     , 休出残業時間 = 0"
                        xSql = xSql & "     , 早出時間 = 0"
                        xSql = xSql & "     , 人件費 = 0"
                        xSql = xSql & " WHERE 企業CD = " & pKoushinDataTbl(0, j)
                        xSql = xSql & "   AND 社員CD = " & pKoushinDataTbl(1, j)
                        xSql = xSql & "   AND 年月日 = '" & pKoushinDataTbl(2, j) & "'"
                        '▼ Rev 12.11.20 add start
                        xSql = xSql & "   AND 更新日付 = '" & pKoushinDataTbl(xMaxFld - 1, j) & "'"
                        '▲ Rev 12.11.20 add end
                        'SQL実行
                        adoConn.Execute xSql
                    End If
                    
                    If apJinkenhiUpdateFlg = 1 Then    '人件費計算ﾌﾗｸﾞがオンのとき
      
                '--人件費の取得--
                        
                        '引数設定（出勤時間～休憩終了時間3)
                        For i = 0 To 7
                            apstrTime(i) = pKoushinDataTbl(i + 14, j)
                        Next i

                        '人件費取得
                        If cfSetData(apstrTime, aparyTanka, aparyUp, Marume, apintHasu, Jinkenhi, Zangyo, WorkTime, RestTime) = SQL_NG Then
                            Call csPutLog("BuftoDB", "企業CD:" & pKoushinDataTbl(0, j) & " 社員CD:" & pKoushinDataTbl(1, j) & "の人件費取得に失敗しました", "Err_gap070")
                        End If

                        If CInt(aparyTanka(PUB_SYA_KYUKBN)) = 1 Then
                        '日給
                           Jinkenhi = CCur(aparyTanka(PUB_SYA_NIKKYU))
                        End If

                        '時間取得(勤務時間、休憩時間、実労働時間、早出時間、深夜時間、残業時間)
                        If afGetZikan(WorkTime, RestTime, apstrTime, aparyTanka(PUB_SYA_KINMUSTA), aparyTanka(PUB_SYA_KINMUEND), pKoushinDataTbl(14, j), aparyUp, Hayade, SinyaT, Zan, Zangyo, SinyaZangyo) = False Then
                            Exit Function
                        End If
                         
                        If aparyWorkTime(0) > 0 Then
                            '勤怠ファイル更新
                            xSql = "UPDATE B_勤怠F SET "
                            For i = 1 To TANKA_MAX
                                xSql = xSql & "単価" & i & "時間 = " & aparyWorkTime(i) & ","
                            Next
                            xSql = xSql & "出勤時間 = '" & pKoushinDataTbl(14, j) & "'," & _
                                          "退勤時間 = '" & pKoushinDataTbl(15, j) & "'," & _
                                          "休憩1開始時間 = '" & pKoushinDataTbl(16, j) & "'," & _
                                          "休憩1終了時間 = '" & pKoushinDataTbl(17, j) & "'," & _
                                          "休憩2開始時間 = '" & pKoushinDataTbl(18, j) & "'," & _
                                          "休憩2終了時間 = '" & pKoushinDataTbl(19, j) & "'," & _
                                          "休憩3開始時間 = '" & pKoushinDataTbl(20, j) & "'," & _
                                          "休憩3終了時間 = '" & pKoushinDataTbl(21, j) & "'," & _
                                          "休憩1時間 = " & aparyWorkTime(5) & "," & _
                                          "休憩2時間 = " & aparyWorkTime(6) & "," & _
                                          "休憩3時間 = " & aparyWorkTime(7) & "," & _
                                          "実労働時間 = " & aparyWorkTime(0) & "," & _
                                          "残業時間 = " & Zangyo & "," & _
                                          "単価1残業時間 = " & Zan(0) & "," & _
                                          "単価2残業時間 = " & Zan(1) & "," & _
                                          "単価3残業時間 = " & Zan(2) & "," & _
                                          "単価4残業時間 = " & Zan(3) & "," & _
                                          "深夜時間 = " & SinyaT & "," & _
                                          "深夜残業時間 = " & SinyaZangyo & "," & _
                                          "早出時間 = " & Hayade & "," & _
                                          "人件費 = " & Jinkenhi & " " & _
                                          "WHERE 企業CD = " & pKoushinDataTbl(0, j) & " " & _
                                          "AND 社員CD = " & pKoushinDataTbl(1, j) & " AND 年月日 = '" & pKoushinDataTbl(2, j) & "'"
                            adoConn.Execute xSql
                            tCnt = tCnt + 1
                        End If
                    End If
                    
                     '2010/11/22 追加 --s
                    '勤怠データ修正チェック
                    xDakokuFlg = 0
                    xSyuseiFlg = 0
                    xSyuseiResult = cfChkDakokuTime(pKoushinDataTbl(6, j), pKoushinDataTbl(14, j), _
                                                    pKoushinDataTbl(7, j), pKoushinDataTbl(15, j), _
                                                    pKoushinDataTbl(8, j), pKoushinDataTbl(16, j), _
                                                    pKoushinDataTbl(9, j), pKoushinDataTbl(17, j), _
                                                    pKoushinDataTbl(10, j), pKoushinDataTbl(18, j), _
                                                    pKoushinDataTbl(11, j), pKoushinDataTbl(19, j), _
                                                    pKoushinDataTbl(12, j), pKoushinDataTbl(20, j), _
                                                    pKoushinDataTbl(13, j), pKoushinDataTbl(21, j), _
                                                    xSyukkinMarumeTani, 0, 1, _
                                                    xRestMarumeTani, 1, 0, xSyuseiFlg, xDakokuFlg)
                    
                    If xSyuseiResult Then
                        xSql = "DELETE FROM B_勤怠修正F WHERE 企業CD = " & pKoushinDataTbl(0, j) & " AND 社員CD = " & pKoushinDataTbl(1, j) & " AND 年月日 = '" & pKoushinDataTbl(2, j) & "'"
                        'SQL実行
                        adoConn.Execute xSql
                    
                        xSql = "INSERT INTO B_勤怠修正F (企業CD,社員CD,年月日,修正ﾌﾗｸﾞ,打刻なしﾌﾗｸﾞ,ﾕｰｻﾞID,更新日付)"
                        xSql = xSql & " VALUES "
                        xSql = xSql & " (" & pKoushinDataTbl(0, j) & "," & pKoushinDataTbl(1, j)
                        xSql = xSql & ",'" & pKoushinDataTbl(2, j) & "'," & xSyuseiFlg & "," & xDakokuFlg & ",'GAP070','" & Format(Now, "yyyy/mm/dd hh:nn:ss") & "')"
                        'SQL実行
                        adoConn.Execute xSql
                        
                    End If
                    '2010/11/22 追加 --e
                   
                    If apOuenFUpdateFlg = 1 Then
                        '応援F作成
                        If afMakeOuenF(pKoushinDataTbl, j, xAllImportData) = False Then
                            Exit Function
                        End If
                    
                    End If
                    
                End If

                '【休憩時間自動設定】指定休憩時間が出勤-退勤 内である場合、休憩自動設定
                    '休憩時間自動設定
                    If afSetKyukei(pKoushinDataTbl(14, j), pKoushinDataTbl(15, j), CLng(pKoushinDataTbl(0, j)), CLng(pKoushinDataTbl(1, j)), pKoushinDataTbl(2, j), apintYoubiKbn _
                        , aparyTanka(PUB_SYA_KINMUSTA), aparyTanka(PUB_SYA_KINMUEND), aparyUp) = False Then
                        Exit Function
                    End If
                    
                '応援先店舗情報を参照する設定の場合、人件費再計算
                    If afOuensakiZinkenhi(CLng(pKoushinDataTbl(0, j)), CLng(pKoushinDataTbl(1, j)), pKoushinDataTbl(2, j), apintYoubiKbn, xZinkenhiTekiyouKubun, aparyUp, xSyukkinMarumeTani, xTankaSettei, xSelRow) = False Then
                        Exit Function
                    End If
                
                '-- ﾌﾟﾛｼｰｼﾞｬ[PB_勤怠ｻﾌﾞ更新]を起動 -------
                If afExecuteProcedure(CLng(pKoushinDataTbl(0, j)), CLng(pKoushinDataTbl(1, j)), CStr(pKoushinDataTbl(2, j))) = False Then
                    Exit Function
                End If
            End If
        Next
        Set xRs = Nothing
    Case "M_店舗ﾒﾆｭｰ部門"
        'ﾒﾆｭｰ更新区分取得
        If cDaoGetData("M_企業修正", "ﾒﾆｭｰ設定区分", "企業CD=" & pKigyoCd, MenuUpKbn) = False Then
            MenuUpKbn = "0"
        End If
        'メニュー更新区分=Local優先時(0)
        If MenuUpKbn = 0 Then
            'データを削除
            dbSQL = "DELETE FROM M_店舗ﾒﾆｭｰ部門 WHERE 企業CD = " & pKigyoCd & " AND 店舗CD = " & pTenpoCd
            adoConn.Execute dbSQL
            
            For j = 0 To UBound(pKoushinDataTbl, 2)
               '配置ﾊﾟｽﾁｪｯｸ
                If pKigyoCd <> pKoushinDataTbl(0, j) Or pTenpoCd <> pKoushinDataTbl(1, j) Then
                    agintTenpoError = 1
                Else
                    xSql = "INSERT INTO M_店舗ﾒﾆｭｰ部門 (" & _
                           "企業CD,店舗CD,ﾒﾆｭｰ部門CD,ﾒﾆｭｰ部門名称,ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,ﾕｰｻﾞID,更新日付) VALUES (" & _
                           pKoushinDataTbl(0, j) & "," & pKoushinDataTbl(1, j) & "," & pKoushinDataTbl(2, j) & ",'" & _
                           pKoushinDataTbl(3, j) & "'," & pKoushinDataTbl(4, j) & ",'" & _
                           pKoushinDataTbl(5, j) & "','" & pKoushinDataTbl(6, j) & "')"
                    adoConn.Execute xSql
                End If
            Next
        End If
    Case "A_ｻﾝｴﾊﾞｰ会計F"
        For j = 0 To UBound(pKoushinDataTbl, 2)
           '配置ﾊﾟｽﾁｪｯｸ
            If pKigyoCd <> pKoushinDataTbl(0, j) Or pTenpoCd <> pKoushinDataTbl(1, j) Then
                agintTenpoError = 1
            Else
            '日別売上の仕入準備金を社員CD代わりに使用しているため....。
            
                xUpdTblNm = afChk_CsvDb(xTblNm, j, xMaxFld, xDelFlg)
                
                If xUpdTblNm <> "" Then
                    dbSQL = " UPDATE " & xUpdTblNm & " SET " & _
                            " 送料 = " & pKoushinDataTbl(3, j) & _
                            ",ﾕｰｻﾞID = '" & pKoushinDataTbl(xMaxFld - 1, j) & "',更新日付='" & xKousinTime & "'" & _
                            " WHERE 企業CD = " & pKigyoCd & " AND 店舗CD = " & pTenpoCd & _
                            " AND 売上日 = '" & pKoushinDataTbl(2, j) & "'"
                    adoConn.Execute dbSQL
                End If
                
            End If
        Next
    Case "A_ｻﾝｴﾊﾞｰ売上伝票HF"
       
        For j = 0 To UBound(pKoushinDataTbl, 2)
            xUpdTblNm = afChk_CsvDb(xTblNm, j, xMaxFld, xDelFlg)
           '配置ﾊﾟｽﾁｪｯｸ
            If xUpdTblNm <> "" Then
                If pKigyoCd <> pKoushinDataTbl(0, j) Or pTenpoCd <> pKoushinDataTbl(1, j) Then
                Else
                    If pKbn = 2 Then
                        If CInt(agstrKey(7, xDelFlg)) = 0 Then
                            agstrKey(7, xDelFlg) = 1
                            dbSQL = "DELETE FROM " & xUpdTblNm & " " & _
                                    "WHERE 企業CD = " & pKoushinDataTbl(0, j) & _
                                    " AND 店舗CD = " & pKoushinDataTbl(1, j) & _
                                    " AND 売上日 = '" & pKoushinDataTbl(2, j) & "'"
                            adoConn.Execute dbSQL
                        End If
                    Else
                        'DELETE
                        dbSQL = "DELETE FROM " & xUpdTblNm & _
                                " WHERE 企業CD = " & pKoushinDataTbl(0, j) & _
                                " AND 店舗CD = " & pKoushinDataTbl(1, j) & _
                                " AND 売上日 = '" & pKoushinDataTbl(2, j) & "'" & _
                                " AND 伝票時間帯 = " & pKoushinDataTbl(3, j) & "" & _
                                " AND 連番 = " & pKoushinDataTbl(4, j) & "" & _
                                " AND 更新日付 <= '" & pKoushinDataTbl(xMaxFld, j) & "'"
                        adoConn.Execute dbSQL
                    End If
                End If
            End If
         Next
         
         For j = 0 To UBound(pKoushinDataTbl, 2)
            xUpdTblNm = afChk_CsvDb(xTblNm, j, xMaxFld, xDelFlg)
            If xUpdTblNm <> "" Then
                '配置ﾊﾟｽﾁｪｯｸ
                If pKigyoCd <> pKoushinDataTbl(0, j) Or pTenpoCd <> pKoushinDataTbl(1, j) Then
                    agintTenpoError = 1
                Else
                    dbSQL = "SELECT * FROM " & xUpdTblNm & " WHERE 企業CD = " & pKoushinDataTbl(0, j) _
                            & " AND 店舗CD = " & pKoushinDataTbl(1, j) _
                            & " AND 売上日 = '" & pKoushinDataTbl(2, j) & "'" _
                            & " AND 伝票時間帯 = " & pKoushinDataTbl(3, j) _
                            & " AND 連番 = " & pKoushinDataTbl(4, j)
                    xRs.ActiveConnection = adoConn
                    xRs.Source = dbSQL
                    xRs.CursorType = adOpenKeyset
                    xRs.LockType = adLockOptimistic
                    xRs.Open
                    If xRs.EOF Then
                        xRs.Close
                        xSql = "INSERT INTO " & xUpdTblNm & " (" & _
                               "企業CD,店舗CD,売上日,伝票時間帯,連番," & _
                               "売上区分,入力方法,客数,伝票ﾏｽﾀ合計金額,伝票合計金額,ﾁｹｯﾄ枚数,ｾｯﾄ数," & _
                               "ﾕｰｻﾞID,更新日付) VALUES (" & _
                               pKoushinDataTbl(0, j) & "," & pKoushinDataTbl(1, j) & ",'" & _
                               pKoushinDataTbl(2, j) & "'," & pKoushinDataTbl(3, j) & "," & _
                               pKoushinDataTbl(4, j) & "," & pKoushinDataTbl(5, j) & "," & _
                               pKoushinDataTbl(6, j) & "," & pKoushinDataTbl(7, j) & "," & _
                               pKoushinDataTbl(8, j) & "," & pKoushinDataTbl(9, j) & "," & _
                               pKoushinDataTbl(10, j) & "," & pKoushinDataTbl(11, j) & ",'" & _
                               pKoushinDataTbl(xMaxFld - 1, j) & "','" & pKoushinDataTbl(xMaxFld, j) & "')"
                        adoConn.Execute xSql
                    Else
                        xRs.Close
                    End If
                End If
            End If
        Next
        Set xRs = Nothing
    Case "A_ｻﾝｴﾊﾞｰ売上伝票MF"
    Dim xRenban As Integer
    Dim xJikantai As Integer
   
        xRenban = -1
        xJikantai = 0
        xTempDay = ""
        For j = 0 To UBound(pKoushinDataTbl, 2)
            xUpdTblNm = afChk_CsvDb(xTblNm, j, xMaxFld, xDelFlg)
            If xUpdTblNm <> "" Then
                '配置ﾊﾟｽﾁｪｯｸ
                If pKigyoCd <> pKoushinDataTbl(0, j) Or pTenpoCd <> pKoushinDataTbl(1, j) Then
                Else
                    If pKbn = 2 Then
                        If CInt(agstrKey(8, xDelFlg)) = 0 Then
                            agstrKey(8, xDelFlg) = 1
                            dbSQL = "DELETE FROM " & xUpdTblNm & " " & _
                                    "WHERE 企業CD = " & pKoushinDataTbl(0, j) & _
                                    " AND 店舗CD = " & pKoushinDataTbl(1, j) & _
                                    " AND 売上日 = '" & pKoushinDataTbl(2, j) & "'"
                            adoConn.Execute dbSQL
                        End If
                    Else
                        If xRenban <> CInt(pKoushinDataTbl(3, j)) Or xJikantai <> CInt(pKoushinDataTbl(4, j)) _
                            Or xTempDay <> pKoushinDataTbl(2, j) Then
                            dbSQL = "DELETE FROM " & xUpdTblNm & _
                                    " WHERE 企業CD = " & pKoushinDataTbl(0, j) & _
                                    " AND 店舗CD = " & pKoushinDataTbl(1, j) & _
                                    " AND 売上日 = '" & pKoushinDataTbl(2, j) & "'" & _
                                    " AND 伝票時間帯 = " & pKoushinDataTbl(3, j) & _
                                    " AND 連番 = " & pKoushinDataTbl(4, j) & _
                                    " AND 更新日付 <= '" & pKoushinDataTbl(xMaxFld, j) & "'"
                            adoConn.Execute dbSQL
                            xRenban = pKoushinDataTbl(3, j)
                            xJikantai = pKoushinDataTbl(4, j)
                            xTempDay = pKoushinDataTbl(2, j)
                        End If
                    End If
                End If
            End If
        Next
        
        For j = 0 To UBound(pKoushinDataTbl, 2)
            xUpdTblNm = afChk_CsvDb(xTblNm, j, xMaxFld, xDelFlg)
            If xUpdTblNm <> "" Then
                '配置ﾊﾟｽﾁｪｯｸ
                If pKigyoCd <> pKoushinDataTbl(0, j) Or pTenpoCd <> pKoushinDataTbl(1, j) Then
                    agintTenpoError = 1
                Else
                    dbSQL = "SELECT * FROM " & xUpdTblNm & " WHERE 企業CD = " & pKoushinDataTbl(0, j) _
                            & " AND 店舗CD = " & pKoushinDataTbl(1, j) _
                            & " AND 売上日 = '" & pKoushinDataTbl(2, j) & "'" _
                            & " AND 伝票時間帯 = " & pKoushinDataTbl(3, j) _
                            & " AND 連番 = " & pKoushinDataTbl(4, j) _
                            & " AND 更新日付 > '" & pKoushinDataTbl(xMaxFld, j) & "'"
                    xRs.ActiveConnection = adoConn
                    xRs.Source = dbSQL
                    xRs.CursorType = adOpenKeyset
                    xRs.LockType = adLockOptimistic
                    xRs.Open
                    If xRs.EOF Then
                        xRs.Close
                        xSql = "INSERT INTO " & xUpdTblNm & " (" & _
                               "企業CD,店舗CD,売上日,伝票時間帯,連番,行番号," & _
                               "ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称,ﾒﾆｭｰ部門CD,ﾒﾆｭｰ部門名称,ﾒﾆｭｰCD,ﾒﾆｭｰ名称," & _
                               "数量,増量,内容量,ﾏｽﾀ単価,単価,原価,金額," & _
                               "ﾕｰｻﾞID,更新日付) VALUES (" & _
                               pKoushinDataTbl(0, j) & "," & pKoushinDataTbl(1, j) & ",'" & _
                               pKoushinDataTbl(2, j) & "'," & pKoushinDataTbl(3, j) & "," & _
                               pKoushinDataTbl(4, j) & "," & pKoushinDataTbl(5, j) & "," & _
                               pKoushinDataTbl(6, j) & ",'" & pKoushinDataTbl(7, j) & "'," & _
                               pKoushinDataTbl(8, j) & ",'" & pKoushinDataTbl(9, j) & "'," & _
                               pKoushinDataTbl(10, j) & ",'" & pKoushinDataTbl(11, j) & "'," & _
                               pKoushinDataTbl(12, j) & "," & pKoushinDataTbl(13, j) & "," & _
                               pKoushinDataTbl(14, j) & "," & pKoushinDataTbl(15, j) & "," & _
                               pKoushinDataTbl(16, j) & "," & pKoushinDataTbl(17, j) & "," & pKoushinDataTbl(18, j) & ",'" & _
                               pKoushinDataTbl(xMaxFld - 1, j) & "','" & pKoushinDataTbl(xMaxFld, j) & "')"
                        adoConn.Execute xSql
                    Else
                        xRs.Close
                    End If
                End If
            End If
        Next
        Set xRs = Nothing
    Case "A_ｻﾝｴﾊﾞｰ日報報告F"
        For j = 0 To UBound(pKoushinDataTbl, 2)
            xUpdTblNm = afChk_CsvDb(xTblNm, j, xMaxFld, xDelFlg)
            If xUpdTblNm <> "" Then
                '配置ﾊﾟｽﾁｪｯｸ
                If pKigyoCd <> pKoushinDataTbl(0, j) Or pTenpoCd <> pKoushinDataTbl(1, j) Then
                    agintTenpoError = 1
                Else
                    dbSQL = "DELETE FROM " & xUpdTblNm & " " & _
                           "WHERE 企業CD = " & pKoushinDataTbl(0, j) & _
                           " AND 店舗CD = " & pKoushinDataTbl(1, j) & _
                           " AND 売上日 = '" & pKoushinDataTbl(2, j) & "'" & _
                           " AND 更新日付 < '" & pKoushinDataTbl(xMaxFld, j) & "'"
                    adoConn.Execute dbSQL
                    
                    dbSQL = "SELECT * FROM " & xUpdTblNm & " WHERE 企業CD = " & pKoushinDataTbl(0, j) _
                            & " AND 店舗CD = " & pKoushinDataTbl(1, j) _
                            & " AND 売上日 = '" & pKoushinDataTbl(2, j) & "'"
                    xRs.ActiveConnection = adoConn
                    xRs.Source = dbSQL
                    xRs.CursorType = adOpenKeyset
                    xRs.LockType = adLockOptimistic
                    xRs.Open
                    If xRs.EOF Then
                        xRs.Close
                        xSql = " INSERT INTO " & xUpdTblNm & " (企業CD,店舗CD,売上日" & _
                               ",ｺｰﾋｰﾁｹｯﾄ販売枚数,ｺｰﾋｰﾁｹｯﾄ回収枚数,DMﾁｹｯﾄ回収枚数" & _
                               ",別注ｷﾞﾌﾄｾｯﾄ数,別注ｷﾞﾌﾄ金額,無料試飲券回収枚数,その他販促券回収枚数" & _
                               ",ﾕｰｻﾞID,更新日付) VALUES (" & _
                               pKoushinDataTbl(0, j) & "," & pKoushinDataTbl(1, j) & ",'" & pKoushinDataTbl(2, j) & "'" & _
                               "," & pKoushinDataTbl(3, j) & "," & pKoushinDataTbl(4, j) & "," & pKoushinDataTbl(5, j) & _
                               "," & pKoushinDataTbl(6, j) & "," & pKoushinDataTbl(7, j) & "," & pKoushinDataTbl(8, j) & "," & pKoushinDataTbl(9, j) & _
                               ",'" & pKoushinDataTbl(xMaxFld - 1, j) & "','" & pKoushinDataTbl(xMaxFld, j) & "')"
                       adoConn.Execute xSql
                    Else
                        xRs.Close
                    End If
                    
                End If
            End If
        Next
    Case "M_静紋"
        For j = 0 To UBound(pKoushinDataTbl, 2)
            '配置ﾊﾟｽﾁｪｯｸ
            If pKigyoCd <> pKoushinDataTbl(0, j) Then
                agintTenpoError = 1
            Else
                xSql = "DELETE FROM " & xTblNm & " " & _
                       "WHERE 企業CD = " & pKoushinDataTbl(0, j) & _
                       " AND 社員CD = " & pKoushinDataTbl(1, j) & _
                       " AND 更新日付 < '" & pKoushinDataTbl(xMaxFld, j) & "'"
                adoConn.Execute xSql
                
                xSql = "SELECT * FROM " & xTblNm & " WHERE 企業CD = " & pKoushinDataTbl(0, j) _
                        & " AND 社員CD = " & pKoushinDataTbl(1, j) _
                        & " AND 更新日付 >='" & pKoushinDataTbl(xMaxFld, j) & "'"
                        
                xRs.ActiveConnection = adoConn
                xRs.Source = xSql
                xRs.CursorType = adOpenKeyset
                xRs.LockType = adLockOptimistic
                xRs.Open
                If xRs.EOF Then
                    xRs.Close
                    xSql = " INSERT INTO " & xTblNm & " (企業CD,社員CD,KeyCd,静紋CD" & _
                           ",更新日付) VALUES (" & _
                           pKoushinDataTbl(0, j) & "," & pKoushinDataTbl(1, j) & "," & pKoushinDataTbl(2, j) & "," & _
                           "'" & pKoushinDataTbl(3, j) & "'" & _
                           ",'" & pKoushinDataTbl(xMaxFld, j) & "')"
                   adoConn.Execute xSql
                Else
                    If xRs("更新日付") > pKoushinDataTbl(xMaxFld, j) Then
                        xRs.Close
                    Else
                        xRs.Close
                        xSql = "SELECT * FROM " & xTblNm & " WHERE 企業CD = " & pKoushinDataTbl(0, j) _
                                & " AND 社員CD = " & pKoushinDataTbl(1, j) _
                                & " AND KeyCd =" & pKoushinDataTbl(2, j) _
                                & " AND 更新日付 >='" & pKoushinDataTbl(xMaxFld, j) & "'"
                                
                        xRs.ActiveConnection = adoConn
                        xRs.Source = xSql
                        xRs.CursorType = adOpenKeyset
                        xRs.LockType = adLockOptimistic
                        xRs.Open
                        If xRs.EOF Then
                            xRs.Close
                            xSql = " INSERT INTO " & xTblNm & " (企業CD,社員CD,KeyCd,静紋CD" & _
                                   ",更新日付) VALUES (" & _
                                   pKoushinDataTbl(0, j) & "," & pKoushinDataTbl(1, j) & "," & pKoushinDataTbl(2, j) & "," & _
                                   "'" & pKoushinDataTbl(3, j) & "'" & _
                                   ",'" & pKoushinDataTbl(xMaxFld, j) & "')"
                           adoConn.Execute xSql
                        Else
                            xRs.Close
                        End If
                    End If
                End If
            End If
        Next
    End Select
    
    BuftoDB = True
    Exit Function
'*------------------*
'*   異常終了処理   *
'*------------------*
ErrorHandler:
    If dbErrDescription = "" Then
        dbErrDescription = Replace(Err.Description, "'", "")
    End If
    aglngErrorNumber = Err.Number
    Call csPutLog("BuftoDB", Err.Description, "Err_gap070")
    
    On Error GoTo 0
End Function

Private Function BuftoWork_Kenbaiki(pKoushinDataTbl() As String, pIdx As Integer, _
pKigyo As String, pTenpo As String, pNumber As String, pDate As String, pCount As String)
'************************************************************************
'*  関数名　　: Private Function BuftoWork_Kenbaiki()
'*  機能概要　: 券売機のワークテーブル作成
'*  引数　　　: pKoushinDataTbl　　  CSVﾃﾞｰﾀ格納配列
'*  戻り値　　: true 成功  false 異常
'*  更新履歴　: Rev 11.7.19 新規作成 by oisi
'*            : Rev 12.10.11 券売機消費税取込み対応 by 土井
'************************************************************************
Dim i As Integer
Dim j As Integer
Dim xSql As String
Dim xMenuName As String
Dim xZeiKbn As Currency

    BuftoWork_Kenbaiki = False
    
    agintTenpoError = 0
    agintCsvDbError = 0     '2003/02/14 ADD
    
    On Error GoTo ErrorHandler
    
    '配置ﾊﾟｽﾁｪｯｸ
    If pKigyoCd <> pKigyo Or pTenpoCd <> pTenpo Then
        agintTenpoError = 1
    Else
        If pIdx = 12 Then
            For j = 0 To UBound(pKoushinDataTbl, 2)
                If pKoushinDataTbl(0, j) = 2 Then
                    If Not (pKoushinDataTbl(2, j) = "00:00" And pKoushinDataTbl(3, j) = "00:00") Then
                        xSql = "INSERT INTO WA_券売機時間別集計F ("
                        xSql = xSql & " 企業CD,店舗CD,号機番号,売上日,清算回数"
                        xSql = xSql & ",ﾃﾞｰﾀ区分,集計時間帯,開始時間,終了時間,販売枚数,販売金額,払戻枚数,払戻金額,売上枚数,売上金額,来店客数,取引件数,取消金額"
                        xSql = xSql & ",現金内訳販売枚数,現金内訳販売金額,現金内訳払戻枚数,現金内訳払戻金額,現金内訳売上枚数,現金内訳売上金額"
                        xSql = xSql & ",支払方法1A販売枚数,支払方法1A販売金額,支払方法1A払戻枚数,支払方法1A払戻金額,支払方法1A売上枚数,支払方法1A売上金額"
                        xSql = xSql & ",支払方法1B販売枚数,支払方法1B販売金額,支払方法1B払戻枚数,支払方法1B払戻金額,支払方法1B売上枚数,支払方法1B売上金額"
                        xSql = xSql & ",支払方法1C販売枚数,支払方法1C販売金額,支払方法1C払戻枚数,支払方法1C払戻金額,支払方法1C売上枚数,支払方法1C売上金額"
                        xSql = xSql & ",支払方法2A販売枚数,支払方法2A販売金額,支払方法2A払戻枚数,支払方法2A払戻金額,支払方法2A売上枚数,支払方法2A売上金額"
                        xSql = xSql & ",支払方法2B販売枚数,支払方法2B販売金額,支払方法2B払戻枚数,支払方法2B払戻金額,支払方法2B売上枚数,支払方法2B売上金額"
                        xSql = xSql & ",支払方法2C販売枚数,支払方法2C販売金額,支払方法2C払戻枚数,支払方法2C払戻金額,支払方法2C売上枚数,支払方法2C売上金額"
                        xSql = xSql & ",支払方法3A販売枚数,支払方法3A販売金額,支払方法3A払戻枚数,支払方法3A払戻金額,支払方法3A売上枚数,支払方法3A売上金額"
                        xSql = xSql & ",支払方法3B販売枚数,支払方法3B販売金額,支払方法3B払戻枚数,支払方法3B払戻金額,支払方法3B売上枚数,支払方法3B売上金額"
                        xSql = xSql & ",支払方法3C販売枚数,支払方法3C販売金額,支払方法3C払戻枚数,支払方法3C払戻金額,支払方法3C売上枚数,支払方法3C売上金額"
                        xSql = xSql & ",ﾕｰｻﾞID,更新日付"
                        xSql = xSql & ") VALUES ("
                        xSql = xSql & " " & pKigyoCd & "," & pTenpoCd & "," & pNumber & ",'" & pDate & "'," & pCount
                        For i = 0 To 72
                            Select Case i
                            Case 1
                                '集計時間帯
                                xSql = xSql & "," & Left(Right("0" & pKoushinDataTbl(2, j), 5), 2)
                            Case 2, 3
                                '文字列型
                                xSql = xSql & ",'" & pKoushinDataTbl(i, j) & "'"
                            Case 10
                                'Revision 13.6.7　「来店客数と取引件数が共に0の場合、販売枚数を来店客数とする」をコメント
                                '（Ｊ型の券売機用ロジックの為）
'''                                '来店客数と取引件数が共に0の場合、販売枚数を来店客数とする
'''                                If pKoushinDataTbl(i, j) = "0" And pKoushinDataTbl(i + 1, j) = "0" Then
'''                                    xSql = xSql & ",'" & pKoushinDataTbl(4, j) & "'"
'''                                Else
                                    xSql = xSql & ",'" & pKoushinDataTbl(i, j) & "'"
'''                                End If
                            Case Else
                                xSql = xSql & "," & pKoushinDataTbl(i, j)
                            End Select
                        Next
                        xSql = xSql & ",'GAP070','" & cSetTime & "')"
                        
                        adoConn.Execute xSql
                    End If
                End If
            Next
        ElseIf pIdx = 13 Then
            '税率
            apZeiritsu = afGetZei(pDate)
            '券売機設定
            Select Case apCfg(0, 0)
            Case "0"
                xZeiKbn = 0.5
            Case "1"
                xZeiKbn = 0
            Case "2"
                xZeiKbn = 0.9999
            End Select
            
            For j = 0 To UBound(pKoushinDataTbl, 2)
                '▼ Rev 12.10.11 edit
                'If pKoushinDataTbl(0, j) = 2 Then
                If CStr(pKoushinDataTbl(0, j)) = "2" Then
                '▲ Rev 12.10.11 edit
                   'メニュー名25文字以上切捨て
                    xMenuName = pKoushinDataTbl(2, j)
                    If Len(pKoushinDataTbl(2, j)) > 25 Then
                        xMenuName = Left(xMenuName, 25)
                    End If
                    
                    xSql = "INSERT INTO WA_券売機ﾒﾆｭｰF ("
                    xSql = xSql & " 企業CD,店舗CD,号機番号,売上日,清算回数"
                    xSql = xSql & ",ﾃﾞｰﾀ区分,ﾒﾆｭｰ番号,ﾒﾆｭｰ名称,ﾒﾆｭｰｸﾞﾙｰﾌﾟ番号,ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称"
                    xSql = xSql & ",販売枚数,販売金額,払戻枚数,払戻金額,売上枚数,売上金額,客数ｶｳﾝﾄﾌﾗｸﾞ,ｾｯﾄ券枚数"
                    xSql = xSql & ",現金内訳販売枚数,現金内訳販売金額,現金内訳払戻枚数,現金内訳払戻金額,現金内訳売上枚数,現金内訳売上金額"
                    xSql = xSql & ",支払方法1A販売枚数,支払方法1A販売金額,支払方法1A払戻枚数,支払方法1A払戻金額,支払方法1A売上枚数,支払方法1A売上金額"
                    xSql = xSql & ",支払方法1B販売枚数,支払方法1B販売金額,支払方法1B払戻枚数,支払方法1B払戻金額,支払方法1B売上枚数,支払方法1B売上金額"
                    xSql = xSql & ",支払方法1C販売枚数,支払方法1C販売金額,支払方法1C払戻枚数,支払方法1C払戻金額,支払方法1C売上枚数,支払方法1C売上金額"
                    xSql = xSql & ",支払方法2A販売枚数,支払方法2A販売金額,支払方法2A払戻枚数,支払方法2A払戻金額,支払方法2A売上枚数,支払方法2A売上金額"
                    xSql = xSql & ",支払方法2B販売枚数,支払方法2B販売金額,支払方法2B払戻枚数,支払方法2B払戻金額,支払方法2B売上枚数,支払方法2B売上金額"
                    xSql = xSql & ",支払方法2C販売枚数,支払方法2C販売金額,支払方法2C払戻枚数,支払方法2C払戻金額,支払方法2C売上枚数,支払方法2C売上金額"
                    xSql = xSql & ",支払方法3A販売枚数,支払方法3A販売金額,支払方法3A払戻枚数,支払方法3A払戻金額,支払方法3A売上枚数,支払方法3A売上金額"
                    xSql = xSql & ",支払方法3B販売枚数,支払方法3B販売金額,支払方法3B払戻枚数,支払方法3B払戻金額,支払方法3B売上枚数,支払方法3B売上金額"
                    xSql = xSql & ",支払方法3C販売枚数,支払方法3C販売金額,支払方法3C払戻枚数,支払方法3C払戻金額,支払方法3C売上枚数,支払方法3C売上金額"
                    xSql = xSql & ",税抜金額,内税金額"
                    xSql = xSql & ",ﾕｰｻﾞID,更新日付"
                    xSql = xSql & ") VALUES ("
                    xSql = xSql & " " & pKigyoCd & "," & pTenpoCd & "," & pNumber & ",'" & pDate & "'," & pCount
                    For i = 0 To 72
                        Select Case i
                        Case 2
                            xSql = xSql & ",'" & xMenuName & "'"
                        Case 4
                            xSql = xSql & ",'" & pKoushinDataTbl(i, j) & "'"
                        Case Else
                            xSql = xSql & "," & pKoushinDataTbl(i, j)
                        End Select
                    Next
                    '税計算
                    If pKoushinDataTbl(9, j) = "0" Then
                        xSql = xSql & ",0,0"
                    Else
                        xSql = xSql & "," & pKoushinDataTbl(10, j) & " - ROUND(" & pKoushinDataTbl(10, j) / pKoushinDataTbl(9, j) * apZeiritsu / (100 + apZeiritsu) + xZeiKbn & ",0,1) * " & pKoushinDataTbl(9, j)
                        xSql = xSql & ",ROUND(" & pKoushinDataTbl(10, j) / pKoushinDataTbl(9, j) * apZeiritsu / (100 + apZeiritsu) + xZeiKbn & ",0,1) * " & pKoushinDataTbl(9, j)
                    End If
                    xSql = xSql & ",'GAP070','" & cSetTime & "')"
                    
                    adoConn.Execute xSql
                End If
                
                '▼Rev 12.10.11 add GG行を考慮
                If CStr(pKoushinDataTbl(0, j)) = "GG" Then
                    xSql = "INSERT INTO WA_券売機ﾒﾆｭｰF ("
                    xSql = xSql & " 企業CD,店舗CD,号機番号,売上日,清算回数"
                    xSql = xSql & ",ﾃﾞｰﾀ区分,ﾒﾆｭｰ番号,ﾒﾆｭｰ名称,ﾒﾆｭｰｸﾞﾙｰﾌﾟ番号,ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称"
                    xSql = xSql & ",販売枚数,販売金額,払戻枚数,払戻金額,売上枚数,売上金額,客数ｶｳﾝﾄﾌﾗｸﾞ,ｾｯﾄ券枚数"
                    xSql = xSql & ",現金内訳販売枚数,現金内訳販売金額,現金内訳払戻枚数,現金内訳払戻金額,現金内訳売上枚数,現金内訳売上金額"
                    xSql = xSql & ",支払方法1A販売枚数,支払方法1A販売金額,支払方法1A払戻枚数,支払方法1A払戻金額,支払方法1A売上枚数,支払方法1A売上金額"
                    xSql = xSql & ",支払方法1B販売枚数,支払方法1B販売金額,支払方法1B払戻枚数,支払方法1B払戻金額,支払方法1B売上枚数,支払方法1B売上金額"
                    xSql = xSql & ",支払方法1C販売枚数,支払方法1C販売金額,支払方法1C払戻枚数,支払方法1C払戻金額,支払方法1C売上枚数,支払方法1C売上金額"
                    xSql = xSql & ",支払方法2A販売枚数,支払方法2A販売金額,支払方法2A払戻枚数,支払方法2A払戻金額,支払方法2A売上枚数,支払方法2A売上金額"
                    xSql = xSql & ",支払方法2B販売枚数,支払方法2B販売金額,支払方法2B払戻枚数,支払方法2B払戻金額,支払方法2B売上枚数,支払方法2B売上金額"
                    xSql = xSql & ",支払方法2C販売枚数,支払方法2C販売金額,支払方法2C払戻枚数,支払方法2C払戻金額,支払方法2C売上枚数,支払方法2C売上金額"
                    xSql = xSql & ",支払方法3A販売枚数,支払方法3A販売金額,支払方法3A払戻枚数,支払方法3A払戻金額,支払方法3A売上枚数,支払方法3A売上金額"
                    xSql = xSql & ",支払方法3B販売枚数,支払方法3B販売金額,支払方法3B払戻枚数,支払方法3B払戻金額,支払方法3B売上枚数,支払方法3B売上金額"
                    xSql = xSql & ",支払方法3C販売枚数,支払方法3C販売金額,支払方法3C払戻枚数,支払方法3C払戻金額,支払方法3C売上枚数,支払方法3C売上金額"
                    xSql = xSql & ",税抜金額,内税金額"
                    xSql = xSql & ",ﾕｰｻﾞID,更新日付"
                    xSql = xSql & ") VALUES ("
                    xSql = xSql & " " & pKigyoCd & "," & pTenpoCd & "," & pNumber & ",'" & pDate & "'," & pCount
                    xSql = xSql & ", 9, 0, '', 0, ''"
                    xSql = xSql & ", 0, 0, 0, 0, 0, " & pKoushinDataTbl(1, j) & ", 0, 0"
                    xSql = xSql & ", 0, 0, 0, 0, 0, 0"
                    xSql = xSql & ", 0, 0, 0, 0, 0, 0"
                    xSql = xSql & ", 0, 0, 0, 0, 0, 0"
                    xSql = xSql & ", 0, 0, 0, 0, 0, 0"
                    xSql = xSql & ", 0, 0, 0, 0, 0, 0"
                    xSql = xSql & ", 0, 0, 0, 0, 0, 0"
                    xSql = xSql & ", 0, 0, 0, 0, 0, 0"
                    xSql = xSql & ", 0, 0, 0, 0, 0, 0"
                    xSql = xSql & ", 0, 0, 0, 0, 0, 0"
                    xSql = xSql & ", 0, 0, 0, 0, 0, 0"
                    xSql = xSql & ", " & pKoushinDataTbl(2, j) & ", " & pKoushinDataTbl(3, j)
                    xSql = xSql & ",'GAP070','" & cSetTime & "')"
                    
                    adoConn.Execute xSql
                End If
                '▲Rev 12.10.11 add GG行を考慮
                
            Next
        End If
    End If

    BuftoWork_Kenbaiki = True
    Exit Function
'*------------------*
'*   異常終了処理   *
'*------------------*
ErrorHandler:
    If dbErrDescription = "" Then
        dbErrDescription = Replace(Err.Description, "'", "")
    End If
    aglngErrorNumber = Err.Number
    Call csPutLog("BuftoWork_Kenbaiki", Err.Description, "Err_gap070")
    
    On Error GoTo 0

End Function

Private Function WorktoBuf_Kenbaiki(pIdx As Integer, pKigyo As String, pTenpo As String, pDate As String)
'************************************************************************
'*  関数名　　: Private Function WorktoBuf_Kenbaiki()
'*  機能概要　: 券売機のワークテーブルを集計した配列を作成する
'*  引数　　　: pKoushinDataTbl　　  集計ﾃﾞｰﾀ格納配列
'*  戻り値　　: true 成功  false 異常
'*  更新履歴　: Rev 11.7.19 新規作成 by oisi
'*            : Rev 12.10.11 券売機消費税取込み対応 by 土井
'************************************************************************
Dim xSql As String
Dim xWeekDay As Integer
Dim xNendo As Integer
Dim xWeekCd As Currency
Dim xHoliday As Integer
Dim xFile As String
Dim xProcId As String

    WorktoBuf_Kenbaiki = False
    
    On Error GoTo ErrorHandler
    
    xProcId = "AAV020"
    
    Select Case pIdx
    Case 12
        '曜日
        xWeekDay = Weekday(pDate)
        '企業データ
        Call GetDateData(pDate, xNendo, xWeekCd, xHoliday, pKigyo, xFile)
        
        xSql = "SELECT"
        xSql = xSql & " 時間別.企業CD,時間別.店舗CD,時間別.売上日"
        xSql = xSql & "," & xNendo & "," & xWeekCd & "," & xWeekDay & "," & xHoliday
        xSql = xSql & ",0"
        '▼ Rev 12.10.11 edit
        'xSql = xSql & ",ﾒﾆｭｰ.税抜金額"
        xSql = xSql & ",IsNull(消費税.税抜金額, ﾒﾆｭｰ.税抜金額)"
        '▲ Rev 12.10.11 edit
        xSql = xSql & ",0,0,0,0,0,0,0"
        '▼ Rev 12.10.11 edit
        'xSql = xSql & ",ﾒﾆｭｰ.税抜金額"
        xSql = xSql & ",IsNull(消費税.税抜金額, ﾒﾆｭｰ.税抜金額)"
        '▲ Rev 12.10.11 edit
        xSql = xSql & ",0"
        xSql = xSql & ",時間別.売上金額"
        xSql = xSql & ",0"
        '▼ Rev 12.10.11 edit
        'xSql = xSql & ",ﾒﾆｭｰ.内税金額"
        'xSql = xSql & ",ﾒﾆｭｰ.内税金額"
        xSql = xSql & ",IsNull(消費税.内税金額, ﾒﾆｭｰ.内税金額)"
        xSql = xSql & ",IsNull(消費税.内税金額, ﾒﾆｭｰ.内税金額)"
        '▲ Rev 12.10.11 edit
        xSql = xSql & ",時間別.組数"
        xSql = xSql & ",時間別.客数"
        xSql = xSql & ",時間別.現金内訳売上枚数"
        xSql = xSql & ",時間別.現金内訳売上金額"
        xSql = xSql & ",0,0,0,0,0,0,0,0,0,0,0,0"
        xSql = xSql & ",時間別.払戻枚数"
        xSql = xSql & ",時間別.払戻金額"
        xSql = xSql & ",0,0,0,0,0,0,0,0,0,0,0,0,0,0,0,0,0,0,0,0,0,0,0,0,0,0,0"
        xSql = xSql & ",'" & xProcId & "','" & xStartTime & "'"
        xSql = xSql & " FROM"
        xSql = xSql & " (SELECT"
        xSql = xSql & " 企業CD,店舗CD,売上日"
        xSql = xSql & ",SUM(売上金額) 売上金額"
        xSql = xSql & ",SUM(来店客数) 組数"
        xSql = xSql & ",SUM(来店客数) 客数"
        xSql = xSql & ",SUM(現金内訳売上枚数) 現金内訳売上枚数"
        xSql = xSql & ",SUM(現金内訳売上金額) 現金内訳売上金額"
        xSql = xSql & ",SUM(払戻枚数) 払戻枚数"
        xSql = xSql & ",SUM(払戻金額) 払戻金額"
        xSql = xSql & " FROM WA_券売機時間別集計F"
        xSql = xSql & " WHERE 企業CD = " & pKigyo
        xSql = xSql & " AND 店舗CD = " & pTenpo
        xSql = xSql & " AND 売上日 = '" & pDate & "'"
        xSql = xSql & " GROUP BY"
        xSql = xSql & " 企業CD,店舗CD,売上日"
        xSql = xSql & " ) 時間別"
        xSql = xSql & " INNER JOIN"
        xSql = xSql & " (SELECT"
        xSql = xSql & " 企業CD,店舗CD,売上日"
        xSql = xSql & ",SUM(税抜金額) 税抜金額"
        xSql = xSql & ",SUM(内税金額) 内税金額"
        xSql = xSql & " FROM WA_券売機ﾒﾆｭｰF"
        xSql = xSql & " WHERE 企業CD = " & pKigyo
        xSql = xSql & " AND 店舗CD = " & pTenpo
        xSql = xSql & " AND 売上日 = '" & pDate & "'"
        '▼ Rev 12.10.11 add　ﾒﾆｭｰ分のみ
        xSql = xSql & " AND ﾃﾞｰﾀ区分 = 2"
        '▲ Rev 12.10.11 add
        xSql = xSql & " GROUP BY"
        xSql = xSql & " 企業CD,店舗CD,売上日"
        xSql = xSql & " ) ﾒﾆｭｰ"
        xSql = xSql & " ON 時間別.企業CD = ﾒﾆｭｰ.企業CD"
        xSql = xSql & " AND 時間別.店舗CD = ﾒﾆｭｰ.店舗CD"
        xSql = xSql & " AND 時間別.売上日 = ﾒﾆｭｰ.売上日"
        '▼ Rev 12.10.11 add　消費税取得
        xSql = xSql & " LEFT JOIN"
        xSql = xSql & " (SELECT"
        xSql = xSql & " 企業CD,店舗CD,売上日"
        xSql = xSql & ",税抜金額"
        xSql = xSql & ",内税金額"
        xSql = xSql & " FROM WA_券売機ﾒﾆｭｰF"
        xSql = xSql & " WHERE 企業CD = " & pKigyo
        xSql = xSql & " AND 店舗CD = " & pTenpo
        xSql = xSql & " AND 売上日 = '" & pDate & "'"
        xSql = xSql & " AND ﾃﾞｰﾀ区分 = 9"
        xSql = xSql & " ) 消費税"
        xSql = xSql & " ON 時間別.企業CD = 消費税.企業CD"
        xSql = xSql & " AND 時間別.店舗CD = 消費税.店舗CD"
        xSql = xSql & " AND 時間別.売上日 = 消費税.売上日"
        '▲ Rev 12.10.11 add
    Case 13
        xSql = "SELECT"
        xSql = xSql & " WA_券売機ﾒﾆｭｰF.企業CD,WA_券売機ﾒﾆｭｰF.店舗CD,WA_券売機ﾒﾆｭｰF.売上日"
        Select Case apCfg(1, 0)
        Case "0"
            xSql = xSql & ",WA_券売機ﾒﾆｭｰF.ﾒﾆｭｰｸﾞﾙｰﾌﾟ番号 AS ﾒﾆｭｰｸﾞﾙｰﾌﾟ番号"
            xSql = xSql & ",0 AS ﾒﾆｭｰ部門番号"
            xSql = xSql & ",WA_券売機ﾒﾆｭｰF.ﾒﾆｭｰ番号"
            xSql = xSql & ",M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称 AS ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称"
            xSql = xSql & ",'' AS ﾒﾆｭｰ部門名称"
        Case "1"
            xSql = xSql & ",ISNULL(店舗ﾒﾆｭｰ部門ｸﾞﾙｰﾌﾟ.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,ISNULL(ﾒﾆｭｰ部門ｸﾞﾙｰﾌﾟ.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,0)) AS ﾒﾆｭｰｸﾞﾙｰﾌﾟ番号"
            xSql = xSql & ",ISNULL(M_店舗ﾒﾆｭｰ部門.ﾒﾆｭｰ部門CD,ISNULL(M_ﾒﾆｭｰ部門.ﾒﾆｭｰ部門CD,0)) AS ﾒﾆｭｰ部門番号"
            xSql = xSql & ",WA_券売機ﾒﾆｭｰF.ﾒﾆｭｰ番号"
            xSql = xSql & ",ISNULL(店舗ﾒﾆｭｰ部門ｸﾞﾙｰﾌﾟ.ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称,ISNULL(ﾒﾆｭｰ部門ｸﾞﾙｰﾌﾟ.ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称,'')) AS ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称"
            xSql = xSql & ",ISNULL(M_店舗ﾒﾆｭｰ部門.ﾒﾆｭｰ部門名称,ISNULL(M_ﾒﾆｭｰ部門.ﾒﾆｭｰ部門名称,'')) AS ﾒﾆｭｰ部門名称"
        Case "2"
            xSql = xSql & ",WA_券売機ﾒﾆｭｰF.ﾒﾆｭｰｸﾞﾙｰﾌﾟ番号 AS ﾒﾆｭｰｸﾞﾙｰﾌﾟ番号"
            xSql = xSql & ",ISNULL(M_店舗ﾒﾆｭｰ部門.ﾒﾆｭｰ部門CD,ISNULL(M_ﾒﾆｭｰ部門.ﾒﾆｭｰ部門CD,0)) AS ﾒﾆｭｰ部門番号"
            xSql = xSql & ",WA_券売機ﾒﾆｭｰF.ﾒﾆｭｰ番号"
            xSql = xSql & ",M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称 AS ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称"
            xSql = xSql & ",ISNULL(M_店舗ﾒﾆｭｰ部門.ﾒﾆｭｰ部門名称,ISNULL(M_ﾒﾆｭｰ部門.ﾒﾆｭｰ部門名称,'')) AS ﾒﾆｭｰ部門名称"
        End Select
        xSql = xSql & ",ﾒﾆｭｰ名称,SUM(売上枚数),0,0,SUM(売上金額),0,'" & xProcId & "','" & xStartTime & "'"
        xSql = xSql & " FROM WA_券売機ﾒﾆｭｰF"
        xSql = xSql & " LEFT JOIN M_店舗"
        xSql = xSql & "  ON WA_券売機ﾒﾆｭｰF.企業CD = M_店舗.企業CD"
        xSql = xSql & " AND WA_券売機ﾒﾆｭｰF.店舗CD = M_店舗.店舗CD"
        xSql = xSql & " LEFT JOIN M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ"
        xSql = xSql & "  ON M_店舗.企業CD = M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.企業CD"
        xSql = xSql & " AND M_店舗.業態CD = M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.業態CD"
        xSql = xSql & " AND WA_券売機ﾒﾆｭｰF.ﾒﾆｭｰｸﾞﾙｰﾌﾟ番号 = M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
        xSql = xSql & " LEFT JOIN M_店舗ﾒﾆｭｰ部門"
        xSql = xSql & "  ON M_店舗.企業CD = M_店舗ﾒﾆｭｰ部門.企業CD"
        xSql = xSql & " AND M_店舗.店舗CD = M_店舗ﾒﾆｭｰ部門.店舗CD"
        xSql = xSql & " AND WA_券売機ﾒﾆｭｰF.ﾒﾆｭｰｸﾞﾙｰﾌﾟ番号 = M_店舗ﾒﾆｭｰ部門.ﾒﾆｭｰ部門CD"
        xSql = xSql & " LEFT JOIN M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ 店舗ﾒﾆｭｰ部門ｸﾞﾙｰﾌﾟ"
        xSql = xSql & "  ON M_店舗ﾒﾆｭｰ部門.企業CD = 店舗ﾒﾆｭｰ部門ｸﾞﾙｰﾌﾟ.企業CD"
        xSql = xSql & " AND M_店舗ﾒﾆｭｰ部門.店舗CD = 店舗ﾒﾆｭｰ部門ｸﾞﾙｰﾌﾟ.業態CD"
        xSql = xSql & " AND M_店舗ﾒﾆｭｰ部門.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD = 店舗ﾒﾆｭｰ部門ｸﾞﾙｰﾌﾟ.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
        xSql = xSql & " LEFT JOIN M_ﾒﾆｭｰ部門"
        xSql = xSql & "  ON M_店舗.企業CD = M_ﾒﾆｭｰ部門.企業CD"
        xSql = xSql & " AND M_店舗.業態CD = M_ﾒﾆｭｰ部門.業態CD"
        xSql = xSql & " AND WA_券売機ﾒﾆｭｰF.ﾒﾆｭｰｸﾞﾙｰﾌﾟ番号 = M_ﾒﾆｭｰ部門.ﾒﾆｭｰ部門CD"
        xSql = xSql & " LEFT JOIN M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ ﾒﾆｭｰ部門ｸﾞﾙｰﾌﾟ"
        xSql = xSql & "  ON M_ﾒﾆｭｰ部門.企業CD = ﾒﾆｭｰ部門ｸﾞﾙｰﾌﾟ.企業CD"
        xSql = xSql & " AND M_ﾒﾆｭｰ部門.業態CD = ﾒﾆｭｰ部門ｸﾞﾙｰﾌﾟ.業態CD"
        xSql = xSql & " AND M_ﾒﾆｭｰ部門.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD = ﾒﾆｭｰ部門ｸﾞﾙｰﾌﾟ.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
        
        xSql = xSql & " WHERE WA_券売機ﾒﾆｭｰF.企業CD = " & pKigyo
        xSql = xSql & " AND WA_券売機ﾒﾆｭｰF.店舗CD = " & pTenpo
        xSql = xSql & " AND WA_券売機ﾒﾆｭｰF.売上日 = '" & pDate & "'"
        '▼ Rev 12.10.11 add　ﾒﾆｭｰ分のみ
        xSql = xSql & " AND WA_券売機ﾒﾆｭｰF.ﾃﾞｰﾀ区分 = 2"
        '▲ Rev 12.10.11 add
        xSql = xSql & " GROUP BY"
        xSql = xSql & " WA_券売機ﾒﾆｭｰF.企業CD"
        xSql = xSql & ",WA_券売機ﾒﾆｭｰF.店舗CD"
        xSql = xSql & ",WA_券売機ﾒﾆｭｰF.売上日"
        xSql = xSql & ",WA_券売機ﾒﾆｭｰF.ﾒﾆｭｰ番号"
        xSql = xSql & ",WA_券売機ﾒﾆｭｰF.ﾒﾆｭｰ名称"
        xSql = xSql & ",WA_券売機ﾒﾆｭｰF.ﾒﾆｭｰｸﾞﾙｰﾌﾟ番号"
        xSql = xSql & ",WA_券売機ﾒﾆｭｰF.ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称"
        xSql = xSql & ",M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
        xSql = xSql & ",M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称"
        xSql = xSql & ",M_店舗ﾒﾆｭｰ部門.ﾒﾆｭｰ部門CD"
        xSql = xSql & ",M_店舗ﾒﾆｭｰ部門.ﾒﾆｭｰ部門名称"
        xSql = xSql & ",店舗ﾒﾆｭｰ部門ｸﾞﾙｰﾌﾟ.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
        xSql = xSql & ",店舗ﾒﾆｭｰ部門ｸﾞﾙｰﾌﾟ.ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称"
        xSql = xSql & ",M_ﾒﾆｭｰ部門.ﾒﾆｭｰ部門CD"
        xSql = xSql & ",M_ﾒﾆｭｰ部門.ﾒﾆｭｰ部門名称"
        xSql = xSql & ",ﾒﾆｭｰ部門ｸﾞﾙｰﾌﾟ.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
        xSql = xSql & ",ﾒﾆｭｰ部門ｸﾞﾙｰﾌﾟ.ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称"
    Case 14
        xSql = "SELECT"
        xSql = xSql & " 企業CD,店舗CD,売上日"
        xSql = xSql & ",集計時間帯,'00'"
        xSql = xSql & ",SUM(来店客数),SUM(来店客数),SUM(売上金額)"
        xSql = xSql & ",SUM(来店客数),SUM(来店客数),SUM(売上金額)"
        xSql = xSql & ",'" & xProcId & "','" & xStartTime & "'"
        xSql = xSql & " FROM WA_券売機時間別集計F"
        xSql = xSql & " WHERE 企業CD = " & pKigyo
        xSql = xSql & " AND 店舗CD = " & pTenpo
        xSql = xSql & " AND 売上日 = '" & pDate & "'"
        xSql = xSql & " GROUP BY"
        xSql = xSql & " 企業CD,店舗CD,売上日,集計時間帯"
    Case 15
        xSql = "SELECT"
        xSql = xSql & " 企業CD,店舗CD,売上日"
        xSql = xSql & ",SUM(現金内訳売上枚数),SUM(現金内訳売上金額)"
        xSql = xSql & ",SUM(支払方法1A売上枚数)+SUM(支払方法1B売上枚数)+SUM(支払方法1C売上枚数)"
        xSql = xSql & ",SUM(支払方法1A売上金額)+SUM(支払方法1B売上金額)+SUM(支払方法1C売上金額)"
        xSql = xSql & ",SUM(支払方法2A売上枚数)+SUM(支払方法2B売上枚数)+SUM(支払方法2C売上枚数)"
        xSql = xSql & ",SUM(支払方法2A売上金額)+SUM(支払方法2B売上金額)+SUM(支払方法2C売上金額)"
        xSql = xSql & ",SUM(支払方法3A売上枚数)+SUM(支払方法3B売上枚数)+SUM(支払方法3C売上枚数)"
        xSql = xSql & ",SUM(支払方法3A売上金額)+SUM(支払方法3B売上金額)+SUM(支払方法3C売上金額)"
        xSql = xSql & ",0,0,0,0,0,0,0,0,0,0,0,0,0,0,0,0,0,0"
        xSql = xSql & ",'" & xProcId & "','" & xStartTime & "'"
        xSql = xSql & " FROM WA_券売機時間別集計F"
        xSql = xSql & " WHERE 企業CD = " & pKigyo
        xSql = xSql & " AND 店舗CD = " & pTenpo
        xSql = xSql & " AND 売上日 = '" & pDate & "'"
        xSql = xSql & " GROUP BY"
        xSql = xSql & " 企業CD,店舗CD,売上日"
    End Select
    
    Select Case cDaoSel2Mem(xSql, pKoushinDataTbl)
    Case SQL_NG
    'エラー
        Call csPutLog("WorktoBuf_Kenbaiki", dbErrDescription & " 【SQL】" & xSql, "Err_gap070")
        Exit Function
    Case SQL_DATA_NONE
        Exit Function
    Case SQL_SUCCESS
    End Select
    
    WorktoBuf_Kenbaiki = True
    Exit Function
'*------------------*
'*   異常終了処理   *
'*------------------*
ErrorHandler:
    If dbErrDescription = "" Then
        dbErrDescription = Replace(Err.Description, "'", "")
    End If
    aglngErrorNumber = Err.Number
    Call csPutLog("WorktoBuf_Kenbaiki", Err.Description, "Err_gap070")
    
    On Error GoTo 0

End Function

Private Function afSetSyuTaikin(pKoushinDataTbl() As String, j As Integer, xUpdFlg As Integer, _
    apstrSyukinTime As String, apstrTaikinTime As String)
'************************************************************************
'*  関数名　　: Public Sub afSetSyuTaikin()
'*  版数　　　: 001
'*  機能概要　: 出勤時間・退勤時間を自動セット（出勤管理対応）
'*  引数　　　: pKoushinDataTbl　　  CSVﾃﾞｰﾀ格納配列
'*      　　　: j                    CSVｲﾝﾃﾞｯｸｽ
'*      　　　: xMaxFld              フィールド数
'*      　　　: apstrSyukinTime(out) 出勤時間
'*      　　　: apstrTaikinTime(out) 退勤時間
'*  戻り値　　: true 成功  false 異常
'*  備考　　　:
'*  更新履歴　: 2009/01/13 Rev 9.1.13 新規作成  by 大庭
'************************************************************************
Dim xShift() As String
Dim xShiftFlg As Boolean
Dim xRestIdx As Integer
Dim xSql As String
Dim i As Integer

    afSetSyuTaikin = False

    '退勤時間設定区分参照
    If apintTaikinkbn = 2 Then  'シフト参照
    
        xSql = " SELECT 出勤時間,退勤時間 "
        xSql = xSql & ",CASE WHEN 出勤時間<'" & CngTime & "' THEN 1 ELSE 0 END as 日付またぎﾌﾗｸﾞ"
        xSql = xSql & " FROM E_人員配置F WHERE 企業CD=" & pKoushinDataTbl(0, j) & " AND 社員CD=" & pKoushinDataTbl(1, j) & " AND 年月日='" & pKoushinDataTbl(2, j) & "'"
        xSql = xSql & " ORDER BY 3,出勤時間"
        Select Case cDaoSel2Mem(xSql, xShift)
        Case SQL_NG
        'エラー
            Call csPutLog("BuftoDB", dbErrDescription & " 【SQL】" & dbSQL, "Err_gap070")
            Exit Function
        Case SQL_DATA_NONE
            apstrSyukinTime = ""
            apstrTaikinTime = ""
        Case SQL_SUCCESS
            xShiftFlg = True
            For i = 0 To 5
                If pKoushinDataTbl(16 + i, j) <> "" Then xShiftFlg = False
            Next
            apstrSyukinTime = xShift(0, 0)
            xRestIdx = 16
            For i = 0 To UBound(xShift, 2)
                If i > 2 Then
                    xUpdFlg = 0
                    Exit For
                End If
                If i = 0 Then
                    apstrTaikinTime = xShift(1, i)
                Else
                    If apstrTaikinTime <> xShift(0, i) And xShiftFlg Then
                        pKoushinDataTbl(xRestIdx, j) = apstrTaikinTime
                        pKoushinDataTbl(xRestIdx + 1, j) = xShift(0, i)
                        xRestIdx = xRestIdx + 2
                    End If
                    apstrTaikinTime = xShift(1, i)
                End If
            Next
        End Select
        
    Else  '社員ﾏｽﾀ参照
        apstrSyukinTime = aparyTanka(PUB_SYA_KINMUSTA)
        apstrTaikinTime = aparyTanka(PUB_SYA_KINMUEND)
    End If
    
    afSetSyuTaikin = True
    Exit Function
'*------------------*
'*   異常終了処理   *
'*------------------*
ErrorHandler:
    If dbErrDescription = "" Then
        dbErrDescription = Replace(Err.Description, "'", "")
    End If
    aglngErrorNumber = Err.Number
    Call csPutLog("afSetSyuTaikin", Err.Description, "Err_gap070")
    
    On Error GoTo 0

End Function

Private Function afGetZikan(aparyWorkTimeX() As Currency, aparyRestTimeX() As Currency, aparyTimeX() As String _
, apstrKihonKaisi As String, apstrKihonSyuryo As String, apstrSyukinTimeX As String, aparyUpX() As Variant _
, apcurHayade As Currency, apcurSinyaT As Currency, apcurZan() As Currency, apcurZangyo As Currency, apcurSinyaZangyo As Currency)
'************************************************************************
'*  関数名　　: Public Sub afGetZikan()
'*  版数　　　: 001
'*  機能概要　: 時間取得(勤務時間、休憩時間、実労働時間、早出時間、深夜時間、残業時間)
'*  引数　　　: aparyWorkTimeX() ：勤務時間(単価1～4)
'*      　　　: aparyRestTimeX() ：休憩時間(単価1～4)
'*      　　　: aparyTimeX()     ：勤務時間((0)単価1出勤時間,(1)単価1退勤時間,(2)単価2出勤時間,(3)単価2退勤時間
'*                                          (4)単価3出勤時間,(5)単価3退勤時間,(6)単価4出勤時間,(7)単価4退勤時間
'*      　　　: apstrKihonKaisi  ：基本開始時間
'*      　　　: apstrKihonSyuryo ：基本終了時間
'*      　　　: apstrSyukinTimeX ：出勤開始時間
'*            : aparyUpX(15)     :(1,4,7,10)単価1～4UP開始時間,(2,5,8,11)単価1～4UP設定,(3,6,9,12)単価1～4UP設定区分
'*            :                   ,(0)適用区分,(13)残業UP設定,(14)残業UP設定区分,(15)特殊日付From,(16)特殊日付To
'*  戻り値　　: apcurHayade      ：早出時間
'*      　　　: apcurSinyaT      ：深夜時間
'*      　　　: apcurZan()       ：残業時間(単価1～4)
'*      　　　: apcurZangyo      ：残業時間
'*      　　　: apcurSinyaZangyo ：深夜残業時間
'*  戻り値　　: true 成功  false 異常
'*  備考　　　:
'*  更新履歴　: 2010/01/07 Rev 10.1.5 元々のソースを関数化  by M.Iiduka
'************************************************************************
Dim i As Integer
Dim idx As Integer
Dim apAryTankaTime(3) As String
Dim xErrFlg As Boolean

    afGetZikan = False

    ReDim aparyWorkTime(TANKA_MAX + 3)
    xErrFlg = True
    '勤務時間
    For i = 1 To 4
        aparyWorkTime(i) = aparyWorkTimeX(i) - aparyRestTimeX(i)
        If aparyWorkTime(i) < 0 Then
            xErrFlg = False
        End If
    Next
    
    '休憩時間
    If Trim(aparyTimeX(2)) <> "" And Trim(aparyTimeX(3)) <> "" Then
        If aparyTimeX(2) <= aparyTimeX(3) Then
            aparyWorkTime(5) = ((CCur(CDate(CStr(Date) & " " & aparyTimeX(3)) - CDate(CStr(Date) & " " & aparyTimeX(2))) * 1440) \ 60) _
                            + ((CCur((CDate(CStr(Date) & " " & aparyTimeX(3)) - CDate(CStr(Date) & " " & aparyTimeX(2))) * 1440) Mod 60) / 60)
        Else        '日またぎ
            aparyWorkTime(5) = ((CCur(CDate(CStr(Date) & " " & aparyTimeX(3)) - CDate(CStr(DateAdd("d", -1, Date)) & " " & aparyTimeX(2))) * 1440) \ 60) _
                            + ((CCur((CDate(CStr(Date) & " " & aparyTimeX(3)) - CDate(CStr(DateAdd("d", -1, Date)) & " " & aparyTimeX(2))) * 1440) Mod 60) / 60)
        End If
        '切捨
        If aparyWorkTime(5) <> 0 Then
            aparyWorkTime(5) = fRoundDown(aparyWorkTime(5), 4)
        End If
    Else
        'Rev 10.12.27 ---S
        If (Trim(aparyTimeX(2)) <> "" And Trim(aparyTimeX(3)) = "") Or (Trim(aparyTimeX(2)) = "" And Trim(aparyTimeX(3)) <> "") Then
            xErrFlg = False
        End If
        'Rev 10.12.27 ---E
    End If
    If Trim(aparyTimeX(4)) <> "" And Trim(aparyTimeX(5)) <> "" Then
        If aparyTimeX(4) <= aparyTimeX(5) Then
            aparyWorkTime(6) = ((CCur(CDate(CStr(Date) & " " & aparyTimeX(5)) - CDate(CStr(Date) & " " & aparyTimeX(4))) * 1440) \ 60) _
                            + ((CCur((CDate(CStr(Date) & " " & aparyTimeX(5)) - CDate(CStr(Date) & " " & aparyTimeX(4))) * 1440) Mod 60) / 60)
        Else        '日またぎ
            aparyWorkTime(6) = ((CCur(CDate(CStr(Date) & " " & aparyTimeX(5)) - CDate(CStr(DateAdd("d", -1, Date)) & " " & aparyTimeX(4))) * 1440) \ 60) _
                            + ((CCur((CDate(CStr(Date) & " " & aparyTimeX(5)) - CDate(CStr(DateAdd("d", -1, Date)) & " " & aparyTimeX(4))) * 1440) Mod 60) / 60)
        End If
        '切捨
        If aparyWorkTime(6) <> 0 Then
            aparyWorkTime(6) = fRoundDown(aparyWorkTime(6), 4)
        End If
    Else
        'Rev 10.12.27 ---S
        If (Trim(aparyTimeX(4)) <> "" And Trim(aparyTimeX(5)) = "") Or (Trim(aparyTimeX(4)) = "" And Trim(aparyTimeX(5)) <> "") Then
            xErrFlg = False
        End If
        'Rev 10.12.27 ---E
    End If
    If Trim(aparyTimeX(6)) <> "" And Trim(aparyTimeX(7)) <> "" Then
        If aparyTimeX(6) <= aparyTimeX(7) Then
            aparyWorkTime(7) = ((CCur(CDate(CStr(Date) & " " & aparyTimeX(7)) - CDate(CStr(Date) & " " & aparyTimeX(6))) * 1440) \ 60) _
                            + ((CCur((CDate(CStr(Date) & " " & aparyTimeX(7)) - CDate(CStr(Date) & " " & aparyTimeX(6))) * 1440) Mod 60) / 60)
        Else        '日またぎ
            aparyWorkTime(7) = ((CCur(CDate(CStr(Date) & " " & aparyTimeX(7)) - CDate(CStr(DateAdd("d", -1, Date)) & " " & aparyTimeX(6))) * 1440) \ 60) _
                            + ((CCur((CDate(CStr(Date) & " " & aparyTimeX(7)) - CDate(CStr(DateAdd("d", -1, Date)) & " " & aparyTimeX(6))) * 1440) Mod 60) / 60)
        End If
        '切捨
        If aparyWorkTime(7) <> 0 Then
            aparyWorkTime(7) = fRoundDown(aparyWorkTime(7), 4)
        End If
    Else
        'Rev 10.12.27 ---S
        If (Trim(aparyTimeX(6)) <> "" And Trim(aparyTimeX(7)) = "") Or (Trim(aparyTimeX(6)) = "" And Trim(aparyTimeX(7)) <> "") Then
            xErrFlg = False
        End If
        'Rev 10.12.27 ---E
    End If
    
    If xErrFlg = False Then
        For i = 0 To 7
            aparyWorkTime(i) = 0
        Next
    Else
        '実労働時間
        aparyWorkTime(0) = aparyWorkTimeX(0) + aparyWorkTime(1) + aparyWorkTime(2) + aparyWorkTime(3) + aparyWorkTime(4)
    End If
              
    '早出時間
    apcurHayade = 0
    If apstrKihonKaisi <> "" And apstrKihonKaisi <> apstrKihonSyuryo Then
        '日付切替時刻 < 開始時間
        If CngTime < apstrKihonKaisi Then
        
            If CngTime <= apstrSyukinTimeX And apstrSyukinTimeX < apstrKihonKaisi Then
                apcurHayade = ((CCur(CDate(CStr(Date) & " " & apstrKihonKaisi) - CDate(CStr(Date) & " " & apstrSyukinTimeX)) * 1440) \ 60) _
                       + ((CCur((CDate(CStr(Date) & " " & apstrKihonKaisi) - CDate(CStr(Date) & " " & apstrSyukinTimeX)) * 1440) Mod 60) / 60)
            End If
        
        '日付切替時刻 > 開始時間
        ElseIf CngTime > apstrKihonKaisi Then
        
            If CngTime <= apstrSyukinTimeX Then
                apcurHayade = ((CCur(CDate(CStr(DateAdd("d", 1, Date)) & " " & "00:00") - CDate(CStr(Date) & " " & apstrSyukinTimeX)) * 1440) \ 60) _
                       + ((CCur((CDate(CStr(DateAdd("d", 1, Date)) & " " & "00:00") - CDate(CStr(Date) & " " & apstrSyukinTimeX)) * 1440) Mod 60) / 60)
                apcurHayade = apcurHayade + ((CCur(CDate(CStr(Date) & " " & apstrKihonKaisi) - CDate(CStr(Date) & " " & "00:00")) * 1440) \ 60) _
                       + ((CCur((CDate(CStr(Date) & " " & apstrKihonKaisi) - CDate(CStr(Date) & " " & "00:00")) * 1440) Mod 60) / 60)
            ElseIf apstrSyukinTimeX < apstrKihonKaisi Then
                apcurHayade = ((CCur(CDate(CStr(Date) & " " & apstrKihonKaisi) - CDate(CStr(Date) & " " & apstrSyukinTimeX)) * 1440) \ 60) _
                       + ((CCur((CDate(CStr(Date) & " " & apstrKihonKaisi) - CDate(CStr(Date) & " " & apstrSyukinTimeX)) * 1440) Mod 60) / 60)
            End If
        End If
    End If
    
    '深夜時間
    apcurSinyaT = 0
    For idx = 1 To 4
        If aparyUpX(idx + 16) = 1 Then
            apcurSinyaT = apcurSinyaT + aparyWorkTime(idx)
        End If
    Next idx
    
    '単価時間毎の残業時間
    Erase apcurZan
        
    If aparyUpX(1) <> "" Then
        If Trim(aparyUpX(4)) = "" Then
            apcurZan(0) = apcurZangyo
        Else
            
            apAryTankaTime(0) = CStr(aparyUpX(1))
            apAryTankaTime(1) = CStr(aparyUpX(4))
            apAryTankaTime(2) = CStr(aparyUpX(7))
            apAryTankaTime(3) = CStr(aparyUpX(10))
            
            apcurZan(0) = cfGetZangyo(CStr(aparyUpX(1)), IIf(Trim(aparyUpX(4)) <> "", CStr(aparyUpX(4)), CStr(aparyUpX(1))), aparyTimeX(2), aparyTimeX(3), aparyTimeX(4), aparyTimeX(5), aparyTimeX(6), aparyTimeX(7), aparyTimeX(0), aparyTimeX(1), CCur(aparyTanka(5)), 0, apAryTankaTime)
            apcurZan(1) = cfGetZangyo(CStr(aparyUpX(4)), IIf(Trim(aparyUpX(7)) <> "", CStr(aparyUpX(7)), CStr(aparyUpX(1))), aparyTimeX(2), aparyTimeX(3), aparyTimeX(4), aparyTimeX(5), aparyTimeX(6), aparyTimeX(7), aparyTimeX(0), aparyTimeX(1), CCur(aparyTanka(5)), 0, apAryTankaTime)
            apcurZan(2) = cfGetZangyo(CStr(aparyUpX(7)), IIf(Trim(aparyUpX(10)) <> "", CStr(aparyUpX(10)), CStr(aparyUpX(1))), aparyTimeX(2), aparyTimeX(3), aparyTimeX(4), aparyTimeX(5), aparyTimeX(6), aparyTimeX(7), aparyTimeX(0), aparyTimeX(1), CCur(aparyTanka(5)), 0, apAryTankaTime)
            apcurZan(3) = cfGetZangyo(CStr(aparyUpX(10)), CStr(aparyUpX(1)), aparyTimeX(2), aparyTimeX(3), aparyTimeX(4), aparyTimeX(5), aparyTimeX(6), aparyTimeX(7), aparyTimeX(0), aparyTimeX(1), CCur(aparyTanka(5)), 0, apAryTankaTime)
        End If
    End If
    
    '深夜残業時間
    apcurSinyaZangyo = 0
    For idx = 0 To 3
        If aparyUpX(idx + 17) = 1 Then
            apcurSinyaZangyo = apcurSinyaZangyo + apcurZan(idx)
        End If
    Next idx

    afGetZikan = True
    Exit Function
'*------------------*
'*   異常終了処理   *
'*------------------*
ErrorHandler:
    If dbErrDescription = "" Then
        dbErrDescription = Replace(Err.Description, "'", "")
    End If
    aglngErrorNumber = Err.Number
    Call csPutLog("afGetZikan", Err.Description, "Err_gap070")
    
    On Error GoTo 0

End Function

Private Function afSetKyukei(apstrShukkin As String, apstrTaikin As String _
, apstrKigyoCd As Long, apstrShainCd As Long, apstrNengaappi As String _
, apstrYoubiKbn As Integer, apstrKihonKaisi As String, apstrKihonSyuryo As String, aparyUp() As Variant)
'************************************************************************
'*  関数名　　: Public Sub afSetKyukei()
'*  版数　　　: 001
'*  機能概要　: 休憩時間を自動セット
'*  引数　　　: apstrShukkin     ：出勤時間
'*      　　　: apstrTaikin      ：退勤時間
'*      　　　: apstrKigyoCd     ：企業CD
'*      　　　: apstrShainCd     ：社員CD
'*      　　　: apstrNengaappi   ：年月日
'*      　　　: apstrYoubiKbn    ：曜日区分
'*      　　　: apstrKihonKaisi  ：基本開始時間
'*      　　　: apstrKihonSyuryo ：基本終了時間
'*            : aparyUpX(15)     :(1,4,7,10)単価1～4UP開始時間,(2,5,8,11)単価1～4UP設定,(3,6,9,12)単価1～4UP設定区分
'*            :                   ,(0)適用区分,(13)残業UP設定,(14)残業UP設定区分,(15)特殊日付From,(16)特殊日付To
'*  戻り値　　: true 成功  false 異常
'*  備考　　　:
'*  更新履歴　: 2010/01/05 Rev 10.1.5 新規作成  by M.Iiduka
'************************************************************************
Dim xKintaiData() As String
Dim xOuenData() As String
Dim xKyukeiData() As String
Dim xKintaiErrData() As String
Dim xSql As String
Dim xShukkin As String         '出勤時間(出退勤-自動設定休憩 比較用)
Dim xTaikin As String          '退勤時間(出退勤-自動設定休憩 比較用)
Dim xKyukeiSta1 As String      '休憩1開始(既登録休憩-自動設定休憩 比較用)
Dim xKyukeiEnd1 As String      '休憩1終了(既登録休憩-自動設定休憩 比較用)
Dim xKyukeiSta2 As String      '休憩2開始(既登録休憩-自動設定休憩 比較用)
Dim xKyukeiEnd2 As String      '休憩2終了(既登録休憩-自動設定休憩 比較用)
Dim xKyukeiSta3 As String      '休憩3開始(既登録休憩-自動設定休憩 比較用)
Dim xKyukeiEnd3 As String      '休憩3終了(既登録休憩-自動設定休憩 比較用)
Dim xAutoKyukeiSta As String   '自動設定休憩開始(既登録休憩-自動設定休憩 比較用)
Dim xAutoKyukeiEnd As String   '自動設定休憩終了(既登録休憩-自動設定休憩 比較用)
Dim xAutoKyukeiStaX As String  '自動設定休憩開始(出退勤-自動設定休憩 比較用)
Dim xAutoKyukeiEndX As String  '自動設定休憩終了(出退勤-自動設定休憩 比較用)
Dim xKyukeiFlg As Integer      '休憩自動セット位置 1:休憩1 2:休憩2 3:休憩3
Dim i As Integer
Dim xIdx As Integer
Dim xZangyo As Currency        '残業
Dim xSinyaT As Currency        '深夜時間
Dim xSinyaZangyo As Currency   '深夜残業時間
Dim xHayade As Currency        '早出時間
Dim xZan(3) As Currency        '単価時間毎の残業時間
Dim xJinkenhi As Currency      '人件費
Dim xTime(7) As String         '時間
Dim xWorkTime(4) As Currency   '勤務時間
Dim xRestTime(4) As Currency   '休憩時間

Dim xOuenTime(7) As String         '時間
Dim xOuenJinkenhi As Currency      '人件費
Dim xOuenZangyo As Currency        '残業
Dim xOuenWorkTime(4) As Currency   '勤務時間
Dim xOuenRestTime(4) As Currency   '休憩時間
Dim xKintaiOuenData(7) As String
Dim xOuenSta As String         '応援開始時間(出退勤-自動設定休憩 比較用)
Dim xOuenEnd As String         '応援終了時間(出退勤-自動設定休憩 比較用)

    afSetKyukei = False
    
    '現状の勤怠設定を取得
    xSql = "SELECT 出勤時間,退勤時間,休憩1開始時間,休憩1終了時間 "
    xSql = xSql & ",休憩2開始時間,休憩2終了時間,休憩3開始時間,休憩3終了時間  "
    xSql = xSql & "FROM B_勤怠F "
    xSql = xSql & "WHERE 企業CD=" & apstrKigyoCd & " AND 社員CD=" & apstrShainCd & " AND 年月日='" & apstrNengaappi & "' "

    Select Case cDaoSel2Mem(xSql, xKintaiData)
    Case SQL_DATA_NONE
        afSetKyukei = True
        Exit Function
    Case SQL_NG
    'エラー
        Call csPutLog("afSetKyukei", dbErrDescription & " 【SQL】" & xSql, "Err_gap070")
        Exit Function
    End Select
    
    '自動設定する休憩時間帯を取得
    xSql = "SELECT 休憩開始時間" & apstrYoubiKbn & ",休憩終了時間" & apstrYoubiKbn & " "
    xSql = xSql & "FROM M_社員 "
    xSql = xSql & "WHERE 企業CD=" & apstrKigyoCd & " AND 社員CD=" & apstrShainCd & " "
    
    Select Case cDaoSel2Mem(xSql, xKyukeiData)
    Case SQL_SUCCESS
        If Len(xKyukeiData(0, 0)) = 5 Then '自動設定する休憩時間がある場合
            
            '↓↓↓チェック↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓
            '①出退勤が入力されていない場合、自動設定できない⇒処理終了
            If xKintaiData(0, 0) = "" Or xKintaiData(1, 0) = "" Then
                afSetKyukei = True
                Exit Function
            End If
            '②休憩が開始または終了のみしか入力されていない場合、自動設定できない⇒処理終了
            If ((xKintaiData(2, 0) = "" And xKintaiData(3, 0) <> "") Or (xKintaiData(2, 0) <> "" And xKintaiData(3, 0) = "") Or _
                (xKintaiData(4, 0) = "" And xKintaiData(5, 0) <> "") Or (xKintaiData(4, 0) <> "" And xKintaiData(5, 0) = "") Or _
                (xKintaiData(6, 0) = "" And xKintaiData(7, 0) <> "") Or (xKintaiData(6, 0) <> "" And xKintaiData(7, 0) = "")) Then
                afSetKyukei = True
                Exit Function
            End If
            '↑↑↑チェック↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑
            
            '出退勤の比較用変数作成(20:00～01:00の場合、20:00～25:00とする)
            If xKintaiData(0, 0) > xKintaiData(1, 0) Then
                xShukkin = xKintaiData(0, 0)
                xTaikin = CStr(CLng(Mid(xKintaiData(1, 0), 1, 2)) + 24) & ":" & Mid(xKintaiData(1, 0), 4, 2)
            Else
                xShukkin = xKintaiData(0, 0)
                xTaikin = xKintaiData(1, 0)
            End If
            
            '休憩時間の比較用変数作成(20:00～01:00の場合、20:00～25:00とする)
            If xKintaiData(2, 0) > xKintaiData(3, 0) Then
                xKyukeiSta1 = xKintaiData(2, 0)
                xKyukeiEnd1 = CStr(CLng(Mid(xKintaiData(3, 0), 1, 2)) + 24) & ":" & Mid(xKintaiData(3, 0), 4, 2)
            Else
                xKyukeiSta1 = xKintaiData(2, 0)
                xKyukeiEnd1 = xKintaiData(3, 0)
            End If
            If xKintaiData(4, 0) > xKintaiData(5, 0) Then
                xKyukeiSta2 = xKintaiData(4, 0)
                xKyukeiEnd2 = CStr(CLng(Mid(xKintaiData(5, 0), 1, 2)) + 24) & ":" & Mid(xKintaiData(5, 0), 4, 2)
            Else
                xKyukeiSta2 = xKintaiData(4, 0)
                xKyukeiEnd2 = xKintaiData(5, 0)
            End If
            If xKintaiData(6, 0) > xKintaiData(7, 0) Then
                xKyukeiSta3 = xKintaiData(6, 0)
                xKyukeiEnd3 = CStr(CLng(Mid(xKintaiData(7, 0), 1, 2)) + 24) & ":" & Mid(xKintaiData(7, 0), 4, 2)
            Else
                xKyukeiSta3 = xKintaiData(6, 0)
                xKyukeiEnd3 = xKintaiData(7, 0)
            End If
            
            '自動休憩の比較用変数作成(20:00～01:00の場合、20:00～25:00とする)
            If xKyukeiData(0, 0) > xKyukeiData(1, 0) Then
                xAutoKyukeiSta = xKyukeiData(0, 0)
                xAutoKyukeiEnd = CStr(CLng(Mid(xKyukeiData(1, 0), 1, 2)) + 24) & ":" & Mid(xKyukeiData(1, 0), 4, 2)
                
                '出退勤との比較用変数作成
                xAutoKyukeiStaX = xAutoKyukeiSta
                xAutoKyukeiEndX = xAutoKyukeiEnd
            Else
                xAutoKyukeiSta = xKyukeiData(0, 0)
                xAutoKyukeiEnd = xKyukeiData(1, 0)
                
                '出退勤との比較用変数作成
                If xKintaiData(0, 0) > xKintaiData(1, 0) And xKintaiData(0, 0) > "12:00" Then
                    '(出退勤が日跨ぎ[20:00～06:00]の場合、休憩時間[01:00～02:00]⇒[25:00～26:00]とする)
                    xAutoKyukeiStaX = CStr(CLng(Mid(xKyukeiData(0, 0), 1, 2)) + 24) & ":" & Mid(xKyukeiData(0, 0), 4, 2)
                    xAutoKyukeiEndX = CStr(CLng(Mid(xKyukeiData(1, 0), 1, 2)) + 24) & ":" & Mid(xKyukeiData(1, 0), 4, 2)
                Else
                    xAutoKyukeiStaX = xKyukeiData(0, 0)
                    xAutoKyukeiEndX = xKyukeiData(1, 0)
                End If
            End If
            
            '↓↓↓チェック↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓
            '③休憩のセットが自動設定の時間とかぶる場合、自動設定できない⇒処理終了
            '【休憩1】
            If xKintaiData(2, 0) <> "" Then
                '時間がかぶっていないか
                If (((xAutoKyukeiSta >= xKyukeiSta1) And (xAutoKyukeiSta < xKyukeiEnd1)) Or _
                    ((xAutoKyukeiEnd > xKyukeiSta1) And (xAutoKyukeiEnd <= xKyukeiEnd1)) Or _
                    ((xAutoKyukeiSta <= xKyukeiSta1) And (xAutoKyukeiEnd >= xKyukeiEnd1))) Then
                    afSetKyukei = True
                    Exit Function
                End If
            End If
            '【休憩2】
            If xKintaiData(4, 0) <> "" Then
                '時間がかぶっていないか
                If (((xAutoKyukeiSta >= xKyukeiSta2) And (xAutoKyukeiSta < xKyukeiEnd2)) Or _
                    ((xAutoKyukeiEnd > xKyukeiSta2) And (xAutoKyukeiEnd <= xKyukeiEnd2)) Or _
                    ((xAutoKyukeiSta <= xKyukeiSta2) And (xAutoKyukeiEnd >= xKyukeiEnd2))) Then
                    afSetKyukei = True
                    Exit Function
                End If
            End If
            '【休憩3】
            If xKintaiData(6, 0) <> "" Then
                '時間がかぶっていないか
                If (((xAutoKyukeiSta >= xKyukeiSta3) And (xAutoKyukeiSta < xKyukeiEnd3)) Or _
                    ((xAutoKyukeiEnd > xKyukeiSta3) And (xAutoKyukeiEnd <= xKyukeiEnd3)) Or _
                    ((xAutoKyukeiSta <= xKyukeiSta3) And (xAutoKyukeiEnd >= xKyukeiEnd3))) Then
                    afSetKyukei = True
                    Exit Function
                End If
            End If
            
            '休憩が勤務時間範囲外の場合、セットしない
            xKyukeiFlg = 1
            If Not (xShukkin <= xAutoKyukeiStaX And xTaikin >= xAutoKyukeiEndX) Then
                afSetKyukei = True
                Exit Function
            End If
            
            '休憩を自動セットすることができるか(休憩1～3のいずれかに余地があるか)
            If xKyukeiSta1 = "" Then
                xKyukeiFlg = 1
            Else
                If xKyukeiSta2 = "" Then
                    xKyukeiFlg = 2
                Else
                    If xKyukeiSta3 = "" Then
                        xKyukeiFlg = 3
                    Else
                        '休憩セット不可(休憩1～3は既に登録有りのため)
                        afSetKyukei = True
                        Exit Function
                    End If
                End If
            End If
            '↑↑↑チェック↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑


            '勤怠（出退勤・休憩）セット
            For i = 0 To 7
                xTime(i) = xKintaiData(i, 0)
            Next
            '休憩自動セット
            Select Case xKyukeiFlg
            Case 1    '休憩1にセット
                xTime(2) = xKyukeiData(0, 0)
                xTime(3) = xKyukeiData(1, 0)
            Case 2    '休憩2にセット
                xTime(4) = xKyukeiData(0, 0)
                xTime(5) = xKyukeiData(1, 0)
            Case 3    '休憩3にセット
                xTime(6) = xKyukeiData(0, 0)
                xTime(7) = xKyukeiData(1, 0)
            Case Else
                afSetKyukei = True
                Exit Function
            End Select
            
            '人件費取得
            If cfSetData(xTime, aparyTanka, aparyUp, Marume, apintHasu, xJinkenhi, xZangyo, xWorkTime, xRestTime) = SQL_NG Then
                Call csPutLog("afSetKyukei", "企業CD:" & apstrKigyoCd & " 社員CD:" & apstrShainCd & "の人件費取得に失敗しました", "Err_gap070")
            End If
            
            If CInt(aparyTanka(PUB_SYA_KYUKBN)) = 1 Then
            '日給
               xJinkenhi = CCur(aparyTanka(PUB_SYA_NIKKYU))
            End If
            
            '時間取得(勤務時間、休憩時間、実労働時間、早出時間、深夜時間、残業時間)
            If afGetZikan(xWorkTime, xRestTime, xTime, apstrKihonKaisi, apstrKihonSyuryo, xKintaiData(0, 0), aparyUp, _
                xHayade, xSinyaT, xZan, xZangyo, xSinyaZangyo) = False Then
                Exit Function
            End If
            
            '勤怠ファイル更新
            xSql = "UPDATE B_勤怠F SET "
            For i = 1 To TANKA_MAX
                xSql = xSql & "単価" & i & "時間 = " & aparyWorkTime(i) & ","
            Next
            xSql = xSql & "出勤時間 = '" & xTime(0) & "',"
            xSql = xSql & "退勤時間 = '" & xTime(1) & "',"
            xSql = xSql & "休憩1開始時間 = '" & xTime(2) & "',"
            xSql = xSql & "休憩1終了時間 = '" & xTime(3) & "',"
            xSql = xSql & "休憩2開始時間 = '" & xTime(4) & "',"
            xSql = xSql & "休憩2終了時間 = '" & xTime(5) & "',"
            xSql = xSql & "休憩3開始時間 = '" & xTime(6) & "',"
            xSql = xSql & "休憩3終了時間 = '" & xTime(7) & "',"
            xSql = xSql & "休憩1時間 = " & aparyWorkTime(5) & ","
            xSql = xSql & "休憩2時間 = " & aparyWorkTime(6) & ","
            xSql = xSql & "休憩3時間 = " & aparyWorkTime(7) & ","
            xSql = xSql & "実労働時間 = " & aparyWorkTime(0) & ","
            xSql = xSql & "残業時間 = " & xZangyo & ","
            xSql = xSql & "単価1残業時間 = " & xZan(0) & ","
            xSql = xSql & "単価2残業時間 = " & xZan(1) & ","
            xSql = xSql & "単価3残業時間 = " & xZan(2) & ","
            xSql = xSql & "単価4残業時間 = " & xZan(3) & ","
            xSql = xSql & "深夜時間 = " & xSinyaT & ","
            xSql = xSql & "深夜残業時間 = " & xSinyaZangyo & ","
            xSql = xSql & "早出時間 = " & xHayade & ","
            xSql = xSql & "人件費 = " & xJinkenhi & " "
            xSql = xSql & "WHERE 企業CD=" & apstrKigyoCd & " AND 社員CD=" & apstrShainCd & " AND 年月日='" & apstrNengaappi & "' "
            adoConn.Execute xSql
            
            '勤怠エラーファイル更新
            xSql = "SELECT 出勤時間,退勤時間 "
            xSql = xSql & "FROM B_勤怠ｴﾗｰF "
            xSql = xSql & "WHERE 企業CD=" & apstrKigyoCd & " AND 社員CD=" & apstrShainCd & " AND 年月日='" & apstrNengaappi & "' "
            xSql = xSql & "AND 出勤時間='" & apstrShukkin & "' AND 退勤時間='" & apstrTaikin & "' "
        
            Select Case cDaoSel2Mem(xSql, xKintaiErrData)
            Case SQL_SUCCESS
                
                xTime(0) = xKintaiErrData(0, 0)
                xTime(1) = xKintaiErrData(1, 0)
                '人件費取得
                If cfSetData(xTime, aparyTanka, aparyUp, Marume, apintHasu, xJinkenhi, xZangyo, xWorkTime, xRestTime) = SQL_NG Then
                    Call csPutLog("afSetKyukei", "企業CD:" & apstrKigyoCd & " 社員CD:" & apstrShainCd & "の人件費取得に失敗しました", "Err_gap070")
                End If
                
                If CInt(aparyTanka(PUB_SYA_KYUKBN)) = 1 Then
                '日給
                   xJinkenhi = CCur(aparyTanka(PUB_SYA_NIKKYU))
                End If
                
                '時間取得(勤務時間、休憩時間、実労働時間、早出時間、深夜時間、残業時間)
                If afGetZikan(xWorkTime, xRestTime, xTime, apstrKihonKaisi, apstrKihonSyuryo, xKintaiData(0, 0), aparyUp, _
                    xHayade, xSinyaT, xZan, xZangyo, xSinyaZangyo) = False Then
                    Exit Function
                End If
            
                '自動セットした休憩時間を登録
                xSql = "UPDATE B_勤怠ｴﾗｰF set "
                For i = 1 To TANKA_MAX
                    xSql = xSql & "単価" & i & "時間 = " & aparyWorkTime(i) & ","
                Next
                xSql = xSql & "出勤時間 = '" & xTime(0) & "',"
                xSql = xSql & "退勤時間 = '" & xTime(1) & "',"
                xSql = xSql & "休憩1開始時間 = '" & xTime(2) & "',"
                xSql = xSql & "休憩1終了時間 = '" & xTime(3) & "',"
                xSql = xSql & "休憩2開始時間 = '" & xTime(4) & "',"
                xSql = xSql & "休憩2終了時間 = '" & xTime(5) & "',"
                xSql = xSql & "休憩3開始時間 = '" & xTime(6) & "',"
                xSql = xSql & "休憩3終了時間 = '" & xTime(7) & "',"
                xSql = xSql & "休憩1時間 = " & aparyWorkTime(5) & ","
                xSql = xSql & "休憩2時間 = " & aparyWorkTime(6) & ","
                xSql = xSql & "休憩3時間 = " & aparyWorkTime(7) & ","
                xSql = xSql & "実労働時間 = " & aparyWorkTime(0) & ","
                xSql = xSql & "残業時間 = " & xZangyo & ","
                xSql = xSql & "単価1残業時間 = " & xZan(0) & ","
                xSql = xSql & "単価2残業時間 = " & xZan(1) & ","
                xSql = xSql & "単価3残業時間 = " & xZan(2) & ","
                xSql = xSql & "単価4残業時間 = " & xZan(3) & ","
                xSql = xSql & "深夜時間 = " & xSinyaT & ","
                xSql = xSql & "深夜残業時間 = " & xSinyaZangyo & ","
                xSql = xSql & "早出時間 = " & xHayade & ","
                xSql = xSql & "人件費 = " & xJinkenhi & " "
                xSql = xSql & "WHERE 企業CD=" & apstrKigyoCd & " AND 社員CD=" & apstrShainCd & " AND 年月日='" & apstrNengaappi & "' "
                xSql = xSql & "AND 出勤時間='" & apstrShukkin & "' AND 退勤時間='" & apstrTaikin & "' "

                adoConn.Execute xSql
                
            Case SQL_NG
            'エラー
                Call csPutLog("afSetKyukei", dbErrDescription & " 【SQL】" & xSql, "Err_gap070")
                Exit Function
            End Select

        '応援時間再計算--------------------------------------------------------------------------------------------
            '現状の応援設定を取得
            xSql = "SELECT 応援開始時間,応援終了時間 FROM B_応援F "
            xSql = xSql & "WHERE 企業CD=" & apstrKigyoCd & " AND 社員CD=" & apstrShainCd & " AND 年月日='" & apstrNengaappi & "' "
            
            Select Case cDaoSel2Mem(xSql, xOuenData)
            Case SQL_DATA_NONE
                afSetKyukei = True
                Exit Function
            Case SQL_NG
            'エラー
                Call csPutLog("afSetKyukei", dbErrDescription & " 【SQL】" & xSql, "Err_gap070")
                Exit Function
            End Select
            
            For xIdx = 0 To UBound(xOuenData, 2)
            
                '★各時間取得
                '◆◆◆(0,1)勤怠Fの出勤・退勤時間と(2～7)勤怠Fの休憩時間
                For i = 0 To 7
                    xKintaiOuenData(i) = xTime(i)
                Next
                
                '◆◆◆(0,1)応援Fの応援開始・終了時間と(2～7)応援Fの休憩時間
                '出退勤の比較用変数作成(20:00～01:00の場合、20:00～25:00とする)
                If xOuenData(0, xIdx) > xOuenData(1, xIdx) Then
                    xOuenSta = xOuenData(0, xIdx)
                    xOuenEnd = CStr(CLng(Mid(xOuenData(1, xIdx), 1, 2)) + 24) & ":" & Mid(xOuenData(1, xIdx), 4, 2)
                    
                    xAutoKyukeiSta = CStr(CLng(Mid(xAutoKyukeiSta, 1, 2)) + 24) & ":" & Mid(xAutoKyukeiSta, 4, 2)
                    xAutoKyukeiEnd = CStr(CLng(Mid(xAutoKyukeiEnd, 1, 2)) + 24) & ":" & Mid(xAutoKyukeiEnd, 4, 2)
                Else
                    xOuenSta = xOuenData(0, xIdx)
                    xOuenEnd = xOuenData(1, xIdx)
                End If
                
                '①応援データ内に休憩時間が含まれる
                If (xOuenSta <= xAutoKyukeiSta) And (xOuenEnd >= xAutoKyukeiEnd) Then
                    '応援時間帯に休憩自動設定の時間がかかる場合、休憩時間をセット
                    xOuenTime(0) = xOuenData(0, xIdx)
                    xOuenTime(1) = xOuenData(1, xIdx)
                    xOuenTime(2) = xKyukeiData(0, 0)
                    xOuenTime(3) = xKyukeiData(1, 0)
                    xOuenTime(4) = ""
                    xOuenTime(5) = ""
                    xOuenTime(6) = ""
                    xOuenTime(7) = ""
                '②応援データ前半に休憩時間がかぶる
                ElseIf (xOuenSta >= xAutoKyukeiSta) And (xOuenSta <= xAutoKyukeiEnd) And (xOuenEnd >= xAutoKyukeiEnd) Then
                    '応援時間帯に休憩自動設定の時間がかかる場合、休憩時間をセット
                    xOuenTime(0) = xOuenData(0, xIdx)
                    xOuenTime(1) = xOuenData(1, xIdx)
                    xOuenTime(2) = xOuenData(0, xIdx)
                    xOuenTime(3) = xKyukeiData(1, 0)
                    xOuenTime(4) = ""
                    xOuenTime(5) = ""
                    xOuenTime(6) = ""
                    xOuenTime(7) = ""
                '③応援データ後半に休憩時間がかぶる
                ElseIf (xOuenEnd >= xAutoKyukeiSta) And (xOuenEnd <= xAutoKyukeiEnd) And (xOuenSta <= xAutoKyukeiSta) Then
                    '応援時間帯に休憩自動設定の時間がかかる場合、休憩時間をセット
                    xOuenTime(0) = xOuenData(0, xIdx)
                    xOuenTime(1) = xOuenData(1, xIdx)
                    xOuenTime(2) = xKyukeiData(0, 0)
                    xOuenTime(3) = xOuenData(1, xIdx)
                    xOuenTime(4) = ""
                    xOuenTime(5) = ""
                    xOuenTime(6) = ""
                    xOuenTime(7) = ""
                Else
                    afSetKyukei = True
                    Exit Function
                End If
    
                If afSetDataOuen(xOuenTime, aparyTanka, aparyUp, Marume, apintHasu, _
                    xKintaiOuenData, xOuenJinkenhi, xOuenZangyo, xOuenWorkTime, xOuenRestTime) = SQL_NG Then
                    Call csPutLog("afSetKyukei", "企業CD:" & apstrKigyoCd & " 社員CD:" & apstrShainCd & "の各時間取得(応援)に失敗しました", "Err_gap070")
                End If
                
                If CInt(aparyTanka(PUB_SYA_KYUKBN)) = 1 Then
                '日給
                    If CCur(xJinkenhi) = 0 Then
                        xOuenJinkenhi = 0
                    Else
                        xOuenJinkenhi = xJinkenhi / aparyWorkTime(0) _
                                        * (CCur(xOuenWorkTime(0) + xOuenWorkTime(1) + xOuenWorkTime(2) + xOuenWorkTime(3) + xOuenWorkTime(4) _
                                                - xOuenRestTime(0) - xOuenRestTime(1) - xOuenRestTime(2) - xOuenRestTime(3) - xOuenRestTime(4)))
                        '金額端数処理
                        If Marume = 0 Then
                            If apintHasu = 0 And CCur(xJinkenhi) <> 0 Then         '切上
                                xOuenJinkenhi = fRoundUp(xOuenJinkenhi, 0)
                            ElseIf apintHasu = 1 And CCur(xJinkenhi) <> 0 Then     '切捨
                                xOuenJinkenhi = fRoundDown(xOuenJinkenhi, 0)
                            ElseIf apintHasu = 2 And CCur(xJinkenhi) <> 0 Then     '四捨五入
                                xOuenJinkenhi = fRound2(xOuenJinkenhi, 0)
                            End If
                        End If
                    End If
                End If
    
                '応援ファイル更新
                xSql = "UPDATE B_応援F SET "
                xSql = xSql & "実労働時間 = '" & CCur(xOuenWorkTime(0) + xOuenWorkTime(1) + xOuenWorkTime(2) + xOuenWorkTime(3) + xOuenWorkTime(4) _
                                                - xOuenRestTime(0) - xOuenRestTime(1) - xOuenRestTime(2) - xOuenRestTime(3) - xOuenRestTime(4)) & "',"
                xSql = xSql & "単価1時間 = " & CCur(xOuenWorkTime(1) - xOuenRestTime(1)) & ","
                xSql = xSql & "単価2時間 = " & CCur(xOuenWorkTime(2) - xOuenRestTime(2)) & ","
                xSql = xSql & "単価3時間 = " & CCur(xOuenWorkTime(3) - xOuenRestTime(3)) & ","
                xSql = xSql & "単価4時間 = " & CCur(xOuenWorkTime(4) - xOuenRestTime(4)) & ","
                xSql = xSql & "残業時間 = " & xOuenZangyo & ","
                xSql = xSql & "人件費 = " & xOuenJinkenhi & " "
                xSql = xSql & "WHERE 企業CD=" & apstrKigyoCd & " AND 社員CD=" & apstrShainCd
                xSql = xSql & "  AND 年月日='" & apstrNengaappi & "' AND 応援開始時間='" & xOuenData(0, xIdx) & "' "
                adoConn.Execute xSql
                
            Next
        '---------------------------------------------------------------------------------------------------------

        End If
    End Select
    
    afSetKyukei = True
    Exit Function
'*------------------*
'*   異常終了処理   *
'*------------------*
ErrorHandler:
    If dbErrDescription = "" Then
        dbErrDescription = Replace(Err.Description, "'", "")
    End If
    aglngErrorNumber = Err.Number
    Call csPutLog("afSetKyukei", Err.Description, "Err_gap070")
    
    On Error GoTo 0

End Function

Private Function afOuensakiZinkenhi(ByVal apstrKigyoCd As Long, ByVal apstrShainCd As Long, ByVal apstrNengaappi As String _
, ByVal apstrYoubiKbn As Integer, ByVal apintZinkenhiTekiyouKubun As Integer, ByRef aparyUp() As Variant, ByVal apintSyukkinMarumeTani As Integer _
, ByRef aparyMasterTanka() As String, ByVal apintSelRow As Integer)
'************************************************************************
'*  関数名　　: Private Function afOuensakiZinkenhi()
'*  版数　　　: 001
'*  機能概要　: 応援先情報にて人件費再計算
'*  引数　　　: apstrKigyoCd     ：企業CD
'*      　　　: apstrShainCd     ：社員CD
'*      　　　: apstrNengaappi   ：年月日
'*      　　　: apstrYoubiKbn    ：曜日区分
'*            : aparyUp(15)      :(1,4,7,10)単価1～4UP開始時間,(2,5,8,11)単価1～4UP設定,(3,6,9,12)単価1～4UP設定区分
'*            :                   ,(0)適用区分,(13)残業UP設定,(14)残業UP設定区分,(15)特殊日付From,(16)特殊日付To
'*      　　　: apintSyukkinMarumeTani       ：出勤まるめ単位(1,10,15・・・分)
'*      　　　: aparyMasterTanka,apintSelRow ：単価時間帯設定データ
'*  戻り値　　: true 成功  false 異常
'*  備考　　　:
'*  更新履歴  : 2011/09/09 Rev 11.9.9 勤怠応援先人件費対応 by M.Iiduka
'************************************************************************
Dim xSql As String
Dim xResult As String
Dim xIdx As Integer
Dim xIdx2 As Integer
Dim xCnt As Integer
Dim xOuenData() As String
Dim xaryUp() As Variant
Dim xOuenCount As Integer          '応援データレコード数
Dim xZangyo As Currency            '残業
Dim xJinkenhi As Currency          '人件費(所属店舗情報にて計算した勤怠人件費)
Dim xWorkTime(4) As Currency       '勤務時間
Dim xRestTime(4) As Currency       '休憩時間
Dim xSinyaT As Currency            '深夜時間
Dim xSinyaZangyo As Currency       '深夜残業時間
Dim xHayade As Currency            '早出時間
Dim xZan(3) As Currency            '単価時間毎の残業時間
Dim xTime(7) As String             '時間
Dim xTanka() As String             '単価(0:(新)基本単価,1:(新)単価1,2:(新)単価2,3:(新)単価1,4:(新)単価4,5:基本勤務時間X)
Dim xTankaSettei(TANKA_MAX, 1) As String '単価格納用 行1:単価時間帯(列1～4), 行2:(0:残業UP単価,1～4:単価1～4)
Dim xMarume As Integer             '人件費まるめ区分
Dim xHasu As Integer               '端数
Dim xSyukkinMarumeTani As Integer  '出勤まるめ単位
Dim xKintaiZitenpo(10) As Currency '勤怠自店舗情報・途中計算用配列
Dim xOuenZitenpo(10) As Currency   '応援自店舗情報・途中計算用配列
Dim xOuenTatenpo(10) As Currency   '応援他店舗情報・途中計算用配列
Dim xUpdateKintaiZitenpo(10) As Currency '勤怠自店舗情報・更新用配列
Dim xUpdateOuenZitenpo(10) As Currency   '応援自店舗情報・更新用配列
Dim xUpdateOuenTatenpo(10) As Currency   '応援他店舗情報・更新用配列
Dim xMasterTanka() As String

    afOuensakiZinkenhi = False
    
    '■■■【チェック】勤怠ファイル当処理で登録／更新がなかったら人件費再計算の必要なし
    '■■■【チェック】応援ファイル有無⇒なかったら人件費再計算の必要なし
    xSql = ""
    xSql = xSql & "SELECT B_応援F.応援開始時間,B_応援F.応援終了時間,B_勤怠F.出勤時間,B_勤怠F.退勤時間,B_応援F.店舗CD "
    xSql = xSql & ",B_勤怠F.休憩1開始時間,B_勤怠F.休憩1終了時間,B_勤怠F.休憩2開始時間,B_勤怠F.休憩2終了時間,B_勤怠F.休憩3開始時間,B_勤怠F.休憩3終了時間,B_勤怠F.店舗CD "
    xSql = xSql & "FROM B_勤怠F "
    xSql = xSql & "LEFT JOIN B_応援F ON B_応援F.企業CD = B_勤怠F.企業CD AND B_応援F.社員CD = B_勤怠F.社員CD AND B_応援F.年月日 = B_勤怠F.年月日 "
    xSql = xSql & "WHERE B_応援F.企業CD=" & apstrKigyoCd & " AND B_応援F.社員CD=" & apstrShainCd & " AND B_応援F.年月日='" & apstrNengaappi & "' "
    xSql = xSql & "AND (B_勤怠F.更新日付>='" & xStartTime & "' OR B_応援F.更新日付>='" & xStartTime & "') "
    Select Case cDaoSel2Mem(xSql, xOuenData)
    Case SQL_DATA_NONE
        afOuensakiZinkenhi = True '勤怠ファイルなし⇒処理をぬける
        Exit Function
    Case SQL_NG
    'エラー
        Call csPutLog("afOuensakiZinkenhi", dbErrDescription & " 【SQL】" & xSql, "Err_gap070")
        Exit Function
    End Select
    
    '■■■【削除】人件費ファイルは再作成するので一旦削除
    xSql = ""
    xSql = xSql & "DELETE FROM B_勤怠人件費F "
    xSql = xSql & "WHERE 企業CD=" & apstrKigyoCd & " AND 社員CD=" & apstrShainCd & " AND 年月日='" & apstrNengaappi & "' "
    adoConn.Execute xSql, xResult
    
    '■■■【チェック】所属店舗情報を参照する設定の場合、人件費再計算の必要なし
    If CInt(apintZinkenhiTekiyouKubun) = 0 Then
        afOuensakiZinkenhi = True
        Exit Function
    End If
    
    '■■■所属店舗情報にて勤怠人件費を再計算⇒[勤怠自店舗XXX]用データの取得
    '勤怠（出退勤・休憩）セット
    xTime(0) = xOuenData(2, 0)
    xTime(1) = xOuenData(3, 0)
    xTime(2) = xOuenData(5, 0)
    xTime(3) = xOuenData(6, 0)
    xTime(4) = xOuenData(7, 0)
    xTime(5) = xOuenData(8, 0)
    xTime(6) = xOuenData(9, 0)
    xTime(7) = xOuenData(10, 0)
    
    xTanka = aparyTanka
    xMarume = Marume
    xHasu = apintHasu
    xSyukkinMarumeTani = apintSyukkinMarumeTani
    
    '基本時間帯はクリアしておく⇒時間外の人件費が計算されなくなるため
    xTanka(6) = "00:00"
    xTanka(7) = "00:00"
    
    xTankaSettei(0, 0) = ""          '残業時間帯
    xTankaSettei(1, 0) = aparyUp(1)  '単価1時間帯
    xTankaSettei(2, 0) = aparyUp(4)  '単価2時間帯
    xTankaSettei(3, 0) = aparyUp(7)  '単価3時間帯
    xTankaSettei(4, 0) = aparyUp(10) '単価4時間帯
    If CInt(aparyUp(14)) = 1 Then
        xTankaSettei(0, 1) = xTanka(0) * aparyUp(13)  '残業単価
    Else
        If CCur(xTanka(0)) = 0 Then
            xTankaSettei(0, 1) = 0                    '残業単価
        Else
            xTankaSettei(0, 1) = aparyUp(13)          '残業単価
        End If
    End If
    
    '基本単価の設定があり、単価1～4が"0"の場合、時間帯ごとのUP率／金額を反映
    If xTanka(0) <> 0 And xTanka(1) = 0 And xTanka(2) = 0 And xTanka(3) = 0 And xTanka(4) = 0 Then
        For xIdx2 = 0 To 3
            If CInt(aparyMasterTanka(PUB_TAN_TAN1UPKBN + xIdx2, apintSelRow)) = 0 Then 'UP額
                xTankaSettei(1 + xIdx2, 1) = CCur(xTanka(0)) + CCur(aparyMasterTanka(PUB_TAN_TAN1UP + xIdx2, apintSelRow))
            Else    'UP率
                xTankaSettei(1 + xIdx2, 1) = CCur(xTanka(0)) * (1 + CCur(aparyMasterTanka(PUB_TAN_TAN1UP + xIdx2, apintSelRow)))
            End If
        Next
    Else
        xTankaSettei(1, 1) = xTanka(1)   '単価1
        xTankaSettei(2, 1) = xTanka(2)   '単価2
        xTankaSettei(3, 1) = xTanka(3)   '単価3
        xTankaSettei(4, 1) = xTanka(4)   '単価4
    End If
    
    Call afOuensakiZinkenhiSub(xSyukkinMarumeTani, xTime, xOuenData(2, 0), xOuenData(3, 0), xTanka, aparyUp, xTankaSettei, xKintaiZitenpo)
        
    xUpdateKintaiZitenpo(0) = xUpdateKintaiZitenpo(0) + (xKintaiZitenpo(0) / (60 / xSyukkinMarumeTani))
    '金額端数処理
    If xMarume = 0 Then
        If xHasu = 0 And CCur(xUpdateKintaiZitenpo(0)) <> 0 Then         '切上
            xUpdateKintaiZitenpo(0) = fRoundUp(xUpdateKintaiZitenpo(0), 0)
        ElseIf xHasu = 1 And CCur(xUpdateKintaiZitenpo(0)) <> 0 Then     '切捨
            xUpdateKintaiZitenpo(0) = fRoundDown(xUpdateKintaiZitenpo(0), 0)
        ElseIf xHasu = 2 And CCur(xUpdateKintaiZitenpo(0)) <> 0 Then     '四捨五入
            xUpdateKintaiZitenpo(0) = fRound2(xUpdateKintaiZitenpo(0), 0)
        End If
    End If
    xUpdateKintaiZitenpo(1) = xKintaiZitenpo(1) / (60 / xSyukkinMarumeTani)
    xUpdateKintaiZitenpo(2) = xKintaiZitenpo(2) / (60 / xSyukkinMarumeTani)
    xUpdateKintaiZitenpo(3) = xKintaiZitenpo(3) / (60 / xSyukkinMarumeTani)
    xUpdateKintaiZitenpo(4) = xKintaiZitenpo(4) / (60 / xSyukkinMarumeTani)
    xUpdateKintaiZitenpo(5) = xKintaiZitenpo(5) / (60 / xSyukkinMarumeTani)
    xUpdateKintaiZitenpo(6) = xKintaiZitenpo(6) / (60 / xSyukkinMarumeTani)
    xUpdateKintaiZitenpo(7) = xKintaiZitenpo(7) / (60 / xSyukkinMarumeTani)
    xUpdateKintaiZitenpo(8) = xKintaiZitenpo(8) / (60 / xSyukkinMarumeTani)
    xUpdateKintaiZitenpo(9) = xKintaiZitenpo(9) / (60 / xSyukkinMarumeTani)
    xUpdateKintaiZitenpo(10) = xKintaiZitenpo(10) / (60 / xSyukkinMarumeTani)
    
    '■■■所属店舗情報にて応援データを計算⇒[応援自店舗XXX]用データの取得
    '応援データがなかったら終了
    If CStr(xOuenData(0, xIdx)) = "" Then
        afOuensakiZinkenhi = True
        Exit Function
    End If
    
    xTanka = aparyTanka
    xMarume = Marume
    xSyukkinMarumeTani = apintSyukkinMarumeTani
    
    xTankaSettei(0, 0) = ""          '残業時間帯
    xTankaSettei(1, 0) = aparyUp(1)  '単価1時間帯
    xTankaSettei(2, 0) = aparyUp(4)  '単価2時間帯
    xTankaSettei(3, 0) = aparyUp(7)  '単価3時間帯
    xTankaSettei(4, 0) = aparyUp(10) '単価4時間帯
    
    '基本時間帯はクリアしておく⇒時間外の人件費が計算されなくなるため
    xTanka(6) = "00:00"
    xTanka(7) = "00:00"
    
    If CInt(aparyUp(14)) = 1 Then
        xTankaSettei(0, 1) = xTanka(0) * aparyUp(13)  '残業単価
    Else
        If CCur(xTanka(0)) = 0 Then
            xTankaSettei(0, 1) = 0                    '残業単価
        Else
            xTankaSettei(0, 1) = aparyUp(13)          '残業単価
        End If
    End If
    '基本単価の設定があり、単価1～4が"0"の場合、時間帯ごとのUP率／金額を反映
    If xTanka(0) <> 0 And xTanka(1) = 0 And xTanka(2) = 0 And xTanka(3) = 0 And xTanka(4) = 0 Then
        For xIdx2 = 0 To 3
            If CInt(aparyMasterTanka(PUB_TAN_TAN1UPKBN + xIdx2, apintSelRow)) = 0 Then 'UP額
                xTankaSettei(1 + xIdx2, 1) = CCur(xTanka(0)) + CCur(aparyMasterTanka(PUB_TAN_TAN1UP + xIdx2, apintSelRow))
            Else    'UP率
                xTankaSettei(1 + xIdx2, 1) = CCur(xTanka(0)) * (1 + CCur(aparyMasterTanka(PUB_TAN_TAN1UP + xIdx2, apintSelRow)))
            End If
        Next
    Else
        xTankaSettei(1, 1) = xTanka(1)   '単価1
        xTankaSettei(2, 1) = xTanka(2)   '単価2
        xTankaSettei(3, 1) = xTanka(3)   '単価3
        xTankaSettei(4, 1) = xTanka(4)   '単価4
    End If
    
    For xIdx = 0 To UBound(xOuenData, 2)
        '勤怠（出退勤・休憩）セット
        For xIdx2 = 0 To 7
            xTime(xIdx2) = ""
        Next
        xTime(0) = xOuenData(0, xIdx)
        xTime(1) = xOuenData(1, xIdx)
        xTime(2) = xOuenData(5, xIdx)
        xTime(3) = xOuenData(6, xIdx)
        xTime(4) = xOuenData(7, xIdx)
        xTime(5) = xOuenData(8, xIdx)
        xTime(6) = xOuenData(9, xIdx)
        xTime(7) = xOuenData(10, xIdx)
        
        For xIdx2 = 0 To 10
            xOuenZitenpo(xIdx2) = 0 '初期化
        Next
        Call afOuensakiZinkenhiSub(xSyukkinMarumeTani, xTime, xOuenData(2, xIdx), xOuenData(3, xIdx), xTanka, aparyUp, xTankaSettei, xOuenZitenpo)
        
        xUpdateOuenZitenpo(0) = xUpdateOuenZitenpo(0) + (xOuenZitenpo(0) / (60 / xSyukkinMarumeTani))
        '金額端数処理
        If xMarume = 0 Then
            If xHasu = 0 And CCur(xUpdateOuenZitenpo(0)) <> 0 Then         '切上
                xUpdateOuenZitenpo(0) = fRoundUp(xUpdateOuenZitenpo(0), 0)
            ElseIf xHasu = 1 And CCur(xUpdateOuenZitenpo(0)) <> 0 Then      '切捨
                xUpdateOuenZitenpo(0) = fRoundDown(xUpdateOuenZitenpo(0), 0)
            ElseIf xHasu = 2 And CCur(xUpdateOuenZitenpo(0)) <> 0 Then     '四捨五入
                xUpdateOuenZitenpo(0) = fRound2(xUpdateOuenZitenpo(0), 0)
            End If
        End If
        
        xUpdateOuenZitenpo(1) = xUpdateOuenZitenpo(1) + (xOuenZitenpo(1) / (60 / xSyukkinMarumeTani))
        xUpdateOuenZitenpo(2) = xUpdateOuenZitenpo(2) + (xOuenZitenpo(2) / (60 / xSyukkinMarumeTani))
        xUpdateOuenZitenpo(3) = xUpdateOuenZitenpo(3) + (xOuenZitenpo(3) / (60 / xSyukkinMarumeTani))
        xUpdateOuenZitenpo(4) = xUpdateOuenZitenpo(4) + (xOuenZitenpo(4) / (60 / xSyukkinMarumeTani))
        xUpdateOuenZitenpo(5) = xUpdateOuenZitenpo(5) + (xOuenZitenpo(5) / (60 / xSyukkinMarumeTani))
        xUpdateOuenZitenpo(6) = xUpdateOuenZitenpo(6) + (xOuenZitenpo(6) / (60 / xSyukkinMarumeTani))
        xUpdateOuenZitenpo(7) = xUpdateOuenZitenpo(7) + (xOuenZitenpo(7) / (60 / xSyukkinMarumeTani))
        xUpdateOuenZitenpo(8) = xUpdateOuenZitenpo(8) + (xOuenZitenpo(8) / (60 / xSyukkinMarumeTani))
        xUpdateOuenZitenpo(9) = xUpdateOuenZitenpo(9) + (xOuenZitenpo(9) / (60 / xSyukkinMarumeTani))
        xUpdateOuenZitenpo(10) = xUpdateOuenZitenpo(10) + (xOuenZitenpo(10) / (60 / xSyukkinMarumeTani))
    Next
    
    '■■■応援先店舗情報にて応援データを計算⇒[応援他店舗XXX]用データの取得
    For xIdx = 0 To UBound(xOuenData, 2)
        '応援先店舗情報
        Erase xMasterTanka()
        Select Case cfGetTankaJikan(apstrKigyoCd, xOuenData(4, xIdx), apstrNengaappi, "1", xMasterTanka)
        Case SQL_SUCCESS
        Case SQL_DATA_NONE, SQL_NG
            Call csPutLog("afOuensakiZinkenhi", "単価時間設定マスタの取得失敗", "Err_gap070")
        End Select
        '社員マスタ情報
        Select Case cfGetSyainMData(apstrNengaappi, apstrKigyoCd, xOuenData(4, xIdx), apstrShainCd, apstrYoubiKbn, xTanka)
        Case SQL_SUCCESS
        Case SQL_DATA_NONE, SQL_NG
            Call csPutLog("afOuensakiZinkenhi", "社員マスタの取得失敗", "Err_gap070")
        End Select

        '基本単価(0でない場合)
        If xTanka(PUB_SYA_BASETAN) <> 0 Then
            If CInt(xMasterTanka(PUB_TAN_BASEUPKBN, 0)) = 0 Then 'UP額
                xTanka(PUB_SYA_BASETAN) = CCur(xTanka(PUB_SYA_BASETAN)) + CCur(xMasterTanka(PUB_TAN_BASEUP, 0))
            Else    'UP率
                xTanka(PUB_SYA_BASETAN) = CCur(xTanka(PUB_SYA_BASETAN)) * (1 + CCur(xMasterTanka(PUB_TAN_BASEUP, 0)))
            End If
        End If
        
        If (CInt(xMasterTanka(PUB_TAN_TOKUTANUP, 0)) = 1 And CInt(xTanka(PUB_SYA_TEKIYO)) = 0) Or CInt(xTanka(PUB_SYA_TEKIYO)) = 1 Then
        '単価1～4UP適用時
            For xIdx2 = 0 To 3
                If xTanka(PUB_SYA_TANKA1 + xIdx2) <> 0 Then
                    If CInt(xMasterTanka(PUB_TAN_BASEUPKBN, 0)) = 0 Then 'UP額
                        xTanka(PUB_SYA_TANKA1 + xIdx2) = CCur(xTanka(PUB_SYA_TANKA1 + xIdx2)) + CCur(xMasterTanka(PUB_TAN_BASEUP, 0))
                    Else    'UP率
                        xTanka(PUB_SYA_TANKA1 + xIdx2) = CCur(xTanka(PUB_SYA_TANKA1 + xIdx2)) * (1 + CCur(xMasterTanka(PUB_TAN_BASEUP, 0)))
                    End If
                End If
            Next
        End If
            
        ReDim xaryUp(20)
        For xIdx2 = 0 To 3
            xaryUp(xIdx2 * 3 + 1) = xMasterTanka(0 + xIdx2, 0)   '単価開始時間
            xaryUp(xIdx2 * 3 + 2) = xMasterTanka(9 + xIdx2, 0)   '単価UP
            xaryUp(xIdx2 * 3 + 3) = xMasterTanka(15 + xIdx2, 0)  '単価UP区分
        Next
        xaryUp(0) = xMasterTanka(PUB_TAN_TEKIYO, 0)      '適用区分
        xaryUp(13) = xMasterTanka(PUB_TAN_ZANUP, 0)      '残業UP
        xaryUp(14) = xMasterTanka(PUB_TAN_ZANUPKBN, 0)   '残業UP区分
        xaryUp(15) = xMasterTanka(PUB_TAN_DATEFROM, 0)   '特殊FROM
        xaryUp(16) = xMasterTanka(PUB_TAN_DATETO, 0)     '特殊TO
        xaryUp(17) = xMasterTanka(PUB_TAN_SINYA1, 0)     '深夜区分1
        xaryUp(18) = xMasterTanka(PUB_TAN_SINYA2, 0)     '深夜区分2
        xaryUp(19) = xMasterTanka(PUB_TAN_SINYA3, 0)     '深夜区分3
        xaryUp(20) = xMasterTanka(PUB_TAN_SINYA4, 0)     '深夜区分4
    
        xTankaSettei(0, 0) = ""          '残業時間帯
        xTankaSettei(1, 0) = xaryUp(1)   '単価1時間帯
        xTankaSettei(2, 0) = xaryUp(4)   '単価2時間帯
        xTankaSettei(3, 0) = xaryUp(7)   '単価3時間帯
        xTankaSettei(4, 0) = xaryUp(10)  '単価4時間帯
        
        '基本時間帯はクリアしておく⇒時間外の人件費が計算されなくなるため
        xTanka(6) = "00:00"
        xTanka(7) = "00:00"
    
        If CInt(xaryUp(14)) = 1 Then
            xTankaSettei(0, 1) = xTanka(0) * xaryUp(13)  '残業単価
        Else
            If CCur(xTanka(0)) = 0 Then
                xTankaSettei(0, 1) = 0                    '残業単価
            Else
                xTankaSettei(0, 1) = xaryUp(13)           '残業単価
            End If
        End If
        '基本単価の設定があり、単価1～4が"0"の場合、時間帯ごとのUP率／金額を反映
        If xTanka(0) <> 0 And xTanka(1) = 0 And xTanka(2) = 0 And xTanka(3) = 0 And xTanka(4) = 0 Then
            For xIdx2 = 0 To 3
                If CInt(xMasterTanka(PUB_TAN_TAN1UPKBN + xIdx2, 0)) = 0 Then 'UP額
                    xTankaSettei(1 + xIdx2, 1) = CCur(xTanka(0)) + CCur(xMasterTanka(PUB_TAN_TAN1UP + xIdx2, 0))
                Else    'UP率
                    xTankaSettei(1 + xIdx2, 1) = CCur(xTanka(0)) * (1 + CCur(xMasterTanka(PUB_TAN_TAN1UP + xIdx2, 0)))
                End If
            Next
        Else
            xTankaSettei(1, 1) = xTanka(1)   '単価1
            xTankaSettei(2, 1) = xTanka(2)   '単価2
            xTankaSettei(3, 1) = xTanka(3)   '単価3
            xTankaSettei(4, 1) = xTanka(4)   '単価4
        End If

        '勤怠（出退勤・休憩）セット
        For xIdx2 = 0 To 7
            xTime(xIdx2) = ""
        Next
        xTime(0) = xOuenData(0, xIdx)
        xTime(1) = xOuenData(1, xIdx)
        xTime(2) = xOuenData(5, xIdx)
        xTime(3) = xOuenData(6, xIdx)
        xTime(4) = xOuenData(7, xIdx)
        xTime(5) = xOuenData(8, xIdx)
        xTime(6) = xOuenData(9, xIdx)
        xTime(7) = xOuenData(10, xIdx)
        
        For xIdx2 = 0 To 10
            xOuenTatenpo(xIdx2) = 0 '初期化
        Next
        Call afOuensakiZinkenhiSub(xSyukkinMarumeTani, xTime, xOuenData(2, xIdx), xOuenData(3, xIdx), xTanka, xaryUp, xTankaSettei, xOuenTatenpo)
    
        xOuenTatenpo(0) = xOuenTatenpo(0) / (60 / xSyukkinMarumeTani)
        xOuenTatenpo(1) = xOuenTatenpo(1) / (60 / xSyukkinMarumeTani)
        xOuenTatenpo(2) = xOuenTatenpo(2) / (60 / xSyukkinMarumeTani)
        xOuenTatenpo(3) = xOuenTatenpo(3) / (60 / xSyukkinMarumeTani)
        xOuenTatenpo(4) = xOuenTatenpo(4) / (60 / xSyukkinMarumeTani)
        xOuenTatenpo(5) = xOuenTatenpo(5) / (60 / xSyukkinMarumeTani)
        xOuenTatenpo(6) = xOuenTatenpo(6) / (60 / xSyukkinMarumeTani)
        xOuenTatenpo(7) = xOuenTatenpo(7) / (60 / xSyukkinMarumeTani)
        xOuenTatenpo(8) = xOuenTatenpo(8) / (60 / xSyukkinMarumeTani)
        xOuenTatenpo(9) = xOuenTatenpo(9) / (60 / xSyukkinMarumeTani)
        xOuenTatenpo(10) = xOuenTatenpo(10) / (60 / xSyukkinMarumeTani)
        
        '金額端数処理
        If xMarume = 0 Then
            If xHasu = 0 And CCur(xOuenTatenpo(0)) <> 0 Then         '切上
                xOuenTatenpo(0) = fRoundUp(xOuenTatenpo(0), 0)
            ElseIf xHasu = 1 And CCur(xOuenTatenpo(0)) <> 0 Then      '切捨
                xOuenTatenpo(0) = fRoundDown(xOuenTatenpo(0), 0)
            ElseIf xHasu = 2 And CCur(xOuenTatenpo(0)) <> 0 Then     '四捨五入
                xOuenTatenpo(0) = fRound2(xOuenTatenpo(0), 0)
            End If
        End If
        
        xUpdateOuenTatenpo(0) = xUpdateOuenTatenpo(0) + xOuenTatenpo(0)
        xUpdateOuenTatenpo(1) = xUpdateOuenTatenpo(1) + xOuenTatenpo(1)
        xUpdateOuenTatenpo(2) = xUpdateOuenTatenpo(2) + xOuenTatenpo(2)
        xUpdateOuenTatenpo(3) = xUpdateOuenTatenpo(3) + xOuenTatenpo(3)
        xUpdateOuenTatenpo(4) = xUpdateOuenTatenpo(4) + xOuenTatenpo(4)
        xUpdateOuenTatenpo(5) = xUpdateOuenTatenpo(5) + xOuenTatenpo(5)
        xUpdateOuenTatenpo(6) = xUpdateOuenTatenpo(6) + xOuenTatenpo(6)
        xUpdateOuenTatenpo(7) = xUpdateOuenTatenpo(7) + xOuenTatenpo(7)
        xUpdateOuenTatenpo(8) = xUpdateOuenTatenpo(8) + xOuenTatenpo(8)
        xUpdateOuenTatenpo(9) = xUpdateOuenTatenpo(9) + xOuenTatenpo(9)
        xUpdateOuenTatenpo(10) = xUpdateOuenTatenpo(10) + xOuenTatenpo(10)
        
        xSql = ""
        xSql = xSql & "UPDATE B_応援F SET "
        xSql = xSql & " 単価1時間 = " & xOuenTatenpo(1)
        xSql = xSql & ",単価2時間 = " & xOuenTatenpo(2)
        xSql = xSql & ",単価3時間 = " & xOuenTatenpo(3)
        xSql = xSql & ",単価4時間 = " & xOuenTatenpo(4)
        xSql = xSql & ",残業時間 = " & xOuenTatenpo(5) + xOuenTatenpo(6) + xOuenTatenpo(7) + xOuenTatenpo(8)
        If CInt(aparyTanka(PUB_SYA_KYUKBN)) <> 1 Then '日給者は外す
            xSql = xSql & ",人件費 = " & xOuenTatenpo(0) & " "
        End If
        xSql = xSql & "WHERE 企業CD=" & apstrKigyoCd & " AND 社員CD=" & apstrShainCd
        xSql = xSql & "  AND 年月日='" & apstrNengaappi & "' AND 応援開始時間='" & xTime(0) & "' "
        
        adoConn.Execute xSql, xCnt
    Next

    xSql = ""
    xSql = xSql & "INSERT INTO B_勤怠人件費F ("
    xSql = xSql & "企業CD,社員CD,年月日,"
    If CInt(aparyTanka(PUB_SYA_KYUKBN)) <> 1 Then '日給者は外す
        xSql = xSql & "勤怠自店舗人件費,応援自店舗人件費,応援他店舗人件費,"
    End If
    xSql = xSql & "勤怠自店舗単価1時間,応援自店舗単価1時間,応援他店舗単価1時間,"
    xSql = xSql & "勤怠自店舗単価2時間,応援自店舗単価2時間,応援他店舗単価2時間,"
    xSql = xSql & "勤怠自店舗単価3時間,応援自店舗単価3時間,応援他店舗単価3時間,"
    xSql = xSql & "勤怠自店舗単価4時間,応援自店舗単価4時間,応援他店舗単価4時間,"
    xSql = xSql & "勤怠自店舗単価1残業時間,応援自店舗単価1残業時間,応援他店舗単価1残業時間,"
    xSql = xSql & "勤怠自店舗単価2残業時間,応援自店舗単価2残業時間,応援他店舗単価2残業時間,"
    xSql = xSql & "勤怠自店舗単価3残業時間,応援自店舗単価3残業時間,応援他店舗単価3残業時間,"
    xSql = xSql & "勤怠自店舗単価4残業時間,応援自店舗単価4残業時間,応援他店舗単価4残業時間,"
    xSql = xSql & "勤怠自店舗深夜時間,応援自店舗深夜時間,応援他店舗深夜時間,"
    xSql = xSql & "勤怠自店舗深夜残業時間,応援自店舗深夜残業時間,応援他店舗深夜残業時間,ﾕｰｻﾞID,更新日付) "
    xSql = xSql & "SELECT " & apstrKigyoCd & "," & apstrShainCd & ",'" & apstrNengaappi & "',"
    If CInt(aparyTanka(PUB_SYA_KYUKBN)) <> 1 Then '日給者は外す
        xSql = xSql & xUpdateKintaiZitenpo(0) & "," & xUpdateOuenZitenpo(0) & "," & xUpdateOuenTatenpo(0) & ","
    End If
    xSql = xSql & xUpdateKintaiZitenpo(1) & "," & xUpdateOuenZitenpo(1) & "," & xUpdateOuenTatenpo(1) & ","
    xSql = xSql & xUpdateKintaiZitenpo(2) & "," & xUpdateOuenZitenpo(2) & "," & xUpdateOuenTatenpo(2) & ","
    xSql = xSql & xUpdateKintaiZitenpo(3) & "," & xUpdateOuenZitenpo(3) & "," & xUpdateOuenTatenpo(3) & ","
    xSql = xSql & xUpdateKintaiZitenpo(4) & "," & xUpdateOuenZitenpo(4) & "," & xUpdateOuenTatenpo(4) & ","
    xSql = xSql & xUpdateKintaiZitenpo(5) & "," & xUpdateOuenZitenpo(5) & "," & xUpdateOuenTatenpo(5) & ","
    xSql = xSql & xUpdateKintaiZitenpo(6) & "," & xUpdateOuenZitenpo(6) & "," & xUpdateOuenTatenpo(6) & ","
    xSql = xSql & xUpdateKintaiZitenpo(7) & "," & xUpdateOuenZitenpo(7) & "," & xUpdateOuenTatenpo(7) & ","
    xSql = xSql & xUpdateKintaiZitenpo(8) & "," & xUpdateOuenZitenpo(8) & "," & xUpdateOuenTatenpo(8) & ","
    xSql = xSql & xUpdateKintaiZitenpo(9) & "," & xUpdateOuenZitenpo(9) & "," & xUpdateOuenTatenpo(9) & ","
    xSql = xSql & xUpdateKintaiZitenpo(10) & "," & xUpdateOuenZitenpo(10) & "," & xUpdateOuenTatenpo(10) & ","
    xSql = xSql & "'GAP070','" & xStartTime & "' "
    xSql = xSql & "FROM B_勤怠F "
    xSql = xSql & "WHERE 企業CD=" & apstrKigyoCd & " AND 社員CD=" & apstrShainCd & " AND 年月日='" & apstrNengaappi & "' "
    
    adoConn.Execute xSql, xCnt
    
    xSql = ""
    xSql = xSql & "UPDATE B_勤怠F SET "
    xSql = xSql & " 単価1時間 = B_勤怠人件費F.勤怠自店舗単価1時間 - B_勤怠人件費F.応援自店舗単価1時間 + B_勤怠人件費F.応援他店舗単価1時間 "
    xSql = xSql & ",単価2時間 = B_勤怠人件費F.勤怠自店舗単価2時間 - B_勤怠人件費F.応援自店舗単価2時間 + B_勤怠人件費F.応援他店舗単価2時間 "
    xSql = xSql & ",単価3時間 = B_勤怠人件費F.勤怠自店舗単価3時間 - B_勤怠人件費F.応援自店舗単価3時間 + B_勤怠人件費F.応援他店舗単価3時間 "
    xSql = xSql & ",単価4時間 = B_勤怠人件費F.勤怠自店舗単価4時間 - B_勤怠人件費F.応援自店舗単価4時間 + B_勤怠人件費F.応援他店舗単価4時間 "
    xSql = xSql & ",単価1残業時間 = B_勤怠人件費F.勤怠自店舗単価1残業時間 - B_勤怠人件費F.応援自店舗単価1残業時間 + B_勤怠人件費F.応援他店舗単価1残業時間 "
    xSql = xSql & ",単価2残業時間 = B_勤怠人件費F.勤怠自店舗単価2残業時間 - B_勤怠人件費F.応援自店舗単価2残業時間 + B_勤怠人件費F.応援他店舗単価2残業時間 "
    xSql = xSql & ",単価3残業時間 = B_勤怠人件費F.勤怠自店舗単価3残業時間 - B_勤怠人件費F.応援自店舗単価3残業時間 + B_勤怠人件費F.応援他店舗単価3残業時間 "
    xSql = xSql & ",単価4残業時間 = B_勤怠人件費F.勤怠自店舗単価4残業時間 - B_勤怠人件費F.応援自店舗単価4残業時間 + B_勤怠人件費F.応援他店舗単価4残業時間 "
    xSql = xSql & ",残業時間 = B_勤怠人件費F.勤怠自店舗単価1残業時間 + B_勤怠人件費F.勤怠自店舗単価2残業時間 + B_勤怠人件費F.勤怠自店舗単価3残業時間 + B_勤怠人件費F.勤怠自店舗単価4残業時間"
    xSql = xSql & ",深夜時間 = B_勤怠人件費F.勤怠自店舗深夜時間 - B_勤怠人件費F.応援自店舗深夜時間 + B_勤怠人件費F.応援他店舗深夜時間 "
    xSql = xSql & ",深夜残業時間 = B_勤怠人件費F.勤怠自店舗深夜残業時間 - B_勤怠人件費F.応援自店舗深夜残業時間 + B_勤怠人件費F.応援他店舗深夜残業時間 "
    If CInt(aparyTanka(PUB_SYA_KYUKBN)) <> 1 Then '日給者は外す
        xSql = xSql & ",人件費 = B_勤怠人件費F.勤怠自店舗人件費 - B_勤怠人件費F.応援自店舗人件費 + B_勤怠人件費F.応援他店舗人件費 "
    End If
    xSql = xSql & "FROM B_勤怠人件費F "
    xSql = xSql & "WHERE B_勤怠F.企業CD=" & apstrKigyoCd & " AND B_勤怠F.社員CD=" & apstrShainCd & " AND B_勤怠F.年月日='" & apstrNengaappi & "' "
    xSql = xSql & "AND B_勤怠F.企業CD = B_勤怠人件費F.企業CD AND B_勤怠F.社員CD = B_勤怠人件費F.社員CD AND B_勤怠F.年月日 = B_勤怠人件費F.年月日"
    
    adoConn.Execute xSql, xCnt

    afOuensakiZinkenhi = True
    Exit Function
'*------------------*
'*   異常終了処理   *
'*------------------*
ErrorHandler:
    If dbErrDescription = "" Then
        dbErrDescription = Replace(Err.Description, "'", "")
    End If
    aglngErrorNumber = Err.Number
    Call csPutLog("afOuensakiZinkenhi", Err.Description, "Err_gap070")
    
    On Error GoTo 0

End Function

Private Sub afOuensakiZinkenhiSub(ByVal apintSyukkinMarumeTani As Integer, ByRef apstrTime() As String, ByRef apstrKintaiShukkin As String, ByRef apstrKintaiTaikin As String _
                                , ByRef apstrTanka() As String, ByRef aparyUpTanka() As Variant, ByRef apstrTankaSettei() As String, ByRef apUpdateOuen() As Currency)
'************************************************************************
'*  関数名　　: Private Sub afOuensakiZinkenhiSub()
'*  機能概要　: afOuensakiZinkenhiのサブ関数「時間集計」
'*  引数　　　: apintSyukkinMarumeTani  ：出勤まるめ単位(1,10,15分など)
'*      　　　: apstrTime               ：応援時間(0:出勤時間,1:退勤時間,2:休憩1開始,3:休憩1終了,4:休憩2開始,5:休憩2終了,6:休憩3開始,7:休憩3終了)
'*      　　　: apstrKintaiShukkin      ：勤怠出勤時間
'*      　　　: apstrKintaiTaikin       ：勤怠出勤時間
'*      　　　: apstrTanka              ：社員マスタ情報(0:(新)基本単価,1:(新)単価1,2:(新)単価2,3:(新)単価1,4:(新)単価4,5:基本勤務時間X,6:基本開始時間X,7:基本終了時間X)
'*      　　　:                         ：              (8:(新)日給,9:(新)単価UP適用区分,10:給与区分,11:社員区分,12:出退勤管理区分)
'*      　　　: aparyUpTanka            ：単価(0:(新)基本単価,1:(新)単価1,2:(新)単価2,3:(新)単価1,4:(新)単価4,5:基本勤務時間X)
'*      　　　: apstrTankaSettei        ：時間帯＆単価(X,0)(0:"",1:単価1開始時間,2:単価2開始時間,3:単価3開始時間,4:単価4開始時間)
'*      　　　:                         ：            (X,1)(0:残業単価,1:単価1,2:単価2,3:単価3,4:単価4)※計算後値
'*  戻り値    : apUpdateOuen             :人件費F更新情報(0:人件費,1:単価1時間,2:単価2時間,3:単価3時間,4:単価4時間)
'*            :                          :               (5:単価1残業時間,6:単価2残業時間,7:単価3残業時間,8:単価4残業時間,9:深夜時間,10:深夜残業時間)
'*  備考　　　:
'*  更新履歴  : 2011/09/09 Rev 11.9.9 勤怠応援先人件費対応 by M.Iiduka
'************************************************************************
Dim xIdx As Integer
Dim xTimeTblResult() As Currency   'ﾀｲﾑﾃｰﾌﾞﾙ（0:単価時間帯,1:計算時間,2:勤務時間,3:残業時間）
Dim xTimeResult As Currency        '労働時間
Dim xJinkenhiResult As Currency    '人件費

    '所属店舗情報にて人件費計算
    ReDim xTimeTblResult(60 / apintSyukkinMarumeTani * 24 - 1, 6) 'ﾀｲﾑﾃｰﾌﾞﾙ初期化
    Call csGetTimeKeihi(apstrTime(0), apstrTime(1), apstrTime(2), apstrTime(3), apstrTime(4), apstrTime(5), apstrTime(6), apstrTime(7) _
                        , apstrKintaiShukkin, apstrKintaiTaikin, apstrTanka(6), apstrTanka(7), apstrTankaSettei(), apstrTanka(5), xTimeResult, xJinkenhiResult, xTimeTblResult)
    
    For xIdx = 0 To UBound(xTimeTblResult, 1)
        If CInt(xTimeTblResult(xIdx, 1)) = 1 And CInt(xTimeTblResult(xIdx, 2)) = 1 Then
            apUpdateOuen(0) = apUpdateOuen(0) + xTimeTblResult(xIdx, 5) '人件費
            If CInt(xTimeTblResult(xIdx, 0)) = 1 Then
                apUpdateOuen(1) = apUpdateOuen(1) + 1 '単価1時間
                
                If CInt(aparyUpTanka(17)) = 1 Then '■■■深夜か？
                    apUpdateOuen(9) = apUpdateOuen(9) + 1 '深夜時間
                End If
                
                If CInt(xTimeTblResult(xIdx, 3)) = 1 Then '■■■残業か？
                    apUpdateOuen(5) = apUpdateOuen(5) + 1 '単価1残業時間
                    If CInt(aparyUpTanka(17)) = 1 Then '■■■深夜か？
                        apUpdateOuen(10) = apUpdateOuen(10) + 1 '深夜残業時間
                    End If
                End If
            End If
            If CInt(xTimeTblResult(xIdx, 0)) = 2 Then
                apUpdateOuen(2) = apUpdateOuen(2) + 1 '単価2時間
                
                If CInt(aparyUpTanka(18)) = 1 Then '■■■深夜か？
                    apUpdateOuen(9) = apUpdateOuen(9) + 1 '深夜時間
                End If
                
                If CInt(xTimeTblResult(xIdx, 3)) = 1 Then '■■■残業か？
                    apUpdateOuen(6) = apUpdateOuen(6) + 1 '単価2残業時間
                    If CInt(aparyUpTanka(18)) = 1 Then '■■■深夜か？
                        apUpdateOuen(10) = apUpdateOuen(10) + 1 '深夜残業時間
                    End If
                End If
            End If
            If CInt(xTimeTblResult(xIdx, 0)) = 3 Then
                apUpdateOuen(3) = apUpdateOuen(3) + 1 '単価3時間
                
                If CInt(aparyUpTanka(19)) = 1 Then '■■■深夜か？
                    apUpdateOuen(9) = apUpdateOuen(9) + 1 '深夜時間
                End If
                
                If CInt(xTimeTblResult(xIdx, 3)) = 1 Then '■■■残業か？
                    apUpdateOuen(7) = apUpdateOuen(7) + 1 '単価3残業時間
                    If CInt(aparyUpTanka(19)) = 1 Then '■■■深夜か？
                        apUpdateOuen(10) = apUpdateOuen(10) + 1 '深夜残業時間
                    End If
                End If
            End If
            If CInt(xTimeTblResult(xIdx, 0)) = 4 Then
                apUpdateOuen(4) = apUpdateOuen(4) + 1 '単価4時間
                
                If CInt(aparyUpTanka(20)) = 1 Then '■■■深夜か？
                    apUpdateOuen(9) = apUpdateOuen(9) + 1 '深夜時間
                End If
                
                If CInt(xTimeTblResult(xIdx, 3)) = 1 Then '■■■残業か？
                    apUpdateOuen(8) = apUpdateOuen(8) + 1 '単価4残業時間
                    If CInt(aparyUpTanka(20)) = 1 Then '■■■深夜か？
                        apUpdateOuen(10) = apUpdateOuen(10) + 1 '深夜残業時間
                    End If
                End If
            End If
            
        End If
    Next

    Exit Sub
'*------------------*
'*   異常終了処理   *
'*------------------*
ErrorHandler:
    If dbErrDescription = "" Then
        dbErrDescription = Replace(Err.Description, "'", "")
    End If
    aglngErrorNumber = Err.Number
    Call csPutLog("afOuensakiZinkenhiSub", Err.Description, "Err_gap070")
    
    On Error GoTo 0

End Sub

Private Function afInsertErrorF(pKoushinDataTbl() As String, j As Integer, xMaxFld As Integer)
'************************************************************************
'*  関数名　　: Public Sub afInsertErrorF()
'*  版数　　　: 001
'*  機能概要　: B_勤怠ｴﾗｰFに登録
'*  引数　　　: pKoushinDataTbl　CSVﾃﾞｰﾀ格納配列
'*      　　　: j                CSVｲﾝﾃﾞｯｸｽ
'*      　　　: xMaxFld          フィールド数
'*  戻り値　　: true 成功  false 異常
'*  備考　　　:
'*  更新履歴　: 2009/01/13 Rev 9.1.13 新規作成  by 大庭
'************************************************************************
Dim xSql As String
Dim xResult As Integer
Dim xKintaiData() As String
Dim i As Integer

On Error GoTo ErrorHandler

    afInsertErrorF = False
    
    '更新日付の新しいデータがDBにあれば、なにもしない
    xSql = "DELETE FROM B_勤怠ｴﾗｰF "
    xSql = xSql & " WHERE 企業CD = " & pKoushinDataTbl(0, j)
    xSql = xSql & "   AND 社員CD = " & pKoushinDataTbl(1, j)
    xSql = xSql & "   AND 年月日 = '" & pKoushinDataTbl(2, j) & "'"
    xSql = xSql & "   AND 更新日付 < '" & pKoushinDataTbl(xMaxFld - 1, j) & "'"
    xSql = xSql & "   AND 入力店舗CD = " & pKoushinDataTbl(42, j)
    
    adoConn.Execute xSql, xResult

    xSql = "SELECT 企業CD FROM B_勤怠ｴﾗｰF "
    xSql = xSql & " WHERE 企業CD = " & pKoushinDataTbl(0, j)
    xSql = xSql & "   AND 社員CD = " & pKoushinDataTbl(1, j)
    xSql = xSql & "   AND 年月日 = '" & pKoushinDataTbl(2, j) & "'"
    xSql = xSql & "   AND 入力店舗CD = " & pKoushinDataTbl(42, j)
    
    adoConn.Execute xSql, xResult

    If xResult = 0 Then
        
        xSql = "INSERT INTO B_勤怠ｴﾗｰF (" & _
                "企業CD,社員CD,年月日,店舗CD,部署CD,勤務区分," & _
                "打刻出勤時間,打刻退勤時間,打刻休憩1開始時間,打刻休憩1終了時間," & _
                "打刻休憩2開始時間,打刻休憩2終了時間,打刻休憩3開始時間,打刻休憩3終了時間," & _
                "出勤時間,退勤時間,休憩1開始時間,休憩1終了時間," & _
                "休憩2開始時間,休憩2終了時間,休憩3開始時間,休憩3終了時間," & _
                "実労働時間,単価1時間,単価2時間,単価3時間,単価4時間," & _
                "休憩1時間,休憩2時間,休憩3時間," & _
                "残業時間,単価1残業時間,単価2残業時間,単価3残業時間,単価4残業時間," & _
                "普通残業時間,深夜時間,深夜残業時間,休出残業時間,早出時間,遅刻時間,早退時間," & _
                "入力店舗CD,応援ﾌﾗｸﾞ,人件費,ｶｳﾝﾄ1,ｶｳﾝﾄ2,ｶｳﾝﾄ3,備考," & _
                "ﾕｰｻﾞID,更新日付,確認ﾕｰｻﾞID,確認更新日付) " & _
                "VALUES(" & _
                ""
         xSql = xSql & _
             pKoushinDataTbl(0, j) & "," & pKoushinDataTbl(1, j) & ",'" & pKoushinDataTbl(2, j) & "'," & _
             pKoushinDataTbl(3, j) & "," & pKoushinDataTbl(4, j) & "," & pKoushinDataTbl(5, j) & ",'"
             
         For i = 6 To 18 Step 2
            xSql = xSql & pKoushinDataTbl(i, j) & "','" & pKoushinDataTbl(i + 1, j) & "','"
         Next
        
         xSql = xSql & _
             pKoushinDataTbl(20, j) & "','" & pKoushinDataTbl(21, j) & "'"
         
         For i = 22 To 47
            xSql = xSql & "," & IIf(pKoushinDataTbl(i, j) = "", 0, pKoushinDataTbl(i, j))
         Next
             
         xSql = xSql & ",'" & _
             pKoushinDataTbl(xMaxFld - 3, j) & "','" & _
             pKoushinDataTbl(xMaxFld - 2, j) & "','" & pKoushinDataTbl(xMaxFld - 1, j) & "'," & _
             "'GAP070','" & xStartTime & "')"
         
         '勤怠ｴﾗｰF INSERT実行
         adoConn.Execute xSql, xResult
    End If

    afInsertErrorF = True
    
    Exit Function
'*------------------*
'*   異常終了処理   *
'*------------------*
ErrorHandler:
    If dbErrDescription = "" Then
        dbErrDescription = Replace(Err.Description, "'", "")
    End If
    aglngErrorNumber = Err.Number
    Call csPutLog("afInsertErrorF", Err.Description, "Err_gap070")
    
    On Error GoTo 0
End Function

Private Function afGetAllImportData(pKoushinDataTbl() As String, j As Integer, xAllImportData() As String)
'************************************************************************
'*  関数名　　: Public Sub afGetAllImportData()
'*  版数　　　: 001
'*  機能概要　: 該当社員、年月日の取込ﾃﾞｰﾀを取得
'*  引数　　　: pKoushinDataTbl         CSVﾃﾞｰﾀ格納配列
'*      　　　: j                       CSVｲﾝﾃﾞｯｸｽ
'*      　　　: xMaxFld                 フィールド数
'*      　　　: xAllImportData(out)     取得データ
'*  戻り値　　: true 成功  false 異常
'*  備考　　　:
'*  更新履歴　: 2009/01/13 Rev 9.1.13 新規作成  by 大庭
'************************************************************************
Dim xSql As String

    afGetAllImportData = False
    
    xSql = "SELECT 店舗CD,入力店舗CD,出勤時間,退勤時間,"
    xSql = xSql & " 休憩1開始時間,休憩1終了時間,休憩2開始時間,休憩2終了時間,休憩3開始時間,休憩3終了時間,更新日付 "
    xSql = xSql & ",CASE WHEN 出勤時間<'" & CngTime & "' THEN 1 ELSE 0 END as 日付またぎﾌﾗｸﾞ"
    xSql = xSql & " FROM B_勤怠ｴﾗｰF"
    xSql = xSql & " WHERE 企業CD = " & pKoushinDataTbl(0, j)
    xSql = xSql & "   AND 社員CD = " & pKoushinDataTbl(1, j)
    xSql = xSql & "   AND 年月日 = '" & pKoushinDataTbl(2, j) & "'"
    xSql = xSql & " ORDER BY 日付またぎﾌﾗｸﾞ,出勤時間,退勤時間"
    
    Select Case cDaoSel2Mem(xSql, xAllImportData())
    Case SQL_NG
        GoTo ErrorHandler
    Case SQL_DATA_NONE
        dbErrDescription = "B_勤怠ｴﾗｰFﾃﾞｰﾀなし"
        GoTo ErrorHandler
    Case SQL_SUCCESS
    End Select
    
    afGetAllImportData = True

    Exit Function
'*------------------*
'*   異常終了処理   *
'*------------------*
ErrorHandler:
    If dbErrDescription = "" Then
        dbErrDescription = Replace(Err.Description, "'", "")
    End If
    aglngErrorNumber = Err.Number
    Call csPutLog("afGetAllImportData", Err.Description, "Err_gap070")
    
    On Error GoTo 0
End Function

Private Function afJudgeImport(pKoushinDataTbl() As String, j As Integer, xMaxFld As Integer, xAllImportData() As String)
'************************************************************************
'*  関数名　　: Public Sub afJudgeImport()
'*  版数　　　: 001
'*  機能概要　: 取り込める勤怠ﾃﾞｰﾀか判定→B_勤怠F登録・更新
'*  引数　　　: pKoushinDataTbl         CSVﾃﾞｰﾀ格納配列
'*      　　　: j                       CSVｲﾝﾃﾞｯｸｽ
'*      　　　: xMaxFld                 フィールド数
'*      　　　: xAllImportData　　　    該当社員、年月日の全取込ﾃﾞｰﾀ
'*  戻り値　　: true 成功  false 異常
'*  備考　　　:
'*  更新履歴　: 2009/01/13 Rev 9.1.13 新規作成  by 大庭
'*  更新履歴　: 2011/09/29 Rev 11.9.9 時間重複チェック修正(00:00跨ぐ場合の判定不十分)  by 飯塚
'************************************************************************
Dim xSql As String
Dim xTemp() As String
Dim xIdx As Integer
Dim xCnt As Integer
Dim xRestCnt As Integer
Dim xRestIdx As Integer
Dim xErrorFlg As Integer
Dim xRest(5) As String
Dim xSyukinTime As String
Dim xTaikinTime As String
Dim xDakokuSyukin As String
Dim xDakokuTaikin As String
Dim xShukkinSta1 As String
Dim xTaikinSta1 As String
Dim xShukkinSta2 As String
Dim xTaikinSta2 As String

On Error GoTo ErrorHandler
    
    afJudgeImport = False
    
    '取込以外で更新されていれば、更新対象外
    xSql = "SELECT 企業CD from B_勤怠F"
    xSql = xSql & " WHERE 企業CD = " & pKoushinDataTbl(0, j)
    xSql = xSql & "   AND 社員CD = " & pKoushinDataTbl(1, j)
    xSql = xSql & "   AND 年月日 = '" & pKoushinDataTbl(2, j) & "'"
    xSql = xSql & "   AND ﾕｰｻﾞID <> 'GAP070' AND ﾕｰｻﾞID <> 'TBP220'"
    Select Case cDaoSel2Mem(xSql, xTemp())
    Case SQL_NG
        GoTo ErrorHandler
    Case SQL_DATA_NONE
    Case SQL_SUCCESS
        afJudgeImport = True
        Exit Function
    End Select
    
    xSql = "SELECT 企業CD from B_応援F"
    xSql = xSql & " WHERE 企業CD = " & pKoushinDataTbl(0, j)
    xSql = xSql & "   AND 社員CD = " & pKoushinDataTbl(1, j)
    xSql = xSql & "   AND 年月日 = '" & pKoushinDataTbl(2, j) & "'"
    xSql = xSql & "   AND ﾕｰｻﾞID <> 'GAP070'"
    Select Case cDaoSel2Mem(xSql, xTemp())
    Case SQL_NG
        GoTo ErrorHandler
    Case SQL_DATA_NONE
    Case SQL_SUCCESS
        afJudgeImport = True
        Exit Function
    End Select
    
    If UBound(xAllImportData, 2) <> 0 Then
    '★ﾃﾞｰﾀが複数ある場合
    
        'ｴﾗｰ判定
        xErrorFlg = 0
        xRestCnt = 0
        For xIdx = 0 To UBound(xAllImportData, 2)
            
            '出勤・退勤時間が入っていないデータがないか
            If xAllImportData(2, xIdx) = "" Or xAllImportData(3, xIdx) = "" Then
                xErrorFlg = 1
                Exit For
            End If
            
            '時間が重複していないか（前店の退勤時間が後店の出勤時間より前か）
            If xIdx < UBound(xAllImportData, 2) Then
                '出勤・退勤時間が入っていないデータがないか(比較データもチェック by yamamura 2011/11/13)
                If xAllImportData(2, xIdx + 1) = "" Or xAllImportData(3, xIdx + 1) = "" Then
                    xErrorFlg = 1
                    Exit For
                End If
                If CngTime < xAllImportData(3, xIdx) And CngTime > xAllImportData(2, xIdx + 1) Then  '0時をまたぐ場合
                    If xAllImportData(3, xIdx) < xAllImportData(2, xIdx + 1) Then
                        xErrorFlg = 1
                        Exit For
                    End If
                Else
                    If xAllImportData(3, xIdx) > xAllImportData(2, xIdx + 1) Then
                        xErrorFlg = 1
                        Exit For
                    End If
                End If
            End If
            '時間が重複していないか 追加⇒2011/09/29 by 飯塚
            If xIdx < UBound(xAllImportData, 2) Then
                '出退勤①の比較用変数作成(20:00～01:00の場合、20:00～25:00とする)
                If xAllImportData(2, xIdx) > xAllImportData(3, xIdx) Then
                    '出退勤②との比較用変数作成
                    xShukkinSta1 = xAllImportData(2, xIdx)
                    xTaikinSta1 = CStr(CLng(Mid(xAllImportData(3, xIdx), 1, 2)) + 24) & ":" & Mid(xAllImportData(3, xIdx), 4, 2)
                Else
                    '出退勤②との比較用変数作成
                    If xAllImportData(2, xIdx + 1) > xAllImportData(3, xIdx + 1) And xAllImportData(2, xIdx + 1) > "12:00" Then
                        '(出退勤②が日跨ぎ[20:00～06:00]の場合、出退勤①[01:00～02:00]⇒[25:00～26:00]とする)
                        xShukkinSta1 = CStr(CLng(Mid(xAllImportData(2, xIdx), 1, 2)) + 24) & ":" & Mid(xAllImportData(2, xIdx), 4, 2)
                        xTaikinSta1 = CStr(CLng(Mid(xAllImportData(3, xIdx), 1, 2)) + 24) & ":" & Mid(xAllImportData(3, xIdx), 4, 2)
                    Else
                        xShukkinSta1 = xAllImportData(2, xIdx)
                        xTaikinSta1 = xAllImportData(3, xIdx)
                    End If
                End If
                '出退勤②の比較用変数作成(20:00～01:00の場合、20:00～25:00とする)
                If xAllImportData(2, xIdx + 1) > xAllImportData(3, xIdx + 1) Then
                    xShukkinSta2 = xAllImportData(2, xIdx + 1)
                    xTaikinSta2 = CStr(CLng(Mid(xAllImportData(3, xIdx + 1), 1, 2)) + 24) & ":" & Mid(xAllImportData(3, xIdx + 1), 4, 2)
                Else
                    xShukkinSta2 = xAllImportData(2, xIdx + 1)
                    xTaikinSta2 = xAllImportData(3, xIdx + 1)
                End If
                
                '時間がかぶっていないか
                If (((xShukkinSta1 >= xShukkinSta2) And (xShukkinSta1 < xTaikinSta2)) Or _
                    ((xTaikinSta1 > xShukkinSta2) And (xTaikinSta1 <= xTaikinSta2)) Or _
                    ((xShukkinSta1 <= xShukkinSta2) And (xTaikinSta1 >= xTaikinSta2))) Then
                    xErrorFlg = 1
                    Exit For
                End If
            End If
            
            '最初の店舗の出勤時間から24h以上働いている場合NG
            If (xAllImportData(2, xIdx) > xAllImportData(3, xIdx)) Or (CngTime > xAllImportData(2, xIdx) And CngTime < xAllImportData(3, xIdx)) Then '日付切替時刻をまたぐ場合
               If xAllImportData(2, 0) < xAllImportData(3, xIdx) Then
                    xErrorFlg = 1
                    Exit For
                End If
            End If
            
            '休憩回数カウント
            For xRestIdx = 0 To 2
                If xAllImportData(4 + xRestIdx * 2, xIdx) <> "" Or xAllImportData(5 + xRestIdx * 2, xIdx) <> "" Then
                    If xRestCnt > 5 Then
                        xErrorFlg = 1  '休憩数オーバー
                        Exit For
                    End If
                    xRest(xRestCnt) = xAllImportData(4 + xRestIdx * 2, xIdx)
                    xRest(xRestCnt + 1) = xAllImportData(5 + xRestIdx * 2, xIdx)
                    xRestCnt = xRestCnt + 2
                Else
                    Exit For
                End If
            Next xRestIdx
            
            If xErrorFlg = 1 Then Exit For
            
            '勤怠応援区分=1（移動時間は休憩）で移動時間が発生している場合、休憩を一回加算
            If xIdx < UBound(xAllImportData, 2) Then
                If apOuenTaiou = 1 And xAllImportData(3, xIdx) <> xAllImportData(2, xIdx + 1) Then
                    If xRestCnt > 5 Then
                        xErrorFlg = 1  '休憩数オーバー
                        Exit For
                    End If
                    xRest(xRestCnt) = xAllImportData(3, xIdx)
                    xRest(xRestCnt + 1) = xAllImportData(2, xIdx + 1)
                    xRestCnt = xRestCnt + 2
                End If
            End If
            
            If xErrorFlg = 1 Then Exit For
            
        Next xIdx
        
        '打刻出勤時間、打刻退勤時間取得
        xSql = "select MIN(打刻出勤時間),MAX(打刻退勤時間) from B_勤怠ｴﾗｰF "
        xSql = xSql & " WHERE 企業CD = " & pKoushinDataTbl(0, j)
        xSql = xSql & "   AND 社員CD = " & pKoushinDataTbl(1, j)
        xSql = xSql & "   AND 年月日 = '" & pKoushinDataTbl(2, j) & "'"
        xSql = xSql & "   AND 打刻出勤時間<>'' and 打刻出勤時間 is not null"
        
        Select Case cDaoSel2Mem(xSql, xTemp())
        Case SQL_NG
            GoTo ErrorHandler
        Case SQL_DATA_NONE
            dbErrDescription = "B_勤怠ｴﾗｰFデータなし"
            GoTo ErrorHandler
        Case SQL_SUCCESS
            xDakokuSyukin = xTemp(0, 0)
            xDakokuTaikin = xTemp(1, 0)
        End Select

        If xErrorFlg = 0 Then
        'マージ成功
            
            pKoushinDataTbl(14, j) = xDakokuSyukin
            pKoushinDataTbl(15, j) = xDakokuTaikin
            pKoushinDataTbl(6, j) = xAllImportData(2, 0)
            pKoushinDataTbl(7, j) = xAllImportData(3, UBound(xAllImportData, 2))
            
            '勤怠F存在チェック
            xSql = "SELECT 企業CD FROM B_勤怠F "
            xSql = xSql & " WHERE 企業CD = " & pKoushinDataTbl(0, j)
            xSql = xSql & "   AND 社員CD = " & pKoushinDataTbl(1, j)
            xSql = xSql & "   AND 年月日 = '" & pKoushinDataTbl(2, j) & "'"
            
            adoConn.Execute xSql, xCnt
            
            If xCnt <> 0 Then
                xSql = "UPDATE B_勤怠F SET "
                xSql = xSql & " 出勤時間='" & xAllImportData(2, 0) & "'"
                xSql = xSql & ",退勤時間='" & xAllImportData(3, UBound(xAllImportData, 2)) & "'"
                xSql = xSql & ",休憩1開始時間='" & xRest(0) & "'"
                xSql = xSql & ",休憩1終了時間='" & xRest(1) & "'"
                xSql = xSql & ",休憩2開始時間='" & xRest(2) & "'"
                xSql = xSql & ",休憩2終了時間='" & xRest(3) & "'"
                xSql = xSql & ",休憩3開始時間='" & xRest(4) & "'"
                xSql = xSql & ",休憩3終了時間='" & xRest(5) & "'"
                xSql = xSql & ",打刻出勤時間='" & xDakokuSyukin & "'"
                xSql = xSql & ",打刻退勤時間='" & xDakokuTaikin & "'"
                xSql = xSql & ",更新日付='" & pKoushinDataTbl(xMaxFld - 1, j) & "'"
                xSql = xSql & " WHERE 企業CD = " & pKoushinDataTbl(0, j)
                xSql = xSql & "   AND 社員CD = " & pKoushinDataTbl(1, j)
                xSql = xSql & "   AND 年月日 = '" & pKoushinDataTbl(2, j) & "'"
            
                adoConn.Execute xSql, xCnt
            
            Else
                '基本的にはありえないはずだけど、勤怠Fが消されてる場合のためにINSERT
                xSql = "INSERT INTO B_勤怠F ("
                xSql = xSql & "企業CD,社員CD,年月日,店舗CD,部署CD,勤務区分,"
                xSql = xSql & "打刻出勤時間,打刻退勤時間,打刻休憩1開始時間,打刻休憩1終了時間,"
                xSql = xSql & "打刻休憩2開始時間,打刻休憩2終了時間,打刻休憩3開始時間,打刻休憩3終了時間,"
                xSql = xSql & "出勤時間,退勤時間,休憩1開始時間,休憩1終了時間,"
                xSql = xSql & "休憩2開始時間,休憩2終了時間,休憩3開始時間,休憩3終了時間,"
                xSql = xSql & "実労働時間,単価1時間,単価2時間,単価3時間,単価4時間,"
                xSql = xSql & "休憩1時間,休憩2時間,休憩3時間,"
                xSql = xSql & "残業時間,単価1残業時間,単価2残業時間,単価3残業時間,単価4残業時間,"
                xSql = xSql & "普通残業時間,深夜時間,深夜残業時間,休出残業時間,早出時間,遅刻時間,早退時間,"
                xSql = xSql & "入力店舗CD,応援ﾌﾗｸﾞ,人件費,ｶｳﾝﾄ1,ｶｳﾝﾄ2,ｶｳﾝﾄ3,備考,"
                xSql = xSql & "ﾕｰｻﾞID,更新日付) "
                xSql = xSql & "SELECT 企業CD,社員CD,年月日,店舗CD,部署CD,勤務区分,"
                xSql = xSql & "'" & xDakokuSyukin & "' as 打刻出勤時間,'" & xDakokuTaikin & "' as 打刻退勤時間,打刻休憩1開始時間,打刻休憩1終了時間,"
                xSql = xSql & "打刻休憩2開始時間,打刻休憩2終了時間,打刻休憩3開始時間,打刻休憩3終了時間,"
                xSql = xSql & "'" & xAllImportData(2, 0) & "' as 出勤時間,'" & xAllImportData(3, UBound(xAllImportData, 2)) & "' as 退勤時間,"
                xSql = xSql & "'" & xRest(0) & "' as 休憩1開始時間,'" & xRest(1) & "' as 休憩1終了時間, "
                xSql = xSql & "'" & xRest(2) & "' as 休憩2開始時間,'" & xRest(3) & "' as 休憩2終了時間,"
                xSql = xSql & "'" & xRest(4) & "' as 休憩3開始時間,'" & xRest(5) & "' as 休憩3終了時間,"
                xSql = xSql & "実労働時間,単価1時間,単価2時間,単価3時間,単価4時間,"
                xSql = xSql & "休憩1時間,休憩2時間,休憩3時間,"
                xSql = xSql & "残業時間,単価1残業時間,単価2残業時間,単価3残業時間,単価4残業時間,"
                xSql = xSql & "普通残業時間,深夜時間,深夜残業時間,休出残業時間,早出時間,遅刻時間,早退時間,"
                xSql = xSql & "入力店舗CD,0 as 応援ﾌﾗｸﾞ,人件費,ｶｳﾝﾄ1,ｶｳﾝﾄ2,ｶｳﾝﾄ3,備考,"
                xSql = xSql & "'GAP070',更新日付"
                xSql = xSql & " FROM B_勤怠ｴﾗｰF"
                xSql = xSql & " WHERE 企業CD = " & pKoushinDataTbl(0, j)
                xSql = xSql & "   AND 社員CD = " & pKoushinDataTbl(1, j)
                xSql = xSql & "   AND 年月日 = '" & pKoushinDataTbl(2, j) & "'"
                xSql = xSql & "   AND 入力店舗CD=" & pKoushinDataTbl(42, j)
                
                adoConn.Execute xSql, xCnt
            
            End If
            
            '人件費計算ﾌﾗｸﾞを立てる
            apJinkenhiUpdateFlg = 1
            '応援F作成ﾌﾗｸﾞを立てる
            apOuenFUpdateFlg = 1
            
            '後のロジックにのせる為、値をセット
            pKoushinDataTbl(14, j) = xAllImportData(2, 0)
            pKoushinDataTbl(15, j) = xAllImportData(3, UBound(xAllImportData, 2))
            
            For xIdx = 0 To 5
                pKoushinDataTbl(16 + xIdx, j) = xRest(xIdx)
            Next xIdx
            
            '全データを成功とする
            xSql = "UPDATE B_勤怠ｴﾗｰF set "
            xSql = xSql & " ｴﾗｰﾌﾗｸﾞ=0"
            xSql = xSql & ",確認ﾕｰｻﾞID='GAP070'"
            xSql = xSql & ",確認更新日付='" & xStartTime & "'"
            xSql = xSql & " WHERE 企業CD = " & pKoushinDataTbl(0, j)
            xSql = xSql & "   AND 社員CD = " & pKoushinDataTbl(1, j)
            xSql = xSql & "   AND 年月日 = '" & pKoushinDataTbl(2, j) & "'"
            
            adoConn.Execute xSql, xCnt
            
        Else
        'マージ失敗→全データをエラー、未確認とする
            xSql = "UPDATE B_勤怠ｴﾗｰF set"
            xSql = xSql & " ｴﾗｰﾌﾗｸﾞ=1"
            xSql = xSql & ",確認ﾌﾗｸﾞ=0"
            xSql = xSql & ",確認ﾕｰｻﾞID='GAP070'"
            xSql = xSql & ",確認更新日付='" & xStartTime & "'"
            xSql = xSql & " WHERE 企業CD = " & pKoushinDataTbl(0, j)
            xSql = xSql & "   AND 社員CD = " & pKoushinDataTbl(1, j)
            xSql = xSql & "   AND 年月日 = '" & pKoushinDataTbl(2, j) & "'"
            
            adoConn.Execute xSql, xCnt
            
        End If
       
    Else
    '★ﾃﾞｰﾀが1件のみ
        '更新日付の新しいデータがDBにあれば、なにもしない
        xSql = "DELETE FROM B_勤怠F "
        xSql = xSql & " WHERE 企業CD = " & pKoushinDataTbl(0, j)
        xSql = xSql & "   AND 社員CD = " & pKoushinDataTbl(1, j)
        xSql = xSql & "   AND 年月日 = '" & pKoushinDataTbl(2, j) & "'"
        xSql = xSql & "   AND 更新日付 < '" & pKoushinDataTbl(xMaxFld - 1, j) & "'"
        
        adoConn.Execute xSql, xCnt
    
        xSql = "SELECT 企業CD FROM B_勤怠F "
        xSql = xSql & " WHERE 企業CD = " & pKoushinDataTbl(0, j)
        xSql = xSql & "   AND 社員CD = " & pKoushinDataTbl(1, j)
        xSql = xSql & "   AND 年月日 = '" & pKoushinDataTbl(2, j) & "'"
        
        adoConn.Execute xSql, xCnt
    
        If xCnt = 0 Then
            xSql = "INSERT INTO B_勤怠F ("
            xSql = xSql & "企業CD,社員CD,年月日,店舗CD,部署CD,勤務区分,"
            xSql = xSql & "打刻出勤時間,打刻退勤時間,打刻休憩1開始時間,打刻休憩1終了時間,"
            xSql = xSql & "打刻休憩2開始時間,打刻休憩2終了時間,打刻休憩3開始時間,打刻休憩3終了時間,"
            xSql = xSql & "出勤時間,退勤時間,休憩1開始時間,休憩1終了時間,"
            xSql = xSql & "休憩2開始時間,休憩2終了時間,休憩3開始時間,休憩3終了時間,"
            xSql = xSql & "実労働時間,単価1時間,単価2時間,単価3時間,単価4時間,"
            xSql = xSql & "休憩1時間,休憩2時間,休憩3時間,"
            xSql = xSql & "残業時間,単価1残業時間,単価2残業時間,単価3残業時間,単価4残業時間,"
            xSql = xSql & "普通残業時間,深夜時間,深夜残業時間,休出残業時間,早出時間,遅刻時間,早退時間,"
            xSql = xSql & "入力店舗CD,応援ﾌﾗｸﾞ,人件費,ｶｳﾝﾄ1,ｶｳﾝﾄ2,ｶｳﾝﾄ3,備考,"
            xSql = xSql & "ﾕｰｻﾞID,更新日付) "
            xSql = xSql & "SELECT 企業CD,社員CD,年月日,店舗CD,部署CD,勤務区分,"
            xSql = xSql & "打刻出勤時間,打刻退勤時間,打刻休憩1開始時間,打刻休憩1終了時間,"
            xSql = xSql & "打刻休憩2開始時間,打刻休憩2終了時間,打刻休憩3開始時間,打刻休憩3終了時間,"
            xSql = xSql & "出勤時間,退勤時間,休憩1開始時間,休憩1終了時間,"
            xSql = xSql & "休憩2開始時間,休憩2終了時間,休憩3開始時間,休憩3終了時間,"
            xSql = xSql & "実労働時間,単価1時間,単価2時間,単価3時間,単価4時間,"
            xSql = xSql & "休憩1時間,休憩2時間,休憩3時間,"
            xSql = xSql & "残業時間,単価1残業時間,単価2残業時間,単価3残業時間,単価4残業時間,"
            xSql = xSql & "普通残業時間,深夜時間,深夜残業時間,休出残業時間,早出時間,遅刻時間,早退時間,"
            xSql = xSql & "入力店舗CD,0 as 応援ﾌﾗｸﾞ,人件費,ｶｳﾝﾄ1,ｶｳﾝﾄ2,ｶｳﾝﾄ3,備考,"
            xSql = xSql & "'GAP070',更新日付"
            xSql = xSql & " FROM B_勤怠ｴﾗｰF"
            xSql = xSql & " WHERE 企業CD = " & pKoushinDataTbl(0, j)
            xSql = xSql & "   AND 社員CD = " & pKoushinDataTbl(1, j)
            xSql = xSql & "   AND 年月日 = '" & pKoushinDataTbl(2, j) & "'"
            
            adoConn.Execute xSql, xCnt
            
            '所属店舗<>入力店舗のとき
            If xAllImportData(0, xIdx) <> xAllImportData(1, xIdx) Then
                '出勤・退勤時間が取得できていれば、応援F作成ﾌﾗｸﾞを立てる
                If xAllImportData(2, 0) <> "" And xAllImportData(3, 0) <> "" And xAllImportData(2, 0) <> xAllImportData(3, 0) Then
                    apOuenFUpdateFlg = 1
                Else
                '応援Fが作成できないデータなのでエラーとする
                    xSql = "UPDATE B_勤怠ｴﾗｰF set"
                    xSql = xSql & " ｴﾗｰﾌﾗｸﾞ=1"
                    xSql = xSql & ",確認ﾌﾗｸﾞ=0"
                    xSql = xSql & ",確認ﾕｰｻﾞID='GAP070'"
                    xSql = xSql & ",確認更新日付='" & xStartTime & "'"
                    xSql = xSql & " WHERE 企業CD = " & pKoushinDataTbl(0, j)
                    xSql = xSql & "   AND 社員CD = " & pKoushinDataTbl(1, j)
                    xSql = xSql & "   AND 年月日 = '" & pKoushinDataTbl(2, j) & "'"
                    
                    adoConn.Execute xSql, xCnt
                
                End If
            End If
            
            '引数から判断の人件費再計算ﾌﾗｸﾞがオンで、出勤・退勤時間が取得できているとき
            If xAllImportData(2, 0) <> "" And xAllImportData(3, 0) <> "" And xAllImportData(2, 0) <> xAllImportData(3, 0) Then
                
                '人件費計算ﾌﾗｸﾞを立てる
                apJinkenhiUpdateFlg = 1
                
            End If
            
            '後のロジックにのせる為、値をセット
            For xIdx = 0 To 7
                pKoushinDataTbl(14 + xIdx, j) = xAllImportData(xIdx + 2, 0)
            Next xIdx
        
        End If
    End If
    
    afJudgeImport = True
    
    Exit Function
'*------------------*
'*   異常終了処理   *
'*------------------*
ErrorHandler:
    If dbErrDescription = "" Then
        dbErrDescription = Replace(Err.Description, "'", "")
    End If
    aglngErrorNumber = Err.Number
    Call csPutLog("afJudgeImport", Err.Description, "Err_gap070")
    
    On Error GoTo 0

End Function

Private Function afMakeOuenF(pKoushinDataTbl() As String, j As Integer, xAllImportData() As String) As String
'************************************************************************
'*  関数名　　: Public Sub afMakeOuenF()
'*  版数　　　: 001
'*  機能概要　: B_応援Fを作成
'*  引数　　　: xTime　          出勤時間・退勤時間・休憩開始時間1～休憩終了時間3
'*      　　　: j                CSVｲﾝﾃﾞｯｸｽ
'*      　　　: xAllImportData() B_勤怠ｴﾗｰFのﾃﾞｰﾀ(該当社員、年月日の全取込ﾃﾞｰﾀ)
'*  戻り値　　: true 成功  false 異常
'*  備考　　　:
'*  更新履歴　: 2009/01/13 Rev 9.1.13 新規作成  by 大庭
'************************************************************************
Dim xIdx As Integer
Dim xTime(7) As String
Dim xRestIdx As Integer
Dim xTankaIdx As Integer
Dim Jinkenhi As Currency            '人件費
Dim Zangyo As Currency              '残業
Dim WorkTime(4) As Currency         '勤務時間
Dim RestTime(4) As Currency         '休憩時間
Dim xTanka(TANKA_MAX) As Currency
Dim xErrFlg As Boolean
Dim xSql As String
Dim xCnt As Integer
Dim xKintai(7) As String
Dim xTemp() As String


    afMakeOuenF = False
    
    On Error GoTo ErrorHandler
     
    '応援Fを一旦DELETE
    xSql = "DELETE FROM B_応援F "
    xSql = xSql & " WHERE 企業CD = " & pKoushinDataTbl(0, j)
    xSql = xSql & "   AND 社員CD = " & pKoushinDataTbl(1, j)
    xSql = xSql & "   AND 年月日 = '" & pKoushinDataTbl(2, j) & "'"
    
    adoConn.Execute xSql, xCnt
    
    '人件費計算用の引数設定
    For xIdx = 0 To 7
        xKintai(xIdx) = pKoushinDataTbl(14 + xIdx, j)
    Next xIdx
     
    For xIdx = 0 To UBound(xAllImportData, 2)
        '所属店舗<>入力店舗の場合→応援F作成
        If xAllImportData(0, xIdx) <> xAllImportData(1, xIdx) Then
            
            '★出勤時間
            If xIdx = 0 Or apOuenTaiou <> 3 Then
                '一番最初の店舗のときと、区分が後応援込以外のとき→現店舗の出勤時間セット
                xTime(0) = xAllImportData(2, xIdx)
            Else
                '区分が後応援込のとき→前店舗の退勤時間をセット
                xTime(0) = xAllImportData(3, xIdx - 1)
            End If
            '★退勤時間
            If xIdx = UBound(xAllImportData, 2) Or apOuenTaiou <> 2 Then
                '一番最後の店舗のときと、区分が後応援込以外のとき→現店舗の退勤時間セット
                xTime(1) = xAllImportData(3, xIdx)
            Else
                '区分が前応援込のとき→後店舗の出勤時間をセット
                xTime(1) = xAllImportData(2, xIdx + 1)
            End If
            '★休憩時間
            For xRestIdx = 0 To 5
                xTime(2 + xRestIdx) = xAllImportData(4 + xRestIdx, xIdx)
            Next xRestIdx
            
            '★各時間・人件費取得
            If afSetDataOuen(xTime, aparyTanka, aparyUp, Marume, apintHasu, xKintai, Jinkenhi, Zangyo, WorkTime, RestTime) = SQL_NG Then
                 Call csPutLog("afMakeOuenF", "企業CD:" & pKoushinDataTbl(0, j) & " 社員CD:" & pKoushinDataTbl(1, j) & "の人件費取得に失敗しました", "Err_gap070")
            End If
            
            xErrFlg = True
            '★勤務時間
            For xTankaIdx = 1 To 4
                xTanka(xTankaIdx) = WorkTime(xTankaIdx) - RestTime(xTankaIdx)
                If xTanka(xTankaIdx) < 0 Then
                    xErrFlg = False
                End If
            Next
            
            If xErrFlg = False Then
                For xTankaIdx = 0 To 4
                    xTanka(xTankaIdx) = 0
                Next
            Else
            '★実労働時間
                xTanka(0) = WorkTime(0) + xTanka(1) + xTanka(2) + xTanka(3) + xTanka(4)
            End If
            
            '日給の場合の人件費計算　･･･日給 / 勤怠Fの実労働時間 * 応援Fの実労働時間
            If CInt(aparyTanka(PUB_SYA_KYUKBN)) = 1 Then

                xSql = "SELECT case when 実労働時間 = 0 then 0 "
                xSql = xSql & " else (case when 実労働時間=" & xTanka(0) & " then 人件費 else 人件費/実労働時間 * " & xTanka(0) & " end) end "
                xSql = xSql & " FROM B_勤怠F"
                xSql = xSql & " WHERE 企業CD = " & pKoushinDataTbl(0, j)
                xSql = xSql & "   AND 社員CD = " & pKoushinDataTbl(1, j)
                xSql = xSql & "   AND 年月日 = '" & pKoushinDataTbl(2, j) & "'"
                
                Select Case cDaoSel2Mem(xSql, xTemp)
                Case SQL_NG
                    GoTo ErrorHandler
                Case SQL_DATA_NONE
                    dbErrDescription = "B_勤怠Fよりデータ取得失敗"
                    GoTo ErrorHandler
                Case SQL_SUCCESS
                End Select
                
                Jinkenhi = CCur(xTemp(0, 0))
                
                '金額端数処理
                If Marume = 0 Then
                    If apintHasu = 0 And Jinkenhi <> 0 Then         '切上
                        Jinkenhi = fRoundUp(Jinkenhi, 0)
                    ElseIf apintHasu = 1 And Jinkenhi <> 0 Then     '切捨
                        Jinkenhi = fRoundDown(Jinkenhi, 0)
                    ElseIf apintHasu = 2 And Jinkenhi <> 0 Then     '四捨五入
                        Jinkenhi = fRound2(Jinkenhi, 0)
                    End If
                End If
            
            End If
            
            xSql = "INSERT INTO B_応援F "
            xSql = xSql & "(企業CD,社員CD,年月日,店舗CD,部署CD"
            xSql = xSql & ",応援開始時間,応援終了時間,実労働時間,単価1時間,単価2時間"
            xSql = xSql & ",単価3時間,単価4時間,残業時間,人件費,ﾕｰｻﾞID,更新日付) "
            xSql = xSql & " VALUES ("
            xSql = xSql & pKoushinDataTbl(0, j) & "," & pKoushinDataTbl(1, j) & ",'" & pKoushinDataTbl(2, j) & "',"
            xSql = xSql & xAllImportData(1, xIdx) & "," & pKoushinDataTbl(4, j) & ","
            xSql = xSql & "'" & xTime(0) & "','" & xTime(1) & "',"
            For xTankaIdx = 0 To 4
                xSql = xSql & xTanka(xTankaIdx) & ","
            Next
            xSql = xSql & Zangyo & "," & Jinkenhi & ",'GAP070','" & xStartTime & "') "
            
            adoConn.Execute xSql, xCnt
            
        End If
        
    Next xIdx
    
    afMakeOuenF = True
    Exit Function
'*------------------*
'*   異常終了処理   *
'*------------------*
ErrorHandler:
    If dbErrDescription = "" Then
        dbErrDescription = Replace(Err.Description, "'", "")
    End If
    aglngErrorNumber = Err.Number
    Call csPutLog("afMakeOuenF", Err.Description, "Err_gap070")
    
    On Error GoTo 0

End Function


Public Function afSetDataOuen(ByRef pTime() As String, ByRef rSyainData() As String, ByRef pTankaSettei() As Variant, _
                          ByVal pMarume As Integer, ByVal pKinHasu As Integer, ByRef pRoudou() As String, ByRef rJinkenhi As Currency, ByRef rZangyo As Currency, _
                          ByRef rWorkTime() As Currency, ByRef rRestTime() As Currency) As Integer
'************************************************************************
'*  関数名　　: afSetDataOuen()
'*  版数　　　: 001
'*  機能概要　: 応援Fの各時間帯計算、人件費計算
'*  引数　　　: pTime(7):(0,1)応援Fの応援開始・終了時間と(2～7)応援Fの休憩時間
'*            : rSyainData:(0)(新)基本単価,(1)(新)単価1,(2)(新)単価2,(3)(新)単価1,(4)(新)単価4,(5)基本勤務時間X
'*            : pTankaSettei(15):(1,4,7,10)単価1～4UP開始時間,(2,5,8,11)単価1～4UP設定,(3,6,9,12)単価1～4UP設定区分
'*            :             ,(0)適用区分,(13)残業UP設定,(14)残業UP設定区分,(15)特殊日付From,(16)特殊日付To
'*            : pMarume:まるめ
'*            : pKinHasu:端数処理,
'*            : pRoudou(7)：(0,1)勤怠Fの出勤・退勤時間と(2～7)勤怠Fの休憩時間
'*  戻り値　　: rJinkenhi:人件費,rZangyo:残業,rWorkTime:勤務時間,rRestTime:休憩時間
'*            :
'*  備考　　　: cfSetDataを元にB_応援F用に改造
'*  更新履歴　: 2009/01/13 Rev 9.1.13 新規作成  by 大庭
'************************************************************************
Dim apstrtan(3) As String           '単価時間
Dim StartTime As String
Dim EndTime As String
Dim wIndex As Integer               '時間帯を調べる
Dim i As Integer                    'Index
Dim j As Integer                    'Index
Dim idx As Integer
Dim TankaIdx(3) As Integer
Dim Jitudo As Currency              '実働時間
Dim xChkStaTime As String
Dim xChkEndTime As String
Dim xChkTime As String
Dim xSysDay As String
Dim xTemp() As String
 
    On Error GoTo ErrorHandler
    
    afSetDataOuen = SQL_NG
    
    apstrtan(0) = pTankaSettei(1)            '単価1開始時間
    apstrtan(1) = pTankaSettei(4)            '単価2開始時間
    apstrtan(2) = pTankaSettei(7)            '単価3開始時間
    apstrtan(3) = pTankaSettei(10)           '単価4開始時間

    
    '単価開始時間の早い順を取得する
    idx = 0
    For i = 3 To 0 Step -1
        For j = 3 To 0 Step -1
            If i <> j And ((apstrtan(i) > apstrtan(j) And apstrtan(j) <> "") Or (Trim(apstrtan(i)) = "" And Trim(apstrtan(j)) <> "") Or (Trim(apstrtan(i)) = "" And Trim(apstrtan(j)) = "" And i > j)) Then
                idx = idx + 1
            End If
        Next j
        TankaIdx(idx) = i
        idx = 0
    Next i

    Erase rWorkTime()
    Erase rRestTime()
    
    xSysDay = Format(Now, "yyyy/mm/dd")
    xChkStaTime = Format(xSysDay & " " & pTime(0), "yyyy/mm/dd hh:nn")
    
    'データチェック
    If pTime(0) <= pTime(1) Then
        xChkEndTime = Format(xSysDay & " " & pTime(1), "yyyy/mm/dd hh:nn")
    Else
        xChkEndTime = Format(Format(DateAdd("d", 1, xSysDay), "yyyy/mm/dd") & " " & pTime(1), "yyyy/mm/dd hh:nn")
    End If
    For i = 2 To 7
        If pTime(i) <> "" Then
            If pTime(0) <= pTime(i) Then
                xChkTime = Format(xSysDay & " " & pTime(i), "yyyy/mm/dd hh:nn")
            Else
                xChkTime = Format(Format(DateAdd("d", 1, xSysDay), "yyyy/mm/dd") & " " & pTime(i), "yyyy/mm/dd hh:nn")
            End If
            If xChkTime > xChkEndTime Then
                Exit Function
            End If
        End If
    Next
        
    '勤務時間の取得
    If Trim(apstrtan(TankaIdx(0))) = "" Then          '単価1開始時間のデータがなければ単価は基本単価
        If pTime(0) <= pTime(1) Then
            rWorkTime(TankaIdx(0)) = rWorkTime(TankaIdx(0)) _
                        + ((CCur(CDate(CStr(Date) & " " & pTime(1)) - CDate(CStr(Date) & " " & pTime(0))) * 1440) \ 60) _
                        + ((CCur((CDate(CStr(Date) & " " & pTime(1)) - CDate(CStr(Date) & " " & pTime(0))) * 1440) Mod 60) / 60)
        Else    '日をまたいだ時
            rWorkTime(TankaIdx(0)) = rWorkTime(TankaIdx(0)) _
                        + ((CCur(CDate(CStr(Date) & " " & pTime(1)) - CDate(CStr(DateAdd("d", -1, Date)) & " " & pTime(0))) * 1440) \ 60) _
                        + ((CCur((CDate(CStr(Date) & " " & pTime(1)) - CDate(CStr(DateAdd("d", -1, Date)) & " " & pTime(0))) * 1440) Mod 60) / 60)
        End If
        '四捨五入
        If rWorkTime(TankaIdx(0)) <> 0 Then
            rWorkTime(TankaIdx(0)) = fRound2(rWorkTime(TankaIdx(0)), 4)
        End If
    Else
        If Trim(apstrtan(TankaIdx(1))) = "" Then      '単価2開始時間のデータがなければ単価は単価1
            If pTime(0) <= pTime(1) Then
                rWorkTime(TankaIdx(1)) = rWorkTime(TankaIdx(1)) _
                            + ((CCur(CDate(CStr(Date) & " " & pTime(1)) - CDate(CStr(Date) & " " & pTime(0))) * 1440) \ 60) _
                            + ((CCur((CDate(CStr(Date) & " " & pTime(1)) - CDate(CStr(Date) & " " & pTime(0))) * 1440) Mod 60) / 60)
            Else    '日をまたいだ時
                rWorkTime(TankaIdx(1)) = rWorkTime(TankaIdx(1)) _
                            + ((CCur(CDate(CStr(Date) & " " & pTime(1)) - CDate(CStr(DateAdd("d", -1, Date)) & " " & pTime(0))) * 1440) \ 60) _
                            + ((CCur((CDate(CStr(Date) & " " & pTime(1)) - CDate(CStr(DateAdd("d", -1, Date)) & " " & pTime(0))) * 1440) Mod 60) / 60)
            End If
            '四捨五入
            If rWorkTime(TankaIdx(1)) <> 0 Then
                rWorkTime(TankaIdx(1)) = fRound2(rWorkTime(TankaIdx(1)), 4)
            End If
        Else
            
            StartTime = pTime(0)
            EndTime = ""
            Do Until pTime(1) = EndTime
                If fGetKinmuH(TankaIdx, apstrtan, StartTime, pTime(1), EndTime, wIndex) = True Then
                    If StartTime <= EndTime Then
                        rWorkTime(wIndex + 1) = rWorkTime(wIndex + 1) _
                                         + ((CCur(CDate(CStr(Date) & " " & EndTime) - CDate(CStr(Date) & " " & StartTime)) * 1440) \ 60) _
                                         + ((CCur((CDate(CStr(Date) & " " & EndTime) - CDate(CStr(Date) & " " & StartTime)) * 1440) Mod 60) / 60)
                    Else    '日をまたいだ時
                        rWorkTime(wIndex + 1) = rWorkTime(wIndex + 1) _
                                         + ((CCur(CDate(CStr(Date) & " " & EndTime) - CDate(CStr(DateAdd("d", -1, Date)) & " " & StartTime)) * 1440) \ 60) _
                                         + ((CCur((CDate(CStr(Date) & " " & EndTime) - CDate(CStr(DateAdd("d", -1, Date)) & " " & StartTime)) * 1440) Mod 60) / 60)
                    End If
                    StartTime = EndTime
                    '四捨五入
                    If rWorkTime(wIndex + 1) <> 0 Then
                        rWorkTime(wIndex + 1) = fRound2(rWorkTime(wIndex + 1), 4)
                    End If
                Else
                    afSetDataOuen = SQL_NG
                    Exit Function
                End If
            Loop
        End If
    End If
    
    '休憩時間の取得
    i = 2
    j = 3
    Do Until Trim(pTime(i)) = "" Or Trim(pTime(i + 1)) = ""
        If Trim(apstrtan(TankaIdx(0))) = "" Then          '単価1開始時間のデータがなければ単価は基本単価
            If pTime(i) <= pTime(j) Then
                rRestTime(0) = rRestTime(0) _
                            + ((CCur(CDate(CStr(Date) & " " & pTime(j)) - CDate(CStr(Date) & " " & pTime(i))) * 1440) \ 60) _
                            + ((CCur((CDate(CStr(Date) & " " & pTime(j)) - CDate(CStr(Date) & " " & pTime(i))) * 1440) Mod 60) / 60)
            Else    '日をまたいだ時
                rRestTime(0) = rRestTime(0) _
                            + ((CCur(CDate(CStr(Date) & " " & pTime(j)) - CDate(CStr(DateAdd("d", -1, Date)) & " " & pTime(i))) * 1440) \ 60) _
                            + ((CCur((CDate(CStr(Date) & " " & pTime(j)) - CDate(CStr(DateAdd("d", -1, Date)) & " " & pTime(i))) * 1440) Mod 60) / 60)
            End If
            '四捨五入
            If rRestTime(0) <> 0 Then
                rRestTime(0) = fRound2(rRestTime(0), 4)
            End If
        Else
            If Trim(apstrtan(TankaIdx(1))) = "" Then      '単価2開始時間のデータがなければ単価は単価1
                If pTime(i) <= pTime(j) Then
                    rRestTime(1) = rRestTime(1) _
                                + ((CCur(CDate(CStr(Date) & " " & pTime(j)) - CDate(CStr(Date) & " " & pTime(i))) * 1440) \ 60) _
                                + ((CCur((CDate(CStr(Date) & " " & pTime(j)) - CDate(CStr(Date) & " " & pTime(i))) * 1440) Mod 60) / 60)
                Else    '日をまたいだ時
                    rRestTime(1) = rRestTime(1) _
                                + ((CCur(CDate(CStr(Date) & " " & pTime(j)) - CDate(CStr(DateAdd("d", -1, Date)) & " " & pTime(i))) * 1440) \ 60) _
                                + ((CCur((CDate(CStr(Date) & " " & pTime(j)) - CDate(CStr(DateAdd("d", -1, Date)) & " " & pTime(i))) * 1440) Mod 60) / 60)
                End If
                '四捨五入
                If rRestTime(1) Then
                    rRestTime(1) = fRound2(rRestTime(1), 4)
                End If
            Else
                
                StartTime = pTime(i)
                EndTime = ""
                Do Until pTime(j) = EndTime
                    If fGetKinmuH(TankaIdx, apstrtan, StartTime, pTime(j), EndTime, wIndex) = True Then
                        If StartTime <= EndTime Then
                            rRestTime(wIndex + 1) = rRestTime(wIndex + 1) _
                                             + ((CCur(CDate(CStr(Date) & " " & EndTime) - CDate(CStr(Date) & " " & StartTime)) * 1440) \ 60) _
                                             + ((CCur((CDate(CStr(Date) & " " & EndTime) - CDate(CStr(Date) & " " & StartTime)) * 1440) Mod 60) / 60)
                        Else    '日をまたいだ時
                            rRestTime(wIndex + 1) = rRestTime(wIndex + 1) _
                                             + ((CCur(CDate(CStr(Date) & " " & EndTime) - CDate(CStr(DateAdd("d", -1, Date)) & " " & StartTime)) * 1440) \ 60) _
                                             + ((CCur((CDate(CStr(Date) & " " & EndTime) - CDate(CStr(DateAdd("d", -1, Date)) & " " & StartTime)) * 1440) Mod 60) / 60)
                        End If
                        StartTime = EndTime
                        '四捨五入
                        If rRestTime(wIndex + 1) Then
                            rRestTime(wIndex + 1) = fRound2(rRestTime(wIndex + 1), 4)
                        End If
                    Else
                        afSetDataOuen = SQL_NG
                        Exit Function
                    End If
                Loop
            End If
        End If
        i = i + 2
        j = j + 2
        If i > 6 Then
            Exit Do
        End If
    Loop
    
    '人件費の取得
    rJinkenhi = 0
    For i = 1 To 4
        '単価時間の設定
        If Trim(apstrtan(TankaIdx(i - 1))) = "" Then
            If i = 1 Then
                rJinkenhi = rSyainData(0) * (rWorkTime(0) - rRestTime(0))
            End If
            Exit For
        Else
            '単価の設定
            If rSyainData(1) + rSyainData(2) + rSyainData(3) + rSyainData(4) <> 0 Then
                rJinkenhi = rJinkenhi + rSyainData(i) * (rWorkTime(i) - rRestTime(i))
            Else
                'UP率の設定
                If rSyainData(0) <> 0 Then          '単価の設定が行われている
                    If pTankaSettei(3 + (i - 1) * 3) = 0 Then
                        rJinkenhi = rJinkenhi + (CCur(rSyainData(0)) + CCur(IIf(Trim(pTankaSettei(2 + (i - 1) * 3)) = "", 0, pTankaSettei(2 + (i - 1) * 3)))) * (rWorkTime(i) - rRestTime(i))
                    Else
                        rJinkenhi = rJinkenhi + (CCur(rSyainData(0)) * (IIf(Trim(pTankaSettei(2 + (i - 1) * 3)) = "", 0, pTankaSettei(2 + (i - 1) * 3)) + 1)) * (rWorkTime(i) - rRestTime(i))
                    End If
                End If
            End If
        End If
    Next i
   
    '残業
    rZangyo = cfGetZangyo(pTime(0), pTime(1), pRoudou(2), pRoudou(3), pRoudou(4), pRoudou(5), pRoudou(6), pRoudou(7), _
                          pRoudou(0), pRoudou(1), CCur(rSyainData(5)), 1, apstrtan)
    '人件費に残業代を加算
    If pTankaSettei(14) = 0 Then
        If rSyainData(0) <> 0 Then
            rJinkenhi = rJinkenhi + (pTankaSettei(13) * rZangyo)
        End If
    Else
        rJinkenhi = rJinkenhi + ((rSyainData(0) * pTankaSettei(13)) * rZangyo)
    End If
    
    Jitudo = rWorkTime(0) + rWorkTime(1) + rWorkTime(2) + rWorkTime(3) + rWorkTime(4) _
              - (rRestTime(0) + rRestTime(1) + rRestTime(2) + rRestTime(3) + rRestTime(4))
    If Jitudo < 0 Then
        rJinkenhi = 0
        rZangyo = 0
    End If

    '金額端数処理
    If pMarume = 0 Then
        If pKinHasu = 0 And rJinkenhi <> 0 Then         '切上
            rJinkenhi = fRoundUp(rJinkenhi, 0)
        ElseIf pKinHasu = 1 And rJinkenhi <> 0 Then     '切捨
            rJinkenhi = fRoundDown(rJinkenhi, 0)
        ElseIf pKinHasu = 2 And rJinkenhi <> 0 Then     '四捨五入
            rJinkenhi = fRound2(rJinkenhi, 0)
        End If
    End If
    
    afSetDataOuen = SQL_SUCCESS
    Exit Function
    
'*------------------*
'*   異常終了処理   *
'*------------------*
ErrorHandler:
    afSetDataOuen = SQL_NG
    If dbErrDescription = "" Then
        dbErrDescription = Replace(Err.Description, "'", "")
    End If
    aglngErrorNumber = Err.Number
    Call csPutLog("afSetDataOuen", Err.Description, "Err_gap070")
    
    On Error GoTo 0

End Function



Public Sub csGetGetudoDate(xDate As String, xShime As Integer, xFlg As Integer, _
                           ByRef xStartDay As String, ByRef xEndDay As String)
'************************************************************************
'*  関数名　　: Public Sub csGetGetudoDate()
'*  版数　　　: 001
'*  機能概要　: 月度開始日、終了日を返す
'*  引数　　　: xDate:入力月度, xShime:締日, xFlg:月度ﾌﾗｸﾞ
'*  戻り値　　: xStartDay:月度開始日, xEndDay:月度終了日
'*  備考　　　:
'*  更新履歴　: 2001/07/18 Ver 001 版数を001とする  by 山村
'************************************************************************

    If CInt(xShime) = 99 Then
        xStartDay = Format(xDate, "yyyy/mm/01")
        xEndDay = Format(DateAdd("d", -1, Format(DateAdd("m", 1, xDate), "yyyy/mm/01")), "yyyy/mm/dd")
    Else
        If xFlg = 0 Then
            xStartDay = Format(DateAdd("d", 1, Format(xDate, "yyyy/mm") & "/" & Format(xShime, "00")), "yyyy/mm/dd")
            xEndDay = Format(DateAdd("m", 1, xDate), "yyyy/mm") & "/" & Format(xShime, "00")
        Else
            xStartDay = Format(DateAdd("d", 1, Format(DateAdd("m", -1, xDate), "yyyy/mm") & "/" & Format(xShime, "00")), "yyyy/mm/dd")
            xEndDay = Format(xDate, "yyyy/mm") & "/" & Format(xShime, "00")
        End If
    End If
        
End Sub

Private Sub asTimeKeisan(xHiki As Integer)
'************************************************************************
'*  関数名　　: Private Sub asTimeKeisan()
'*  版数　　　: 001
'*  機能概要　: 実時間計算
'*  引数　　　: 無
'*  戻り値　　: 無
'*  備考　　　:
'*  更新履歴　: 2002/09/11 Ver 001 版数を001とする  by 宮城
'************************************************************************
Dim xIdx As Integer         'ｶｳﾝﾀ
Dim xIdx2 As Integer        'ｶｳﾝﾀ
Dim xFromTime As String     '開始時間
Dim xToTime As String       '終了時間


    'ﾀｲﾑﾃｰﾌﾞﾙｸﾘｱ
    Call cfSetTimeTbl("", "", agintTimeTable, 99)
    
    '単価時間セット
    For xIdx = 0 To UBound(apstrtan, 2)
        If xIdx = UBound(apstrtan, 2) Then
            xIdx2 = 0
        Else
            xIdx2 = xIdx + 1
        End If
        xFromTime = apstrtan(0, xIdx)
        xToTime = apstrtan(0, xIdx2)
        Call cfSetTimeTbl(xFromTime, xToTime, agintTimeTable, CInt(apstrtan(1, xIdx)), ROW_TANKA)
    Next
    
    '出退時間セット
    Call cfSetTimeTbl(pKoushinDataTbl(14, xHiki), pKoushinDataTbl(15, xHiki), agintTimeTable, 1, ROW_KINMU, pKoushinDataTbl(6, xHiki), pKoushinDataTbl(7, xHiki))
    
    '休憩時間セット
    For xIdx = 16 To 21 Step 2
        If (pKoushinDataTbl(xIdx, xHiki) <> "" And pKoushinDataTbl(xIdx + 1, xHiki) = "") Or (pKoushinDataTbl(xIdx, xHiki) = "" And pKoushinDataTbl(xIdx + 1, xHiki) <> "") Then
            For xIdx2 = 0 To TANKA_MAX + 3
                'WKのクリア
                aparyWorkTime(xIdx2) = 0
            Next
            Exit Sub
        End If
        Call cfSetTimeTbl(pKoushinDataTbl(xIdx, xHiki), pKoushinDataTbl(xIdx + 1, xHiki), agintTimeTable, 1, (xIdx - 14) / 2 + 1, pKoushinDataTbl(xIdx - 10, xHiki), pKoushinDataTbl(xIdx - 9, xHiki))
    Next
        
    '時間取得
    If cfChkTimeTbl(agintTimeTable) = "" Then   'データチェック
        aparyWorkTime(0) = cfGetJikan(ROW_KINMU, agintTimeTable)      '勤務時間
        aparyWorkTime(1) = cfGetJikan(ROW_REST1, agintTimeTable)      '休憩1時間
        aparyWorkTime(2) = cfGetJikan(ROW_REST2, agintTimeTable)      '休憩2時間
        aparyWorkTime(3) = cfGetJikan(ROW_REST3, agintTimeTable)      '休憩3時間
        For xIdx = 1 To TANKA_MAX
            aparyWorkTime(xIdx + 3) = cfGetJikan(ROW_KINMU, agintTimeTable, xIdx) '単価?労働時間
        Next
    Else
        For xIdx = 0 To TANKA_MAX + 3
            aparyWorkTime(xIdx) = 0
        Next
    End If
    
End Sub

Private Function cfChkTimeTbl(xAryTemp() As Integer) As String
'************************************************************************
'*  関数名　　: cfChkTimeTbl()
'*  版数　　　: 001
'*  機能概要　: データチェック
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/09/11 Ver 001 版数を001とする  by 宮城
'************************************************************************
Dim xIdx As Integer     'ｶｳﾝﾀ
Dim xIdx2 As Integer    'ｶｳﾝﾀ2
Dim xChkFlg As Long     'ﾁｪｯｸﾌﾗｸﾞ

    cfChkTimeTbl = ""   '戻値初期化
    
    For xIdx = 0 To UBound(xAryTemp, 1)
        '休憩時間チェック
        xChkFlg = 0 'ﾌﾗｸﾞ初期化
        For xIdx2 = 2 To 4
            xChkFlg = xChkFlg + xAryTemp(xIdx, xIdx2)
        Next
        If xChkFlg > 1 Then '休憩時間重複ﾁｪｯｸ
            cfChkTimeTbl = "False"
            Exit Function
        ElseIf xChkFlg = 1 And xAryTemp(xIdx, 1) = 0 Then
            cfChkTimeTbl = "False"
            Exit Function
        End If
    Next

End Function

Private Function cWaitAPEnd_NoWait(APPath As String, Optional pHide As Boolean = False, Optional pHideForm As Form) As Boolean
'************************************************************************
'*  関数名　　: Private Function cWaitAPEnd()
'*  版数　　　: 003
'*  機能概要　: ﾒﾆｭｰよりｱﾌﾟﾘｹｰｼｮﾝを起動
'*  引数　　　: APPath As String(IN) ｱﾌﾟﾘｹｰｼｮﾝﾊﾟｽ,
'*  　　　　　: Optional pHide As Boolean = False(IN)　ﾒﾆｭｰﾌｫｰﾑを非表示にするか
'*  　　　　　:  (True:非表示にする False:非表示にしない),
'*  　　　　　: Optional pHideForm As Form(IN)　対象ﾒﾆｭｰﾌｫｰﾑ
'*  戻り値　　: 無し
'*  備考　　　: 親アプリケーションは子アプリを待たない
'*  更新履歴　:
'************************************************************************
    Dim lngProcessId              As Long     '' プロセスＩＤ
    Dim lngProcessHandle          As Long     '' プロセスオブジェクトのハンドル
    Dim lngProcessExitCode        As Long     '' プロセスの状態
    Dim lngWin32apiResultCode     As Long     '' プロセスの終了コード
    
    Const PROCESS_QUERY_INFORMATION = &H400&

On Error GoTo ErrorHandler

    cWaitAPEnd_NoWait = False
    
    If pHide = True Then
        pHideForm.Hide
    End If
    
    lngProcessId = Shell(APPath, vbNormalFocus)
    
  'プロセスオブジェクトのハンドルを取得
  lngProcessHandle = OpenProcess(PROCESS_QUERY_INFORMATION, False, lngProcessId)

  '新しいプロセスを作成できたとき
  If lngProcessHandle <> 0 Then
      
      bFlgHattyuuMsg = False '発注警告ﾒｯｾｰｼﾞ出力しないに設定
            
      bFlgHattyuuMsg = True '発注警告ﾒｯｾｰｼﾞ出力するに設定

    End If
    If pHide = True Then
        pHideForm.Show
    End If
    cWaitAPEnd_NoWait = True
    Exit Function
ErrorHandler:
    If pHide = True Then
        pHideForm.Show
    End If
End Function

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
Dim FS               'FileSystemObject
Dim i As Integer
Dim xDrive(20) As String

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

Private Function DeleteBkupFile(xPath As String) As Boolean
'************************************************************************
'*  関数名　　: Private Function DeleteBkupFile() As Boolean
'*  版数　　　: 001
'*  機能概要　: バックアップデータファイルの削除
'*  引数　　　: xPath As String バックアップ指定パス
'*  戻り値　　: True:成功, False:失敗
'*  備考　　　:
'*  更新履歴　: 2001/11/22 Ver 001 版数を001とする  by 志藤
'************************************************************************
Dim HozonCnt As Integer
Dim xTemp As String
Dim xMinData As String
Dim i As Integer
Dim j As Integer
Dim xIdx As Integer

On Error GoTo ErrorHandler

    DeleteBkupFile = False
    
    xMinData = ""
'    HozonCnt = 10                                 '保存ファイル数
    xMinData = INIGetSettingString("CABHOZON", "LOCALMASTER", CurDir & "\CONST.INI")
    If xMinData = "" Then
        HozonCnt = 10
    Else
        HozonCnt = CInt(xMinData)
    End If
    '集信ファイルの削除
    i = 0
    xTemp = Dir(xPath)
    Do While xTemp <> ""
        i = i + 1
        xTemp = Dir
    Loop
    If i > HozonCnt Then
        For j = 1 To i - HozonCnt
            xMinData = Dir(xPath)
            xTemp = xMinData
            Do While xTemp <> ""
                xTemp = Dir
                If xMinData > xTemp And xTemp <> "" Then
                    xMinData = xTemp
                End If
            Loop
            If xMinData <> "" Then
                Kill xPath & xMinData
            End If
        Next
    End If
    
    DeleteBkupFile = True
    Exit Function
ErrorHandler:
'--- Logの出力修正 2005/04/15 By土谷 Start ------------------------------
'    Call asErrorLog_text(3, Format(Now, "yyyy/mm/dd hh:nn:ss") & ":" & Err.Description, "Err_gap070")
    Call csPutLog("DeleteBkupFile", Err.Description, "Err_gap070")
'--- End-----------------------------------------------------------------

End Function

Sub asErrorSet(pMsg As Variant)
'********************************************************************************
'* 関数名　　: asErrorSet
'* 版数　　　: 001
'* 機能概要　: ｴﾗｰﾒｯｾｰｼﾞｾｯﾄ
'* 引数　　　: pMsg：ﾒｯｾｰｼﾞ
'* 戻り値　　: なし
'* 備考　　　:
'* 更新履歴　: 2002/08/22 Ver 001 版数を001とする  by 山村
'********************************************************************************
Dim xIdx As Long

    xIdx = cGetArrayCount2(agstrError)
    ReDim Preserve agstrError(xIdx)
    'ｴﾗｰのｾｯﾄ
    agstrError(xIdx) = Replace(pMsg, "'", "")
    
End Sub


Sub asSetLogData(pSTime As String, pETime As String)
'************************************************************************
'* 関数名　　: asSetLogData()
'* 版数　　　: 001
'* 機能概要　: ﾒｯｾｰｼﾞ作成
'* 引数　　　:
'* 戻り値　　:
'* 備考　　　:
'* 更新履歴　: 2002/08/22 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xIdx As Long
Dim xMail As String
Dim xCnt As Long

    xCnt = cGetArrayCount2(agstrError)
    
    Call cDaoGetData("M_ｺﾝﾄﾛｰﾙ", "ASP担当ﾒｰﾙｱﾄﾞﾚｽ", "ID=1", xMail)
    
    If xCnt <> 0 Then
        ReDim Preserve agstrLogData(6, xCnt + 5)
        For xIdx = 0 To UBound(agstrLogData, 2)
            agstrLogData(0, xIdx) = "gap070"    'ﾌﾟﾛｸﾞﾗﾑID
            agstrLogData(1, xIdx) = xMail       'ﾒｰﾙｱﾄﾞﾚｽ
            agstrLogData(2, xIdx) = ""          'ﾌｧｲﾙ名
            agstrLogData(3, xIdx) = xIdx        '行番号
            agstrLogData(4, xIdx) = ""          '企業名
            agstrLogData(5, xIdx) = ""          '営業所名
            
            'ﾒｯｾｰｼﾞ
            Select Case xIdx
            Case 0
                If agintDBerrorFlg = 1 Then
                    agstrLogData(6, xIdx) = "～ASP送信データ更新_異常終了～"   'subject
                Else
                    agstrLogData(6, xIdx) = "～ASP送信データ更新_未処理～"   'subject
                End If
            Case 1
                agstrLogData(6, xIdx) = "データ更新処理で以下のエラーが発生しました"
            Case xCnt + 2
                agstrLogData(6, xIdx) = "処理開始時間：" & pSTime
            Case xCnt + 3
                agstrLogData(6, xIdx) = "処理終了時間：" & pETime
            Case xCnt + 4
                agstrLogData(6, xIdx) = "データ更新処理は､上記エラーの為失敗しました"
            Case xCnt + 5
                agstrLogData(6, xIdx) = "処理済ファイル件数： " & pCabCnt & "件"
                agstrLogData(3, xIdx) = 99999      '行番号
            Case Else
                agstrLogData(6, xIdx) = LeftB(agstrError(xIdx - 2), 200)
            End Select
        Next
    Else
        ReDim Preserve agstrLogData(6, 4)
        For xIdx = 0 To UBound(agstrLogData, 2)
            agstrLogData(0, xIdx) = "gap070"    'ﾌﾟﾛｸﾞﾗﾑID
            agstrLogData(1, xIdx) = xMail       'ﾒｰﾙｱﾄﾞﾚｽ
            agstrLogData(2, xIdx) = ""          'ﾌｧｲﾙ名
            agstrLogData(3, xIdx) = xIdx        '行番号
            agstrLogData(4, xIdx) = ""          '企業名
            agstrLogData(5, xIdx) = ""          '営業所名
            'ﾒｯｾｰｼﾞ
            Select Case xIdx
            Case 0
                agstrLogData(6, xIdx) = "～ASP送信データ更新_結果報告～"   'subject
            Case 1
                agstrLogData(6, xIdx) = "正常終了"
            Case 2
                agstrLogData(6, xIdx) = "処理開始時間：" & pSTime
            Case 3
                agstrLogData(6, xIdx) = "処理終了時間：" & pETime
            Case 4
                agstrLogData(6, xIdx) = "処理済ファイル件数： " & pCabCnt & "件"
                agstrLogData(3, xIdx) = 99999      '行番号
            End Select
        Next
    End If
    
End Sub

Private Function afChk_CsvDb(TblNm As String, Row As Integer, FldCnt As Integer, pFlg As Long) As String
'************************************************************************
'*  関数名　　: afChk_CsvDb()
'*  版数　　　: 001
'*  機能概要　: CSV/DBチェック
'*  引数　　　: TblNm:テーブル名　Row:配列行　FldCnt:フィールド数
'*  戻り値　　: 更新対象テーブル名
'*  備考　　　: 正常：
'*  　　　　　: 1.日別売上データに同一売上日のデータがない AND SYSTEM日付 <= 7Day(SPANDAY)
'*  　　　　　: 2.日別売上データに同一売上日のデータが存在 AND CSV.総売上=WA_POS日別売上F.総売上
'*  　　　　　: 異常:
'*  　　　　　: 上記、1.2.以外
'*  　　　　　: 保留テーブル(AK_テーブル名)に保存  ※CSV.売上日/総売上 = AK_日別売上F.売上日/総売上 が存在しない場合
'*  更新履歴　: 2003/02/14 Ver 001 版数を001とする  by 不老
'*  更新履歴　: 2003/03/10 Ver 2.8.4 AK_日別売上Fに登録するデータはﾁｹｯﾄ・ﾒﾆｭｰ・時間Fにも登録 by 不老
'************************************************************************
Dim xUri As Currency
Dim xStr As String
Dim xIdx As Long
Dim l As Integer
Dim PosFlg As Integer
                
    '初期化
    afChk_CsvDb = ""
'*** INS-BEGIN Rev3.8.11 ***
'サンエバーでＰＯＳを使用する店舗は通常とする
'    PosFlg = 0
'    If aglngSuneverCD = pKoushinDataTbl(0, Row) Then
'        For l = 0 To UBound(agstr_SUNEVER_TnpoCD)
'            If Format(pKoushinDataTbl(1, Row), "0000") = Trim(agstr_SUNEVER_TnpoCD(l)) Then
'                PosFlg = 1
'                Exit For
'            End If
'        Next
'    End If
'*** INS-END Rev3.8.11 ***
    
'2003/03/17 ADD_S ｻﾝｴﾊﾞｰはCSV/DBチェックしない
'*** INS-BEGIN Rev3.8.11 ***
'サンエバーでＰＯＳを使用する店舗は通常とする
'    If (pKoushinDataTbl(0, Row) = aglngSuneverCD) And (PosFlg = 0) Then
''*** INS-END Rev3.8.11 ***
'        afChk_CsvDb = TblNm
'        Call asInsRegit(pKoushinDataTbl(0, Row), pKoushinDataTbl(1, Row), pKoushinDataTbl(2, Row), 0)
'        Exit Function
'    End If
'2003/03/17 ADD_E
    
    '正常条件判定
    Select Case TblNm
        Case "WA_POS日別売上F"
            If cDaoGetData("A_日別売上F", "純売上", "企業CD = " & pKoushinDataTbl(0, Row) & " AND 店舗CD = " & pKoushinDataTbl(1, Row) & " AND 売上日 = '" & pKoushinDataTbl(2, Row) & "'", xUri) = True Then
                If CCur(pKoushinDataTbl(16, Row)) = xUri Then
                    If cDaoGetData("A_日別売上F", "更新日付", "企業CD = " & pKoushinDataTbl(0, Row) & " AND 店舗CD = " & pKoushinDataTbl(1, Row) & " AND 売上日 = '" & pKoushinDataTbl(2, Row) & "' AND 更新日付 < '" & pKoushinDataTbl(FldCnt, Row) & "'", xStr) = True Then
                        afChk_CsvDb = "WA_POS日別売上F"
                        Call asInsRegit(pKoushinDataTbl(0, Row), pKoushinDataTbl(1, Row), pKoushinDataTbl(2, Row), 0)
                    Else
                        Call asInsRegit(pKoushinDataTbl(0, Row), pKoushinDataTbl(1, Row), pKoushinDataTbl(2, Row), 3)
                    End If
                    Exit Function
                End If
            Else
'2003/03/13 ADD_S 要保留テーブル登録時、AK_履歴Fを参照し売上額が同じならば保留テーブル登録なし
                If cDaoGetData("AK_履歴F", "売上額", "企業CD = " & pKoushinDataTbl(0, Row) & " AND 店舗CD = " & pKoushinDataTbl(1, Row) & " AND 旧売上日 = '" & pKoushinDataTbl(2, Row) & "'", xUri) = True Then
                    If CCur(pKoushinDataTbl(16, Row)) = xUri Then
                        Exit Function
                    End If
                End If
'2003/03/13 ADD_E

               If Format(Now(), "YYYY/MM/DD") <= Format(DateAdd("d", CInt(agSpanDay), pKoushinDataTbl(2, Row)), "YYYY/MM/DD") Then
                    afChk_CsvDb = "WA_POS日別売上F"
                    Call asInsRegit(pKoushinDataTbl(0, Row), pKoushinDataTbl(1, Row), pKoushinDataTbl(2, Row), 0)
                    Exit Function
                End If
            End If

            If cDaoGetData("AK_日別売上F", "純売上", "企業CD = " & pKoushinDataTbl(0, Row) & " AND 店舗CD = " & pKoushinDataTbl(1, Row) & " AND 売上日 = '" & pKoushinDataTbl(2, Row) & "'", xUri) = False Then
                afChk_CsvDb = "WAK_POS日別売上F"
                Call asInsRegit(pKoushinDataTbl(0, Row), pKoushinDataTbl(1, Row), pKoushinDataTbl(2, Row), 1)
                Exit Function
            Else
                If xUri = CCur(pKoushinDataTbl(16, Row)) Then
                    afChk_CsvDb = "WAK_POS日別売上F"
                    Call asInsRegit(pKoushinDataTbl(0, Row), pKoushinDataTbl(1, Row), pKoushinDataTbl(2, Row), 1)
                    Exit Function
                End If
            End If

        Case "WA_POS日別ﾁｹｯﾄ売上F"
            For xIdx = 0 To (aglngKey - 1)
                If agstrKey(0, xIdx) = pKoushinDataTbl(0, Row) And agstrKey(1, xIdx) = pKoushinDataTbl(1, Row) And agstrKey(2, xIdx) = pKoushinDataTbl(2, Row) Then
                    pFlg = xIdx
                    Select Case CInt(agstrKey(3, xIdx))
                    Case 1
                        afChk_CsvDb = "WAK_POS日別ﾁｹｯﾄ売上F"
                        Exit Function
                    Case 0
                        afChk_CsvDb = "WA_POS日別ﾁｹｯﾄ売上F"
                        Exit Function
                    Case Else
                        If cDaoGetData("A_日別ﾁｹｯﾄ売上F", "企業CD", "企業CD = " & pKoushinDataTbl(0, Row) & " AND 店舗CD = " & pKoushinDataTbl(1, Row) & " AND 売上日 = '" & pKoushinDataTbl(2, Row) & "'", xStr) = False Then
                            afChk_CsvDb = "WA_POS日別ﾁｹｯﾄ売上F"
                            Exit Function
'                            Call asIns_AK(TblNm, Row, FldCnt)
'                            afChk_CsvDb = False
'                            Exit For
                        End If
                    End Select
                End If
            Next xIdx
        
        Case "WA_POS日別時間売上F"
'            afChk_CsvDb = True
            For xIdx = 0 To (aglngKey - 1)
                If agstrKey(0, xIdx) = pKoushinDataTbl(0, Row) And agstrKey(1, xIdx) = pKoushinDataTbl(1, Row) And agstrKey(2, xIdx) = pKoushinDataTbl(2, Row) Then
                    pFlg = xIdx
                    Select Case CInt(agstrKey(3, xIdx))
                    Case 1
                        afChk_CsvDb = "WAK_POS日別時間売上F"
                        Exit Function
                    Case 0
                        afChk_CsvDb = "WA_POS日別時間売上F"
                        Exit Function
                    Case Else
                        If cDaoGetData("A_日別時間売上F", "企業CD", "企業CD = " & pKoushinDataTbl(0, Row) & " AND 店舗CD = " & pKoushinDataTbl(1, Row) & " AND 売上日 = '" & pKoushinDataTbl(2, Row) & "'", xStr) = False Then
'                            Call asIns_AK(TblNm, Row, FldCnt)
'                            afChk_CsvDb = False
'                            Exit For
                            afChk_CsvDb = "WA_POS日別時間売上F"
                            Exit Function
                        End If
                    End Select
                End If
            Next xIdx
        
        Case "WA_POS日別売上支払明細F"
            For xIdx = 0 To (aglngKey - 1)
                If agstrKey(0, xIdx) = pKoushinDataTbl(0, Row) And agstrKey(1, xIdx) = pKoushinDataTbl(1, Row) And agstrKey(2, xIdx) = pKoushinDataTbl(2, Row) Then
                    pFlg = xIdx
                    Select Case CInt(agstrKey(3, xIdx))
                    Case 1
                        afChk_CsvDb = "WAK_POS日別売上支払明細F"
                        Exit Function
                    Case 0
                        afChk_CsvDb = "WA_POS日別売上支払明細F"
                        Exit Function
                    Case Else
                        If cDaoGetData("A_日別売上支払明細F", "企業CD", "企業CD = " & pKoushinDataTbl(0, Row) & " AND 店舗CD = " & pKoushinDataTbl(1, Row) & " AND 売上日 = '" & pKoushinDataTbl(2, Row) & "'", xStr) = False Then
                            afChk_CsvDb = "WA_POS日別売上支払明細F"
                            Exit Function
'                            Call asIns_AK(TblNm, Row, FldCnt)
'                            afChk_CsvDb = False
'                            Exit For
                        End If
                    End Select
                End If
            Next xIdx
            
        Case "WA_POS日別ﾒﾆｭｰF"
'            afChk_CsvDb = True
            For xIdx = 0 To (aglngKey - 1)
                If agstrKey(0, xIdx) = pKoushinDataTbl(0, Row) And agstrKey(1, xIdx) = pKoushinDataTbl(1, Row) And agstrKey(2, xIdx) = pKoushinDataTbl(2, Row) Then
                    pFlg = xIdx
                    Select Case CInt(agstrKey(3, xIdx))
                    Case 1
                        afChk_CsvDb = "WAK_POS日別ﾒﾆｭｰF"
                        Exit Function
                    Case 0
                        afChk_CsvDb = "WA_POS日別ﾒﾆｭｰF"
                        Exit Function
                    Case Else
                        If cDaoGetData("A_日別ﾒﾆｭｰF", "企業CD", "企業CD = " & pKoushinDataTbl(0, Row) & " AND 店舗CD = " & pKoushinDataTbl(1, Row) & " AND 売上日 = '" & pKoushinDataTbl(2, Row) & "'", xStr) = False Then
                            afChk_CsvDb = "WA_POS日別ﾒﾆｭｰF"
                            Exit Function
                        End If
                    End Select
                End If
            Next xIdx
         Case "A_ｻﾝｴﾊﾞｰ会計F"
            For xIdx = 0 To (aglngKey - 1)
                If agstrKey(0, xIdx) = pKoushinDataTbl(0, Row) And agstrKey(1, xIdx) = pKoushinDataTbl(1, Row) And agstrKey(2, xIdx) = pKoushinDataTbl(2, Row) Then
                    pFlg = xIdx
                    Select Case CInt(agstrKey(3, xIdx))
                    Case 1
                        afChk_CsvDb = "AK_ｻﾝｴﾊﾞｰ会計F"
                        Exit Function
                    Case 0
                        afChk_CsvDb = "A_ｻﾝｴﾊﾞｰ会計F"
                        Exit Function
                    Case Else
                        If cDaoGetData("A_ｻﾝｴﾊﾞｰ会計F", "企業CD", "企業CD = " & pKoushinDataTbl(0, Row) & " AND 店舗CD = " & pKoushinDataTbl(1, Row) & " AND 売上日 = '" & pKoushinDataTbl(2, Row) & "'", xStr) = False Then
                            afChk_CsvDb = "A_ｻﾝｴﾊﾞｰ会計F"
                            Exit Function
                        End If
                    End Select
                End If
            Next xIdx
         Case "A_ｻﾝｴﾊﾞｰ日報報告F"
            For xIdx = 0 To (aglngKey - 1)
                If agstrKey(0, xIdx) = pKoushinDataTbl(0, Row) And agstrKey(1, xIdx) = pKoushinDataTbl(1, Row) And agstrKey(2, xIdx) = pKoushinDataTbl(2, Row) Then
                    pFlg = xIdx
                    Select Case CInt(agstrKey(3, xIdx))
                    Case 1
                        afChk_CsvDb = "AK_ｻﾝｴﾊﾞｰ日報報告F"
                        Exit Function
                    Case 0
                        afChk_CsvDb = "A_ｻﾝｴﾊﾞｰ日報報告F"
                        Exit Function
                    Case Else
                        If cDaoGetData("A_ｻﾝｴﾊﾞｰ日報報告F", "企業CD", "企業CD = " & pKoushinDataTbl(0, Row) & " AND 店舗CD = " & pKoushinDataTbl(1, Row) & " AND 売上日 = '" & pKoushinDataTbl(2, Row) & "'", xStr) = False Then
                            afChk_CsvDb = "A_ｻﾝｴﾊﾞｰ日報報告F"
                            Exit Function
                        End If
                    End Select
                End If
            Next xIdx
         Case "A_ｻﾝｴﾊﾞｰ売上伝票HF"
            For xIdx = 0 To (aglngKey - 1)
                If agstrKey(0, xIdx) = pKoushinDataTbl(0, Row) And agstrKey(1, xIdx) = pKoushinDataTbl(1, Row) And agstrKey(2, xIdx) = pKoushinDataTbl(2, Row) Then
                    pFlg = xIdx
                    Select Case CInt(agstrKey(3, xIdx))
                    Case 1
                        afChk_CsvDb = "AK_ｻﾝｴﾊﾞｰ売上伝票HF"
                        Exit Function
                    Case 0
                        afChk_CsvDb = "A_ｻﾝｴﾊﾞｰ売上伝票HF"
                        Exit Function
                    Case Else
                        If cDaoGetData("A_ｻﾝｴﾊﾞｰ売上伝票HF", "企業CD", "企業CD = " & pKoushinDataTbl(0, Row) & " AND 店舗CD = " & pKoushinDataTbl(1, Row) & " AND 売上日 = '" & pKoushinDataTbl(2, Row) & "'", xStr) = False Then
                            afChk_CsvDb = "A_ｻﾝｴﾊﾞｰ売上伝票HF"
                            agstrKey(3, xIdx) = 0
                            Exit Function
                        End If
                    End Select
                End If
            Next xIdx
         Case "A_ｻﾝｴﾊﾞｰ売上伝票MF"
            For xIdx = 0 To (aglngKey - 1)
                If agstrKey(0, xIdx) = pKoushinDataTbl(0, Row) And agstrKey(1, xIdx) = pKoushinDataTbl(1, Row) And agstrKey(2, xIdx) = pKoushinDataTbl(2, Row) Then
                    pFlg = xIdx
                    Select Case CInt(agstrKey(3, xIdx))
                    Case 1
                        afChk_CsvDb = "AK_ｻﾝｴﾊﾞｰ売上伝票MF"
                        Exit Function
                    Case 0
                        afChk_CsvDb = "A_ｻﾝｴﾊﾞｰ売上伝票MF"
                        Exit Function
                    Case Else
                        If cDaoGetData("A_ｻﾝｴﾊﾞｰ売上伝票MF", "企業CD", "企業CD = " & pKoushinDataTbl(0, Row) & " AND 店舗CD = " & pKoushinDataTbl(1, Row) & " AND 売上日 = '" & pKoushinDataTbl(2, Row) & "'", xStr) = False Then
                            afChk_CsvDb = "A_ｻﾝｴﾊﾞｰ売上伝票MF"
                            agstrKey(3, xIdx) = 0
                            Exit Function
                        End If
                    End Select
                End If
            Next xIdx
         Case "A_券売機日別ﾒﾆｭｰF"
            If cDaoGetData("A_日別ﾒﾆｭｰF", "純売上", "企業CD = " & pKoushinDataTbl(0, Row) & " AND 店舗CD = " & pKoushinDataTbl(1, Row) & " AND 売上日 = '" & pKoushinDataTbl(2, Row) & "'", xUri) = False Then
                afChk_CsvDb = "WAK_POS日別売上F"
                Call asInsRegit(pKoushinDataTbl(0, Row), pKoushinDataTbl(1, Row), pKoushinDataTbl(2, Row), 1)
                Exit Function
            Else
                If xUri = CCur(pKoushinDataTbl(16, Row)) Then
                    afChk_CsvDb = "WAK_POS日別売上F"
                    Call asInsRegit(pKoushinDataTbl(0, Row), pKoushinDataTbl(1, Row), pKoushinDataTbl(2, Row), 1)
                    Exit Function
                End If
            End If
         
    End Select

End Function

Private Sub asInsRegit(pKigyo As String, pTenpo As String, pDate As String, pFlg As Integer)
'************************************************************************
'*  関数名　　: asInsRegit()
'*  版数　　　: 001
'*  機能概要　: 保留テーブル登録
'*  引数　　　: pKigyo:企業CD,pTenpo:店舗CD,pDate:売上日,pFlg:(0:WA*,1:WAK*)
'*  戻り値　　:
'*  備考　　　:
'*  更新履歴　: 2003/06/02 Ver 001 版数を001とする  by 山村
'************************************************************************
    ReDim Preserve agstrKey(9, aglngKey)
    agstrKey(0, aglngKey) = pKigyo
    agstrKey(1, aglngKey) = pTenpo
    agstrKey(2, aglngKey) = pDate
    agstrKey(3, aglngKey) = pFlg
    agstrKey(4, aglngKey) = 0
    agstrKey(5, aglngKey) = 0
    agstrKey(6, aglngKey) = 0
    agstrKey(7, aglngKey) = 0
    agstrKey(8, aglngKey) = 0
    agstrKey(9, aglngKey) = 0
    aglngKey = aglngKey + 1
End Sub

Public Sub cfDatSyori(pDatNm As String)
'ダミー関数
End Sub

Public Sub asErrorLog_gap070(pPath As String, apIdx As Integer, apMsg As String, apLogNm As String)
'************************************************************************
'*  関数名　　: asErrorLog_text
'*  版数　　　: 001
'*  機能概要　: ログの吐きだし(Text)
'*  引数　　　: apIdx:行 , apMsg:ﾒｯｾｰｼﾞ, apLogNm:ログファイル名
'*  戻り値　　:
'*  備考　　　:
'*  更新履歴　: 2002/01/07 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apErrorFileName As String
Dim xFreefile As Integer
Dim xFilelength As Long
Dim xMsg As String

    xMsg = apIdx & ":" & apMsg & Chr(13) & Chr(10)
'ﾛｸﾞ出力用
    xFreefile = FreeFile
    apErrorFileName = pPath & "\" & apLogNm
    Open apErrorFileName For Binary Access Write As xFreefile
    xFilelength = LOF(xFreefile)
    Put xFreefile, xFilelength + 1, xMsg
    Close xFreefile
End Sub

Private Function fGetTankaJikan2(KigyoCd As Currency, TenpoCD As Long, KnmNo As Integer, MD As String, ByRef aparyUp() As Variant, ByRef KihonUp() As Currency, Optional LoopFlg As Integer = 0) As Integer
'************************************************************************
'*  関数名　　: Private Function fGetTankaJikan2()
'*  版数　　　: 001
'*  機能概要　: データ取得(SQLServer用)
'*  引数　　　: KigyoCD:企業コード,TenpoCD:店舗コード,KnmNo:0～6:日～土,7:祭日,MD:日付
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/04/21 Ver 001 版数を001とする  by 土谷
'************************************************************************
Dim xSql As String
Dim xRs As ADODB.Recordset
Dim xIdx1 As Long           'ループカウンタ
Dim xIdx2 As Long           'ループカウンタ
Dim xColCnt As Long
Dim WKbn As Integer         '適用区分を格納

    '***    ｴﾗｰ処理ﾙｰﾁﾝ(ErrorHandler)を有効にする  ***
    
    On Error GoTo ErrorHandler
    
    xSql = " SELECT 適用区分" & _
    xSql = xSql & ",単価1開始時間,単価1UP設定,単価1UP設定区分"
    xSql = xSql & ",単価2開始時間,単価2UP設定,単価2UP設定区分"
    xSql = xSql & ",単価3開始時間,単価3UP設定,単価3UP設定区分"
    xSql = xSql & ",単価4開始時間,単価4UP設定,単価4UP設定区分"
    xSql = xSql & ",残業UP設定,残業UP設定区分,特殊日付FROM,特殊日付TO"
    xSql = xSql & ",深夜区分1,深夜区分2,深夜区分3,深夜区分4"
    xSql = xSql & ",基本単価UP設定,基本単価UP設定区分"
    'FROM
    xSql = xSql & " FROM M_単価時間設定"

    xSql = xSql & " WHERE 企業CD = " & KigyoCd
           
    If LoopFlg = 0 Then     '店舗CD
        xSql = xSql & " AND 業態CD = (SELECT 業態CD FROM M_店舗 WHERE 企業CD = " & KigyoCd & " AND 店舗CD = " & TenpoCD & ")"
        xSql = xSql & " AND 店舗CD = " & TenpoCD
    ElseIf LoopFlg = 1 Then '業態CD
        xSql = xSql & " AND 業態CD = (SELECT 業態CD FROM M_店舗 WHERE 企業CD = " & KigyoCd & " AND 店舗CD = " & TenpoCD & ")"
        xSql = xSql & " AND 店舗CD = 0"
    ElseIf LoopFlg = 2 Then '企業CD
        xSql = xSql & " AND 業態CD = 0"
        xSql = xSql & " AND 店舗CD = 0"
    End If
    
    xSql = xSql & " ORDER BY 適用区分"
    
    Set xRs = New ADODB.Recordset
    
'    Erase aparyUp()
    xRs.ActiveConnection = adoConn
    xRs.Source = xSql
    xRs.CursorType = adOpenKeyset
    xRs.LockType = adLockReadOnly
    xRs.Open
    
    If xRs.EOF = True Then
        If LoopFlg = 2 Then
            xRs.Close
            Set xRs = Nothing
            xSql = "SELECT 0" & _
                  ",単価1開始時間,0,0" & _
                  ",単価2開始時間,0,0" & _
                  ",単価3開始時間,0,0" & _
                  ",単価4開始時間,0,0" & _
                  ",0,0,'',''" & _
                  ",深夜区分1,深夜区分2,深夜区分3,深夜区分4" & _
                  ",0,0" & _
                  " FROM M_勤怠基本" & _
                  " WHERE 企業CD=" & KigyoCd
                  
            Set xRs = New ADODB.Recordset
            xRs.ActiveConnection = adoConn
            xRs.Source = xSql
            xRs.CursorType = adOpenKeyset
            xRs.LockType = adLockReadOnly
            xRs.Open
            If xRs.EOF = True Then
                Exit Function                       '０件の時処理を抜ける
                fGetTankaJikan2 = SQL_DATA_NONE        '戻り値セット
            End If
        Else
            Select Case fGetTankaJikan2(KigyoCd, TenpoCD, KnmNo, MD, aparyUp, KihonUp, LoopFlg + 1)
                Case SQL_SUCCESS
                    fGetTankaJikan2 = SQL_SUCCESS      '戻り値セット
                    xRs.Close
                    Set xRs = Nothing
                    Exit Function                       '０件の時処理を抜ける
                Case SQL_NG
                    fGetTankaJikan2 = SQL_NG       '戻り値セット
                    xRs.Close
                    Set xRs = Nothing
                    Exit Function                       '０件の時処理を抜ける
                Case SQL_DATA_NONE
                    fGetTankaJikan2 = SQL_DATA_NONE       '戻り値セット
                    xRs.Close
                    Set xRs = Nothing
                    Exit Function                       '０件の時処理を抜ける
            End Select
        End If
    End If
    
    xColCnt = xRs.Fields.Count              '列数設定

'    ReDim aparyUp(xColCnt - 1)
    
    Dim SyuKbn As Integer
    Select Case KnmNo
        Case 1, 2, 3, 4, 5      '平日
            SyuKbn = 0
        Case 6                  '土曜
            SyuKbn = 1
        Case 0, 7               '日祝
            SyuKbn = 2
    End Select

    fGetTankaJikan2 = SQL_DATA_NONE
    
    '----------------------------------------'
    '-- 土日のﾃﾞｰﾀがなければ平日を取得する --'
    '----------------------------------------'
    
    Do While (Not xRs.EOF)
        Select Case xRs.Fields(0)
            Case 0
                ReDim aparyUp(xColCnt - 1)
                For xIdx2 = 0 To xColCnt - 1
                    Select Case xIdx2
                        Case 21, 22
                            If IsNull(xRs.Fields(xIdx2)) Or xRs.Fields(xIdx2) = 0 Then
                                KihonUp(xIdx2 - 21) = 0
                            Else
                                KihonUp(xIdx2 - 21) = xRs.Fields(xIdx2)
                            End If
                        Case 1, 4, 7, 10, 15, 16     'VARCHAR
                            If IsNull(xRs.Fields(xIdx2)) Then
                                aparyUp(xIdx2) = ""
                            Else
                                aparyUp(xIdx2) = xRs.Fields(xIdx2)
                            End If
                        Case Else                   'NUMERIC
                            If IsNull(xRs.Fields(xIdx2)) Or xRs.Fields(xIdx2) = 0 Then
                                aparyUp(xIdx2) = 0
                            Else
                                aparyUp(xIdx2) = xRs.Fields(xIdx2)
                            End If
                    End Select
                Next xIdx2
                
                fGetTankaJikan2 = SQL_SUCCESS

            Case SyuKbn
                ReDim aparyUp(xColCnt - 1)
                For xIdx2 = 0 To xColCnt - 1
                    Select Case xIdx2
                        Case 21, 22
                            If IsNull(xRs.Fields(xIdx2)) Or xRs.Fields(xIdx2) = 0 Then
                                KihonUp(xIdx2 - 21) = 0
                            Else
                                KihonUp(xIdx2 - 21) = xRs.Fields(xIdx2)
                            End If
                        Case 1, 4, 7, 10, 15, 16     'VARCHAR
                            If IsNull(xRs.Fields(xIdx2)) Then
                                aparyUp(xIdx2) = ""
                            Else
                                aparyUp(xIdx2) = xRs.Fields(xIdx2)
                            End If
                        Case Else                   'NUMERIC
                            If IsNull(xRs.Fields(xIdx2)) Or xRs.Fields(xIdx2) = 0 Then
                                aparyUp(xIdx2) = 0
                            Else
                                aparyUp(xIdx2) = xRs.Fields(xIdx2)
                            End If
                    End Select
                Next xIdx2
                
                fGetTankaJikan2 = SQL_SUCCESS

            Case 3, 4, 5
            '特殊日付内かどうかのチェックを行う
                If xRs.Fields(15) <= xRs.Fields(16) Then
                    If xRs.Fields(15) <= MD And xRs.Fields(16) >= MD Then
                        ReDim aparyUp(xColCnt - 1)
                        For xIdx2 = 0 To xColCnt - 1
                            Select Case xIdx2
                                Case 21, 22
                                    If IsNull(xRs.Fields(xIdx2)) Or xRs.Fields(xIdx2) = 0 Then
                                        KihonUp(xIdx2 - 21) = 0
                                    Else
                                        KihonUp(xIdx2 - 21) = xRs.Fields(xIdx2)
                                    End If
                                Case 1, 4, 7, 10, 15, 16     'VARCHAR
                                    If IsNull(xRs.Fields(xIdx2)) Then
                                        aparyUp(xIdx2) = ""
                                    Else
                                        aparyUp(xIdx2) = xRs.Fields(xIdx2)
                                    End If
                                Case Else                   'NUMERIC
                                    If IsNull(xRs.Fields(xIdx2)) Or xRs.Fields(xIdx2) = 0 Then
                                        aparyUp(xIdx2) = 0
                                    Else
                                        aparyUp(xIdx2) = xRs.Fields(xIdx2)
                                    End If
                            End Select
                        Next xIdx2
                        fGetTankaJikan2 = SQL_SUCCESS
                    End If
                Else    '年越し
                    If (xRs.Fields(15) <= MD And MD <= "12/31") Or _
                        (xRs.Fields(16) > MD And "01/01" <= MD) Then
                        For xIdx2 = 0 To xColCnt - 1
                            Select Case xIdx2
                                Case 1, 4, 7, 10, 15, 16     'VARCHAR
                                    If IsNull(xRs.Fields(xIdx2)) Then
                                        aparyUp(xIdx2) = ""
                                    Else
                                        aparyUp(xIdx2) = xRs.Fields(xIdx2)
                                    End If
                                Case Else                   'NUMERIC
                                    If IsNull(xRs.Fields(xIdx2)) Or xRs.Fields(xIdx2) = 0 Then
                                        aparyUp(xIdx2) = 0
                                    Else
                                        aparyUp(xIdx2) = xRs.Fields(xIdx2)
                                    End If
                            End Select
                        Next xIdx2
                        fGetTankaJikan2 = SQL_SUCCESS
                    End If
                End If
                

        End Select
        xRs.MoveNext
    Loop
    
    dbRecCnt = xIdx1
    xRs.Close
    Set xRs = Nothing
    Exit Function

'*------------------*
'*   異常終了処理   *
'*------------------*
ErrorHandler:
    fGetTankaJikan2 = SQL_NG
    dbErrNumber = Err.Number
    dbErrDescription = Err.Description
    Call csPutLog("fGetTankaJikan2", dbErrDescription, "Err_gap070")
    On Error GoTo 0

End Function

Private Function afExecuteProcedure(vKigyoCd As Long, vShainCd As Long, vNengapi As String) As Boolean
'************************************************************************
'*  関数名　　: afExecuteProcedure
'*  版数　　　: 001
'*  機能概要　: ﾌﾟﾛｼｰｼﾞｬ[PB_勤怠ｻﾌﾞ更新]を起動
'*  引数　　　: vKigyoCd  : 企業CD
'*  　　　　　: vShainCd  : 社員CD
'*  　　　　　: vNengappi : 年月日
'*  戻り値　　: True:処理成功 / False:処理失敗
'*  備考　　　:
'*  更新履歴　: 2010/05/17 Ver 001 版数を001とする by 神田
'************************************************************************
Dim xObjCommand As Variant 'ｺﾏﾝﾄﾞ
Dim xErrCd      As Integer 'ｴﾗｰCD

On Error GoTo ErrorHandler

    afExecuteProcedure = False

    'ｵﾌﾞｼﾞｪｸﾄ生成
    Set xObjCommand = CreateObject("ADODB.Command")
    
    'PB_勤怠ｻﾌﾞ更新
    With xObjCommand
        'ｺﾈｸﾄ
        Set .ActiveConnection = adoConn
        'TimeOut時間の設定
        .CommandTimeout = TIME_OUT
        'ｺﾏﾝﾄﾞﾀｲﾌﾟをｽﾄｱﾄﾞに設定
        .CommandType = 4
        'ｽﾄｱﾄﾞ名設定
        .CommandText = "PB_勤怠ｻﾌﾞ更新"
        'ﾊﾟﾗﾒｰﾀ設定
        .Parameters.Append .CreateParameter("Return_Value", 3, 4)                   '結果戻り値
        .Parameters.Append .CreateParameter("KigyoCd", 3, 1, 8, CLng(vKigyoCd))     '企業CD
        .Parameters.Append .CreateParameter("ShainCd", 3, 1, 8, CLng(vShainCd))     '社員CD
        .Parameters.Append .CreateParameter("Nengapi", 200, 1, 10, CStr(vNengapi))  '年月日
        .Parameters.Append .CreateParameter("UserID", 200, 1, 8, "GAP070")     'ﾕｰｻﾞID
        
        '実行
        .Execute

    End With
        
    'ｴﾗｰｺｰﾄﾞｾｯﾄ
    xErrCd = xObjCommand.Parameters("Return_Value").Value

    'ｴﾗｰﾁｪｯｸ
    If xErrCd <> 0 Then
        Call csPutLog("afExecuteProcedure", "ﾌﾟﾛｼｰｼﾞｬ[PB_勤怠ｻﾌﾞ更新]の起動に失敗しました【企業CD】:" & vKigyoCd & "【社員CD】:" & vShainCd & "【年月日】:" & vNengapi, "Err_gap070")
        Exit Function
    End If

    afExecuteProcedure = True
    
    Exit Function

'*------------------*
'*   異常終了処理   *
'*------------------*
ErrorHandler:
    If dbErrDescription = "" Then
        dbErrDescription = Replace(Err.Description, "'", "")
    End If
    aglngErrorNumber = Err.Number
    Call csPutLog("afExecuteProcedure", Err.Description, "Err_gap070")
    
    On Error GoTo 0

End Function

Private Function afGetZei(ByVal vDate As String) As Currency
'************************************************************************
'*  関数名　　: afGetZei()
'*  機能概要　: 消費税率取得
'*  引数　　　: vDate:対象日付(yyyy/mm/dd)
'*  戻り値　  : 消費税率
'*  更新履歴　: Rev 11.7.22 新規作成 by oisi
'************************************************************************
Dim xSql As String
Dim xTemp() As String

    xSql = "SELECT 新消費税開始日,新消費税率,旧消費税率 FROM M_ｺﾝﾄﾛｰﾙ WHERE ID=1"

    Select Case cDaoSel2Mem(xSql, xTemp())
    Case SQL_SUCCESS
    
        If xTemp(0, 0) > vDate Then
            afGetZei = CCur(xTemp(2, 0))
        Else
            afGetZei = CCur(xTemp(1, 0))
        End If
        
    End Select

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
'*  更新履歴　: 2001/10/24 Ver 001 版数を001とする  by 宮城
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
'*  戻り値　　: 月度
'*  備考　　　:
'*  更新履歴　: 2001/07/18 Ver 001 版数を001とする  by 宮城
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
'*  更新履歴　: 2001/08/22 Ver 001 版数を001とする  by 大谷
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
ByRef xWeekCd As Currency, ByRef xHolidayKbn As Integer, ByVal xKigyo As Long, ByVal pFile As String) As Boolean
'************************************************************************
'*  関数名　　: Private Function GetDateData() As Boolean
'*  版数　　　: 001
'*  機能概要　: M_企業等からデータを取得する
'*  引数　　　: xDate           営業日付
'*  　　　　　: xUriageNendo    売上年度
'*  　　　　　: xWeekCd         週CD
'*  　　　　　: xHolidayKbn     休日区分
'*  戻り値　　: True : 成功 ,False : 異常終了
'*  備考　　　:
'*  更新履歴　: 2001/07/23 Ver 001 版数を001とする  by 志藤
'************************************************************************
Dim xRs As New Recordset
Dim i As Integer
Dim xTempStr As String
Dim xTemp As Variant

    GetDateData = False

On Error GoTo ErrorHandler

    'M_企業からデータを取得
    dbSQL = "SELECT 決算月,週初日,週初曜日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ,決算日 FROM M_企業 WHERE 企業CD = " & xKigyo
    xRs.ActiveConnection = adoConn
    xRs.Source = dbSQL
    xRs.CursorType = adOpenKeyset
    xRs.LockType = adLockOptimistic
    xRs.Open
    
    If xRs.EOF Then
        'ﾛｸﾞ出力
        'Call afchkErrCd(0, xKigyo, 0, pFile)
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
    
    If Not (cDaoGetData("M_店舗", "企業CD", "企業CD = " & pKigyoCd & " AND 店舗CD = " & pTenpoCd, xTemp)) Then
        'ﾛｸﾞ出力
        'Call afchkErrCd(0, xKigyo, pTenpoCd, pFile)
        Exit Function
    End If
    
    GetDateData = True
    
    Exit Function
'*------------------*
'*   異常終了処理    *
'*------------------*
ErrorHandler:
    xRs.Close
    Set xRs = Nothing
    agstrDBError = Replace(Err.Description, "'", "")
    Call csErrorSet(agstrDBError, agSysError(), "GetDateData")     'ASPITﾒｰﾙ設定
End Function

Private Function afGetKenbaikiCfg(ByRef pCfg() As String, ByVal pKigyo As String, ByVal pTenpo As String) As Boolean
'************************************************************************
'*  関数名　　: afGetKenbaikiCfg()
'*  機能概要　: 券売機設定取得
'*  引数　　　: pKigyo:企業CD、pTenpo:店舗CD
'*  戻り値　  : 券売機設定
'*  更新履歴　: Rev 11.7.22 新規作成 by oisi
'************************************************************************
Dim xSql As String
    
    afGetKenbaikiCfg = False
    
    xSql = "SELECT 消費税端数区分,ｸﾞﾙｰﾌﾟ振分設定"
    xSql = xSql & " FROM M_券売機設定"
    xSql = xSql & " WHERE 企業CD = " & pKigyo
    xSql = xSql & " AND 店舗CD = " & pTenpo

    Select Case cDaoSel2Mem(xSql, pCfg())
    Case SQL_NG, SQL_DATA_NONE
        ReDim pCfg(1, 0)
'        pCfg(0, 0) = 1
'        pCfg(1, 0) = 1
        Exit Function
    Case SQL_SUCCESS
    End Select
    
    afGetKenbaikiCfg = True
    
End Function


Private Function afFileCopy(ByVal vMotoPath As String, ByVal vCopyPath As String) As Boolean
'************************************************************************
'*  関数名　　: Private Function afFileCopy() As Boolean
'*  機能概要　: 指定フォルダ内のファイルのコピー処理
'*  引数　　　: vMotoPath　コピー元ファイルパス
'*            : vCopyPath　コピー先ファイルパス
'*  戻り値　　: True=正常、false =異常
'*  備考　　　:
'*  更新履歴　: Rev 12.6.26 新規作成 by 高木
'************************************************************************
Dim objfs As FileSystemObject
Dim objFolder As Folder
Dim objFile As File

On Error GoTo ErrorHandler

    afFileCopy = False
        
    Set objfs = New FileSystemObject
    Set objFolder = objfs.GetFolder(vMotoPath)
    
    '-- ファイル名の検索
    For Each objFile In objFolder.Files
    
''        Select Case apstrPos
''        Case 6  '-- BT-4000
            If Right(objFile.Name, 11) = "_BT4000.cab" Then
                
                '■ファイルコピー
                '-- フォルダ自動作成
                If Not objfs.FolderExists(vCopyPath) Then
                    objfs.CreateFolder (vCopyPath)
                End If
                '-- コピー処理
                objfs.CopyFile objFile, vCopyPath & objFile.Name
                
            End If
''        End Select
    Next
    Set objfs = Nothing
    Set objFolder = Nothing
    Set objFile = Nothing
        
    afFileCopy = True

    Exit Function
ErrorHandler:
    If dbErrDescription = "" Then
        dbErrDescription = Replace(Err.Description, "'", "")
    End If
    aglngErrorNumber = Err.Number
    Call csPutLog("afFileCopy", Err.Description, "Err_gap070")
    
    On Error GoTo 0

End Function

Private Function afFileDelete(ByVal rDelFolderPath As String) As Boolean
'************************************************************************
'*  関数名　　: Private Function afFileCopy() As Boolean
'*  機能概要　: 指定フォルダ内のファイルの削除処理
'*  引数　　　: rDelFolderPath    指定フォルダ
'*  戻り値　　: True=正常、false =異常
'*  備考　　　:
'*  更新履歴　: Rev 12.6.26 新規作成 by 高木
'************************************************************************
Dim objfs As FileSystemObject
Dim objFolder As Folder
Dim objFile As File

On Error GoTo ErrorHandler

    afFileDelete = False
        
    Set objfs = New FileSystemObject
    Set objFolder = objfs.GetFolder(rDelFolderPath)
    
    '-- ファイルの削除
    For Each objFile In objFolder.Files
    
''        Select Case apstrPos
''        Case 6  '-- BT-4000
            '-- ファイルの語尾が「_BT4000.cab」のファイルを削除
            If Right(objFile.Name, 11) = "_BT4000.cab" Then
                objfs.DeleteFile objFile
            End If
            
''        End Select
    Next
    Set objfs = Nothing
    Set objFolder = Nothing
    Set objFile = Nothing
        
    afFileDelete = True

    Exit Function
ErrorHandler:
    If dbErrDescription = "" Then
        dbErrDescription = Replace(Err.Description, "'", "")
    End If
    aglngErrorNumber = Err.Number
    Call csPutLog("afFileDelete", Err.Description, "Err_gap070")
    
    On Error GoTo 0

End Function

Private Sub afSetYenMark(rPath As String)
'************************************************************************
'*  関数名　　: Public Sub cSetYenMark()
'*  機能概要　: パス名の一番右に"\"or"/"がなければ付けて返却する
'*  引数　　　: rPath   As String (IN/OUT)
'*  戻り値　　: なし
'*  備考　　　: ""の時又は、一番右が"\"or"/"の時は何もせず終了
'*  更新履歴　: Rev 12.6.26 新規作成 by 高木
'************************************************************************

    '値無しエラー
    If rPath = "" Then Exit Sub

    '"\"のチェック
    If Not (Right(rPath, 1) = "\" Or Right(rPath, 1) = "/") Then
        rPath = rPath & "\"
    End If

End Sub
