Attribute VB_Name = "gsp130"
Option Explicit
Option Base 0

'************************************************************************************
'プログラム名：返品処理(Gsp130)
'更新履歴　　：Rev 1.0.0 2002/08/23 新規作成  by 山村
'機能概要　　：企業側より起こした新規伝票を出荷確定できるようにする
'　　　　　　：DATﾌｧｲﾙ作成及び入出荷予定伝票作成
'　　　　　　：2002/08/23現在FAX業者もDATにて作成
'更新履歴　　：Rev 1.1.0 2002/09/12 発注締時間に合わせて作成するように変更  by 山村
'更新履歴　　：Rev 4.1.28 2004/01/28 FTP業者のみDATを作るように修正  by 山村
'更新履歴　　：Rev 5.12.5 2005/12/05 DAT作成バグ修正  by 山村
'更新履歴　　：Rev 14.3.18 2014/3/18 S_入出荷予定伝票ｻﾌﾞHFへの登録処理を追加  by 佐藤
'更新履歴　　：Rev 18.4.4 発注日判定方法を修正 by 鈴木
'更新履歴　　：Rev 24.5.20 V2A9-1009 発注締異常終了時のリトライ処理追加の件 by 鈴木隆士
'************************************************************************************

'☆☆☆☆☆　変数宣言　☆☆☆☆☆
Private agaryTempDenp() As String   '全返品伝票
Private agaryDenp() As String       '今回対象伝票

'☆☆☆☆☆　構造体宣言　☆☆☆☆☆
Private Type Txt_Head               '伝票ﾍｯﾀﾞ
    Kubun As String * 1             'ﾚｺｰﾄﾞ区分 "H"固定
    Syubetu As String * 2           'ﾃﾞｰﾀ種別 "01"固定
    DenpyoNo As String * 8          '伝票番号
    HKigyoCd As String * 8          '発注企業CD
    TenpoCd As String * 4           '店舗CD
    BumonCd As String * 4           '部門CD
    DenpyoKubun As String * 1       '伝票区分
    ShiireDay As String * 8         '仕入日(yyyymmdd)
    SeisanDay As String * 8         '精算仕入日(yyyymmdd)
    JKigyoCd As String * 8          '受注企業CD
    EigyoCd As String * 3           '受注企業営業所CD
    HacchuKubun As String * 1       '発注区分 "0"固定
    Kamoku As String * 4            '科目CD
    Bikou As String * 66            '備考
    CRLF As String * 2              '改行ｺｰﾄﾞ
End Type
Private Type Txt_Head2              '伝票ﾍｯﾀﾞ--ｵﾌﾟｼｮﾝ
    Kubun2 As String * 1            'ﾚｺｰﾄﾞ区分 "H"固定
    Syubetu2 As String * 2          'ﾃﾞｰﾀ種別 "02"固定
    DenpyoNo2 As String * 8         '伝票番号
    HKigyoNm As String * 30         '発注企業名
    TenpoNm As String * 30          '店舗名
    JKigyoNm As String * 30         '受注企業名
    Bikou2 As String * 25           '備考
    CRLF2 As String * 2             '改行ｺｰﾄﾞ
End Type
Private Type Txt_Meisai             '伝票明細
    Kubun As String * 1             'ﾚｺｰﾄﾞ区分 "H"固定
    Syubetu As String * 2           'ﾃﾞｰﾀ種別 "03"固定
    DenpyoNo As String * 8          '伝票番号
    GyoNo As String * 2             '行番号
    KigyoSCd As String * 13         '企業商品CD
    ShiireSCd As String * 13        '仕入先商品CD
    Tanisu As String * 10           '発注単位数
    Lotsu As String * 8             '発注ロット数
    Tani As String * 8              '発注単位
    Fugou As String * 1             '数量符号
    Suryo As String * 10            '数量
    Gentanka As String * 9          '原単価
    GenkaFugou As String * 1        '原価金額符号
    GenkaKin As String * 10         '原価金額
    Bikou As String * 30            '備考
    CRLF As String * 2              '改行ｺｰﾄﾞ
End Type
Private Type Txt_Meisai2            '伝票明細--ｵﾌﾟｼｮﾝ
    Kubun2 As String * 1            'ﾚｺｰﾄﾞ区分 "H"固定
    Syubetu2 As String * 2          'ﾃﾞｰﾀ種別 "04"固定
    DenpyoNo2 As String * 8         '伝票番号
    GyoNo2 As String * 2            '行番号
    ShohinNm As String * 50         '商品名
    Kikaku As String * 20           '規格
    Bikou2 As String * 43           '備考
    CRLF2 As String * 2             '改行ｺｰﾄﾞ
End Type

Private Type FTP_Head               'ﾌｧｲﾙﾍｯﾀﾞ
    Kubun As String * 1             'ﾚｺｰﾄﾞ区分 "A"固定
    Syubetu As String * 2           'ﾃﾞｰﾀ種別 "00"固定
    SyoriDate As String * 8         'ﾃﾞｰﾀ処理日付(yyyymmdd)
    Time As String * 6              'ﾃﾞｰﾀ処理時間(hhnnss)
    Date As String * 8              'ﾃﾞｰﾀ日付(yyyymmdd)
    HKigyoCd As String * 8          '発注企業CD
    JKigyoCd As String * 8          '受注企業CD
    EigyoCd As String * 3           '受注企業営業所CD
    size As String * 3              'ﾚｺｰﾄﾞｻｲｽﾞ "128"固定
    TestID As String * 1            'ﾃｽﾄID "0"固定
    Bikou As String * 78            '備考
    CRLF As String * 2              '改行ｺｰﾄﾞ
End Type
Private Type FTP_Foot               'ﾌｧｲﾙﾌｯﾀ
    Kubun As String * 1             'ﾚｺｰﾄﾞ区分 "Z"固定
    Syubetu As String * 2           'ﾃﾞｰﾀ種別 "00"固定
    SyoriDate As String * 8         'ﾃﾞｰﾀ処理日付(yyyymmdd)
    Time As String * 6              'ﾃﾞｰﾀ処理時間(hhnnss)
    Date As String * 8              'ﾃﾞｰﾀ日付(yyyymmdd)
    HKigyoCd As String * 8          '発注企業CD
    JKigyoCd As String * 8          '受注企業CD
    EigyoCd As String * 3           '受注企業営業所CD
    Kensu As String * 6             'ﾚｺｰﾄﾞ件数
    Bikou As String * 76            '備考
    CRLF As String * 2              '改行ｺｰﾄﾞ
End Type

'☆☆☆☆☆　定数宣言　☆☆☆☆☆
Private Const CON_FILE_NAME As String = "siire"    'DATﾌｧｲﾙ名
'配列添え字
Private Const CON_KIGYOCD As Integer = 0    '企業CD
Private Const CON_KIGYONM As Integer = 1    '企業名称
Private Const CON_TENPOCD As Integer = 2    '店舗CD
Private Const CON_TENPONM As Integer = 3    '店舗名称
Private Const CON_BUMONCD As Integer = 4    '部門CD
Private Const CON_SHIIRECD As Integer = 5   '仕入先CD
Private Const CON_SHIIRENM As Integer = 6   '仕入先名称
Private Const CON_EIGYOCD As Integer = 7    '営業所CD
Private Const CON_KAMOKUCD As Integer = 8   '科目CD
Private Const CON_DENPKBN As Integer = 9    '伝票区分
Private Const CON_SHIIREDAY As Integer = 10 '仕入日(発注日)
Private Const CON_DENPNO As Integer = 11    '伝票番号
Private Const CON_LINENO As Integer = 12    '行番号
Private Const CON_KSYOKUCD As Integer = 13  '企業食材CD
Private Const CON_KSYOKUNM As Integer = 14  '企業食材名称
Private Const CON_GSYOKUCD As Integer = 15  '業者食材CD
Private Const CON_SIIRESU As Integer = 16   '仕入数量
Private Const CON_TANKA As Integer = 17     '単価
Private Const CON_KINGAKU As Integer = 18   '仕入金額
Private Const CON_IRISU As Integer = 19     '入り数
Private Const CON_TANINM As Integer = 20    '発注単位名称
Private Const CON_KIKAKU As Integer = 21    '規格
Private Const CON_PATH As Integer = 22      '受注ﾊﾟｽ
Private Const CON_FLG As Integer = 23       '更新ﾌﾗｸﾞ
Private Const CON_SEISANDAY As Integer = 24 '精算仕入日(納品日)
Private agLogFlg As String          'ﾛｸﾞ吐出しﾌﾗｸﾞ(INIより取得)

'ﾒｲﾝ処理
Sub Main()
Dim xStratTime As String        '起動時間
Dim xEndTime As String          '終了時間
Dim xRetryLimit As Integer
Dim xRetryWaitSecond As Integer

    ' INIﾌｧｲﾙ情報取得
    xRetryLimit = Trim(INIGetSettingString("OPEN_DB_CONNECTION_CONFIG", "RETRY_LIMIT", CurDir & "\GSP130.INI"))
    
    If xRetryLimit < 0 Then
        xRetryLimit = 3
    End If
        
    xRetryWaitSecond = Trim(INIGetSettingString("OPEN_DB_CONNECTION_CONFIG", "RETRY_WAIT_SECOND", CurDir & "\GSP130.INI"))
    
    If xRetryWaitSecond <= 0 Then
        xRetryWaitSecond = 1
    End If

    agLogFlg = Trim(INIGetSettingString("LOG", "GSP130", CurDir & "\CONST.INI"))
    If agLogFlg = "" Then agLogFlg = "0"

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("Main", "処理開始", "gsp130", CInt(agLogFlg))


    xStratTime = Format(Now, "yyyy/mm/dd hh:nn:ss")     '起動時間取得
    'ﾃﾞｰﾀﾍﾞｰｽ接続
    If Not (cfConnectDatabaseWithRetry(xRetryLimit, xRetryWaitSecond)) Then
        Call csPutLog("cfConnectDatabase", "ﾃﾞｰﾀﾍﾞｰｽ接続ｴﾗｰ", "Err_gsp130")
        Exit Sub
    End If
    
On Error GoTo Error_Proc
    
    'ﾒｰﾙ配信用配列ｸﾘｱ
    Erase agstrLogData
    'ｴﾗｰ配列ｸﾘｱ
    Erase agstrError
    
    '対象ﾃﾞｰﾀ取得
    Select Case afGetData(xStratTime)
    Case SQL_SUCCESS
        Select Case afSearchData(xStratTime)
        Case SQL_SUCCESS
            'ﾒｲﾝ処理
            If Not (afSubMain(xStratTime)) Then GoTo Error_Proc
        Case SQL_NG
            'ｴﾗｰ時
            GoTo Error_Proc
        End Select
    Case SQL_NG
        'ｴﾗｰ時
        GoTo Error_Proc
    End Select
    
    '終了処理
    xEndTime = Format(Now, "yyyy/mm/dd hh:nn:ss")       '終了時間取得
    Call csInsBatchLog("gsp130", xStratTime, xEndTime, "正常終了")
    Call asSetLogData(xStratTime, xEndTime)
    Call csLMailSet(agstrLogData())
    'ﾃﾞｰﾀﾍﾞｰｽ接続解除
    Call cfCloseDatabase
  
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("Main", "処理終了", "gsp130", CInt(agLogFlg))
  
Exit Sub

'異常時処理
Error_Proc:

    '終了処理
    xEndTime = Format(Now, "yyyy/mm/dd hh:nn:ss")       '終了時間取得
'    Call asErrorLog_text(0, Format(Now, "yyyy/mm/dd hh:nn:ss") & ":" & CStr(dbErrDescription) & "(" & dbErrNumber & ")", "err_gsp130")
    Call csPutLog("Main", "ﾃﾞｰﾀﾍﾞｰｽ接続ｴﾗｰ", "Err_gsp130")
    Call csInsBatchLog("gsp130", xStratTime, xEndTime, Replace(dbErrDescription, "'", ""))
    Call asSetLogData(xStratTime, xEndTime)
    Call csLMailSet(agstrLogData())
    'ﾃﾞｰﾀﾍﾞｰｽ接続解除
    Call cfCloseDatabase
    
End Sub

Private Function afSubMain(pKoushinTime As String) As Boolean
'************************************************************************
'* 関数名　　: afSubMain()
'* 版数　　　: 001
'* 機能概要　: ﾒｲﾝ処理
'* 引数　　　: xKoushinTime:開始時間
'* 戻り値　　: True:成功 False:失敗
'* 備考　　　:
'* 更新履歴　: 2002/08/22 Ver 001 版数を001とする  by 山村
'* 更新履歴　: 2007/07/13 Rev 7.7.13 バグ修正(ﾌｯﾀｰが正常に出力されない)  by 飯塚
'************************************************************************
Dim xIdx As Integer                 'ｶｳﾝﾀ
Dim xShiiresaki As Long             '仕入先CD
Dim xEigyo As Integer               '営業所CD
Dim xKigyo As Long                  '企業CD
Dim xDenpyo As Long                 '伝票番号
Dim xFilePath As String             '仕入先ﾌｧｲﾙﾊﾟｽ
Dim xFileTempPath As String         'Tempﾌｧｲﾙﾊﾟｽ
Dim xFreeFileNo_Temp As Integer     'ﾌﾘｰﾌｧｲﾙﾅﾝﾊﾞｰ(Temp)
Dim xDatCreateFlg As Integer        'DAT作成ﾌﾗｸﾞ(0:作成,1:無視)
Dim xLineCnt As Integer             '行数
Dim xHedFlg As Boolean

On Error GoTo Error_Proc

    afSubMain = False

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afSubMain", "ﾒｲﾝ処理", "gsp130", CInt(agLogFlg))

    'ﾌﾞﾚｲｸｷｰ設定
    xShiiresaki = 0
    xEigyo = 0
    xKigyo = 0
    xDenpyo = 0
    
    xLineCnt = 0
    xHedFlg = False
    
    'ﾊﾟｽ設定(Temp)
    xFileTempPath = CurDir & "\" & CON_FILE_NAME & Format(Now, "hhmmss") & ".tmp"
    '同一ﾌｧｲﾙが存在したら削除(基本的にはありえない)
    If Dir(xFileTempPath) <> "" Then
        Kill xFileTempPath
    End If
   
    '仕入先・営業所単位でﾙｰﾌﾟ
    For xIdx = 0 To UBound(agaryDenp, 2)
        
        '企業 Or 仕入先 Or 営業所ﾌﾞﾚｲｸ (Rev 7.7.13 企業追加)
'        If xShiiresaki <> CLng(agaryDenp(CON_SHIIRECD, xIdx)) Or xEigyo <> CInt(agaryDenp(CON_EIGYOCD, xIdx)) Then
        If xShiiresaki <> CLng(agaryDenp(CON_SHIIRECD, xIdx)) Or _
            xEigyo <> CInt(agaryDenp(CON_EIGYOCD, xIdx)) Or _
              xKigyo <> CLng(agaryDenp(CON_KIGYOCD, xIdx)) Then
            
            If xIdx <> 0 Then       '1件目のﾃﾞｰﾀは対象外
                If agaryDenp(CON_PATH, xIdx - 1) <> "" Then
                    'FTPﾌｯﾀ付加
                    If xHedFlg = True Then
                        'ﾌｯﾀ作成 (Rev 7.7.13 引数修正)
'                        If Not (afPutFtpFoot(xIdx, xFreeFileNo_Temp, pKoushinTime, xLineCnt)) Then GoTo Error_Proc
                        If Not (afPutFtpFoot(xIdx - 1, xFreeFileNo_Temp, pKoushinTime, xLineCnt)) Then GoTo Error_Proc
                        xHedFlg = False
                    End If
                    
                    xLineCnt = 0
                    'ﾌｧｲﾙのｸﾛｰｽﾞ(Tempﾌｧｲﾙ)
                    If Not (afFileClose(xFreeFileNo_Temp)) Then GoTo Error_Proc
                    'ﾊﾟｽ設定(Temp)
                    xFilePath = agaryDenp(CON_PATH, xIdx - 1) & CON_FILE_NAME
                    'ﾊﾟｽの存在ﾁｪｯｸ
                    If Not (afChkPath(agaryDenp(CON_PATH, xIdx - 1))) Then GoTo Error_Proc
                    'ﾌｧｲﾙの移動
                    If Not (afMoveDat(xFilePath, xFileTempPath)) Then GoTo Error_Proc
                End If
                'ｺﾐｯﾄ
                adoConn.CommitTrans
            End If
                        
            adoConn.BeginTrans  'ﾄﾗﾝｻﾞｸｼｮﾝ開始
            '☆☆☆　Tempﾌｧｲﾙ初期処理　☆☆☆
            If agaryDenp(CON_PATH, xIdx) <> "" Then
                'ﾊﾟｽ設定(Temp)
                xFileTempPath = CurDir & "\" & CON_FILE_NAME & Format(Now, "hhmmss") & ".tmp"
                'ﾌﾘｰﾌｧｲﾙﾅﾝﾊﾞｰ取得
                xFreeFileNo_Temp = FreeFile
                If Not (afFileOpen(xFileTempPath, xFreeFileNo_Temp)) Then GoTo Error_Proc
            End If
            xKigyo = 0  '企業CDを初期化
        End If
        
        '伝票番号ﾌﾞﾚｲｸ
        If xDenpyo <> CLng(agaryDenp(CON_DENPNO, xIdx)) Or xKigyo <> CLng(agaryDenp(CON_KIGYOCD, xIdx)) Then
            '変数初期化(DAT作成ﾌﾗｸﾞ)
            xDatCreateFlg = 0
            '入出荷予定伝票作成,仕入伝票更新
            Select Case (afUpdDenp(CLng(agaryDenp(CON_DENPNO, xIdx)), CLng(agaryDenp(CON_KIGYOCD, xIdx)), CInt(agaryDenp(CON_FLG, xIdx)), pKoushinTime))
            Case SQL_SUCCESS
                If agaryDenp(CON_PATH, xIdx) <> "" Then
'                    If xKigyo <> CLng(agaryDenp(CON_KIGYOCD, xIdx)) Then
                    If xHedFlg = False Then
                        'FTPﾍｯﾀﾞ付加
                        xHedFlg = True
                        If Not (afPutFtpHedder(xIdx, xFreeFileNo_Temp, pKoushinTime)) Then GoTo Error_Proc
                    End If
                    'DAT(Temp)ﾌｧｲﾙ書込(ﾍｯﾀﾞ)
                    If Not (afPutDatHedder(xIdx, xFreeFileNo_Temp)) Then GoTo Error_Proc
                    xLineCnt = xLineCnt + 2
                End If
            Case SQL_DATA_NONE
                xDatCreateFlg = 1
            Case SQL_NG
                GoTo Error_Proc
            End Select
        End If
        
        'DAT(Temp)ﾌｧｲﾙ書込(ﾒｲｻｲ)
        If xDatCreateFlg = 0 Then   'ﾃﾞｰﾀ取得後に伝票が更新されていた場合は処理対象としない
            If agaryDenp(CON_PATH, xIdx) <> "" Then
                If Not (afPutDatMeisai(xIdx, xFreeFileNo_Temp)) Then GoTo Error_Proc
                xLineCnt = xLineCnt + 2
            End If
        End If
        
        xShiiresaki = CLng(agaryDenp(CON_SHIIRECD, xIdx))
        xEigyo = CInt(agaryDenp(CON_EIGYOCD, xIdx))
        xKigyo = CLng(agaryDenp(CON_KIGYOCD, xIdx))
        xDenpyo = CLng(agaryDenp(CON_DENPNO, xIdx))
        
    Next
    
    '☆☆☆　最終ﾃﾞｰﾀ処理　☆☆☆
    If agaryDenp(CON_PATH, xIdx - 1) <> "" Then
        'FTPﾌｯﾀ付加
        If xHedFlg = True Then
            If Not (afPutFtpFoot(xIdx - 1, xFreeFileNo_Temp, pKoushinTime, xLineCnt)) Then GoTo Error_Proc
        End If
        'ﾌｧｲﾙのｸﾛｰｽﾞ(Tempﾌｧｲﾙ)
        If Not (afFileClose(xFreeFileNo_Temp)) Then GoTo Error_Proc
        'ﾊﾟｽ設定(Temp)
        xFilePath = agaryDenp(CON_PATH, xIdx - 1) & CON_FILE_NAME
        'ﾊﾟｽの存在ﾁｪｯｸ
        If Not (afChkPath(agaryDenp(CON_PATH, xIdx - 1))) Then GoTo Error_Proc
        'ﾌｧｲﾙの移動
        If Not (afMoveDat(xFilePath, xFileTempPath)) Then GoTo Error_Proc
    End If
    'ｺﾐｯﾄ
    adoConn.CommitTrans
    
    afSubMain = True
    
    
Exit Function

'異常時処理
Error_Proc:

    'ﾛｰﾙﾊﾞｯｸ
    adoConn.RollbackTrans
'    Call asErrorLog_text(1, Format(Now, "yyyy/mm/dd hh:nn:ss") & ":" & CStr(Err.Description) & "(" & Err.Number & ")", "err_gsp130")
    Call csPutLog("afSubMain", CStr(Err.Description), "Err_gsp130")
    
    'ﾌｧｲﾙのｸﾛｰｽﾞ
    If Not (afFileClose(xFreeFileNo_Temp)) Then GoTo Error_Proc
    'Tempファイル削除
    If Dir(xFileTempPath) <> "" Then
        Kill xFileTempPath
    End If

End Function

Private Function afGetData(pKoushinTime As String) As Integer
'************************************************************************
'* 関数名　　: afGetData()
'* 版数　　　: 001
'* 機能概要　: 対象ﾃﾞｰﾀの取得
'* 引数　　　: pKoushinTime:開始時間
'* 戻り値　　: True:成功 False:失敗
'* 備考　　　:
'* 更新履歴　: 2002/08/21 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xResult As Integer  '検索結果
Dim xSql As String      'SQL文

    '対象伝票データ格納配列初期化
    Erase agaryDenp
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afGetData", "対象ﾃﾞｰﾀの取得", "gsp130", CInt(agLogFlg))
    
    adoConn.CommandTimeout = TIME_OUT
    
    xSql = "EXECUTE PS_返品処理 '" & pKoushinTime & "'"
    
    xResult = cDaoSel2Mem(xSql, agaryTempDenp())
    If xResult = SQL_NG Then
        Call csPutLog("afGetData", CStr(dbErrDescription), "Err_gsp130")
        Call asErrorSet(Replace(dbErrDescription, "'", ""))
    End If
    
    afGetData = xResult     '戻値設定
    
End Function

Private Function afSearchData(xNow As String) As Integer
'************************************************************************
'* 関数名　　: afGetData()
'* 版数　　　: 001
'* 機能概要　: 対象ﾃﾞｰﾀの取得(締時間対象店舗で絞り込む)
'* 引数　　　: xNow:System日付
'* 戻り値　　: True:成功 False:失敗
'* 備考　　　:
'* 更新履歴　: 2002/08/21 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xShimeTime As String        '締時間
Dim xSql As String              'SQL
Dim xTempTbl() As String        '検索結果
Dim xNowDay As String           '日付(発注日切替時間考慮)
Dim xIdx  As Integer            'ｶｳﾝﾀ
Dim xIdx2 As Long            'ｶｳﾝﾀ
Dim xRow  As Integer            'ｶｳﾝﾀ
Dim xCol  As Integer            'ｶｳﾝﾀ

    afSearchData = SQL_DATA_NONE    '戻値初期化
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afSearchData", "対象伝票の絞込", "gsp130", CInt(agLogFlg))
    
    xShimeTime = Command()      '締時間取得
'    xShimeTime = "15:00"        'ﾃﾞﾊﾞｯｸﾃｽﾄ用
    
    'M_ｺﾝﾄﾛｰﾙからﾃﾞｰﾀ取得
    xSql = "SELECT 発注日切替時間 FROM M_ｺﾝﾄﾛｰﾙ WHERE ID = 1"
    Select Case cDaoSel2Mem(xSql, xTempTbl())
    Case SQL_SUCCESS
        '現在日設定
        If xTempTbl(0, 0) > xShimeTime Then
        'ｼｽﾃﾑ日付－1
            xNowDay = Format(DateAdd("d", -1, xNow), "yyyy/mm/dd")
        Else
        'ｼｽﾃﾑ日付
            xNowDay = Format(xNow, "yyyy/mm/dd")
        End If
    Case SQL_DATA_NONE
    '実行ﾃﾞｰﾀ無し
        dbErrDescription = "発注日切替時間が未設定(コントロールマスタが削除されています)"
        Call asErrorSet(dbErrDescription)
        afSearchData = SQL_NG            '戻値設定
        Exit Function
    Case SQL_NG
        Call csPutLog("afSearchData", CStr(dbErrDescription), "Err_gsp130")
        Call asErrorSet(dbErrDescription)
        afSearchData = SQL_NG            '戻値設定
        Exit Function
    End Select

    Erase xTempTbl
    '発注締対象店舗の取得
    xSql = "EXECUTE PH_発注締対象店舗取得 " & "'" & xShimeTime & "'," & Weekday(xNowDay) & ",'" & xNowDay & "'"
    Select Case cDaoSel2Mem(xSql, xTempTbl())
    Case SQL_DATA_NONE
    '実行ﾃﾞｰﾀ無し
        afSearchData = SQL_DATA_NONE     '戻値設定
        Exit Function
    Case SQL_NG
        Call csPutLog("afSearchData", CStr(dbErrDescription), "Err_gsp130")
        Call asErrorSet(dbErrDescription)
        afSearchData = SQL_NG            '戻値設定
        Exit Function
    End Select
    
    xRow = -1
    '対象店舗分の伝票のみ設定
    For xIdx = 0 To UBound(agaryTempDenp, 2)    '取得伝票分ﾙｰﾌﾟ
        For xIdx2 = 0 To UBound(xTempTbl, 2)    '取得店舗分ﾙｰﾌﾟ
            If xTempTbl(0, xIdx2) = agaryTempDenp(CON_KIGYOCD, xIdx) And _
               xTempTbl(1, xIdx2) = agaryTempDenp(CON_TENPOCD, xIdx) And _
               xTempTbl(2, xIdx2) = agaryTempDenp(CON_SHIIRECD, xIdx) Then
                afSearchData = SQL_SUCCESS           '戻値設定
                '対象店舗であれば配列にｾｯﾄ
                xRow = xRow + 1
                ReDim Preserve agaryDenp(CON_SEISANDAY, xRow)
                For xCol = 0 To CON_SEISANDAY
                    agaryDenp(xCol, xRow) = agaryTempDenp(xCol, xIdx)
                Next
                Exit For
            End If
        Next
    Next
    
    Erase agaryTempDenp
    Erase xTempTbl
        
End Function

Private Function afPutFtpHedder(pIdx As Integer, pFileNo As Integer, pKoushinTime As String) As Boolean
'************************************************************************
'* 関数名　　: afPutFtpHedder
'* 版数　　　: 001
'* 機能概要　: ﾌｧｲﾙﾍｯﾀﾞｰ付加作成(Temp)
'* 引数　　　: pIdx:ｲﾝﾃﾞｯｸｽ, pFileNo:ﾌｧｲﾙﾅﾝﾊﾞｰ, pKoushinTime:作成日付
'* 戻り値　　: True:成功 False:失敗
'* 備考　　　:
'* 更新履歴　: 2002/08/23 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xFTPHedder As FTP_Head
Dim xFilelength As Long     'ﾌｧｲﾙｻｲｽﾞ

    afPutFtpHedder = False
    
    On Error GoTo Error_Proc
    
    With xFTPHedder
    'ﾃﾞｰﾀ取得
        .Kubun = "A"
        .Syubetu = "00"
        .SyoriDate = Format(pKoushinTime, "yyyymmdd")
        .Time = Format(pKoushinTime, "hhmmss")
        .Date = Format(pKoushinTime, "yyyymmdd")
        .HKigyoCd = CStr(Format(agaryDenp(CON_KIGYOCD, pIdx), "00000000"))
        .JKigyoCd = CStr(Format(agaryDenp(CON_SHIIRECD, pIdx), "00000000"))
        .EigyoCd = CStr(Format(agaryDenp(CON_EIGYOCD, pIdx), "000"))
        .size = "128"
        .TestID = "0"
        .CRLF = Chr(13) & Chr(10)
        .Bikou = ""
    End With
    
    'ﾌｧｲﾙｻｲｽﾞ取得
    xFilelength = LOF(pFileNo)
    Put pFileNo, xFilelength + 1, xFTPHedder
    
    afPutFtpHedder = True

Exit Function

'異常時処理
Error_Proc:
    dbErrDescription = Replace(Err.Description, "'", "")
'    Call asErrorLog_text(2, Format(Now, "yyyy/mm/dd hh:nn:ss") & ":" & CStr(Err.Description) & "(" & Err.Number & ") ERR:企業 " & agaryDenp(CON_KIGYOCD, pIdx) & " 仕入先 " & agaryDenp(CON_SHIIRECD, pIdx), "err_gsp130")
    Call csPutLog("afPutFtpHedder", CStr(dbErrDescription), "Err_gsp130")
    Call asErrorSet(dbErrDescription)
    On Error GoTo 0

End Function

Private Function afPutFtpFoot(pIdx As Integer, pFileNo As Integer, pKoushinTime As String, pCnt As Integer) As Boolean
'************************************************************************
'* 関数名　　: afPutFtpFoot
'* 版数　　　: 001
'* 機能概要　: ﾌｧｲﾙﾌｯﾀ付加作成(Temp)
'* 引数　　　: pIdx:ｲﾝﾃﾞｯｸｽ, pFileNo:ﾌｧｲﾙﾅﾝﾊﾞｰ, pKoushinTime:作成日付, pCnt:件数
'* 戻り値　　: True:成功 False:失敗
'* 備考　　　:
'* 更新履歴　: 2002/08/23 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xFTPFoot As FTP_Foot
Dim xFilelength As Long     'ﾌｧｲﾙｻｲｽﾞ

    On Error GoTo Error_Proc

    afPutFtpFoot = False
    
    With xFTPFoot
    'ﾃﾞｰﾀ取得
        .Kubun = "Z"
        .Syubetu = "00"
        .SyoriDate = Format(pKoushinTime, "yyyymmdd")
        .Time = Format(pKoushinTime, "hhmmss")
        .Date = Format(pKoushinTime, "yyyymmdd")
        .HKigyoCd = CStr(Format(agaryDenp(CON_KIGYOCD, pIdx), "00000000"))
        .JKigyoCd = CStr(Format(agaryDenp(CON_SHIIRECD, pIdx), "00000000"))
        .EigyoCd = CStr(Format(agaryDenp(CON_EIGYOCD, pIdx), "000"))
        .Kensu = CStr(Format(pCnt, "000000"))
        .CRLF = Chr(13) & Chr(10)
        .Bikou = ""
    End With
    
    'ﾌｧｲﾙｻｲｽﾞ取得
    xFilelength = LOF(pFileNo)
    Put pFileNo, xFilelength + 1, xFTPFoot
    
    afPutFtpFoot = True

Exit Function

'異常時処理
Error_Proc:
    dbErrDescription = Replace(Err.Description, "'", "")
'    Call asErrorLog_text(3, Format(Now, "yyyy/mm/dd hh:nn:ss") & ":" & CStr(Err.Description) & "(" & Err.Number & ") ERR:企業 " & agaryDenp(CON_KIGYOCD, pIdx) & " 仕入先 " & agaryDenp(CON_SHIIRECD, pIdx), "err_gsp130")
    Call csPutLog("afPutFtpFoot", CStr(dbErrDescription), "Err_gsp130")
    Call asErrorSet(dbErrDescription)
    On Error GoTo 0

End Function

Private Function afPutDatHedder(pIdx As Integer, pFileNo As Integer) As Boolean
'************************************************************************
'* 関数名　　: afPutDatHedder
'* 版数　　　: 001
'* 機能概要　: DATﾌｧｲﾙ作成(Temp)
'* 引数　　　: pIdx:ｲﾝﾃﾞｯｸｽ, pFileNo:ﾌｧｲﾙﾅﾝﾊﾞｰ
'* 戻り値　　: True:成功 False:失敗
'* 備考　　　:
'* 更新履歴　: 2002/08/22 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xFilelength As Long
Dim xFileHeadder As Txt_Head
Dim xFileHeadder2 As Txt_Head2

On Error GoTo Error_Proc
    
    afPutDatHedder = False

    With xFileHeadder
    'ﾃﾞｰﾀ取得
        .Kubun = "H"
        .Syubetu = "01"
        .DenpyoNo = CStr(Format(agaryDenp(CON_DENPNO, pIdx), "00000000"))
        .HKigyoCd = CStr(Format(agaryDenp(CON_KIGYOCD, pIdx), "00000000"))
        .TenpoCd = CStr(Format(agaryDenp(CON_TENPOCD, pIdx), "0000"))
        .BumonCd = CStr(Format(agaryDenp(CON_BUMONCD, pIdx), "0000"))
        .DenpyoKubun = CStr(agaryDenp(CON_DENPKBN, pIdx))
        .ShiireDay = CStr(Format(agaryDenp(CON_SHIIREDAY, pIdx), "yyyymmdd"))
        .SeisanDay = CStr(Format(agaryDenp(CON_SEISANDAY, pIdx), "yyyymmdd"))
        .JKigyoCd = CStr(Format(agaryDenp(CON_SHIIRECD, pIdx), "00000000"))
        .EigyoCd = CStr(Format(agaryDenp(CON_EIGYOCD, pIdx), "000"))
        .HacchuKubun = "0"
        .Kamoku = CStr(Format(agaryDenp(CON_KAMOKUCD, pIdx), "0000"))
        .Bikou = ""
        .CRLF = Chr(13) & Chr(10)
    End With
    'ﾌｧｲﾙｻｲｽﾞ取得
     xFilelength = LOF(pFileNo)
    Put pFileNo, xFilelength + 1, xFileHeadder
    
    With xFileHeadder2
    'ｵﾌﾟｼｮﾝ
        .Kubun2 = "H"
        .Syubetu2 = "02"
        .DenpyoNo2 = CStr(Format(agaryDenp(CON_DENPNO, pIdx), "00000000"))
        .HKigyoNm = agaryDenp(CON_KIGYONM, pIdx)
        .TenpoNm = agaryDenp(CON_TENPONM, pIdx)
        .JKigyoNm = agaryDenp(CON_SHIIRENM, pIdx)
        .Bikou2 = "                         "
        .CRLF2 = Chr(13) & Chr(10)
    End With
    
    'ﾌｧｲﾙｻｲｽﾞ取得
     xFilelength = LOF(pFileNo)
    Put pFileNo, xFilelength + 1, xFileHeadder2
    
    afPutDatHedder = True

Exit Function

'異常時処理
Error_Proc:
    dbErrDescription = Replace(Err.Description, "'", "")
'    Call asErrorLog_text(4, Format(Now, "yyyy/mm/dd hh:nn:ss") & ":" & CStr(Err.Description) & "(" & Err.Number & ") ERR:企業 " & agaryDenp(CON_KIGYOCD, pIdx) & " 伝票 " & agaryDenp(CON_DENPNO, pIdx), "err_gsp130")
    Call csPutLog("afPutDatHedder", CStr(dbErrDescription), "Err_gsp130")
    Call asErrorSet(dbErrDescription)
    On Error GoTo 0

End Function

Private Function afPutDatMeisai(pIdx As Integer, pFileNo As Integer) As Boolean
'************************************************************************
'* 関数名　　: afPutDatMeisai()
'* 版数　　　: 001
'* 機能概要　: DATﾌｧｲﾙ作成(Temp)
'* 引数　　　: pIdx:ｲﾝﾃﾞｯｸｽ, pFileNo:ﾌｧｲﾙﾅﾝﾊﾞｰ
'* 戻り値　　: True:成功 False:失敗
'* 備考　　　:
'* 更新履歴　: 2002/08/21 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xFilelength As Long
Dim xFileMeisai As Txt_Meisai
Dim xFileMeisai2 As Txt_Meisai2

On Error GoTo Error_Proc
    
    afPutDatMeisai = False
   
    With xFileMeisai
        'ﾃﾞｰﾀ取得
        .Kubun = "H"
        .Syubetu = "03"
        .DenpyoNo = CStr(Format(agaryDenp(CON_DENPNO, pIdx), "00000000"))
        .GyoNo = CStr(Format(agaryDenp(CON_LINENO, pIdx), "00"))
        .KigyoSCd = agaryDenp(CON_KSYOKUCD, pIdx)
        .ShiireSCd = agaryDenp(CON_GSYOKUCD, pIdx)
        .Tanisu = CStr(Format(agaryDenp(CON_IRISU, pIdx) * 1000, "0000000000"))
        .Lotsu = "00000000"
        .Tani = agaryDenp(CON_TANINM, pIdx)
        If CCur(agaryDenp(CON_SIIRESU, pIdx)) < 0 Then
            .Fugou = "-"
        Else
            .Fugou = " "
        End If
        .Suryo = CStr(Format(Abs(CCur(agaryDenp(CON_SIIRESU, pIdx)) * 1000), "0000000000"))
        .Gentanka = CStr(Format(agaryDenp(CON_TANKA, pIdx) * 100, "000000000"))
        If CCur(agaryDenp(CON_KINGAKU, pIdx)) < 0 Then
            .GenkaFugou = "-"
        Else
            .GenkaFugou = " "
        End If
        .GenkaKin = CStr(Format(Abs(agaryDenp(CON_KINGAKU, pIdx)), "0000000000"))
        .Bikou = ""
        .CRLF = Chr(13) & Chr(10)
    End With
    
    'ﾌｧｲﾙｻｲｽﾞ取得
    xFilelength = LOF(pFileNo)
    Put pFileNo, xFilelength + 1, xFileMeisai
    
    With xFileMeisai2
        'ｵﾌﾟｼｮﾝ
        .Kubun2 = "H"
        .Syubetu2 = "04"
        .DenpyoNo2 = CStr(Format(agaryDenp(CON_DENPNO, pIdx), "00000000"))
        .GyoNo2 = CStr(Format(agaryDenp(CON_LINENO, pIdx), "00"))
        .ShohinNm = agaryDenp(CON_KSYOKUNM, pIdx)
        .Kikaku = agaryDenp(CON_KIKAKU, pIdx)
        .Bikou2 = ""
        .CRLF2 = Chr(13) & Chr(10)
    End With
    
    'ﾌｧｲﾙｻｲｽﾞ取得
    xFilelength = LOF(pFileNo)
    Put pFileNo, xFilelength + 1, xFileMeisai2
    
    afPutDatMeisai = True
    
Exit Function

'異常時処理
Error_Proc:
    dbErrDescription = Replace(Err.Description, "'", "")
'    Call asErrorLog_text(5, Format(Now, "yyyy/mm/dd hh:nn:ss") & ":" & CStr(Err.Description) & "(" & Err.Number & ") ERR:企業 " & agaryDenp(CON_KIGYOCD, pIdx) & " 伝票 " & agaryDenp(CON_DENPNO, pIdx), "err_gsp130")
    Call csPutLog("afPutDatMeisai", CStr(dbErrDescription), "Err_gsp130")
    Call asErrorSet(dbErrDescription)
    On Error GoTo 0

End Function

Private Function afMoveDat(pPath As String, pTempPath As String) As Boolean
'************************************************************************
'* 関数名　　: afMoveDat()
'* 版数　　　: 001
'* 機能概要　: Temp→DAT
'* 引数　　　: pIdx:ｲﾝﾃﾞｯｸｽ, pFileNo:ﾌｧｲﾙﾅﾝﾊﾞｰ
'* 戻り値　　: True:成功 False:失敗
'* 備考　　　:
'* 更新履歴　: 2002/08/22 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xFreeFileNo_Main As Integer     'ﾌﾘｰﾌｧｲﾙﾅﾝﾊﾞｰ(全ﾃﾞｰﾀ)
Dim xFreeFileNo_Temp As Integer     'ﾌﾘｰﾌｧｲﾙﾅﾝﾊﾞｰ(Temp)
Dim xTempMainPath As String
Dim xFilelength As Long
Dim xGyo As String
Dim xFileHead As FTP_Head
Dim xFileFoot As FTP_Foot

On Error GoTo Error_Proc
    
    afMoveDat = False
    
     'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afMoveDat", "ﾌｧｲﾙ移動【" & pPath & "】", "gsp130", CInt(agLogFlg))
   
    xTempMainPath = CurDir & "\siire_all" & Format(Now, "hhnnss") & ".tmp"
    
    If Dir(pPath & ".dat") <> "" Then
        FileCopy pPath & ".dat", xTempMainPath
        Name pPath & ".dat" As pPath & ".tmp"
    End If
        
    'ﾌﾘｰﾌｧｲﾙﾅﾝﾊﾞｰ取得(ﾒｲﾝ)
    xFreeFileNo_Main = FreeFile
    If Not (afFileOpen(xTempMainPath, xFreeFileNo_Main)) Then Exit Function
    
    'ﾌﾘｰﾌｧｲﾙﾅﾝﾊﾞｰ取得(temp)
    xFreeFileNo_Temp = FreeFile
    Open pTempPath For Input As xFreeFileNo_Temp
       
    Do While Not EOF(xFreeFileNo_Temp)
       Line Input #xFreeFileNo_Temp, xGyo
       xGyo = xGyo & Chr(13) & Chr(10)
         'ﾌｧｲﾙｻｲｽﾞ取得
        xFilelength = LOF(xFreeFileNo_Main)
        Put xFreeFileNo_Main, xFilelength + 1, xGyo
    Loop
    
    'ﾌｧｲﾙのｸﾛｰｽﾞ((全ﾃﾞｰﾀ))
    If Not (afFileClose(xFreeFileNo_Main)) Then Exit Function
    'ﾌｧｲﾙのｸﾛｰｽﾞ(Tempﾌｧｲﾙ)
    If Not (afFileClose(xFreeFileNo_Temp)) Then Exit Function
    'Tempファイル削除
    Kill pTempPath
    
    FileCopy xTempMainPath, pPath & ".dat"
    'Tempファイル削除(全ﾃﾞｰﾀ)
    Kill xTempMainPath
    
    If Not (afChkDATfile(pPath & ".dat", pPath & ".tmp")) Then Exit Function
        
    afMoveDat = True

Exit Function

'異常時処理
Error_Proc:
    dbErrDescription = Replace(Err.Description, "'", "")
'    Call asErrorLog_text(6, Format(Now, "yyyy/mm/dd hh:nn:ss") & ":" & CStr(Err.Description) & "(" & Err.Number & ") ERR: " & pPath, "err_gsp130")
    Call csPutLog("afMoveDat", CStr(dbErrDescription), "Err_gsp130")
    Call asErrorSet(dbErrDescription)
    On Error GoTo 0
    
End Function

Private Function afChkDATfile(pFilePath As String, pTempFilePath As String) As Boolean
'************************************************************************
'*  関数名　　: afChkDATfile
'*  版数　　　: 001
'*  機能概要　: 営業所ごとのDATﾌｧｲﾙをﾁｪｯｸ
'*  引数　　　: pFilePath:ﾁｪｯｸするﾌｧｲﾙﾊﾟｽ pTempFilePath:ﾊﾞｯｸｱｯﾌﾟﾌｧｲﾙﾊﾟｽ
'*  戻り値　　: True : 成功 ,False : 異常終了
'*  備考　　　:
'*  更新履歴　: 2002/08/22 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xFreefile As Integer    'ﾌﾘｰﾌｧｲﾙﾅﾝﾊﾞｰ
Dim xGyo As String          'Lineﾃﾞｰﾀ
Dim xDataCnt As Long        'ﾃﾞｰﾀ数
Dim xFilelength As Long     'ﾌｧｲﾙｻｲｽﾞ
Dim xFileZenGyo As Long     'ﾌｧｲﾙの全ﾃﾞｰﾀ数

On Error GoTo Error_Proc
    
    afChkDATfile = False
    xDataCnt = 0
    xFileZenGyo = 0
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afChkDATfile", "DATﾌｧｲﾙﾁｪｯｸ【" & pFilePath & "】", "gsp130", CInt(agLogFlg))
    
    'ﾌｧｲﾙ存在ﾁｪｯｸ
    If Dir(pFilePath) = "" Then GoTo Error_Proc
    
    'ﾌｧｲﾙの正しい行数(xDataCnt)及び実際の行数(xFileZenGyo)を取得
    xFreefile = FreeFile
    Open pFilePath For Input As xFreefile
    'ﾌｧｲﾙｻｲｽﾞ取得
    xFilelength = LOF(xFreefile)
    Do Until EOF(xFreefile)
        Line Input #xFreefile, xGyo
        If Left(xGyo, 1) = "Z" Then
            If IsNumeric(Mid(xGyo, 45, 6)) = False Then GoTo Error_Proc
            xDataCnt = xDataCnt + CCur(Mid(xGyo, 45, 6)) + 2
        End If
        xFileZenGyo = xFileZenGyo + 1
    Loop
    
    Close xFreefile
   
    'ﾌｧｲﾙﾁｪｯｸ
    If xDataCnt <> xFileZenGyo Then GoTo Error_Proc
   
    'ﾊﾞｯｸｱｯﾌﾟﾌｧｲﾙ削除
    If Dir(pTempFilePath) <> "" Then
        Kill pTempFilePath
    End If
   
    afChkDATfile = True
    
Exit Function

'異常時処理
Error_Proc:

    'ﾊﾞｯｸｱｯﾌﾟﾌｧｲﾙを元に戻す
'    Kill pFilePath
'    If Dir(pTempFilePath) <> "" Then
'        Name pTempFilePath As pFilePath
'    End If
 '   dbErrDescription = "DATファイルチェックでエラーが起こりました(" & pFilePath & ")"
    dbErrDescription = "DAT件数:" & xDataCnt & " 行数:" & xFileZenGyo & " " & Err.Description & "(" & pFilePath & ")"
'    Call asErrorLog_text(7, Format(Now, "yyyy/mm/dd hh:nn:ss") & ":" & CStr(Err.Description) & "(" & Err.Number & ") ERR: " & pFilePath, "err_gsp130")
    Call csPutLog("afMoveDat", CStr(dbErrDescription), "Err_gsp130")
    Call asErrorSet(dbErrDescription)
    On Error GoTo 0
    
End Function

Private Function afUpdDenp(pDenpNo As Long, pKigyo As Long, _
                            pKbn As Integer, pKoushinTime As String) As Integer
'************************************************************************
'* 関数名　　: afUpdDenp()
'* 版数　　　: 001
'* 機能概要　: 入出荷予定伝票の作成・更新
'* 引数　　　: pDenpNo:伝票番号, pKigyo:企業CD, pKbn:更新ﾌﾗｸﾞ, pKoushinTime:開始時間
'* 戻り値　　: SQL_SUCCESS:成功, SQL_NG:失敗, SQL_DATA_NONE:対象無し
'* 備考　　　:
'* 更新履歴　: 2002/08/22 Ver 001 版数を001とする  by 山村
'更新履歴　　：Rev 14.3.18 2014/3/18 S_入出荷予定伝票ｻﾌﾞHFへの登録処理を追加  by 佐藤
'************************************************************************
Dim xSql As String          'SQL文
Dim xSysTime As String      'System時間
Dim xMeisaiCnt As Integer   '明細件数
Dim xRecCnt As Integer      '実行結果(更新件数)
Dim xValue As Variant

On Error GoTo Error_Proc

    xSysTime = Format(Now, "yyyy/mm/dd hh:nn:ss")   '更新日付設定
    
    xValue = ""
    Call cDaoGetData("S_仕入伝票HF", "更新日付", "企業CD = " & pKigyo & " AND 企業伝票番号 = " & pDenpNo & " AND 更新日付 <= '" & pKoushinTime & "'", xValue)
    
    If xValue = "" Then
    '戻値設定
        afUpdDenp = SQL_DATA_NONE       '対象ﾃﾞｰﾀ無(ﾊﾞｯﾁ起動時以降に伝票が更新された場合)
        Exit Function
    End If
    
    xSql = "UPDATE S_仕入伝票HF SET 更新ﾌﾗｸﾞ = 9 " & _
           "WHERE 企業CD = " & pKigyo & " AND 企業伝票番号 = " & pDenpNo & " AND 更新日付 <= '" & pKoushinTime & "'"
    'SQL実行
    adoConn.Execute xSql, xRecCnt
    
    
    '新規時
    If pKbn = 1 Then
        'MF作成
        xSql = "INSERT INTO S_入出荷予定伝票MF (" & _
               "企業CD,企業伝票番号,行番号,企業食材CD,業者食材CD," & _
               "発注数量,出荷数量,仕入数量,店舗仕入単価,店舗仕入金額," & _
               "仕入単価,仕入金額,ﾕｰｻﾞID,更新日付) "
        xSql = xSql & "SELECT " & _
               "企業CD,企業伝票番号,行番号,企業食材CD,業者食材CD," & _
               "発注数量,仕入数量,仕入数量,店舗仕入単価,店舗仕入金額," & _
               "仕入単価,仕入金額,'gsp130','" & xSysTime & "' "
        xSql = xSql & "FROM S_仕入伝票MF " & _
               "WHERE 企業CD = " & pKigyo & " AND 企業伝票番号 = " & pDenpNo
        'SQL実行
        adoConn.Execute xSql, xMeisaiCnt
        
        'HF作成
        xSql = "INSERT INTO S_入出荷予定伝票HF (" & _
               "企業CD,企業伝票番号,元企業伝票番号,仕入先伝票番号,店舗CD," & _
               "部門CD,仕入先CD,仕入先営業所CD,科目CD,発注日," & _
               "仕入日,精算仕入日,検品区分,伝票区分,支払区分," & _
               "出荷確定ﾌﾗｸﾞ,出荷修正ﾌﾗｸﾞ,検品ﾌﾗｸﾞ,明細件数,店舗伝票合計金額," & _
               "店舗伝票外税対象金額,店舗伝票外税消費税金額,伝票合計金額,伝票外税対象金額,伝票外税消費税金額," & _
               "伝票発行区分,検品日時,更新ﾌﾗｸﾞ,ﾕｰｻﾞID,更新日付) "
        xSql = xSql & "SELECT " & _
               "企業CD,企業伝票番号,元企業伝票番号,仕入先伝票番号,店舗CD," & _
               "部門CD,仕入先CD,仕入先営業所CD,科目CD,発注日," & _
               "仕入日,精算仕入日,検品区分,伝票区分,支払区分," & _
               "0,0,1," & xMeisaiCnt & ",店舗伝票合計金額," & _
               "店舗伝票外税対象金額,店舗伝票外税消費税金額,伝票合計金額,伝票外税対象金額,伝票外税消費税金額," & _
               "1,'" & xSysTime & "',9,'gsp130','" & xSysTime & "' "
        xSql = xSql & "FROM S_仕入伝票HF " & _
               "WHERE 企業CD = " & pKigyo & " AND 企業伝票番号 = " & pDenpNo
        'SQL実行
        adoConn.Execute xSql
        
        'ｻﾌﾞHF作成
        xSql = "INSERT INTO S_入出荷予定伝票ｻﾌﾞHF (" & _
               "企業CD,企業伝票番号,配送ﾊﾟﾀｰﾝCD,消費税率,ﾋﾟｯｷﾝｸﾞ日," & _
               "伝票内税消費税金額,店舗伝票内税消費税金額," & _
               "ﾕｰｻﾞID,更新日付) "
        xSql = xSql & "SELECT " & _
               "企業CD,企業伝票番号,配送ﾊﾟﾀｰﾝCD,消費税率,''," & _
               "伝票内税消費税金額,店舗伝票内税消費税金額," & _
               "'gsp130','" & xSysTime & "' "
        xSql = xSql & "FROM S_仕入伝票ｻﾌﾞHF " & _
               "WHERE 企業CD = " & pKigyo & " AND 企業伝票番号 = " & pDenpNo
               
               
        'SQL実行
        adoConn.Execute xSql
        
        
    '更新時
    Else
    '注意)出荷確定済みのﾃﾞｰﾀに関しては更新しない
        'MF作成
        xSql = "UPDATE S_入出荷予定伝票MF SET " & _
               "出荷数量 = S_仕入伝票MF.出荷数量," & _
               "仕入数量 = S_仕入伝票MF.仕入数量," & _
               "店舗仕入単価 = S_仕入伝票MF.店舗仕入単価," & _
               "店舗仕入金額 = S_仕入伝票MF.店舗仕入金額," & _
               "仕入単価 = S_仕入伝票MF.仕入単価," & _
               "仕入金額 = S_仕入伝票MF.仕入金額," & _
               "ﾕｰｻﾞID = 'gsp130'," & _
               "更新日付 = '" & xSysTime & "' "
        xSql = xSql & "FROM S_入出荷予定伝票MF LEFT JOIN S_入出荷予定伝票HF " & _
               "ON S_入出荷予定伝票MF.企業CD = S_入出荷予定伝票HF.企業CD " & _
               "AND S_入出荷予定伝票MF.企業伝票番号 = S_入出荷予定伝票HF.企業伝票番号 " & _
               "LEFT JOIN S_仕入伝票MF " & _
               "ON S_仕入伝票MF.企業CD = S_入出荷予定伝票MF.企業CD " & _
               "AND S_仕入伝票MF.企業伝票番号 = S_入出荷予定伝票MF.企業伝票番号 " & _
               "AND S_仕入伝票MF.行番号 = S_入出荷予定伝票MF.行番号 " & _
               "WHERE S_入出荷予定伝票MF.企業CD = " & pKigyo & " AND S_入出荷予定伝票MF.企業伝票番号 = " & pDenpNo & _
               "AND S_入出荷予定伝票HF.出荷確定ﾌﾗｸﾞ = 0 "
        'SQL実行
        adoConn.Execute xSql, xMeisaiCnt

        'HF作成
        xSql = "UPDATE S_入出荷予定伝票HF SET " & _
               "元企業伝票番号 = S_仕入伝票HF.元企業伝票番号," & _
               "精算仕入日 = S_仕入伝票HF.精算仕入日,"
        xSql = xSql & _
               "店舗伝票合計金額 = S_仕入伝票HF.店舗伝票合計金額," & _
               "店舗伝票外税対象金額 = S_仕入伝票HF.店舗伝票外税対象金額," & _
               "店舗伝票外税消費税金額 = S_仕入伝票HF.店舗伝票外税消費税金額," & _
               "伝票合計金額 = S_仕入伝票HF.伝票合計金額," & _
               "伝票外税対象金額 = S_仕入伝票HF.伝票外税対象金額," & _
               "伝票外税消費税金額 = S_仕入伝票HF.伝票外税消費税金額," & _
               "更新ﾌﾗｸﾞ = 9," & _
               "ﾕｰｻﾞID = 'gsp130'," & _
               "更新日付 = '" & xSysTime & "' "
        xSql = xSql & "FROM S_入出荷予定伝票HF LEFT JOIN S_仕入伝票HF " & _
               "ON S_仕入伝票HF.企業CD = S_入出荷予定伝票HF.企業CD " & _
               "AND S_仕入伝票HF.企業伝票番号 = S_入出荷予定伝票HF.企業伝票番号 " & _
               "WHERE S_入出荷予定伝票HF.企業CD = " & pKigyo & " AND S_入出荷予定伝票HF.企業伝票番号 = " & pDenpNo & "AND 出荷確定ﾌﾗｸﾞ = 0 "
        'SQL実行
        adoConn.Execute xSql, xRecCnt


        
        'ｻﾌﾞHF作成
        xSql = "UPDATE S_入出荷予定伝票ｻﾌﾞHF SET " & _
               "配送ﾊﾟﾀｰﾝCD = S_仕入伝票ｻﾌﾞHF.配送ﾊﾟﾀｰﾝCD," & _
               "消費税率 = S_仕入伝票ｻﾌﾞHF.消費税率," & _
               "伝票内税消費税金額 = S_仕入伝票ｻﾌﾞHF.伝票内税消費税金額," & _
               "店舗伝票内税消費税金額 = S_仕入伝票ｻﾌﾞHF.店舗伝票内税消費税金額," & _
               "ﾕｰｻﾞID = 'gsp130'," & _
               "更新日付 = '" & xSysTime & "' "
               
          xSql = xSql & "FROM S_入出荷予定伝票ｻﾌﾞHF LEFT JOIN S_入出荷予定伝票HF " & _
               "ON S_入出荷予定伝票ｻﾌﾞHF.企業CD = S_入出荷予定伝票HF.企業CD " & _
               "AND S_入出荷予定伝票ｻﾌﾞHF.企業伝票番号 = S_入出荷予定伝票HF.企業伝票番号 " & _
               "LEFT JOIN S_仕入伝票ｻﾌﾞHF " & _
               "ON S_入出荷予定伝票ｻﾌﾞHF.企業CD = S_仕入伝票ｻﾌﾞHF.企業CD " & _
               "AND S_入出荷予定伝票ｻﾌﾞHF.企業伝票番号 = S_仕入伝票ｻﾌﾞHF.企業伝票番号 " & _
               "WHERE S_入出荷予定伝票HF.企業CD = " & pKigyo & " AND S_入出荷予定伝票HF.企業伝票番号 = " & pDenpNo & " AND S_入出荷予定伝票HF.出荷確定ﾌﾗｸﾞ = 0 "
               
        'SQL実行
        adoConn.Execute xSql, xMeisaiCnt
        
        '戻値設定
        If xRecCnt = 0 Then
            afUpdDenp = SQL_DATA_NONE       '対象ﾃﾞｰﾀ無(ﾊﾞｯﾁ起動時以降に伝票が更新された場合)
        Else
            afUpdDenp = SQL_SUCCESS
        End If
        
    End If
    
    afUpdDenp = SQL_SUCCESS
    
Exit Function

'異常時処理
Error_Proc:
    
    dbErrDescription = Replace(Err.Description, "'", "")
'    Call asErrorLog_text(8, Format(Now, "yyyy/mm/dd hh:nn:ss") & ":" & CStr(Err.Description) & "(" & Err.Number & ") ERR: " & xSql, "err_gsp130")
    Call csPutLog("afUpdDenp", CStr(dbErrDescription), "Err_gsp130")
    Call asErrorSet(dbErrDescription)
    On Error GoTo 0
    afUpdDenp = SQL_NG

End Function

Private Function afFileOpen(pFileNm As String, pFileNo As Integer) As Boolean
'************************************************************************
'* 関数名　　: afFileClose()
'* 版数　　　: 001
'* 機能概要　: ﾌｧｲﾙのｵｰﾌﾟﾝ
'* 引数　　　: 無し
'* 戻り値　　: True:成功 False:失敗
'* 備考　　　:
'* 更新履歴　: 2002/08/21 Ver 001 版数を001とする  by 山村
'************************************************************************

On Error GoTo Error_Proc

    afFileOpen = False
    
    'ﾌｧｲﾙｵｰﾌﾟﾝ
    Open pFileNm For Binary Access Write As pFileNo

    afFileOpen = True

Exit Function

'異常時処理
Error_Proc:

    dbErrDescription = Replace(Err.Description, "'", "")
'    Call asErrorLog_text(9, Format(Now, "yyyy/mm/dd hh:nn:ss") & ":" & CStr(Err.Description) & "(" & Err.Number & ")", "err_gsp130")
    Call csPutLog("afFileOpen", CStr(dbErrDescription), "Err_gsp130")
    Call asErrorSet(dbErrDescription)
    On Error GoTo 0
    
End Function

Private Function afFileClose(pFileNo As Integer) As Boolean
'************************************************************************
'* 関数名　　: afFileClose()
'* 版数　　　: 001
'* 機能概要　: ﾌｧｲﾙのｸﾛｰｽﾞ
'* 引数　　　: xFileNo:ﾌｧｲﾙﾅﾝﾊﾞｰ
'* 戻り値　　: True:成功 False:失敗
'* 備考　　　:
'* 更新履歴　: 2002/08/21 Ver 001 版数を001とする  by 山村
'************************************************************************

On Error GoTo Error_Proc

    afFileClose = False
    
    'ﾌｧｲﾙのｸﾛｰｽﾞ
    Close pFileNo
    
    afFileClose = True

Exit Function

'異常時処理
Error_Proc:

    dbErrDescription = Replace(Err.Description, "'", "")
'    Call asErrorLog_text(10, Format(Now, "yyyy/mm/dd hh:nn:ss") & ":" & CStr(Err.Description) & "(" & Err.Number & ")", "err_gsp130")
    Call csPutLog("afFileClose", CStr(dbErrDescription), "Err_gsp130")
    Call asErrorSet(dbErrDescription)
    On Error GoTo 0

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
        ReDim Preserve agstrLogData(6, xCnt + 4)
        For xIdx = 0 To UBound(agstrLogData, 2)
            agstrLogData(0, xIdx) = "gsp130"    'ﾌﾟﾛｸﾞﾗﾑID
            agstrLogData(1, xIdx) = xMail       'ﾒｰﾙｱﾄﾞﾚｽ
            agstrLogData(2, xIdx) = ""          'ﾌｧｲﾙ名
            agstrLogData(3, xIdx) = xIdx        '行番号
            agstrLogData(4, xIdx) = ""          '企業名
            agstrLogData(5, xIdx) = ""          '営業所名
            
            'ﾒｯｾｰｼﾞ
            Select Case xIdx
            Case 0
                agstrLogData(6, xIdx) = "～仕入追加・返品データ作成処理_異常終了～"   'subject
            Case 1
                agstrLogData(6, xIdx) = "データ更新処理で以下のエラーが発生しました"
            Case xCnt + 2
                agstrLogData(6, xIdx) = "処理開始時間：" & pSTime
            Case xCnt + 3
                agstrLogData(6, xIdx) = "処理終了時間：" & pETime
            Case xCnt + 4
                agstrLogData(6, xIdx) = "データ更新処理は､上記エラーの為失敗しました"
                agstrLogData(3, xIdx) = 99999      '行番号
            Case Else
                agstrLogData(6, xIdx) = agstrError(xIdx - 2)
            End Select
        Next
    Else
        ReDim Preserve agstrLogData(6, 3)
        For xIdx = 0 To UBound(agstrLogData, 2)
            agstrLogData(0, xIdx) = "gsp130"    'ﾌﾟﾛｸﾞﾗﾑID
            agstrLogData(1, xIdx) = xMail       'ﾒｰﾙｱﾄﾞﾚｽ
            agstrLogData(2, xIdx) = ""          'ﾌｧｲﾙ名
            agstrLogData(3, xIdx) = xIdx        '行番号
            agstrLogData(4, xIdx) = ""          '企業名
            agstrLogData(5, xIdx) = ""          '営業所名
            'ﾒｯｾｰｼﾞ
            Select Case xIdx
            Case 0
                agstrLogData(6, xIdx) = "～仕入追加・返品データ作成処理_結果報告～"   'subject
            Case 1
                agstrLogData(6, xIdx) = "正常終了"
            Case 2
                agstrLogData(6, xIdx) = "処理開始時間：" & pSTime
            Case 3
                agstrLogData(6, xIdx) = "処理終了時間：" & pETime
                agstrLogData(3, xIdx) = 99999      '行番号
            End Select
        Next
    End If
    
End Sub

Private Function afChkPath(pPath As String) As Boolean
'************************************************************************
'*  関数名　　: afChkPath()
'*  版数　　　: 001
'*  機能概要　: 仕入先受注ﾃﾞｰﾀﾊﾟｽ存在ﾁｪｯｸ(無い場合は作成)
'*  引数　　　: pPath:ﾌｧｲﾙﾊﾟｽ
'*  戻り値　　: True : 成功 ,False : 異常終了
'*  備考　　　:
'*  更新履歴　: 2002/08/23 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim FSO As Object   'ﾌｧｲﾙｼｽﾃﾑｵﾌﾞｼﾞｪｸﾄ

On Error GoTo Error_Proc
    
    afChkPath = False
                                                                    
    'FileSystemObjectの作成
    Set FSO = CreateObject("Scripting.FileSystemObject")
    '指定ﾌｫﾙﾀﾞの存在ﾁｪｯｸ(受信)
    If Not FSO.FolderExists(pPath) Then
        FSO.CreateFolder (pPath) 'ﾌｫﾙﾀﾞの作成
    End If
    
    afChkPath = True

Exit Function

'異常時処理
Error_Proc:
    
    dbErrDescription = Replace(Err.Description, "'", "")
'    Call asErrorLog_text(11, Format(Now, "yyyy/mm/dd hh:nn:ss") & ":" & CStr(Err.Description) & "(" & Err.Number & ") ERR:" & pPath, "err_gsp130")
    Call csPutLog("afChkPath", CStr(dbErrDescription), "Err_gsp130")
    Call asErrorSet(dbErrDescription)
    On Error GoTo 0
    
End Function
