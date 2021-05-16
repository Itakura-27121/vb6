Attribute VB_Name = "gap660"
Option Explicit
Option Base 0

'************************************************************************
'   プログラム概要 ：SVA_営業日報 SVA_営業日報_時間帯別 作成(gap660)
'   Revision 7.12.13  2007/12/13 By 大庭
'   Revision 8.6.3    2008/06/03 日別･月別売上実績は税抜で表示に変更 By 大庭
'   Revision 8.6.27   2008/06/27 人時生産性の算出方法修正 By 大庭
'   Revision 9.6.5    2009/06/05 日別データ出力に対応 By 鈴木
'   Revision 10.3.10  2010/03/10 帳票SVF化対応 By 大庭
'   Revision 12.12.3  PF T-Point対応  by 高木
'   Revision 18.5.25  DBサーバー移行 レスポンス改善  by 末永
'   Revision 18.6.19  No.18_024 宅配システム営業日報人件費率計算式変更(s-854) 検索条件に人件費率計算追加 by tamura
'   Revision 18.9.18  No.18_037 レスポンス改善(s-867) NOLOCKヒント付与、ワークのキー項目順変更対応 by 松尾
'   Rev 21.5.16       No.226 宅配システム 新サイトデータ連携対応 by tamura
'************************************************************************

    Private apintJiKigyoCd As Long                  '自企業CD(ﾛｸﾞｲﾝ企業 or FCｵｰﾅｰ,ｻﾞｰ企業)
    Private apstrJiKigyoNm As String                '自企業名称(ﾛｸﾞｲﾝ企業 or FCｵｰﾅｰ,ｻﾞｰ企業)
    Private apintKigyoCd As Long                    '選択企業
    Private apintSessionID As Long                  'SESSIONID
    Private apstrSakuseiDate As String              '作成日時
    Private apstrDateFr As String                   '期間開始日
    Private apstrDateTo As String                   '期間終了日
    Private apGatsudoStrDate As String              '月度開始日
    Private apstrDateFr_L As String                 '前年期間開始日
    Private apstrDateTo_L As String                 '前年期間終了日
    Private apGatsudoStrDate_L As String            '前年月度開始日
    Private apintFormat As Integer                  '出力ﾌｫｰﾏｯﾄ(0;全て 1;No1のみ 2;No2のみ)
    Private apintSiireKinType As Integer            '仕入金額(0;本部金額 1;店舗金額)
    Private apintAspitType As Integer               'ASPIT_TYPE
    Private apstrPrcID As String                    'GAR660:通常,GAR661:FCｼﾞｰ,GAR662:FCｻﾞｰ,GAR663:SV
    Private agKigyoTenpoTbl() As String             '企業CD、店舗CD格納配列
    Const COL_KIGYOCD As Integer = 0
    Const COL_TENPOCD As Integer = 1
    Private agOutKbn     As Integer                 '出力区分
    Const CON_OUTKBN_SUM As Integer = 0             '集計データ
    Const CON_OUTKBN_DAY As Integer = 1             '日別データ
    Private agJinkenhiritsuKeisan     As Integer         '人件費率計算
    Const CON_JINKENHIRITSUKEISAN_ZEINUKI As Integer = 0 '純売上(税抜)
    Private apintIdx As Integer
    Private apintKikanFlg As Integer                '期間指定用フラグ（0;1日指定 1;期間指定）
    Private apblnGekkeiFlg As Boolean               '月計集計フラグ（true;集計有り false;集計無し）
    Private apblnDataFlg As Boolean                 '店舗毎のデータ有無フラグ（true;データ有り false;データ無し）
    Private apblnAllDataFlg As Boolean              '全体でのデータ有無フラグ（true;データ有り false;データ無し）
    Private apKessanTbl() As String


    Public agLogFlg As String                       'ﾛｸﾞ吐出しﾌﾗｸﾞ(INIより取得)

Private Sub Main()
'************************************************************************
'* 関数名　　: Main()
'* 版数　　　: 001
'* 機能概要　: メイン処理
'* 引数　　　:
'* 戻り値　　:
'* 備考　　　:
'* 更新履歴　: 2007/12/13 Ver 7.12.13 新規作成　 by 大庭
'*           : 2009/06/05 Ver 002   日別データ出力に対応 By 鈴木
'*           : 2010/03/10 Rev 10.3.10 帳票SVF化対応 By 大庭
'*           : Rev 12.12.3 PF T-Point対応  by 高木
'************************************************************************
    Dim xIdx           As Integer
    Dim xTenpoCnt      As Integer
    Dim xSt_K          As Integer
    Dim xSt_T          As Integer
    Dim xWKigyoCd      As Long   '企業ブレーク判定用
    Dim apstrCommand() As String
    '*********************************** add-start Ver002 By 鈴木 日別データ出力に対応
    Dim xTempDateFr    As String    '期間開始日一時保存用変数
    Dim xTempDateTo    As String    '期間終了日一時保存用変数
    '*********************************** add-end   Ver002 By 鈴木
    Dim xDayCount      As Integer
    
On Error GoTo Err_Proc
    
    'ログ書出しフラグ取得
    agLogFlg = Trim(INIGetSettingString("LOG", "gap660", CurDir & "\CONST.INI"))
    If agLogFlg = "" Then agLogFlg = "0"

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("Main", "処理開始", "gap660", CInt(agLogFlg))
    
    '◇◆ GAR660crwから引数取得 ◆◇
    apstrCommand = Split(Command, ", ")
    apintJiKigyoCd = CLng(apstrCommand(0))    '自企業CD(ﾛｸﾞｲﾝCD)
    apintSessionID = CLng(apstrCommand(1))    'ｾｯｼｮﾝID
    apstrSakuseiDate = CStr(apstrCommand(2))  '作成日時
    apstrDateFr = CStr(apstrCommand(3))       '期間開始日
    apstrDateTo = CStr(apstrCommand(4))       '期間終了日
    apintFormat = CInt(apstrCommand(5))       '出力ﾌｫｰﾏｯﾄ(0;全て 1;No1のみ 2;No2のみ)
    apintSiireKinType = CInt(apstrCommand(6)) '仕入金額(0;本部金額 1;店舗金額)
    apintAspitType = CInt(apstrCommand(7))    'ASPIT_TYPE
    apstrPrcID = CStr(apstrCommand(8))        'ﾌﾟﾛｸﾞﾗﾑID
    '対象企業CD、店舗CDを配列に格納
    If Trim(apstrCommand(9)) <> "" Then
        xTenpoCnt = Len(apstrCommand(9)) / 12
        ReDim agKigyoTenpoTbl(1, xTenpoCnt - 1)
        xSt_K = 1
        xSt_T = 9
        For xIdx = 0 To xTenpoCnt - 1
            agKigyoTenpoTbl(COL_KIGYOCD, xIdx) = CLng(Mid(apstrCommand(9), xSt_K, 8))
            agKigyoTenpoTbl(COL_TENPOCD, xIdx) = CLng(Mid(apstrCommand(9), xSt_T, 4))
            xSt_K = xSt_K + 12
            xSt_T = xSt_T + 12
        Next
    End If
    
    agOutKbn = CInt(apstrCommand(10))   '出力区分
    xTempDateFr = apstrDateFr           '期間開始日(一時保存)
    xTempDateTo = apstrDateTo           '期間終了日(一時保存)
    
    agJinkenhiritsuKeisan = CInt(apstrCommand(11))   '人件費率計算
    
    '期間指定用フラグセット
    If apstrDateFr = apstrDateTo Then
        apintKikanFlg = 0    '1日指定
    Else
        apintKikanFlg = 1    '期間指定
    End If
    
    'ﾃﾞｰﾀﾍﾞｰｽ接続
    If Not (cfConnectDatabase2(apintAspitType)) Then
        Call csPutLog("Main", "ﾃﾞｰﾀﾍﾞｰｽ接続ｴﾗｰ", "Err_gap660")
        Exit Sub
    End If
    
    '◇◆ ワークデータ削除 ◆◇
    If Not (afDeleteWork) Then
        'エラー
        Call csPutLog("Main", "ﾜｰｸﾃﾞｰﾀ削除ｴﾗｰ", "Err_gap660")
        Exit Sub
    End If
    
    '◇◆ 処理率Insert ◆◇
    If Not afUpdStatus(0, 5) Then
        'エラー
        Call csPutLog("Main", "処理率Insertｴﾗｰ", "Err_gap660")
        Exit Sub
    End If
    
    '◇◆ 対象データがない場合、エラー ◆◇
    If Trim(apstrCommand(9)) = "" Then
        'エラー
        Call afUpdStatus(1, 998)
        Call csPutLog("Main", "対象データなし", "Err_gap660")
        Call cfCloseDatabase
        Exit Sub
    End If
   
    '◇◆ ワークデータ作成ループ処理 ◆◇
    '▽▽ 企業・店舗毎ループ ▽▽
    apblnAllDataFlg = False
    For apintIdx = 0 To xTenpoCnt - 1
    
       'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
        Call csPutLog("Main", "処理対象企業【" & agKigyoTenpoTbl(COL_KIGYOCD, apintIdx) & "】 店舗【" & agKigyoTenpoTbl(COL_TENPOCD, apintIdx) & "】", "gap660", CInt(agLogFlg))
        
        '*********************************** upd-start Ver002 By 鈴木 日別データ出力に対応
        '日別の場合、1日ずつワークの作成を行う
        If agOutKbn = CON_OUTKBN_DAY Then
            apintKikanFlg = 0   '1日指定
            apstrDateTo = apstrDateFr
        End If
        
        '▽▽ 日別ループ ▽▽
        Do
            '日別の場合、処理対象期間のログ出力
            Call csPutLog("Main", "処理対象期間：" & apstrDateFr & "～" & apstrDateTo, "gap660", CInt(agLogFlg))
            
            '企業毎月度情報取得
            If Not afGetGatsudoInfo() Then
                'エラー
                Call afUpdStatus(1, 999)
                Call csPutLog("Main", "企業毎月度情報取得ｴﾗｰ", "Err_gap660")
                Call cfCloseDatabase
                Exit Sub
            End If
            xWKigyoCd = agKigyoTenpoTbl(COL_KIGYOCD, apintIdx)
            
            'A_日別売上Fデータチェック＆insert
            apblnDataFlg = False
            If Not afInsHibetsuUriageF() Then
                'エラー
                Call afUpdStatus(1, 999)
                Call csPutLog("Main", "A_日別売上Fチェック&Insertｴﾗｰ", "Err_gap660")
                Call cfCloseDatabase
                Exit Sub
            End If
            
            'ﾃﾞｰﾀ有
            If apblnDataFlg = True Then
                
                apblnAllDataFlg = True  'ﾌﾗｸﾞ→ﾃﾞｰﾀ有り
                
                '出力ﾌｫｰﾏｯﾄ→全て or No1の時
                If apintFormat <> 2 Then
                
                    'A_日別売上予算FのﾃﾞｰﾀをUpdate
                    If Not afInsHibetsuUriageYosanF() Then
                        'エラー
                        Call afUpdStatus(1, 999)
                        Call csPutLog("Main", "A_日別売上予算FﾃﾞｰﾀUpdateｴﾗｰ", "Err_gap660")
                        Call cfCloseDatabase
                        Exit Sub
                    End If
                    
                    '売上関係のﾃﾞｰﾀをUpdate
                    If Not afUpdUriage Then
                        'エラー
                        Call afUpdStatus(1, 999)
                        Call csPutLog("Main", "売上関係ﾃﾞｰﾀUpdateｴﾗｰ", "Err_gap660")
                        Call cfCloseDatabase
                        Exit Sub
                    End If
                    
                    '人件費関係のﾃﾞｰﾀをUpadte
                    If Not afUpdJinkenhi Then
                        'エラー
                        Call afUpdStatus(1, 999)
                        Call csPutLog("Main", "人件費関係ﾃﾞｰﾀUpdateｴﾗｰ", "Err_gap660")
                        Call cfCloseDatabase
                        Exit Sub
                    End If
                    
                    '人件費関係の詳細データUpdate
                    If Not afUpdJinkenhiDetail Then
                        'エラー
                        Call afUpdStatus(1, 999)
                        Call csPutLog("Main", "人件費関係詳細ﾃﾞｰﾀUpdateｴﾗｰ", "Err_gap660")
                        Call cfCloseDatabase
                        Exit Sub
                    End If
                
                    '人時生産性Update
                    If Not afUpdNinjiSeisanSei Then
                        'エラー
                        Call afUpdStatus(1, 999)
                        Call csPutLog("Main", "人時生産性ﾃﾞｰﾀUpdateｴﾗｰ", "Err_gap660")
                        Call cfCloseDatabase
                        Exit Sub
                    End If
                    
                    '仕入関係のﾃﾞｰﾀをUpdate
                    If Not afUpdShiire Then
                        'エラー
                        Call afUpdStatus(1, 999)
                        Call csPutLog("Main", "仕入関係ﾃﾞｰﾀUpdateｴﾗｰ", "Err_gap660")
                        Call cfCloseDatabase
                        Exit Sub
                    End If
                    
                    '仕入ランキングUpdate
                    If Not afUpdShiireRanking Then
                        'エラー
                        Call afUpdStatus(1, 999)
                        Call csPutLog("Main", "仕入ﾗﾝｷﾝｸﾞUpdateｴﾗｰ", "Err_gap660")
                        Call cfCloseDatabase
                        Exit Sub
                    End If
                    
                    '経費関係のﾃﾞｰﾀをUpdate
                    If Not afUpdKeihi Then
                        'エラー
                        Call afUpdStatus(1, 999)
                        Call csPutLog("Main", "経費関係ﾃﾞｰﾀUpdateｴﾗｰ", "Err_gap660")
                        Call cfCloseDatabase
                        Exit Sub
                    End If
                    
                    '経費ランキングUpdate
                    If Not afUpdKeihiRanking Then
                        'エラー
                        Call afUpdStatus(1, 999)
                        Call csPutLog("Main", "経費ﾗﾝｷﾝｸﾞUpdateｴﾗｰ", "Err_gap660")
                        Call cfCloseDatabase
                        Exit Sub
                    End If
                    
                    'ﾄﾞﾗｲﾊﾞｰ過不足Update
                    If Not afUpdDrvKabusoku Then
                        'エラー
                        Call afUpdStatus(1, 999)
                        Call csPutLog("Main", "ﾄﾞﾗｲﾊﾞｰ過不足ﾃﾞｰﾀUpdateｴﾗｰ", "Err_gap660")
                        Call cfCloseDatabase
                        Exit Sub
                    End If
                    

                    '*********************************** add-start Rev10.3.10 By大庭
                    '損益Update
                    If Not afUpdSoneki Then
                        'エラー
                        Call afUpdStatus(1, 999)
                        Call csPutLog("Main", "損益ﾃﾞｰﾀUpdateｴﾗｰ", "Err_gap660")
                        Call cfCloseDatabase
                        Exit Sub
                    End If
                    '*********************************** add-end Rev10.3.10 By大庭
                    
                End If
                
                '出力ﾌｫｰﾏｯﾄ→全て or No2の時
                If apintFormat <> 1 Then
                
                    '時間帯別販売分析,insert
                    If Not afUpdJikantai Then
                        'エラー
                        Call afUpdStatus(1, 999)
                        Call csPutLog("Main", "時間帯別販売分析ﾃﾞｰﾀInsertｴﾗｰ", "Err_gap660")
                        Call cfCloseDatabase
                        Exit Sub
                    End If
            
                    'ﾁﾗｼ配布情報Update
                    If Not afUpdChirashi Then
                        'エラー
                        Call afUpdStatus(1, 999)
                        Call csPutLog("Main", "ﾁﾗｼ配布情報ﾃﾞｰﾀUpdateｴﾗｰ", "Err_gap660")
                        Call cfCloseDatabase
                        Exit Sub
                    End If
                
                    '予約状況Update
                    If Not afUpdYoyaku Then
                        'エラー
                        Call afUpdStatus(1, 999)
                        Call csPutLog("Main", "予約状況ﾃﾞｰﾀUpdateｴﾗｰ", "Err_gap660")
                        Call cfCloseDatabase
                        Exit Sub
                    End If
                    
                    'ｸﾚｰﾑ情報Update
                    If Not afUpdClaim Then
                        'エラー
                        Call afUpdStatus(1, 999)
                        Call csPutLog("Main", "ｸﾚｰﾑ情報ﾃﾞｰﾀUpdateｴﾗｰ", "Err_gap660")
                        Call cfCloseDatabase
                        Exit Sub
                    End If
                
                    'Tﾎﾟｲﾝﾄ情報Update
                    If Not afUpdTPoint Then
                        'エラー
                        Call afUpdStatus(1, 999)
                        Call csPutLog("Main", "Tﾎﾟｲﾝﾄ情報ﾃﾞｰﾀUpdateｴﾗｰ", "Err_gap660")
                        Call cfCloseDatabase
                        Exit Sub
                    End If
                
                End If
                
                '出力ﾌｫｰﾏｯﾄ→No2 で １日指定の時
                If apintFormat = 2 And apintKikanFlg = 0 Then
                
                    '担当者コメントUpdate
                    If Not afUpdComment Then
                        'エラー
                        Call afUpdStatus(1, 999)
                        Call csPutLog("Main", "担当者ｺﾒﾝﾄUpdateｴﾗｰ", "Err_gap660")
                        Call cfCloseDatabase
                        Exit Sub
                    End If
                
                End If
            
            End If
        
            If agOutKbn = CON_OUTKBN_SUM Then
                '集計の場合、ループを抜ける
                Exit Do
            Else
                '日別の場合
                If apstrDateTo = xTempDateTo Then
                    '最終日まで処理を行ったらループを抜ける
                    Exit Do
                End If
                '処理日を1日進める
                apstrDateFr = Format(DateAdd("d", 1, CDate(apstrDateFr)), "yyyy/mm/dd")
                apstrDateTo = Format(DateAdd("d", 1, CDate(apstrDateTo)), "yyyy/mm/dd")
                
                '◇◆ 処理率Update ◆◇
                xDayCount = xDayCount + 1
                If Not afUpdStatus(1, CInt(90 / (DateDiff("D", xTempDateFr, xTempDateTo) + 1) * xDayCount + 5)) Then
                    'エラー
                    Call afUpdStatus(1, 999)
                    Call csPutLog("Main", "処理率Updateｴﾗｰ", "Err_gap660")
                    Call cfCloseDatabase
                    Exit Sub
                End If
            End If
        Loop
        
        '期間日付を設定しなおし
        apstrDateFr = xTempDateFr
        apstrDateTo = xTempDateTo
'        '企業ブレーク時
'        If xWKigyoCd <> agKigyoTenpoTbl(COL_KIGYOCD, apintIdx) Then
'            '企業毎の月度情報を取得
'            If Not afGetGatsudoInfo() Then GoTo Err_Proc
'            xWKigyoCd = agKigyoTenpoTbl(COL_KIGYOCD, apintIdx)
'        End If
'
'        'A_日別売上Fデータチェック＆insert
'        apblnDataFlg = False
'        If Not afInsHibetsuUriageF() Then
'            GoTo Err_Proc
'        End If
'
'        'ﾃﾞｰﾀ有
'        If apblnDataFlg = True Then
'
'            apblnAllDataFlg = True  'ﾌﾗｸﾞ→ﾃﾞｰﾀ有り
'
'            '出力ﾌｫｰﾏｯﾄ→全て or No1の時
'            If apintFormat <> 2 Then
'
'                'A_日別売上予算FのﾃﾞｰﾀをUpdate
'                If Not afInsHibetsuUriageYosanF() Then GoTo Err_Proc
'
'                '売上関係のﾃﾞｰﾀをUpdate
'                If Not afUpdUriage Then GoTo Err_Proc
'
'                '人件費関係のﾃﾞｰﾀをUpadte
'                If Not afUpdJinkenhi Then GoTo Err_Proc
'
'                '人件費関係の詳細データUpdate
'                If Not afUpdJinkenhiDetail Then GoTo Err_Proc
'
'                '人時生産性Update
'                If Not afUpdNinjiSeisanSei Then GoTo Err_Proc
'
'                '仕入関係のﾃﾞｰﾀをUpdate
'                If Not afUpdShiire Then GoTo Err_Proc
'
'                '仕入ランキングUpdate
'                If Not afUpdShiireRanking Then GoTo Err_Proc
'
'                '経費関係のﾃﾞｰﾀをUpdate
'                If Not afUpdKeihi Then GoTo Err_Proc
'
'                '経費ランキングUpdate
'                If Not afUpdKeihiRanking Then GoTo Err_Proc
'
'                'ﾄﾞﾗｲﾊﾞｰ過不足Update
'                If Not afUpdDrvKabusoku Then GoTo Err_Proc
'
'            End If
'
'            '出力ﾌｫｰﾏｯﾄ→全て or No2の時
'            If apintFormat <> 1 Then
'
'                '時間帯別販売分析,insert
'                If Not afUpdJikantai Then GoTo Err_Proc
'
'                'ﾁﾗｼ配布情報Update
'                If Not afUpdChirashi Then GoTo Err_Proc
'
'                '予約状況Update
'                If Not afUpdYoyaku Then GoTo Err_Proc
'
'                'ｸﾚｰﾑ情報Update
'                If Not afUpdClaim Then GoTo Err_Proc
'
'            End If
'
'            '出力ﾌｫｰﾏｯﾄ→No2 で １日指定の時
'            If apintFormat = 2 And apintKikanFlg = 0 Then
'
'                '担当者コメントUpdate
'                If Not afUpdComment Then GoTo Err_Proc
'
'            End If
'
'        End If
        '*********************************** upd-end   Ver002 By 鈴木
        
        '◇◆ 処理率Update ◆◇
        If Not afUpdStatus(1, CInt(90 / xTenpoCnt * (apintIdx + 1) + 5)) Then
            'エラー
            Call afUpdStatus(1, 999)
            Call csPutLog("Main", "処理率Updateｴﾗｰ", "Err_gap660")
            Call cfCloseDatabase
            Exit Sub
        End If
    
    Next
    
    '◇◆ 処理率Update ◆◇
    If apblnAllDataFlg = True Then
        '進捗率→100%
        If Not afUpdStatus(1, 100) Then
            'エラー
            Call afUpdStatus(1, 999)
            Call csPutLog("Main", "処理率Updateｴﾗｰ", "Err_gap660")
            Call cfCloseDatabase
            Exit Sub
        End If
    Else
        'ﾃﾞｰﾀ無し
        If Not afUpdStatus(1, 998) Then
            'エラー
            Call afUpdStatus(1, 999)
            Call csPutLog("Main", "処理率Updateｴﾗｰ", "Err_gap660")
            Call cfCloseDatabase
            Exit Sub
        End If
    End If
    
    'DB切断
    Call cfCloseDatabase
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("Main", "処理終了", "gap660", CInt(agLogFlg))
    
    '正常終了
    Exit Sub
    
Err_Proc:
    Call afUpdStatus(1, 999) 'ｴﾗｰ
    If dbErrDescription = "" Then
        dbErrDescription = Err.Description
    End If
    Call csPutLog("Main", dbErrDescription, "Err_gap660")
    Call cfCloseDatabase
End Sub


Function afDeleteWork()
'************************************************************************
'*  関数名　　: Function afDeleteWork()
'*  機能概要　: ワークテーブル削除
'*  引数　　　: 無し
'*  戻り値　　: True:成功, False:失敗
'*  備考　　　: 前データで同ｾｯｼｮﾝ,同作成日時削除
'* 更新履歴　 : 2007/12/13 Ver 7.12.13 新規作成　 by 大庭
'************************************************************************
    Dim xSql As String

On Error GoTo Err_Proc:

    afDeleteWork = False
    
     'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afDeleteWork", "ﾜｰｸ削除", "gap660", CInt(agLogFlg))
       
    'SVA_営業日報 - データ削除
    xSql = " DELETE FROM SVA_営業日報 "
    xSql = xSql & " WHERE 作成日時 = '" & apstrSakuseiDate & "'"
    xSql = xSql & " AND SESSIONID = '" & apintSessionID & "'"
    If cAdoExecSql(xSql, False) = False Then
        Call csPutLog("afDeleteWork", dbErrDescription, "Err_gap660")
        Call cfCloseDatabase
        Exit Function
    End If
    
    'SVA_営業日報_時間帯別 - データ削除
    xSql = " DELETE FROM SVA_営業日報_時間帯別"
    xSql = xSql & " WHERE 作成日時 = '" & apstrSakuseiDate & "'"
    xSql = xSql & " AND SESSIONID = '" & apintSessionID & "'"
    If cAdoExecSql(xSql, False) = False Then
        Call csPutLog("afDeleteWork", dbErrDescription, "Err_gap660")
        Call cfCloseDatabase
        Exit Function
    End If
    
    'W_処理状況 - データ削除
    xSql = " DELETE FROM W_処理状況 "
    xSql = xSql & " WHERE SESSIONID ='" & apintSessionID & "'"
    xSql = xSql & " AND 作成日時='" & apstrSakuseiDate & "'"
    If cAdoExecSql(xSql, False) = False Then
        Call csPutLog("afDeleteWork", dbErrDescription, "Err_gap660")
        Call cfCloseDatabase
        Exit Function
    End If
    
    afDeleteWork = True
    Exit Function
    
Err_Proc:
    If dbErrDescription = "" Then
        dbErrDescription = Err.Description
    End If
    Call csPutLog("afDeleteWork", dbErrDescription, "Err_gap660")
End Function

Function afGetGatsudoInfo()
'************************************************************************
'*  関数名　　: Function afGetGatsudoInfo()
'*  版数　　　: 001
'*  機能概要　: 企業毎の月度情報を取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功, False:失敗
'*  備考　　　:
'* 更新履歴 　: 2007/12/13 Ver 7.12.13 新規作成　 by 大庭
'************************************************************************
    Dim xSql As String
    Dim xGatsudoEndDate As String

On Error GoTo Err_Proc:
    
    afGetGatsudoInfo = False

    xSql = "select 決算日, 月度ﾌﾗｸﾞ"
    xSql = xSql & " from M_企業 WITH(NOLOCK) "
    xSql = xSql & " where 企業CD=" & agKigyoTenpoTbl(COL_KIGYOCD, apintIdx)

    Select Case cDaoSel2Mem(xSql, apKessanTbl)

    Case SQL_SUCCESS

        '月度開始日・終了日取得
        Call csGetGetudoDate(apstrDateFr, CInt(apKessanTbl(0, 0)), CInt(apKessanTbl(1, 0)), apGatsudoStrDate, xGatsudoEndDate)
        
        '期間指定が月度をまたがっているか？
        If xGatsudoEndDate < apstrDateTo Then
            apblnGekkeiFlg = False    'またがり→月計集計無し
        Else
            apblnGekkeiFlg = True     'またがらず→月計集計有り
            apGatsudoStrDate_L = DateAdd("yyyy", -1, apGatsudoStrDate) '前年月度開始日
        End If
      
    Case SQL_DATA_NONE
        Call csPutLog("afGetGatsudoInfo", "M_企業データ無し", "Err_gap660")
        Exit Function
        
    Case SQL_NG
        Call csPutLog("afGetGatsudoInfo", dbErrDescription, "Err_gap660")
        Exit Function
        
    End Select
    
    apstrDateFr_L = DateAdd("yyyy", -1, apstrDateFr)  '前年期間開始日
    apstrDateTo_L = DateAdd("yyyy", -1, apstrDateTo)  '前年期間終了日
    
    '正常終了
    afGetGatsudoInfo = True
    Exit Function
    
Err_Proc:
    If dbErrDescription = "" Then
        dbErrDescription = Err.Description
    End If
    Call csPutLog("afGetGatsudoInfo", dbErrDescription, "Err_gap660")
End Function

Function afInsHibetsuUriageF()
'************************************************************************
'*  関数名　 : Function afInsHibetsuUriageF()
'*  機能概要 : A_日別売上Fデータチェック＆insert
'*  引数　　 : 無し
'*  戻り値　 : True:成功, False:失敗
'*  備考　　 :
'*  更新履歴 : 2007/12/13 Ver 7.12.13 新規作成　 by 大庭
'*           : 2008/06/03 Ver 8.6.3 日別･月別売上実績は税抜で表示に変更 By 大庭
'*           : 2009/06/05 Ver 002   日別データ出力に対応 By 鈴木
'*           : Rev 12.12.3 PF T-Point対応  by 高木
'************************************************************************
    Dim xSql As String
    Dim xIdx As String
    Dim xDataTbl() As String
    Const COL_JUNURI As Integer = 0
    Const COL_ZEINUKI As Integer = 1
    Const COL_KABUSOKU As Integer = 2
    Const COL_GENKIN As Integer = 3
    Const COL_CREDIT As Integer = 4
    Const COL_NYUKIN As Integer = 5
    Const COL_SYUKIN As Integer = 6
    Const COL_GINKOUNYUKIN As Integer = 7
    Const COL_TENKOU As Integer = 8
    Const COL_REJIZAN As Integer = 9
    Const COL_KURIKOSHI As Integer = 10
    Const COL_KIN10000 As Integer = 11
    Const COL_KIN5000 As Integer = 12
    Const COL_KIN2000 As Integer = 13
    Const COL_KIN1000 As Integer = 14
    Const COL_KIN500 As Integer = 15
    Const COL_KIN100 As Integer = 16
    Const COL_KIN50 As Integer = 17
    Const COL_KIN10 As Integer = 18
    Const COL_KIN5 As Integer = 19
    Const COL_KIN1 As Integer = 20

    Dim P_COL_T_POINT As Integer

On Error GoTo Err_Proc:
    
    afInsHibetsuUriageF = False

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afInsHibetsuUriageF", "データチェック・売上データ集計", "gap660", CInt(agLogFlg))
    
    '★日計　当年
    If apintKikanFlg = 0 Then
        '☆１日指定時
    
        P_COL_T_POINT = 21
    
        xSql = "select 純売上+消費税,純売上,過不足,現金売上金額,ｸﾚｼﾞｯﾄ売上金額,入金金額,出金金額,銀行入金額,"
        xSql = xSql & "天候,レジ残高,繰越準備金,金種10000,金種5000,金種2000,"
        xSql = xSql & "金種1000,金種500,金種100,金種50,金種10,金種5,金種1,ISNULL(Tﾎﾟｲﾝﾄ金額, 0) Tﾎﾟｲﾝﾄ金額 "
        xSql = xSql & "From A_日別売上F WITH(NOLOCK) "
        xSql = xSql & " LEFT JOIN"
        xSql = xSql & " ("
        xSql = xSql & "     SELECT  企業CD, 店舗CD, 売上日,"
        xSql = xSql & "             ISNULL(SUM(支払金額2+支払金額3+支払金額4), 0) Tﾎﾟｲﾝﾄ金額"
        xSql = xSql & "     FROM    A_宅配支払明細F WITH(NOLOCK)"
        xSql = xSql & "     WHERE   企業CD = " & agKigyoTenpoTbl(COL_KIGYOCD, apintIdx)
        xSql = xSql & "         AND 店舗CD = " & agKigyoTenpoTbl(COL_TENPOCD, apintIdx)
        xSql = xSql & "         AND 売上日 = '" & apstrDateFr & "'"
        xSql = xSql & "     GROUP BY"
        xSql = xSql & "             企業CD, 店舗CD, 売上日"
        xSql = xSql & " ) A_宅配支払明細F "
        xSql = xSql & " ON  A_日別売上F.企業CD = A_宅配支払明細F.企業CD "
        xSql = xSql & " AND A_日別売上F.店舗CD = A_宅配支払明細F.店舗CD "
        xSql = xSql & " AND A_日別売上F.売上日 = A_宅配支払明細F.売上日 "
'        xSql = xSql & "INNER JOIN M_販売形態 "
'        xSql = xSql & "  ON  A_日別売上F.企業CD=M_販売形態.企業CD"
'        xSql = xSql & "  AND M_販売形態.販売区分 >= 1 "
'        xSql = xSql & "  AND M_販売形態.販売区分 <= 4 "
'        xSql = xSql & "INNER JOIN M_ｸﾚｰﾑ区分 "
'        xSql = xSql & "  ON  A_日別売上F.企業CD=M_ｸﾚｰﾑ区分.企業CD "
        xSql = xSql & "Where A_日別売上F.企業CD=" & agKigyoTenpoTbl(COL_KIGYOCD, apintIdx)
        xSql = xSql & "  and A_日別売上F.店舗CD=" & agKigyoTenpoTbl(COL_TENPOCD, apintIdx)
        xSql = xSql & "  and A_日別売上F.売上日= '" & apstrDateFr & "'"
        xSql = xSql & "  and A_日別売上F.企業CD in (select 企業CD from M_販売形態 WITH(NOLOCK))"
        xSql = xSql & "  and A_日別売上F.企業CD in (select 企業CD from M_ｸﾚｰﾑ区分 WITH(NOLOCK))"
        
        Select Case cDaoSel2Mem(xSql, xDataTbl)
        Case SQL_SUCCESS
            apblnDataFlg = True  'ﾃﾞｰﾀ有り
            'insert
            xSql = "insert into SVA_営業日報"
'            xSql = xSql & "(SESSIONID,作成日時,企業CD,企業名称,店舗CD,店舗名称,対象期間,"
            xSql = xSql & "(SESSIONID,作成日時,企業CD,店舗CD,店舗名称,対象期間,"
            xSql = xSql & "本日天気,担当,本日のｲﾍﾞﾝﾄ,担当者コメント,"
            xSql = xSql & "売上_日計実績,売上_日計実績税抜,過不足金_日計本日,"
            xSql = xSql & "回収_現金売上,回収_ｸﾚｼﾞｯﾄ,回収_Tﾎﾟｲﾝﾄ,回収_入金,回収_出金,"
            xSql = xSql & "回収_現在在高,回収_翌日釣銭,回収_銀行入金,"
            xSql = xSql & "回収_銀行入金_担当,回収_過不足,"
            xSql = xSql & "金種_10000,金種_5000,金種_2000,金種_1000,"
            xSql = xSql & "金種_500,金種_100,金種_50,金種_10,金種_5,金種_1) "
            
            xSql = xSql & "select '" & apintSessionID & "',"
            xSql = xSql & "'" & apstrSakuseiDate & "',"
            xSql = xSql & agKigyoTenpoTbl(COL_KIGYOCD, apintIdx) & "," ' M_企業.企業名称,"
            xSql = xSql & agKigyoTenpoTbl(COL_TENPOCD, apintIdx) & ", "
            If apstrPrcID = "GAR663" And agKigyoTenpoTbl(COL_KIGYOCD, apintIdx) <> apintJiKigyoCd Then
                xSql = xSql & "M_店舗.店舗名称 + '(' + M_企業.企業名称 + ')', "
            Else
                xSql = xSql & "M_店舗.店舗名称 , "
            End If
            xSql = xSql & "'" & Format(apstrDateFr, "yyyy年mm月dd日（aaa）") & "',"
            Select Case xDataTbl(COL_TENKOU, 0)
            Case "0"
                xSql = xSql & "'未入力',"
            Case "1"
                xSql = xSql & "'晴',"
            Case "2"
                xSql = xSql & "'曇',"
            Case "3"
                xSql = xSql & "'雨',"
            Case "4"
                xSql = xSql & "'雪',"
            Case "5"
                xSql = xSql & "'その他',"
            End Select
            xSql = xSql & "M_社員_締.氏名, A_日次締F.ｲﾍﾞﾝﾄ, A_日次締F.ｺﾒﾝﾄ,"
            xSql = xSql & xDataTbl(COL_JUNURI, 0) & ","
            xSql = xSql & xDataTbl(COL_ZEINUKI, 0) & ","
            xSql = xSql & xDataTbl(COL_KABUSOKU, 0) & ","
            xSql = xSql & xDataTbl(COL_GENKIN, 0) & ","
            xSql = xSql & xDataTbl(COL_CREDIT, 0) & ","
            xSql = xSql & xDataTbl(P_COL_T_POINT, 0) & ","
            xSql = xSql & xDataTbl(COL_NYUKIN, 0) & ","
            xSql = xSql & xDataTbl(COL_SYUKIN, 0) & ","
            xSql = xSql & xDataTbl(COL_REJIZAN, 0) & ","
            xSql = xSql & xDataTbl(COL_KURIKOSHI, 0) & ","
            xSql = xSql & xDataTbl(COL_GINKOUNYUKIN, 0) & ","
            xSql = xSql & "M_社員_銀行.氏名,"
            xSql = xSql & xDataTbl(COL_KABUSOKU, 0) & ","
            xSql = xSql & xDataTbl(COL_KIN10000, 0) & ","
            xSql = xSql & xDataTbl(COL_KIN5000, 0) & ","
            xSql = xSql & xDataTbl(COL_KIN2000, 0) & ","
            xSql = xSql & xDataTbl(COL_KIN1000, 0) & ","
            xSql = xSql & xDataTbl(COL_KIN500, 0) & ","
            xSql = xSql & xDataTbl(COL_KIN100, 0) & ","
            xSql = xSql & xDataTbl(COL_KIN50, 0) & ","
            xSql = xSql & xDataTbl(COL_KIN10, 0) & ","
            xSql = xSql & xDataTbl(COL_KIN5, 0) & ","
            xSql = xSql & xDataTbl(COL_KIN1, 0) & " "
            
            xSql = xSql & "From M_企業 WITH(NOLOCK) "
            xSql = xSql & "left join M_店舗 WITH(NOLOCK)"
            xSql = xSql & "  on M_企業.企業CD=M_店舗.企業CD "
            xSql = xSql & "left join A_日次締F WITH(NOLOCK)"
            xSql = xSql & "  on  M_企業.企業CD=A_日次締F.企業CD"
            xSql = xSql & "  and M_店舗.店舗CD=A_日次締F.店舗CD"
            xSql = xSql & "  and 売上日='" & apstrDateFr & "' "
            xSql = xSql & "left join M_社員 as M_社員_締 WITH(NOLOCK)"
            xSql = xSql & "  on  A_日次締F.企業CD=M_社員_締.企業CD"
            xSql = xSql & "  and A_日次締F.締担当者=M_社員_締.社員CD "
            xSql = xSql & "left join M_社員 as M_社員_銀行 WITH(NOLOCK)"
            xSql = xSql & "  on  A_日次締F.企業CD=M_社員_銀行.企業CD"
            xSql = xSql & "  and A_日次締F.銀行入金担当者=M_社員_銀行.社員CD "
            xSql = xSql & "Where M_企業.企業CD=" & agKigyoTenpoTbl(COL_KIGYOCD, apintIdx)
            xSql = xSql & "  and M_店舗.店舗CD=" & agKigyoTenpoTbl(COL_TENPOCD, apintIdx)
        
            If cAdoExecSql(xSql, False) = False Then
                Call csPutLog("afInsHibetsuUriageF", dbErrDescription & " 【SQL】" & xSql, "Err_gap660")
                Exit Function
            End If
        
        Case SQL_DATA_NONE
            apblnDataFlg = False 'ﾃﾞｰﾀ無し
            afInsHibetsuUriageF = True
            Call csPutLog("afInsHibetsuUriageF", "データ無し", "gap660", CInt(agLogFlg))
            Exit Function
            
        Case SQL_NG              'ｴﾗｰ
            Call csPutLog("afInsHibetsuUriageF", dbErrDescription & " 【SQL】" & xSql, "gap660")
            Exit Function
        End Select
        
    Else
        '☆期間指定
    
        P_COL_T_POINT = 8
        
        xSql = "select sum(純売上+消費税),sum(純売上),sum(過不足),sum(現金売上金額),"
        xSql = xSql & "sum(ｸﾚｼﾞｯﾄ売上金額),sum(入金金額),sum(出金金額),sum(銀行入金額), "
        xSql = xSql & "SUM(ISNULL(支払金額2, 0)) + SUM(ISNULL(支払金額3, 0)) + SUM(ISNULL(支払金額4, 0)) Tﾎﾟｲﾝﾄ金額 "
        xSql = xSql & "From A_日別売上F WITH(NOLOCK) "
        xSql = xSql & " LEFT HASH JOIN "
        xSql = xSql & "   ( SELECT 企業CD, 店舗CD, 売上日, "
        xSql = xSql & "            SUM(ISNULL(支払金額2, 0)) 支払金額2, "
        xSql = xSql & "            SUM(ISNULL(支払金額3, 0)) 支払金額3, "
        xSql = xSql & "            SUM(ISNULL(支払金額4, 0)) 支払金額4 "
        xSql = xSql & "     FROM A_宅配支払明細F WITH(NOLOCK) "
        xSql = xSql & "     Where 企業CD=" & agKigyoTenpoTbl(COL_KIGYOCD, apintIdx)
        xSql = xSql & "       and 店舗CD=" & agKigyoTenpoTbl(COL_TENPOCD, apintIdx)
        xSql = xSql & "       and 売上日 between '" & apstrDateFr & "' and '" & apstrDateTo & "'"
        xSql = xSql & "     GROUP BY 企業CD, 店舗CD, 売上日 "
        xSql = xSql & "   ) A_宅配支払明細F"
        xSql = xSql & " ON  A_日別売上F.企業CD = A_宅配支払明細F.企業CD "
        xSql = xSql & " AND A_日別売上F.店舗CD = A_宅配支払明細F.店舗CD "
        xSql = xSql & " AND A_日別売上F.売上日 = A_宅配支払明細F.売上日 "
'        xSql = xSql & "INNER JOIN M_販売形態 "
'        xSql = xSql & "  ON  A_日別売上F.企業CD=M_販売形態.企業CD"
'        xSql = xSql & "  AND M_販売形態.販売区分 >= 1 "
'        xSql = xSql & "  AND M_販売形態.販売区分 <= 4 "
'        xSql = xSql & "INNER JOIN M_ｸﾚｰﾑ区分 "
'        xSql = xSql & "  ON  A_日別売上F.企業CD=M_ｸﾚｰﾑ区分.企業CD "
        xSql = xSql & "Where A_日別売上F.企業CD=" & agKigyoTenpoTbl(COL_KIGYOCD, apintIdx)
        xSql = xSql & "  and A_日別売上F.店舗CD=" & agKigyoTenpoTbl(COL_TENPOCD, apintIdx)
        xSql = xSql & "  and A_日別売上F.売上日 between '" & apstrDateFr & "' and '" & apstrDateTo & "'"
        xSql = xSql & "  and A_日別売上F.企業CD in (select 企業CD from M_販売形態 WITH(NOLOCK))"
        xSql = xSql & "  and A_日別売上F.企業CD in (select 企業CD from M_ｸﾚｰﾑ区分 WITH(NOLOCK))"
       
        Select Case cDaoSel2Mem(xSql, xDataTbl)
        Case SQL_SUCCESS
        
            If xDataTbl(0, 0) <> "" Then
                apblnDataFlg = True  'ﾃﾞｰﾀ有り
                'insert
                xSql = "insert into SVA_営業日報"
'                xSql = xSql & "(SESSIONID,作成日時,企業CD,企業名称,店舗CD,店舗名称,"
                xSql = xSql & "(SESSIONID,作成日時,企業CD,店舗CD,店舗名称,"
                xSql = xSql & "対象期間,売上_日計実績,売上_日計実績税抜,過不足金_日計本日,"
                xSql = xSql & "回収_現金売上,回収_ｸﾚｼﾞｯﾄ,回収_入金,回収_出金,回収_銀行入金,回収_過不足,回収_Tﾎﾟｲﾝﾄ) "
                
                xSql = xSql & "select '" & apintSessionID & "',"
                xSql = xSql & "'" & apstrSakuseiDate & "',"
                xSql = xSql & agKigyoTenpoTbl(COL_KIGYOCD, apintIdx) & "," ' M_企業.企業名称,"
                xSql = xSql & agKigyoTenpoTbl(COL_TENPOCD, apintIdx) & ", "
                'sv時…自企業以外の場合は店舗名の後に(企業名)
                If apstrPrcID = "GAR663" And agKigyoTenpoTbl(COL_KIGYOCD, apintIdx) <> apintJiKigyoCd Then
                    xSql = xSql & "M_店舗.店舗名称 + '(' + M_企業.企業名称 + ')', "
                Else
                    xSql = xSql & "M_店舗.店舗名称 , "
                End If
                xSql = xSql & "'" & Format(apstrDateFr, "yyyy年mm月dd日") & "～" & Format(apstrDateTo, "yyyy年mm月dd日") & "',"
                xSql = xSql & xDataTbl(COL_JUNURI, 0) & ","
                xSql = xSql & xDataTbl(COL_ZEINUKI, 0) & ","
                xSql = xSql & xDataTbl(COL_KABUSOKU, 0) & ","
                xSql = xSql & xDataTbl(COL_GENKIN, 0) & ","
                xSql = xSql & xDataTbl(COL_CREDIT, 0) & ","
                xSql = xSql & xDataTbl(COL_NYUKIN, 0) & ","
                xSql = xSql & xDataTbl(COL_SYUKIN, 0) & ","
                xSql = xSql & xDataTbl(COL_GINKOUNYUKIN, 0) & ","
                xSql = xSql & xDataTbl(COL_KABUSOKU, 0) & ","
                xSql = xSql & xDataTbl(P_COL_T_POINT, 0) & " "
                
                xSql = xSql & "From M_企業 WITH(NOLOCK) "
                xSql = xSql & "left join M_店舗 WITH(NOLOCK)"
                xSql = xSql & "  on M_企業.企業CD=M_店舗.企業CD "
                xSql = xSql & "Where M_企業.企業CD=" & agKigyoTenpoTbl(COL_KIGYOCD, apintIdx)
                xSql = xSql & "  and M_店舗.店舗CD=" & agKigyoTenpoTbl(COL_TENPOCD, apintIdx)
        
                If cAdoExecSql(xSql, False) = False Then
                    Call csPutLog("afInsHibetsuUriageF", dbErrDescription & " 【SQL】" & xSql, "Err_gap660")
                    Exit Function
                End If
            Else
                apblnDataFlg = False 'ﾃﾞｰﾀ無し
                afInsHibetsuUriageF = True
                Call csPutLog("afInsHibetsuUriageF", "データ無し", "gap660", CInt(agLogFlg))
                Exit Function
            End If
        Case SQL_NG
            Call csPutLog("afInsHibetsuUriageF", dbErrDescription, "gap660")
            Exit Function
        End Select
    End If
    
    '★日計　前年・前年比
    xSql = "Update SVA_営業日報 set "
    xSql = xSql & "売上合計_日計前年当日=isnull(純売上,0),"
    xSql = xSql & "売上合計_日計前年比="
    xSql = xSql & "  case when isnull(純売上,0)=0 then 0 else round(SVA_営業日報.売上_日計実績/純売上*1000,0)/10 end,"
    xSql = xSql & "過不足金_日計前年当日=isnull(過不足,0),"
    xSql = xSql & "過不足金_日計前年比="
    xSql = xSql & "  case when isnull(過不足,0)=0 then 0 else round(SVA_営業日報.過不足金_日計本日/過不足*1000,0)/10 end "
    
    If apintKikanFlg = 0 Then '1日指定時
        xSql = xSql & ",前年天気=case when 天候=0 then '未入力' "
        xSql = xSql & "               when 天候=1 then '晴'"
        xSql = xSql & "               when 天候=2 then '曇'"
        xSql = xSql & "               when 天候=3 then '雨'"
        xSql = xSql & "               when 天候=4 then '雪'"
        xSql = xSql & "               when 天候=5 then 'その他' end "
    End If
    xSql = xSql & "From ("
    xSql = xSql & "select isnull(sum(純売上+消費税),0) as 純売上,isnull(sum(過不足),0) as 過不足"
    If apintKikanFlg = 0 Then '1日指定時
        xSql = xSql & ",天候 "
    End If
    xSql = xSql & "      From A_日別売上F WITH(NOLOCK)"
    xSql = xSql & "      Where 企業CD=" & agKigyoTenpoTbl(COL_KIGYOCD, apintIdx)
    xSql = xSql & "        and 店舗CD=" & agKigyoTenpoTbl(COL_TENPOCD, apintIdx)
    xSql = xSql & "        and 売上日 between '" & apstrDateFr_L & "' and '" & apstrDateTo_L & "'"
    If apintKikanFlg = 0 Then '1日指定時
        xSql = xSql & " group by 天候 "
    End If
    xSql = xSql & ") as A_日別売上F "
    
    '*********************************** add-start Rev10.3.10 By大庭 (ﾃﾞｰﾀが無い場合に0でUPDATEされるのを防ぐ）
    xSql = xSql & " right join (select SESSIONID as SES from SVA_営業日報 WITH(NOLOCK) "
    xSql = xSql & "   where SVA_営業日報.作成日時='" & apstrSakuseiDate & "'"
    xSql = xSql & "     and SVA_営業日報.SESSIONID='" & apintSessionID & "'"
    xSql = xSql & "     and SVA_営業日報.企業CD=" & agKigyoTenpoTbl(COL_KIGYOCD, apintIdx)
    xSql = xSql & "     and SVA_営業日報.店舗CD=" & agKigyoTenpoTbl(COL_TENPOCD, apintIdx)
    xSql = xSql & "  ) WSVA_営業日報"
    xSql = xSql & "  on SES='" & apintSessionID & "'"
    '*********************************** add-end Rev10.3.10 By大庭
    
    xSql = xSql & " Where 作成日時='" & apstrSakuseiDate & "'"
    xSql = xSql & "   and SESSIONID='" & apintSessionID & "'"
    xSql = xSql & "   and 企業CD=" & agKigyoTenpoTbl(COL_KIGYOCD, apintIdx)
    xSql = xSql & "   and 店舗CD=" & agKigyoTenpoTbl(COL_TENPOCD, apintIdx)
    '*********************************** add-start Ver002 By 鈴木 日別データ出力に対応
    If apintKikanFlg = 0 Then
        '1日指定時
        xSql = xSql & "   and 対象期間 = '" & Format(apstrDateFr, "yyyy年mm月dd日（aaa）") & "'"
    Else
        xSql = xSql & "   and 対象期間 = '" & Format(apstrDateFr, "yyyy年mm月dd日") & "～" & Format(apstrDateTo, "yyyy年mm月dd日") & "'"
    End If
    '*********************************** add-end   Ver002 By 鈴木
    
    If cAdoExecSql(xSql, False) = False Then
        Call csPutLog("afInsHibetsuUriageF", dbErrDescription & " 【SQL】" & xSql, "Err_gap660")
        Exit Function
    End If

    '期間指定が月またがりでないときのみupdate
    If apblnGekkeiFlg = True Then
        
        '★月計　当月
        xSql = "Update SVA_営業日報 set "
        xSql = xSql & "売上_月計実績=isnull(純売上,0),"
        xSql = xSql & "売上_月計実績税抜=isnull(純売上税抜,0),"
        xSql = xSql & "過不足金_月計当月=isnull(過不足,0),"
        xSql = xSql & "月計出力=1 "
        xSql = xSql & "From ("
        xSql = xSql & "select isnull(sum(純売上+消費税),0) as 純売上,isnull(sum(純売上),0) as 純売上税抜,isnull(sum(過不足),0) as 過不足"
        xSql = xSql & "      From A_日別売上F WITH(NOLOCK)"
        xSql = xSql & "      Where 企業CD=" & agKigyoTenpoTbl(COL_KIGYOCD, apintIdx)
        xSql = xSql & "        and 店舗CD=" & agKigyoTenpoTbl(COL_TENPOCD, apintIdx)
        xSql = xSql & "        and 売上日 between '" & apGatsudoStrDate & "' and '" & apstrDateTo & "'"
        xSql = xSql & ") as A_日別売上F "
        '*********************************** add-start Rev10.3.10 By大庭 (ﾃﾞｰﾀが無い場合に0でUPDATEされるのを防ぐ）
        xSql = xSql & " right join (select SESSIONID as SES from SVA_営業日報 WITH(NOLOCK) "
        xSql = xSql & "   where SVA_営業日報.作成日時='" & apstrSakuseiDate & "'"
        xSql = xSql & "     and SVA_営業日報.SESSIONID='" & apintSessionID & "'"
        xSql = xSql & "     and SVA_営業日報.企業CD=" & agKigyoTenpoTbl(COL_KIGYOCD, apintIdx)
        xSql = xSql & "     and SVA_営業日報.店舗CD=" & agKigyoTenpoTbl(COL_TENPOCD, apintIdx)
        xSql = xSql & "  ) WSVA_営業日報"
        xSql = xSql & "  on SES='" & apintSessionID & "'"
        '*********************************** add-end Rev10.3.10 By大庭
        xSql = xSql & " Where 作成日時='" & apstrSakuseiDate & "'"
        xSql = xSql & "   and SESSIONID='" & apintSessionID & "'"
        xSql = xSql & "   and 企業CD=" & agKigyoTenpoTbl(COL_KIGYOCD, apintIdx)
        xSql = xSql & "   and 店舗CD=" & agKigyoTenpoTbl(COL_TENPOCD, apintIdx)
        '*********************************** add-start Ver002 By 鈴木 日別データ出力に対応
        If apintKikanFlg = 0 Then
            '1日指定時
            xSql = xSql & "   and 対象期間 = '" & Format(apstrDateFr, "yyyy年mm月dd日（aaa）") & "'"
        Else
            xSql = xSql & "   and 対象期間 = '" & Format(apstrDateFr, "yyyy年mm月dd日") & "～" & Format(apstrDateTo, "yyyy年mm月dd日") & "'"
        End If
        '*********************************** add-end   Ver002 By 鈴木
        
        If cAdoExecSql(xSql, False) = False Then
            Call csPutLog("afInsHibetsuUriageF", dbErrDescription & " 【SQL】" & xSql, "Err_gap660")
            Exit Function
        End If
        
        
        '★月計　前年・前年比
        xSql = "Update SVA_営業日報 set "
        xSql = xSql & "売上合計_月計前年当月=純売上,"
        xSql = xSql & "売上合計_月計前年比="
        xSql = xSql & "  case when 純売上=0 then 0 else round(SVA_営業日報.売上_月計実績/純売上*1000,0)/10 end,"
        xSql = xSql & "過不足金_月計前年当月=過不足,"
        xSql = xSql & "過不足金_月計前年比="
        xSql = xSql & "  case when 過不足=0 then 0 else round(SVA_営業日報.過不足金_月計当月/過不足*1000,0)/10 end "
        xSql = xSql & "From ("
        xSql = xSql & "select isnull(sum(純売上+消費税),0) as 純売上,isnull(sum(過不足),0) as 過不足"
        xSql = xSql & "      From A_日別売上F WITH(NOLOCK)"
        xSql = xSql & "      Where 企業CD=" & agKigyoTenpoTbl(COL_KIGYOCD, apintIdx)
        xSql = xSql & "        and 店舗CD=" & agKigyoTenpoTbl(COL_TENPOCD, apintIdx)
        xSql = xSql & "        and 売上日 between '" & apGatsudoStrDate_L & "' and '" & apstrDateTo_L & "'"
        xSql = xSql & ") as A_日別売上F "
        
        '*********************************** add-start Rev10.3.10 By大庭 (ﾃﾞｰﾀが無い場合に0でUPDATEされるのを防ぐ）
        xSql = xSql & " right join (select SESSIONID as SES from SVA_営業日報 WITH(NOLOCK) "
        xSql = xSql & "   where SVA_営業日報.作成日時='" & apstrSakuseiDate & "'"
        xSql = xSql & "     and SVA_営業日報.SESSIONID='" & apintSessionID & "'"
        xSql = xSql & "     and SVA_営業日報.企業CD=" & agKigyoTenpoTbl(COL_KIGYOCD, apintIdx)
        xSql = xSql & "     and SVA_営業日報.店舗CD=" & agKigyoTenpoTbl(COL_TENPOCD, apintIdx)
        xSql = xSql & "  ) WSVA_営業日報"
        xSql = xSql & "  on SES='" & apintSessionID & "'"
        '*********************************** add-end Rev10.3.10 By大庭
        
        xSql = xSql & " Where 作成日時='" & apstrSakuseiDate & "'"
        xSql = xSql & "   and SESSIONID='" & apintSessionID & "'"
        xSql = xSql & "   and 企業CD=" & agKigyoTenpoTbl(COL_KIGYOCD, apintIdx)
        xSql = xSql & "   and 店舗CD=" & agKigyoTenpoTbl(COL_TENPOCD, apintIdx)
        '*********************************** add-start Ver002 By 鈴木 日別データ出力に対応
        If apintKikanFlg = 0 Then
            '1日指定時
            xSql = xSql & "   and 対象期間 = '" & Format(apstrDateFr, "yyyy年mm月dd日（aaa）") & "'"
        Else
            xSql = xSql & "   and 対象期間 = '" & Format(apstrDateFr, "yyyy年mm月dd日") & "～" & Format(apstrDateTo, "yyyy年mm月dd日") & "'"
        End If
        '*********************************** add-end   Ver002 By 鈴木
        
        If cAdoExecSql(xSql, False) = False Then
            Call csPutLog("afInsHibetsuUriageF", dbErrDescription & " 【SQL】" & xSql, "Err_gap660")
            Exit Function
        End If
        
    End If
    
    afInsHibetsuUriageF = True
    Exit Function
    
Err_Proc:
    If dbErrDescription = "" Then
        dbErrDescription = Err.Description
    End If
    Call csPutLog("afInsHibetsuUriageF", dbErrDescription & " 【SQL】" & xSql, "Err_gap660")
End Function

Function afInsHibetsuUriageYosanF()
'************************************************************************
'*  関数名　 : Function afInsHibetsuUriageYosanF()
'*  機能概要 : A_日別売上予算FのﾃﾞｰﾀをUpdate
'*  引数　　 : 無し
'*  戻り値　 : True:成功, False:失敗
'*  備考　　 :
'*  更新履歴 : 2007/12/13 Ver 7.12.13 新規作成　 by 大庭
'*           : 2009/06/05 Ver 002   日別データ出力に対応 By 鈴木
'************************************************************************
    Dim xSql As String
    Dim xIdx As Integer
    
On Error GoTo Err_Proc:
    
    afInsHibetsuUriageYosanF = False

    For xIdx = 0 To 1
    
        If xIdx = 1 And apblnGekkeiFlg = False Then
            Exit For  '月またがり時は月計の計算なし
        End If
    
        xSql = "Update SVA_営業日報 set "
        If xIdx = 0 Then
            xSql = xSql & "売上_日計予算=予算,"
            xSql = xSql & "売上_日計達成率="
            xSql = xSql & "  case when 予算=0 then 0 else round(SVA_営業日報.売上_日計実績税抜/予算*1000,0)/10 end "
        Else
            xSql = xSql & "売上_月計予算=予算,"
            xSql = xSql & "売上_月計達成率="
            xSql = xSql & "  case when 予算=0 then 0 else round(SVA_営業日報.売上_月計実績税抜/予算*1000,0)/10 end "
        End If
        xSql = xSql & "From ("
        xSql = xSql & "select isnull(sum(金額),0) as 予算 "
        xSql = xSql & "      From A_日別売上予算F WITH(NOLOCK)"
        xSql = xSql & "      Where 企業CD=" & agKigyoTenpoTbl(COL_KIGYOCD, apintIdx)
        xSql = xSql & "        and 店舗CD=" & agKigyoTenpoTbl(COL_TENPOCD, apintIdx)
        If xIdx = 0 Then
            xSql = xSql & "    and 売上日 between '" & apstrDateFr & "' and '" & apstrDateTo & "'"
        Else
            xSql = xSql & "    and 売上日 between '" & apGatsudoStrDate & "' and '" & apstrDateTo & "'"
        End If
        xSql = xSql & ") as A_日別売上予算F "
        
        '*********************************** add-start Rev10.3.10 By大庭 (ﾃﾞｰﾀが無い場合に0でUPDATEされるのを防ぐ）
        xSql = xSql & " right join (select SESSIONID as SES from SVA_営業日報 WITH(NOLOCK) "
        xSql = xSql & "   where SVA_営業日報.作成日時='" & apstrSakuseiDate & "'"
        xSql = xSql & "     and SVA_営業日報.SESSIONID='" & apintSessionID & "'"
        xSql = xSql & "     and SVA_営業日報.企業CD=" & agKigyoTenpoTbl(COL_KIGYOCD, apintIdx)
        xSql = xSql & "     and SVA_営業日報.店舗CD=" & agKigyoTenpoTbl(COL_TENPOCD, apintIdx)
        xSql = xSql & "  ) WSVA_営業日報"
        xSql = xSql & "  on SES='" & apintSessionID & "'"
        '*********************************** add-end Rev10.3.10 By大庭
        
        xSql = xSql & " Where 作成日時='" & apstrSakuseiDate & "'"
        xSql = xSql & "   and SESSIONID='" & apintSessionID & "'"
        xSql = xSql & "   and 企業CD=" & agKigyoTenpoTbl(COL_KIGYOCD, apintIdx)
        xSql = xSql & "   and 店舗CD=" & agKigyoTenpoTbl(COL_TENPOCD, apintIdx)
        '*********************************** add-start Ver002 By 鈴木 日別データ出力に対応
        If apintKikanFlg = 0 Then
            '1日指定時
            xSql = xSql & "   and 対象期間 = '" & Format(apstrDateFr, "yyyy年mm月dd日（aaa）") & "'"
        Else
            xSql = xSql & "   and 対象期間 = '" & Format(apstrDateFr, "yyyy年mm月dd日") & "～" & Format(apstrDateTo, "yyyy年mm月dd日") & "'"
        End If
        '*********************************** add-end   Ver002 By 鈴木
        
        If cAdoExecSql(xSql, False) = False Then
            Call csPutLog("afInsHibetsuUriageYosanF", dbErrDescription, "Err_gap660")
            Exit Function
        End If
    
    Next

    afInsHibetsuUriageYosanF = True
    Exit Function
    
Err_Proc:
    If dbErrDescription = "" Then
        dbErrDescription = Err.Description
    End If
    Call csPutLog("afInsHibetsuUriageYosanF", dbErrDescription & " 【SQL】" & xSql, "Err_gap660")
End Function


Private Function afUpdUriage() As Boolean
'************************************************************************
'* 関数名   : afUpdUriage
'* 機能概要 : 売上関係のﾃﾞｰﾀをupdate
'* 引数　　 : 無し
'* 戻り値　 : true:成功 False:失敗
'* 備考     :
'* 更新履歴 : 2007/12/13 Ver 7.12.13 新規作成　 by 大庭
'*          : 2009/06/05 Ver 002   日別データ出力に対応 By 鈴木
'*          : 2010/03/10 Rev 10.3.10 帳票SVF化対応 By 大庭
'*          : Rev 21.5.16  No.226 宅配システム 新サイトデータ連携対応 by tamura
'************************************************************************
    Dim xSql As String
    Dim xIdx As Integer
    Dim xIdx_S As Integer
    Dim xIdx_T As Integer
    Dim xstrCol As String
    Dim xstrKikan As String
    Dim xDataTbl() As String
    Const COL_HANBAIKBN As Integer = 0
    Const COL_JIKANTAI As Integer = 1
    Const COL_CNT As Integer = 2
    Const COL_KIN As Integer = 3
    
On Error GoTo Err_Proc:
    
    afUpdUriage = False
    
    '★販売形態名称取得
    xSql = "select 販売形態 from M_販売形態 WITH(NOLOCK) "
    xSql = xSql & "Where 企業CD=" & agKigyoTenpoTbl(COL_KIGYOCD, apintIdx)
    xSql = xSql & "and 販売区分 between 1 and 4 "
    xSql = xSql & "order by 販売区分"
    Select Case cDaoSel2Mem(xSql, xDataTbl)
    Case SQL_DATA_NONE
        Call csPutLog("afUpdUriage", "M_販売形態にﾃﾞｰﾀがありません", "Err_gap660")
        Exit Function
        
    Case SQL_NG    'ｴﾗｰ
        Call csPutLog("afUpdUriage", dbErrDescription, "Err_gap660")
        Exit Function
        
    End Select
    
'*********************************** add-start Ver002 By 鈴木
    '★販売形態が4種類設定されていない場合、エラー
    If UBound(xDataTbl, 2) < 3 Then
        Call csPutLog("afUpdUriage", "M_販売形態にﾃﾞｰﾀがありません", "Err_gap660")
        Exit Function
    End If
'*********************************** add-end   Ver002 By 鈴木
    
    '★販売形態名称をUpdate
    xSql = "Update SVA_営業日報 set "
    xSql = xSql & " 売上合計_ﾃﾞﾘﾊﾞﾘｰ名称='" & xDataTbl(0, 0) & "' "
    xSql = xSql & ",売上合計_TO名称='" & xDataTbl(0, 1) & "' "
    xSql = xSql & ",売上合計_社内販売名称='" & xDataTbl(0, 2) & "' "
    xSql = xSql & ",売上合計_NET販売名称='" & xDataTbl(0, 3) & "（配達）' "
    xSql = xSql & " Where 作成日時='" & apstrSakuseiDate & "'"
    xSql = xSql & "   and SESSIONID='" & apintSessionID & "'"
    xSql = xSql & "   and 企業CD=" & agKigyoTenpoTbl(COL_KIGYOCD, apintIdx)
    xSql = xSql & "   and 店舗CD=" & agKigyoTenpoTbl(COL_TENPOCD, apintIdx)
'*********************************** add-start Ver002 By 鈴木 日別データ出力に対応
    If apintKikanFlg = 0 Then
        '1日指定時
        xSql = xSql & "   and 対象期間 = '" & Format(apstrDateFr, "yyyy年mm月dd日（aaa）") & "'"
    Else
        xSql = xSql & "   and 対象期間 = '" & Format(apstrDateFr, "yyyy年mm月dd日") & "～" & Format(apstrDateTo, "yyyy年mm月dd日") & "'"
    End If
'*********************************** add-end   Ver002 By 鈴木

    If cAdoExecSql(xSql, False) = False Then
        Call csPutLog("afUpdUriage", dbErrDescription, "Err_gap660")
        Exit Function
    End If
    
    For xIdx = 0 To 1 '(0;日 1;月 )
    
        If xIdx = 1 And apblnGekkeiFlg = False Then
            Exit For '月またがり時は月計の計算なし
        End If
        
        '★販売区分別、時間帯(17時まで／17時から)別のデータを集計
        '*********************************** mod-start Rev10.3.10 By大庭 (0でもUPDATEするよう修正 ※ﾃｰﾌﾞﾙの初期値をNULLにしたため）
        '販売区分：5 NET持帰りは、2 テイクアウトとして計上
        xSql = "select (case when M_販売形態.販売区分 = 5 then 2 else M_販売形態.販売区分 end) as 販売区分,WM_売上時.売上時区分,"
        xSql = xSql & "isnull(count(A_宅配売上伝票HF.企業CD),0),isnull(sum(合計金額),0) "
        xSql = xSql & "FROM "
        xSql = xSql & "(SELECT 0 as 売上時区分 union SELECT 1 as 売上時区分) WM_売上時 "
        xSql = xSql & "left join M_販売形態 WITH(NOLOCK)"
        xSql = xSql & "  on M_販売形態.企業CD=" & agKigyoTenpoTbl(COL_KIGYOCD, apintIdx) & " "
        xSql = xSql & "left join "
        xSql = xSql & "  (select * from  A_宅配売上伝票HF WITH(NOLOCK) "
        xSql = xSql & "   Where A_宅配売上伝票HF.企業CD=" & agKigyoTenpoTbl(COL_KIGYOCD, apintIdx)
        xSql = xSql & "     and A_宅配売上伝票HF.店舗CD=" & agKigyoTenpoTbl(COL_TENPOCD, apintIdx)
        xSql = xSql & "     and A_宅配売上伝票HF.取消ﾌﾗｸﾞ=0 "
        xSql = xSql & "     and 売上日 between "
        Select Case xIdx
            Case 0
                xSql = xSql & "'" & apstrDateFr & "' and '" & apstrDateTo & "' "
            Case 1
                xSql = xSql & "'" & apGatsudoStrDate & "' and '" & apstrDateTo & "' "
        End Select
        xSql = xSql & "  ) A_宅配売上伝票HF"
        xSql = xSql & "  on  A_宅配売上伝票HF.企業CD= M_販売形態.企業CD"
        xSql = xSql & "  and A_宅配売上伝票HF.販売区分 = M_販売形態.販売区分"
        xSql = xSql & "  and case when A_宅配売上伝票HF.売上時<17 then 0 else 1 end= WM_売上時.売上時区分 "
        xSql = xSql & "Group By "
        xSql = xSql & "  (case when M_販売形態.販売区分 = 5 then 2 else M_販売形態.販売区分 end),WM_売上時.売上時区分"
        '*********************************** mod-end Rev10.3.10 By大庭
                
        Select Case cDaoSel2Mem(xSql, xDataTbl)
        Case SQL_SUCCESS  'ﾃﾞｰﾀ有り
            
            If xIdx = 0 Then
                xstrKikan = "日計"
            Else
                xstrKikan = "月計"
            End If
            
            '★update
            xSql = "Update SVA_営業日報 set "
            For xIdx_S = 0 To UBound(xDataTbl, 2)
            
                If xIdx_S <> 0 Then
                    xSql = xSql & ", "
                End If
                
                'ﾃｰﾌﾞﾙ項目名
                xstrCol = ""
                If xDataTbl(COL_JIKANTAI, xIdx_S) = 0 Then
                        xstrCol = xstrCol & "売上17時まで_"
                    Else
                        xstrCol = xstrCol & "売上17時から_"
                End If
                
                Select Case xDataTbl(COL_HANBAIKBN, xIdx_S)
                    Case 1
                        xstrCol = xstrCol & "ﾃﾞﾘ"
                    Case 2
                        xstrCol = xstrCol & "TO"
                    Case 3
                        xstrCol = xstrCol & "社内"
                    Case 4
                        xstrCol = xstrCol & "NET"
                End Select
                
                xSql = xSql & xstrCol & xstrKikan & "_件数=" & xDataTbl(COL_CNT, xIdx_S) & ", "
                xSql = xSql & xstrCol & xstrKikan & "_金額=" & xDataTbl(COL_KIN, xIdx_S)
            Next
            xSql = xSql & " Where 作成日時='" & apstrSakuseiDate & "'"
            xSql = xSql & "   and SESSIONID='" & apintSessionID & "'"
            xSql = xSql & "   and 企業CD=" & agKigyoTenpoTbl(COL_KIGYOCD, apintIdx)
            xSql = xSql & "   and 店舗CD=" & agKigyoTenpoTbl(COL_TENPOCD, apintIdx)
            '*********************************** add-start Ver002 By 鈴木 日別データ出力に対応
            If apintKikanFlg = 0 Then
                '1日指定時
                xSql = xSql & "   and 対象期間 = '" & Format(apstrDateFr, "yyyy年mm月dd日（aaa）") & "'"
            Else
                xSql = xSql & "   and 対象期間 = '" & Format(apstrDateFr, "yyyy年mm月dd日") & "～" & Format(apstrDateTo, "yyyy年mm月dd日") & "'"
            End If
            '*********************************** add-end   Ver002 By 鈴木
            If cAdoExecSql(xSql, False) = False Then
                Call csPutLog("afUpdUriage", dbErrDescription, "Err_gap660")
                Exit Function
            End If
            
            '★合計値をUPDATE
            xSql = "Update SVA_営業日報 set "
            xSql = xSql & " 売上合計_ﾃﾞﾘ" & xstrKikan & "_件数="
            xSql = xSql & " 売上17時まで_ﾃﾞﾘ" & xstrKikan & "_件数+売上17時から_ﾃﾞﾘ" & xstrKikan & "_件数"
            xSql = xSql & ",売上合計_ﾃﾞﾘ" & xstrKikan & "_金額="
            xSql = xSql & " 売上17時まで_ﾃﾞﾘ" & xstrKikan & "_金額+売上17時から_ﾃﾞﾘ" & xstrKikan & "_金額"
            xSql = xSql & ",売上合計_TO" & xstrKikan & "_件数="
            xSql = xSql & " 売上17時まで_TO" & xstrKikan & "_件数+売上17時から_TO" & xstrKikan & "_件数"
            xSql = xSql & ",売上合計_TO" & xstrKikan & "_金額="
            xSql = xSql & " 売上17時まで_TO" & xstrKikan & "_金額+売上17時から_TO" & xstrKikan & "_金額"
            xSql = xSql & ",売上合計_社内" & xstrKikan & "_件数="
            xSql = xSql & " 売上17時まで_社内" & xstrKikan & "_件数+売上17時から_社内" & xstrKikan & "_件数"
            xSql = xSql & ",売上合計_社内" & xstrKikan & "_金額="
            xSql = xSql & " 売上17時まで_社内" & xstrKikan & "_金額+売上17時から_社内" & xstrKikan & "_金額"
            xSql = xSql & ",売上合計_NET" & xstrKikan & "_件数="
            xSql = xSql & " 売上17時まで_NET" & xstrKikan & "_件数+売上17時から_NET" & xstrKikan & "_件数"
            xSql = xSql & ",売上合計_NET" & xstrKikan & "_金額="
            xSql = xSql & " 売上17時まで_NET" & xstrKikan & "_金額+売上17時から_NET" & xstrKikan & "_金額"
            
            '*********************************** add-start Rev10.3.10 By大庭
            xSql = xSql & ",売上17時まで_計" & xstrKikan & "_件数="
            xSql = xSql & " 売上17時まで_ﾃﾞﾘ" & xstrKikan & "_件数+"
            xSql = xSql & " 売上17時まで_TO" & xstrKikan & "_件数+"
            xSql = xSql & " 売上17時まで_社内" & xstrKikan & "_件数+"
            xSql = xSql & " 売上17時まで_NET" & xstrKikan & "_件数"
            
            xSql = xSql & ",売上17時まで_計" & xstrKikan & "_金額="
            xSql = xSql & " 売上17時まで_ﾃﾞﾘ" & xstrKikan & "_金額+"
            xSql = xSql & " 売上17時まで_TO" & xstrKikan & "_金額+"
            xSql = xSql & " 売上17時まで_社内" & xstrKikan & "_金額+"
            xSql = xSql & " 売上17時まで_NET" & xstrKikan & "_金額"
            
            xSql = xSql & ",売上17時から_計" & xstrKikan & "_件数="
            xSql = xSql & " 売上17時から_ﾃﾞﾘ" & xstrKikan & "_件数+"
            xSql = xSql & " 売上17時から_TO" & xstrKikan & "_件数+"
            xSql = xSql & " 売上17時から_社内" & xstrKikan & "_件数+"
            xSql = xSql & " 売上17時から_NET" & xstrKikan & "_件数"
            
            xSql = xSql & ",売上17時から_計" & xstrKikan & "_金額="
            xSql = xSql & " 売上17時から_ﾃﾞﾘ" & xstrKikan & "_金額+"
            xSql = xSql & " 売上17時から_TO" & xstrKikan & "_金額+"
            xSql = xSql & " 売上17時から_社内" & xstrKikan & "_金額+"
            xSql = xSql & " 売上17時から_NET" & xstrKikan & "_金額"
            
            xSql = xSql & ",売上合計_計" & xstrKikan & "_件数="
            xSql = xSql & " 売上17時まで_ﾃﾞﾘ" & xstrKikan & "_件数+売上17時から_ﾃﾞﾘ" & xstrKikan & "_件数+"
            xSql = xSql & " 売上17時まで_TO" & xstrKikan & "_件数+売上17時から_TO" & xstrKikan & "_件数+"
            xSql = xSql & " 売上17時まで_社内" & xstrKikan & "_件数+売上17時から_社内" & xstrKikan & "_件数+"
            xSql = xSql & " 売上17時まで_NET" & xstrKikan & "_件数+売上17時から_NET" & xstrKikan & "_件数"
            
            xSql = xSql & ",売上合計_計" & xstrKikan & "_金額="
            xSql = xSql & " 売上17時まで_ﾃﾞﾘ" & xstrKikan & "_金額+売上17時から_ﾃﾞﾘ" & xstrKikan & "_金額+"
            xSql = xSql & " 売上17時まで_TO" & xstrKikan & "_金額+売上17時から_TO" & xstrKikan & "_金額+"
            xSql = xSql & " 売上17時まで_社内" & xstrKikan & "_金額+売上17時から_社内" & xstrKikan & "_金額+"
            xSql = xSql & " 売上17時まで_NET" & xstrKikan & "_金額+売上17時から_NET" & xstrKikan & "_金額"
            
            xSql = xSql & ",平均単価_" & xstrKikan & "="
            xSql = xSql & " case when (売上17時まで_ﾃﾞﾘ" & xstrKikan & "_件数+売上17時から_ﾃﾞﾘ" & xstrKikan & "_件数+"
            xSql = xSql & " 売上17時まで_TO" & xstrKikan & "_件数+売上17時から_TO" & xstrKikan & "_件数+"
            xSql = xSql & " 売上17時まで_社内" & xstrKikan & "_件数+売上17時から_社内" & xstrKikan & "_件数+"
            xSql = xSql & " 売上17時まで_NET" & xstrKikan & "_件数+売上17時から_NET" & xstrKikan & "_件数)=0 then 0 else "
            xSql = xSql & " round ("
            xSql = xSql & "(売上17時まで_ﾃﾞﾘ" & xstrKikan & "_金額+売上17時から_ﾃﾞﾘ" & xstrKikan & "_金額+"
            xSql = xSql & " 売上17時まで_TO" & xstrKikan & "_金額+売上17時から_TO" & xstrKikan & "_金額+"
            xSql = xSql & " 売上17時まで_社内" & xstrKikan & "_金額+売上17時から_社内" & xstrKikan & "_金額+"
            xSql = xSql & " 売上17時まで_NET" & xstrKikan & "_金額+売上17時から_NET" & xstrKikan & "_金額)/"
            xSql = xSql & "(売上17時まで_ﾃﾞﾘ" & xstrKikan & "_件数+売上17時から_ﾃﾞﾘ" & xstrKikan & "_件数+"
            xSql = xSql & " 売上17時まで_TO" & xstrKikan & "_件数+売上17時から_TO" & xstrKikan & "_件数+"
            xSql = xSql & " 売上17時まで_社内" & xstrKikan & "_件数+売上17時から_社内" & xstrKikan & "_件数+"
            xSql = xSql & " 売上17時まで_NET" & xstrKikan & "_件数+売上17時から_NET" & xstrKikan & "_件数),0) end "
            
            
            '*********************************** add-end Rev10.3.10 By大庭
            
            xSql = xSql & " Where 作成日時='" & apstrSakuseiDate & "'"
            xSql = xSql & "   and SESSIONID='" & apintSessionID & "'"
            xSql = xSql & "   and 企業CD=" & agKigyoTenpoTbl(COL_KIGYOCD, apintIdx)
            xSql = xSql & "   and 店舗CD=" & agKigyoTenpoTbl(COL_TENPOCD, apintIdx)
            '*********************************** add-start Ver002 By 鈴木 日別データ出力に対応
            If apintKikanFlg = 0 Then
                '1日指定時
                xSql = xSql & "   and 対象期間 = '" & Format(apstrDateFr, "yyyy年mm月dd日（aaa）") & "'"
            Else
                xSql = xSql & "   and 対象期間 = '" & Format(apstrDateFr, "yyyy年mm月dd日") & "～" & Format(apstrDateTo, "yyyy年mm月dd日") & "'"
            End If
            '*********************************** add-end   Ver002 By 鈴木
            If cAdoExecSql(xSql, False) = False Then
                Call csPutLog("afUpdUriage", dbErrDescription, "Err_gap660")
                Exit Function
            End If
            
        Case SQL_NG    'ｴﾗｰ
            Call csPutLog("afUpdUriage", dbErrDescription, "Err_gap660")
            Exit Function
            
        End Select
        
    Next

    afUpdUriage = True
    Exit Function
    
Err_Proc:
    If dbErrDescription = "" Then
        dbErrDescription = Err.Description
    End If
    Call csPutLog("afUpdUriage", dbErrDescription, "Err_gap660")
End Function


Function afUpdJinkenhi()
'************************************************************************
'* 関数名　 : Function afUpdJinkenhi()
'* 機能概要 : 人件費関係のﾃﾞｰﾀをupdate
'* 引数　　 : 無し
'* 戻り値　 : True:成功, False:失敗
'* 備考　　 :
'* 更新履歴 : 2007/12/13 Ver 7.12.13 新規作成　 by 大庭
'*          : 2009/06/05 Ver 002   日別データ出力に対応 By 鈴木
'*          : 2010/03/10 Rev 10.3.10 帳票SVF化対応 By 大庭
'************************************************************************
    Dim xSql As String
    Dim xIdx As Integer
    
On Error GoTo Err_Proc:
    
    afUpdJinkenhi = False

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afUpdJinkenhi", "人件費データ集計", "gap660", CInt(agLogFlg))

    For xIdx = 0 To 3 '(0;日/当 1;日/前 2;月/当 3;月/前)
    
        If xIdx = 2 And apblnGekkeiFlg = False Then
            Exit For '月またがり時は月計の計算なし
        End If
        
        xSql = "Update SVA_営業日報 set "
        Select Case xIdx
            Case 0
                xSql = xSql & "人件費_日計本日="
            Case 1
                xSql = xSql & "人件費_日計前年当日="
            Case 2
                xSql = xSql & "人件費_月計当月="
            Case 3
                xSql = xSql & "人件費_月計前年当月="
        End Select
        'B_日別実働時間F 集計
        xSql = xSql & "(select isnull(sum(人件費),0) "
        xSql = xSql & "From B_日別実働時間F WITH(NOLOCK) "
        xSql = xSql & "Where 企業CD=" & agKigyoTenpoTbl(COL_KIGYOCD, apintIdx)
        xSql = xSql & "  and 店舗CD=" & agKigyoTenpoTbl(COL_TENPOCD, apintIdx)
        xSql = xSql & "  and 年月日 between "
        Select Case xIdx
            Case 0
                xSql = xSql & "'" & apstrDateFr & "' and '" & apstrDateTo & "') "
            Case 1
                xSql = xSql & "'" & apstrDateFr_L & "' and '" & apstrDateTo_L & "') "
            Case 2
                xSql = xSql & "'" & apGatsudoStrDate & "' and '" & apstrDateTo & "') "
            Case 3
                xSql = xSql & "'" & apGatsudoStrDate_L & "' and '" & apstrDateTo_L & "') "
        End Select
        
        xSql = xSql & "Where 作成日時='" & apstrSakuseiDate & "'"
        xSql = xSql & "  and SESSIONID='" & apintSessionID & "'"
        xSql = xSql & "  and 企業CD=" & agKigyoTenpoTbl(COL_KIGYOCD, apintIdx)
        xSql = xSql & "  and 店舗CD=" & agKigyoTenpoTbl(COL_TENPOCD, apintIdx)
        '*********************************** add-start Ver002 By 鈴木 日別データ出力に対応
        If apintKikanFlg = 0 Then
            '1日指定時
            xSql = xSql & "   and 対象期間 = '" & Format(apstrDateFr, "yyyy年mm月dd日（aaa）") & "'"
        Else
            xSql = xSql & "   and 対象期間 = '" & Format(apstrDateFr, "yyyy年mm月dd日") & "～" & Format(apstrDateTo, "yyyy年mm月dd日") & "'"
        End If
        '*********************************** add-end   Ver002 By 鈴木
        If cAdoExecSql(xSql, False) = False Then
            Call csPutLog("afUpdJinkenhi", dbErrDescription, "Err_gap660")
            Exit Function
        End If
        
    Next
    
    '★前年比をupdate
    xSql = "Update SVA_営業日報 set "
    xSql = xSql & "人件費_日計前年比="
    xSql = xSql & "case when 人件費_日計前年当日=0"
    xSql = xSql & "  then 0 else round(人件費_日計本日/人件費_日計前年当日*1000,0)/10 end "
    
    If apblnGekkeiFlg = True Then
        xSql = xSql & ",人件費_月計前年比="
        xSql = xSql & " case when 人件費_月計前年当月=0"
        xSql = xSql & "   then 0 else round(人件費_月計当月/人件費_月計前年当月*1000,0)/10 end "
    End If
    
    xSql = xSql & "Where 作成日時='" & apstrSakuseiDate & "'"
    xSql = xSql & "  and SESSIONID='" & apintSessionID & "'"
    xSql = xSql & "  and 企業CD=" & agKigyoTenpoTbl(COL_KIGYOCD, apintIdx)
    xSql = xSql & "  and 店舗CD=" & agKigyoTenpoTbl(COL_TENPOCD, apintIdx)
    '*********************************** add-start Ver002 By 鈴木 日別データ出力に対応
    If apintKikanFlg = 0 Then
        '1日指定時
        xSql = xSql & "   and 対象期間 = '" & Format(apstrDateFr, "yyyy年mm月dd日（aaa）") & "'"
    Else
        xSql = xSql & "   and 対象期間 = '" & Format(apstrDateFr, "yyyy年mm月dd日") & "～" & Format(apstrDateTo, "yyyy年mm月dd日") & "'"
    End If
    '*********************************** add-end   Ver002 By 鈴木
    If cAdoExecSql(xSql, False) = False Then
        Call csPutLog("afUpdJinkenhi", dbErrDescription, "Err_gap660")
        Exit Function
    End If
 
    afUpdJinkenhi = True
    Exit Function
    
Err_Proc:
    If dbErrDescription = "" Then
        dbErrDescription = Err.Description
    End If
    Call csPutLog("afUpdJinkenhi", dbErrDescription, "Err_gap660")
End Function


Function afUpdJinkenhiDetail()
'************************************************************************
'* 関数名　 : Function afUpdJinkenhiDetail()
'* 機能概要 : 人件費の社員区分別、時間帯別のデータをUpdate
'* 引数　　 : 無し
'* 戻り値　 : True:成功, False:失敗
'* 備考　　 :
'* 更新履歴 : 2007/12/13 Ver 7.12.13 新規作成　 by 大庭
'*          : 2009/06/05 Ver 002   日別データ出力に対応 By 鈴木
'*          : 2010/03/10 Rev 10.3.10 帳票SVF化対応 By 大庭
'*          : Rev 18.6.19 No.18_024 宅配システム営業日報人件費率計算式変更(s-854) 検索条件に人件費率計算追加 by tamura
'************************************************************************
    Dim xSql As String
    Dim xIdx As Integer
    Dim xIdx_S As Integer
    Dim xDataTbl() As String
    Dim xstrKikan As String
    
On Error GoTo Err_Proc:
    
    afUpdJinkenhiDetail = False
    
    For xIdx = 0 To 1 '(0;日 1;月 )
    
        If xIdx = 1 And apblnGekkeiFlg = False Then
            Exit For '月またがり時は月計の計算なし
        End If


        '*********************************** mod-start Rev10.3.10 By大庭 (0でもUPDATEするよう修正 ※ﾃｰﾌﾞﾙの初期値をNULLにしたため）
        xSql = "select WM_売上時.売上時区分,"
        xSql = xSql & "isnull(sum(社員人件費),0),"
        xSql = xSql & "isnull(sum(PA人件費),0) "
        xSql = xSql & "FROM "
        xSql = xSql & "(SELECT 0 as 売上時区分 union SELECT 1 as 売上時区分) WM_売上時 "
        xSql = xSql & "left join ("
        xSql = xSql & "   select * from B_日別時間別人件費 WITH(NOLOCK) "
        xSql = xSql & "   Where 企業CD=" & agKigyoTenpoTbl(COL_KIGYOCD, apintIdx)
        xSql = xSql & "     and 店舗CD=" & agKigyoTenpoTbl(COL_TENPOCD, apintIdx)
        xSql = xSql & "     and 売上日 between "
        Select Case xIdx
            Case 0
                xSql = xSql & "'" & apstrDateFr & "' and '" & apstrDateTo & "' "
            Case 1
                xSql = xSql & "'" & apGatsudoStrDate & "' and '" & apstrDateTo & "' "
        End Select
        xSql = xSql & ") B_日別時間別人件費 "
        xSql = xSql & "  on WM_売上時.売上時区分= case when B_日別時間別人件費.時間<17 then 0 else 1 end "
        xSql = xSql & "group by WM_売上時.売上時区分 "
        '*********************************** mod-end Rev10.3.10 By大庭
        
        Select Case cDaoSel2Mem(xSql, xDataTbl)
            Case SQL_SUCCESS  'ﾃﾞｰﾀ有り
            
            For xIdx_S = 0 To UBound(xDataTbl, 2)
                xSql = "Update SVA_営業日報 set "
                
                If xIdx = 0 Then '当日
                    If xDataTbl(0, xIdx_S) = 0 Then
                        xSql = xSql & " 人件費17時まで_社員_日計=" & xDataTbl(1, xIdx_S) & ","
                        xSql = xSql & " 人件費17時まで_ﾊﾞｲﾄ_日計=" & xDataTbl(2, xIdx_S) & ","
                    Else
                        xSql = xSql & " 人件費17時から_社員_日計=" & xDataTbl(1, xIdx_S) & ","
                        xSql = xSql & " 人件費17時から_ﾊﾞｲﾄ_日計=" & xDataTbl(2, xIdx_S) & ","
                    End If
                    xSql = xSql & " 人件費率_日計="
                    If agJinkenhiritsuKeisan = CON_JINKENHIRITSUKEISAN_ZEINUKI Then
                        xSql = xSql & "   case when 売上_日計実績税抜=0 then 0 "
                        xSql = xSql & "   else round(人件費_日計本日/売上_日計実績税抜 * 10000,0)/100 end "
                    Else
                        xSql = xSql & "   case when 売上_日計実績=0 then 0 "
                        xSql = xSql & "   else round(人件費_日計本日/売上_日計実績 * 10000,0)/100 end "
                    End If
                Else             '当月
                    If xDataTbl(0, xIdx_S) = 0 Then
                        xSql = xSql & " 人件費17時まで_社員_月計=" & xDataTbl(1, xIdx_S) & ","
                        xSql = xSql & " 人件費17時まで_ﾊﾞｲﾄ_月計=" & xDataTbl(2, xIdx_S) & ","
                    Else
                        xSql = xSql & " 人件費17時から_社員_月計=" & xDataTbl(1, xIdx_S) & ","
                        xSql = xSql & " 人件費17時から_ﾊﾞｲﾄ_月計=" & xDataTbl(2, xIdx_S) & ","
                    End If
                    xSql = xSql & " 人件費率_月計="
                    If agJinkenhiritsuKeisan = CON_JINKENHIRITSUKEISAN_ZEINUKI Then
                        xSql = xSql & "   case when 売上_月計実績税抜=0 then 0 "
                        xSql = xSql & "   else round(人件費_月計当月/売上_月計実績税抜  * 10000,0)/100 end "
                    Else
                        xSql = xSql & "   case when 売上_月計実績=0 then 0 "
                        xSql = xSql & "   else round(人件費_月計当月/売上_月計実績  * 10000,0)/100 end "
                    End If
                End If

                xSql = xSql & "Where 作成日時='" & apstrSakuseiDate & "'"
                xSql = xSql & "  and SESSIONID='" & apintSessionID & "'"
                xSql = xSql & "  and 企業CD=" & agKigyoTenpoTbl(COL_KIGYOCD, apintIdx)
                xSql = xSql & "  and 店舗CD=" & agKigyoTenpoTbl(COL_TENPOCD, apintIdx)
                '*********************************** add-start Ver002 By 鈴木 日別データ出力に対応
                If apintKikanFlg = 0 Then
                    '1日指定時
                    xSql = xSql & "   and 対象期間 = '" & Format(apstrDateFr, "yyyy年mm月dd日（aaa）") & "'"
                Else
                    xSql = xSql & "   and 対象期間 = '" & Format(apstrDateFr, "yyyy年mm月dd日") & "～" & Format(apstrDateTo, "yyyy年mm月dd日") & "'"
                End If
                '*********************************** add-end   Ver002 By 鈴木
                If cAdoExecSql(xSql, False) = False Then
                   Call csPutLog("afUpdJinkenhiDetail", dbErrDescription, "Err_gap660")
                   Exit Function
                End If
            
            Next
      
            Case SQL_NG       'ｴﾗｰ
                Call csPutLog("afUpdJinkenhiDetail", dbErrDescription, "Err_gap660")
                Exit Function
            
        End Select
    Next

    afUpdJinkenhiDetail = True
    Exit Function
    
Err_Proc:
    If dbErrDescription = "" Then
        dbErrDescription = Err.Description
    End If
    Call csPutLog("afUpdJinkenhiDetail", dbErrDescription, "Err_gap660")
End Function

Function afUpdNinjiSeisanSei()
'************************************************************************
'* 関数名　 : Function afUpdNinjiSeisanSei()
'* 機能概要 : 人件費人時生産性をupdate
'* 引数　　 : 無し
'* 戻り値　 : True:成功, False:失敗
'* 備考　　 :
'* 更新履歴 : 2007/12/13 Ver 7.12.13 新規作成　 by 大庭
'*       　 : 2008/06/27 Ver 8.6.27  人時生産性の算出方法修正 By 大庭
'*          : 2009/06/05 Ver 002     日別データ出力に対応 By 鈴木
'************************************************************************
    Dim xSql As String
    Dim xIdx As Integer
    Dim xJiturouH As Currency
    Dim xPostH As Currency
    Dim xJunuri As Currency
    Dim xDataTbl() As String
    
    Dim xJiturouHRound As Currency
    Dim xPostNukiHRound As Currency
    
On Error GoTo Err_Proc:
    
    afUpdNinjiSeisanSei = False

    For xIdx = 0 To 1 '(0;日 1;月 )
    
        If xIdx = 1 And apblnGekkeiFlg = False Then
            Exit For '月またがり時は月計の計算なし
        End If
    
        '実労働時間取得
        xSql = "select isnull(sum(実労働時間),0) from B_日別実働時間F WITH(NOLOCK) "
        xSql = xSql & "Where 企業CD=" & agKigyoTenpoTbl(COL_KIGYOCD, apintIdx)
        xSql = xSql & "  and 店舗CD=" & agKigyoTenpoTbl(COL_TENPOCD, apintIdx)
        xSql = xSql & "  and 年月日 between "
        Select Case xIdx
            Case 0
                xSql = xSql & "'" & apstrDateFr & "' and '" & apstrDateTo & "' "
            Case 1
                xSql = xSql & "'" & apGatsudoStrDate & "' and '" & apstrDateTo & "' "
        End Select
        
        If cDaoSel2Mem(xSql, xDataTbl) = SQL_NG Then
            Call csPutLog("afUpdNinjiSeisanSei", dbErrDescription, "Err_gap660")
            Exit Function
        End If
        
        xJiturouH = CCur(xDataTbl(0, 0))
        
        'post時間取得
        xSql = "select isnull(sum(総時間),0) from Q_日別POST状況F WITH(NOLOCK) "
        xSql = xSql & "Where 企業CD=" & agKigyoTenpoTbl(COL_KIGYOCD, apintIdx)
        xSql = xSql & "  and 店舗CD=" & agKigyoTenpoTbl(COL_TENPOCD, apintIdx)
        xSql = xSql & "  and 年月日 between "
        Select Case xIdx
            Case 0
                xSql = xSql & "'" & apstrDateFr & "' and '" & apstrDateTo & "' "
            Case 1
                xSql = xSql & "'" & apGatsudoStrDate & "' and '" & apstrDateTo & "' "
        End Select
        
        If cDaoSel2Mem(xSql, xDataTbl) = SQL_NG Then
            Call csPutLog("afUpdNinjiSeisanSei", dbErrDescription, "Err_gap660")
            Exit Function
        End If
        
        xPostH = xDataTbl(0, 0) / 60
        
         '純売上取得
        xSql = "select isnull(sum(純売上),0) from A_日別売上F WITH(NOLOCK) "
        xSql = xSql & "Where 企業CD=" & agKigyoTenpoTbl(COL_KIGYOCD, apintIdx)
        xSql = xSql & "  and 店舗CD=" & agKigyoTenpoTbl(COL_TENPOCD, apintIdx)
        xSql = xSql & "  and 売上日 between "
        Select Case xIdx
            Case 0
                xSql = xSql & "'" & apstrDateFr & "' and '" & apstrDateTo & "' "
            Case 1
                xSql = xSql & "'" & apGatsudoStrDate & "' and '" & apstrDateTo & "' "
        End Select
        
        If cDaoSel2Mem(xSql, xDataTbl) = SQL_NG Then
            Call csPutLog("afUpdNinjiSeisanSei", dbErrDescription, "Err_gap660")
            Exit Function
        End If
        
        xJunuri = xDataTbl(0, 0)
        
        '店舗別日次予実表と数値を合わせるため先に四捨五入
        xJiturouHRound = Round2(xJiturouH, 1)
        xPostNukiHRound = Round2((xJiturouH - xPostH), 1)
        
        'update
        If xIdx = 0 Then   '日計
        
            xSql = "update SVA_営業日報 set "
            If xJiturouHRound = 0 Then
                xSql = xSql & "人時生産性_日計=0"
            Else
                xSql = xSql & "人時生産性_日計=" & Round2(xJunuri / xJiturouHRound, 0)
            End If
            If xPostNukiHRound = 0 Then
                xSql = xSql & ",人時生産性_POST除く_日計=0"
            Else
                xSql = xSql & ",人時生産性_POST除く_日計=" & Round2(xJunuri / xPostNukiHRound, 0)
            End If
       
        Else
            xSql = "update SVA_営業日報 set "
            If xJiturouHRound = 0 Then
                xSql = xSql & "人時生産性_月計=0"
            Else
                xSql = xSql & "人時生産性_月計=" & Round2(xJunuri / xJiturouHRound, 0)
            End If
            If xPostNukiHRound = 0 Then
                xSql = xSql & ",人時生産性_POST除く_月計=0"
            Else
                xSql = xSql & ",人時生産性_POST除く_月計= " & Round2(xJunuri / xPostNukiHRound, 0)
            End If
        End If
            
        xSql = xSql & " Where 作成日時='" & apstrSakuseiDate & "'"
        xSql = xSql & "   and SESSIONID='" & apintSessionID & "'"
        xSql = xSql & "   and 企業CD=" & agKigyoTenpoTbl(COL_KIGYOCD, apintIdx)
        xSql = xSql & "   and 店舗CD=" & agKigyoTenpoTbl(COL_TENPOCD, apintIdx)
        '*********************************** add-start Ver002 By 鈴木 日別データ出力に対応
        If apintKikanFlg = 0 Then
            '1日指定時
            xSql = xSql & "   and 対象期間 = '" & Format(apstrDateFr, "yyyy年mm月dd日（aaa）") & "'"
        Else
            xSql = xSql & "   and 対象期間 = '" & Format(apstrDateFr, "yyyy年mm月dd日") & "～" & Format(apstrDateTo, "yyyy年mm月dd日") & "'"
        End If
        '*********************************** add-end   Ver002 By 鈴木
        If cAdoExecSql(xSql, False) = False Then
           Call csPutLog("afUpdNinjiSeisanSei", dbErrDescription, "Err_gap660")
           Exit Function
        End If

    Next
    
    afUpdNinjiSeisanSei = True
    Exit Function
    
Err_Proc:
    If dbErrDescription = "" Then
        dbErrDescription = Err.Description
    End If
    Call csPutLog("afUpdNinjiSeisanSei", dbErrDescription, "Err_gap660")
End Function


Function afUpdShiire()
'************************************************************************
'* 関数名　 : Function afUpdShiire()
'* 機能概要 : 仕入関係のﾃﾞｰﾀをupdate
'* 引数　　 : 無し
'* 戻り値　 : True:成功, False:失敗
'* 備考　　 :
'* 更新履歴 : 2007/12/13 Ver 7.12.13 新規作成　 by 大庭
'*          : 2009/06/05 Ver 002     日別データ出力に対応 By 鈴木
'************************************************************************
    Dim xSql As String
    Dim xIdx As Integer
    
On Error GoTo Err_Proc:
    
    afUpdShiire = False

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afUpdShiire", "仕入データ集計", "gap660", CInt(agLogFlg))

    For xIdx = 0 To 3 '(0;日/当 1;日/前 2;月/当 3;月/前)
    
        If xIdx = 2 And apblnGekkeiFlg = False Then
            Exit For '月またがり時は月計の計算なし
        End If
        
        xSql = "Update SVA_営業日報 set "
        Select Case xIdx
            Case 0
                xSql = xSql & "仕入合計_日計本日="
            Case 1
                xSql = xSql & "仕入合計_日計前年当日="
            Case 2
                xSql = xSql & "仕入合計_月計当月="
            Case 3
                xSql = xSql & "仕入合計_月計前年当月="
        End Select
        xSql = xSql & "(select sum(WT.金額) from "
        '仕入伝票集計
        xSql = xSql & " (select isnull(sum(case when 伝票区分<>1 "  '伝票区分=1(返品)はﾏｲﾅｽで集計
        If apintSiireKinType = 0 Then
            xSql = xSql & " then (伝票合計金額+伝票外税消費税金額) else -(伝票合計金額+伝票外税消費税金額) end),0) as 金額"
        Else
            xSql = xSql & " then (店舗伝票合計金額+店舗伝票外税消費税金額) else -(店舗伝票合計金額+店舗伝票外税消費税金額) end),0) as 金額"
        End If
        xSql = xSql & "  From S_仕入伝票HF WITH(NOLOCK)"
        xSql = xSql & "  left join M_科目 WITH(NOLOCK)"
        xSql = xSql & "    on  S_仕入伝票HF.企業CD=M_科目.企業CD"
        xSql = xSql & "    and S_仕入伝票HF.科目CD=M_科目.科目CD"
        xSql = xSql & "  Where S_仕入伝票HF.企業CD=" & agKigyoTenpoTbl(COL_KIGYOCD, apintIdx)
        xSql = xSql & "    and S_仕入伝票HF.店舗CD=" & agKigyoTenpoTbl(COL_TENPOCD, apintIdx)
        xSql = xSql & "    and 仕入日 between "
        Select Case xIdx
            Case 0
                xSql = xSql & "'" & apstrDateFr & "' and '" & apstrDateTo & "'"
            Case 1
                xSql = xSql & "'" & apstrDateFr_L & "' and '" & apstrDateTo_L & "'"
            Case 2
                xSql = xSql & "'" & apGatsudoStrDate & "' and '" & apstrDateTo & "'"
            Case 3
                xSql = xSql & "'" & apGatsudoStrDate_L & "' and '" & apstrDateTo_L & "'"
        End Select
        
        xSql = xSql & "    and M_科目.経費区分<>1 "    '経費区分=1(経費科目)以外
        
        '振替分を調整（振替先→＋/振替元→－）
        xSql = xSql & " union all "
        xSql = xSql & " select isnull(sum(case when 振替先店舗CD=" & agKigyoTenpoTbl(COL_TENPOCD, apintIdx)
        xSql = xSql & "                        then 振替金額 else -振替金額 end),0) as 金額"
        xSql = xSql & "  From G_振替F WITH(NOLOCK)"
        xSql = xSql & "  left join M_科目 WITH(NOLOCK)"
        xSql = xSql & "    on  G_振替F.企業CD=M_科目.企業CD"
        xSql = xSql & "    and G_振替F.科目CD=M_科目.科目CD"
        xSql = xSql & "  Where G_振替F.企業CD=" & agKigyoTenpoTbl(COL_KIGYOCD, apintIdx)
        xSql = xSql & "    and (G_振替F.振替元店舗CD=" & agKigyoTenpoTbl(COL_TENPOCD, apintIdx) & " or"
        xSql = xSql & "         G_振替F.振替先店舗CD=" & agKigyoTenpoTbl(COL_TENPOCD, apintIdx) & ")"
        xSql = xSql & "    and 振替日 between "
        Select Case xIdx
            Case 0
                xSql = xSql & "'" & apstrDateFr & "' and '" & apstrDateTo & "'"
            Case 1
                xSql = xSql & "'" & apstrDateFr_L & "' and '" & apstrDateTo_L & "'"
            Case 2
                xSql = xSql & "'" & apGatsudoStrDate & "' and '" & apstrDateTo & "'"
            Case 3
                xSql = xSql & "'" & apGatsudoStrDate_L & "' and '" & apstrDateTo_L & "'"
        End Select
        xSql = xSql & "    and M_科目.経費区分<>1) as WT) "    '経費区分=1(経費科目)以外
        
        xSql = xSql & "Where 作成日時='" & apstrSakuseiDate & "'"
        xSql = xSql & "  and SESSIONID='" & apintSessionID & "'"
        xSql = xSql & "  and 企業CD=" & agKigyoTenpoTbl(COL_KIGYOCD, apintIdx)
        xSql = xSql & "  and 店舗CD=" & agKigyoTenpoTbl(COL_TENPOCD, apintIdx)
        '*********************************** add-start Ver002 By 鈴木 日別データ出力に対応
        If apintKikanFlg = 0 Then
            '1日指定時
            xSql = xSql & "   and 対象期間 = '" & Format(apstrDateFr, "yyyy年mm月dd日（aaa）") & "'"
        Else
            xSql = xSql & "   and 対象期間 = '" & Format(apstrDateFr, "yyyy年mm月dd日") & "～" & Format(apstrDateTo, "yyyy年mm月dd日") & "'"
        End If
        '*********************************** add-end   Ver002 By 鈴木
        If cAdoExecSql(xSql, False) = False Then
            Call csPutLog("afUpdShiire", dbErrDescription, "Err_gap660")
            Exit Function
        End If
        
    Next
    
    '★前年比をupdate
    xSql = "Update SVA_営業日報 set "
    xSql = xSql & "仕入合計_日計前年比="
    xSql = xSql & "case when 仕入合計_日計前年当日=0"
    xSql = xSql & "  then 0 else round(仕入合計_日計本日/仕入合計_日計前年当日*1000,0)/10 end "
    
    If apblnGekkeiFlg = True Then
        xSql = xSql & ",仕入合計_月計前年比="
        xSql = xSql & " case when 仕入合計_月計前年当月=0"
        xSql = xSql & "   then 0 else round(仕入合計_月計当月/仕入合計_月計前年当月*1000,0)/10 end "
    End If
    
    xSql = xSql & "Where 作成日時='" & apstrSakuseiDate & "'"
    xSql = xSql & "  and SESSIONID='" & apintSessionID & "'"
    xSql = xSql & "  and 企業CD=" & agKigyoTenpoTbl(COL_KIGYOCD, apintIdx)
    xSql = xSql & "  and 店舗CD=" & agKigyoTenpoTbl(COL_TENPOCD, apintIdx)
    '*********************************** add-start Ver002 By 鈴木 日別データ出力に対応
    If apintKikanFlg = 0 Then
        '1日指定時
        xSql = xSql & "   and 対象期間 = '" & Format(apstrDateFr, "yyyy年mm月dd日（aaa）") & "'"
    Else
        xSql = xSql & "   and 対象期間 = '" & Format(apstrDateFr, "yyyy年mm月dd日") & "～" & Format(apstrDateTo, "yyyy年mm月dd日") & "'"
    End If
    '*********************************** add-end   Ver002 By 鈴木
    If cAdoExecSql(xSql, False) = False Then
        Call csPutLog("afUpdShiire", dbErrDescription, "Err_gap660")
        Exit Function
    End If
        
    afUpdShiire = True
    Exit Function
    
Err_Proc:
    If dbErrDescription = "" Then
        dbErrDescription = Err.Description
    End If
    Call csPutLog("afUpdShiire", dbErrDescription, "Err_gap660")
End Function

Function afUpdShiireRanking()
'************************************************************************
'* 関数名　 : Function afUpdShiireRanking()
'* 機能概要 : 仕入ランキング集計
'* 引数　　 : 無し
'* 戻り値　 : True:成功, False:失敗
'* 備考　　 :
'* 更新履歴 : 2007/12/13 Ver 7.12.13 新規作成　 by 大庭
'*      　  : 2008/05/12 Ver 8.05.12 合計がマイナスの場合のバグ修正　 by 大庭
'*          : 2009/06/05 Ver 002     日別データ出力に対応 By 鈴木
'*          : Rev 18.5.25 DBサーバー移行 レスポンス改善  by 末永
'************************************************************************
    Dim xSql As String
    Dim xIdx As Integer
    Dim xIdx_S As Integer
    Dim xDataTbl() As String
    Dim xStr As String
    Dim xGokei As Long
    
On Error GoTo Err_Proc:
    
    afUpdShiireRanking = False

    For xIdx = 0 To 1 '(0;日 1;月 )
    
        If xIdx = 1 And apblnGekkeiFlg = False Then
            Exit For '月またがり時は月計の計算なし
        End If

        '上位３ﾚｺｰﾄﾞを抽出
        xSql = "select top 3 WT.仕入先略称, sum(WT.金額) as 金額 from "
        
        '仕入伝票集計
        xSql = xSql & "  (select M_企業仕入先.仕入先略称,"
        xSql = xSql & "   isnull(sum(case when 伝票区分<>1 " '伝票区分=1(返品)はﾏｲﾅｽで集計
        If apintSiireKinType = 0 Then
            xSql = xSql & " then (伝票合計金額+伝票外税消費税金額) else -(伝票合計金額+伝票外税消費税金額) end),0) as 金額"
        Else
            xSql = xSql & " then (店舗伝票合計金額+店舗伝票外税消費税金額) else -(店舗伝票合計金額+店舗伝票外税消費税金額) end),0) as 金額"
        End If
        xSql = xSql & "  From S_仕入伝票HF WITH(NOLOCK)"
        xSql = xSql & "  left loop join M_科目 WITH(NOLOCK)"
        xSql = xSql & "    on  S_仕入伝票HF.企業CD=M_科目.企業CD"
        xSql = xSql & "    and S_仕入伝票HF.科目CD=M_科目.科目CD"
        xSql = xSql & "  left join M_企業仕入先 WITH(NOLOCK)"
        xSql = xSql & "    on S_仕入伝票HF.企業CD=M_企業仕入先.企業CD"
        xSql = xSql & "    and S_仕入伝票HF.仕入先CD=M_企業仕入先.仕入先CD"
        xSql = xSql & "  Where S_仕入伝票HF.企業CD=" & agKigyoTenpoTbl(COL_KIGYOCD, apintIdx)
        xSql = xSql & "    and S_仕入伝票HF.店舗CD=" & agKigyoTenpoTbl(COL_TENPOCD, apintIdx)
        xSql = xSql & "    and 仕入日 between "
        Select Case xIdx
            Case 0
                xSql = xSql & "'" & apstrDateFr & "' and '" & apstrDateTo & "'"
            Case 1
                xSql = xSql & "'" & apGatsudoStrDate & "' and '" & apstrDateTo & "'"
        End Select
        
        xSql = xSql & "    and M_科目.経費区分=0 "      '経費区分=0(仕入科目)
        xSql = xSql & "    and M_企業仕入先.発注区分<>4 " '発注区分=4(未参加)はP_出金明細より集計のため除外
        xSql = xSql & "group by M_企業仕入先.仕入先略称 "
        
        'P_出金明細F　集計（発注区分=4/未参加のもの）
        xSql = xSql & " union all "
        xSql = xSql & " select P_出金明細F.支払先 as 仕入先略称,"
        xSql = xSql & "  isnull(Sum(金額+消費税), 0) As 金額"
        xSql = xSql & "  From P_出金明細F WITH(NOLOCK)"
        xSql = xSql & "  left join M_科目 WITH(NOLOCK)"
        xSql = xSql & "    on  P_出金明細F.企業CD=M_科目.企業CD"
        xSql = xSql & "    and P_出金明細F.科目CD=M_科目.科目CD"
        xSql = xSql & "  Where P_出金明細F.企業CD=" & agKigyoTenpoTbl(COL_KIGYOCD, apintIdx)
        xSql = xSql & "    and P_出金明細F.店舗CD=" & agKigyoTenpoTbl(COL_TENPOCD, apintIdx)
        xSql = xSql & "    and P_出金明細F.年月日 between "
        Select Case xIdx
            Case 0
                xSql = xSql & "'" & apstrDateFr & "' and '" & apstrDateTo & "'"
            Case 1
                xSql = xSql & "'" & apGatsudoStrDate & "' and '" & apstrDateTo & "'"
        End Select
        xSql = xSql & "    and M_科目.経費区分=0 "    '経費区分=0(仕入科目)
        xSql = xSql & "group by P_出金明細F.支払先 "
        xSql = xSql & ") as WT "
        xSql = xSql & "group by WT.仕入先略称 "
        xSql = xSql & "order by 金額 desc"
        
        Select Case cDaoSel2Mem(xSql, xDataTbl)
        
        Case SQL_NG    'ｴﾗｰ
            Call csPutLog("afUpdShiireRanking", dbErrDescription, "Err_gap660")
            Exit Function
        
        Case SQL_SUCCESS  'ﾃﾞｰﾀ有り
         
            'update
            xSql = "Update SVA_営業日報 set "
           
            xGokei = 0
            If xIdx = 0 Then    '日計
                For xIdx_S = 0 To UBound(xDataTbl, 2)
                    xSql = xSql & "仕入" & (xIdx_S + 1) & "_日計_名称='" & xDataTbl(0, xIdx_S) & "',"
                    xSql = xSql & "仕入" & (xIdx_S + 1) & "_日計=" & xDataTbl(1, xIdx_S) & ","
                    xGokei = xGokei + CCur(xDataTbl(1, xIdx_S))  '１～3位の合計値集計
                Next
                xSql = xSql & "仕入その他_日計=仕入合計_日計本日-(" & xGokei & ") "
            Else
                                '月計
                For xIdx_S = 0 To UBound(xDataTbl, 2)
                    xSql = xSql & "仕入" & (xIdx_S + 1) & "_月計_名称='" & xDataTbl(0, xIdx_S) & "',"
                    xSql = xSql & "仕入" & (xIdx_S + 1) & "_月計=" & xDataTbl(1, xIdx_S) & ","
                    xGokei = xGokei + CCur(xDataTbl(1, xIdx_S))       '１～3位の合計値集計
                Next
                xSql = xSql & "仕入その他_月計=仕入合計_月計当月-(" & xGokei & ") "
            End If

        
        Case SQL_DATA_NONE  'データ無し
                            '（振替で仕入が発生している可能性があるため、その他に合計値をｾｯﾄ）
        
             'update
            xSql = "Update SVA_営業日報 set "
           
            xGokei = 0
            If xIdx = 0 Then    '日計
                xSql = xSql & "仕入その他_日計=仕入合計_日計本日"
            Else
                                '月計
                xSql = xSql & "仕入その他_月計=仕入合計_月計当月"
            End If

        End Select
        
        xSql = xSql & " Where 作成日時='" & apstrSakuseiDate & "'"
        xSql = xSql & "   and SESSIONID='" & apintSessionID & "'"
        xSql = xSql & "   and 企業CD=" & agKigyoTenpoTbl(COL_KIGYOCD, apintIdx)
        xSql = xSql & "   and 店舗CD=" & agKigyoTenpoTbl(COL_TENPOCD, apintIdx)
        '*********************************** add-start Ver002 By 鈴木 日別データ出力に対応
        If apintKikanFlg = 0 Then
            '1日指定時
            xSql = xSql & "   and 対象期間 = '" & Format(apstrDateFr, "yyyy年mm月dd日（aaa）") & "'"
        Else
            xSql = xSql & "   and 対象期間 = '" & Format(apstrDateFr, "yyyy年mm月dd日") & "～" & Format(apstrDateTo, "yyyy年mm月dd日") & "'"
        End If
        '*********************************** add-end   Ver002 By 鈴木
        If cAdoExecSql(xSql, False) = False Then
            Call csPutLog("afUpdShiireRanking", dbErrDescription, "Err_gap660")
            Exit Function
        End If
    
    Next
        
    afUpdShiireRanking = True
    Exit Function
    
Err_Proc:
    If dbErrDescription = "" Then
        dbErrDescription = Err.Description
    End If
    Call csPutLog("afUpdShiireRanking", dbErrDescription, "Err_gap660")
End Function


Function afUpdKeihi()
'************************************************************************
'* 関数名　 : Function afUpdKeihi()
'* 機能概要 : 経費関係のﾃﾞｰﾀをupdate
'* 引数　　 : 無し
'* 戻り値　 : True:成功, False:失敗
'* 備考　　 :
'* 更新履歴 : 2007/12/13 Ver 7.12.13 新規作成　 by 大庭
'*          : 2009/06/05 Ver 002     日別データ出力に対応 By 鈴木
'************************************************************************
    Dim xSql As String
    Dim xIdx As Integer
    
On Error GoTo Err_Proc:
    
    afUpdKeihi = False

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afUpdKeihi", "経費データ集計", "gap660", CInt(agLogFlg))

    For xIdx = 0 To 3 '(0;日/当 1;日/前 2;月/当 3;月/前)
    
        If xIdx = 2 And apblnGekkeiFlg = False Then
            Exit For '月またがり時は月計の計算なし
        End If
        
        xSql = "Update SVA_営業日報 set "
        Select Case xIdx
            Case 0
                xSql = xSql & "経費合計_日計本日="
            Case 1
                xSql = xSql & "経費合計_日計前年当日="
            Case 2
                xSql = xSql & "経費合計_月計当月="
            Case 3
                xSql = xSql & "経費合計_月計前年当月="
        End Select
        xSql = xSql & "(select sum(WT.金額) from ("
        
        'F_経費実績F　集計
        xSql = xSql & "  select isnull(sum(F_経費実績F.実績金額),0) as 金額"
        xSql = xSql & "  From F_経費実績F WITH(NOLOCK)"
        xSql = xSql & "  left join M_科目 WITH(NOLOCK)"
        xSql = xSql & "    on  F_経費実績F.企業CD=M_科目.企業CD"
        xSql = xSql & "    and F_経費実績F.科目CD=M_科目.科目CD"
        xSql = xSql & "  Where F_経費実績F.企業CD=" & agKigyoTenpoTbl(COL_KIGYOCD, apintIdx)
        xSql = xSql & "    and F_経費実績F.店舗CD=" & agKigyoTenpoTbl(COL_TENPOCD, apintIdx)
        xSql = xSql & "    and 年月日 between "
        Select Case xIdx
            Case 0
                xSql = xSql & "'" & apstrDateFr & "' and '" & apstrDateTo & "'"
            Case 1
                xSql = xSql & "'" & apstrDateFr_L & "' and '" & apstrDateTo_L & "'"
            Case 2
                xSql = xSql & "'" & apGatsudoStrDate & "' and '" & apstrDateTo & "'"
            Case 3
                xSql = xSql & "'" & apGatsudoStrDate_L & "' and '" & apstrDateTo_L & "'"
        End Select
        
        xSql = xSql & "    and M_科目.経費区分=1 "    '経費区分=1(経費科目)で人件費区分=0(人件費以外)
        xSql = xSql & "    and M_科目.人件費区分=0 "
        xSql = xSql & "  group by M_科目.科目名称 "

        '仕入伝票集計
        xSql = xSql & " union all "
        xSql = xSql & "  select isnull(sum(case when 伝票区分<>1 " '伝票区分=1(返品)はﾏｲﾅｽで集計
        If apintSiireKinType = 0 Then
            xSql = xSql & " then (伝票合計金額+伝票外税消費税金額) else -(伝票合計金額+伝票外税消費税金額) end),0) as 金額"
        Else
            xSql = xSql & " then (店舗伝票合計金額+店舗伝票外税消費税金額) else -(店舗伝票合計金額+店舗伝票外税消費税金額) end),0) as 金額"
        End If
        xSql = xSql & "  From S_仕入伝票HF WITH(NOLOCK)"
        xSql = xSql & "  left join M_科目 WITH(NOLOCK)"
        xSql = xSql & "    on  S_仕入伝票HF.企業CD=M_科目.企業CD"
        xSql = xSql & "    and S_仕入伝票HF.科目CD=M_科目.科目CD"
        xSql = xSql & "  Where S_仕入伝票HF.企業CD=" & agKigyoTenpoTbl(COL_KIGYOCD, apintIdx)
        xSql = xSql & "    and S_仕入伝票HF.店舗CD=" & agKigyoTenpoTbl(COL_TENPOCD, apintIdx)
        xSql = xSql & "    and 仕入日 between "
        Select Case xIdx
            Case 0
                xSql = xSql & "'" & apstrDateFr & "' and '" & apstrDateTo & "'"
            Case 1
                xSql = xSql & "'" & apstrDateFr_L & "' and '" & apstrDateTo_L & "'"
            Case 2
                xSql = xSql & "'" & apGatsudoStrDate & "' and '" & apstrDateTo & "'"
            Case 3
                xSql = xSql & "'" & apGatsudoStrDate_L & "' and '" & apstrDateTo_L & "'"
        End Select
        
        xSql = xSql & "    and M_科目.経費区分=1 "    '経費区分=1(経費科目)で人件費区分=0(人件費以外)
        xSql = xSql & "    and M_科目.人件費区分=0 "
        
        '振替分を調整（振替先→＋/振替元→－）
        xSql = xSql & " union all "
        xSql = xSql & " select isnull(sum(case when 振替先店舗CD=" & agKigyoTenpoTbl(COL_TENPOCD, apintIdx)
        xSql = xSql & "                        then 振替金額 else -振替金額 end),0) as 金額"
        xSql = xSql & "  From G_振替F WITH(NOLOCK)"
        xSql = xSql & "  left join M_科目 WITH(NOLOCK)"
        xSql = xSql & "    on  G_振替F.企業CD=M_科目.企業CD"
        xSql = xSql & "    and G_振替F.科目CD=M_科目.科目CD"
        xSql = xSql & "  Where G_振替F.企業CD=" & agKigyoTenpoTbl(COL_KIGYOCD, apintIdx)
        xSql = xSql & "    and (G_振替F.振替元店舗CD=" & agKigyoTenpoTbl(COL_TENPOCD, apintIdx) & " or"
        xSql = xSql & "         G_振替F.振替先店舗CD=" & agKigyoTenpoTbl(COL_TENPOCD, apintIdx) & ")"
        xSql = xSql & "    and 振替日 between "
        Select Case xIdx
            Case 0
                xSql = xSql & "'" & apstrDateFr & "' and '" & apstrDateTo & "'"
            Case 1
                xSql = xSql & "'" & apstrDateFr_L & "' and '" & apstrDateTo_L & "'"
            Case 2
                xSql = xSql & "'" & apGatsudoStrDate & "' and '" & apstrDateTo & "'"
            Case 3
                xSql = xSql & "'" & apGatsudoStrDate_L & "' and '" & apstrDateTo_L & "'"
        End Select
        xSql = xSql & "    and M_科目.経費区分=1 "    '経費区分=1(経費科目)で人件費区分=0(人件費以外)
        xSql = xSql & "    and M_科目.人件費区分=0) as WT) "
        
        xSql = xSql & "Where 作成日時='" & apstrSakuseiDate & "'"
        xSql = xSql & "  and SESSIONID='" & apintSessionID & "'"
        xSql = xSql & "  and 企業CD=" & agKigyoTenpoTbl(COL_KIGYOCD, apintIdx)
        xSql = xSql & "  and 店舗CD=" & agKigyoTenpoTbl(COL_TENPOCD, apintIdx)
        '*********************************** add-start Ver002 By 鈴木 日別データ出力に対応
        If apintKikanFlg = 0 Then
            '1日指定時
            xSql = xSql & "   and 対象期間 = '" & Format(apstrDateFr, "yyyy年mm月dd日（aaa）") & "'"
        Else
            xSql = xSql & "   and 対象期間 = '" & Format(apstrDateFr, "yyyy年mm月dd日") & "～" & Format(apstrDateTo, "yyyy年mm月dd日") & "'"
        End If
        '*********************************** add-end   Ver002 By 鈴木
        If cAdoExecSql(xSql, False) = False Then
            Call csPutLog("afUpdKeihi", dbErrDescription, "Err_gap660")
            Exit Function
        End If
        
    Next
    
    '★前年比をupdate
    xSql = "Update SVA_営業日報 set "
    xSql = xSql & "経費合計_日計前年比="
    xSql = xSql & "case when 経費合計_日計前年当日=0"
    xSql = xSql & "  then 0 else round(経費合計_日計本日/経費合計_日計前年当日*1000,0)/10 end "
    
    If apblnGekkeiFlg = True Then
        xSql = xSql & ",経費合計_月計前年比="
        xSql = xSql & " case when 経費合計_月計前年当月=0"
        xSql = xSql & "   then 0 else round(経費合計_月計当月/経費合計_月計前年当月*1000,0)/10 end "
    End If
    
    xSql = xSql & "Where 作成日時='" & apstrSakuseiDate & "'"
    xSql = xSql & "  and SESSIONID='" & apintSessionID & "'"
    xSql = xSql & "  and 企業CD=" & agKigyoTenpoTbl(COL_KIGYOCD, apintIdx)
    xSql = xSql & "  and 店舗CD=" & agKigyoTenpoTbl(COL_TENPOCD, apintIdx)
    '*********************************** add-start Ver002 By 鈴木 日別データ出力に対応
    If apintKikanFlg = 0 Then
        '1日指定時
        xSql = xSql & "   and 対象期間 = '" & Format(apstrDateFr, "yyyy年mm月dd日（aaa）") & "'"
    Else
        xSql = xSql & "   and 対象期間 = '" & Format(apstrDateFr, "yyyy年mm月dd日") & "～" & Format(apstrDateTo, "yyyy年mm月dd日") & "'"
    End If
    '*********************************** add-end   Ver002 By 鈴木
    If cAdoExecSql(xSql, False) = False Then
        Call csPutLog("afUpdKeihi", dbErrDescription, "Err_gap660")
        Exit Function
    End If
        
    afUpdKeihi = True
    Exit Function
    
Err_Proc:
    If dbErrDescription = "" Then
        dbErrDescription = Err.Description
    End If
    Call csPutLog("afUpdKeihi", dbErrDescription, "Err_gap660")
End Function


Function afUpdKeihiRanking()
'************************************************************************
'* 関数名　 : Function afUpdKeihiRanking()
'* 機能概要 : 経費ランキング集計
'* 引数　　 : 無し
'* 戻り値　 : True:成功, False:失敗
'* 備考　　 :
'* 更新履歴 : 2007/12/13 Ver 7.12.13 新規作成　 by 大庭
'*          : 2008/05/12 Ver 8.05.12 合計がマイナスの場合のバグ修正　 by 大庭
'*          : 2009/06/05 Ver 002     日別データ出力に対応 By 鈴木
'************************************************************************
    Dim xSql As String
    Dim xIdx As Integer
    Dim xIdx_S As Integer
    Dim xDataTbl() As String
    Dim xStr As String
    Dim xGokei As Long
    
On Error GoTo Err_Proc:
    
    afUpdKeihiRanking = False

    For xIdx = 0 To 1 '(0;日 1;月 )
    
        If xIdx = 1 And apblnGekkeiFlg = False Then
            Exit For '月またがり時は月計の計算なし
        End If

        '上位５ﾚｺｰﾄﾞを抽出
        xSql = "select top 5 WT.科目名称, sum(WT.金額) as 金額 from ("
        
        'F_経費実績F　集計
        xSql = xSql & "  select M_科目.科目名称,"
        xSql = xSql & "  isnull(sum(F_経費実績F.実績金額),0) as 金額"
        xSql = xSql & "  From F_経費実績F WITH(NOLOCK)"
        xSql = xSql & "  left join M_科目 WITH(NOLOCK)"
        xSql = xSql & "    on  F_経費実績F.企業CD=M_科目.企業CD"
        xSql = xSql & "    and F_経費実績F.科目CD=M_科目.科目CD"
        xSql = xSql & "  Where F_経費実績F.企業CD=" & agKigyoTenpoTbl(COL_KIGYOCD, apintIdx)
        xSql = xSql & "    and F_経費実績F.店舗CD=" & agKigyoTenpoTbl(COL_TENPOCD, apintIdx)
        xSql = xSql & "    and 年月日 between "
        Select Case xIdx
            Case 0
                xSql = xSql & "'" & apstrDateFr & "' and '" & apstrDateTo & "'"
            Case 1
                xSql = xSql & "'" & apGatsudoStrDate & "' and '" & apstrDateTo & "'"
        End Select
        
        xSql = xSql & "    and M_科目.経費区分=1 "    '経費区分=1(経費科目)で人件費区分=0(人件費以外)
        xSql = xSql & "    and M_科目.人件費区分=0 "
        xSql = xSql & "group by M_科目.科目名称 "

        '仕入伝票　集計
        xSql = xSql & " union all "
        xSql = xSql & "   select M_科目.科目名称,"
        xSql = xSql & "   isnull(sum(case when 伝票区分<>1 " '伝票区分=1(返品)はﾏｲﾅｽで集計
        If apintSiireKinType = 0 Then
            xSql = xSql & " then (伝票合計金額+伝票外税消費税金額) else -(伝票合計金額+伝票外税消費税金額) end),0) as 金額"
        Else
            xSql = xSql & " then (店舗伝票合計金額+店舗伝票外税消費税金額) else -(店舗伝票合計金額+店舗伝票外税消費税金額) end),0) as 金額"
        End If
        xSql = xSql & "  From S_仕入伝票HF WITH(NOLOCK)"
        xSql = xSql & "  left join M_科目 WITH(NOLOCK)"
        xSql = xSql & "    on  S_仕入伝票HF.企業CD=M_科目.企業CD"
        xSql = xSql & "    and S_仕入伝票HF.科目CD=M_科目.科目CD"
        xSql = xSql & "  Where S_仕入伝票HF.企業CD=" & agKigyoTenpoTbl(COL_KIGYOCD, apintIdx)
        xSql = xSql & "    and S_仕入伝票HF.店舗CD=" & agKigyoTenpoTbl(COL_TENPOCD, apintIdx)
        xSql = xSql & "    and 仕入日 between "
        Select Case xIdx
            Case 0
                xSql = xSql & "'" & apstrDateFr & "' and '" & apstrDateTo & "'"
            Case 1
                xSql = xSql & "'" & apGatsudoStrDate & "' and '" & apstrDateTo & "'"
        End Select
        
        xSql = xSql & "    and M_科目.経費区分=1 "    '経費区分=1(経費科目)で人件費区分=0(人件費以外)
        xSql = xSql & "    and M_科目.人件費区分=0 "
        xSql = xSql & "group by M_科目.科目名称 "
        
        '振替分を調整（振替先→＋/振替元→－）
        xSql = xSql & " union all "
        xSql = xSql & " select M_科目.科目名称, "
        xSql = xSql & " isnull(sum(case when 振替先店舗CD=" & agKigyoTenpoTbl(COL_TENPOCD, apintIdx)
        xSql = xSql & "        then 振替金額 else -振替金額 end),0) as 金額"
        xSql = xSql & "  From G_振替F WITH(NOLOCK)"
        xSql = xSql & "  left join M_科目 WITH(NOLOCK)"
        xSql = xSql & "    on  G_振替F.企業CD=M_科目.企業CD"
        xSql = xSql & "    and G_振替F.科目CD=M_科目.科目CD"
        xSql = xSql & "  Where G_振替F.企業CD=" & agKigyoTenpoTbl(COL_KIGYOCD, apintIdx)
        xSql = xSql & "    and (G_振替F.振替元店舗CD=" & agKigyoTenpoTbl(COL_TENPOCD, apintIdx) & " or"
        xSql = xSql & "         G_振替F.振替先店舗CD=" & agKigyoTenpoTbl(COL_TENPOCD, apintIdx) & ")"
        xSql = xSql & "    and 振替日 between "
        Select Case xIdx
            Case 0
                xSql = xSql & "'" & apstrDateFr & "' and '" & apstrDateTo & "'"
            Case 1
                xSql = xSql & "'" & apGatsudoStrDate & "' and '" & apstrDateTo & "'"
        End Select
        xSql = xSql & "    and M_科目.経費区分=1 "    '経費区分=1(経費科目)で人件費区分=0(人件費以外)
        xSql = xSql & "    and M_科目.人件費区分=0 "
        xSql = xSql & "group by M_科目.科目名称 "
        xSql = xSql & ") as WT "
        xSql = xSql & "group by WT.科目名称 "
        xSql = xSql & "order by 金額 desc"
        
        Select Case cDaoSel2Mem(xSql, xDataTbl)
        Case SQL_SUCCESS  'ﾃﾞｰﾀ有り
         
            'update
            If xIdx = 0 Then
                xStr = "日計"
            Else
                xStr = "月計"
            End If
            
            xSql = "Update SVA_営業日報 set "
            
            xGokei = 0
            If xIdx = 0 Then    '日計
                For xIdx_S = 0 To UBound(xDataTbl, 2)
                    xSql = xSql & "経費" & (xIdx_S + 1) & "_日計_名称='" & xDataTbl(0, xIdx_S) & "',"
                    xSql = xSql & "経費" & (xIdx_S + 1) & "_日計=" & xDataTbl(1, xIdx_S) & ","
                    xGokei = xGokei + CCur(xDataTbl(1, xIdx_S))  '１～3位の合計値集計
                Next
                xSql = xSql & "経費その他_日計=経費合計_日計本日-(" & xGokei & ") "
            Else
                                '月計
                For xIdx_S = 0 To UBound(xDataTbl, 2)
                    xSql = xSql & "経費" & (xIdx_S + 1) & "_月計_名称='" & xDataTbl(0, xIdx_S) & "',"
                    xSql = xSql & "経費" & (xIdx_S + 1) & "_月計=" & xDataTbl(1, xIdx_S) & ","
                xGokei = xGokei + CCur(xDataTbl(1, xIdx_S))       '１～3位の合計値集計
                Next
                xSql = xSql & "経費その他_月計=経費合計_月計当月-(" & xGokei & ") "
            End If
               
            xSql = xSql & " Where 作成日時='" & apstrSakuseiDate & "'"
            xSql = xSql & "   and SESSIONID='" & apintSessionID & "'"
            xSql = xSql & "   and 企業CD=" & agKigyoTenpoTbl(COL_KIGYOCD, apintIdx)
            xSql = xSql & "   and 店舗CD=" & agKigyoTenpoTbl(COL_TENPOCD, apintIdx)
            '*********************************** add-start Ver002 By 鈴木 日別データ出力に対応
            If apintKikanFlg = 0 Then
                '1日指定時
                xSql = xSql & "   and 対象期間 = '" & Format(apstrDateFr, "yyyy年mm月dd日（aaa）") & "'"
            Else
                xSql = xSql & "   and 対象期間 = '" & Format(apstrDateFr, "yyyy年mm月dd日") & "～" & Format(apstrDateTo, "yyyy年mm月dd日") & "'"
            End If
            '*********************************** add-end   Ver002 By 鈴木
            If cAdoExecSql(xSql, False) = False Then
                Call csPutLog("afUpdKeihiRanking", dbErrDescription, "Err_gap660")
                Exit Function
            End If
            
        Case SQL_NG   'ｴﾗｰ
            Call csPutLog("afUpdKeihiRanking", dbErrDescription, "Err_gap660")
            Exit Function
            
        End Select
    Next
        
    afUpdKeihiRanking = True
    Exit Function
    
Err_Proc:
    If dbErrDescription = "" Then
        dbErrDescription = Err.Description
    End If
    Call csPutLog("afUpdKeihiRanking", dbErrDescription, "Err_gap660")
End Function


Private Function afUpdDrvKabusoku() As Boolean
'************************************************************************
'* 関数名   : afUpdDrvKabusoku
'* 機能概要 : ﾄﾞﾗｲﾊﾞｰ過不足Update
'* 引数　　 : なし
'* 戻り値　 : true:成功 False:失敗
'* 備考     :
'* 更新履歴 : 2007/12/13 Ver 7.12.13 新規作成　 by 大庭
'*          : 2009/06/05 Ver 002     日別データ出力に対応 By 鈴木
'************************************************************************
    Dim xSql As String
    
On Error GoTo Err_Proc:
    
    afUpdDrvKabusoku = False
    
    xSql = "Update SVA_営業日報 set "
    xSql = xSql & "回収_ﾄﾞﾗｲﾊﾞｰ過不足=( "
    xSql = xSql & "select isnull(sum(過不足金額),0) from A_ﾄﾞﾗｲﾊﾞｰ精算F WITH(NOLOCK) "
    xSql = xSql & " Where 企業CD=" & agKigyoTenpoTbl(COL_KIGYOCD, apintIdx)
    xSql = xSql & "   and 店舗CD=" & agKigyoTenpoTbl(COL_TENPOCD, apintIdx)
    xSql = xSql & "   and 売上日 between '" & apstrDateFr & "' and '" & apstrDateTo & "')"
    
    xSql = xSql & " Where 作成日時='" & apstrSakuseiDate & "'"
    xSql = xSql & "   and SESSIONID='" & apintSessionID & "'"
    xSql = xSql & "   and 企業CD=" & agKigyoTenpoTbl(COL_KIGYOCD, apintIdx)
    xSql = xSql & "   and 店舗CD=" & agKigyoTenpoTbl(COL_TENPOCD, apintIdx)
    '*********************************** add-start Ver002 By 鈴木 日別データ出力に対応
    If apintKikanFlg = 0 Then
        '1日指定時
        xSql = xSql & "   and 対象期間 = '" & Format(apstrDateFr, "yyyy年mm月dd日（aaa）") & "'"
    Else
        xSql = xSql & "   and 対象期間 = '" & Format(apstrDateFr, "yyyy年mm月dd日") & "～" & Format(apstrDateTo, "yyyy年mm月dd日") & "'"
    End If
    '*********************************** add-end   Ver002 By 鈴木
    If cAdoExecSql(xSql, False) = False Then
        Call csPutLog("afUpdDrvKabusoku", dbErrDescription, "Err_gap660")
        Exit Function
    End If

    afUpdDrvKabusoku = True
    Exit Function

Err_Proc:
    If dbErrDescription = "" Then
        dbErrDescription = Err.Description
    End If
    Call csPutLog("afUpdDrvKabusoku", dbErrDescription, "Err_gap660")
End Function



Private Function afUpdSoneki() As Boolean
'************************************************************************
'* 関数名   : afUpdSoneki
'* 機能概要 : 損益Update
'* 引数　　 : なし
'* 戻り値　 : true:成功 False:失敗
'* 備考     :
'* 更新履歴 : 2010/03/10 Rev 10.3.10 帳票SVF化対応 By 大庭
'************************************************************************
    Dim xSql As String
    
On Error GoTo Err_Proc:
    
    afUpdSoneki = False
    
    xSql = "Update SVA_営業日報 set "
    '粗利 = 売上-仕入
    xSql = xSql & " 粗利_日計本日=売上_日計実績-仕入合計_日計本日"
    xSql = xSql & ",粗利_日計前年当日=売上合計_日計前年当日-仕入合計_日計前年当日"
    xSql = xSql & ",粗利_日計前年比=case when 売上合計_日計前年当日-仕入合計_日計前年当日=0 then 0"
    xSql = xSql & "                 else round((売上_日計実績-仕入合計_日計本日)/(売上合計_日計前年当日-仕入合計_日計前年当日)*1000,0)/10 end "
    If apblnGekkeiFlg = True Then
        xSql = xSql & ",粗利_月計当月=売上_月計実績-仕入合計_月計当月"
        xSql = xSql & ",粗利_月計前年当月=売上合計_月計前年当月-仕入合計_月計前年当月"
        xSql = xSql & ",粗利_月計前年比=case when 売上合計_月計前年当月-仕入合計_月計前年当月=0 then 0"
        xSql = xSql & "                 else round((売上_月計実績-仕入合計_月計当月)/(売上合計_月計前年当月-仕入合計_月計前年当月)*1000,0)/10 end "
    End If
    '差額利益 = 売上-仕入-人件費-経費+過不足
    xSql = xSql & ",差額利益_日計本日=売上_日計実績-仕入合計_日計本日-人件費_日計本日-経費合計_日計本日+過不足金_日計本日"
    xSql = xSql & ",差額利益_日計前年当日=売上合計_日計前年当日-仕入合計_日計前年当日-人件費_日計前年当日-経費合計_日計前年当日+過不足金_日計前年当日"
    xSql = xSql & ",差額利益_日計前年比=case when 売上合計_日計前年当日-仕入合計_日計前年当日-人件費_日計前年当日-経費合計_日計前年当日+過不足金_日計前年当日=0 then 0"
    xSql = xSql & "                     else round((売上_日計実績-仕入合計_日計本日-人件費_日計本日-経費合計_日計本日+過不足金_日計本日)"
    xSql = xSql & "                               /(売上合計_日計前年当日-仕入合計_日計前年当日-人件費_日計前年当日-経費合計_日計前年当日+過不足金_日計前年当日)*1000,0)/10 end "
    If apblnGekkeiFlg = True Then
        xSql = xSql & ",差額利益_月計当月=売上_月計実績-仕入合計_月計当月-人件費_月計当月-経費合計_月計当月+過不足金_月計当月"
        xSql = xSql & ",差額利益_月計前年当月=売上合計_月計前年当月-仕入合計_月計前年当月-人件費_月計前年当月-経費合計_月計前年当月+過不足金_月計前年当月"
        xSql = xSql & ",差額利益_月計前年比=case when 売上合計_月計前年当月-仕入合計_月計前年当月-人件費_月計前年当月-経費合計_月計前年当月+過不足金_月計前年当月=0 then 0"
        xSql = xSql & "                     else round((売上_月計実績-仕入合計_月計当月-人件費_月計当月-経費合計_月計当月+過不足金_月計当月)"
        xSql = xSql & "                               /(売上合計_月計前年当月-仕入合計_月計前年当月-人件費_月計前年当月-経費合計_月計前年当月+過不足金_月計前年当月)*1000,0)/10 end "
    End If
    xSql = xSql & " Where 作成日時='" & apstrSakuseiDate & "'"
    xSql = xSql & "   and SESSIONID='" & apintSessionID & "'"
    xSql = xSql & "   and 企業CD=" & agKigyoTenpoTbl(COL_KIGYOCD, apintIdx)
    xSql = xSql & "   and 店舗CD=" & agKigyoTenpoTbl(COL_TENPOCD, apintIdx)
    If apintKikanFlg = 0 Then
        '1日指定時
        xSql = xSql & "   and 対象期間 = '" & Format(apstrDateFr, "yyyy年mm月dd日（aaa）") & "'"
    Else
        xSql = xSql & "   and 対象期間 = '" & Format(apstrDateFr, "yyyy年mm月dd日") & "～" & Format(apstrDateTo, "yyyy年mm月dd日") & "'"
    End If
    
    If cAdoExecSql(xSql, False) = False Then
        Call csPutLog("afUpdSoneki", dbErrDescription, "Err_gap660")
        Exit Function
    End If

    afUpdSoneki = True
    Exit Function

Err_Proc:
    If dbErrDescription = "" Then
        dbErrDescription = Err.Description
    End If
    Call csPutLog("afUpdSoneki", dbErrDescription, "Err_gap660")
End Function

Private Function afUpdJikantai() As Boolean
'************************************************************************
'*  関数名    : afUpdJikantai
'*  機能概要  : 時間帯別販売分析 insert
'*  引数　　　: なし
'*  戻り値　　: true:成功 False:失敗
'*  備考      :
'* 更新履歴   : 2007/12/13 Ver 7.12.13 新規作成　 by 大庭
'*            : 2009/06/05 Ver 002     日別データ出力に対応 By 鈴木
'************************************************************************
    Dim xSql As String
    Dim xStrTempDate As String
    
On Error GoTo Err_Proc:
    
    afUpdJikantai = False

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afUpdJikantai", "時間帯別販売分析データ集計", "gap660", CInt(agLogFlg))
    
    '*********************************** add-start Ver002 By 鈴木 日別データ出力に対応
    If apintKikanFlg = 0 Then
        '1日指定
        xStrTempDate = Format(apstrDateFr, "yyyy年mm月dd日")
    Else
        '期間指定
        xStrTempDate = Format(apstrDateFr, "yyyy年mm月dd日") & "～" & Format(apstrDateTo, "yyyy年mm月dd日")
    End If
    '*********************************** add-end   Ver002 By 鈴木s
    
    
    'SVA_営業日報_時間帯別にinsert
    xSql = "insert into SVA_営業日報_時間帯別 "
    xSql = xSql & "(SESSIONID,作成日時,企業CD,店舗CD,項目番号,項目名"
    xSql = xSql & ",売上_金額,売上_件数,勤怠_勤務,勤怠_POST,平均待時間,平均待時間累計"
    xSql = xSql & ",配達状況_30分,配達状況_40分,配達状況_50分,配達状況_60分,配達状況_1時間"
    xSql = xSql & ",配達状況_遅配,ｸﾚｰﾑ,対象期間)"
    xSql = xSql & "select '" & apintSessionID & "','" & apstrSakuseiDate & "',"
    xSql = xSql & agKigyoTenpoTbl(COL_KIGYOCD, apintIdx) & ","
    xSql = xSql & agKigyoTenpoTbl(COL_TENPOCD, apintIdx) & ","
    xSql = xSql & "時間,convert(varchar,時間) + '時台',"
    xSql = xSql & "sum(売上) as 売上,sum(件数) as 件数,sum(勤怠) as 勤怠,sum(POST) as POST,"
    xSql = xSql & "sum(平均待時間) as 平均待時間,sum(平均待時間)*sum(件数) as 平均待時間累計,sum(配達_30未満) as 配達_30未満,sum(配達_31以上) as 配達_31以上,sum(配達_41以上) as 配達_41以上,"
    xSql = xSql & "sum(配達_51以上) as 配達_51以上,sum(配達_61以上) as 配達_61以上,sum(遅配) as 遅配,Sum(ｸﾚｰﾑ) as ｸﾚｰﾑ "
    '*********************************** add-start Ver002 By 鈴木 日別データ出力に対応
    xSql = xSql & ", '" & xStrTempDate & "'"
    '*********************************** add-end   Ver002 By 鈴木
    xSql = xSql & "from("
    '売上
    xSql = xSql & " SELECT 時間,O金額 as 売上,O組数 as 件数,0 as 勤怠,0 as POST,0 as 平均待時間,"
    xSql = xSql & " 0 as 配達_30未満,0 as 配達_31以上,0 as 配達_41以上,"
    xSql = xSql & " 0 as 配達_51以上,0 as 配達_61以上,0 as 遅配,0 as ｸﾚｰﾑ"
    xSql = xSql & " From A_日別時間売上F WITH(NOLOCK) "
    xSql = xSql & " Where 企業CD=" & agKigyoTenpoTbl(COL_KIGYOCD, apintIdx)
    xSql = xSql & "   and 店舗CD=" & agKigyoTenpoTbl(COL_TENPOCD, apintIdx)
    xSql = xSql & "   and 売上日 between '" & apstrDateFr & "' and '" & apstrDateTo & "' "
    '勤怠
    xSql = xSql & "union all"
    xSql = xSql & " SELECT 時間,0,0,isnull(人数,0),0,0,0,0,0,0,0,0,0"
    xSql = xSql & " From B_日別時間別人件費 WITH(NOLOCK)"
    xSql = xSql & " Where 企業CD=" & agKigyoTenpoTbl(COL_KIGYOCD, apintIdx)
    xSql = xSql & "   and 店舗CD=" & agKigyoTenpoTbl(COL_TENPOCD, apintIdx)
    xSql = xSql & "   and 売上日 between '" & apstrDateFr & "' and '" & apstrDateTo & "' "
    'POST
    xSql = xSql & "union all"
    xSql = xSql & " SELECT 時間,0,0,0,isnull(配布人数,0),0,0,0,0,0,0,0,0"
    xSql = xSql & " From Q_日別POST状況F WITH(NOLOCK)"
    xSql = xSql & " Where 企業CD=" & agKigyoTenpoTbl(COL_KIGYOCD, apintIdx)
    xSql = xSql & "   and 店舗CD=" & agKigyoTenpoTbl(COL_TENPOCD, apintIdx)
    xSql = xSql & "   and 年月日 between '" & apstrDateFr & "' and '" & apstrDateTo & "' "
    '配達
    xSql = xSql & "union all"
    xSql = xSql & " SELECT 時間,0,0,0,0,isnull(avg(平均待時間),0),isnull(sum(配達状況_30未満),0),"
    xSql = xSql & " isnull(sum(配達状況_31以上),0),isnull(sum(配達状況_41以上),0),isnull(sum(配達状況_51以上),0),"
    xSql = xSql & " isnull(sum(配達状況_61以上),0),isnull(sum(遅配件数),0),0"
    xSql = xSql & " From A_日別配達状況F WITH(NOLOCK)"
    xSql = xSql & " Where 企業CD=" & agKigyoTenpoTbl(COL_KIGYOCD, apintIdx)
    xSql = xSql & "   and 店舗CD=" & agKigyoTenpoTbl(COL_TENPOCD, apintIdx)
    xSql = xSql & "   and 売上日 between '" & apstrDateFr & "' and '" & apstrDateTo & "' "
    xSql = xSql & " group by 時間 "
    'ｸﾚｰﾑ
    xSql = xSql & "union all"
    xSql = xSql & " SELECT A_宅配売上伝票HF.売上時 as 時間,0,0,0,0,0,0,0,0,0,0,0,"
    xSql = xSql & " Count (I_ｸﾚｰﾑ履歴.売上伝票番号)"
    xSql = xSql & " From I_ｸﾚｰﾑ履歴 WITH(NOLOCK) "
    xSql = xSql & " inner join A_宅配売上伝票HF WITH(NOLOCK) "
    xSql = xSql & "   on  I_ｸﾚｰﾑ履歴.企業CD=A_宅配売上伝票HF.企業CD"
    xSql = xSql & "   and I_ｸﾚｰﾑ履歴.店舗CD=A_宅配売上伝票HF.店舗CD"
    xSql = xSql & "   and I_ｸﾚｰﾑ履歴.売上伝票番号=A_宅配売上伝票HF.売上伝票番号"
    xSql = xSql & " Where I_ｸﾚｰﾑ履歴.企業CD=" & agKigyoTenpoTbl(COL_KIGYOCD, apintIdx)
    xSql = xSql & "   and I_ｸﾚｰﾑ履歴.店舗CD=" & agKigyoTenpoTbl(COL_TENPOCD, apintIdx)
    xSql = xSql & "   and I_ｸﾚｰﾑ履歴.日付 between '" & apstrDateFr & "' and '" & apstrDateTo & "'"
    xSql = xSql & " group by A_宅配売上伝票HF.売上時 "
    xSql = xSql & ") as WT "
                  '10時まで･22時より後は全部0の場合insertしない
    xSql = xSql & "where not ((時間<10 or 時間>22) "
    xSql = xSql & "  and WT.売上=0 and WT.件数=0 and WT.勤怠=0 and WT.POST=0 and "
    xSql = xSql & "      WT.平均待時間=0 and WT.配達_30未満=0 and WT.配達_31以上=0 and WT.配達_41以上=0 and "
    xSql = xSql & "      WT.配達_51以上=0 and WT.配達_61以上=0 and WT.遅配=0 and WT.ｸﾚｰﾑ=0) "
    xSql = xSql & "group by 時間"
    
    If cAdoExecSql(xSql, False) = False Then
        Call csPutLog("afUpdJikantai", dbErrDescription, "Err_gap660")
        Exit Function
    End If

    afUpdJikantai = True
    Exit Function
    
Err_Proc:
    If dbErrDescription = "" Then
        dbErrDescription = Err.Description
    End If
    Call csPutLog("afUpdJikantai", dbErrDescription & " 【SQL】" & xSql, "Err_gap660")
End Function


Private Function afUpdChirashi() As Boolean
'************************************************************************
'*  関数名    : afUpdChirashi
'*  機能概要  : チラシ配布情報をUpdate
'*  引数　　　: なし
'*  戻り値　　: true:成功 False:失敗
'*  備考      :
'* 更新履歴   : 2007/12/13 Ver 7.12.13 新規作成　 by 大庭
'*            : 2009/06/05 Ver 002     日別データ出力に対応 By 鈴木
'************************************************************************
    Dim xSql As String
    Dim xStr As String
    Dim xStr_S As String
    Dim xIdx As Integer
    Dim xIdx_S As Integer
    
On Error GoTo Err_Proc:
    
    afUpdChirashi = False

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afUpdChirashi", "チラシ配布データ集計", "gap660", CInt(agLogFlg))


    For xIdx = 0 To 1    '(0;日 1;月 )
    
        If xIdx = 1 And apblnGekkeiFlg = False Then
            Exit For   '月またがり時は月計の計算なし
        End If
    
        If xIdx = 0 Then
            xStr = "日計"
        Else
            xStr = "月計"
        End If
        
        For xIdx_S = 0 To 1    '(0;計画 1;実績 )
        
            If xIdx_S = 0 Then
                xStr_S = "計画"
            Else
                xStr_S = "実績"
            End If
            
            'ﾁﾗｼ配布実績集計
            xSql = "update SVA_営業日報 set "
            xSql = xSql & "ﾁﾗｼ配布_合計_" & xStr & xStr_S & "=合計,"
            xSql = xSql & "ﾁﾗｼ配布_POST_" & xStr & xStr_S & "=ﾁﾗｼ計,"
            xSql = xSql & "ﾁﾗｼ配布_新聞折込_" & xStr & xStr_S & "=新聞計,"
            xSql = xSql & "チラシ配布_配布業者_" & xStr & xStr_S & "=業者計 "
            xSql = xSql & "from("
            xSql = xSql & "select isnull(sum(配布部数),0) as 合計,"
            xSql = xSql & "isnull(sum(case when 配布方法区分=1 then 配布部数 else 0 end),0) as ﾁﾗｼ計,"
            xSql = xSql & "isnull(sum(case when 配布方法区分=2 then 配布部数 else 0 end),0) as 新聞計,"
            xSql = xSql & "isnull(sum(case when 配布方法区分=3 then 配布部数 else 0 end),0) as 業者計 "
            xSql = xSql & "From Q_販促" & xStr_S & "F WITH(NOLOCK) "
            xSql = xSql & "Where 企業CD=" & agKigyoTenpoTbl(COL_KIGYOCD, apintIdx)
            xSql = xSql & "  and 店舗CD=" & agKigyoTenpoTbl(COL_TENPOCD, apintIdx)
            xSql = xSql & "  and 削除日付=''"
            If xIdx_S = 0 Then
                xSql = xSql & "  and 予定日 between "
            Else
                xSql = xSql & "  and 年月日 between "
            End If
            
            Select Case xIdx
                Case 0
                    xSql = xSql & "'" & apstrDateFr & "' and '" & apstrDateTo & "'"
                Case 1
                    xSql = xSql & "'" & apGatsudoStrDate & "' and '" & apstrDateTo & "'"
            End Select
            xSql = xSql & " ) as WT"
            xSql = xSql & " Where 作成日時='" & apstrSakuseiDate & "'"
            xSql = xSql & "   and SESSIONID='" & apintSessionID & "'"
            xSql = xSql & "   and 企業CD=" & agKigyoTenpoTbl(COL_KIGYOCD, apintIdx)
            xSql = xSql & "   and 店舗CD=" & agKigyoTenpoTbl(COL_TENPOCD, apintIdx)
            '*********************************** add-start Ver002 By 鈴木 日別データ出力に対応
            If apintKikanFlg = 0 Then
                '1日指定時
                xSql = xSql & "   and 対象期間 = '" & Format(apstrDateFr, "yyyy年mm月dd日（aaa）") & "'"
            Else
                xSql = xSql & "   and 対象期間 = '" & Format(apstrDateFr, "yyyy年mm月dd日") & "～" & Format(apstrDateTo, "yyyy年mm月dd日") & "'"
            End If
            '*********************************** add-end   Ver002 By 鈴木
            If cAdoExecSql(xSql, False) = False Then
                Call csPutLog("afUpdChirashi", dbErrDescription, "Err_gap660")
                Exit Function
            End If
        Next
    Next
    
    xSql = "Update SVA_営業日報 set "
    xSql = xSql & "ﾁﾗｼ配布_合計_日計達成率="
    xSql = xSql & "  case when ﾁﾗｼ配布_合計_日計計画=0 "
    xSql = xSql & "       then 0 else round(ﾁﾗｼ配布_合計_日計実績/ﾁﾗｼ配布_合計_日計計画*1000,0)/10 end,"
    xSql = xSql & "ﾁﾗｼ配布_POST_日計達成率="
    xSql = xSql & "  case when ﾁﾗｼ配布_POST_日計計画=0 "
    xSql = xSql & "       then 0 else round(ﾁﾗｼ配布_POST_日計実績/ﾁﾗｼ配布_POST_日計計画*1000,0)/10 end,"
    xSql = xSql & "ﾁﾗｼ配布_新聞折込_日計達成率="
    xSql = xSql & "  case when ﾁﾗｼ配布_新聞折込_日計計画=0 "
    xSql = xSql & "       then 0 else round(ﾁﾗｼ配布_新聞折込_日計実績/ﾁﾗｼ配布_新聞折込_日計計画*1000,0)/10 end,"
    xSql = xSql & "ﾁﾗｼ配布_配布業者_日計達成率="
    xSql = xSql & "  case when ﾁﾗｼ配布_配布業者_日計計画=0 "
    xSql = xSql & "       then 0 else round(ﾁﾗｼ配布_配布業者_日計実績/ﾁﾗｼ配布_配布業者_日計計画*1000,0)/10 end,"
    xSql = xSql & "ﾁﾗｼ配布_POST時間_日計="
    xSql = xSql & "(select round(isnull(sum(総時間),0)/60*10,0)/10  from Q_日別POST状況F WITH(NOLOCK) "
    xSql = xSql & "  Where 企業CD=" & agKigyoTenpoTbl(COL_KIGYOCD, apintIdx)
    xSql = xSql & "    and 店舗CD=" & agKigyoTenpoTbl(COL_TENPOCD, apintIdx)
    xSql = xSql & "    and 年月日 between '" & apstrDateFr & "' and '" & apstrDateTo & "') "

    If apblnGekkeiFlg = True Then
    
        xSql = xSql & ",ﾁﾗｼ配布_合計_月計達成率="
        xSql = xSql & "  case when ﾁﾗｼ配布_合計_月計計画=0 "
        xSql = xSql & "       then 0 else round(ﾁﾗｼ配布_合計_月計実績/ﾁﾗｼ配布_合計_月計計画*1000,0)/10 end,"
        xSql = xSql & "ﾁﾗｼ配布_POST_月計達成率="
        xSql = xSql & "  case when ﾁﾗｼ配布_POST_月計計画=0 "
        xSql = xSql & "       then 0 else round(ﾁﾗｼ配布_POST_月計実績/ﾁﾗｼ配布_POST_月計計画*1000,0)/10 end,"
        xSql = xSql & "ﾁﾗｼ配布_新聞折込_月計達成率="
        xSql = xSql & "  case when ﾁﾗｼ配布_新聞折込_月計計画=0 "
        xSql = xSql & "       then 0 else round(ﾁﾗｼ配布_新聞折込_月計実績/ﾁﾗｼ配布_新聞折込_月計計画*1000,0)/10 end,"
        xSql = xSql & "ﾁﾗｼ配布_配布業者_月計達成率="
        xSql = xSql & "  case when ﾁﾗｼ配布_配布業者_月計計画=0 "
        xSql = xSql & "       then 0 else round(ﾁﾗｼ配布_配布業者_月計実績/ﾁﾗｼ配布_配布業者_月計計画*1000,0)/10 end,"
        xSql = xSql & "ﾁﾗｼ配布_POST時間_月計="
        xSql = xSql & "(select round(isnull(sum(総時間),0)/60*10,0)/10 from Q_日別POST状況F WITH(NOLOCK) "
        xSql = xSql & "  Where 企業CD=" & agKigyoTenpoTbl(COL_KIGYOCD, apintIdx)
        xSql = xSql & "    and 店舗CD=" & agKigyoTenpoTbl(COL_TENPOCD, apintIdx)
        xSql = xSql & "    and 年月日 between '" & apGatsudoStrDate & "' and '" & apstrDateTo & "')"
    End If

    xSql = xSql & " Where 作成日時='" & apstrSakuseiDate & "'"
    xSql = xSql & "   and SESSIONID='" & apintSessionID & "'"
    xSql = xSql & "   and 企業CD=" & agKigyoTenpoTbl(COL_KIGYOCD, apintIdx)
    xSql = xSql & "   and 店舗CD=" & agKigyoTenpoTbl(COL_TENPOCD, apintIdx)
    '*********************************** add-start Ver002 By 鈴木 日別データ出力に対応
    If apintKikanFlg = 0 Then
        '1日指定時
        xSql = xSql & "   and 対象期間 = '" & Format(apstrDateFr, "yyyy年mm月dd日（aaa）") & "'"
    Else
        xSql = xSql & "   and 対象期間 = '" & Format(apstrDateFr, "yyyy年mm月dd日") & "～" & Format(apstrDateTo, "yyyy年mm月dd日") & "'"
    End If
    '*********************************** add-end   Ver002 By 鈴木
    If cAdoExecSql(xSql, False) = False Then
        Call csPutLog("afUpdChirashi", dbErrDescription, "Err_gap660")
        Exit Function
    End If

    afUpdChirashi = True
    Exit Function
    
Err_Proc:
    If dbErrDescription = "" Then
        dbErrDescription = Err.Description
    End If
    Call csPutLog("afUpdChirashi", dbErrDescription & " 【SQL】" & xSql, "Err_gap660")
End Function


Private Function afUpdYoyaku() As Boolean
'************************************************************************
'*  関数名   : afUpdYoyaku
'*  機能概要 : 予約状況をUpdate
'*  引数　　 : なし
'*  戻り値　 : true:成功 False:失敗
'*  備考     :
'* 更新履歴  : 2007/12/13 Ver 7.12.13 新規作成　 by 大庭
'*           : 2009/06/05 Ver 002     日別データ出力に対応 By 鈴木
'************************************************************************
    Dim xSql As String
    Dim xTemp As String
    Dim xGetsumatsu As String
    Dim xIdx As Integer
    Dim xIdx_S As Integer
    Dim xDataTbl() As String
    Dim xFlg As Integer
    Dim xGokeiCnt As Long
    Dim xGokeiKingaku As Long
    Const CIL_URIAGEBI As Integer = 0
    Const COL_CNT As Integer = 1
    Const COL_KINGAKU As Integer = 2
    
On Error GoTo Err_Proc:
    
    afUpdYoyaku = False
 
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afUpdYoyaku", "予約データ集計", "gap660", CInt(agLogFlg))
    
 
    '終了日から7日目の月度の終了日を求める
    Call csGetGetudoDate(DateAdd("d", 7, apstrDateTo), CInt(apKessanTbl(0, 0)), CInt(apKessanTbl(1, 0)), xTemp, xGetsumatsu)
 
    xSql = "select case when 売上日 >= '" & DateAdd("d", 7, apstrDateTo) & "' "
    xSql = xSql & "     then '月末' else  売上日 end as 売上日,"
    xSql = xSql & "count(*), sum(合計金額) "
    xSql = xSql & "From A_宅配売上伝票HF WITH(NOLOCK) "
    xSql = xSql & "where 企業CD=" & agKigyoTenpoTbl(COL_KIGYOCD, apintIdx)
    xSql = xSql & "  and 店舗CD=" & agKigyoTenpoTbl(COL_TENPOCD, apintIdx)
    xSql = xSql & "  and 売上日 Between '" & DateAdd("d", 1, apstrDateTo) & "' and '" & xGetsumatsu & "'"
    xSql = xSql & "  and 予約区分=1 "
    xSql = xSql & "  and 取消ﾌﾗｸﾞ=0 "
    xSql = xSql & "group by case when 売上日 >= '" & DateAdd("d", 7, apstrDateTo) & "' "
    xSql = xSql & "              then '月末' else  売上日 end "
    xSql = xSql & "order by 売上日 asc "
    
    Select Case cDaoSel2Mem(xSql, xDataTbl)
        Case SQL_SUCCESS    'ﾃﾞｰﾀ有り
            xFlg = 1
        Case SQL_DATA_NONE  'ﾃﾞｰﾀなし
            xFlg = 0
        Case SQL_NG         'ｴﾗｰ
            Call csPutLog("afUpdYoyaku", dbErrDescription, "Err_gap660")
            Exit Function
    End Select
    
    xSql = "Update SVA_営業日報 set "
    
    xIdx_S = 0
    For xIdx = 1 To 6     '1日～6日
        xSql = xSql & "予約状況_" & xIdx & "日_日付='" & Right(DateAdd("d", xIdx, apstrDateTo), 5) & "',"
        If xFlg = 1 Then
            If xIdx_S <= UBound(xDataTbl, 2) Then
                If xDataTbl(CIL_URIAGEBI, xIdx_S) = DateAdd("d", xIdx, apstrDateTo) Then
    
                    xSql = xSql & "予約状況_" & xIdx & "日_件数=" & xDataTbl(COL_CNT, xIdx_S) & ","
                    xSql = xSql & "予約状況_" & xIdx & "日_金額=" & xDataTbl(COL_KINGAKU, xIdx_S) & ","
                    '合計値集計
                    xGokeiCnt = xGokeiCnt + xDataTbl(COL_CNT, xIdx_S)
                    xGokeiKingaku = xGokeiKingaku + xDataTbl(COL_KINGAKU, xIdx_S)
                    xIdx_S = xIdx_S + 1
                End If
            End If
        End If
    Next
    
    xSql = xSql & "予約状況_月末_日付='" & Right(DateAdd("d", 7, apstrDateTo), 5) & "～" & Right(xGetsumatsu, 5) & "'"
    If xFlg = 1 Then
        If xDataTbl(CIL_URIAGEBI, UBound(xDataTbl, 2)) = "月末" Then
             xSql = xSql & ",予約状況_月末_件数=" & xDataTbl(COL_CNT, UBound(xDataTbl, 2))
             xSql = xSql & ",予約状況_月末_金額=" & xDataTbl(COL_KINGAKU, UBound(xDataTbl, 2))
             '合計値集計
             xGokeiCnt = xGokeiCnt + xDataTbl(COL_CNT, UBound(xDataTbl, 2))
             xGokeiKingaku = xGokeiKingaku + xDataTbl(COL_KINGAKU, UBound(xDataTbl, 2))
        End If
    End If
    
    xSql = xSql & ",予約状況_合計_件数=" & xGokeiCnt
    xSql = xSql & ",予約状況_合計_金額=" & xGokeiKingaku
    
    xSql = xSql & " Where 作成日時='" & apstrSakuseiDate & "'"
    xSql = xSql & "   and SESSIONID='" & apintSessionID & "'"
    xSql = xSql & "   and 企業CD=" & agKigyoTenpoTbl(COL_KIGYOCD, apintIdx)
    xSql = xSql & "   and 店舗CD=" & agKigyoTenpoTbl(COL_TENPOCD, apintIdx)
    '*********************************** add-start Ver002 By 鈴木 日別データ出力に対応
    If apintKikanFlg = 0 Then
        '1日指定時
        xSql = xSql & "   and 対象期間 = '" & Format(apstrDateFr, "yyyy年mm月dd日（aaa）") & "'"
    Else
        xSql = xSql & "   and 対象期間 = '" & Format(apstrDateFr, "yyyy年mm月dd日") & "～" & Format(apstrDateTo, "yyyy年mm月dd日") & "'"
    End If
    '*********************************** add-end   Ver002 By 鈴木
    
    If cAdoExecSql(xSql, False) = False Then
        Call csPutLog("afUpdYoyaku", dbErrDescription, "Err_gap660")
        Exit Function
    End If

    afUpdYoyaku = True
    Exit Function
    
Err_Proc:
    If dbErrDescription = "" Then
        dbErrDescription = Err.Description
    End If
    Call csPutLog("afUpdYoyaku", dbErrDescription & " 【SQL】" & xSql, "Err_gap660")
End Function


Private Function afUpdClaim() As Boolean
'************************************************************************
'* 関数名   : afUpdClaim
'* 機能概要 : クレーム情報をUpdate
'* 引数　　 : なし
'* 戻り値　 : true:成功 False:失敗
'* 備考     :
'* 更新履歴 : 2007/12/13 Ver 7.12.13 新規作成　 by 大庭
'*          : 2009/06/05 Ver 002     日別データ出力に対応 By 鈴木
'************************************************************************
    Dim xSql As String
    Dim xIdx As Integer
    Dim xIdx_S As Integer
    Dim xClaimNmTbl() As String
    Dim xDataTbl() As String
    Dim xFlg As Integer
    Const COL_KBN As Integer = 0
    Const COL_CNT As Integer = 1
    
On Error GoTo Err_Proc:
    
    afUpdClaim = False

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afUpdClaim", "クレームデータ集計", "gap660", CInt(agLogFlg))
    

    '全件・対応未完了、Update
    xSql = "Update SVA_営業日報 set "
    xSql = xSql & "ｸﾚｰﾑ情報_全件=全件,"
    xSql = xSql & "ｸﾚｰﾑ情報_対応未完了=未完了 "
    xSql = xSql & "from ("
    xSql = xSql & "  select isnull(sum("
    xSql = xSql & "  case when 日付 between '" & apstrDateFr & "' and '" & apstrDateTo & "'"
    xSql = xSql & "       then 1 else 0 end),0) as 全件,"
    xSql = xSql & "  isnull(sum(case when 対応完了ﾌﾗｸﾞ=0 then 1 else 0 end),0) as 未完了 "
    xSql = xSql & "  From I_ｸﾚｰﾑ履歴 WITH(NOLOCK) "
    xSql = xSql & "  Where 企業CD=" & agKigyoTenpoTbl(COL_KIGYOCD, apintIdx)
    xSql = xSql & "    and 店舗CD=" & agKigyoTenpoTbl(COL_TENPOCD, apintIdx)
    xSql = xSql & "    and 削除日付=''"
    xSql = xSql & ") as WT"
    
    xSql = xSql & " Where 作成日時='" & apstrSakuseiDate & "'"
    xSql = xSql & "   and SESSIONID='" & apintSessionID & "'"
    xSql = xSql & "   and 企業CD=" & agKigyoTenpoTbl(COL_KIGYOCD, apintIdx)
    xSql = xSql & "   and 店舗CD=" & agKigyoTenpoTbl(COL_TENPOCD, apintIdx)
    '*********************************** add-start Ver002 By 鈴木 日別データ出力に対応
    If apintKikanFlg = 0 Then
        '1日指定時
        xSql = xSql & "   and 対象期間 = '" & Format(apstrDateFr, "yyyy年mm月dd日（aaa）") & "'"
    Else
        xSql = xSql & "   and 対象期間 = '" & Format(apstrDateFr, "yyyy年mm月dd日") & "～" & Format(apstrDateTo, "yyyy年mm月dd日") & "'"
    End If
    '*********************************** add-end   Ver002 By 鈴木
    If cAdoExecSql(xSql, False) = False Then
        Call csPutLog("afUpdYoyaku", dbErrDescription, "Err_gap660")
        Exit Function
    End If
    
    'ｸﾚｰﾑ名称取得
    xSql = "select ｸﾚｰﾑ名称 from M_ｸﾚｰﾑ区分 WITH(NOLOCK) "
    xSql = xSql & "Where M_ｸﾚｰﾑ区分.企業CD=" & agKigyoTenpoTbl(COL_KIGYOCD, apintIdx)

    Select Case cDaoSel2Mem(xSql, xClaimNmTbl)
    Case SQL_DATA_NONE  'ﾃﾞｰﾀ無し
        Call csPutLog("afUpdClaim", "M_ｸﾚｰﾑ区分ﾃﾞｰﾀ無し", "Err_gap660")
        Exit Function
    Case SQL_NG
        Call csPutLog("afUpdClaim", dbErrDescription, "Err_gap660")
        Exit Function
    End Select
    
    '各区分別件数取得
    xSql = "select I_ｸﾚｰﾑ区分履歴.ｸﾚｰﾑ区分,count(*)"
    xSql = xSql & " From I_ｸﾚｰﾑ区分履歴 WITH(NOLOCK)"
    xSql = xSql & " Where I_ｸﾚｰﾑ区分履歴.企業CD=" & agKigyoTenpoTbl(COL_KIGYOCD, apintIdx)
    xSql = xSql & "   and I_ｸﾚｰﾑ区分履歴.店舗CD=" & agKigyoTenpoTbl(COL_TENPOCD, apintIdx)
    xSql = xSql & "   and 削除日付=''"
    xSql = xSql & "   and 日付 between '" & apstrDateFr & "' and '" & apstrDateTo & "'"
    xSql = xSql & " group by I_ｸﾚｰﾑ区分履歴.ｸﾚｰﾑ区分"
    xSql = xSql & " order by I_ｸﾚｰﾑ区分履歴.ｸﾚｰﾑ区分"
    
    Select Case cDaoSel2Mem(xSql, xDataTbl)
    Case SQL_SUCCESS
        xFlg = 1
    Case SQL_DATA_NONE  'ﾃﾞｰﾀ無し
        xFlg = 0
    Case SQL_NG         'ｴﾗｰ
        Call csPutLog("afUpdClaim", dbErrDescription, "Err_gap660")
        Exit Function
    End Select
    
    xSql = "Update SVA_営業日報 set "
    xIdx_S = 0
    For xIdx = 1 To 6
        'ｸﾚｰﾑ名称
        If xIdx = 1 Then
            xSql = xSql & " ｸﾚｰﾑ情報" & xIdx & "_名称='" & xClaimNmTbl(0, xIdx - 1) & "'"
        Else
            xSql = xSql & ",ｸﾚｰﾑ情報" & xIdx & "_名称='" & xClaimNmTbl(0, xIdx - 1) & "'"
        End If
        '件数
        If xFlg = 1 Then
            If xIdx_S <= UBound(xDataTbl, 2) Then
                If xDataTbl(COL_KBN, xIdx_S) = xIdx Then
                    xSql = xSql & ",ｸﾚｰﾑ情報" & xIdx & "_件数=" & xDataTbl(COL_CNT, xIdx_S)
                    xIdx_S = xIdx_S + 1
                End If
            End If
        End If
    Next
    
    xSql = xSql & " Where 作成日時='" & apstrSakuseiDate & "'"
    xSql = xSql & "   and SESSIONID='" & apintSessionID & "'"
    xSql = xSql & "   and 企業CD=" & agKigyoTenpoTbl(COL_KIGYOCD, apintIdx)
    xSql = xSql & "   and 店舗CD=" & agKigyoTenpoTbl(COL_TENPOCD, apintIdx)
    '*********************************** add-start Ver002 By 鈴木 日別データ出力に対応
    If apintKikanFlg = 0 Then
        '1日指定時
        xSql = xSql & "   and 対象期間 = '" & Format(apstrDateFr, "yyyy年mm月dd日（aaa）") & "'"
    Else
        xSql = xSql & "   and 対象期間 = '" & Format(apstrDateFr, "yyyy年mm月dd日") & "～" & Format(apstrDateTo, "yyyy年mm月dd日") & "'"
    End If
    '*********************************** add-end   Ver002 By 鈴木
    If cAdoExecSql(xSql, False) = False Then
        Call csPutLog("afUpdClaim", dbErrDescription, "Err_gap660")
        Exit Function
    End If
    

    afUpdClaim = True
    Exit Function
    
Err_Proc:
    If dbErrDescription = "" Then
        dbErrDescription = Err.Description
    End If
    Call csPutLog("afUpdClaim", dbErrDescription & " 【SQL】" & xSql, "Err_gap660")
End Function


Private Function afUpdTPoint() As Boolean
'************************************************************************
'* 関数名   : afUpdTPoint
'* 機能概要 : Tﾎﾟｲﾝﾄ情報をUpdate
'* 引数　　 : なし
'* 戻り値　 : true:成功 False:失敗
'* 備考     :
'* 更新履歴 : Rev 12.12.3 新規作成 by 高木
'************************************************************************
    Dim xSql As String
    Dim xIdx As Integer
    Dim xValue() As String
    Dim xShiharaiNmTbl() As String
    
On Error GoTo Err_Proc:
    
    afUpdTPoint = False

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afUpdTPoint", "Tﾎﾟｲﾝﾄデータ集計", "gap660", CInt(agLogFlg))
    

    '■件数、金額をUpdate
    xSql = ""
    xSql = xSql & " Update SVA_営業日報 set"
    xSql = xSql & "     SVA_営業日報.Tﾎﾟｲﾝﾄ1詳細_件数 = A_宅配支払明細F.Tﾎﾟｲﾝﾄ1詳細_件数,"
    xSql = xSql & "     SVA_営業日報.Tﾎﾟｲﾝﾄ1詳細_金額 = A_宅配支払明細F.Tﾎﾟｲﾝﾄ1詳細_金額,"
    xSql = xSql & "     SVA_営業日報.Tﾎﾟｲﾝﾄ2詳細_件数 = A_宅配支払明細F.Tﾎﾟｲﾝﾄ2詳細_件数,"
    xSql = xSql & "     SVA_営業日報.Tﾎﾟｲﾝﾄ2詳細_金額 = A_宅配支払明細F.Tﾎﾟｲﾝﾄ2詳細_金額,"
    xSql = xSql & "     SVA_営業日報.Tﾎﾟｲﾝﾄ3詳細_件数 = A_宅配支払明細F.Tﾎﾟｲﾝﾄ3詳細_件数,"
    xSql = xSql & "     SVA_営業日報.Tﾎﾟｲﾝﾄ3詳細_金額 = A_宅配支払明細F.Tﾎﾟｲﾝﾄ3詳細_金額"
    xSql = xSql & " from ("
    xSql = xSql & "     SELECT  SUM(CASE WHEN ISNULL(支払金額2, 0) > 0 THEN 1 ELSE 0 END) Tﾎﾟｲﾝﾄ1詳細_件数,"
    xSql = xSql & "             ISNULL(SUM(支払金額2), 0) Tﾎﾟｲﾝﾄ1詳細_金額,"
    xSql = xSql & "             SUM(CASE WHEN ISNULL(支払金額3, 0) > 0 THEN 1 ELSE 0 END) Tﾎﾟｲﾝﾄ2詳細_件数,"
    xSql = xSql & "             ISNULL(SUM(支払金額3), 0) Tﾎﾟｲﾝﾄ2詳細_金額,"
    xSql = xSql & "             SUM(CASE WHEN ISNULL(支払金額4, 0) > 0 THEN 1 ELSE 0 END) Tﾎﾟｲﾝﾄ3詳細_件数,"
    xSql = xSql & "             ISNULL(SUM(支払金額4), 0) Tﾎﾟｲﾝﾄ3詳細_金額"
    xSql = xSql & "     FROM A_宅配支払明細F WITH(NOLOCK)"
    xSql = xSql & "     Where   企業CD=" & agKigyoTenpoTbl(COL_KIGYOCD, apintIdx)
    xSql = xSql & "         and 店舗CD=" & agKigyoTenpoTbl(COL_TENPOCD, apintIdx)
    xSql = xSql & "         and 売上日 between '" & apstrDateFr & "' and '" & apstrDateTo & "'"
    xSql = xSql & ") A_宅配支払明細F"
    
    xSql = xSql & " where SVA_営業日報.作成日時='" & apstrSakuseiDate & "'"
    xSql = xSql & "   and SVA_営業日報.SESSIONID='" & apintSessionID & "'"
    xSql = xSql & "   and SVA_営業日報.企業CD=" & agKigyoTenpoTbl(COL_KIGYOCD, apintIdx)
    xSql = xSql & "   and SVA_営業日報.店舗CD=" & agKigyoTenpoTbl(COL_TENPOCD, apintIdx)
    '-- 日別データ出力に対応
    If apintKikanFlg = 0 Then
        '1日指定時
        xSql = xSql & "   and SVA_営業日報.対象期間 = '" & Format(apstrDateFr, "yyyy年mm月dd日（aaa）") & "'"
    Else
        xSql = xSql & "   and SVA_営業日報.対象期間 = '" & Format(apstrDateFr, "yyyy年mm月dd日") & "～" & Format(apstrDateTo, "yyyy年mm月dd日") & "'"
    End If
    If cAdoExecSql(xSql, False) = False Then
        Call csPutLog("afUpdTPoint", dbErrDescription, "Err_gap660")
        Exit Function
    End If
    
    
    '■支払名称取得
    For xIdx = 2 To 4
        xSql = ""
        xSql = xSql & " select 支払略称 from M_宅配支払区分 WITH(NOLOCK) "
        xSql = xSql & " Where 企業CD=" & agKigyoTenpoTbl(COL_KIGYOCD, apintIdx)
        xSql = xSql & "   and 店舗CD=(select top 1 店舗CD from M_宅配支払区分 WITH(NOLOCK) "
        xSql = xSql & "                 where 企業CD = " & agKigyoTenpoTbl(COL_KIGYOCD, apintIdx)
        xSql = xSql & "                   and 店舗CD in (0, " & agKigyoTenpoTbl(COL_TENPOCD, apintIdx) & ") "
        xSql = xSql & "                 order by 店舗CD desc) "
        xSql = xSql & "   and 支払CD = " & xIdx
        xSql = xSql & " order by 企業CD, 店舗CD, 支払CD"
    
        Select Case cDaoSel2Mem(xSql, xValue)
        Case SQL_NG
            Call csPutLog("afUpdTPoint", dbErrDescription, "Err_gap660")
            Exit Function
        Case SQL_DATA_NONE
            '-- ﾃﾞｰﾀ無し⇒ﾃﾞﾌｫﾙﾄ値ｾｯﾄ
            ReDim Preserve xShiharaiNmTbl(0, xIdx)
            xShiharaiNmTbl(0, xIdx) = "－"
''            xShiharaiNmTbl(0, xIdx) = "Tﾎﾟｲﾝﾄ" & xIdx - 1
        Case Else '-- SQL_SUCCESS
            ReDim Preserve xShiharaiNmTbl(0, xIdx)
            xShiharaiNmTbl(0, xIdx) = xValue(0, 0)
        End Select
    Next
    
    '■支払名称をUpdate
    xSql = "Update SVA_営業日報 set "
    For xIdx = 1 To 3
        If xIdx > 1 Then xSql = xSql & ","
        xSql = xSql & " Tﾎﾟｲﾝﾄ" & xIdx & "詳細_名称 = '" & xShiharaiNmTbl(0, xIdx + 1) & "'"
    Next
    xSql = xSql & " Where 作成日時='" & apstrSakuseiDate & "'"
    xSql = xSql & "   and SESSIONID='" & apintSessionID & "'"
    xSql = xSql & "   and 企業CD=" & agKigyoTenpoTbl(COL_KIGYOCD, apintIdx)
    xSql = xSql & "   and 店舗CD=" & agKigyoTenpoTbl(COL_TENPOCD, apintIdx)
    '-- 日別データ出力に対応
    If apintKikanFlg = 0 Then
        '1日指定時
        xSql = xSql & "   and 対象期間 = '" & Format(apstrDateFr, "yyyy年mm月dd日（aaa）") & "'"
    Else
        xSql = xSql & "   and 対象期間 = '" & Format(apstrDateFr, "yyyy年mm月dd日") & "～" & Format(apstrDateTo, "yyyy年mm月dd日") & "'"
    End If
    
    If cAdoExecSql(xSql, False) = False Then
        Call csPutLog("afUpdTPoint", dbErrDescription, "Err_gap660")
        Exit Function
    End If


    afUpdTPoint = True
    Exit Function
    
Err_Proc:
    If dbErrDescription = "" Then
        dbErrDescription = Err.Description
    End If
    Call csPutLog("afUpdTPoint", dbErrDescription & " 【SQL】" & xSql, "Err_gap660")
End Function


Private Function afUpdComment() As Boolean
'************************************************************************
'* 関数名   : afUpdComment
'* 機能概要 : 担当者コメントUpdate
'* 引数　　 : なし
'* 戻り値　 : true:成功 False:失敗
'* 備考     :
'* 更新履歴 : 2007/12/13 Ver 7.12.13 新規作成　 by 大庭
'*          : 2009/06/05 Ver 002     日別データ出力に対応 By 鈴木
'************************************************************************
    Dim xSql As String
    
On Error GoTo Err_Proc:
    
    afUpdComment = False

    xSql = "Update SVA_営業日報 set "
    xSql = xSql & " 担当者コメント=("
    xSql = xSql & " select ｺﾒﾝﾄ from A_日次締F WITH(NOLOCK) "
    xSql = xSql & " where 企業CD=" & agKigyoTenpoTbl(COL_KIGYOCD, apintIdx)
    xSql = xSql & "   and 店舗CD=" & agKigyoTenpoTbl(COL_TENPOCD, apintIdx)
    xSql = xSql & "   and 売上日= '" & apstrDateFr & "')"
    xSql = xSql & " Where 作成日時='" & apstrSakuseiDate & "'"
    xSql = xSql & "   and SESSIONID='" & apintSessionID & "'"
    xSql = xSql & "   and 企業CD=" & agKigyoTenpoTbl(COL_KIGYOCD, apintIdx)
    xSql = xSql & "   and 店舗CD=" & agKigyoTenpoTbl(COL_TENPOCD, apintIdx)
    '*********************************** add-start Ver002 By 鈴木 日別データ出力に対応
    If apintKikanFlg = 0 Then
        '1日指定時
        xSql = xSql & "   and 対象期間 = '" & Format(apstrDateFr, "yyyy年mm月dd日（aaa）") & "'"
    Else
        xSql = xSql & "   and 対象期間 = '" & Format(apstrDateFr, "yyyy年mm月dd日") & "～" & Format(apstrDateTo, "yyyy年mm月dd日") & "'"
    End If
    '*********************************** add-end   Ver002 By 鈴木
    If cAdoExecSql(xSql, False) = False Then
        Call csPutLog("afUpdComment", dbErrDescription, "Err_gap660")
        Exit Function
    End If
    
    afUpdComment = True
    Exit Function
    
Err_Proc:
    If dbErrDescription = "" Then
        dbErrDescription = Err.Description
    End If
    Call csPutLog("afUpdComment", dbErrDescription & " 【SQL】" & xSql, "Err_gap660")
End Function


Private Function afUpdStatus(xFlg As Integer, xPercent As Integer) As Boolean
'************************************************************************
'* 関数名   : afUpdStatus
'* 機能概要 : 処理ステータス登録/更新
'* 引数　　 : xFlg:処理フラグ(0:登録 1:更新) xData:処理率
'* 戻り値　 : true:成功 False:失敗
'* 備考     :
'* 更新履歴 : 2007/12/13 Ver 7.12.13 新規作成　 by 大庭
'************************************************************************
    Dim xSql As String

On Error GoTo Error_Proc
    
    afUpdStatus = False
    
    If xFlg = 0 Then
        xSql = " INSERT INTO W_処理状況 "
        xSql = xSql & " (SESSIONID,作成日時,処理率) "
        xSql = xSql & " VALUES( "
        xSql = xSql & " '" & apintSessionID & "'"
        xSql = xSql & ",'" & apstrSakuseiDate & "'"
        xSql = xSql & "," & xPercent & ")"
    Else
        xSql = "UPDATE W_処理状況 SET"
        xSql = xSql & " 処理率 =" & xPercent
        xSql = xSql & " WHERE SESSIONID = '" & apintSessionID & "'"
        xSql = xSql & " AND 作成日時 = '" & apstrSakuseiDate & "'"
    End If
    
    If Not (cAdoExecSql(xSql, False)) Then GoTo Error_Proc
    
    afUpdStatus = True
    Exit Function

Error_Proc:
    If dbErrDescription = "" Then
        dbErrDescription = Err.Description
    End If
    Call csPutLog("afUpdStatus", dbErrDescription & " 【SQL】" & xSql, "Err_gap660")
End Function
