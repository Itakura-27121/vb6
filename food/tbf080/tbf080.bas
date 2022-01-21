Attribute VB_Name = "tbf080"
Option Explicit

Private Const KINTAI_TEKIYO_WEK = 0
Private Const KINTAI_TEKIYO_SAT = 1
Private Const KINTAI_TEKIYO_SUN = 2
Private Const KINTAI_TEKIYO_SP1 = 3
Private Const KINTAI_TEKIYO_SP2 = 4
Private Const KINTAI_TEKIYO_SP3 = 5


Private apTranFlg       As Boolean  'ﾄﾗﾝｻﾞｸｼｮﾝﾌﾗｸﾞ (false:ﾄﾗﾝｻﾞｸｼｮﾝ無,true:ﾄﾗﾝｻﾞｸｼｮﾝ中)
Private apstrCommand    As String   '引継データ
Private aplngKigyoCd    As Currency '企業CD
Private apintKbn        As Integer  '区分(0:社員 1:PA)
Private apstrShime      As String   '締年月度
Private apstrSday       As String   '締年月度開始日
Private apstrEday       As String   '締年月度終了日
Private apstrUser       As String   'ユーザID
Private apstrFCKigyo    As String   'FC企業
Private apAspitType     As Integer  '起動元判断フラグ
Private apSysDate       As String
Private agstrSakuseiYMD As String
Private agstrSessionID  As String

'--- ▼ （Rev 12.01.06）
Private apintSyoriFlg           As Integer  '--- 処理ﾌﾗｸﾞ（0:締処理、1:締解除処理）
Private apintAllTenpoFlg        As Integer  '--- 対象店舗ﾌﾗｸﾞ（0:全店舗、1:店舗一部）
Private apstrKitenbi            As String   '--- 基点日
Private apintFcKbn              As Integer  '--- FC区分（0：通常機能、1：FCｼﾞｰ機能）
Private apstrTenpoData()        As String   '--- 対象店舗ﾃﾞｰﾀ
Private apstrTenpoList          As String   '--- 対象店舗ﾘｽﾄ（ｶﾝﾏ区切り）
Private asptrSyainHistData()    As String   '--- M_月度別社員履歴ﾃﾞｰﾀ
'--- ▲ （Rev 12.01.06）

Private agintError      As Integer  'エラーコード
Private agLogFlg        As String   'ﾛｸﾞ吐出しﾌﾗｸﾞ(INIより取得)

Dim agTankaTime()       As String   '単価時間テーブル
Dim agintTankaTimeCnt   As Long
Dim agStrKihonTanka()   As String
Dim xCalendarFlg        As Integer
Dim xTekiyo(5)          As String
Sub Main()
'************************************************************************
'*  関数名　　: Main()
'*  機能概要　: メイン処理
'*  引数　　　: 無
'*  戻り値　　:
'*  備考      :【ﾊﾞｯﾁ処理結果CD】コードの下1桁で締処理/締解除処理かの判断を行う
'*              コードの下1桁=0 [締処理]
'*              コードの下1桁=1 [締解除処理]
'*  更新履歴　: 2011/05/09 Ver 001 版数を001とする by 神田
'*          　: Rev 12.01.06 新勤怠管理対応 by 高木
'*          　: Rev 14.11.26 勤怠シフト改善(4次)対応 by 安田
'*            : Rev 15.8.31  №15_035 店舗ごとに部署作成・時間表記対応 by 福岡
'*            : Rev 15.11.9  B_勤怠締集計F 人件費繰上り調整(不具合対応) by tamura
'*            : Rev 15.12.03 №15_053 勤怠強制更新対応 by 豊永
'*            : Rev 16.5.11  [B_勤怠締集計F]更新時に勤怠基本マスタの人件費端数を加味するよう修正(保守対応) by 森川
'*            : Rev 17.08.02 【保守対応】勤怠締SQLタイムアウト時に正常終了される現象の暫定対応（タイムアウト秒数変更） by 末永
'*            : Rev 22.1.18  【保守対応】シフト管理表示用社員CD使用可能対応リリース後対応 by tamura
'**************************************************************************
    

Dim xPath       As String
Dim xSql        As String
Dim xIdx        As Integer
Dim xZenYear    As String
Dim xTaisyoTenpo() As String        '締対象店舗

Dim xTempTbl()  As String
    
On Error GoTo Error_Proc

    apstrCommand = Command
    apTranFlg = False
    
    '①▼INIﾌｧｲﾙより必要項目取得▼▼▼▼▼
    agLogFlg = Trim(INIGetSettingString("LOG", "tbf080", CurDir & "\CONST.INI"))
    If agLogFlg = "" Then agLogFlg = "0"

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("Main", "処理開始", "tbf080", CInt(agLogFlg))

    '** 引数の設定 ******************************
    aplngKigyoCd = CLng(Mid(apstrCommand, 2, 8))
    apintKbn = CInt(Mid(apstrCommand, 10, 1))
    apstrShime = CStr(Mid(apstrCommand, 11, 7))
    apstrSday = CStr(Mid(apstrCommand, 18, 10))
    apstrEday = CStr(Mid(apstrCommand, 28, 10))
    apstrUser = CStr(Trim(Mid(apstrCommand, 38, 8)))
    apAspitType = CInt(Mid(apstrCommand, 46, 1))
    agstrSakuseiYMD = CStr(Trim(Mid(apstrCommand, 47, 19)))
    agstrSessionID = CStr(Trim(Mid(apstrCommand, 66, 21)))
    '--- ▼ 引数【処理ﾌﾗｸﾞ】追加（Rev 12.01.06）
    apintSyoriFlg = CStr(Trim(Mid(apstrCommand, 87, 1)))
    apstrKitenbi = CStr(Trim(Mid(apstrCommand, 88, 10)))
    apstrFCKigyo = CStr(Trim(Mid(apstrCommand, 98, Len(apstrCommand) - 88)))
    '--- ▲ （Rev 12.01.06）

    apSysDate = Format(Now, "yyyy/mm/dd hh:nn:ss")

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("Main", "引数取得:" & apstrCommand, "tbf080", CInt(agLogFlg))
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("Main", "締対象企業【" & aplngKigyoCd & "】年月【" & apstrShime & " 社員区分" & apintKbn & "】", "tbf080", CInt(agLogFlg))
    
    '②▼ﾃﾞｰﾀﾍﾞｰｽ接続▼▼▼▼▼
    If Not (cfConnectDatabase2(apAspitType)) Then
        Call csPutLog("cfConnectDatabase2", "ﾃﾞｰﾀﾍﾞｰｽ接続ｴﾗｰ", "Err_tbf080")
        Exit Sub
    End If
    
    '--- ▼ （Rev 12.01.06）
    '■対象店舗ﾃﾞｰﾀ取得
    If Not (afGetTenpoList()) Then
        If apintSyoriFlg = 0 Then
            agintError = 990 '--- 締処理
        Else
            agintError = 991 '--- 締解除処理
        End If
        Call afShimeEnd
        Exit Sub
    End If
    
    If apintSyoriFlg = 1 Then
    '--- 締解除処理
        
        xSql = ""
        
        '--- ■⑪社員ﾏｽﾀ履歴ﾁｪｯｸ
         If Not (afDataCheck_Kaizyo(xSql)) Then
            Call afShimeEnd
            Exit Sub
        End If
       
        adoConn.BeginTrans
        apTranFlg = True
       
        '--- ■⑫勤怠締集計ﾌｧｲﾙの削除
        If Not (afDelKintaiShimeSum(xSql)) Then
            agintError = 991
            Call afShimeEnd
            Exit Sub
        End If
        
        '--- ■⑬締年月戻し処理
        If Not (afReturnKintaiShime()) Then
            agintError = 991
            Call afShimeEnd
            Exit Sub
        End If

        '--- ■⑭M_社員の更新処理（社員ﾏｽﾀ履歴よりﾃﾞｰﾀを戻す）
        If Not (afReturnSyainMst()) Then
            agintError = 991
            Call afShimeEnd
            Exit Sub
        Else
            If agintError = 31 Then
                Call afShimeEnd
            End If
        End If
        
        adoConn.CommitTrans     'ｺﾐｯﾄ
    
    Else
    '--- 締処理
        
        '③▼勤怠データ/応援データ/勤怠エラーデータチェック/勤怠締チェック▼▼▼▼▼
        If afDataCheck() = False Then
            Call afShimeEnd
            Exit Sub
        End If
        
        '--- 処理対象店舗があるか
        If apstrTenpoList = "" Then
        '--- なし
            Exit Sub
        Else
        '--- あり
            'WTB_勤怠適用日数削除
            xSql = " DELETE FROM WTB_勤怠適用日数"
            xSql = xSql & " WHERE SessionID='" & agstrSessionID & "'"
            xSql = xSql & "   AND 作成日時='" & agstrSakuseiYMD & "'"
            
            If cAdoExecSql(xSql, False) = False Then
                Call csPutLog("Main", dbErrDescription & " 【SQL】" & xSql, "Err_tbf080")
                agintError = 990
                Call afShimeEnd
                Exit Sub
            End If
    
            '④▼WTB_勤怠適用の登録▼▼▼▼▼
            If Not (afCalendarSet()) Then
                agintError = 990
                Call afShimeEnd
                Exit Sub
            End If
        End If
        
        
        '⑤▼WTB_勤怠を作成▼▼▼▼▼
        If afInsertKintai() = False Then
            agintError = 990
            Call afShimeEnd
            Exit Sub
        End If
       
        '⑥▼勤怠締集計F更新▼▼▼▼▼
        adoConn.BeginTrans
        apTranFlg = True
        
        xZenYear = Format(DateAdd("m", -1, apstrShime & "/01"), "yyyy/mm")
    
        xSql = " INSERT INTO B_勤怠締集計F ("
        xSql = xSql & " 企業CD,適用区分,年月,社員CD,社員区分,氏名,"
        For xIdx = 0 To 10
            xSql = xSql & " 区分" & xIdx & "件数,"
        Next
        For xIdx = 0 To 10
            xSql = xSql & " 区分" & xIdx & "時間,"
        Next
        xSql = xSql & " 実労働時間,"
        For xIdx = 1 To 4
            xSql = xSql & " 単価" & xIdx & "時間,"
        Next
        For xIdx = 1 To 4
            xSql = xSql & " 単価" & xIdx & "金額,"
        Next
        xSql = xSql & " 残業金額,"
        For xIdx = 1 To 3
            xSql = xSql & " 休憩" & xIdx & "時間,"
        Next
        xSql = xSql & " 残業時間,普通残業時間,"
        For xIdx = 1 To 4
            xSql = xSql & " 単価" & xIdx & "残業時間,"
        Next
        xSql = xSql & " 深夜時間,深夜残業時間,休出残業時間,早出時間,"
        xSql = xSql & " 遅刻時間,早退時間,人件費,人件費累計,基本単価,"
        For xIdx = 1 To 4
            xSql = xSql & " 単価" & xIdx & ","
        Next
        xSql = xSql & " 新単価開始日,新基本単価,"
        For xIdx = 1 To 4
            xSql = xSql & " 新単価" & xIdx & ","
        Next
        For xIdx = 1 To 3
            xSql = xSql & " ｶｳﾝﾄ" & xIdx & ","
        Next
        For xIdx = 1 To 3
            xSql = xSql & " ｶｳﾝﾄ金額" & xIdx & ","
        Next
        xSql = xSql & " 交通費,"
        '--- ▼ 項目追加（Rev 12.01.06）
        xSql = xSql & " 応援元交通費,"
        xSql = xSql & " 応援先交通費,"
        '--- ▲ （Rev 12.01.06）
        xSql = xSql & " ﾏｽﾀ日給,ﾏｽﾀ新日給,"
        xSql = xSql & " ﾏｽﾀ基本単価,"
        xSql = xSql & " ﾏｽﾀ新基本単価,"
        xSql = xSql & " ﾏｽﾀ単価UP適用区分,"
        xSql = xSql & " ﾏｽﾀ新単価UP適用区分,"
        For xIdx = 1 To 4
            xSql = xSql & " ﾏｽﾀ単価" & xIdx & ","
            xSql = xSql & " ﾏｽﾀ新単価" & xIdx & ","
        Next
        xSql = xSql & " 年変形月労働時間_勤怠,年変形月労働時間_労基限度,"
        xSql = xSql & " ﾕｰｻﾞID,更新日付"
        xSql = xSql & " )"
        'SELECT
        xSql = xSql & " SELECT"
        xSql = xSql & " WTB_勤怠.企業CD"
        xSql = xSql & ",WTB_勤怠.適用区分"
        xSql = xSql & ",'" & apstrShime & "'"
        xSql = xSql & ",WTB_勤怠.社員CD"
        xSql = xSql & ",WTB_勤怠.社員区分,WTB_勤怠.氏名"
        xSql = xSql & ",Sum(CASE WHEN 勤務区分=0 THEN 1 ELSE 0 END ) 通常"
        xSql = xSql & ",Sum(CASE WHEN 勤務区分=1 THEN 1 ELSE 0 END ) 休出"
        xSql = xSql & ",Sum(CASE WHEN 勤務区分=2 THEN 1 ELSE 0 END ) 公休"
        xSql = xSql & ",Sum(CASE WHEN 勤務区分=3 THEN 1 ELSE 0 END ) 有給"
        xSql = xSql & ",Sum(CASE WHEN 勤務区分=4 THEN 1 ELSE 0 END ) 代休"
        xSql = xSql & ",Sum(CASE WHEN 勤務区分=5 THEN 1 ELSE 0 END ) 欠勤"
        xSql = xSql & ",Sum(CASE WHEN 勤務区分=6 THEN 1 ELSE 0 END ) 忌引"
        xSql = xSql & ",Sum(CASE WHEN 勤務区分=7 THEN 1 ELSE 0 END ) 区分7"
        xSql = xSql & ",Sum(CASE WHEN 勤務区分=8 THEN 1 ELSE 0 END ) 区分8"
        xSql = xSql & ",Sum(CASE WHEN 勤務区分=9 THEN 1 ELSE 0 END ) 区分9"
        xSql = xSql & ",Sum(CASE WHEN 勤務区分=10 THEN 1 ELSE 0 END ) 区分10"
        xSql = xSql & ",Sum(CASE WHEN 勤務区分=0 THEN 実労働時間 ELSE 0 END )"
        xSql = xSql & ",Sum(CASE WHEN 勤務区分=1 THEN 実労働時間 ELSE 0 END )"
        xSql = xSql & ",Sum(CASE WHEN 勤務区分=2 THEN 実労働時間 ELSE 0 END )"
        xSql = xSql & ",Sum(CASE WHEN 勤務区分=3 THEN 実労働時間 ELSE 0 END )"
        xSql = xSql & ",Sum(CASE WHEN 勤務区分=4 THEN 実労働時間 ELSE 0 END )"
        xSql = xSql & ",Sum(CASE WHEN 勤務区分=5 THEN 実労働時間 ELSE 0 END )"
        xSql = xSql & ",Sum(CASE WHEN 勤務区分=6 THEN 実労働時間 ELSE 0 END )"
        xSql = xSql & ",Sum(CASE WHEN 勤務区分=7 THEN 実労働時間 ELSE 0 END )"
        xSql = xSql & ",Sum(CASE WHEN 勤務区分=8 THEN 実労働時間 ELSE 0 END )"
        xSql = xSql & ",Sum(CASE WHEN 勤務区分=9 THEN 実労働時間 ELSE 0 END )"
        xSql = xSql & ",Sum(CASE WHEN 勤務区分=10 THEN 実労働時間 ELSE 0 END )"
        xSql = xSql & ",Sum(実労働時間) 実労働時間"
        xSql = xSql & ",Sum(単価1時間) 単価1時間"
        xSql = xSql & ",Sum(単価2時間) 単価2時間"
        xSql = xSql & ",Sum(単価3時間) 単価3時間"
        xSql = xSql & ",Sum(単価4時間) 単価4時間"
       
'2014/07/29 yamauchi変更 START
'        xSql = xSql & ",Sum(単価1時間*WTB_勤怠.単価1) 単価1金額"
'        xSql = xSql & ",Sum(単価2時間*WTB_勤怠.単価2) 単価2金額"
'        xSql = xSql & ",Sum(単価3時間*WTB_勤怠.単価3) 単価3金額"
'        xSql = xSql & ",Sum(単価4時間*WTB_勤怠.単価4) 単価4金額"
        
        xSql = xSql & ",Sum(CASE WHEN WTB_勤怠.新単価開始日<=WTB_勤怠.年月日 THEN 単価1時間*WTB_勤怠.新単価1 ELSE 単価1時間*WTB_勤怠.現単価1 END) 単価1金額"
        xSql = xSql & ",Sum(CASE WHEN WTB_勤怠.新単価開始日<=WTB_勤怠.年月日 THEN 単価2時間*WTB_勤怠.新単価2 ELSE 単価2時間*WTB_勤怠.現単価2 END) 単価2金額"
        xSql = xSql & ",Sum(CASE WHEN WTB_勤怠.新単価開始日<=WTB_勤怠.年月日 THEN 単価3時間*WTB_勤怠.新単価3 ELSE 単価3時間*WTB_勤怠.現単価3 END) 単価3金額"
        xSql = xSql & ",Sum(CASE WHEN WTB_勤怠.新単価開始日<=WTB_勤怠.年月日 THEN 単価4時間*WTB_勤怠.新単価4 ELSE 単価4時間*WTB_勤怠.現単価4 END) 単価4金額"

'2014/07/29 yamauchi変更 END

        xSql = xSql & ",Sum(残業時間*残業単価) 残業金額"
        xSql = xSql & ",Sum(休憩1時間) 休憩1時間"
        xSql = xSql & ",Sum(休憩2時間) 休憩2時間"
        xSql = xSql & ",Sum(休憩3時間) 休憩3時間"
        xSql = xSql & ",Sum(残業時間) 残業時間"
        xSql = xSql & ",Sum(普通残業時間) 普通残業時間"
        xSql = xSql & ",Sum(単価1残業時間) 単価1残業時間"
        xSql = xSql & ",Sum(単価2残業時間) 単価2残業時間"
        xSql = xSql & ",Sum(単価3残業時間) 単価3残業時間"
        xSql = xSql & ",Sum(単価4残業時間) 単価4残業時間"
        xSql = xSql & ",Sum(深夜時間) 深夜時間"
        xSql = xSql & ",Sum(深夜残業時間) 深夜残業時間"
        xSql = xSql & ",Sum(休出残業時間) 休出残業時間"
        xSql = xSql & ",Sum(早出時間) 早出時間"
        xSql = xSql & ",Sum(WTB_勤怠.遅刻時間) 遅刻時間"
        xSql = xSql & ",Sum(WTB_勤怠.早退時間) 早退時間"
        '人件費：勤怠基本マスタの設定値で端数処理を行う（人件費まるめ区分が「月で丸める」の場合のみ。「日でまるめる」の場合は[WTB_勤怠]登録時に丸め済）
        xSql = xSql & ",CASE WHEN M_勤怠基本.人件費まるめ区分 = 0 THEN Sum(人件費)"
        xSql = xSql & "      ELSE CASE M_勤怠基本.金額計算端数"
        xSql = xSql & "         WHEN 0 THEN CEILING ( Sum(人件費) )"
        xSql = xSql & "         WHEN 1 THEN FLOOR ( Sum(人件費) )"
        xSql = xSql & "         WHEN 2 THEN ROUND ( Sum(人件費), 0)"
        xSql = xSql & "      END"
        xSql = xSql & " END 人件費"
        xSql = xSql & ",CASE WHEN M_勤怠基本.人件費まるめ区分 = 0 THEN Sum(人件費)"
        xSql = xSql & "      ELSE CASE M_勤怠基本.金額計算端数"
        xSql = xSql & "         WHEN 0 THEN CEILING ( Sum(人件費) )"
        xSql = xSql & "         WHEN 1 THEN FLOOR ( Sum(人件費) )"
        xSql = xSql & "         WHEN 2 THEN ROUND ( Sum(人件費), 0)"
        xSql = xSql & "      END"
        xSql = xSql & " END"
        xSql = xSql & " + CASE WHEN '" & Right(apstrShime, 2) & "' <> CASE WHEN WTB_勤怠.社員区分 = 0"
        xSql = xSql & "                                                    THEN RIGHT('00' + CONVERT(Varchar,M_勤怠基本.人件費累計開始日),2)"
        xSql = xSql & "                                                    ELSE RIGHT('00' + CONVERT(Varchar,M_勤怠基本.人件費累計開始日PA),2) END "
        xSql = xSql & "        THEN IsNull(W_前月迄累計.人件費累計,0) "
        xSql = xSql & "        ELSE 0"
        xSql = xSql & "        END 人件費累計"
        
        xSql = xSql & ",AVG(WTB_勤怠.現基本単価)"
        xSql = xSql & ",AVG(WTB_勤怠.現単価1),AVG(WTB_勤怠.現単価2),AVG(WTB_勤怠.現単価3),AVG(WTB_勤怠.現単価4)"
        xSql = xSql & ",WTB_勤怠.新単価開始日,AVG(WTB_勤怠.新基本単価)"
        xSql = xSql & ",AVG(WTB_勤怠.新単価1),AVG(WTB_勤怠.新単価2),AVG(WTB_勤怠.新単価3),AVG(WTB_勤怠.新単価4)"
        xSql = xSql & ",Sum(ｶｳﾝﾄ1) ｶｳﾝﾄ1"
        xSql = xSql & ",Sum(ｶｳﾝﾄ2) ｶｳﾝﾄ2"
        xSql = xSql & ",Sum(ｶｳﾝﾄ3) ｶｳﾝﾄ3"
        xSql = xSql & ",Sum(WTB_勤怠.ｶｳﾝﾄ金額1) ｶｳﾝﾄ金額1"
        xSql = xSql & ",Sum(WTB_勤怠.ｶｳﾝﾄ金額2) ｶｳﾝﾄ金額2"
        xSql = xSql & ",Sum(WTB_勤怠.ｶｳﾝﾄ金額3) ｶｳﾝﾄ金額3"
        xSql = xSql & ",Sum(WTB_勤怠.交通費) 交通費"
        '--- ▼ 項目追加（Rev 12.01.06）
        xSql = xSql & " ,Sum(WTB_勤怠.応援元交通費) 応援元交通費"
        xSql = xSql & " ,Sum(WTB_勤怠.応援先交通費) 応援先交通費"
        '--- ▲ （Rev 12.01.06）
        xSql = xSql & ",M_社員.日給"
        xSql = xSql & ",M_社員.新日給"
        xSql = xSql & ",M_社員.基本単価,M_社員.新基本単価"
        xSql = xSql & ",M_社員.単価UP適用区分,M_社員.新単価UP適用区分"
        xSql = xSql & ",M_社員.単価1,M_社員.新単価1"
        xSql = xSql & ",M_社員.単価2,M_社員.新単価2"
        xSql = xSql & ",M_社員.単価3,M_社員.新単価3"
        xSql = xSql & ",M_社員.単価4,M_社員.新単価4"
        If apintKbn = 0 Then '社員
            xSql = xSql & " ,CASE WHEN ISNULL(M_社員.労働時間警告管理設定CD, -1) <> -1 "
            xSql = xSql & "       THEN ISNULL(M_企業年変形月労働時間.勤怠_社員労働時間,0) "
            xSql = xSql & "       ELSE ISNULL(企業年変形月労働時間.勤怠_社員労働時間, 0) END"
            xSql = xSql & " ,CASE WHEN ISNULL(M_社員.労働時間警告管理設定CD, -1) <> -1 "
            xSql = xSql & "       THEN ISNULL(M_企業年変形月労働時間.労基限度_社員労働時間,0) "
            xSql = xSql & "       ELSE ISNULL(企業年変形月労働時間.労基限度_社員労働時間, 0) END"
        Else 'PA
            xSql = xSql & " ,CASE WHEN ISNULL(M_社員.労働時間警告管理設定CD, -1) <> -1 "
            xSql = xSql & "       THEN CASE WHEN M_企業年変形月労働時間.留学生ﾌﾗｸﾞ = 1 "
            xSql = xSql & "                      THEN ISNULL(M_企業年変形月労働時間.勤怠_社員労働時間,0) "
            xSql = xSql & "                      ELSE ISNULL(M_企業年変形月労働時間.勤怠_PA労働時間,0) END"
            xSql = xSql & "       ELSE CASE WHEN 企業年変形月労働時間.留学生ﾌﾗｸﾞ = 1 "
            xSql = xSql & "                       THEN ISNULL(企業年変形月労働時間.勤怠_社員労働時間,0) "
            xSql = xSql & "                       ELSE ISNULL(企業年変形月労働時間.勤怠_PA労働時間,0) END "
            xSql = xSql & "       END "
            xSql = xSql & " ,CASE WHEN ISNULL(M_社員.労働時間警告管理設定CD, -1) <> -1 "
            xSql = xSql & "       THEN CASE WHEN M_企業年変形月労働時間.留学生ﾌﾗｸﾞ = 1 "
            xSql = xSql & "                      THEN ISNULL(M_企業年変形月労働時間.労基限度_社員労働時間,0) "
            xSql = xSql & "                      ELSE ISNULL(M_企業年変形月労働時間.労基限度_PA労働時間,0) END"
            xSql = xSql & "       ELSE CASE WHEN 企業年変形月労働時間.留学生ﾌﾗｸﾞ = 1 "
            xSql = xSql & "                       THEN ISNULL(企業年変形月労働時間.労基限度_社員労働時間, 0) "
            xSql = xSql & "                       ELSE ISNULL(企業年変形月労働時間.労基限度_PA労働時間,0) END "
            xSql = xSql & "       END "
        End If
        xSql = xSql & ",'" & apstrUser & "'"
        xSql = xSql & ",'" & apSysDate & "'"
        'FROM
        xSql = xSql & " FROM (SELECT * "
        xSql = xSql & "         FROM WTB_勤怠"
        xSql = xSql & "        WHERE WTB_勤怠.企業CD=" & aplngKigyoCd
        xSql = xSql & "          AND (WTB_勤怠.年月日 BETWEEN '" & apstrSday & "' AND '" & apstrEday & "' OR WTB_勤怠.年月日='')"
        xSql = xSql & "          AND WTB_勤怠.SESSIONID='" & agstrSessionID & "'"
        xSql = xSql & "          AND WTB_勤怠.作成日時='" & agstrSakuseiYMD & "'"
'2012/05/29 退社判断を月度開始で判断するように修正 -- s
        'xSql = xSql & "          AND WTB_勤怠.退社年月日>='" & apstrEday & "'"
        xSql = xSql & "          AND WTB_勤怠.退社年月日>='" & apstrSday & "'"
'2012/05/29 退社判断を月度開始で判断するように修正 -- s
        xSql = xSql & "      ) AS WTB_勤怠 "
        'JOIN
        xSql = xSql & " LEFT JOIN"
        xSql = xSql & "     (SELECT B_勤怠締集計F.企業CD,B_勤怠締集計F.社員CD,B_勤怠締集計F.適用区分,B_勤怠締集計F.人件費累計"
        xSql = xSql & "        FROM B_勤怠締集計F"
        xSql = xSql & "       WHERE B_勤怠締集計F.企業CD=" & aplngKigyoCd
        xSql = xSql & "         AND B_勤怠締集計F.年月= '" & xZenYear & "'"
        xSql = xSql & "    ) W_前月迄累計"
        xSql = xSql & "   ON WTB_勤怠.企業CD=W_前月迄累計.企業CD"
        xSql = xSql & "  AND WTB_勤怠.社員CD=W_前月迄累計.社員CD"
        xSql = xSql & "  AND WTB_勤怠.適用区分=W_前月迄累計.適用区分"
        'JOIN
        xSql = xSql & " LEFT JOIN (SELECT 企業CD,社員CD,SUM(件数) 実績件数"
        xSql = xSql & "              FROM (SELECT * "
        xSql = xSql & "                      FROM WTB_勤怠"
        xSql = xSql & "                     WHERE WTB_勤怠.企業CD=" & aplngKigyoCd
        xSql = xSql & "                       AND WTB_勤怠.SESSIONID='" & agstrSessionID & "'"
        xSql = xSql & "                       AND WTB_勤怠.作成日時='" & agstrSakuseiYMD & "'"
        xSql = xSql & "                   ) AS WTB_勤怠 "
        xSql = xSql & "             WHERE 企業CD=" & aplngKigyoCd
        xSql = xSql & "               AND 年月日 BETWEEN '" & apstrSday & "' AND '" & apstrEday & "'"
        xSql = xSql & "             GROUP BY 企業CD,社員CD"
        xSql = xSql & "           ) WB_実績"
        xSql = xSql & "   ON WTB_勤怠.企業CD=WB_実績.企業CD"
        xSql = xSql & "  AND WTB_勤怠.社員CD=WB_実績.社員CD"
        'JOIN
        xSql = xSql & " LEFT JOIN (SELECT 企業CD,社員CD"
        xSql = xSql & "             FROM B_勤怠締集計F"
        xSql = xSql & "            WHERE B_勤怠締集計F.企業CD=" & aplngKigyoCd
        xSql = xSql & "              AND B_勤怠締集計F.年月='" & apstrShime & "'"
        xSql = xSql & "           ) W_今月集計"
        xSql = xSql & "   ON WTB_勤怠.企業CD=W_今月集計.企業CD"
        xSql = xSql & "  AND WTB_勤怠.社員CD=W_今月集計.社員CD"
        'JOIN
        xSql = xSql & " LEFT JOIN M_社員"
        xSql = xSql & "   ON WTB_勤怠.企業CD=M_社員.企業CD"
        xSql = xSql & "  AND WTB_勤怠.社員CD=M_社員.社員CD"
        'JOIN
        xSql = xSql & " LEFT JOIN VM_店舗別勤怠設定"
        xSql = xSql & "        ON VM_店舗別勤怠設定.企業CD = M_社員.企業CD "
        xSql = xSql & "       AND VM_店舗別勤怠設定.店舗CD = CASE WHEN ISNULL(M_社員.新店舗開始日,'9999/99/99') >= '" & apstrEday & "'"
        xSql = xSql & "                                           THEN M_社員.店舗CD ELSE M_社員.新店舗CD END"
        'JOIN
        xSql = xSql & "  LEFT JOIN M_勤怠基本"
        xSql = xSql & "         ON VM_店舗別勤怠設定.参照企業CD=M_勤怠基本.企業CD"
        'JOIN
        xSql = xSql & " LEFT JOIN M_店舗 "
        xSql = xSql & "         ON VM_店舗別勤怠設定.企業CD= M_店舗.企業CD"
        xSql = xSql & "        AND VM_店舗別勤怠設定.店舗CD= M_店舗.店舗CD"
        'JOIN
        xSql = xSql & " LEFT JOIN M_企業変形"
        xSql = xSql & "        ON WTB_勤怠.企業CD = M_企業変形.企業CD"
       'JOIN
        xSql = xSql & "  LEFT JOIN M_企業年変形月労働時間 "
        xSql = xSql & "         ON VM_店舗別勤怠設定.参照企業CD = M_企業年変形月労働時間.企業CD "
        xSql = xSql & "        AND M_社員.労働時間警告管理設定CD = M_企業年変形月労働時間.変形詳細ﾊﾟﾀｰﾝCD "
        xSql = xSql & "        AND M_企業年変形月労働時間.留学生ﾌﾗｸﾞ = CASE WHEN M_企業変形.留学生管理区分 IN ( M_社員.管理区分,M_社員.管理区分2,M_社員.管理区分3)"
        xSql = xSql & "                                                          AND M_企業変形.留学生管理区分<>0"
        xSql = xSql & "                                                          THEN 1 ELSE 0 END"
        xSql = xSql & "        AND M_企業年変形月労働時間.年度 = CASE WHEN EXISTS("
        xSql = xSql & "                                                         SELECT M_企業年変形月労働時間.企業CD"
        xSql = xSql & "                                                         FROM   M_企業年変形月労働時間"
        xSql = xSql & "                                                         WHERE  M_企業年変形月労働時間.企業CD = VM_店舗別勤怠設定.参照企業CD"
        xSql = xSql & "                                                           AND  M_企業年変形月労働時間.変形詳細ﾊﾟﾀｰﾝCD =  M_社員.労働時間警告管理設定CD"
        xSql = xSql & "                                                           AND  M_企業年変形月労働時間.年度 = '" & Left(apstrShime, 4) & "'"
        xSql = xSql & "                                                           AND  M_企業年変形月労働時間.留学生ﾌﾗｸﾞ = CASE WHEN M_企業変形.留学生管理区分 IN ( M_社員.管理区分,M_社員.管理区分2,M_社員.管理区分3)"
        xSql = xSql & "                                                           AND M_企業変形.留学生管理区分<>0"
        xSql = xSql & "                                                           THEN 1 ELSE 0 END"
        xSql = xSql & "                                                         )"
        xSql = xSql & "                                                THEN '" & Left(apstrShime, 4) & "' ELSE '0' END"
        xSql = xSql & "        AND M_企業年変形月労働時間.月 = '" & Right(apstrShime, 2) & "'"
        xSql = xSql & "        AND M_企業変形.変形労働 = 3 "
        'JOIN
        xSql = xSql & " LEFT JOIN ("
        xSql = xSql & "           SELECT M_企業年変形月労働時間.企業CD"
        xSql = xSql & "                 ,M_企業変形詳細ﾊﾟﾀｰﾝ選択.業態CD"
        xSql = xSql & "                 ,M_企業変形詳細ﾊﾟﾀｰﾝ選択.店舗CD "
        xSql = xSql & "                 ,M_企業変形詳細ﾊﾟﾀｰﾝ選択.設定企業CD"
        xSql = xSql & "                 ,M_企業変形詳細ﾊﾟﾀｰﾝ選択.変形詳細ﾊﾟﾀｰﾝCD 変形詳細ﾊﾟﾀｰﾝCD_選択 "
        xSql = xSql & "                 ,M_企業年変形月労働時間.変形詳細ﾊﾟﾀｰﾝCD"
        xSql = xSql & "                 ,M_企業年変形月労働時間.年度"
        xSql = xSql & "                 ,M_企業年変形月労働時間.月"
        xSql = xSql & "                 ,M_企業年変形月労働時間.留学生ﾌﾗｸﾞ"
        xSql = xSql & "                 ,M_企業年変形月労働時間.勤怠_社員労働時間"
        xSql = xSql & "                 ,M_企業年変形月労働時間.労基限度_社員労働時間"
        xSql = xSql & "                 ,M_企業年変形月労働時間.勤怠_PA労働時間"
        xSql = xSql & "                 ,M_企業年変形月労働時間.労基限度_PA労働時間"
        xSql = xSql & "            FROM M_企業年変形月労働時間 "
        xSql = xSql & "            LEFT JOIN M_企業変形詳細ﾊﾟﾀｰﾝ選択 "
        xSql = xSql & "                   ON M_企業変形詳細ﾊﾟﾀｰﾝ選択.設定企業CD = M_企業年変形月労働時間.企業CD "
        xSql = xSql & "                  AND M_企業変形詳細ﾊﾟﾀｰﾝ選択.変形詳細ﾊﾟﾀｰﾝCD = M_企業年変形月労働時間.変形詳細ﾊﾟﾀｰﾝCD "
        xSql = xSql & "          ) 企業年変形月労働時間 "
        xSql = xSql & "        ON VM_店舗別勤怠設定.参照企業CD         = 企業年変形月労働時間.企業CD"
        xSql = xSql & "       AND 企業年変形月労働時間.留学生ﾌﾗｸﾞ = CASE WHEN M_企業変形.留学生管理区分 IN ( M_社員.管理区分,M_社員.管理区分2,M_社員.管理区分3)"
        xSql = xSql & "                                                            AND M_企業変形.留学生管理区分<>0"
        xSql = xSql & "                                                       THEN 1 ELSE 0 END"
        xSql = xSql & "       AND ISNULL(企業年変形月労働時間.店舗CD,0) = CASE WHEN EXISTS( "
        xSql = xSql & "                                                   SELECT M_企業変形詳細ﾊﾟﾀｰﾝ選択.企業CD "
        xSql = xSql & "                                                   FROM   M_企業変形詳細ﾊﾟﾀｰﾝ選択 "
        xSql = xSql & "                                                   INNER JOIN M_企業年変形月労働時間 "
        xSql = xSql & "                                                          ON M_企業変形詳細ﾊﾟﾀｰﾝ選択.設定企業CD = M_企業年変形月労働時間.企業CD "
        xSql = xSql & "                                                         AND M_企業変形詳細ﾊﾟﾀｰﾝ選択.変形詳細ﾊﾟﾀｰﾝCD = M_企業年変形月労働時間.変形詳細ﾊﾟﾀｰﾝCD "
        xSql = xSql & "                                                   WHERE M_企業変形詳細ﾊﾟﾀｰﾝ選択.業態CD = 0 "
        xSql = xSql & "                                                     AND M_企業変形詳細ﾊﾟﾀｰﾝ選択.店舗CD = VM_店舗別勤怠設定.店舗CD"
        xSql = xSql & "                                                     AND M_企業変形詳細ﾊﾟﾀｰﾝ選択.設定企業CD = VM_店舗別勤怠設定.参照企業CD "
        xSql = xSql & "                                                   ) "
        xSql = xSql & "                                             THEN VM_店舗別勤怠設定.店舗CD ELSE 0 END "
        xSql = xSql & "       AND ISNULL(企業年変形月労働時間.業態CD,0) = CASE WHEN NOT EXISTS( "
        xSql = xSql & "                                                   SELECT M_企業変形詳細ﾊﾟﾀｰﾝ選択.企業CD "
        xSql = xSql & "                                                   FROM   M_企業変形詳細ﾊﾟﾀｰﾝ選択 "
        xSql = xSql & "                                                   INNER JOIN M_企業年変形月労働時間 "
        xSql = xSql & "                                                          ON M_企業変形詳細ﾊﾟﾀｰﾝ選択.設定企業CD = M_企業年変形月労働時間.企業CD "
        xSql = xSql & "                                                         AND M_企業変形詳細ﾊﾟﾀｰﾝ選択.変形詳細ﾊﾟﾀｰﾝCD = M_企業年変形月労働時間.変形詳細ﾊﾟﾀｰﾝCD "
        xSql = xSql & "                                                   WHERE M_企業変形詳細ﾊﾟﾀｰﾝ選択.業態CD = 0 "
        xSql = xSql & "                                                     AND M_企業変形詳細ﾊﾟﾀｰﾝ選択.店舗CD = VM_店舗別勤怠設定.店舗CD"
        xSql = xSql & "                                                     AND M_企業変形詳細ﾊﾟﾀｰﾝ選択.設定企業CD = VM_店舗別勤怠設定.参照企業CD "
        xSql = xSql & "                                                   ) "
        xSql = xSql & "                                               AND EXISTS( "
        xSql = xSql & "                                                   SELECT M_企業変形詳細ﾊﾟﾀｰﾝ選択.企業CD "
        xSql = xSql & "                                                   FROM   M_企業変形詳細ﾊﾟﾀｰﾝ選択 "
        xSql = xSql & "                                                   INNER JOIN M_企業年変形月労働時間 "
        xSql = xSql & "                                                          ON M_企業変形詳細ﾊﾟﾀｰﾝ選択.設定企業CD = M_企業年変形月労働時間.企業CD "
        xSql = xSql & "                                                         AND M_企業変形詳細ﾊﾟﾀｰﾝ選択.変形詳細ﾊﾟﾀｰﾝCD = M_企業年変形月労働時間.変形詳細ﾊﾟﾀｰﾝCD "
        xSql = xSql & "                                                  WHERE M_企業変形詳細ﾊﾟﾀｰﾝ選択.店舗CD = 0 "
        xSql = xSql & "                                                    AND M_企業変形詳細ﾊﾟﾀｰﾝ選択.業態CD = M_店舗.業態CD"
        xSql = xSql & "                                                    AND M_企業変形詳細ﾊﾟﾀｰﾝ選択.設定企業CD = VM_店舗別勤怠設定.参照企業CD "
        xSql = xSql & "                                                  ) "
        xSql = xSql & "                                              THEN M_店舗.業態CD ELSE 0 END "
        xSql = xSql & "     AND 企業年変形月労働時間.年度 = CASE WHEN EXISTS("
        xSql = xSql & "                                               SELECT M_企業年変形月労働時間.企業CD"
        xSql = xSql & "                                               FROM   M_企業年変形月労働時間"
        xSql = xSql & "                                               WHERE  M_企業年変形月労働時間.企業CD = VM_店舗別勤怠設定.参照企業CD"
        xSql = xSql & "                                                 AND  M_企業年変形月労働時間.変形詳細ﾊﾟﾀｰﾝCD = 企業年変形月労働時間.変形詳細ﾊﾟﾀｰﾝCD"
        xSql = xSql & "                                                 AND  M_企業年変形月労働時間.年度 = '" & Left(apstrShime, 4) & "'"
        xSql = xSql & "                                                 AND  M_企業年変形月労働時間.留学生ﾌﾗｸﾞ = 企業年変形月労働時間.留学生ﾌﾗｸﾞ"
        xSql = xSql & "                                                )"
        xSql = xSql & "                                               THEN '" & Left(apstrShime, 4) & "' ELSE '0' END"
        xSql = xSql & "     AND 企業年変形月労働時間.月 = '" & Right(apstrShime, 2) & "'"
        xSql = xSql & "     AND M_企業変形.変形労働 = 3 "
        xSql = xSql & "     AND 企業年変形月労働時間.変形詳細ﾊﾟﾀｰﾝCD = ISNULL(企業年変形月労働時間.変形詳細ﾊﾟﾀｰﾝCD_選択,0)"
        
        'WHERE
        xSql = xSql & " WHERE WTB_勤怠.企業CD=" & aplngKigyoCd
        xSql = xSql & "   AND (WTB_勤怠.年月日 BETWEEN '" & apstrSday & "' AND '" & apstrEday & "' OR WTB_勤怠.年月日='')"
        xSql = xSql & "   AND WTB_勤怠.SESSIONID='" & agstrSessionID & "'"
        xSql = xSql & "   AND WTB_勤怠.作成日時='" & agstrSakuseiYMD & "'"
        xSql = xSql & "   AND (W_前月迄累計.企業CD Is Not Null OR WB_実績.実績件数>0)"
'2012/05/29 退社判断を月度開始で判断するように修正 -- s
        'xSql = xSql & "   AND WTB_勤怠.退社年月日>='" & apstrEday & "'"
        xSql = xSql & "   AND WTB_勤怠.退社年月日>='" & apstrSday & "'"
'2012/05/29 退社判断を月度開始で判断するように修正 -- e
        xSql = xSql & "   AND W_今月集計.社員CD Is Null"
        'GROUP BY
        xSql = xSql & " GROUP BY WTB_勤怠.企業CD,WTB_勤怠.社員CD"
        xSql = xSql & "         ,WTB_勤怠.適用区分"
        xSql = xSql & "         ,WTB_勤怠.社員区分,WTB_勤怠.氏名,WTB_勤怠.入社年月日,WTB_勤怠.退社年月日"
        xSql = xSql & "         ,WTB_勤怠.新単価開始日"
        xSql = xSql & "         ,W_前月迄累計.人件費累計"
        xSql = xSql & "         ,M_社員.日給"
        xSql = xSql & "         ,M_社員.新日給"
        xSql = xSql & "         ,M_社員.基本単価,M_社員.新基本単価"
        xSql = xSql & "         ,M_社員.単価UP適用区分,M_社員.新単価UP適用区分"
        xSql = xSql & "         ,M_社員.単価1,M_社員.新単価1"
        xSql = xSql & "         ,M_社員.単価2,M_社員.新単価2"
        xSql = xSql & "         ,M_社員.単価3,M_社員.新単価3"
        xSql = xSql & "         ,M_社員.単価4,M_社員.新単価4"
        xSql = xSql & "         ,M_勤怠基本.人件費まるめ区分"
        xSql = xSql & "         ,M_勤怠基本.金額計算端数"
        xSql = xSql & "         ,M_勤怠基本.人件費累計開始日"
        xSql = xSql & "         ,M_勤怠基本.人件費累計開始日PA"
        xSql = xSql & "         ,M_社員.労働時間警告管理設定CD"
        xSql = xSql & "         ,企業年変形月労働時間.留学生ﾌﾗｸﾞ  "
        xSql = xSql & "         ,企業年変形月労働時間.勤怠_社員労働時間"
        xSql = xSql & "         ,企業年変形月労働時間.勤怠_PA労働時間"
        xSql = xSql & "         ,企業年変形月労働時間.労基限度_社員労働時間"
        xSql = xSql & "         ,企業年変形月労働時間.労基限度_PA労働時間"
        xSql = xSql & "         ,M_企業年変形月労働時間.留学生ﾌﾗｸﾞ  "
        xSql = xSql & "         ,M_企業年変形月労働時間.勤怠_社員労働時間 "
        xSql = xSql & "         ,M_企業年変形月労働時間.勤怠_PA労働時間 "
        xSql = xSql & "         ,M_企業年変形月労働時間.労基限度_社員労働時間 "
        xSql = xSql & "         ,M_企業年変形月労働時間.労基限度_PA労働時間 "
        
        'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
        Call csPutLog("Main", "B_勤怠集計F作成", "tbf080", CInt(agLogFlg))
        
         'SQL実行
        adoConn.CommandTimeout = 60
        adoConn.Execute xSql
        
        '⑥-2▼勤怠締集計F更新(人件費繰上り調整)▼▼▼▼▼
        If afKintaiShukeiJinkenhiKuriagariTyosei() = False Then
            agintError = 990
            Call afShimeEnd
            Exit Sub
        End If
        
    
        '⑦▼社員マスタの履歴登録(M_月度別社員履歴の登録)▼▼▼▼▼
        If afShainRireki() = False Then
            agintError = 990
            Call afShimeEnd
            Exit Sub
        End If
    
        '⑧▼従業員マスタ単価ずらし(M_社員の更新)▼▼▼▼▼
        If afShainUpdate() = False Then
            agintError = 990
            Call afShimeEnd
            Exit Sub
        End If
    
        '⑨▼締処理の終了処理▼▼▼▼▼
        If afShimeEnd() = False Then Exit Sub
        
        'B_勤怠締Fの整理
        If afShimeArrange() = False Then Exit Sub
                
        adoConn.CommitTrans     'ｺﾐｯﾄ
                
    End If
    '--- ▲ （Rev 12.01.06）

    apTranFlg = False
    Call cfCloseDatabase
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("Main", "処理終了", "tbf080", CInt(agLogFlg))
    
Exit Sub

'異常時処理
Error_Proc:
    If apTranFlg Then
        adoConn.RollbackTrans
        apTranFlg = False
    End If
    
    '--- エラー検知
    Call cInsertErrorInfo(Err.Number, Err.Description, Err.Source, "Main", aplngKigyoCd, apstrUser, , , , agstrSessionID, "TBF080")
    
    If dbErrDescription = "" Then
        dbErrDescription = Err.Description
    End If
    If agintError = 0 Then
        Call csPutLog("Main", dbErrDescription & " 【SQL】" & xSql, "Err_tbf080")
    End If
    If apintSyoriFlg = 1 Then
    '--- 締解除処理
        agintError = 991
    Else
    '--- 締処理
        agintError = 990
    End If
    Call afShimeEnd
    Call asErrorSet(dbErrDescription)
    On Error GoTo 0
    Call cfCloseDatabase
End Sub

Function afShimeArrange() As Boolean
'************************************************************************
'*  関数名　　: afShimeArrange()
'*  版数　　　: 001
'*  機能概要　: B_勤怠締Fの整理
'*  引数　　　: 無し
'*  戻り値　　: True:成功 / False:失敗
'*  備考　　　: 企業で締めた場合、全店舗データを削除
'*  　　　　　: 店舗で締めた場合、全店舗分締められた時、企業データを作成し、店舗データは削除
'*  更新履歴　: 2011/05/09 Ver 001 版数を001とする by 神田
'*          　: Rev 12.01.06 新勤怠管理対応 by 高木
'*            : Rev 15.12.03 №15_053 勤怠強制更新対応 by 豊永
'************************************************************************
Dim xSql  As String
Dim xTempTbl()  As String
Dim xTempCnt  As Long

On Error GoTo ErrorHandler

    afShimeArrange = False

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afShimeArrange", "勤怠締F整理", "tbf080", CInt(agLogFlg))
            
    '--- ▼ 新勤怠管理対応（Rev 12.01.06）
    If apintAllTenpoFlg = 0 Then
    '--- 対象店舗が【全店舗】の場合
        xSql = ""
        xSql = xSql & " SELECT"
        xSql = xSql & "     'X'"
        xSql = xSql & " FROM"
        xSql = xSql & "     B_勤怠締F"
        xSql = xSql & " WHERE"
        xSql = xSql & "         B_勤怠締F.企業CD = " & aplngKigyoCd
        xSql = xSql & "     AND B_勤怠締F.店舗CD = 0"
        xSql = xSql & "     AND NOT"
        xSql = xSql & "         (B_勤怠締F.締年月度 = '" & apstrShime & "'"
        xSql = xSql & "          AND"
        xSql = xSql & "          B_勤怠締F.締年月度PA = '" & apstrShime & "'"
        xSql = xSql & "         )"
    Else
        '---    全店舗分の勤怠締ﾌｧｲﾙがあるかを確認（締単位共通）
        xSql = ""
        xSql = xSql & " SELECT"
        xSql = xSql & "     WK_店舗.店舗CD"
        xSql = xSql & " FROM"
        xSql = xSql & "     ("
        xSql = xSql & "         SELECT"
        xSql = xSql & "             表示企業CD AS 企業CD"
        xSql = xSql & "             ,表示店舗CD AS 店舗CD"
        xSql = xSql & "         FROM"
        xSql = xSql & "             MT_店舗選択表示"
        xSql = xSql & "         WHERE"
        xSql = xSql & "                 ﾛｸﾞｵﾝ企業CD = " & aplngKigyoCd
        xSql = xSql & "             AND 表示切替日 >= '" & apstrKitenbi & "'"
        xSql = xSql & "     )"
        xSql = xSql & "     WK_店舗"
        xSql = xSql & " WHERE"
        xSql = xSql & "     NOT EXISTS"
        xSql = xSql & "     ("
        xSql = xSql & "      SELECT"
        xSql = xSql & "          'X'"
        xSql = xSql & "      FROM"
        xSql = xSql & "          B_勤怠締F"
        xSql = xSql & "      WHERE"
        xSql = xSql & "              B_勤怠締F.企業CD = WK_店舗.企業CD"
        xSql = xSql & "          AND B_勤怠締F.店舗CD = WK_店舗.店舗CD"
        xSql = xSql & "          AND B_勤怠締F.締年月度 = '" & apstrShime & "'"
        xSql = xSql & "          AND B_勤怠締F.締年月度PA = '" & apstrShime & "'"
        xSql = xSql & "     )"
    End If
    
    Select Case cDaoSel2Mem(xSql, xTempTbl, xTempCnt)
    Case SQL_NG 'エラー
        Call asErrorSet(Replace(dbErrDescription, "'", ""))
        Exit Function
    Case SQL_SUCCESS
        '--- 勤怠締ﾌｧｲﾙがない（未締）店舗がある場合、今回対象店舗分の勤怠締ﾌｧｲﾙを更新
    
        xSql = "UPDATE B_勤怠締F SET "
        xSql = xSql & "処理中ﾌﾗｸﾞ = (CASE WHEN " & apintKbn & " = 1 THEN 処理中ﾌﾗｸﾞ ELSE 0 END),"
        xSql = xSql & "処理中ﾌﾗｸﾞPA = (CASE WHEN " & apintKbn & " = 0 THEN 処理中ﾌﾗｸﾞPA ELSE 0 END),"
        xSql = xSql & "結果CD = (CASE WHEN " & apintKbn & " = 1 THEN 結果CD ELSE " & agintError & " END),"
        xSql = xSql & "結果CDPA = (CASE WHEN " & apintKbn & " = 0 THEN 結果CDPA ELSE " & agintError & " END),"
        xSql = xSql & "ﾕｰｻﾞID = '" & apstrUser & "',"
        xSql = xSql & "更新日付 = '" & apSysDate & "' "
        xSql = xSql & "WHERE 企業CD = " & aplngKigyoCd
        
        If apstrFCKigyo = "" Then '企業の場合
            If apstrTenpoList <> "" Then
                 xSql = xSql & " AND 店舗CD IN (" & apstrTenpoList & ")"
            End If
        
        Else    '直営/ＦＣ、FCｼﾞｰ機能
            xSql = xSql & "   AND 店舗CD IN (SELECT 店舗CD FROM M_店舗"
            xSql = xSql & "                     WHERE M_店舗.企業CD=" & aplngKigyoCd
            xSql = xSql & "                     AND M_店舗.FCｵｰﾅｰ企業CD IN(" & apstrFCKigyo & ")"
            If apstrTenpoList <> "" Then
                xSql = xSql & "                 AND 店舗CD IN (" & apstrTenpoList & ")"
            End If
            xSql = xSql & "                 )"
    
        End If
        
    Case SQL_DATA_NONE
        '--- 全店舗締完了　店舗CD=0ﾃﾞｰﾀを作成
        
        'B_勤怠削除
        xSql = " DELETE FROM B_勤怠締F WHERE 企業CD=" & aplngKigyoCd
        
        If cAdoExecSql(xSql, False) = False Then GoTo ErrorHandler
        
        'B_勤怠追加
        xSql = " INSERT INTO B_勤怠締F("
        xSql = xSql & " 企業CD,"
        xSql = xSql & " 店舗CD,"
        xSql = xSql & " 締年月度,"
        xSql = xSql & " 締年月度PA,"
        xSql = xSql & " 処理中ﾌﾗｸﾞ,"
        xSql = xSql & " 処理中ﾌﾗｸﾞPA,"
        xSql = xSql & " 結果CD,"
        xSql = xSql & " 結果CDPA,"
        xSql = xSql & " ﾕｰｻﾞID,更新日付"
        xSql = xSql & " ) VALUES ("
        xSql = xSql & aplngKigyoCd
        xSql = xSql & ",0"
        xSql = xSql & ",'" & apstrShime & "'"
        xSql = xSql & ",'" & apstrShime & "'"
        xSql = xSql & ",0" '(CASE WHEN " & apintKbn & " = 1 THEN " & xTempTbl(3, 0) & " ELSE 0 END)"
        xSql = xSql & ",0" '(CASE WHEN " & apintKbn & " = 0 THEN " & xTempTbl(4, 0) & " ELSE 0 END)"
        xSql = xSql & ",0" '(CASE WHEN " & apintKbn & " = 1 THEN " & xTempTbl(5, 0) & " ELSE " & agintError & " END)"
        xSql = xSql & ",0" '(CASE WHEN " & apintKbn & " = 0 THEN " & xTempTbl(6, 0) & " ELSE " & agintError & " END)"
        xSql = xSql & ",'" & apstrUser & "'"
        xSql = xSql & ",'" & apSysDate & "')"
            
    End Select
    '--- ▲ （Rev 12.01.06）
            
    If cAdoExecSql(xSql, False) = False Then GoTo ErrorHandler

    afShimeArrange = True

    Exit Function
'*------------------*
'*   異常終了処理   *
'*------------------*
ErrorHandler:
    If apTranFlg Then
        adoConn.RollbackTrans
        apTranFlg = False
    End If
    
    '--- エラー検知
    Call cInsertErrorInfo(Err.Number, Err.Description, Err.Source, "afShimeArrange", aplngKigyoCd, apstrUser, , , , agstrSessionID, "TBF080")
    
    If dbErrDescription = "" Then
        dbErrDescription = Err.Description
    End If
    Call csPutLog("afShimeArrange", dbErrDescription, "Err_tbf080")
    On Error GoTo 0
End Function

Function afShimeEnd() As Boolean
'************************************************************************
'*  関数名　　: afShimeEnd()
'*  版数　　　: 001
'*  機能概要　: 締処理の終了処理
'*  引数　　　: 無し
'*  戻り値　　: True:成功 / False:失敗
'*  備考　　　: 締解除処理で呼ばれる場合はエラーの場合
'*  更新履歴　: 2011/05/09 Ver 001 版数を001とする by 神田
'*          　: Rev 12.01.06 新勤怠管理対応 by 高木
'*            : Rev 15.12.03 №15_053 勤怠強制更新対応 by 豊永
'************************************************************************
Dim xSql  As String
  
On Error GoTo ErrorHandler
 
    afShimeEnd = False
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afShimeEnd", "締処理終了", "tbf080", CInt(agLogFlg))
    
    '締処理の終了処理
    xSql = "UPDATE B_勤怠締F SET "
    
    '--- 締解除の場合はｴﾗｰｺｰﾄﾞが31以外に月度を更新する（ｴﾗｰｺｰﾄﾞ=31は締解除処理済みのため）
    If agintError = 0 Or (apintSyoriFlg = 1 And agintError <> 31) Then
        xSql = xSql & " 締年月度 = (CASE WHEN " & apintKbn & "= 1 THEN 締年月度 ELSE '" & apstrShime & "' END)"
        xSql = xSql & ",締年月度PA = (CASE WHEN " & apintKbn & "= 0 THEN 締年月度PA ELSE '" & apstrShime & "' END),"
    End If
    xSql = xSql & " 処理中ﾌﾗｸﾞ = (CASE WHEN " & apintKbn & " = 1 THEN 処理中ﾌﾗｸﾞ ELSE 0 END)"
    xSql = xSql & ",処理中ﾌﾗｸﾞPA = (CASE WHEN " & apintKbn & " = 0 THEN 処理中ﾌﾗｸﾞPA ELSE 0 END)"
    xSql = xSql & ",結果CD = (CASE WHEN " & apintKbn & " = 1 THEN 結果CD ELSE " & agintError & " END)"
    xSql = xSql & ",結果CDPA = (CASE WHEN " & apintKbn & " = 0 THEN 結果CDPA ELSE " & agintError & " END)"
    xSql = xSql & ",ﾕｰｻﾞID = '" & apstrUser & "'"
    xSql = xSql & ",更新日付 = '" & apSysDate & "' "
    xSql = xSql & " WHERE 企業CD = " & aplngKigyoCd
    '∞∞∞∞∞∞ FC企業あり↓ ∞∞∞∞∞∞
    If apstrFCKigyo <> "" Then
        xSql = xSql & "   AND 店舗CD IN (SELECT 店舗CD FROM M_店舗"
        xSql = xSql & "                   WHERE M_店舗.企業CD=" & aplngKigyoCd
        xSql = xSql & "                     AND M_店舗.FCｵｰﾅｰ企業CD IN(" & apstrFCKigyo & ")"
        '--- ▼ ﾁｪｯｸ対象の店舗を取得（Rev 12.01.06）
        If apstrTenpoList <> "" Then
            xSql = xSql & "   AND 店舗CD IN (" & apstrTenpoList & ")"
        End If
        '--- ▲ （Rev 12.01.06）
        xSql = xSql & "                 )"
    
    '--- ▼ ﾁｪｯｸ対象の店舗を取得（Rev 12.01.06）
    Else
        '--- 対象店舗が全店舗でない場合
        If apintAllTenpoFlg = 1 And apstrTenpoList <> "" Then
            xSql = xSql & "   AND 店舗CD IN (" & apstrTenpoList & ")"
        End If
    '--- ▲ （Rev 12.01.06）
    End If
    '∞∞∞∞∞∞ FC企業あり↑ ∞∞∞∞∞∞
    
    If cAdoExecSql(xSql, False) = False Then GoTo ErrorHandler

    afShimeEnd = True

    Exit Function
'*------------------*
'*   異常終了処理   *
'*------------------*
ErrorHandler:
    If apTranFlg Then
        adoConn.RollbackTrans
        apTranFlg = False
    End If
    
    '--- エラー検知
    Call cInsertErrorInfo(Err.Number, Err.Description, Err.Source, "afShimeEnd", aplngKigyoCd, apstrUser, , , , agstrSessionID, "TBF080")
    
    If dbErrDescription = "" Then
        dbErrDescription = Err.Description
    End If
    Call csPutLog("afShimeEnd", dbErrDescription, "Err_tbf080")
    On Error GoTo 0
End Function

Function afInsertKintai()
'************************************************************************
'*  関数名　　: afInsertKintai()
'*  版数　　　: 001
'*  機能概要　: WTB_勤怠の登録
'*  引数　　　: 無し
'*  戻り値　　: True:成功 / False:失敗
'*  備考　　　:
'*  更新履歴　: 2011/05/09 Ver 001 版数を001とする by 神田
'*            : Rev 15.12.03 №15_053 勤怠強制更新対応 by 豊永
'*            : Rev 16.5.11  [B_勤怠締集計F]更新時に勤怠基本マスタの人件費端数を加味するよう修正(保守対応) by 森川
'************************************************************************
Dim xStr As String    'SQL

On Error GoTo ErrorHandler
    
    afInsertKintai = False      '戻値初期化
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afInsertKintai", "ﾜｰｸ作成", "tbf080", CInt(agLogFlg))
    
    'WTB_勤怠削除
    xStr = " DELETE FROM WTB_勤怠"
    xStr = xStr & " WHERE SessionID='" & agstrSessionID & "'"
    xStr = xStr & "   AND 作成日時='" & agstrSakuseiYMD & "'"
    
    If cAdoExecSql(xStr, False) = False Then GoTo ErrorHandler

    'B_勤怠からWTB_勤怠へ
    xStr = "INSERT WTB_勤怠("
    xStr = xStr & " SessionID,"
    xStr = xStr & " 作成日時,"
    xStr = xStr & " 企業CD,"
    xStr = xStr & " 社員CD,"
    xStr = xStr & " 年月日,"
    xStr = xStr & " 適用区分,"
    xStr = xStr & " 店舗CD,"
    xStr = xStr & " 部署CD,"
    xStr = xStr & " 勤務区分,"
    xStr = xStr & " 基本単価,"
    xStr = xStr & " 単価1,"
    xStr = xStr & " 単価2,"
    xStr = xStr & " 単価3,"
    xStr = xStr & " 単価4,"
    xStr = xStr & " 実労働時間,"
    xStr = xStr & " 単価1時間,"
    xStr = xStr & " 単価2時間,"
    xStr = xStr & " 単価3時間,"
    xStr = xStr & " 単価4時間,"
    xStr = xStr & " 休憩1時間,"
    xStr = xStr & " 休憩2時間,"
    xStr = xStr & " 休憩3時間,"
    xStr = xStr & " 単価1残業時間,"
    xStr = xStr & " 単価2残業時間,"
    xStr = xStr & " 単価3残業時間,"
    xStr = xStr & " 単価4残業時間,"
    xStr = xStr & " 残業時間,"
    xStr = xStr & " 普通残業時間,"
    xStr = xStr & " 深夜時間,"
    xStr = xStr & " 深夜残業時間,"
    xStr = xStr & " 休出残業時間,"
    xStr = xStr & " 早出時間,"
    xStr = xStr & " 遅刻時間,"
    xStr = xStr & " 早退時間,"
    xStr = xStr & " 人件費,"
    xStr = xStr & " ｶｳﾝﾄ1,"
    xStr = xStr & " ｶｳﾝﾄ2,"
    xStr = xStr & " ｶｳﾝﾄ3,"
    xStr = xStr & " ｶｳﾝﾄ金額1,"
    xStr = xStr & " ｶｳﾝﾄ金額2,"
    xStr = xStr & " ｶｳﾝﾄ金額3,"
    xStr = xStr & " 交通費,"
    '--- ▼ 項目追加（Rev 12.01.06）
    xStr = xStr & " 応援元交通費,"
    xStr = xStr & " 応援先交通費,"
    '--- ▲ （Rev 12.01.06）
    xStr = xStr & " 件数,"
    xStr = xStr & " 入社年月日,"
    xStr = xStr & " 退社年月日,"
    xStr = xStr & " 社員区分,"
    xStr = xStr & " 氏名,"
    xStr = xStr & " 現基本単価,"
    xStr = xStr & " 現単価1,"
    xStr = xStr & " 現単価2,"
    xStr = xStr & " 現単価3,"
    xStr = xStr & " 現単価4,"
    xStr = xStr & " 新単価開始日,"
    xStr = xStr & " 新基本単価,"
    xStr = xStr & " 新単価1,"
    xStr = xStr & " 新単価2,"
    xStr = xStr & " 新単価3,"
    xStr = xStr & " 新単価4,"
    xStr = xStr & " 給与区分,"
    xStr = xStr & " 日給,"
    xStr = xStr & " 新日給"
    xStr = xStr & " )"
    'SELECT
    xStr = xStr & " SELECT"
    xStr = xStr & " '" & agstrSessionID & "'"
    xStr = xStr & ",'" & agstrSakuseiYMD & "'"
    xStr = xStr & ",WK_対象従業員.企業CD"
    xStr = xStr & ",WK_対象従業員.社員CD"
    xStr = xStr & ",WTB_勤怠適用日数.日付"
    xStr = xStr & ",WTB_勤怠適用日数.適用区分"
    xStr = xStr & ",IsNull(B_勤怠F.店舗CD,CASE WHEN WK_対象従業員.新店舗開始日 <= WTB_勤怠適用日数.日付 THEN WK_対象従業員.新店舗CD ELSE WK_対象従業員.店舗CD END)"
    xStr = xStr & ",IsNull(B_勤怠F.部署CD,CASE WHEN WK_対象従業員.新店舗開始日 <= WTB_勤怠適用日数.日付 THEN WK_対象従業員.新部署CD ELSE WK_対象従業員.部署CD END)"
    xStr = xStr & ",IsNull(B_勤怠F.勤務区分,2)"
    xStr = xStr & ",CASE WHEN 新単価開始日<='" & apstrEday & "' then 新基本単価 else 基本単価 END 基本単価"
    xStr = xStr & ",CASE WHEN 新単価開始日<='" & apstrEday & "' then 新単価1 else 単価1 END 単価1"
    xStr = xStr & ",CASE WHEN 新単価開始日<='" & apstrEday & "' then 新単価2 else 単価2 END 単価2"
    xStr = xStr & ",CASE WHEN 新単価開始日<='" & apstrEday & "' then 新単価3 else 単価3 END 単価3"
    xStr = xStr & ",CASE WHEN 新単価開始日<='" & apstrEday & "' then 新単価4 else 単価4 END 単価4"
    xStr = xStr & ",IsNull(B_勤怠F.実労働時間,0)"
    xStr = xStr & ",IsNull(B_勤怠F.単価1時間,0),IsNull(B_勤怠F.単価2時間,0),IsNull(B_勤怠F.単価3時間,0),IsNull(B_勤怠F.単価4時間,0)"
    xStr = xStr & ",IsNull(B_勤怠F.休憩1時間,0),IsNull(B_勤怠F.休憩2時間,0),IsNull(B_勤怠F.休憩3時間,0)"
    xStr = xStr & ",IsNull(B_勤怠F.単価1残業時間,0),IsNull(B_勤怠F.単価2残業時間,0),IsNull(B_勤怠F.単価3残業時間,0),IsNull(B_勤怠F.単価4残業時間,0)"
    xStr = xStr & ",IsNull(B_勤怠F.残業時間,0),IsNull(B_勤怠F.普通残業時間,0)"
    xStr = xStr & ",IsNull(B_勤怠F.深夜時間,0),IsNull(B_勤怠F.深夜残業時間,0)"
    xStr = xStr & ",IsNull(B_勤怠F.休出残業時間,0)"
    xStr = xStr & ",IsNull(B_勤怠F.早出時間,0)"
    xStr = xStr & ",IsNull(B_勤怠F.遅刻時間,0)"
    xStr = xStr & ",IsNull(B_勤怠F.早退時間,0)"
    '人件費：勤怠基本マスタの設定値で端数処理を行う（人件費まるめ区分が「日で丸める」の場合のみ。）
    xStr = xStr & ",CASE WHEN VM_店舗別勤怠設定.人件費まるめ区分 = 1 THEN IsNull(B_勤怠F.人件費,0) + IsNull(B_勤怠ｻﾌﾞF.月給人件費,0)"
    xStr = xStr & "      ELSE CASE VM_店舗別勤怠設定.金額計算端数"
    xStr = xStr & "          WHEN 0 THEN CEILING ( IsNull(B_勤怠F.人件費,0) + IsNull(B_勤怠ｻﾌﾞF.月給人件費,0) )"
    xStr = xStr & "          WHEN 1 THEN FLOOR ( IsNull(B_勤怠F.人件費,0) + IsNull(B_勤怠ｻﾌﾞF.月給人件費,0) )"
    xStr = xStr & "          WHEN 2 THEN ROUND ( IsNull(B_勤怠F.人件費,0) + IsNull(B_勤怠ｻﾌﾞF.月給人件費,0), 0)"
    xStr = xStr & "      END"
    xStr = xStr & " END"
    
    xStr = xStr & ",IsNull(B_勤怠F.ｶｳﾝﾄ1,0),IsNull(B_勤怠F.ｶｳﾝﾄ2,0),IsNull(B_勤怠F.ｶｳﾝﾄ3,0)"
    xStr = xStr & ",IsNull(B_勤怠ｻﾌﾞF.ｶｳﾝﾄ金額1,0)"
    xStr = xStr & ",IsNull(B_勤怠ｻﾌﾞF.ｶｳﾝﾄ金額2,0)"
    xStr = xStr & ",IsNull(B_勤怠ｻﾌﾞF.ｶｳﾝﾄ金額3,0)"
    xStr = xStr & ",IsNull(B_勤怠ｻﾌﾞF.交通費,0)"
    '--- ▼ 項目追加（Rev 12.01.06）
    xStr = xStr & " ,IsNull( WK_応援元交通費.応援元交通費 , 0 ) AS 応援元交通費"
    xStr = xStr & " ,IsNull( WK_応援先交通費.応援先交通費 , 0 ) AS 応援先交通費"
    '--- ▲ （Rev 12.01.06）
    xStr = xStr & ",CASE WHEN B_勤怠F.社員CD Is Null THEN 0 ELSE 1 END"
    xStr = xStr & ",入社年月日"
    xStr = xStr & ",退社年月日"
    xStr = xStr & ",社員区分"
    xStr = xStr & ",氏名"
    '基本単価
    xStr = xStr & ",CASE WHEN 基本単価<>0 THEN"
    xStr = xStr & "      CASE WHEN 基本単価UP設定区分=1 THEN (1+基本単価UP設定)*基本単価 ELSE 基本単価UP設定+基本単価 END"
    xStr = xStr & " ELSE 基本単価 END"
    '単価1
    xStr = xStr & ",CASE WHEN 単価1+単価2+単価3+単価4=0 AND 基本単価<>0 THEN"
    xStr = xStr & "      CASE WHEN 単価1UP設定区分=1 THEN (1+単価1UP設定) * CASE WHEN 基本単価UP設定区分=1 THEN (1+基本単価UP設定)*基本単価 ELSE 基本単価UP設定+基本単価 END"
    xStr = xStr & "                                  ELSE 単価1UP設定+ CASE WHEN 基本単価UP設定区分=1 THEN (1+基本単価UP設定)*基本単価 ELSE 基本単価UP設定+基本単価 END END"
    xStr = xStr & " ELSE CASE WHEN 単価1<>0 AND (単価UP適用区分=1 OR (単価UP適用区分=0 AND 特定単価UP区分=1))"
    xStr = xStr & "      THEN CASE WHEN 基本単価UP設定区分=1 THEN (1+基本単価UP設定)*単価1 ELSE 基本単価UP設定+単価1 END"
    xStr = xStr & "      ELSE 単価1 END"
    xStr = xStr & " END"
    '単価2
    xStr = xStr & ",CASE WHEN 単価1+単価2+単価3+単価4=0 AND 基本単価<>0 AND WTB_勤怠適用日数.単価2時間<>'' THEN"
    xStr = xStr & "      CASE WHEN 単価2UP設定区分=1 THEN (1+単価2UP設定) * CASE WHEN 基本単価UP設定区分=1 THEN (1+基本単価UP設定)*基本単価 ELSE 基本単価UP設定+基本単価 END"
    xStr = xStr & "                                  ELSE 単価2UP設定+ CASE WHEN 基本単価UP設定区分=1 THEN (1+基本単価UP設定)*基本単価 ELSE 基本単価UP設定+基本単価 END END"
    xStr = xStr & " ELSE CASE WHEN 単価2<>0 AND (単価UP適用区分=1 OR (単価UP適用区分=0 AND 特定単価UP区分=1))"
    xStr = xStr & "      THEN CASE WHEN 基本単価UP設定区分=1 THEN (1+基本単価UP設定)*単価2 ELSE 基本単価UP設定+単価2 END"
    xStr = xStr & "      ELSE 単価2 END"
    xStr = xStr & " END"
    '単価3
    xStr = xStr & ",CASE WHEN 単価1+単価2+単価3+単価4=0 AND 基本単価<>0 AND WTB_勤怠適用日数.単価3時間<>'' THEN"
    xStr = xStr & "      CASE WHEN 単価3UP設定区分=1 THEN (1+単価3UP設定) * CASE WHEN 基本単価UP設定区分=1 THEN (1+基本単価UP設定)*基本単価 ELSE 基本単価UP設定+基本単価 END"
    xStr = xStr & "                                  ELSE 単価3UP設定+ CASE WHEN 基本単価UP設定区分=1 THEN (1+基本単価UP設定)*基本単価 ELSE 基本単価UP設定+基本単価 END END"
    xStr = xStr & " ELSE CASE WHEN 単価3<>0 AND (単価UP適用区分=1 OR (単価UP適用区分=0 AND 特定単価UP区分=1))"
    xStr = xStr & "      THEN CASE WHEN 基本単価UP設定区分=1 THEN (1+基本単価UP設定)*単価3 ELSE 基本単価UP設定+単価3 END"
    xStr = xStr & "      ELSE 単価3 END"
    xStr = xStr & " END"
    '単価4
    xStr = xStr & ",CASE WHEN 単価1+単価2+単価3+単価4=0 AND 基本単価<>0 AND WTB_勤怠適用日数.単価4時間<>'' THEN"
    xStr = xStr & "      CASE WHEN 単価4UP設定区分=1 THEN (1+単価4UP設定) * CASE WHEN 基本単価UP設定区分=1 THEN (1+基本単価UP設定)*基本単価 ELSE 基本単価UP設定+基本単価 END"
    xStr = xStr & "                                  ELSE 単価4UP設定+ CASE WHEN 基本単価UP設定区分=1 THEN (1+基本単価UP設定)*基本単価 ELSE 基本単価UP設定+基本単価 END END"
    xStr = xStr & " ELSE CASE WHEN 単価4<>0 AND (単価UP適用区分=1 OR (単価UP適用区分=0 AND 特定単価UP区分=1))"
    xStr = xStr & "      THEN CASE WHEN 基本単価UP設定区分=1 THEN (1+基本単価UP設定)*単価4 ELSE 基本単価UP設定+単価4 END"
    xStr = xStr & "      ELSE 単価4 END"
    xStr = xStr & " END"
    '新単価開始日
    xStr = xStr & ",新単価開始日"
    '新基本単価
    xStr = xStr & ",CASE WHEN 新基本単価<>0 THEN"
    xStr = xStr & "      CASE WHEN 基本単価UP設定区分=1 THEN (1+基本単価UP設定)*新基本単価 ELSE 基本単価UP設定+新基本単価 END"
    xStr = xStr & " ELSE 新基本単価 END"
    '新単価1
    xStr = xStr & ",CASE WHEN 新単価1+新単価2+新単価3+新単価4=0 AND 新基本単価<>0 THEN"
    xStr = xStr & "      CASE WHEN 単価1UP設定区分=1 THEN (1+単価1UP設定) * CASE WHEN 基本単価UP設定区分=1 THEN (1+基本単価UP設定)*新基本単価 ELSE 基本単価UP設定+新基本単価 END"
    xStr = xStr & "                                  ELSE 単価1UP設定+ CASE WHEN 基本単価UP設定区分=1 THEN (1+基本単価UP設定)*新基本単価 ELSE 基本単価UP設定+新基本単価 END END"
    xStr = xStr & " ELSE CASE WHEN 新単価1<>0 AND (新単価UP適用区分=1 OR (新単価UP適用区分=0 AND 特定単価UP区分=1))"
    xStr = xStr & "      THEN CASE WHEN 基本単価UP設定区分=1 THEN (1+基本単価UP設定)*新単価1 ELSE 基本単価UP設定+新単価1 END"
    xStr = xStr & "      ELSE 新単価1 END"
    xStr = xStr & " END"
    '新単価2
    xStr = xStr & ",CASE WHEN 新単価1+新単価2+新単価3+新単価4=0 AND 新基本単価<>0 AND WTB_勤怠適用日数.単価2時間<>''  THEN"
    xStr = xStr & "      CASE WHEN 単価2UP設定区分=1 THEN (1+単価2UP設定) * CASE WHEN 基本単価UP設定区分=1 THEN (1+基本単価UP設定)*新基本単価 ELSE 基本単価UP設定+新基本単価 END"
    xStr = xStr & "                                  ELSE 単価2UP設定+ CASE WHEN 基本単価UP設定区分=1 THEN (1+基本単価UP設定)*新基本単価 ELSE 基本単価UP設定+新基本単価 END END"
    xStr = xStr & " ELSE CASE WHEN 新単価2<>0 AND (新単価UP適用区分=1 OR (新単価UP適用区分=0 AND 特定単価UP区分=1))"
    xStr = xStr & "      THEN CASE WHEN 基本単価UP設定区分=1 THEN (1+基本単価UP設定)*新単価2 ELSE 基本単価UP設定+新単価2 END"
    xStr = xStr & "      ELSE 新単価2 END"
    xStr = xStr & " END"
    '新単価3
    xStr = xStr & ",CASE WHEN 新単価1+新単価2+新単価3+新単価4=0 AND 新基本単価<>0 AND WTB_勤怠適用日数.単価3時間<>'' THEN"
    xStr = xStr & "      CASE WHEN 単価3UP設定区分=1 THEN (1+単価3UP設定) * CASE WHEN 基本単価UP設定区分=1 THEN (1+基本単価UP設定)*新基本単価 ELSE 基本単価UP設定+新基本単価 END"
    xStr = xStr & "                                  ELSE 単価3UP設定+ CASE WHEN 基本単価UP設定区分=1 THEN (1+基本単価UP設定)*新基本単価 ELSE 基本単価UP設定+新基本単価 END END"
    xStr = xStr & " ELSE CASE WHEN 新単価3<>0 AND (新単価UP適用区分=1 OR (新単価UP適用区分=0 AND 特定単価UP区分=1))"
    xStr = xStr & "      THEN CASE WHEN 基本単価UP設定区分=1 THEN (1+基本単価UP設定)*新単価3 ELSE 基本単価UP設定+新単価3 END"
    xStr = xStr & "      ELSE 新単価3 END"
    xStr = xStr & " END"
    '新単価4
    xStr = xStr & ",CASE WHEN 新単価1+新単価2+新単価3+新単価4=0 AND 新基本単価<>0 AND WTB_勤怠適用日数.単価4時間<>'' THEN"
    xStr = xStr & "      CASE WHEN 単価4UP設定区分=1 THEN (1+単価4UP設定) * CASE WHEN 基本単価UP設定区分=1 THEN (1+基本単価UP設定)*新基本単価 ELSE 基本単価UP設定+新基本単価 END"
    xStr = xStr & "                                  ELSE 単価4UP設定+ CASE WHEN 基本単価UP設定区分=1 THEN (1+基本単価UP設定)*新基本単価 ELSE 基本単価UP設定+新基本単価 END END"
    xStr = xStr & " ELSE CASE WHEN 新単価4<>0 AND (新単価UP適用区分=1 OR (新単価UP適用区分=0 AND 特定単価UP区分=1))"
    xStr = xStr & "      THEN CASE WHEN 基本単価UP設定区分=1 THEN (1+基本単価UP設定)*新単価4 ELSE 基本単価UP設定+新単価4 END"
    xStr = xStr & "      ELSE 新単価4 END"
    xStr = xStr & " END"
    xStr = xStr & ",給与区分"
    xStr = xStr & ",日給"
    xStr = xStr & ",新日給"
    'FROM
    xStr = xStr & " FROM (SELECT * "
    xStr = xStr & "       FROM (SELECT 企業CD"
    xStr = xStr & "                   ,社員CD"
    xStr = xStr & "                   ,社員区分"
    xStr = xStr & "                   ,氏名"
    xStr = xStr & "                   ,入社年月日"
    xStr = xStr & "                   ,退社年月日"
    xStr = xStr & "                   ,新店舗開始日,店舗CD,新店舗CD,部署CD,新部署CD"
    xStr = xStr & "                   ,新単価開始日,給与区分"
    xStr = xStr & "                   ,基本単価,単価1,単価2,単価3,単価4,単価UP適用区分,日給"
    xStr = xStr & "                   ,新基本単価,新単価1,新単価2,新単価3,新単価4,新単価UP適用区分,新日給"
    xStr = xStr & "             FROM M_社員"
    xStr = xStr & "             WHERE 企業CD=" & aplngKigyoCd
    If apintKbn = 0 Then '社員
        xStr = xStr & "               AND 社員区分=0"
    Else                 'PA
        xStr = xStr & "               AND 社員区分<>0"
    End If
    '∞∞∞∞∞∞ FC企業あり↓ ∞∞∞∞∞∞
    If apstrFCKigyo <> "" Then
        xStr = xStr & "               AND (CASE WHEN M_社員.新店舗開始日 <= '" & apstrEday & "' THEN M_社員.新店舗CD ELSE M_社員.店舗CD END)"
        xStr = xStr & "                    IN (SELECT 店舗CD FROM M_店舗"
        xStr = xStr & "                                      WHERE M_店舗.企業CD=" & aplngKigyoCd
        xStr = xStr & "                                      AND M_店舗.FCｵｰﾅｰ企業CD IN(" & apstrFCKigyo & "))"
    End If
    '∞∞∞∞∞∞ FC企業あり↑ ∞∞∞∞∞∞
    '--- ▼ ﾁｪｯｸ対象の店舗を取得（Rev 12.01.06）
    If apstrTenpoList <> "" Then
        xStr = xStr & "               AND (CASE WHEN M_社員.新店舗開始日 <= '" & apstrEday & "' THEN M_社員.新店舗CD ELSE M_社員.店舗CD END)"
        xStr = xStr & "                    IN (" & apstrTenpoList & ")"
    End If
    
    '--- 条件削除(入社日前、退社後のﾃﾞｰﾀがありえるため)
''    xStr = xStr & "               AND 退社年月日 >= '" & apstrSday & "' AND 入社年月日 <= '" & apstrEday & "' "
    '--- ▲ （Rev 12.01.06）
    xStr = xStr & "            ) WK_従業員"
    xStr = xStr & "       WHERE CASE WHEN WK_従業員.新店舗開始日 <= '" & apstrEday & "' THEN WK_従業員.新店舗CD ELSE WK_従業員.店舗CD END"
    xStr = xStr & "                  IN (SELECT 店舗CD FROM M_店舗"
    xStr = xStr & "                                   WHERE 企業CD=" & aplngKigyoCd
    '∞∞∞∞∞∞ FC企業あり↓ ∞∞∞∞∞∞
    If apstrFCKigyo <> "" Then
        xStr = xStr & "                                   AND M_店舗.FCｵｰﾅｰ企業CD IN(" & apstrFCKigyo & ")"
    End If
    '∞∞∞∞∞∞ FC企業あり↑ ∞∞∞∞∞∞
     '--- ▼ ﾁｪｯｸ対象の店舗を取得（Rev 12.01.06）
    If apstrTenpoList <> "" Then
        xStr = xStr & "                                   AND M_店舗.店舗CD IN (" & apstrTenpoList & ")"
    End If
    '--- ▲ （Rev 12.01.06）
   xStr = xStr & "                     )"
    xStr = xStr & "      ) WK_対象従業員"
    'JOIN
    xStr = xStr & " LEFT JOIN VM_店舗別勤怠設定"
    xStr = xStr & "   ON WK_対象従業員.企業CD = VM_店舗別勤怠設定.企業CD"
    xStr = xStr & "  AND CASE WHEN WK_対象従業員.新店舗開始日 <= '" & apstrEday & "' THEN WK_対象従業員.新店舗CD ELSE WK_対象従業員.店舗CD END= VM_店舗別勤怠設定.店舗CD"
    'JOIN
    xStr = xStr & " LEFT JOIN WTB_勤怠適用日数"
    xStr = xStr & "   ON WK_対象従業員.企業CD = WTB_勤怠適用日数.企業CD"
    xStr = xStr & "  AND CASE WHEN WK_対象従業員.新店舗開始日 <= '" & apstrEday & "' THEN WK_対象従業員.新店舗CD ELSE WK_対象従業員.店舗CD END= WTB_勤怠適用日数.店舗CD"
    'JOIN
    xStr = xStr & " LEFT JOIN B_勤怠F"
    xStr = xStr & "   ON WK_対象従業員.企業CD=B_勤怠F.企業CD"
    xStr = xStr & "  AND WK_対象従業員.社員CD=B_勤怠F.社員CD"
    xStr = xStr & "  AND WTB_勤怠適用日数.日付=B_勤怠F.年月日"
    'JOIN
    xStr = xStr & " LEFT JOIN B_勤怠ｻﾌﾞF"
    xStr = xStr & "   ON B_勤怠F.企業CD=B_勤怠ｻﾌﾞF.企業CD"
    xStr = xStr & "  AND B_勤怠F.社員CD=B_勤怠ｻﾌﾞF.社員CD"
    xStr = xStr & "  AND B_勤怠F.年月日=B_勤怠ｻﾌﾞF.年月日"
    '--- ▼ 項目追加（Rev 12.01.06）
    '--- JOIN
    xStr = xStr & " LEFT JOIN"
    xStr = xStr & "     ("
    xStr = xStr & "         SELECT 企業CD ,社員CD ,年月日 ,SUM( 応援交通費 ) AS 応援元交通費"
    xStr = xStr & "         FROM B_応援F"
    xStr = xStr & "         WHERE 交通費支払元 = 0"
    xStr = xStr & "         GROUP BY 企業CD ,社員CD ,年月日"
    xStr = xStr & "     )"
    xStr = xStr & "     WK_応援元交通費"
    xStr = xStr & "   ON WK_対象従業員.企業CD = WK_応援元交通費.企業CD"
    xStr = xStr & "  AND WK_対象従業員.社員CD = WK_応援元交通費.社員CD"
    xStr = xStr & "  AND WTB_勤怠適用日数.日付 = WK_応援元交通費.年月日"
    '--- JOIN
    xStr = xStr & " LEFT JOIN"
    xStr = xStr & "     ("
    xStr = xStr & "         SELECT 企業CD ,社員CD ,年月日 ,SUM( 応援交通費 ) AS 応援先交通費"
    xStr = xStr & "         FROM B_応援F"
    xStr = xStr & "         WHERE 交通費支払元 = 1"
    xStr = xStr & "         GROUP BY 企業CD ,社員CD ,年月日"
    xStr = xStr & "     )"
    xStr = xStr & "     WK_応援先交通費"
    xStr = xStr & "   ON WK_対象従業員.企業CD = WK_応援先交通費.企業CD"
    xStr = xStr & "  AND WK_対象従業員.社員CD = WK_応援先交通費.社員CD"
    xStr = xStr & "  AND WTB_勤怠適用日数.日付 = WK_応援先交通費.年月日"
    '--- ▲ （Rev 12.01.06）
    'WHERE
    xStr = xStr & " WHERE SessionID='" & agstrSessionID & "'"
    xStr = xStr & "   AND 作成日時='" & agstrSakuseiYMD & "'"

    If cAdoExecSql(xStr, False) = False Then GoTo ErrorHandler
       
    afInsertKintai = True
    
    Exit Function
'*------------------*
'*   異常終了処理    *
'*------------------*
ErrorHandler:
    If apTranFlg Then
        adoConn.RollbackTrans
        apTranFlg = False
    End If
    
    '--- エラー検知
    Call cInsertErrorInfo(Err.Number, Err.Description, Err.Source, "afInsertKintai", aplngKigyoCd, apstrUser, , , , agstrSessionID, "TBF080")
    
    If dbErrDescription = "" Then
        dbErrDescription = Err.Description
    End If
    Call csPutLog("afInsertKintai", dbErrDescription & "【SQL】" & xStr, "Err_tbf080")
    On Error GoTo 0
End Function

Function afCalendarSet() As Boolean
'************************************************************************
'*  関数名　　: afCalendarSet()
'*  機能概要　: 月度の適用別出勤日の取得(WTB_勤怠適用日数の登録)
'*  引数　　　:
'*  戻り値　　: True:正常 / False:異常
'*  備考　　　:
'*  更新履歴　: Rev 12.01.06 新規作成 by 高木
'*            : Rev 15.12.03 №15_053 勤怠強制更新対応 by 豊永
'************************************************************************
Dim xData()         As String
Dim xGarbage()      As String
Dim xIdx            As Integer
Dim xSetFlg         As Integer  '0:日祝なし 1:日祝あり
Dim xSql            As String
Dim xTekiyoKbn      As Integer  '適用区分
Dim xTempDay        As String   '日付
Dim xDay            As Variant  '祝日取得

 On Error GoTo Err_Proc
 
    afCalendarSet = False
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afCalendarSet", "店舗別適用区分設定 ", "tbf080", CInt(agLogFlg))

        
        xSql = " INSERT INTO WTB_勤怠適用日数 ("
        xSql = xSql & " SESSIONID"
        xSql = xSql & ",作成日時"
        xSql = xSql & ",企業CD"
        xSql = xSql & ",店舗CD"
        xSql = xSql & ",適用区分"
        xSql = xSql & ",日付"
        xSql = xSql & ",単価1時間"
        xSql = xSql & ",単価1UP設定区分"
        xSql = xSql & ",単価1UP設定"
        xSql = xSql & ",単価2時間"
        xSql = xSql & ",単価2UP設定区分"
        xSql = xSql & ",単価2UP設定"
        xSql = xSql & ",単価3時間"
        xSql = xSql & ",単価3UP設定区分"
        xSql = xSql & ",単価3UP設定"
        xSql = xSql & ",単価4時間"
        xSql = xSql & ",単価4UP設定区分"
        xSql = xSql & ",単価4UP設定"
        xSql = xSql & ",残業UP設定区分"
        xSql = xSql & ",残業UP設定"
        xSql = xSql & ",基本単価UP設定区分"
        xSql = xSql & ",基本単価UP設定"
        xSql = xSql & ",特定単価UP区分"
        xSql = xSql & ") "
        xSql = xSql & "SELECT "
        xSql = xSql & " SESSIONID"
        xSql = xSql & ",作成日時"
        xSql = xSql & ",企業CD"
        xSql = xSql & ",店舗CD"
        xSql = xSql & ",適用区分"
        xSql = xSql & ",年月日"
        xSql = xSql & ",単価1開始時間"
        xSql = xSql & ",単価1UP設定区分"
        xSql = xSql & ",単価1UP設定"
        xSql = xSql & ",単価2開始時間"
        xSql = xSql & ",単価2UP設定区分"
        xSql = xSql & ",単価2UP設定"
        xSql = xSql & ",単価3開始時間"
        xSql = xSql & ",単価3UP設定区分"
        xSql = xSql & ",単価3UP設定"
        xSql = xSql & ",単価4開始時間"
        xSql = xSql & ",単価4UP設定区分"
        xSql = xSql & ",単価4UP設定"
        xSql = xSql & ",残業UP設定区分"
        xSql = xSql & ",残業UP設定"
        xSql = xSql & ",基本単価UP設定区分"
        xSql = xSql & ",基本単価UP設定"
        xSql = xSql & ",特定単価UP区分"
        xSql = xSql & " FROM WM_単価時間設定"
        xSql = xSql & " WHERE SESSIONID ='" & agstrSessionID & "'"
        xSql = xSql & "   AND 作成日時 ='" & agstrSakuseiYMD & "'"
        
        adoConn.Execute xSql
        
    
    afCalendarSet = True

Exit Function

Err_Proc:
    If apTranFlg Then
        adoConn.RollbackTrans
        apTranFlg = False
    End If
    
    '--- エラー検知
    Call cInsertErrorInfo(Err.Number, Err.Description, Err.Source, "afCalendarSet", aplngKigyoCd, apstrUser, , , , agstrSessionID, "TBF080")
    
    If dbErrDescription = "" Then
        dbErrDescription = Err.Description
    End If
    Call csPutLog("afCalendarSet", dbErrDescription, "Err_tbf080")
    On Error GoTo 0

End Function

Function afCalendarSet_old(inKigyo As String, inTenpo As String) As Boolean
'************************************************************************
'*  関数名　　: afCalendarSet_old()
'*  版数　　　: 001
'*  機能概要　: 月度の適用別出勤日の取得(WTB_勤怠適用日数の登録)
'*  引数　　　: inKigyo:企業CD inTenpo:店舗CD
'*  戻り値　　: True:正常 / False:異常
'*  備考　　　:
'*  更新履歴　: 2011/05/09 Ver 001 版数を001とする by 神田
'*            : Rev 15.12.03 №15_053 勤怠強制更新対応 by 豊永
'************************************************************************
Dim xData()         As String
Dim xGarbage()      As String
Dim xIdx            As Integer
Dim xSetFlg         As Integer  '0:日祝なし 1:日祝あり
Dim xSql            As String
Dim xTekiyoKbn      As Integer  '適用区分
Dim xTempDay        As String   '日付
Dim xDay            As Variant  '祝日取得

 On Error GoTo Err_Proc
 
    afCalendarSet_old = False
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afCalendarSet_old", "店舗別適用区分設定 店舗【" & inTenpo & "】", "tbf080", CInt(agLogFlg))

    'M_単価時間設定にデータがあるかチェック
    xSql = "SELECT TOP 1 企業CD FROM M_単価時間設定 WHERE 企業CD =" & aplngKigyoCd
    Select Case cDaoSel2Mem(xSql, xData)
    Case SQL_NG 'エラー
        Call csPutLog("afCalendarSet_old", dbErrDescription, "Err_tbf080")
        Call asErrorSet(Replace(dbErrDescription, "'", ""))
        Exit Function
    Case SQL_DATA_NONE
        'データなし時はM_勤怠基本より取得
        xSql = "SELECT M_店舗.企業CD, M_店舗.店舗CD, 0 適用区分,"
        xSql = xSql & " 0 単価1UP設定区分, 0 単価1UP設定,"
        xSql = xSql & " 0 単価2UP設定区分, 0 単価2UP設定,"
        xSql = xSql & " 0 単価3UP設定区分, 0 単価3UP設定,"
        xSql = xSql & " 0 単価4UP設定区分, 0 単価4UP設定,"
        xSql = xSql & " 0 残業UP設定区分, 0 残業UP設定,"
        xSql = xSql & " 0 基本単価UP設定区分, 0 基本単価UP設定,"
        xSql = xSql & " '' 特殊日付From, '' 特殊日付To,"
        xSql = xSql & " M_勤怠基本.単価1開始時間, M_勤怠基本.単価2開始時間,"
        xSql = xSql & " M_勤怠基本.単価3開始時間, M_勤怠基本.単価4開始時間,"
        xSql = xSql & " 0 特定単価UP区分"
        xSql = xSql & " FROM (SELECT * FROM M_店舗"
        xSql = xSql & "       WHERE 企業CD=" & aplngKigyoCd
        '∞∞∞∞∞∞ FC企業あり↓ ∞∞∞∞∞∞
        If apstrFCKigyo <> "" Then
            xSql = xSql & "     AND M_店舗.FCｵｰﾅｰ企業CD IN(" & apstrFCKigyo & ")"
        End If
        '∞∞∞∞∞∞ FC企業あり↑ ∞∞∞∞∞∞
        xSql = xSql & "      ) M_店舗"
        xSql = xSql & " LEFT JOIN M_勤怠基本"
        xSql = xSql & "        ON M_店舗.企業CD=M_勤怠基本.企業CD"
        xSql = xSql & " WHERE M_店舗.店舗CD=" & inTenpo
        xSql = xSql & " ORDER BY 1,2,3 DESC"
    Case SQL_SUCCESS
        'M_単価時間設定からデータ抽出
        xSql = "SELECT WK_単価.企業CD, WK_単価.店舗CD, M_単価時間設定.適用区分,"
        xSql = xSql & " M_単価時間設定.単価1UP設定区分,M_単価時間設定.単価1UP設定,"
        xSql = xSql & " M_単価時間設定.単価2UP設定区分,M_単価時間設定.単価2UP設定,"
        xSql = xSql & " M_単価時間設定.単価3UP設定区分,M_単価時間設定.単価3UP設定,"
        xSql = xSql & " M_単価時間設定.単価4UP設定区分,M_単価時間設定.単価4UP設定,"
        xSql = xSql & " M_単価時間設定.残業UP設定区分,M_単価時間設定.残業UP設定,"
        xSql = xSql & " M_単価時間設定.基本単価UP設定区分,M_単価時間設定.基本単価UP設定,"
        xSql = xSql & " M_単価時間設定.特殊日付From,M_単価時間設定.特殊日付To,"
        xSql = xSql & " M_単価時間設定.単価1開始時間,M_単価時間設定.単価2開始時間,"
        xSql = xSql & " M_単価時間設定.単価3開始時間,M_単価時間設定.単価4開始時間,"
        xSql = xSql & " M_単価時間設定.特定単価UP区分"
        xSql = xSql & " FROM (SELECT M_店舗.企業CD, M_店舗.店舗CD,"
        xSql = xSql & "              IsNull(WK_店舗設定.店舗CD,0) 店舗,IsNull(WK_店舗設定.業態CD,"
        xSql = xSql & "              IsNull(WK_業態設定.業態CD,0)) 業態,IsNull(WK_店舗設定.企業CD,"
        xSql = xSql & "              IsNull(WK_業態設定.企業CD,IsNUll(WK_企業設定.企業CD,0))) 企業"
        xSql = xSql & "         FROM (SELECT * FROM M_店舗"
        xSql = xSql & "                WHERE 企業CD=" & aplngKigyoCd
        '∞∞∞∞∞∞ FC企業あり↓ ∞∞∞∞∞∞
        If apstrFCKigyo <> "" Then
            xSql = xSql & "              AND M_店舗.FCｵｰﾅｰ企業CD IN(" & apstrFCKigyo & ")"
        End If
        '∞∞∞∞∞∞ FC企業あり↑ ∞∞∞∞∞∞
        xSql = xSql & "              ) M_店舗"
        xSql = xSql & "    LEFT JOIN (SELECT 企業CD,業態CD,店舗CD FROM M_単価時間設定"
        xSql = xSql & "                WHERE 店舗CD <> 0"
        xSql = xSql & "             GROUP BY 企業CD,業態CD,店舗CD) WK_店舗設定"
        xSql = xSql & "           ON M_店舗.企業CD=WK_店舗設定.企業CD"
        xSql = xSql & "          AND M_店舗.店舗CD=WK_店舗設定.店舗CD"
        xSql = xSql & "    LEFT JOIN (SELECT 企業CD,業態CD,店舗CD FROM M_単価時間設定"
        xSql = xSql & "                WHERE 業態CD <> 0 AND 店舗CD = 0"
        xSql = xSql & "             GROUP BY 企業CD,業態CD,店舗CD) WK_業態設定"
        xSql = xSql & "           ON M_店舗.企業CD=WK_業態設定.企業CD"
        xSql = xSql & "          AND M_店舗.業態CD=WK_業態設定.業態CD"
        xSql = xSql & "    LEFT JOIN (SELECT 企業CD,業態CD,店舗CD FROM M_単価時間設定"
        xSql = xSql & "                WHERE 業態CD = 0 AND 店舗CD = 0"
        xSql = xSql & "             GROUP by 企業CD,業態CD,店舗CD) WK_企業設定"
        xSql = xSql & "           ON M_店舗.企業CD=WK_企業設定.企業CD) WK_単価"
        xSql = xSql & "    LEFT JOIN M_単価時間設定"
        xSql = xSql & "           ON WK_単価.企業=M_単価時間設定.企業CD"
        xSql = xSql & "          AND WK_単価.業態=M_単価時間設定.業態CD"
        xSql = xSql & "          AND WK_単価.店舗=M_単価時間設定.店舗CD"
        xSql = xSql & " WHERE WK_単価.店舗CD=" & inTenpo
        xSql = xSql & " ORDER BY 1,2,3 DESC"
    End Select

    Select Case cDaoSel2Mem(xSql, xGarbage)
    Case SQL_NG 'エラー
        Call csPutLog("afCalendarSet_old", dbErrDescription, "Err_tbf080")
        Call asErrorSet(Replace(dbErrDescription, "'", ""))
        Exit Function
    Case SQL_DATA_NONE
        Exit Function
    End Select


    xTempDay = apstrSday
    xSetFlg = 0
    
    Do
        xDay = ""
        Call cDaoGetData("M_祝祭日", "年月日", "年月日='" & xTempDay & "'", xDay)
        
        '適用区分初期化
        If xDay <> "" Then
            xTekiyoKbn = 2
        Else
            Select Case Weekday(xTempDay)
            Case 1
                xTekiyoKbn = 2
            Case 7
                xTekiyoKbn = 1
            Case Else
                xTekiyoKbn = 0
            End Select
        End If
        
        For xIdx = 0 To UBound(xGarbage, 2)
            Select Case CInt(xGarbage(2, xIdx))
            Case Is > 2
                'SP3チェック
                If xGarbage(15, xIdx) > xGarbage(16, xIdx) Then
                    If xGarbage(15, xIdx) <= Right(xTempDay, 5) Or xGarbage(16, xIdx) >= Right(xTempDay, 5) Then
                        xTekiyoKbn = xGarbage(2, xIdx)
                        Exit For
                    End If
                Else
                    If xGarbage(15, xIdx) <= Right(xTempDay, 5) And xGarbage(16, xIdx) >= Right(xTempDay, 5) Then
                        xTekiyoKbn = xGarbage(2, xIdx)
                        Exit For
                    End If
                End If
            Case 1
                If xTekiyoKbn = 1 Then
                    Exit For
                End If
            Case 2
                xSetFlg = 1
                If xTekiyoKbn = 2 Then
                    Exit For
                End If
            Case Else
                xTekiyoKbn = 0
                Exit For
            End Select
        Next
        
        xSql = " INSERT INTO WTB_勤怠適用日数 ("
        xSql = xSql & " SESSIONID"
        xSql = xSql & ",作成日時"
        xSql = xSql & ",企業CD"
        xSql = xSql & ",店舗CD"
        xSql = xSql & ",適用区分"
        xSql = xSql & ",日付"
        xSql = xSql & ",単価1時間"
        xSql = xSql & ",単価1UP設定区分"
        xSql = xSql & ",単価1UP設定"
        xSql = xSql & ",単価2時間"
        xSql = xSql & ",単価2UP設定区分"
        xSql = xSql & ",単価2UP設定"
        xSql = xSql & ",単価3時間"
        xSql = xSql & ",単価3UP設定区分"
        xSql = xSql & ",単価3UP設定"
        xSql = xSql & ",単価4時間"
        xSql = xSql & ",単価4UP設定区分"
        xSql = xSql & ",単価4UP設定"
        xSql = xSql & ",残業UP設定区分"
        xSql = xSql & ",残業UP設定"
        xSql = xSql & ",基本単価UP設定区分"
        xSql = xSql & ",基本単価UP設定"
        xSql = xSql & ",特定単価UP区分"
        xSql = xSql & ") VALUES ("
        xSql = xSql & "'" & agstrSessionID & "'"
        xSql = xSql & ",'" & agstrSakuseiYMD & "'"
        xSql = xSql & "," & inKigyo
        xSql = xSql & "," & inTenpo
        xSql = xSql & "," & xTekiyoKbn
        xSql = xSql & ",'" & xTempDay & "'"
        xSql = xSql & ",'" & xGarbage(17, xIdx) & "'"
        xSql = xSql & "," & xGarbage(3, xIdx)
        xSql = xSql & "," & xGarbage(4, xIdx)
        xSql = xSql & ",'" & xGarbage(18, xIdx) & "'"
        xSql = xSql & "," & xGarbage(5, xIdx)
        xSql = xSql & "," & xGarbage(6, xIdx)
        xSql = xSql & ",'" & xGarbage(19, xIdx) & "'"
        xSql = xSql & "," & xGarbage(7, xIdx)
        xSql = xSql & "," & xGarbage(8, xIdx)
        xSql = xSql & ",'" & xGarbage(20, xIdx) & "'"
        xSql = xSql & "," & xGarbage(9, xIdx)
        xSql = xSql & "," & xGarbage(10, xIdx)
        xSql = xSql & "," & xGarbage(11, xIdx)
        xSql = xSql & "," & xGarbage(12, xIdx)
        xSql = xSql & "," & xGarbage(13, xIdx)
        xSql = xSql & "," & xGarbage(14, xIdx)
        xSql = xSql & "," & xGarbage(21, xIdx)
        xSql = xSql & ")"
        
        adoConn.Execute xSql
        
        xTempDay = Format(DateAdd("d", 1, xTempDay), "yyyy/mm/dd")
        
    Loop Until xTempDay > apstrEday
    
    afCalendarSet_old = True

Exit Function

Err_Proc:
    If apTranFlg Then
        adoConn.RollbackTrans
        apTranFlg = False
    End If
    
    '--- エラー検知
    Call cInsertErrorInfo(Err.Number, Err.Description, Err.Source, "afCalendarSet_old", aplngKigyoCd, apstrUser, , , , agstrSessionID, "TBF080")
    
    If dbErrDescription = "" Then
        dbErrDescription = Err.Description
    End If
    Call csPutLog("afCalendarSet_old", dbErrDescription, "Err_tbf080")
    On Error GoTo 0

End Function

Function afShainUpdate() As Boolean
'************************************************************************
'*  関数名　　: afShainUpdate()
'*  版数　　　: 001
'*  機能概要　: 従業員マスタ単価ずらし(M_社員の更新)
'*  引数　　　: 無し
'*  戻り値　　: True:正常 / False:異常
'*  備考　　　:
'*  更新履歴　: 2011/05/09 Ver 001 版数を001とする by 神田
'*            : Rev 15.12.03 №15_053 勤怠強制更新対応 by 豊永
'************************************************************************
Dim xStr           As String

On Error GoTo ErrorHandler
    
    afShainUpdate = False      '戻値初期化
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afShainUpdate", "従業員ﾏｽﾀ更新", "tbf080", CInt(agLogFlg))

    xStr = " UPDATE M_社員"
    xStr = xStr & " SET 店舗CD = 新店舗CD"
    xStr = xStr & "    ,部署CD = 新部署CD"
    xStr = xStr & "    ,新部署CD = 0"
    xStr = xStr & "    ,新店舗CD = 0"
    xStr = xStr & "    ,新店舗開始日 = '9999/99/99'"
    xStr = xStr & "    ,ﾕｰｻﾞID = '" & apstrUser & "'"
    xStr = xStr & "    ,更新日付 ='" & apSysDate & "'"
    xStr = xStr & " WHERE 企業CD = " & aplngKigyoCd
    '∞∞∞∞∞∞ FC企業あり↓ ∞∞∞∞∞∞
    If apstrFCKigyo <> "" Then
        xStr = xStr & "   AND 店舗CD IN (SELECT 店舗CD FROM M_店舗 WHERE M_店舗.企業CD=" & aplngKigyoCd
        xStr = xStr & "                                 AND M_店舗.FCｵｰﾅｰ企業CD IN(" & apstrFCKigyo & "))"
    End If
    '∞∞∞∞∞∞ FC企業あり↑ ∞∞∞∞∞∞
    '--- ▼ ﾁｪｯｸ対象の店舗を取得（Rev 12.01.06）
    If apstrTenpoList <> "" Then
        xStr = xStr & "   AND 店舗CD IN (" & apstrTenpoList & ")"
    End If
    '--- ▲ （Rev 12.01.06）
    xStr = xStr & "   AND 社員区分 BETWEEN (CASE WHEN " & apintKbn & " = 1 THEN 1 ELSE 0 END) AND (CASE WHEN " & apintKbn & " = 0 THEN 0 ELSE 2 END)"
    xStr = xStr & "   AND 新店舗開始日 <= '" & apstrEday & "'"
         
    If cAdoExecSql(xStr, False) = False Then GoTo ErrorHandler
    
    xStr = " UPDATE  M_社員"
    xStr = xStr & " SET 基本単価 = 新基本単価"
    xStr = xStr & "    ,単価1 = 新単価1"
    xStr = xStr & "    ,単価2 = 新単価2"
    xStr = xStr & "    ,単価3 = 新単価3"
    xStr = xStr & "    ,単価4 = 新単価4"
    xStr = xStr & "    ,日給 = 新日給"
    xStr = xStr & "    ,月給 = 新月給"
    xStr = xStr & "    ,単価UP適用区分 = 新単価UP適用区分"
    xStr = xStr & "    ,新基本単価 = 0"
    xStr = xStr & "    ,新単価1 = 0"
    xStr = xStr & "    ,新単価2 = 0"
    xStr = xStr & "    ,新単価3 = 0"
    xStr = xStr & "    ,新単価4 = 0"
    xStr = xStr & "    ,新日給 = 0"
    xStr = xStr & "    ,新月給 = 0"
    xStr = xStr & "    ,新単価開始日 ='9999/99/99'"
    xStr = xStr & "    ,ﾕｰｻﾞID = '" & apstrUser & "'"
    xStr = xStr & "    ,更新日付 ='" & apSysDate & "'"
    xStr = xStr & " WHERE 企業CD = " & aplngKigyoCd
    '∞∞∞∞∞∞ FC企業あり↓ ∞∞∞∞∞∞
    If apstrFCKigyo <> "" Then
        xStr = xStr & "   AND 店舗CD IN (SELECT 店舗CD FROM M_店舗 WHERE M_店舗.企業CD=" & aplngKigyoCd
        xStr = xStr & "                                 AND M_店舗.FCｵｰﾅｰ企業CD IN(" & apstrFCKigyo & "))"
    End If
    '∞∞∞∞∞∞ FC企業あり↑ ∞∞∞∞∞∞
    '--- ▼ ﾁｪｯｸ対象の店舗を取得（Rev 12.01.06）
    If apstrTenpoList <> "" Then
        xStr = xStr & "   AND 店舗CD IN (" & apstrTenpoList & ")"
    End If
    '--- ▲ （Rev 12.01.06）
    xStr = xStr & "   AND 社員区分 BETWEEN (CASE WHEN " & apintKbn & " = 1 THEN 1 ELSE 0 END) AND (CASE WHEN " & apintKbn & " = 0 THEN 0 ELSE 2 END)"
    xStr = xStr & "   AND 新単価開始日 <= '" & apstrEday & "'"
       
    If cAdoExecSql(xStr, False) = False Then GoTo ErrorHandler
    
    '--- ▼ 新旧交通費を追加（Rev 15.12.03）
    xStr = " UPDATE  M_社員"
    xStr = xStr & " SET 交通費 = 新交通費"
    xStr = xStr & "    ,新交通費 = 0"
    xStr = xStr & "    ,新交通費開始日 ='9999/99/99'"
    xStr = xStr & "    ,ﾕｰｻﾞID = '" & apstrUser & "'"
    xStr = xStr & "    ,更新日付 ='" & apSysDate & "'"
    xStr = xStr & " WHERE 企業CD = " & aplngKigyoCd
    '∞∞∞∞∞∞ FC企業あり↓ ∞∞∞∞∞∞
    If apstrFCKigyo <> "" Then
        xStr = xStr & "   AND 店舗CD IN (SELECT 店舗CD FROM M_店舗 WHERE M_店舗.企業CD=" & aplngKigyoCd
        xStr = xStr & "                                 AND M_店舗.FCｵｰﾅｰ企業CD IN(" & apstrFCKigyo & "))"
    End If
    '∞∞∞∞∞∞ FC企業あり↑ ∞∞∞∞∞∞
    If apstrTenpoList <> "" Then
        xStr = xStr & "   AND 店舗CD IN (" & apstrTenpoList & ")"
    End If
    xStr = xStr & "   AND 社員区分 BETWEEN (CASE WHEN " & apintKbn & " = 1 THEN 1 ELSE 0 END) AND (CASE WHEN " & apintKbn & " = 0 THEN 0 ELSE 2 END)"
    xStr = xStr & "   AND 新交通費開始日 <= '" & apstrEday & "'"
       
    If cAdoExecSql(xStr, False) = False Then GoTo ErrorHandler
    '--- ▲ （Rev 15.12.03）
    
    afShainUpdate = True
    
    Exit Function
'*------------------*
'*   異常終了処理   *
'*------------------*
ErrorHandler:
    If apTranFlg Then
        adoConn.RollbackTrans
        apTranFlg = False
    End If
    
    '--- エラー検知
    Call cInsertErrorInfo(Err.Number, Err.Description, Err.Source, "afShainUpdate", aplngKigyoCd, apstrUser, , , , agstrSessionID, "TBF080")
    
    If dbErrDescription = "" Then
        dbErrDescription = Err.Description
    End If
    Call csPutLog("afShainUpdate", dbErrDescription, "Err_tbf080")
    On Error GoTo 0
End Function

Function afDataCheck() As Boolean
'************************************************************************
'*  関数名　　: afDataCheck()
'*  版数　　　: 001
'*  機能概要　: 勤怠データ/応援データ/勤怠締チェック
'*  引数　　　: 無し
'*  戻り値　　: True:正常 / False:異常
'*  備考　　　:
'*  更新履歴　: 2011/05/09 Ver 001 版数を001とする by 神田
'*          　: Rev 12.01.06 新勤怠管理対応 by 高木
'*            : Rev 15.8.31  №15_035 店舗ごとに部署作成・時間表記対応 by 福岡
'*            : Rev 15.12.03 №15_053 勤怠強制更新対応 by 豊永
'*            : Rev 17.08.02 【保守対応】勤怠締SQLタイムアウト時に正常終了される現象の暫定対応（タイムアウト秒数変更） by 末永
'************************************************************************
Dim xSql        As String
Dim xTempTbl()  As String
Dim xIdx        As Integer

On Error GoTo ErrorHandler

    afDataCheck = False      '戻値初期化
    adoConn.CommandTimeout = 180 'afDataCheck関数内のSQLタイムアウト秒数を180秒に設定（初期タイムアウト秒数でエラーが発生するため。）
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afDataCheck", "ﾃﾞｰﾀﾁｪｯｸ", "tbf080", CInt(agLogFlg))
    
    '**** 勤怠データチェック **********************************************
    xSql = " SELECT B_勤怠F.企業CD FROM B_勤怠F INNER JOIN M_社員"
    xSql = xSql & "                  ON B_勤怠F.企業CD = M_社員.企業CD AND B_勤怠F.社員CD = M_社員.社員CD"
    xSql = xSql & " WHERE B_勤怠F.企業CD =" & aplngKigyoCd
    xSql = xSql & "   AND 勤務区分 IN (0,1)"
    xSql = xSql & "   AND 実労働時間 = 0"
    xSql = xSql & "   AND 年月日 BETWEEN '" & apstrSday & "' AND '" & apstrEday & "'"
    xSql = xSql & "   AND 社員区分 BETWEEN (CASE WHEN " & apintKbn & "= 1 THEN 1 ELSE 0 END)"
    xSql = xSql & "                    AND (CASE WHEN " & apintKbn & "= 0 THEN 0 ELSE 2 END)"
    '∞∞∞∞∞∞ FC企業あり↓ ∞∞∞∞∞∞
    If apstrFCKigyo <> "" Then
        xSql = xSql & "   AND (CASE WHEN M_社員.新店舗開始日 <= '" & apstrEday & "' THEN M_社員.新店舗CD ELSE M_社員.店舗CD END)"
        xSql = xSql & "    IN (SELECT 店舗CD FROM M_店舗 WHERE M_店舗.企業CD=" & aplngKigyoCd
        xSql = xSql & "                                    AND M_店舗.FCｵｰﾅｰ企業CD IN(" & apstrFCKigyo & "))"
    End If
    '∞∞∞∞∞∞ FC企業あり↑ ∞∞∞∞∞∞
    '--- ▼ ﾁｪｯｸ対象の店舗を取得（Rev 12.01.06）
    If apstrTenpoList <> "" Then
        xSql = xSql & "   AND (CASE WHEN M_社員.新店舗開始日 <= '" & apstrEday & "' THEN M_社員.新店舗CD ELSE M_社員.店舗CD END)"
        xSql = xSql & "    IN (" & apstrTenpoList & ")"
    End If
    '--- ▲ （Rev 12.01.06）
   
    Select Case cDaoSel2Mem(xSql, xTempTbl())
    Case SQL_SUCCESS
        agintError = 10
        Exit Function
    Case SQL_DATA_NONE
    Case SQL_NG
        agintError = 990
        Call asErrorSet(Replace(dbErrDescription, "'", ""))
        Call csPutLog("afDataCheck", "勤怠データチェックエラー:" & Replace(dbErrDescription, "'", "") & "【SQL】" & xSql, "tbf080", CInt(agLogFlg))
        Exit Function
    End Select


    '**** 応援データチェック **********************************************
    xSql = " SELECT B_応援F.企業CD FROM B_応援F INNER JOIN M_社員"
    xSql = xSql & "                  ON B_応援F.企業CD = M_社員.企業CD AND B_応援F.社員CD = M_社員.社員CD"
    xSql = xSql & " WHERE B_応援F.企業CD =" & aplngKigyoCd
    xSql = xSql & "   AND 実労働時間 = 0"
    xSql = xSql & "   AND 年月日 BETWEEN '" & apstrSday & "' AND '" & apstrEday & "'"
    xSql = xSql & "   AND 社員区分 BETWEEN (CASE WHEN " & apintKbn & "= 1 THEN 1 ELSE 0 END)"
    xSql = xSql & "                    AND (CASE WHEN " & apintKbn & "= 0 THEN 0 ELSE 2 END)"
    '∞∞∞∞∞∞ FC企業あり↓ ∞∞∞∞∞∞
    If apstrFCKigyo <> "" Then
        xSql = xSql & "   AND (CASE WHEN M_社員.新店舗開始日 <= '" & apstrEday & "' THEN M_社員.新店舗CD ELSE M_社員.店舗CD END)"
        xSql = xSql & "    IN (SELECT 店舗CD FROM M_店舗 WHERE M_店舗.企業CD=" & aplngKigyoCd
        xSql = xSql & "                                    AND M_店舗.FCｵｰﾅｰ企業CD IN(" & apstrFCKigyo & "))"
    End If
    '∞∞∞∞∞∞ FC企業あり↑ ∞∞∞∞∞∞
    '--- ▼ ﾁｪｯｸ対象の店舗を取得（Rev 12.01.06）
    If apstrTenpoList <> "" Then
        xSql = xSql & "   AND (CASE WHEN M_社員.新店舗開始日 <= '" & apstrEday & "' THEN M_社員.新店舗CD ELSE M_社員.店舗CD END)"
        xSql = xSql & "    IN (" & apstrTenpoList & ")"
    End If
    '--- ▲ （Rev 12.01.06）
    
    Select Case cDaoSel2Mem(xSql, xTempTbl())
    Case SQL_SUCCESS
        agintError = 20
        Exit Function
    Case SQL_DATA_NONE
    Case SQL_NG
        agintError = 990
        Call asErrorSet(Replace(dbErrDescription, "'", ""))
        Call csPutLog("afDataCheck", "応援データチェックエラー:" & Replace(dbErrDescription, "'", "") & "【SQL】" & xSql, "tbf080", CInt(agLogFlg))
        Exit Function
    End Select


    '**** 勤怠エラーデータチェック ****************************************
    xSql = " SELECT B_勤怠ｴﾗｰF.企業CD "
    xSql = xSql & " FROM B_勤怠ｴﾗｰF "
    xSql = xSql & " INNER JOIN M_社員 ON (B_勤怠ｴﾗｰF.企業CD = M_社員.企業CD) "
    xSql = xSql & " AND (B_勤怠ｴﾗｰF.社員CD = M_社員.社員CD)"
    xSql = xSql & " WHERE "
    xSql = xSql & "       B_勤怠ｴﾗｰF.企業CD = " & aplngKigyoCd
    xSql = xSql & "   AND B_勤怠ｴﾗｰF.年月日 BETWEEN '" & apstrSday & "' AND '" & apstrEday & "'"
    xSql = xSql & "   AND M_社員.社員区分 BETWEEN (CASE WHEN " & apintKbn & "= 1 THEN 1 ELSE 0 END)"
    xSql = xSql & "                    AND (CASE WHEN " & apintKbn & "= 0 THEN 0 ELSE 2 END)"
    xSql = xSql & "   AND B_勤怠ｴﾗｰF.確認ﾌﾗｸﾞ = 0 AND B_勤怠ｴﾗｰF.ｴﾗｰﾌﾗｸﾞ = 1"
    '--- ▼ ﾁｪｯｸ対象の店舗を取得（Rev 12.01.06）
    If apstrTenpoList <> "" Then
        xSql = xSql & "   AND (CASE WHEN M_社員.新店舗開始日 <= '" & apstrEday & "' THEN M_社員.新店舗CD ELSE M_社員.店舗CD END)"
        xSql = xSql & "    IN (" & apstrTenpoList & ")"
    End If
    '--- ▲ （Rev 12.01.06）
    
    Select Case cDaoSel2Mem(xSql, xTempTbl())
    Case SQL_SUCCESS
        agintError = 30
        Exit Function
    Case SQL_DATA_NONE
    Case SQL_NG
        agintError = 990
        Call asErrorSet(Replace(dbErrDescription, "'", ""))
        Call csPutLog("afDataCheck", "勤怠エラーデータチェックエラー:" & Replace(dbErrDescription, "'", "") & "【SQL】" & xSql, "tbf080", CInt(agLogFlg))
        Exit Function
    End Select


    '**** 応援先部署不明エラーチェック **********************************************
    xSql = " SELECT B_応援F.企業CD FROM B_応援F INNER JOIN M_社員"
    xSql = xSql & "                  ON B_応援F.企業CD = M_社員.企業CD AND B_応援F.社員CD = M_社員.社員CD"
    xSql = xSql & "                  LEFT JOIN VM_店舗別勤怠設定"
    xSql = xSql & "                  ON  B_応援F.企業CD = VM_店舗別勤怠設定.企業CD"
    xSql = xSql & "                  AND B_応援F.店舗CD = VM_店舗別勤怠設定.店舗CD"
    xSql = xSql & "                  LEFT JOIN M_店舗部署設定"
    xSql = xSql & "                  ON  B_応援F.企業CD = M_店舗部署設定.企業CD"
    xSql = xSql & "                  AND B_応援F.店舗CD = M_店舗部署設定.店舗CD"
    xSql = xSql & "                  AND B_応援F.部署CD = M_店舗部署設定.部署CD"
    xSql = xSql & " WHERE B_応援F.企業CD =" & aplngKigyoCd
    xSql = xSql & "   AND VM_店舗別勤怠設定.部署管理単位 = 1"
    xSql = xSql & "   AND M_店舗部署設定.部署CD IS NULL"
    xSql = xSql & "   AND 年月日 BETWEEN '" & apstrSday & "' AND '" & apstrEday & "'"
    xSql = xSql & "   AND 社員区分 BETWEEN (CASE WHEN " & apintKbn & "= 1 THEN 1 ELSE 0 END)"
    xSql = xSql & "                    AND (CASE WHEN " & apintKbn & "= 0 THEN 0 ELSE 2 END)"
    '∞∞∞∞∞∞ FC企業あり↓ ∞∞∞∞∞∞
    If apstrFCKigyo <> "" Then
        xSql = xSql & "   AND (CASE WHEN M_社員.新店舗開始日 <= '" & apstrEday & "' THEN M_社員.新店舗CD ELSE M_社員.店舗CD END)"
        xSql = xSql & "    IN (SELECT 店舗CD FROM M_店舗 WHERE M_店舗.企業CD=" & aplngKigyoCd
        xSql = xSql & "                                    AND M_店舗.FCｵｰﾅｰ企業CD IN(" & apstrFCKigyo & "))"
    End If
    '∞∞∞∞∞∞ FC企業あり↑ ∞∞∞∞∞∞
    If apstrTenpoList <> "" Then
        xSql = xSql & "   AND (CASE WHEN M_社員.新店舗開始日 <= '" & apstrEday & "' THEN M_社員.新店舗CD ELSE M_社員.店舗CD END)"
        xSql = xSql & "    IN (" & apstrTenpoList & ")"
    End If
    
    Select Case cDaoSel2Mem(xSql, xTempTbl())
    Case SQL_SUCCESS
        agintError = 40
        Exit Function
    Case SQL_DATA_NONE
    Case SQL_NG
        agintError = 990
        Call asErrorSet(Replace(dbErrDescription, "'", ""))
        Call csPutLog("afDataCheck", "応援先部署不明エラーチェックエラー:" & Replace(dbErrDescription, "'", "") & "【SQL】" & xSql, "tbf080", CInt(agLogFlg))
        Exit Function
    End Select

    '**** 勤怠締チェック **************************************************
    '--- ▼ 処理対象店舗の勤怠締Fが対象月度より小さいﾃﾞｰﾀの有無でﾁｪｯｸ（Rev 12.01.06）
    xSql = ""
    xSql = xSql & " SELECT"
    xSql = xSql & "     *"
    xSql = xSql & " FROM"
    xSql = xSql & "     B_勤怠締F"
    xSql = xSql & " WHERE"
    xSql = xSql & "         NOT"
    xSql = xSql & "     EXISTS"
    xSql = xSql & "     ("
    xSql = xSql & "         SELECT"
    xSql = xSql & "             *"
    xSql = xSql & "         FROM"
    xSql = xSql & "             B_勤怠締F WK_勤怠締F"
    xSql = xSql & "         WHERE"
    xSql = xSql & "                 WK_勤怠締F.企業CD = B_勤怠締F.企業CD"
    xSql = xSql & "             AND WK_勤怠締F.店舗CD = B_勤怠締F.店舗CD"
    xSql = xSql & "             AND WK_勤怠締F.企業CD = " & aplngKigyoCd
    '--- ﾁｪｯｸ対象の店舗
    If apstrFCKigyo <> "" Then
        xSql = xSql & "         AND WK_勤怠締F.店舗CD IN "
        xSql = xSql & "                 (SELECT 店舗CD FROM M_店舗"
        xSql = xSql & "                  WHERE M_店舗.企業CD=" & aplngKigyoCd
        xSql = xSql & "                  AND M_店舗.FCｵｰﾅｰ企業CD IN(" & apstrFCKigyo & "))"
    Else
        If apintAllTenpoFlg = 0 Then
        '--- 対象が企業全店舗
            xSql = xSql & "     AND WK_勤怠締F.店舗CD =0"
        Else
        '--- 対象が企業店舗一部
            xSql = xSql & "     AND WK_勤怠締F.店舗CD IN (" & apstrTenpoList & ")"
        End If
    End If
    xSql = xSql & "             AND"
    xSql = xSql & "             ("
    xSql = xSql & "                 CASE"
    xSql = xSql & "                 WHEN " & apintKbn & " = 0 THEN WK_勤怠締F.締年月度"
    xSql = xSql & "                 ELSE"
    xSql = xSql & "                 WK_勤怠締F.締年月度PA"
    xSql = xSql & "                 END"
    xSql = xSql & "             )"
    xSql = xSql & "             = '" & apstrShime & "'"
    xSql = xSql & "     )"
    xSql = xSql & "     AND B_勤怠締F.企業CD = " & aplngKigyoCd
    '--- ﾁｪｯｸ対象の店舗
    If apstrFCKigyo <> "" Then
        xSql = xSql & " AND B_勤怠締F.店舗CD IN "
        xSql = xSql & "         (SELECT 店舗CD FROM M_店舗"
        xSql = xSql & "         WHERE M_店舗.企業CD=" & aplngKigyoCd
        xSql = xSql & "         AND M_店舗.FCｵｰﾅｰ企業CD IN(" & apstrFCKigyo & "))"
    Else
        If apintAllTenpoFlg = 0 Then
        '--- 対象が企業全店舗
            xSql = xSql & " AND B_勤怠締F.店舗CD =0"
        Else
        '--- 対象が企業店舗一部
            xSql = xSql & " AND B_勤怠締F.店舗CD IN (" & apstrTenpoList & ")"
        End If
    End If
    
    Select Case cDaoSel2Mem(xSql, xTempTbl())
    Case SQL_NG
        agintError = 990
        Call asErrorSet(Replace(dbErrDescription, "'", ""))
        Call csPutLog("afDataCheck", "勤怠締チェックエラー:" & Replace(dbErrDescription, "'", "") & "【SQL】" & xSql, "tbf080", CInt(agLogFlg))
        Exit Function
    Case SQL_DATA_NONE
        'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
        Call csPutLog("afDataCheck", "既に締められています", "tbf080", CInt(agLogFlg))
        Call asErrorSet("既に締められています 企業:" & aplngKigyoCd)
        Exit Function
    Case SQL_SUCCESS
        '--- 対象店舗に未締の店舗あり
    End Select
    '--- ▲ （Rev 12.01.06）
    
    adoConn.CommandTimeout = 30 'SQLタイムアウト秒数を初期値に戻す
    afDataCheck = True
    
    Exit Function
    
'*------------------*
'*   異常終了処理   *
'*------------------*
ErrorHandler:
    If apTranFlg Then
        adoConn.RollbackTrans
        apTranFlg = False
    End If
    
    '--- エラー検知
    Call cInsertErrorInfo(Err.Number, Err.Description, Err.Source, "afDataCheck", aplngKigyoCd, apstrUser, , , , agstrSessionID, "TBF080")
    
    If dbErrDescription = "" Then
        dbErrDescription = Err.Description
    End If
    Call csPutLog("afDataCheck", dbErrDescription, "Err_tbf080")
    On Error GoTo 0
End Function

Function afShainRireki()
'************************************************************************
'*  関数名　　: afShainRireki()
'*  版数　　　: 001
'*  機能概要　: M_月度別社員履歴の登録
'*  引数　　　: 無し
'*  戻り値　　: True:成功 / False:失敗
'*  備考　　　:
'*  更新履歴　: 2011/05/09 Ver 001 版数を001とする by 神田
'*            : Rev 15.12.03 №15_053 勤怠強制更新対応 by 豊永
'*            : Rev 22.1.18  【保守対応】シフト管理表示用社員CD使用可能対応リリース後対応 by tamura
'************************************************************************
Dim xStr As String      'SQL
Dim xKoumoku As String  '項目名

On Error GoTo ErrorHandler
    
    afShainRireki = False      '戻値初期化
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afShainRireki", "社員履歴作成", "tbf080", CInt(agLogFlg))
    
    'M_月度別社員履歴を削除
    xStr = " DELETE FROM M_月度別社員履歴"
    xStr = xStr & " WHERE 企業CD = " & aplngKigyoCd
    xStr = xStr & "   AND 締年月度 = '" & apstrShime & "'"
    If apintKbn = 0 Then '社員
        xStr = xStr & "   AND 社員区分=0"
    Else                 'PA
        xStr = xStr & "   AND 社員区分<>0"
    End If
    '--- ▼ 条件削除(入社日前、退社後のﾃﾞｰﾀがありえるため) （Rev 12.01.06）
''    xStr = xStr & "   AND 退社年月日 >= '" & apstrSday & "' AND 入社年月日 <= '" & apstrEday & "' "
    '--- ▲ （Rev 12.01.06）
    '∞∞∞∞∞∞ FC企業あり↓ ∞∞∞∞∞∞
    If apstrFCKigyo <> "" Then
        xStr = xStr & "   AND (CASE WHEN M_月度別社員履歴.新店舗開始日 <= '" & apstrEday & "' THEN M_月度別社員履歴.新店舗CD ELSE M_月度別社員履歴.店舗CD END)"
        xStr = xStr & "        IN (SELECT 店舗CD FROM M_店舗"
        xStr = xStr & "                          WHERE M_店舗.企業CD=" & aplngKigyoCd
        xStr = xStr & "                          AND M_店舗.FCｵｰﾅｰ企業CD IN(" & apstrFCKigyo & "))"
    End If
    '∞∞∞∞∞∞ FC企業あり↑ ∞∞∞∞∞∞
    '--- ▼ ﾁｪｯｸ対象の店舗を取得（Rev 12.01.06）
    If apstrTenpoList <> "" Then
        xStr = xStr & "   AND (CASE WHEN M_月度別社員履歴.新店舗開始日 <= '" & apstrEday & "' THEN M_月度別社員履歴.新店舗CD ELSE M_月度別社員履歴.店舗CD END)"
        xStr = xStr & "    IN (" & apstrTenpoList & ")"
    End If
    '--- ▲ （Rev 12.01.06）
    
    If cAdoExecSql(xStr, False) = False Then GoTo ErrorHandler

    'M_社員の項目を設定
    xKoumoku = ""
    xKoumoku = xKoumoku & ",企業CD"
    xKoumoku = xKoumoku & ",社員CD"
    xKoumoku = xKoumoku & ",社員区分"
    xKoumoku = xKoumoku & ",ID番号"
    xKoumoku = xKoumoku & ",氏名"
    xKoumoku = xKoumoku & ",ｶﾅ氏名"
    xKoumoku = xKoumoku & ",性別"
    xKoumoku = xKoumoku & ",既婚情報"
    xKoumoku = xKoumoku & ",控除"
    xKoumoku = xKoumoku & ",応援区分"
    xKoumoku = xKoumoku & ",ｼﾌﾄ用ﾗﾝｸ"
    xKoumoku = xKoumoku & ",出退勤管理区分"
    xKoumoku = xKoumoku & ",生年月日"
    xKoumoku = xKoumoku & ",郵便番号"
    xKoumoku = xKoumoku & ",住所1"
    xKoumoku = xKoumoku & ",住所2"
    xKoumoku = xKoumoku & ",電話番号"
    xKoumoku = xKoumoku & ",携帯電話番号"
    xKoumoku = xKoumoku & ",ﾒｰﾙｱﾄﾞﾚｽ"
    xKoumoku = xKoumoku & ",入社年月日"
    xKoumoku = xKoumoku & ",退社年月日"
    xKoumoku = xKoumoku & ",新店舗開始日"
    xKoumoku = xKoumoku & ",店舗CD"
    xKoumoku = xKoumoku & ",部署CD"
    xKoumoku = xKoumoku & ",新店舗CD"
    xKoumoku = xKoumoku & ",新部署CD"
    xKoumoku = xKoumoku & ",給与区分"
    xKoumoku = xKoumoku & ",新単価開始日"
    xKoumoku = xKoumoku & ",日給"
    xKoumoku = xKoumoku & ",基本単価"
    xKoumoku = xKoumoku & ",単価1"
    xKoumoku = xKoumoku & ",単価2"
    xKoumoku = xKoumoku & ",単価3"
    xKoumoku = xKoumoku & ",単価4"
    xKoumoku = xKoumoku & ",単価UP適用区分"
    xKoumoku = xKoumoku & ",新日給"
    xKoumoku = xKoumoku & ",新単価UP適用区分"
    xKoumoku = xKoumoku & ",新基本単価"
    xKoumoku = xKoumoku & ",新単価1"
    xKoumoku = xKoumoku & ",新単価2"
    xKoumoku = xKoumoku & ",新単価3"
    xKoumoku = xKoumoku & ",新単価4"
    xKoumoku = xKoumoku & ",交通費区分"
    xKoumoku = xKoumoku & ",交通費"
    xKoumoku = xKoumoku & ",出勤区分0"
    xKoumoku = xKoumoku & ",出勤時間開始0"
    xKoumoku = xKoumoku & ",出勤時間終了0"
    xKoumoku = xKoumoku & ",出勤区分1"
    xKoumoku = xKoumoku & ",出勤時間開始1"
    xKoumoku = xKoumoku & ",出勤時間終了1"
    xKoumoku = xKoumoku & ",出勤区分2"
    xKoumoku = xKoumoku & ",出勤時間開始2"
    xKoumoku = xKoumoku & ",出勤時間終了2"
    xKoumoku = xKoumoku & ",出勤区分3"
    xKoumoku = xKoumoku & ",出勤時間開始3"
    xKoumoku = xKoumoku & ",出勤時間終了3"
    xKoumoku = xKoumoku & ",出勤区分4"
    xKoumoku = xKoumoku & ",出勤時間開始4"
    xKoumoku = xKoumoku & ",出勤時間終了4"
    xKoumoku = xKoumoku & ",出勤区分5"
    xKoumoku = xKoumoku & ",出勤時間開始5"
    xKoumoku = xKoumoku & ",出勤時間終了5"
    xKoumoku = xKoumoku & ",出勤区分6"
    xKoumoku = xKoumoku & ",出勤時間開始6"
    xKoumoku = xKoumoku & ",出勤時間終了6"
    xKoumoku = xKoumoku & ",出勤区分7"
    xKoumoku = xKoumoku & ",出勤時間開始7"
    xKoumoku = xKoumoku & ",出勤時間終了7"
    xKoumoku = xKoumoku & ",基本開始時間0"
    xKoumoku = xKoumoku & ",基本終了時間0"
    xKoumoku = xKoumoku & ",基本勤務時間0"
    xKoumoku = xKoumoku & ",基本開始時間1"
    xKoumoku = xKoumoku & ",基本終了時間1"
    xKoumoku = xKoumoku & ",基本勤務時間1"
    xKoumoku = xKoumoku & ",基本開始時間2"
    xKoumoku = xKoumoku & ",基本終了時間2"
    xKoumoku = xKoumoku & ",基本勤務時間2"
    xKoumoku = xKoumoku & ",基本開始時間3"
    xKoumoku = xKoumoku & ",基本終了時間3"
    xKoumoku = xKoumoku & ",基本勤務時間3"
    xKoumoku = xKoumoku & ",基本開始時間4"
    xKoumoku = xKoumoku & ",基本終了時間4"
    xKoumoku = xKoumoku & ",基本勤務時間4"
    xKoumoku = xKoumoku & ",基本開始時間5"
    xKoumoku = xKoumoku & ",基本終了時間5"
    xKoumoku = xKoumoku & ",基本勤務時間5"
    xKoumoku = xKoumoku & ",基本開始時間6"
    xKoumoku = xKoumoku & ",基本終了時間6"
    xKoumoku = xKoumoku & ",基本勤務時間6"
    xKoumoku = xKoumoku & ",基本開始時間7"
    xKoumoku = xKoumoku & ",基本終了時間7"
    xKoumoku = xKoumoku & ",基本勤務時間7"
    xKoumoku = xKoumoku & ",休憩開始時間0"
    xKoumoku = xKoumoku & ",休憩終了時間0"
    xKoumoku = xKoumoku & ",休憩開始時間1"
    xKoumoku = xKoumoku & ",休憩終了時間1"
    xKoumoku = xKoumoku & ",休憩開始時間2"
    xKoumoku = xKoumoku & ",休憩終了時間2"
    xKoumoku = xKoumoku & ",休憩開始時間3"
    xKoumoku = xKoumoku & ",休憩終了時間3"
    xKoumoku = xKoumoku & ",休憩開始時間4"
    xKoumoku = xKoumoku & ",休憩終了時間4"
    xKoumoku = xKoumoku & ",休憩開始時間5"
    xKoumoku = xKoumoku & ",休憩終了時間5"
    xKoumoku = xKoumoku & ",休憩開始時間6"
    xKoumoku = xKoumoku & ",休憩終了時間6"
    xKoumoku = xKoumoku & ",休憩開始時間7"
    xKoumoku = xKoumoku & ",休憩終了時間7"
    xKoumoku = xKoumoku & ",本部承認区分"
    xKoumoku = xKoumoku & ",管理区分"
    xKoumoku = xKoumoku & ",月給"
    xKoumoku = xKoumoku & ",新月給"
    xKoumoku = xKoumoku & ",備考"
    xKoumoku = xKoumoku & ",管理区分2"
    xKoumoku = xKoumoku & ",管理区分3"
    xKoumoku = xKoumoku & ",評価"
    xKoumoku = xKoumoku & ",交通費上限"

    '--- ▼ 履歴項目の追加（Rev 15.12.03）
    xKoumoku = xKoumoku & ",ﾀｲﾑﾚｺｰﾀﾞｰﾊﾟｽﾜｰﾄﾞ"
    xKoumoku = xKoumoku & ",研修者区分"
    xKoumoku = xKoumoku & ",研修完了日"
    xKoumoku = xKoumoku & ",研修期間設定区分"
    xKoumoku = xKoumoku & ",研修期間区分"
    xKoumoku = xKoumoku & ",研修在籍期間月日区分"
    xKoumoku = xKoumoku & ",研修期間"
    xKoumoku = xKoumoku & ",出勤ｼﾌﾄﾊﾟﾀｰﾝCD0"
    xKoumoku = xKoumoku & ",出勤ｼﾌﾄﾊﾟﾀｰﾝCD1"
    xKoumoku = xKoumoku & ",出勤ｼﾌﾄﾊﾟﾀｰﾝCD2"
    xKoumoku = xKoumoku & ",出勤ｼﾌﾄﾊﾟﾀｰﾝCD3"
    xKoumoku = xKoumoku & ",出勤ｼﾌﾄﾊﾟﾀｰﾝCD4"
    xKoumoku = xKoumoku & ",出勤ｼﾌﾄﾊﾟﾀｰﾝCD5"
    xKoumoku = xKoumoku & ",出勤ｼﾌﾄﾊﾟﾀｰﾝCD6"
    xKoumoku = xKoumoku & ",出勤ｼﾌﾄﾊﾟﾀｰﾝCD7"
    xKoumoku = xKoumoku & ",休憩開始時間0_2"
    xKoumoku = xKoumoku & ",休憩終了時間0_2"
    xKoumoku = xKoumoku & ",休憩開始時間0_3"
    xKoumoku = xKoumoku & ",休憩終了時間0_3"
    xKoumoku = xKoumoku & ",休憩開始時間1_2"
    xKoumoku = xKoumoku & ",休憩終了時間1_2"
    xKoumoku = xKoumoku & ",休憩開始時間1_3"
    xKoumoku = xKoumoku & ",休憩終了時間1_3"
    xKoumoku = xKoumoku & ",休憩開始時間2_2"
    xKoumoku = xKoumoku & ",休憩終了時間2_2"
    xKoumoku = xKoumoku & ",休憩開始時間2_3"
    xKoumoku = xKoumoku & ",休憩終了時間2_3"
    xKoumoku = xKoumoku & ",休憩開始時間3_2"
    xKoumoku = xKoumoku & ",休憩終了時間3_2"
    xKoumoku = xKoumoku & ",休憩開始時間3_3"
    xKoumoku = xKoumoku & ",休憩終了時間3_3"
    xKoumoku = xKoumoku & ",休憩開始時間4_2"
    xKoumoku = xKoumoku & ",休憩終了時間4_2"
    xKoumoku = xKoumoku & ",休憩開始時間4_3"
    xKoumoku = xKoumoku & ",休憩終了時間4_3"
    xKoumoku = xKoumoku & ",休憩開始時間5_2"
    xKoumoku = xKoumoku & ",休憩終了時間5_2"
    xKoumoku = xKoumoku & ",休憩開始時間5_3"
    xKoumoku = xKoumoku & ",休憩終了時間5_3"
    xKoumoku = xKoumoku & ",休憩開始時間6_2"
    xKoumoku = xKoumoku & ",休憩終了時間6_2"
    xKoumoku = xKoumoku & ",休憩開始時間6_3"
    xKoumoku = xKoumoku & ",休憩終了時間6_3"
    xKoumoku = xKoumoku & ",休憩開始時間7_2"
    xKoumoku = xKoumoku & ",休憩終了時間7_2"
    xKoumoku = xKoumoku & ",休憩開始時間7_3"
    xKoumoku = xKoumoku & ",休憩終了時間7_3"
    xKoumoku = xKoumoku & ",労働時間警告管理設定CD"
    xKoumoku = xKoumoku & ",人件費警告金額_万円"
    xKoumoku = xKoumoku & ",パスポート有効期間開始"
    xKoumoku = xKoumoku & ",パスポート有効期間終了"
    xKoumoku = xKoumoku & ",ビザ有効期間開始"
    xKoumoku = xKoumoku & ",ビザ有効期間終了"
    xKoumoku = xKoumoku & ",在留有効期間開始"
    xKoumoku = xKoumoku & ",在留有効期間終了"
    xKoumoku = xKoumoku & ",新交通費開始日"
    xKoumoku = xKoumoku & ",新交通費"
    '--- ▲ （Rev 15.12.03）
    xKoumoku = xKoumoku & ",表示用社員CD"

    'M_社員からM_月度別社員履歴へ
    xStr = "INSERT M_月度別社員履歴("
    xStr = xStr & " 締年月度"
    xStr = xStr & xKoumoku
    xStr = xStr & ",ﾕｰｻﾞID"
    xStr = xStr & ",更新日付"
    xStr = xStr & " )"
    'SELECT
    xStr = xStr & " SELECT"
    xStr = xStr & " '" & apstrShime & "'"
    xStr = xStr & xKoumoku
    xStr = xStr & ",'" & apstrUser & "'"
    xStr = xStr & ",'" & apSysDate & "'"
    'FROM
    xStr = xStr & " FROM (SELECT * "
    xStr = xStr & "       FROM (SELECT *"
    xStr = xStr & "             FROM M_社員"
    xStr = xStr & "             WHERE 企業CD=" & aplngKigyoCd
    If apintKbn = 0 Then '社員
        xStr = xStr & "               AND 社員区分=0"
    Else                 'PA
        xStr = xStr & "               AND 社員区分<>0"
    End If
    '∞∞∞∞∞∞ FC企業あり↓ ∞∞∞∞∞∞
    If apstrFCKigyo <> "" Then
        xStr = xStr & "               AND (CASE WHEN M_社員.新店舗開始日 <= '" & apstrEday & "' THEN M_社員.新店舗CD ELSE M_社員.店舗CD END)"
        xStr = xStr & "                    IN (SELECT 店舗CD FROM M_店舗"
        xStr = xStr & "                                      WHERE M_店舗.企業CD=" & aplngKigyoCd
        xStr = xStr & "                                        AND M_店舗.FCｵｰﾅｰ企業CD IN(" & apstrFCKigyo & "))"
    End If
    '∞∞∞∞∞∞ FC企業あり↑ ∞∞∞∞∞∞
    '--- ▼ ﾁｪｯｸ対象の店舗を取得（Rev 12.01.06）
    If apstrTenpoList <> "" Then
        xStr = xStr & "               AND (CASE WHEN M_社員.新店舗開始日 <= '" & apstrEday & "' THEN M_社員.新店舗CD ELSE M_社員.店舗CD END)"
        xStr = xStr & "                    IN (" & apstrTenpoList & ")"
    End If
    '--- 条件削除(入社日前、退社後のﾃﾞｰﾀがありえるため)
''    xStr = xStr & "               AND 退社年月日 >= '" & apstrSday & "' AND 入社年月日 <= '" & apstrEday & "' "
    '--- ▲ （Rev 12.01.06）
    xStr = xStr & "            ) WK_従業員"
    xStr = xStr & "       WHERE CASE WHEN WK_従業員.新店舗開始日 <= '" & apstrEday & "' THEN WK_従業員.新店舗CD ELSE WK_従業員.店舗CD END"
    xStr = xStr & "                  IN (SELECT 店舗CD FROM M_店舗"
    xStr = xStr & "                                   WHERE 企業CD=" & aplngKigyoCd
    '∞∞∞∞∞∞ FC企業あり↓ ∞∞∞∞∞∞
    If apstrFCKigyo <> "" Then
        xStr = xStr & "                                   AND M_店舗.FCｵｰﾅｰ企業CD IN(" & apstrFCKigyo & ")"
    End If
    '∞∞∞∞∞∞ FC企業あり↑ ∞∞∞∞∞∞
    '--- ▼ ﾁｪｯｸ対象の店舗を取得（Rev 12.01.06）
    If apstrTenpoList <> "" Then
        xStr = xStr & "                                   AND M_店舗.店舗CD IN(" & apstrTenpoList & ")"
    End If
    '--- ▲ （Rev 12.01.06）
    xStr = xStr & "                     )"
    xStr = xStr & "      ) WK_対象従業員"

    If cAdoExecSql(xStr, False) = False Then GoTo ErrorHandler
       
    afShainRireki = True
    
    Exit Function
'*------------------*
'*   異常終了処理    *
'*------------------*
ErrorHandler:
    If apTranFlg Then
        adoConn.RollbackTrans
        apTranFlg = False
    End If
    
    '--- エラー検知
    Call cInsertErrorInfo(Err.Number, Err.Description, Err.Source, "afShainRireki", aplngKigyoCd, apstrUser, , , , agstrSessionID, "TBF080")
    
    If dbErrDescription = "" Then
        dbErrDescription = Err.Description
    End If
    Call csPutLog("afShainRireki", dbErrDescription & "【SQL】" & xStr, "Err_tbf080")
    On Error GoTo 0
End Function

Function afGetTenpoList() As Boolean
'************************************************************************
'*  関数名　　: afGetTenpoList()
'*  機能概要　: 対象店舗ﾃﾞｰﾀ取得
'*  引数　　　:
'*  戻り値　　: True:正常 / False:異常
'*  備考　　　:
'*  更新履歴　: Rev 12.01.06 新規作成 by 高木
'*            : Rev 15.12.03 №15_053 勤怠強制更新対応 by 豊永
'************************************************************************
Dim xSql        As String
Dim xTempTbl()  As String
Dim xIdx        As Integer

On Error GoTo ErrorHandler

    afGetTenpoList = False      '戻値初期化

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afGetTenpoList", "対象店舗ﾃﾞｰﾀ取得", "tbf080", CInt(agLogFlg))
    
    '■ﾁｪｯｸ対象の店舗を取得
    xSql = ""
    xSql = xSql & " SELECT"
    xSql = xSql & "     店舗CD"
    xSql = xSql & " FROM"
    xSql = xSql & "     WM_単価時間設定"
    xSql = xSql & " WHERE"
    xSql = xSql & "         企業CD = " & aplngKigyoCd
    xSql = xSql & "     AND SESSIONID = '" & agstrSessionID & "'"
    xSql = xSql & "     AND 作成日時 = '" & agstrSakuseiYMD & "'"
    xSql = xSql & " GROUP BY"
    xSql = xSql & "     店舗CD"
    
    Select Case cDaoSel2Mem(xSql, apstrTenpoData())
    Case SQL_NG
        Call asErrorSet(Replace(dbErrDescription, "'", ""))
        Call csPutLog("afGetTenpoList", dbErrDescription & " 【SQL】" & xSql, "Err_tbf080")
        Exit Function
    Case SQL_DATA_NONE
        apstrTenpoList = ""
    Case SQL_SUCCESS
        For xIdx = 0 To UBound(apstrTenpoData, 2)
            If xIdx > 0 Then apstrTenpoList = apstrTenpoList & ","
            
            apstrTenpoList = apstrTenpoList & apstrTenpoData(0, xIdx)
        Next
    End Select
    
    '■取得の対象店舗が全店舗かの判断
    xSql = ""
    xSql = xSql & " SELECT"
    xSql = xSql & "     'X'"
    xSql = xSql & " FROM"
    xSql = xSql & "     ("
    xSql = xSql & "         SELECT"
    xSql = xSql & "             表示企業CD AS 企業CD"
    xSql = xSql & "             ,表示店舗CD AS 店舗CD"
    xSql = xSql & "         FROM"
    xSql = xSql & "             MT_店舗選択表示"
    xSql = xSql & "         WHERE"
    xSql = xSql & "                 ﾛｸﾞｵﾝ企業CD = " & aplngKigyoCd
    xSql = xSql & "             AND 表示切替日 >= '" & apstrKitenbi & "'"
    xSql = xSql & "     )"
    xSql = xSql & "     WK_店舗"
    xSql = xSql & " WHERE"
    xSql = xSql & "     NOT EXISTS"
    xSql = xSql & "     ("
    xSql = xSql & "      SELECT"
    xSql = xSql & "          'X'"
    xSql = xSql & "      FROM"
    xSql = xSql & "          M_店舗"
    xSql = xSql & "      WHERE"
    xSql = xSql & "              M_店舗.企業CD = WK_店舗.企業CD"
    xSql = xSql & "          AND M_店舗.店舗CD = WK_店舗.店舗CD"
    xSql = xSql & "          AND M_店舗.店舗CD IN (" & apstrTenpoList & ")"
    xSql = xSql & "     )"
    
    Select Case cDaoSel2Mem(xSql, xTempTbl)
    Case SQL_NG 'エラー
        Call asErrorSet(Replace(dbErrDescription, "'", ""))
        Call csPutLog("afGetTenpoList", dbErrDescription & " 【SQL】" & xSql, "Err_tbf080")
        Exit Function
    
    Case SQL_SUCCESS
    '--- 対象店舗が全店舗でない
        apintAllTenpoFlg = 1
    
    Case Else   '--- SQL_DATA_NONE
    '--- 対象店舗が全店舗
        apintAllTenpoFlg = 0
    End Select

    afGetTenpoList = True
    
    Exit Function
    
'*------------------*
'*   異常終了処理   *
'*------------------*
ErrorHandler:
    If apTranFlg Then
        adoConn.RollbackTrans
        apTranFlg = False
    End If
    
    '--- エラー検知
    Call cInsertErrorInfo(Err.Number, Err.Description, Err.Source, "afGetTenpoList", aplngKigyoCd, apstrUser, , , , agstrSessionID, "TBF080")
    
    If dbErrDescription = "" Then
        dbErrDescription = Err.Description
    End If
    Call csPutLog("afGetTenpoList", dbErrDescription, "Err_tbf080")
    On Error GoTo 0
End Function

Function afDataCheck_Kaizyo(ByRef rSql As String) As Boolean
'************************************************************************
'*  関数名　　: afDataCheck_Kaizyo()
'*  機能概要　: 社員マスタ履歴チェック
'*  引数　　　: rSql    :月度別社員履歴のSQL
'*  戻り値　　: True:正常 / False:異常
'*  備考　　　:
'*  更新履歴　: Rev 12.01.06 新規作成 by 高木
'*            : Rev 15.12.03 №15_053 勤怠強制更新対応 by 豊永
'*            : Rev 17.08.02 【保守対応】勤怠締SQLタイムアウト時に正常終了される現象の暫定対応（タイムアウト秒数変更） by 末永
'************************************************************************
Dim xSql        As String
Dim xTempTbl()  As String

On Error GoTo ErrorHandler

    afDataCheck_Kaizyo = False      '戻値初期化

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afDataCheck_Kaizyo", "【解除】ﾃﾞｰﾀﾁｪｯｸ", "tbf080", CInt(agLogFlg))
    
    '■社員マスタ履歴ﾁｪｯｸ①
    xSql = ""
    xSql = xSql & " SELECT"
    xSql = xSql & "     M_月度別社員履歴.*"
    xSql = xSql & " FROM"
    xSql = xSql & "     M_社員"
    xSql = xSql & "     LEFT JOIN"
    xSql = xSql & "     M_月度別社員履歴"
    xSql = xSql & "     ON"
    xSql = xSql & "     M_月度別社員履歴.企業CD = M_社員.企業CD"
    xSql = xSql & "     AND M_月度別社員履歴.社員CD = M_社員.社員CD"
    xSql = xSql & " WHERE"
    xSql = xSql & "         M_社員.企業CD = " & aplngKigyoCd
    xSql = xSql & "     AND M_月度別社員履歴.締年月度 = '" & apstrShime & "'"
    xSql = xSql & "     AND M_月度別社員履歴.社員区分 BETWEEN (CASE WHEN " & apintKbn & " = 1 THEN 1 ELSE 0 END)"
    xSql = xSql & "                             AND (CASE WHEN " & apintKbn & " = 0 THEN 0 ELSE 2 END)"
    '--- FC企業指定の場合
    If apstrFCKigyo <> "" Then
        xSql = xSql & " AND (CASE WHEN M_月度別社員履歴.新店舗開始日 <= '" & apstrEday & "' THEN"
        xSql = xSql & "         M_月度別社員履歴.新店舗CD"
        xSql = xSql & "      ELSE"
        xSql = xSql & "         M_月度別社員履歴.店舗CD"
        xSql = xSql & "      END"
        xSql = xSql & "      ) IN (SELECT 店舗CD FROM M_店舗"
        xSql = xSql & "            WHERE M_店舗.企業CD = " & aplngKigyoCd
        xSql = xSql & "              AND M_店舗.FCｵｰﾅｰ企業CD IN (" & apstrFCKigyo & "))"
    End If
    '--- 店舗指定の場合（企業単位が複数）
    If apstrTenpoList <> "" Then
        xSql = xSql & " AND (CASE WHEN M_月度別社員履歴.新店舗開始日 <= '" & apstrEday & "' THEN"
        xSql = xSql & "         M_月度別社員履歴.新店舗CD"
        xSql = xSql & "      ELSE"
        xSql = xSql & "         M_月度別社員履歴.店舗CD"
        xSql = xSql & "      END"
        xSql = xSql & "      ) IN (" & apstrTenpoList & ")"
    End If
    
    '--- 引継ぎSQLをｾｯﾄ
    rSql = xSql
    
    '--- 取得ﾃﾞｰﾀのｿｰﾄ
    xSql = xSql & " ORDER BY M_月度別社員履歴.企業CD, M_月度別社員履歴.社員CD"
   
    Select Case cDaoSel2Mem(xSql, asptrSyainHistData())
    Case SQL_NG
        agintError = 991
        Call asErrorSet(Replace(dbErrDescription, "'", ""))
        Exit Function
    Case SQL_DATA_NONE
        agintError = 11
        Exit Function
    Case Else '--- SQL_SUCCESS
    End Select

    '■勤怠締集計ﾁｪｯｸ
    '--- 解除される従業員は締解除月度より後のデータがないこと（所属店舗が変わったときなどにありうる）
    '--- ﾁｪｯｸ①で取得した従業員の所青く店舗の解除月度より新しい締状況の有無を取得
    xSql = ""
    xSql = xSql & " SELECT"
    xSql = xSql & "     社員CD"
    xSql = xSql & " FROM"
    xSql = xSql & "     B_勤怠締集計F"
    xSql = xSql & " WHERE"
    xSql = xSql & "     EXISTS"
    xSql = xSql & "     ("
    xSql = xSql & "      SELECT 'X' FROM (" & rSql & ") WK_社員履歴"
    xSql = xSql & "      WHERE "
    xSql = xSql & "             WK_社員履歴.企業CD = B_勤怠締集計F.企業CD"
    xSql = xSql & "         AND WK_社員履歴.社員CD = B_勤怠締集計F.社員CD"
    xSql = xSql & "         AND B_勤怠締集計F.年月 > '" & apstrShime & "'"
    xSql = xSql & "     )"
    
    Select Case cDaoSel2Mem(xSql, xTempTbl())
    Case SQL_NG
        agintError = 991
        Call asErrorSet(Replace(dbErrDescription, "'", ""))
        Exit Function
    Case SQL_SUCCESS
        agintError = 21
        Exit Function
    Case Else '--- SQL_DATA_NONE
    End Select
    
    afDataCheck_Kaizyo = True
    
    Exit Function
    
'*------------------*
'*   異常終了処理   *
'*------------------*
ErrorHandler:
    If apTranFlg Then
        adoConn.RollbackTrans
        apTranFlg = False
    End If
    
    '--- エラー検知
    Call cInsertErrorInfo(Err.Number, Err.Description, Err.Source, "afDataCheck_Kaizyo", aplngKigyoCd, apstrUser, , , , agstrSessionID, "TBF080")
    
    If dbErrDescription = "" Then
        dbErrDescription = Err.Description
    End If
    Call csPutLog("afDataCheck_Kaizyo", dbErrDescription, "Err_tbf080")
    On Error GoTo 0
End Function

Function afDelKintaiShimeSum(ByVal vSql As String) As Boolean
'************************************************************************
'*  関数名　　: afDelKintaiShimeSum()
'*  機能概要　: 勤怠締集計ﾃﾞｰﾀの削除
'*  引数　　　: vSql    :月度別社員履歴のSQL
'*  戻り値　　: True:正常 / False:異常
'*  備考　　　:
'*  更新履歴　: Rev 12.01.06 新規作成 by 高木
'*            : Rev 15.12.03 №15_053 勤怠強制更新対応 by 豊永
'************************************************************************
Dim xSql        As String
Dim xTempTbl()  As String
Dim xWhere      As String

On Error GoTo ErrorHandler

    afDelKintaiShimeSum = False      '戻値初期化

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afDelKintaiShimeSum", "【解除】勤怠締集計ﾃﾞｰﾀの削除", "tbf080", CInt(agLogFlg))
    
    '■B_勤怠締集計Fを削除
    xSql = ""
    xSql = xSql & " DELETE FROM B_勤怠締集計F"
    xSql = xSql & " WHERE"
    xSql = xSql & "     EXISTS"
    xSql = xSql & "     ("
    xSql = xSql & "      SELECT 'X' FROM (" & vSql & ") WK_社員履歴"
    xSql = xSql & "      WHERE "
    xSql = xSql & "             WK_社員履歴.企業CD = B_勤怠締集計F.企業CD"
    xSql = xSql & "         AND WK_社員履歴.社員CD = B_勤怠締集計F.社員CD"
    xSql = xSql & "         AND WK_社員履歴.締年月度 = B_勤怠締集計F.年月"
    xSql = xSql & "     )"
    
    If cAdoExecSql(xSql, False) = False Then GoTo ErrorHandler

    afDelKintaiShimeSum = True
    
    Exit Function
    
'*------------------*
'*   異常終了処理   *
'*------------------*
ErrorHandler:
    If apTranFlg Then
        adoConn.RollbackTrans
        apTranFlg = False
    End If
    
    '--- エラー検知
    Call cInsertErrorInfo(Err.Number, Err.Description, Err.Source, "afDelKintaiShimeSum", aplngKigyoCd, apstrUser, , , , agstrSessionID, "TBF080")
    
    If dbErrDescription = "" Then
        dbErrDescription = Err.Description
    End If
    Call csPutLog("afDelKintaiShimeSum", dbErrDescription, "Err_tbf080")
    On Error GoTo 0
End Function

Function afReturnKintaiShime() As Boolean
'************************************************************************
'*  関数名　　: afReturnKintaiShime()
'*  機能概要　: 勤怠締ﾃﾞｰﾀの締年月戻し処理
'*  引数　　　:
'*  戻り値　　: True:正常 / False:異常
'*  備考　　　:
'*  更新履歴　: Rev 12.01.06 新規作成 by 高木
'*            : Rev 15.12.03 №15_053 勤怠強制更新対応 by 豊永
'************************************************************************
Dim xSql        As String
Dim xTempTbl()  As String
Dim xIdx        As Integer
Dim xZenYear    As String

On Error GoTo ErrorHandler

    afReturnKintaiShime = False      '戻値初期化

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afReturnKintaiShime", "【解除】勤怠締ﾃﾞｰﾀの締年月戻し処理", "tbf080", CInt(agLogFlg))
    
    xZenYear = Format(DateAdd("m", -1, apstrShime & "/01"), "yyyy/mm")
    
    '■勤怠締ﾌｧｲﾙ戻し処理
    '■締解除対象が企業全体が締まっているか(店舗=0のﾃﾞｰﾀ有無)
    xSql = ""
    xSql = xSql & " SELECT"
    xSql = xSql & "     企業CD"
    xSql = xSql & " FROM"
    xSql = xSql & "     B_勤怠締F"
    xSql = xSql & " WHERE "
    xSql = xSql & "         企業CD = " & aplngKigyoCd
    xSql = xSql & "     AND 店舗CD = 0"
    xSql = xSql & "     AND (締年月度 = '" & apstrShime & "' OR 締年月度PA = '" & apstrShime & "')"
    
    Select Case cDaoSel2Mem(xSql, xTempTbl())
    Case SQL_NG
        Call asErrorSet(Replace(dbErrDescription, "'", ""))
        Exit Function
    Case SQL_DATA_NONE
    '--- 企業全体が締められていない
        
        '--- 「処理対象店舗」のﾃﾞｰﾀ更新
        xSql = ""
        xSql = xSql & " UPDATE B_勤怠締F SET "
        If agintError = 0 Then
            xSql = xSql & " 締年月度 = (CASE WHEN " & apintKbn & "= 1 THEN 締年月度 ELSE '" & xZenYear & "' END)"
            xSql = xSql & " ,締年月度PA = (CASE WHEN " & apintKbn & "= 0 THEN 締年月度PA ELSE '" & xZenYear & "' END) ,"
        End If
        xSql = xSql & "     処理中ﾌﾗｸﾞ = (CASE WHEN " & apintKbn & " = 1 THEN 処理中ﾌﾗｸﾞ ELSE 0 END)"
        xSql = xSql & "     ,処理中ﾌﾗｸﾞPA = (CASE WHEN " & apintKbn & " = 0 THEN 処理中ﾌﾗｸﾞPA ELSE 0 END)"
        xSql = xSql & "     ,結果CD = (CASE WHEN " & apintKbn & " = 1 THEN 結果CD ELSE " & agintError & " END)"
        xSql = xSql & "     ,結果CDPA = (CASE WHEN " & apintKbn & " = 0 THEN 結果CDPA ELSE " & agintError & " END)"
        xSql = xSql & "     ,ﾕｰｻﾞID = '" & apstrUser & "'"
        xSql = xSql & "     ,更新日付 = '" & apSysDate & "' "
        xSql = xSql & " WHERE"
        xSql = xSql & "         企業CD = " & aplngKigyoCd
        '--- FC企業指定の場合
        If apstrFCKigyo <> "" Then
            xSql = xSql & " AND (店舗CD IN (SELECT 店舗CD FROM M_店舗"
            xSql = xSql & "                   WHERE M_店舗.企業CD=" & aplngKigyoCd
            xSql = xSql & "                     AND M_店舗.FCｵｰﾅｰ企業CD IN(" & apstrFCKigyo & "))) "
        End If
        '--- 店舗指定の場合（企業単位が複数）
        If apstrTenpoList <> "" Then
            xSql = xSql & " AND (店舗CD IN (" & apstrTenpoList & "))"
        End If
        xSql = xSql & "     AND (CASE WHEN " & apintKbn & " = 0 THEN 締年月度 ELSE 締年月度PA END) = '" & apstrShime & "'"
        
        If cAdoExecSql(xSql, False) = False Then GoTo ErrorHandler
    
    Case Else '---SQL_SUCCESS
    '--- 企業全体が締められている
        
        xSql = ""
        xSql = xSql & " SELECT"
        xSql = xSql & "     企業CD"
        xSql = xSql & " FROM"
        xSql = xSql & "     B_勤怠締F"
        xSql = xSql & " WHERE "
        xSql = xSql & "         企業CD = " & aplngKigyoCd
        xSql = xSql & "     AND 店舗CD <> 0"
        
        Select Case cDaoSel2Mem(xSql, xTempTbl())
        Case SQL_NG
            Call asErrorSet(Replace(dbErrDescription, "'", ""))
            Exit Function
        Case SQL_SUCCESS
        '--- ﾃﾞｰﾀ有
        
            '--- 「店舗=0」、「処理対象店舗」のﾃﾞｰﾀ更新
            '--- ①対象店舗分の更新
            xSql = ""
            xSql = xSql & " UPDATE B_勤怠締F SET "
            If agintError = 0 Then
                xSql = xSql & " 締年月度 = (CASE WHEN " & apintKbn & "= 1 THEN ISNULL(締年月度, '" & apstrShime & "') ELSE '" & xZenYear & "' END)"
                xSql = xSql & " ,締年月度PA = (CASE WHEN " & apintKbn & "= 0 THEN ISNULL(締年月度PA, '" & apstrShime & "') ELSE '" & xZenYear & "' END) ,"
            End If
            xSql = xSql & "     処理中ﾌﾗｸﾞ = (CASE WHEN " & apintKbn & " = 1 THEN 処理中ﾌﾗｸﾞ ELSE 0 END)"
            xSql = xSql & "     ,処理中ﾌﾗｸﾞPA = (CASE WHEN " & apintKbn & " = 0 THEN 処理中ﾌﾗｸﾞPA ELSE 0 END)"
            xSql = xSql & "     ,結果CD = (CASE WHEN " & apintKbn & " = 1 THEN 結果CD ELSE " & agintError & " END)"
            xSql = xSql & "     ,結果CDPA = (CASE WHEN " & apintKbn & " = 0 THEN 結果CDPA ELSE " & agintError & " END)"
            xSql = xSql & "     ,ﾕｰｻﾞID = '" & apstrUser & "'"
            xSql = xSql & "     ,更新日付 = '" & apSysDate & "' "
            xSql = xSql & " WHERE"
            xSql = xSql & "         企業CD = " & aplngKigyoCd
            xSql = xSql & "     AND ((店舗CD = 0)"
            '--- FC企業指定の場合
            If apstrFCKigyo <> "" Then
                xSql = xSql & "      OR (店舗CD IN (SELECT 店舗CD FROM M_店舗"
                xSql = xSql & "                    WHERE M_店舗.企業CD=" & aplngKigyoCd
                xSql = xSql & "                      AND M_店舗.FCｵｰﾅｰ企業CD IN(" & apstrFCKigyo & ")))"
            End If
            '--- 店舗指定の場合（企業単位が複数）
            If apstrTenpoList <> "" Then
                xSql = xSql & "      OR (店舗CD IN (" & apstrTenpoList & "))"
            End If
            xSql = xSql & "         )"
            
            If cAdoExecSql(xSql, False) = False Then GoTo ErrorHandler
        
            '--- ②企業全体が締まっている(店舗CD=0)場合、対象店舗以外分の店舗ﾃﾞｰﾀ更新
            xSql = ""
            xSql = xSql & " UPDATE B_勤怠締F SET "
            If agintError = 0 Then
                xSql = xSql & " 締年月度 = ISNULL(締年月度, '" & apstrShime & "')"
                xSql = xSql & " ,締年月度PA = ISNULL(締年月度PA, '" & apstrShime & "') ,"
            End If
            xSql = xSql & "     処理中ﾌﾗｸﾞ = (CASE WHEN " & apintKbn & " = 1 THEN 処理中ﾌﾗｸﾞ ELSE 0 END)"
            xSql = xSql & "     ,処理中ﾌﾗｸﾞPA = (CASE WHEN " & apintKbn & " = 0 THEN 処理中ﾌﾗｸﾞPA ELSE 0 END)"
            xSql = xSql & "     ,結果CD = (CASE WHEN " & apintKbn & " = 1 THEN 結果CD ELSE " & agintError & " END)"
            xSql = xSql & "     ,結果CDPA = (CASE WHEN " & apintKbn & " = 0 THEN 結果CDPA ELSE " & agintError & " END)"
            xSql = xSql & "     ,ﾕｰｻﾞID = '" & apstrUser & "'"
            xSql = xSql & "     ,更新日付 = '" & apSysDate & "' "
            xSql = xSql & " WHERE"
            xSql = xSql & "         企業CD = " & aplngKigyoCd
            xSql = xSql & "     AND NOT ((店舗CD = 0)"
            '--- FC企業指定の場合
            If apstrFCKigyo <> "" Then
                xSql = xSql & "          OR (店舗CD IN (SELECT 店舗CD FROM M_店舗"
                xSql = xSql & "                         WHERE M_店舗.企業CD=" & aplngKigyoCd
                xSql = xSql & "                         AND M_店舗.FCｵｰﾅｰ企業CD IN(" & apstrFCKigyo & ")))"
            End If
            '--- 店舗指定の場合（企業単位が複数）
            If apstrTenpoList <> "" Then
                xSql = xSql & "      OR (店舗CD IN (" & apstrTenpoList & "))"
            End If
            xSql = xSql & "             )"
            xSql = xSql & "     AND (CASE WHEN " & apintKbn & " = 0 THEN 締年月度 ELSE 締年月度PA END) IS NULL"
            
            If cAdoExecSql(xSql, False) = False Then GoTo ErrorHandler
        
        Case Else
        '--- ﾃﾞｰﾀなし（SQL_DATA_NONE）
            
            '--- 「店舗=0」のﾃﾞｰﾀ更新
            xSql = ""
            xSql = xSql & " UPDATE B_勤怠締F SET "
            If agintError = 0 Then
                xSql = xSql & " 締年月度 = (CASE WHEN " & apintKbn & "= 1 THEN 締年月度 ELSE '" & xZenYear & "' END)"
                xSql = xSql & " ,締年月度PA = (CASE WHEN " & apintKbn & "= 0 THEN 締年月度PA ELSE '" & xZenYear & "' END) ,"
            End If
            xSql = xSql & "     処理中ﾌﾗｸﾞ = (CASE WHEN " & apintKbn & " = 1 THEN 処理中ﾌﾗｸﾞ ELSE 0 END)"
            xSql = xSql & "     ,処理中ﾌﾗｸﾞPA = (CASE WHEN " & apintKbn & " = 0 THEN 処理中ﾌﾗｸﾞPA ELSE 0 END)"
            xSql = xSql & "     ,結果CD = (CASE WHEN " & apintKbn & " = 1 THEN 結果CD ELSE " & agintError & " END)"
            xSql = xSql & "     ,結果CDPA = (CASE WHEN " & apintKbn & " = 0 THEN 結果CDPA ELSE " & agintError & " END)"
            xSql = xSql & "     ,ﾕｰｻﾞID = '" & apstrUser & "'"
            xSql = xSql & "     ,更新日付 = '" & apSysDate & "' "
            xSql = xSql & " WHERE"
            xSql = xSql & "         企業CD = " & aplngKigyoCd
            xSql = xSql & "     AND 店舗CD = 0"
            
            If cAdoExecSql(xSql, False) = False Then GoTo ErrorHandler
            
            '--- 「処理対象店舗」のﾃﾞｰﾀ作成
            xSql = ""
            xSql = xSql & " INSERT INTO B_勤怠締F("
            xSql = xSql & " 企業CD"
            xSql = xSql & " ,店舗CD"
            xSql = xSql & " ,締年月度"
            xSql = xSql & " ,締年月度PA"
            xSql = xSql & " ,処理中ﾌﾗｸﾞ"
            xSql = xSql & " ,処理中ﾌﾗｸﾞPA"
            xSql = xSql & " ,結果CD"
            xSql = xSql & " ,結果CDPA"
            xSql = xSql & " ,ﾕｰｻﾞID"
            xSql = xSql & " ,更新日付"
            xSql = xSql & " )"
            xSql = xSql & " SELECT"
            xSql = xSql & "     WK_店舗.企業CD"
            xSql = xSql & "     ,WK_店舗.店舗CD"
            xSql = xSql & "     ,CASE WHEN WK_店舗.対象店舗 = 0 THEN"
            xSql = xSql & "         締年月度"
            xSql = xSql & "     ELSE"
            xSql = xSql & "         CASE WHEN " & apintKbn & " = 1 THEN 締年月度"
            xSql = xSql & "         ELSE"
            xSql = xSql & "             '" & xZenYear & "'"
            xSql = xSql & "         END"
            xSql = xSql & "     END AS 締年月度"
            xSql = xSql & "     ,CASE WHEN WK_店舗.対象店舗 = 0 THEN"
            xSql = xSql & "         締年月度PA"
            xSql = xSql & "     ELSE"
            xSql = xSql & "         CASE WHEN " & apintKbn & " = 0 THEN "
            xSql = xSql & "             締年月度PA"
            xSql = xSql & "         ELSE"
            xSql = xSql & "             '" & xZenYear & "'"
            xSql = xSql & "         END"
            xSql = xSql & "     END AS 締年月度PA"
            xSql = xSql & "     ,0"
            xSql = xSql & "     ,0"
            xSql = xSql & "     ,0"
            xSql = xSql & "     ,0"
            xSql = xSql & "     ,'" & apstrUser & "'"
            xSql = xSql & "     ,'" & apSysDate & "'"
            xSql = xSql & " FROM"
            xSql = xSql & "     ("
            xSql = xSql & "         SELECT"
            xSql = xSql & "             M_店舗.企業CD"
            xSql = xSql & "             ,M_店舗.店舗CD"
            xSql = xSql & "             ,CASE WHEN ISNULL( WK_対象店舗.店舗CD , 0 ) = 0 THEN "
            xSql = xSql & "                 0"
            xSql = xSql & "             ELSE"
            xSql = xSql & "                 1"
            xSql = xSql & "             END AS 対象店舗"
            xSql = xSql & "         FROM"
            xSql = xSql & "             M_店舗"
            '--- 閉店店舗対応
            xSql = xSql & "             INNER JOIN"
            xSql = xSql & "             ("
            xSql = xSql & "                 SELECT"
            xSql = xSql & "                     表示企業CD AS 企業CD"
            xSql = xSql & "                     ,表示店舗CD AS 店舗CD"
            xSql = xSql & "                 FROM"
            xSql = xSql & "                     MT_店舗選択表示"
            xSql = xSql & "                 WHERE"
            xSql = xSql & "                         ﾛｸﾞｵﾝ企業CD = " & aplngKigyoCd
            xSql = xSql & "                     AND 表示切替日 >= '" & apstrKitenbi & "'"
            xSql = xSql & "             )"
            xSql = xSql & "             WK_企業"
            xSql = xSql & "             ON"
            xSql = xSql & "                 M_店舗.企業CD = WK_企業.企業CD"
            xSql = xSql & "             AND M_店舗.店舗CD = WK_企業.店舗CD"
            xSql = xSql & "             LEFT JOIN"
            xSql = xSql & "             ("
            xSql = xSql & "                 SELECT"
            xSql = xSql & "                     *"
            xSql = xSql & "                 FROM"
            xSql = xSql & "                     M_店舗"
            '--- 店舗指定の場合（企業単位が複数）
            If apstrTenpoList <> "" Then
                xSql = xSql & "             WHERE"
                xSql = xSql & "                     店舗CD IN (" & apstrTenpoList & ")"
            End If
            xSql = xSql & "             )"
            xSql = xSql & "             WK_対象店舗"
            xSql = xSql & "             ON"
            xSql = xSql & "                 M_店舗.企業CD = WK_対象店舗.企業CD"
            xSql = xSql & "             AND M_店舗.店舗CD = WK_対象店舗.店舗CD"
            xSql = xSql & "     )"
            xSql = xSql & "     WK_店舗"
            xSql = xSql & "     LEFT JOIN"
            xSql = xSql & "     ("
            xSql = xSql & "         SELECT"
            xSql = xSql & "             *"
            xSql = xSql & "         FROM"
            xSql = xSql & "             B_勤怠締F"
            xSql = xSql & "         WHERE"
            xSql = xSql & "                 企業CD = " & aplngKigyoCd
            xSql = xSql & "             and 店舗CD = 0"
            xSql = xSql & "     )"
            xSql = xSql & "     WK_勤怠締"
            xSql = xSql & "     ON"
            xSql = xSql & "         WK_店舗.企業CD = WK_勤怠締.企業CD"
                  
             If cAdoExecSql(xSql, False) = False Then GoTo ErrorHandler
          
        End Select
    End Select
            
    afReturnKintaiShime = True
    
    Exit Function
    
'*------------------*
'*   異常終了処理   *
'*------------------*
ErrorHandler:
    If apTranFlg Then
        adoConn.RollbackTrans
        apTranFlg = False
    End If
    
    '--- エラー検知
    Call cInsertErrorInfo(Err.Number, Err.Description, Err.Source, "afReturnKintaiShime", aplngKigyoCd, apstrUser, , , , agstrSessionID, "TBF080")
    
    If dbErrDescription = "" Then
        dbErrDescription = Err.Description
    End If
    Call csPutLog("afReturnKintaiShime", dbErrDescription, "Err_tbf080")
    On Error GoTo 0
End Function

Function afReturnSyainMst() As Boolean
'************************************************************************
'*  関数名　　: afReturnSyainMst()
'*  機能概要　: 社員ﾏｽﾀの戻し処理（社員ﾏｽﾀ履歴より）
'*  引数　　　:
'*  戻り値　　: True:正常 / False:異常
'*  備考　　　:
'*  更新履歴　: Rev 12.01.06 新規作成 by 高木
'*            : Rev 15.12.03 №15_053 勤怠強制更新対応 by 豊永
'************************************************************************
Dim xSql            As String
Dim xWhere          As String
Dim xSyainMstTbl()  As String   '--- M_社員ﾃﾞｰﾀ
Dim xIdx            As Integer
Dim xIdx2           As Integer
Dim xIdx3           As Integer
Dim xSyainIdx       As Integer
Dim xHistIdx        As Integer
''Dim xColCount       As Integer  '--- M_月度別社員履歴比較項目名数
Dim xColumsTbl()    As String   '--- M_月度別社員履歴比較項目名ﾃﾞｰﾀ
Dim xUpdateFlg      As Integer  '--- 更新処理ﾌﾗｸﾞ（0:更新なし、1:ﾃﾞｰﾀ追加(Insert)、2:ﾃﾞｰﾀ更新(Delete⇒Insert)）
Dim xColNm          As String
Dim xValues         As String

On Error GoTo ErrorHandler

    afReturnSyainMst = False      '戻値初期化

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afReturnSyainMst", "【解除】社員ﾏｽﾀの戻し処理", "tbf080", CInt(agLogFlg))
    
    '■社員ﾃﾞｰﾀの取得
    xSql = ""
    xSql = xSql & " SELECT"
    xSql = xSql & "     *"
    xSql = xSql & " FROM"
    xSql = xSql & "     M_社員"
    xWhere = xWhere & " WHERE"
    xWhere = xWhere & "         M_社員.企業CD = " & aplngKigyoCd
    xWhere = xWhere & "     AND M_社員.社員区分 BETWEEN (CASE WHEN " & apintKbn & " = 1 THEN 1 ELSE 0 END)"
    xWhere = xWhere & "                             AND (CASE WHEN " & apintKbn & " = 0 THEN 0 ELSE 2 END)"
    '--- FC企業指定の場合
    If apstrFCKigyo <> "" Then
        xWhere = xWhere & " AND (CASE WHEN M_社員.新店舗開始日 <= '" & apstrEday & "' THEN"
        xWhere = xWhere & "         M_社員.新店舗CD"
        xWhere = xWhere & "      ELSE"
        xWhere = xWhere & "         M_社員.店舗CD"
        xWhere = xWhere & "      END"
        xWhere = xWhere & "      ) IN (SELECT 店舗CD FROM M_店舗"
        xWhere = xWhere & "            WHERE M_店舗.企業CD = " & aplngKigyoCd
        xWhere = xWhere & "              AND M_店舗.FCｵｰﾅｰ企業CD IN (" & apstrFCKigyo & "))"
    End If
    '--- 店舗指定の場合（企業単位が複数）
    If apstrTenpoList <> "" Then
        xWhere = xWhere & " AND (CASE WHEN M_社員.新店舗開始日 <= '" & apstrEday & "' THEN"
        xWhere = xWhere & "         M_社員.新店舗CD"
        xWhere = xWhere & "      ELSE"
        xWhere = xWhere & "         M_社員.店舗CD"
        xWhere = xWhere & "      END"
        xWhere = xWhere & "      ) IN (" & apstrTenpoList & ")"
    End If
    xSql = xSql & xWhere
    xSql = xSql & " ORDER BY 企業CD, 社員CD"
   
    Select Case cDaoSel2Mem(xSql, xSyainMstTbl())
    Case SQL_NG
        Call asErrorSet(Replace(dbErrDescription, "'", ""))
        Exit Function
    Case Else '--- SQL_SUCCESS、SQL_DATA_NONE
    End Select
    
    '■社員ﾃﾞｰﾀの項目比較情報取得
    xSql = ""
    xSql = xSql & " SELECT"
    xSql = xSql & "     sys.columns.column_id AS ｲﾝﾃﾞｯｸｽ"
    xSql = xSql & "     ,sys.columns.name AS 項目名"
    xSql = xSql & " FROM"
    xSql = xSql & "     sys.columns"
    xSql = xSql & "     LEFT JOIN"
    xSql = xSql & "     sys.objects"
    xSql = xSql & "     ON"
    xSql = xSql & "         sys.objects.object_id = sys.columns.object_id"
    xSql = xSql & " WHERE"
    xSql = xSql & "         sys.objects.name = 'M_月度別社員履歴'"
    xSql = xSql & "     AND sys.columns.column_id BETWEEN 2"
    xSql = xSql & "                                   AND ("
    xSql = xSql & "                                        SELECT"
    xSql = xSql & "                                            MAX( sys.columns.column_id )"
    xSql = xSql & "                                        FROM"
    xSql = xSql & "                                            sys.columns"
    xSql = xSql & "                                            LEFT JOIN"
    xSql = xSql & "                                            sys.objects"
    xSql = xSql & "                                            ON"
    xSql = xSql & "                                                sys.objects.object_id = sys.columns.object_id"
    xSql = xSql & "                                        WHERE"
    xSql = xSql & "                                                sys.objects.name = 'M_月度別社員履歴'"
    xSql = xSql & "                                       ) - 2"
    
    Select Case cDaoSel2Mem(xSql, xColumsTbl())
    Case SQL_NG
        Call asErrorSet(Replace(dbErrDescription, "'", ""))
        Exit Function
    Case Else '--- SQL_SUCCESS、SQL_DATA_NONE
    End Select
    
    xSyainIdx = 0    '--- 社員ﾏｽﾀのｲﾝﾃﾞｯｸｽ
    xHistIdx = 0     '--- 月度別社員履歴のｲﾝﾃﾞｯｸｽ
    
    Do Until xHistIdx > UBound(asptrSyainHistData, 2)
        
        xUpdateFlg = 0
       
        If xHistIdx <= UBound(xSyainMstTbl, 2) Then
            '--- ﾃﾞｰﾀの有無比較（社員ﾏｽﾀに無い履歴データの追加）
            If CLng(asptrSyainHistData(2, xHistIdx)) = CLng(xSyainMstTbl(1, xSyainIdx)) Then
                '--- 社員CDで比較し一致した場合、全項目の比較
                
                For xIdx2 = 2 To UBound(xColumsTbl, 2)
                '--- 社員区分から比較開始
                    If asptrSyainHistData(xIdx2 + 1, xHistIdx) <> xSyainMstTbl(xIdx2, xSyainIdx) Then
                        '--- 各項目比較で不一致が発生した場合、社員ﾏｽﾀを履歴ﾃﾞｰﾀで更新
                        xUpdateFlg = 3
                        Exit For
                    End If
                Next
                
            Else
                If CLng(asptrSyainHistData(2, xHistIdx)) > CLng(xSyainMstTbl(1, xSyainIdx)) Then
                '--- 社員履歴.社員CD > 社員.社員CD の場合、社員ﾏｽﾀのみ次のﾚｺｰﾄﾞ(ｲﾝﾃﾞｯｸｽ +1)
                    xUpdateFlg = 1
                
                ElseIf CLng(asptrSyainHistData(2, xHistIdx)) < CLng(xSyainMstTbl(1, xSyainIdx)) Then
                '--- 社員履歴.社員CD < 社員.社員CD の場合、社員履歴のみ次のﾚｺｰﾄﾞ(ｲﾝﾃﾞｯｸｽ +1)
                    xUpdateFlg = 2
                    
                End If
            End If
        Else
        '--- 社員履歴ﾃﾞｰﾀ > 社員ﾏｽﾀﾃﾞｰﾀ　の場合、社員履歴ﾃﾞｰﾀを追加
            xUpdateFlg = 2
        End If
        
        If xUpdateFlg >= 2 Then
        '--- ﾃﾞｰﾀの更新処理
''            If xUpdateFlg = 3 Then
                '--- delete
                xSql = ""
                xSql = xSql & " DELETE FROM M_社員"
                xSql = xSql & " WHERE M_社員.企業CD = " & aplngKigyoCd
''                xSql = xSql & xWhere
                xSql = xSql & " AND 社員CD = " & CLng(asptrSyainHistData(2, xHistIdx))
                
                If cAdoExecSql(xSql, False) = False Then GoTo ErrorHandler
            
''            End If
            
            xColNm = ""
            xValues = ""
            
            '--- 項目名と値をｾｯﾄ
            For xIdx3 = 0 To UBound(xColumsTbl, 2)
                If xIdx3 > 0 Then
                    xColNm = xColNm & ","
                    xValues = xValues & ","
                End If
                    
                '--- 項目名
                xColNm = xColNm & xColumsTbl(1, xIdx3)
                '--- 値
                xValues = xValues & asptrSyainHistData(xIdx3 + 1, xHistIdx)
            Next
                
            '--- insert
            xSql = ""
            xSql = xSql & " INSERT INTO M_社員 ("
            xSql = xSql & xColNm
            xSql = xSql & " ,ﾕｰｻﾞID"
            xSql = xSql & " ,更新日付"
            xSql = xSql & " )"
            xSql = xSql & " SELECT "
            xSql = xSql & xColNm
            xSql = xSql & ",'" & apstrUser & "'"
            xSql = xSql & ",'" & apSysDate & "'"
            xSql = xSql & " FROM M_月度別社員履歴"
            xSql = xSql & " WHERE"
            xSql = xSql & "         M_月度別社員履歴.締年月度 = '" & apstrShime & "'"
            xSql = xSql & "     AND M_月度別社員履歴.企業CD = " & aplngKigyoCd
            xSql = xSql & "     AND M_月度別社員履歴.社員CD = " & CLng(asptrSyainHistData(2, xHistIdx))
            xSql = xSql & "     AND M_月度別社員履歴.社員区分 BETWEEN (CASE WHEN " & apintKbn & " = 1 THEN 1 ELSE 0 END)"
            xSql = xSql & "                                       AND (CASE WHEN " & apintKbn & " = 0 THEN 0 ELSE 2 END)"
            
            If cAdoExecSql(xSql, False) = False Then GoTo ErrorHandler
        
            '--- １件でも対象がある場合、警告ﾒｯｾｰｼﾞをｾｯﾄ
            agintError = 31
        
        End If
        
        '--- ﾌﾗｸﾞによりｲﾝﾃﾞｯｸｽを制御し、比較ﾃﾞｰﾀを制御
        Select Case xUpdateFlg
        Case 1
            xSyainIdx = xSyainIdx + 1
        Case 2
            xHistIdx = xHistIdx + 1
        Case Else   '--- = 0,3
            xSyainIdx = xSyainIdx + 1
            xHistIdx = xHistIdx + 1
        End Select
        
    Loop
    
    afReturnSyainMst = True
    
    Exit Function
    
'*------------------*
'*   異常終了処理   *
'*------------------*
ErrorHandler:
    If apTranFlg Then
        adoConn.RollbackTrans
        apTranFlg = False
    End If
    
    '--- エラー検知
    Call cInsertErrorInfo(Err.Number, Err.Description, Err.Source, "afReturnSyainMst", aplngKigyoCd, apstrUser, , , , agstrSessionID, "TBF080")
    
    If dbErrDescription = "" Then
        dbErrDescription = Err.Description
    End If
    Call csPutLog("afReturnSyainMst", dbErrDescription, "Err_tbf080")
    On Error GoTo 0
End Function

Sub asErrorSet(vMsg As Variant)
'********************************************************************************
'* 関数名　　: asErrorSet
'* 版数　　　: 001
'* 機能概要　: ｴﾗｰﾒｯｾｰｼﾞｾｯﾄ
'* 引数　　　: vMsg：ﾒｯｾｰｼﾞ
'* 戻り値　　: 無し
'* 備考　　　:
'* 更新履歴　: 2011/05/09 Ver 001 版数を001とする by 神田
'********************************************************************************
Dim xIdx As Long

    xIdx = cGetArrayCount2(agstrError)
    ReDim Preserve agstrError(xIdx)
    'ｴﾗｰのｾｯﾄ
    agstrError(xIdx) = Replace(vMsg, "'", "")
    
End Sub

Function afKintaiShukeiJinkenhiKuriagariTyosei() As Boolean
'************************************************************************
'*  関数名　　: afKintaiShukeiJinkenhiKuriagariTyosei()
'*  機能概要　: 勤怠締集計ﾃﾞｰﾀの人件費繰上り調整
'*  引数　　　: 無し
'*  戻り値　　: True:正常 / False:異常
'*  備考　　　:
'*  更新履歴　: Rev 15.11.9 新規作成 by tamura
'*            : Rev 15.12.03 №15_053 勤怠強制更新対応 by 豊永
'*            : Rev 16.5.11  [B_勤怠締集計F]更新時に勤怠基本マスタの人件費端数を加味するよう修正(保守対応) by 森川
'************************************************************************
Dim xSql        As String

On Error GoTo ErrorHandler

    afKintaiShukeiJinkenhiKuriagariTyosei = False      '戻値初期化

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afKintaiShukeiJinkenhiKuriagariTyosei", "勤怠締集計ﾃﾞｰﾀの繰上り調整", "tbf080", CInt(agLogFlg))
    
    '■B_勤怠締集計Fの人件費調整
    xSql = ""
    xSql = xSql & " UPDATE B_勤怠締集計F SET  "
    xSql = xSql & "  人件費 = 人件費 - 差分 "
    xSql = xSql & " ,人件費累計 = 人件費累計 - 差分 "
    xSql = xSql & " ,ﾕｰｻﾞID = '" & apstrUser & "'"
    xSql = xSql & " ,更新日付 = '" & apSysDate & "' "
    
    xSql = xSql & " FROM B_勤怠締集計F "
    
    xSql = xSql & " INNER JOIN ( "
    xSql = xSql & "     SELECT B_勤怠締集計F.企業CD"
    xSql = xSql & "           ,B_勤怠締集計F.社員CD"
    xSql = xSql & "           ,MIN(B_勤怠締集計F.適用区分) AS 適用区分"
    xSql = xSql & "           ,差分 "
    xSql = xSql & "     FROM B_勤怠締集計F "
    xSql = xSql & "     INNER JOIN ( "
    xSql = xSql & "         SELECT 締集計.企業CD"
    xSql = xSql & "               ,締集計.社員CD"
    xSql = xSql & "               ,締集計.人件費計-ワーク計.人件費計 AS 差分 "
    xSql = xSql & "         FROM ( "
    xSql = xSql & "             SELECT WTB_勤怠.企業CD"
    xSql = xSql & "                   ,WTB_勤怠.社員CD"
    xSql = xSql & "                   ,CASE WHEN VM_店舗別勤怠設定.人件費まるめ区分 = 0 THEN Sum(人件費)"
    xSql = xSql & "                         ELSE CASE VM_店舗別勤怠設定.金額計算端数"
    xSql = xSql & "                             WHEN 0 THEN CEILING ( Sum(人件費) )"
    xSql = xSql & "                             WHEN 1 THEN FLOOR ( Sum(人件費) )"
    xSql = xSql & "                             WHEN 2 THEN ROUND ( Sum(人件費), 0)"
    xSql = xSql & "                         END"
    xSql = xSql & "                     END AS 人件費計"
    xSql = xSql & "             FROM WTB_勤怠 "
    xSql = xSql & "             LEFT JOIN M_社員"
    xSql = xSql & "               ON WTB_勤怠.企業CD=M_社員.企業CD"
    xSql = xSql & "              AND WTB_勤怠.社員CD=M_社員.社員CD"
    xSql = xSql & "             LEFT JOIN VM_店舗別勤怠設定"
    xSql = xSql & "               ON VM_店舗別勤怠設定.企業CD = M_社員.企業CD "
    xSql = xSql & "              AND VM_店舗別勤怠設定.店舗CD = CASE WHEN ISNULL(M_社員.新店舗開始日,'9999/99/99') >= '" & apstrEday & "'"
    xSql = xSql & "                                                  THEN M_社員.店舗CD ELSE M_社員.新店舗CD END"
    xSql = xSql & "             WHERE SESSIONID='" & agstrSessionID & "'"
    xSql = xSql & "               AND 作成日時='" & agstrSakuseiYMD & "'"
    xSql = xSql & "             GROUP BY WTB_勤怠.企業CD"
    xSql = xSql & "                     ,WTB_勤怠.社員CD"
    xSql = xSql & "                     ,VM_店舗別勤怠設定.人件費まるめ区分"
    xSql = xSql & "                     ,VM_店舗別勤怠設定.金額計算端数"
    xSql = xSql & "         ) AS ワーク計 "
    xSql = xSql & "         LEFT JOIN ( "
    xSql = xSql & "             SELECT 企業CD"
    xSql = xSql & "                   ,社員CD"
    xSql = xSql & "                   ,SUM(人件費) AS 人件費計 "
    xSql = xSql & "             FROM B_勤怠締集計F "
    xSql = xSql & "             WHERE 企業CD=" & aplngKigyoCd
    xSql = xSql & "               AND 年月='" & apstrShime & "'"
    xSql = xSql & "             GROUP BY 企業CD"
    xSql = xSql & "                     ,社員CD "
    xSql = xSql & "         ) AS 締集計 "
    xSql = xSql & "           ON ワーク計.企業CD=締集計.企業CD "
    xSql = xSql & "          AND ワーク計.社員CD=締集計.社員CD "
    xSql = xSql & "         WHERE ワーク計.人件費計<>締集計.人件費計 "
    xSql = xSql & "     ) AS 差分対象 "
    xSql = xSql & "       ON B_勤怠締集計F.企業CD=差分対象.企業CD "
    xSql = xSql & "      AND B_勤怠締集計F.社員CD=差分対象.社員CD "
    xSql = xSql & "  "
    xSql = xSql & "     INNER JOIN ( "
    xSql = xSql & "         SELECT 企業CD"
    xSql = xSql & "               ,社員CD"
    xSql = xSql & "               ,MAX(人件費) AS MAX人件費 "
    xSql = xSql & "         FROM B_勤怠締集計F "
    xSql = xSql & "         WHERE 企業CD=" & aplngKigyoCd
    xSql = xSql & "           AND 年月='" & apstrShime & "'"
    xSql = xSql & "         GROUP BY 企業CD"
    xSql = xSql & "                 ,社員CD "
    xSql = xSql & "     ) AS 人件費MAX "
    xSql = xSql & "       ON B_勤怠締集計F.企業CD=人件費MAX.企業CD "
    xSql = xSql & "      AND B_勤怠締集計F.社員CD=人件費MAX.社員CD "
    xSql = xSql & "      AND B_勤怠締集計F.人件費=人件費MAX.MAX人件費 "
    xSql = xSql & "  "
    xSql = xSql & "     WHERE B_勤怠締集計F.企業CD=" & aplngKigyoCd
    xSql = xSql & "       AND B_勤怠締集計F.年月='" & apstrShime & "'"
    xSql = xSql & "  "
    xSql = xSql & "     GROUP BY B_勤怠締集計F.企業CD"
    xSql = xSql & "             ,B_勤怠締集計F.社員CD"
    xSql = xSql & "             ,差分 "
    xSql = xSql & " ) AS 差分 "
    xSql = xSql & "   ON B_勤怠締集計F.企業CD=差分.企業CD "
    xSql = xSql & "  AND B_勤怠締集計F.社員CD=差分.社員CD  "
    xSql = xSql & "  AND B_勤怠締集計F.適用区分=差分.適用区分  "
    xSql = xSql & " WHERE B_勤怠締集計F.企業CD=" & aplngKigyoCd
    xSql = xSql & "   AND B_勤怠締集計F.年月='" & apstrShime & "'"
    
    If cAdoExecSql(xSql, False) = False Then GoTo ErrorHandler

    afKintaiShukeiJinkenhiKuriagariTyosei = True
    
    Exit Function
    
'*------------------*
'*   異常終了処理   *
'*------------------*
ErrorHandler:
    If apTranFlg Then
        adoConn.RollbackTrans
        apTranFlg = False
    End If
    
    '--- エラー検知
    Call cInsertErrorInfo(Err.Number, Err.Description, Err.Source, "afKintaiShukeiJinkenhiKuriagariTyosei", aplngKigyoCd, apstrUser, , , , agstrSessionID, "TBF080")
    
    If dbErrDescription = "" Then
        dbErrDescription = Err.Description
    End If
    Call csPutLog("afKintaiShukeiJinkenhiKuriagariTyosei", dbErrDescription, "Err_tbf080")
    On Error GoTo 0
End Function
