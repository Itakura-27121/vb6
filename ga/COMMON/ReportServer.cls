VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ReportServer"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit
Private m_sProgress As String
Private m_bErrorEncountered As Boolean

Public Enum eReport
'AReport
    ghr060_1 = 1    '本部受注照会１
    ghr060_2 = 2    '本部受注照会２
    
    gjr030 = 3      '受注確定照会(明細)
    gjr080 = 4      '納品明細書
    gjr140 = 25     '店別仕分リスト
    
    gkr020 = 5      '支払予定表
    gkr030 = 6      '買掛金残高一覧
    gkr040_1 = 7    '買掛元帳１
    gkr040_2 = 8    '買掛元帳２
    gkr160_1 = 19   '買掛元帳明細(FC)
    gkr160_2 = 20   '買掛元帳(FC)
    gkr090 = 9      '支払通知書
    gkr100 = 10     '入金確定書
    gkr200_1 = 23   '買掛金残高一覧(FC：親企業ブレーク)
    gkr200_2 = 24   '買掛金残高一覧(FC：支払先サマリー)
    
    gmr270 = 11     'オーダブック
    gmr273 = 21     'オーダブックB4
    
    gsr070 = 12     '分類別仕入実績一覧
    gsr080 = 13     '仕入先別仕入高順位表
    gsr090 = 14     '食材別仕入高表
    gsr100 = 15     '仕入先別仕入高推移表
    gsr110 = 16     '食材別仕入高推移表
    gsr140 = 17     '仕入明細書
    gjr110 = 18     'トータルピッキングリスト
    gsr160 = 22     '食材別仕入表(食材単位)
    gur050 = 33     '売掛元帳
    
'rptKintai
    '---ins-sta 2001/10/03 by にしむら 100番台に変更
    gbr020 = 101    '勤怠一覧表(社員別)
    gbr030 = 102    '勤怠一覧表(日別)
    gbr040 = 103    '勤怠集計表
    gbr100 = 104    '勤怠集計表(部署)
    '---ins-end
    
'rptUriage
    '---ins-sta 2001/10/03 by にしむら 200番台に変更
    gar010 = 201    '会計レポート
    gar020 = 202    '営業報告
    gar030 = 203    '時間別売上
    gar040 = 204    '商品部門別売上
    gar050 = 205    '売上報告書
    gar150 = 206    '客層別売上
    gar160 = 207    'ABC分析
    gar170 = 208    'ABCD分析
    gar210 = 209    '予算実績表(月別)
    '---ins-end
    gar220 = 210    '店舗稼動状況表
    gar180 = 211    '予算実績表(日別)
    gar190 = 212    '予算実績表(週別)
    gar200 = 213    '予算実績表(曜日別)
    gar230 = 214    '予算実績表(店舗別)
    gar280 = 215    '店舗別日次予実表
    gar310 = 216    '販売日報
    gar380 = 217    '時間帯別ABC分析
    gar420 = 218    '業務日報
    
'rptsoneki
    gfr020 = 301    '日次損益表
    gfr030 = 302    '日次損益表(店舗別)
    gfr050 = 303    '経費実績表
    gfr080 = 304    '損益計算書
    gfr100 = 305    '売上総利益報告書(店舗・週別)
    gfr090 = 306    '売上総利益報告書(週別)
    gfr060 = 307    '損益計算書(単月)
    gfr070 = 308    '損益計算書(12ヶ月)
    
'rptUrikake
    gcr040 = 401    '入金一覧表
    gcf020 = 402    '請求一覧
    gcr050 = 403    '売掛金残高一覧
    gcr060 = 404    '売掛元帳

'rptSift
    ger070 = 501    '従業員別ｼﾌﾄ表
    ger080 = 502    '日別ｼﾌﾄ表
    ger090 = 503    '月間シフト人件費率表
    ger100 = 504    'シフト予定実績表

'rptZaiko
    ggr040 = 601    '納品明細書
    ggr120 = 602    '売上出庫一覧(メニュー)
    ggr130 = 603    '売上出庫一覧(食材)
    ggr140_1 = 604  '食材入出庫一覧
    ggr140_2 = 605  '食材入出庫明細一覧
    ggr170 = 606    '食材ロス分析表
    ggr180 = 607    '食材使用状況表
    ggr190 = 608    '棚卸記入表
    ggr210 = 609    '棚卸一覧
    ggr220 = 610    '棚卸一覧(食材分類別)
    ggr240 = 611    '棚卸集計表
    
'rptKokyaku
    gir250 = 701    '顧客台帳
    gir260 = 702    'ＤＭ

'rptYoyaku
    gir120 = 801    '予約状況表(部屋別)
    gir130 = 802    '予約一覧表(部屋別)
    gir140 = 803    '予約一覧表(時間別)
    gir160 = 804    '予約料理一覧表
    gir170 = 805    '予約料理集計表
    gir150 = 806    '予約状況表
    gir110 = 807    '予約状況表(店舗別)

'rptManage
    mar020 = 901    'オブジェクト管理（履歴）

End Enum

Private m_iReport As eReport
Private m_sFName As String
Public Property Get NoData() As Boolean
    NoData = wk_NoData
End Property
Public Property Let DatePtn(strDatePtn As String)
    g_strDatePtn = strDatePtn
End Property
Public Property Let TimePtn(strTimePtn As String)
    g_strTimePtn = strTimePtn
End Property
Public Property Let PagePtn(strPagePtn As String)
    '1= n
    '2= n/m
    'else= 無し
    g_strPagePtn = strPagePtn
End Property
Public Property Let EnhancedLogging(bVal As Boolean)
    'イベントログを作成するかどうかを設定します。
    g_bEnhancedLogging = bVal
End Property
Public Property Let Report(iRpt As eReport)
    m_iReport = iRpt
End Property
Public Property Get FileName() As String
    If Not m_bErrorEncountered Then
        FileName = StripFileName(m_sFName)  'ファイル名だけを ReportServer.FileName に返す
    Else
        '空文字列を返します。
        FileName = ""
    End If
End Property

Private Function StripFileName(ByVal sFName As String) As String

    Dim i As Integer

'    Debug.Print "StripFileName"
    For i = Len(sFName) To 1 Step -1
        If Mid$(sFName, i, 1) = "\" Then
            StripFileName = Right$(sFName, Len(sFName) - i)

            Exit Function
        End If
    Next

    StripFileName = sFName

End Function

Private Function GetRelativePath(ByVal sFullPath As String) As String

    Dim iStartPos As Long
    Dim sRelPath As String
    Dim iPos As Integer
    
    '関連するパスの開始位置を取得します。
    iStartPos = InStr(1, sFullPath, App.Path)
    
    'パスを分割します。
    sRelPath = Mid(sFullPath, (Len(App.Path) + 1))
    
    'パスの先頭に \ 記号がある場合は削除します。
    If Left$(sRelPath, 1) = "\" Then
        sRelPath = Right$(sRelPath, (Len(sRelPath) - 1))
    End If
    
    iPos = InStr(1, sRelPath, "\")
    Do While (iPos)
        Mid(sRelPath, iPos, 1) = "/"
        iPos = InStr(1, sRelPath, "\")
    Loop

    GetRelativePath = sRelPath

End Function

Private Sub Class_Initialize()

    OutputProgressInfo "ActiveReports ASP ｻﾝﾌﾟﾙ - ReportServer - !Class_Initialize()!"

End Sub

Public Function RunReport() As Boolean

    wk_NoData = False
    m_bErrorEncountered = False

    On Error GoTo ehRunReport
        
    m_sProgress = OutputProgressInfo("RunReport() - 開始")
    m_sProgress = OutputProgressInfo("rptASPSample初期化")
    
    Select Case fncSetRpt(m_iReport)
    Case rptNormal
    Case rptFatal
        GoTo ehRunReport
    Case rptNothing
        RunReport = False
        OutputError ERR_INVALID_REPORT_SPECIFIED, "指定ﾚﾎﾟｰﾄ : [" + CStr(m_iReport) + "]"
        m_sProgress = "無効なﾚﾎﾟｰﾄが指定されました。"
        m_bErrorEncountered = True
        GoTo exRunReport
    End Select
        
    'レポートを実行します。
    m_sProgress = OutputProgressInfo("RunReport() - ﾚﾎﾟｰﾄ作成中")
    rpt.Run False
    
    If rpt.ErrorEncountered = True Then
        OutputError ERR_REPORTSPECIFIC, "ﾚﾎﾟｰﾄ作成時のｴﾗｰです。詳細は、直前のｲﾍﾞﾝﾄﾛｸﾞを参照してください。"
        GoTo exRunReport
    Else
        OutputProgressInfo "RunReport() - rpt.Run 成功"
    End If
    
    If g_sRptPath = "" Then
        m_sFName = GetRandomFileName(App.Path + "\reports\", "AR", "RDF")
    Else
        m_sFName = GetRandomFileName(g_sRptPath + "\", "AR", "RDF")
    End If
    
    Call OutputProgressInfo("RunReport() - 保存されたﾚﾎﾟｰﾄﾌｧｲﾙ名 [" + m_sFName + "]")
    
    'RDF形式で保存します。
    m_sProgress = OutputProgressInfo("RDF形式で保存")
    rpt.Pages.Save m_sFName
    Call OutputProgressInfo("RunReport() - ﾚﾎﾟｰﾄ保存完了")
    
    RunReport = True

exRunReport:
    
    m_sProgress = OutputProgressInfo("RunReport() - ﾚﾎﾟｰﾄｱﾝﾛｰﾄﾞ中")
    If Not (rpt Is Nothing) Then
        Unload rpt
        Set rpt = Nothing
    End If

    Call OutputProgressInfo("RunReport() - ﾚﾎﾟｰﾄｱﾝﾛｰﾄﾞ完了")
   
'    m_sProgress = OutputProgressInfo("RunReport - " + CStr(Now()) + ": RunReport() - ﾚﾎﾟｰﾄ保存完了")
    
    Exit Function

ehRunReport:
 
    OutputError ERR_UNKNOWN, "RunReport()失敗　詳細:" + Err.Description + " ｿｰｽ:" + Err.Source + _
                            " 実行に失敗した個所: " + m_sProgress
    RunReport = False
    Resume exRunReport
    
End Function

'★★★★★★★★★★★★★★★
'  プログラム別プロパティ設定
'★★★★★★★★★★★★★★★

'☆☆☆☆☆☆　　共通項目　　☆☆☆☆☆☆　　共通項目　　☆☆☆☆☆☆　　共通項目　　☆☆☆☆☆☆
Public Property Let SQL(sSQLString As String)
    g_sSQL = sSQLString
End Property
Public Property Let Siteibi(sSiteibiString As String)
    g_sSiteibi = sSiteibiString
End Property
Public Property Let RptPath(sRptPath As String)
    g_sRptPath = sRptPath
End Property
Public Property Let SessionId(sSessionID As String)
    g_sSessionId = sSessionID
End Property
Public Property Let RecordTime(sRecordTime As String)
    g_sRecordTime = sRecordTime
End Property
Public Property Let rptConnectString(sConnectString As String)
    g_sConnectString = sConnectString
End Property
Public Property Let CommandTime(sCommandTime As String)
    g_sCommandTime = sCommandTime
End Property
Public Property Let KigyoCD(sKigyoCd As String)              '企業CD
    g_sKigyoCd = sKigyoCd
End Property
Public Property Let KigyoNM(sKigyoNm As String)              '企業名称
    g_sKigyoNM = sKigyoNm
End Property
Public Property Let Biko(sBiko As String)
    g_sBiko = sBiko
End Property

'☆☆☆☆☆☆　　売上管理　　☆☆☆☆☆☆　　売上管理　　☆☆☆☆☆☆　　売上管理　　☆☆☆☆☆☆
'◆ 売上日報(GAR010) ◆
Public Property Let gar010_KigyoCD(sKigyoCd As String)              '企業CD
    gar010_sKigyoCD = sKigyoCd
End Property
Public Property Let gar010_KigyoNM(sKigyoNm As String)              '企業名称
    gar010_sKigyoNM = sKigyoNm
End Property
Public Property Let gar010_TenpoData(sTenpoData As String)          '選択店舗ﾃﾞｰﾀ
    gar010_sTenpoData = sTenpoData
End Property
Public Property Let gar010_TenpoCnt(sTenpoCnt As String)            '選択店舗件数
    gar010_sTenpoCnt = sTenpoCnt
End Property
Public Property Let gar010_Taisyobi(sTaisyobi As String)            '対象期間ﾍｯﾀﾞ
    gar010_sTaisyobi = sTaisyobi
End Property
Public Property Let gar010_UriageF(sUriageF As String)              '対象日付FROM
    gar010_sUriageF = sUriageF
End Property
Public Property Let gar010_UriageT(sUriageT As String)              '対象日付TO
    gar010_sUriageT = sUriageT
End Property
Public Property Let gar010_RuikeiF(sRuikeiF As String)              '累計日付FROM
    gar010_sRuikeiF = sRuikeiF
End Property
Public Property Let gar010_RuikeiT(sRuikeiT As String)              '累計日付TO
    gar010_sRuikeiT = sRuikeiT
End Property
Public Property Let gar010_Jyoken(sJyoken As String)                '検索条件
    gar010_sJyoken = sJyoken
End Property
Public Property Let gar010_RuikeiFlg(sRuikeiFlg As String)          '累計ﾌﾗｸﾞ
    gar010_sRuikeiFlg = sRuikeiFlg
End Property
Public Property Let gar010_GokeiFlg(sGokeiFlg As String)            '総合計ﾌﾗｸﾞ
    gar010_sGokeiFlg = sGokeiFlg
End Property

'◆ 営業日報(GAR020) ◆
Public Property Let gar020_KigyoCD(sKigyoCd As String)              '企業ｺｰﾄﾞ格納用
    gar020_sKigyoCD = sKigyoCd
End Property
Public Property Let gar020_KigyoNM(sKigyoNm As String)              '企業名称格納用
    gar020_sKigyoNM = sKigyoNm
End Property
Public Property Let gar020_Date(sDate As String)                    '売上日ﾍｯﾀﾞ格納用
    gar020_sDate = sDate
End Property
Public Property Let gar020_Shitei(sShitei As String)                '対象指定格納用
    gar020_sShitei = sShitei
End Property
Public Property Let gar020_RuikeiFlg(sRuikeiFlg As String)          '累計ﾌﾗｸﾞ
    gar020_sRuikeiFlg = sRuikeiFlg
End Property

'◆ 時間別売上(GAR030) ◆
Public Property Let gar030_KigyoCD(sKigyoCd As String)              '企業CD
    gar030_sKigyoCD = sKigyoCd
End Property
Public Property Let gar030_KigyoNM(sKigyoNm As String)              '企業名称
    gar030_sKigyoNM = sKigyoNm
End Property
Public Property Let gar030_Taisyobi(sTaisyobi As String)            '対象期間ﾍｯﾀﾞ
    gar030_sTaisyobi = sTaisyobi
End Property
Public Property Let gar030_Sort(Sort As String)                     'ｿｰﾄ順格納用
    gar030_sSort = Sort
End Property
Public Property Let gar030_Shitei(sShitei As String)                '対象指定格納用
    gar030_sShitei = sShitei
End Property
Public Property Let gar030_Interval(sInterval As Long)              '日付間隔
    gar030_sInterval = sInterval
End Property
Public Property Let gar030_Tjun(sTjun As String)                    '時間順
    gar030_sTJun = sTjun
End Property

'◆ GAR040 ◆
Public Property Let gar040_KigyoCD(sKigyoCd As Long)                '企業CD
    gar040_sKigyoCD = sKigyoCd
End Property
Public Property Let gar040_KigyoNM(sKigyoNm As String)              '企業名称
    gar040_sKigyoNM = sKigyoNm
End Property
Public Property Let gar040_Taisyobi(sTaisyobi As String)            '対象日データ
    gar040_sTaisyobi = sTaisyobi
End Property
Public Property Let gar040_Sort(Sort As Integer)                    'ｿｰﾄ順
    gar040_sSort = Sort
End Property
Public Property Let gar040_Goukin(sGoukin As String)                '￥合計金額
    gar040_sGoukin = sGoukin
End Property
Public Property Let gar040_GoukinS(sGoukin As Currency)             '￥合計金額
    gar040_sGoukinS = sGoukin
End Property
Public Property Let gar040_Genka(sGenka As String)                  '￥原価金額
    gar040_sGenka = sGenka
End Property
Public Property Let gar040_GenkaS(sGenkaS As Currency)              '￥原価金額
    gar040_sGenkaS = sGenkaS
End Property
Public Property Let gar040_Suryo(sSuryo As String)                  '数量
    gar040_sSuryo = sSuryo
End Property
Public Property Let gar040_SuryoS(sSuryoS As Currency)              '数量
    gar040_sSuryoS = sSuryoS
End Property
Public Property Let gar040_TenpoCd(sTenpoCd As Currency)            '店舗CD
    gar040_sTenpoCd = sTenpoCd
End Property
Public Property Let gar040_TenpoNm(sTenpoNm As String)              '店舗名
    gar040_sTenpoNm = sTenpoNm
End Property
Public Property Let gar040_TenkiFlg(sTenkiFlg As String)            '検索条件
    gar040_sTenkiFlg = sTenkiFlg
End Property

'◆ GAR050 ◆
Public Property Let gar050_Date(sDate As String)                    '売上日ﾍｯﾀﾞ格納用
    gar050_sDate = sDate
End Property
Public Property Let gar050_KigyoCD(sKigyoCd As String)              '企業ｺｰﾄﾞ格納用
    gar050_sKigyoCD = sKigyoCd
End Property
Public Property Let gar050_KigyoNM(sKigyoNm As String)              '企業名称格納用
    gar050_sKigyoNM = sKigyoNm
End Property
Public Property Let gar050_Shitei(sShitei As String)                '対象指定格納用
    gar050_sShitei = sShitei
End Property
Public Property Let gar050_Sort(Sort As String)                     'ｿｰﾄ順格納用
    gar050_sSort = Sort
End Property
Public Property Let gar050_Youbi(Youbi As String)                   '曜日名格納用
    gar050_sYoubi = Youbi
End Property
Public Property Let gar050_ZenDispKbn(ZenDispKbn As Integer)        '前年表示区分
    gar050_sZenDispKbn = ZenDispKbn
End Property
Public Property Let gar050_KizonKbn(KizonKbn As Integer)            '前年表示区分
    gar050_sKizonKbn = KizonKbn
End Property

'◆ gar150 ◆
Public Property Let gar150_KigyoCD(sKigyoCd As Long)                '企業CD
    gar150_sKigyoCD = sKigyoCd
End Property
Public Property Let gar150_KigyoNM(sKigyoNm As String)              '企業名称
    gar150_sKigyoNM = sKigyoNm
End Property
Public Property Let gar150_Taisyobi(sTaisyobi As String)            '対象日データ
    gar150_sTaisyobi = sTaisyobi
End Property
Public Property Let gar150_Sort(Sort As Integer)                    'ｿｰﾄ順
    gar150_sSort = Sort
End Property
Public Property Let gar150_GokeiKumi(sGoukumi As String)            '合計組数
    gar150_sGoukumi = sGoukumi
End Property
Public Property Let gar150_GokeiKumiS(sGoukumi As Currency)         '合計組数
    gar150_sGouKumiS = sGoukumi
End Property
Public Property Let gar150_SQL_GK(sSQL_GK As String)                '総合計用SQL
    gar150_sSQL_GK = sSQL_GK
End Property

'◆ gar160_chiku ◆
Public Property Let gar160_KigyoCD(sKigyoCd As Long)                '企業CD
    gar160_sKigyoCD = sKigyoCd
End Property
Public Property Let gar160_KigyoNM(sKigyoNm As String)              '企業名称
    gar160_sKigyoNM = sKigyoNm
End Property
Public Property Let gar160_Taisyobi(sTaisyobi As String)            '対象日データ
    gar160_sTaisyobi = sTaisyobi
End Property
Public Property Let gar160_Sort(Sort As Integer)                    'ｿｰﾄ順
    gar160_sSort = Sort
End Property
Public Property Let gar160_PrevTani(Tani As Integer)                'ﾌﾟﾚﾋﾞｭｰ単位順
    gar160_sPrevTani = Tani
End Property
Public Property Let gar160_TenpoTani(Tani As Integer)               '地区別／業態別
    gar160_sTenpoTani = Tani
End Property
Public Property Let gar160_SQL_GK(sSQL_GK As String)                '総合計用SQL
    gar160_sSQL_GK = sSQL_GK
End Property
Public Property Let gar160_RankA(sRank As Currency)                 'ﾗﾝｸA
    gar160_sRankA = sRank
End Property
Public Property Let gar160_RankB(sRank As String)                   'ﾗﾝｸB
    gar160_sRankB = sRank
End Property
Public Property Let gar160_RankValue(sRank As String)               'ﾗﾝｸ
    gar160_sRankValue = sRank
End Property

'◆ gar170 ◆
Public Property Let gar170_KigyoCD(sKigyoCd As Long)                '企業CD
    gar170_sKigyoCD = sKigyoCd
End Property
Public Property Let gar170_KigyoNM(sKigyoNm As String)              '企業名称
    gar170_sKigyoNM = sKigyoNm
End Property
Public Property Let gar170_Taisyobi(sTaisyobi As String)            '対象日データ
    gar170_sTaisyobi = sTaisyobi
End Property
Public Property Let gar170_Sort(Sort As Integer)                    'ｿｰﾄ順
    gar170_sSort = Sort
End Property
Public Property Let gar170_SQL_GK(sSQL_GK As String)                '総合計用SQL
    gar170_sSQL_GK = sSQL_GK
End Property
Public Property Let gar170_RankA(sRank As Currency)                 'ﾗﾝｸA
    gar170_sRankA = sRank
End Property
Public Property Let gar170_RankB(sRank As String)                   'ﾗﾝｸB
    gar170_sRankB = sRank
End Property
Public Property Let gar170_RankValue(sRank As String)               'ﾗﾝｸ
    gar170_sRankValue = sRank
End Property

'◆ gar180 ◆
Public Property Let gar180_KigyoCD(sKigyoCd As Long)                '企業CD
    gar180_sKigyoCD = sKigyoCd
End Property
Public Property Let gar180_KigyoNM(sKigyoNm As String)              '企業名称
    gar180_sKigyoNM = sKigyoNm
End Property
Public Property Let gar180_Taisyobi(sTaisyobi As String)            '対象日データ
    gar180_sTaisyobi = sTaisyobi
End Property
Public Property Let gar180_Sort(Sort As Integer)                    'ｿｰﾄ順
    gar180_sSort = Sort
End Property
Public Property Let gar180_Ruikei(Ruikei As Integer)                '日計／累計
    gar180_sRuikei = Ruikei
End Property
Public Property Let gar180_SQL_GK(sSQL_GK As String)                '総合計用SQL
    gar180_sSQL_GK = sSQL_GK
End Property
Public Property Let gar180_Kbn(sKbn As String)                      '帳票区分
    gar180_sKbn = sKbn
End Property
Public Property Let gar180_GkKbn(sGkKbn As String)                  '合計表示区分
    gar180_sGkKbn = sGkKbn
End Property

'◆ gar190 ◆
Public Property Let gar190_KigyoCD(sKigyoCd As Long)                '企業CD
    gar190_sKigyoCD = sKigyoCd
End Property
Public Property Let gar190_KigyoNM(sKigyoNm As String)              '企業名称
    gar190_sKigyoNM = sKigyoNm
End Property
Public Property Let gar190_Taisyobi(sTaisyobi As String)            '対象日データ
    gar190_sTaisyobi = sTaisyobi
End Property
Public Property Let gar190_Sort(Sort As Integer)                    'ｿｰﾄ順
    gar190_sSort = Sort
End Property
Public Property Let gar190_SQL_GK(sSQL_GK As String)                '総合計用SQL
    gar190_sSQL_GK = sSQL_GK
End Property

'◆ gar200 ◆
Public Property Let gar200_Taisyobi(sTaisyobi As String)            '対象日データ
    gar200_sTaisyobi = sTaisyobi
End Property
Public Property Let gar200_KigyoCD(sKigyoCd As Long)                '企業CD
    gar200_sKigyoCD = sKigyoCd
End Property
Public Property Let gar200_KigyoNM(sKigyoNm As String)              '企業名称
    gar200_sKigyoNM = sKigyoNm
End Property
Public Property Let gar200_Sort(Sort As Integer)                    'ｿｰﾄ順
    gar200_sSort = Sort
End Property
Public Property Let gar200_SQL_GK(sSQL_GK As String)                '総合計用SQL
    gar200_sSQL_GK = sSQL_GK
End Property

'◆ gar210 ◆
Public Property Let gar210_Taisyobi(sTaisyobi As String)            '対象日データ
    gar210_sTaisyobi = sTaisyobi
End Property

'◆ gar220 ◆
Public Property Let gar220_KigyoCD(sKigyoCd As Long)                '企業CD
    gar220_sKigyoCD = sKigyoCd
End Property
Public Property Let gar220_KigyoNM(sKigyoNm As String)              '企業名称
    gar220_sKigyoNM = sKigyoNm
End Property
Public Property Let gar220_DateF(sDateF As String)                  '開始年月日
    gar220_sDateF = sDateF
End Property
Public Property Let gar220_DateT(sDateT As String)                  '終了年月日
    gar220_sDateT = sDateT
End Property
Public Property Let gar220_TaisyoYM(sTaisyoYM As String)            '対象年月度
    gar220_sTaisyoYM = sTaisyoYM
End Property
Public Property Let gar220_SQL_Goke(sSQL_Goke As String)            '合計用ＳＱＬ
    gar220_sSQL_Goke = sSQL_Goke
End Property

'◆ gar230 ◆
Public Property Let gar230_Taisyobi(sTaisyobi As String)            '対象日データ
    gar230_sTaisyobi = sTaisyobi
End Property
Public Property Let gar230_KigyoCD(sKigyoCd As Long)                '企業CD
    gar230_sKigyoCD = sKigyoCd
End Property
Public Property Let gar230_KigyoNM(sKigyoNm As String)              '企業名称
    gar230_sKigyoNM = sKigyoNm
End Property
Public Property Let gar230_Sort(Sort As Integer)                    'ｿｰﾄ順
    gar230_sSort = Sort
End Property
Public Property Let gar230_Zennen(Zennen As String)                 '前年
    gar230_sZennen = Zennen
End Property

'◆ gar240 ◆
Public Property Let gar240_KigyoCD(sKigyoCd As Long)                '企業CD
    gar240_sKigyoCD = sKigyoCd
End Property
Public Property Let gar240_KigyoNM(sKigyoNm As String)              '企業名称
    gar240_sKigyoNM = sKigyoNm
End Property
Public Property Let gar240_Taisyobi(sTaisyobi As String)            '対象日データ
    gar240_sTaisyobi = sTaisyobi
End Property
Public Property Let gar240_SQL_GK(sSQL_GK As String)                '総合計用SQL
    gar240_sSQL_GK = sSQL_GK
End Property

'◆ gar310 ◆
Public Property Let gar310_KigyoCD(sKigyoCd As Long)                '企業CD
    gar310_sKigyoCD = sKigyoCd
End Property
Public Property Let gar310_KigyoNM(sKigyoNm As String)              '企業名称
    gar310_sKigyoNM = sKigyoNm
End Property
Public Property Let gar310_Taisyobi(sTaisyobi As String)            '対象日データ
    gar310_sTaisyobi = sTaisyobi
End Property
Public Property Let gar310_DateF(sDateF As String)                  '対象日From
    gar310_sDateF = sDateF
End Property
Public Property Let gar310_DateT(sDateT As String)                  '対象日To
    gar310_sDateT = sDateT
End Property
Public Property Let gar310_SQL_GK(sSQL_GK As String)                '総合計用SQL
    gar310_sSQL_GK = sSQL_GK
End Property

'◆ 時間帯別ABC分析(gar380) ◆
Public Property Let gar380_KigyoCD(sKigyoCd As Long)                '企業CD
    gar380_sKigyoCD = sKigyoCd
End Property
Public Property Let gar380_KigyoNM(sKigyoNm As String)              '企業名称
    gar380_sKigyoNM = sKigyoNm
End Property
Public Property Let gar380_Taisyobi(sTaisyobi As String)            '対象日データ
    gar380_sTaisyobi = sTaisyobi
End Property
Public Property Let gar380_Sort(Sort As Integer)                    'ｿｰﾄ順
    gar380_sSort = Sort
End Property
Public Property Let gar380_PrevTani(Tani As Integer)                'ﾌﾟﾚﾋﾞｭｰ単位順
    gar380_sPrevTani = Tani
End Property
Public Property Let gar380_TenpoTani(Tani As Integer)               '地区別／業態別
    gar380_sTenpoTani = Tani
End Property
Public Property Let gar380_SQL_GK(sSQL_GK As String)                '総合計用SQL
    gar380_sSQL_GK = sSQL_GK
End Property
Public Property Let gar380_RankA(sRank As Currency)                 'ﾗﾝｸA
    gar380_sRankA = sRank
End Property
Public Property Let gar380_RankB(sRank As String)                   'ﾗﾝｸB
    gar380_sRankB = sRank
End Property
Public Property Let gar380_RankValue(sRank As String)               'ﾗﾝｸ
    gar380_sRankValue = sRank
End Property

'◆ 業務日報(gar420) ◆
Public Property Let gar420_KigyoCD(sKigyoCd As Long)                '企業CD
    gar420_sKigyoCD = sKigyoCd
End Property
Public Property Let gar420_KigyoNM(sKigyoNm As String)              '企業名称
    gar420_sKigyoNM = sKigyoNm
End Property
Public Property Let gar420_Taisyobi(sTaisyobi As String)            '対象日データ
    gar420_sTaisyobi = sTaisyobi
End Property
Public Property Let gar420_Kbn(sKbn As String)                      '分析区分
    gar420_sKbn = sKbn
End Property

'☆☆☆☆☆☆　　勤怠管理　　☆☆☆☆☆☆　　勤怠管理　　☆☆☆☆☆☆　　勤怠管理　　☆☆☆☆☆☆
'◆ GBR020 ◆
Public Property Let gbr020_KigyoCd(sKigyoCd As Long)                '企業CD
    gbr020_sKigyoCd = sKigyoCd
End Property
Public Property Let gbr020_TenpoCd(sTenpoCd As String)              '店舗CD
    gbr020_sTenpoCd = sTenpoCd
End Property
Public Property Let gbr020_SyainCd(sSyainCd As String)              '社員CD
    gbr020_sSyainCd = sSyainCd
End Property
Public Property Let gbr020_Nengetufrom(sNengetufrom As String)      '対象年月FROM
    gbr020_sNengetufrom = sNengetufrom
End Property
Public Property Let gbr020_Nengetuto(sNengetuto As String)          '対象年月TO
    gbr020_sNengetuto = sNengetuto
End Property
Public Property Let gbr020_NengetufromPA(sNengetufromPA As String)  '対象年月FROMPA
    gbr020_sNengetufromPA = sNengetufromPA
End Property
Public Property Let gbr020_NengetutoPA(sNengetutoPA As String)      '対象年月TOPA
    gbr020_sNengetutoPA = sNengetutoPA
End Property
Public Property Let gbr020_Nengetu(sNengetu As String)              '対象年月
    gbr020_sNengetu = sNengetu
End Property
Public Property Let gbr020_Hasu(sHasu As String)                    '端数処理
    gbr020_sHasu = sHasu
End Property
Public Property Let gbr020_ShokujiTanka(sShokujiTanka As String)    '食事単価
    gbr020_sShokujiTanka = sShokujiTanka
End Property

'◆ GBR030 ◆
Public Property Let gbr030_KigyoCd(sKigyoCd As Long)                '企業CD
    gbr030_sKigyoCd = sKigyoCd
End Property
Public Property Let gbr030_TenpoCd(sTenpoCd As Long)                '店舗CD
    gbr030_sTenpoCd = sTenpoCd
End Property
Public Property Let gbr030_Nengetu(sNengetu As String)              '対象年月
    gbr030_sNengetu = sNengetu
End Property
Public Property Let gbr030_SyainCd(sSyainCd As String)              '社員CD
    gbr030_sSyainCd = sSyainCd
End Property
Public Property Let gbr030_Flg(sFlg As Integer)                     'ﾌﾗｸﾞ
    gbr030_sFlg = sFlg
End Property
Public Property Let gbr030_Hasu(sHasu As String)                    '端数処理
    gbr030_sHasu = sHasu
End Property
Public Property Let gbr030_NengetuDo(sNengetuDo As String)          '対象年月度
    gbr030_sNengetuDo = sNengetuDo
End Property
Public Property Let gbr030_NengetuDoPA(sNengetuDoPA As String)      '対象年月度PA
    gbr030_sNengetuDoPA = sNengetuDoPA
End Property
Public Property Let gbr030_JugyoinKBN(sJugyoinKBN As Integer)       '従業員区分
    gbr030_sJugyoinKBN = sJugyoinKBN
End Property
Public Property Let gbr030_TankaKaishi(sTankaKaishi As String)      '単価開始時間文字列
    gbr030_sTankaKaishi = sTankaKaishi
End Property
Public Property Let gbr030_ShokujiTanka(sShokujiTanka As String)    '食事単価
    gbr030_sShokujiTanka = sShokujiTanka
End Property

'◆ GBR040 ◆
Public Property Let gbr040_KigyoCd(sKigyoCd As String)              '企業CD
    gbr040_sKigyoCd = sKigyoCd
End Property
Public Property Let gbr040_KigyoNm(sKigyoNm As String)              '企業名
    gbr040_sKigyoNm = sKigyoNm
End Property
Public Property Let gbr040_Nengetu(sNengetu As String)              '年月
    gbr040_sNengetu = sNengetu
End Property
Public Property Let gbr040_Hasu(sHasu As String)                    '端数処理区分
    gbr040_sHasu = sHasu
End Property

'◆ GBR100 ◆
Public Property Let gbr100_KigyoCd(sKigyoCd As String)              '企業CD
    gbr100_sKigyoCd = sKigyoCd
End Property
Public Property Let gbr100_KigyoNm(sKigyoNm As String)              '企業名
    gbr100_sKigyoNm = sKigyoNm
End Property
Public Property Let gbr100_Nengetu(sNengetu As String)              '年月
    gbr100_sNengetu = sNengetu
End Property
Public Property Let gbr100_StaDay(sStaDay As String)                '出力開始年月
    gbr100_sStaDay = sStaDay
End Property
Public Property Let gbr100_EndDay(sEndDay As String)                '出力終了年月
    gbr100_sEndDay = sEndDay
End Property
Public Property Let gbr100_Break(sBreak As String)                  '店舗ブレーク切替フラグ → 追加
    gbr100_sBreak = sBreak
End Property
Public Property Let gbr100_Jyugyoin(sJyugyoin As String)            '従業員区分 → 追加
    gbr100_sJyugyoin = sJyugyoin
End Property

'☆☆☆☆☆☆　　発注管理　　☆☆☆☆☆☆　　発注管理　　☆☆☆☆☆☆　　発注管理　　☆☆☆☆☆☆
'◆ GMR270 ◆
Public Property Let gmr270_KigyoNm(sKigyoNm As String)              '企業名
    gmr270_sKigyoNm = sKigyoNm
End Property
Public Property Let gmr270_TenpoNm(sTenpoNm As String)              '店舗名
    gmr270_sTenpoNm = sTenpoNm
End Property
Public Property Let gmr270_JyokenKbn(sJyokenKbn As String)          '条件
    gmr270_sJyokenKbn = sJyokenKbn
End Property
Public Property Let gmr270_Biko(sBiko As String)                    '備考
    gmr270_sBiko = sBiko
End Property
Public Property Let gmr270_CodePrn(sCodePrn As String)              'コード出力区分 → 追加
    gmr270_sCodePrn = sCodePrn
End Property

'◆ GHR060 ◆
Public Property Let ghr060_Siteibi(sSiteibi As String)              '指定日
    ghr060_sSiteibi = sSiteibi
End Property
Public Property Let ghr060_Day(sDay As Long)                        '日付指定
    ghr060_sDay = sDay
End Property
Public Property Let ghr060_Kubun(sKubun As Long)                    '出力区分
    ghr060_sKubun = sKubun
End Property
Public Property Let ghr060_SysDate(sSysDate As String)              'ｼｽﾃﾑ日付
    ghr060_sSysDate = sSysDate
End Property

'☆☆☆☆☆☆　　受注管理　　☆☆☆☆☆☆　　受注管理　　☆☆☆☆☆☆　　受注管理　　☆☆☆☆☆☆
'◆ GJR030 ◆
Public Property Let gjr030_KigyoCD(sKigyoCd As String)              '企業ｺｰﾄﾞ
    gjr030_sKigyoCD = sKigyoCd
End Property
Public Property Let gjr030_KigyoName(sKigyoName As String)          '企業名称
    gjr030_sKigyoName = sKigyoName
End Property
Public Property Let gjr030_SysDate(sSysDate As String)              'ｼｽﾃﾑ日付
    gjr030_sSysDate = sSysDate
End Property
Public Property Let gjr030_Hattyubi(sHattyubi As String)            '発注日
    gjr030_sHattyubi = sHattyubi
End Property
Public Property Let gjr030_ChgPage(sChgPage As Integer)             '改ページﾌﾗｸﾞ
    gjr030_sChgPage = sChgPage
End Property

'◆ GJR080 ◆
Public Property Let gjr080_EigyosyoCD(sEigyosyoCD As String)        '営業所ｺｰﾄﾞ
    gjr080_sEigyosyoCD = sEigyosyoCD
End Property
Public Property Let gjr080_EigyosyoName(sEigyosyoName As String)    '営業所名称
    gjr080_sEigyosyoName = sEigyosyoName
End Property
Public Property Let gjr080_SysDate(sSysDate As String)              'ｼｽﾃﾑ日付
    gjr080_sSysDate = sSysDate
End Property

'◆ gjr110 ◆
Public Property Let gjr110_Taisyobi(sTaisyobi As String)            '対象日データ
    gjr110_sTaisyobi = sTaisyobi
End Property
Public Property Let gjr110_Hyouji(sBetu As Integer)                 '表示条件
    gjr110_sHyouji = sBetu
End Property
Public Property Let gkr160_YMD(sKikan As String)                    '対象期間
    gkr160_sYMD = sKikan
End Property

'☆☆☆☆☆☆　　シフト管理　　☆☆☆☆☆☆　　シフト管理　　☆☆☆☆☆☆　　シフト管理　　☆☆☆☆☆☆
'◆ ger070 ◆
Public Property Let ger070_KigyoCD(sKigyoCd As Long)                '企業CD
    ger070_sKigyoCD = sKigyoCd
End Property
Public Property Let ger070_KigyoNM(sKigyoNm As String)              '企業名称
    ger070_sKigyoNM = sKigyoNm
End Property
Public Property Let ger070_Nengetu(sNengetu As String)              '対象日データ
    ger070_sNengetu = sNengetu
End Property
Public Property Let ger070_StartTime(sStartTime As Integer)         '企業開始時間
    ger070_sStartTime = sStartTime
End Property
Public Property Let ger070_HasuFlg(sHasuFlg As Integer)             '金額端数処理
    ger070_sHasuFlg = sHasuFlg
End Property

'◆ ger080 ◆
Public Property Let ger080_KigyoCD(sKigyoCd As Long)                '企業CD
    ger080_sKigyoCD = sKigyoCd
End Property
Public Property Let ger080_KigyoNM(sKigyoNm As String)              '企業名称
    ger080_sKigyoNM = sKigyoNm
End Property
Public Property Let ger080_Nengetu(sNengetu As String)              '対象日データ
    ger080_sNengetu = sNengetu
End Property
Public Property Let ger080_StartTime(sStartTime As Integer)         '企業開始時間
    ger080_sStartTime = sStartTime
End Property
Public Property Let ger080_HasuFlg(sHasuFlg As Integer)             '金額端数処理
    ger080_sHasuFlg = sHasuFlg
End Property

'◆ ger090 ◆
Public Property Let ger090_KigyoCD(sKigyoCd As Long)                '企業CD
    ger090_sKigyoCD = sKigyoCd
End Property
Public Property Let ger090_KigyoNM(sKigyoNm As String)              '企業名称
    ger090_sKigyoNM = sKigyoNm
End Property
Public Property Let ger090_Nengetu(sNengetu As String)              '対象日データ
    ger090_sNengetu = sNengetu
End Property
Public Property Let ger090_HasuFlg(sHasuFlg As Integer)             '金額端数処理
    ger090_sHasuFlg = sHasuFlg
End Property

'◆ ger100 ◆
Public Property Let ger100_KigyoCD(sKigyoCd As Long)                '企業CD
    ger100_sKigyoCD = sKigyoCd
End Property
Public Property Let ger100_KigyoNM(sKigyoNm As String)              '企業名称
    ger100_sKigyoNM = sKigyoNm
End Property
Public Property Let ger100_Nengetu(sNengetu As String)              '対象日データ
    ger100_sNengetu = sNengetu
End Property
Public Property Let ger100_StartTime(sStartTime As Integer)         '企業開始時間
    ger100_sStartTime = sStartTime
End Property
Public Property Let ger100_Sai(sSai As Integer)                     '差異ﾌﾗｸﾞ
    ger100_sSai = sSai
End Property

'☆☆☆☆☆☆　　在庫管理　　☆☆☆☆☆☆　　在庫管理　　☆☆☆☆☆☆　　在庫管理　　☆☆☆☆☆☆
'◆ ggr120 ◆
Public Property Let ggr120_Jyoken(sJyoken As Long)                  '検索条件(売上出庫・入力出庫・全出庫)
    ggr120_sJyoken = sJyoken
End Property
Public Property Let ggr120_TenpoBumon(sTenpoBumon As Long)          '検索条件(店舗別・部門別)
    ggr120_sTenpoBumon = sTenpoBumon
End Property
Public Property Let ggr120_TaisyoYMD(sTaisyoYMD As String)          '在庫締日
    ggr120_sTaisyoYMD = sTaisyoYMD
End Property

'◆ ggr140_1 ◆
Public Property Let ggr140_1_Jyoken(sJyoken As Long)                '検索条件(店舗別・部門別)
    ggr140_1_sJyoken = sJyoken
End Property
Public Property Let ggr140_1_KigyoCD(sKigyoCd As Long)              '企業CD
    ggr140_1_sKigyoCD = sKigyoCd
End Property
Public Property Let ggr140_1_KigyoNM(sKigyoNm As String)            '企業名称
    ggr140_1_sKigyoNM = sKigyoNm
End Property
Public Property Let ggr140_1_Nengetu(sNengetu As String)            '対象日データ
    ggr140_1_sNengetu = sNengetu
End Property
'◆ ggr140_2 ◆
Public Property Let ggr140_2_Jyoken(sJyoken As Long)                '検索条件(店舗別・部門別)
    ggr140_2_sJyoken = sJyoken
End Property
Public Property Let ggr140_2_KigyoCD(sKigyoCd As Long)              '企業CD
    ggr140_2_sKigyoCD = sKigyoCd
End Property
Public Property Let ggr140_2_KigyoNM(sKigyoNm As String)            '企業名称
    ggr140_2_sKigyoNM = sKigyoNm
End Property
Public Property Let ggr140_2_TenpoCD(sTenpoCd As String)            '店舗CD
    ggr140_2_sTenpoCD = sTenpoCd
End Property
Public Property Let ggr140_2_TenpoNM(sTenpoNm As String)            '店舗名称
    ggr140_2_sTenpoNM = sTenpoNm
End Property
Public Property Let ggr140_2_BumonCD(sBumonCd As String)            '部門CD
    ggr140_2_sBumonCD = sBumonCd
End Property
Public Property Let ggr140_2_BumonNM(sBumonNm As String)            '部門名称
    ggr140_2_sBumonNM = sBumonNm
End Property
Public Property Let ggr140_2_SyokuzaiCD(sSyokuzaiCd As String)      '食材CD
    ggr140_2_sSyokuzaiCD = sSyokuzaiCd
End Property
Public Property Let ggr140_2_SyokuzaiNM(sSyokuzaiNm As String)      '食材名称
    ggr140_2_sSyokuzaiNM = sSyokuzaiNm
End Property
Public Property Let ggr140_2_Nengetu(sNengetu As String)            '対象日データ
    ggr140_2_sNengetu = sNengetu
End Property
Public Property Let ggr140_2_Zenzan_Su(sZenzan_Su As String)        '前月残在庫数量
    ggr140_2_sZenzan_Su = sZenzan_Su
End Property
Public Property Let ggr140_2_Zenzan_Kin(sZenzan_Kin As String)      '前月残在庫金額
    ggr140_2_sZenzan_Kin = sZenzan_Kin
End Property
Public Property Let ggr140_2_Touzan_Kin(sTouzan_Kin As String)      '当月残在庫金額
    ggr140_2_sTouzan_Kin = sTouzan_Kin
End Property

'◆ ggr170 ◆
Public Property Let ggr170_KensakuJyouken(sKensakuJyouken As Long)  '検索条件
    ggr170_sKensakuJyouken = sKensakuJyouken
End Property
Public Property Let ggr170_Nengetu(sNengetu As String)              '対象日データ
    ggr170_sNengetu = sNengetu
End Property

'◆ ggr180 ◆
Public Property Let ggr180_KensakuJyouken(sKensakuJyouken As Long)  '検索条件
    ggr180_sKensakuJyouken = sKensakuJyouken
End Property
Public Property Let ggr180_Nengetu(sNengetu As String)              '対象日データ
    ggr180_sNengetu = sNengetu
End Property
Public Property Let ggr180_SQL_GK(sSQL_GK As String)                '総合計SQL
    ggr180_sSQL_GK = sSQL_GK
End Property

'◆ ggr190 ◆
Public Property Let ggr190_KensakuJyouken(sKensakuJyouken As Long)  '検索条件
    ggr190_sKensakuJyouken = sKensakuJyouken
End Property
Public Property Let ggr190_RZaikoKbn(sRZaikoKbn As Long)            '理論在庫表示区分
    ggr190_sRZaikoKbn = sRZaikoKbn
End Property

'◆ ggr210 ◆
Public Property Let ggr210_Tanaoroshibi(sTanaoroshibi As String)    '棚卸日
    ggr210_sTanaoroshibi = sTanaoroshibi
End Property

'◆ ggr220 ◆
Public Property Let ggr220_Tanaoroshibi(sTanaoroshibi As String)    '棚卸日
    ggr220_sTanaoroshibi = sTanaoroshibi
End Property

'◆ ggr240 ◆
Public Property Let ggr240_Jyoken(sJyoken As String)                '棚卸日
    ggr240_sJyoken = sJyoken
End Property
Public Property Let ggr240_TaisyoYMD(sTaisyoYMD As String)          '対象期間
    ggr240_sTaisyoYMD = sTaisyoYMD
End Property
Public Property Let ggr240_ZenTanaYMD(sZenTanaYMD As String)        '前回棚卸日
    ggr240_sZenTanaYMD = sZenTanaYMD
End Property
Public Property Let ggr240_KonTanaYMD(sKonTanaYMD As String)        '今回棚卸日
    ggr240_sKonTanaYMD = sKonTanaYMD
End Property
Public Property Let ggr240_Tanni(sTanni As String)                '棚卸日
    ggr240_sTanni = sTanni
End Property

'☆☆☆☆☆☆　　買掛管理　　☆☆☆☆☆☆　　買掛管理　　☆☆☆☆☆☆　　買掛管理　　☆☆☆☆☆☆
'◆ GKR020 ◆
Public Property Let gkr020_SiharaiDate(sSiharaiDate As String)      '支払予定日
    gkr020_sSiharaiDate = sSiharaiDate
End Property
Public Property Let gkr020_KigyoName(sKigyoName As String)          '企業名称
    gkr020_sKigyoName = sKigyoName
End Property
Public Property Let gkr020_SysDate(sSysDate As String)              'ｼｽﾃﾑ日付
    gkr020_sSysDate = sSysDate
End Property

'◆ GKR030 ◆
Public Property Let gkr030_KigyoNM(sKigyoNm As String)              '企業名称
    gkr030_sKigyoNM = sKigyoNm
End Property

'◆ GKR040 ◆
Public Property Let gkr040_KigyoNM(sKigyoNm As String)              '企業名称
    gkr040_sKigyoNm = sKigyoNm
End Property
Public Property Let gkr040_YMD(sKikan As String)                    '対象期間
    gkr040_sYMD = sKikan
End Property

'◆ GKR200 ◆
Public Property Let gkr200_KigyoNM(sKigyoNm As String)              '企業名称
    gkr200_sKigyoNM = sKigyoNm
End Property

'☆☆☆☆☆☆　　損益管理　　☆☆☆☆☆☆　　損益管理　　☆☆☆☆☆☆　　損益管理　　☆☆☆☆☆☆
'◆ gfr020 ◆
Public Property Let gfr020_KigyoCD(sKigyoCd As Long)                '企業CD
    gfr020_sKigyoCD = sKigyoCd
End Property
Public Property Let gfr020_KigyoNM(sKigyoNm As String)              '企業名称
    gfr020_sKigyoNM = sKigyoNm
End Property
Public Property Let gfr020_Taisyobi(sTaisyobi As String)            '対象日データ
    gfr020_sTaisyobi = sTaisyobi
End Property
Public Property Let gfr020_From(sFrom As String)                    '対象日From
    gfr020_sFrom = sFrom
End Property
Public Property Let gfr020_SYS(sSYS As String)                      '対象日From
    gfr020_sSYS = sSYS
End Property
Public Property Let gfr020_To(sTo As String)                        '対象日To
    gfr020_sTO = sTo
End Property
Public Property Let gfr020_Kubun(sKubun As String)                  '本部・支店区分
    gfr020_sKubun = sKubun
End Property

'◆ gfr030 ◆
Public Property Let gfr030_KigyoCD(sKigyoCd As Long)                '企業CD
    gfr030_sKigyoCD = sKigyoCd
End Property
Public Property Let gfr030_KigyoNM(sKigyoNm As String)              '企業名称
    gfr030_sKigyoNM = sKigyoNm
End Property
Public Property Let gfr030_Taisyobi(sTaisyobi As String)            '対象日データ
    gfr030_sTaisyobi = sTaisyobi
End Property
Public Property Let gfr030_From(sFrom As String)                    '対象日From
    gfr030_sFrom = sFrom
End Property
Public Property Let gfr030_To(sTo As String)                        '対象日To
    gfr030_sTO = sTo
End Property
Public Property Let gfr030_Betu(sBetu As String)                    '検索条件
    gfr030_sBetu = sBetu
End Property
Public Property Let gfr030_Kubun(sKubun As Integer)                 '検索条件
    gfr030_sKubun = sKubun
End Property

'◆ gfr050 ◆
Public Property Let gfr050_KigyoCD(sKigyoCd As Long)                '企業CD
    gfr050_sKigyoCD = sKigyoCd
End Property
Public Property Let gfr050_KigyoNM(sKigyoNm As String)              '企業名称
    gfr050_sKigyoNM = sKigyoNm
End Property
Public Property Let gfr050_From(sFrom As String)                    '対象日From
    gfr050_sFrom = sFrom
End Property
Public Property Let gfr050_To(sTo As String)                        '対象日To
    gfr050_sTO = sTo
End Property

'◆ gfr060 ◆
Public Property Let gfr060_Nengetu(sNengetu As String)              '対象年月度
    gfr060_sNengetu = sNengetu
End Property

'◆ gfr070 ◆
Public Property Let gfr070_Nengetu(sNengetu As String)              '対象年月度
    gfr070_sNengetu = sNengetu
End Property

'◆ gfr080 ◆
Public Property Let gfr080_KigyoCD(sKigyoCd As Long)                '企業CD
    gfr080_sKigyoCD = sKigyoCd
End Property
Public Property Let gfr080_KigyoNM(sKigyoNm As String)              '企業名称
    gfr080_sKigyoNM = sKigyoNm
End Property
Public Property Let gfr080_Taisyobi(sTaisyobi As String)            '対象日データ
    gfr080_sTaisyobi = sTaisyobi
End Property
Public Property Let gfr080_Betu(sBetu As Integer)                   '検索条件
    gfr080_sBetu = sBetu
End Property

'◆ gfr090 ◆
Public Property Let gfr090_KigyoCD(sKigyoCd As Long)                '企業CD
    gfr090_sKigyoCD = sKigyoCd
End Property
Public Property Let gfr090_KigyoNM(sKigyoNm As String)              '企業名称
    gfr090_sKigyoNM = sKigyoNm
End Property
Public Property Let gfr090_TaisyouNendo(sTaisyouNendo As Long)      '対象年度
    gfr090_sTaisyouNendo = sTaisyouNendo
End Property

'◆ gfr100 ◆
Public Property Let gfr100_KigyoCD(sKigyoCd As Long)                '企業CD
    gfr100_sKigyoCD = sKigyoCd
End Property
Public Property Let gfr100_KigyoNM(sKigyoNm As String)              '企業名称
    gfr100_sKigyoNM = sKigyoNm
End Property
Public Property Let gfr100_Taisyobi(sTaisyobi As String)            '対象日データ
    gfr100_sTaisyobi = sTaisyobi
End Property
Public Property Let gfr100_Betu(sBetu As Integer)                   '検索条件
    gfr100_sBetu = sBetu
End Property

'☆☆☆☆☆☆　　売掛管理　　☆☆☆☆☆☆　　売掛管理　　☆☆☆☆☆☆　　売掛管理　　☆☆☆☆☆☆
'◆ gcf020 ◆
Public Property Let gcf020_KigyoNm(sKigyoNm As String)              '企業名称
    gcf020_sKigyoNM = sKigyoNm
End Property
Public Property Let gcf020_KigyoYubin(sKigyoYubin As String)        '企業郵便番号
    gcf020_sKigyoYubin = sKigyoYubin
End Property
Public Property Let gcf020_KigyoAddress1(sKigyoAddress1 As String)  '企業住所1
    gcf020_sKigyoAddress1 = sKigyoAddress1
End Property
Public Property Let gcf020_KigyoAddress2(sKigyoAddress2 As String)  '企業住所2
    gcf020_sKigyoAddress2 = sKigyoAddress2
End Property
Public Property Let gcf020_KigyoTel(sKigyoTel As String)            '企業電話番号
    gcf020_sKigyoTel = sKigyoTel
End Property

'◆ gcr040 ◆
Public Property Let gcr040_KigyoCD(sKigyoCd As Long)                '企業CD
    gcr040_sKigyoCD = sKigyoCd
End Property
Public Property Let gcr040_KigyoNM(sKigyoNm As String)              '企業名称
    gcr040_sKigyoNM = sKigyoNm
End Property
Public Property Let gcr040_Taisyobi(sTaisyobi As String)            '対象日データ
    gcr040_sTaisyobi = sTaisyobi
End Property

'◆ gcr050 ◆
Public Property Let gcr050_KigyoNM(sKigyoNm As String)              '企業名称
    gcr050_sKigyoNM = sKigyoNm
End Property
Public Property Let gcr050_Taisyobi(sTaisyobi As String)            '対象日データ
    gcr050_sTaisyobi = sTaisyobi
End Property

'◆ gcr060 ◆
Public Property Let gcr060_KigyoNM(sKigyoNm As String)              '企業名称
    gcr060_sKigyoNM = sKigyoNm
End Property
Public Property Let gcr060_Taisyobi(sTaisyobi As String)            '対象日データ
    gcr060_sTaisyobi = sTaisyobi
End Property

'☆☆☆☆☆☆　　顧客管理　　☆☆☆☆☆☆　　顧客管理　　☆☆☆☆☆☆　　顧客管理　　☆☆☆☆☆☆
'◆ gir110 ◆
Public Property Let gir110_KigyoCD(sKigyoCd As Long)                '企業CD
    gir110_sKigyoCD = sKigyoCd
End Property
Public Property Let gir110_KigyoNM(sKigyoNm As String)              '企業名称
    gir110_sKigyoNM = sKigyoNm
End Property
Public Property Let gir110_Nengetu(sNengetu As String)              '対象日データ
    gir110_sNengetu = sNengetu
End Property

'◆ gir120 ◆
Public Property Let gir120_KigyoCD(sKigyoCd As Long)                '企業CD
    gir120_sKigyoCD = sKigyoCd
End Property
Public Property Let gir120_KigyoNM(sKigyoNm As String)              '企業名称
    gir120_sKigyoNM = sKigyoNm
End Property
Public Property Let gir120_Nengetu(sNengetu As String)              '対象日データ
    gir120_sNengetu = sNengetu
End Property

'◆ gir130 ◆
Public Property Let gir130_KigyoCD(sKigyoCd As Long)                '企業CD
    gir130_sKigyoCD = sKigyoCd
End Property
Public Property Let gir130_KigyoNM(sKigyoNm As String)              '企業名称
    gir130_sKigyoNM = sKigyoNm
End Property
Public Property Let gir130_Nengetu(sNengetu As String)              '対象日データ
    gir130_sNengetu = sNengetu
End Property

'◆ gir140 ◆
Public Property Let gir140_KigyoCD(sKigyoCd As Long)                '企業CD
    gir140_sKigyoCD = sKigyoCd
End Property
Public Property Let gir140_KigyoNM(sKigyoNm As String)              '企業名称
    gir140_sKigyoNM = sKigyoNm
End Property
Public Property Let gir140_Nengetu(sNengetu As String)              '対象日データ
    gir140_sNengetu = sNengetu
End Property

'◆ gir150 ◆
Public Property Let gir150_KigyoCD(sKigyoCd As Long)                '企業CD
    gir150_sKigyoCD = sKigyoCd
End Property
Public Property Let gir150_KigyoNM(sKigyoNm As String)              '企業名称
    gir150_sKigyoNM = sKigyoNm
End Property
Public Property Let gir150_Nengetu(sNengetu As String)              '対象日データ
    gir150_sNengetu = sNengetu
End Property

'◆ gir160 ◆
Public Property Let gir160_KigyoCD(sKigyoCd As Long)                '企業CD
    gir160_sKigyoCD = sKigyoCd
End Property
Public Property Let gir160_KigyoNM(sKigyoNm As String)              '企業名称
    gir160_sKigyoNM = sKigyoNm
End Property
Public Property Let gir160_Nengetu(sNengetu As String)              '対象日データ
    gir160_sNengetu = sNengetu
End Property

'◆ gir170 ◆
Public Property Let gir170_KigyoCD(sKigyoCd As Long)                '企業CD
    gir170_sKigyoCD = sKigyoCd
End Property
Public Property Let gir170_KigyoNM(sKigyoNm As String)              '企業名称
    gir170_sKigyoNM = sKigyoNm
End Property
Public Property Let gir170_Nengetu(sNengetu As String)              '対象日データ
    gir170_sNengetu = sNengetu
End Property

'◆ gir250 ◆
Public Property Let gir250_KigyoCD(sKigyoCd As String)              '企業CD
    gir250_sKigyoCD = sKigyoCd
End Property
Public Property Let gir250_KigyoNM(sKigyoNm As String)              '企業名称
    gir250_sKigyoNM = sKigyoNm
End Property
Public Property Let gir250_Sort(sSort As Integer)                   'ソート対象項目
    gir250_sSort = sSort
End Property
Public Property Let gir250_Step(sStep As Integer)                   'ソート対象項目
    gir250_sStep = sStep
End Property

'◆ gir260 ◆
Public Property Let gir260_MaxCnt(sMaxCnt As Long)                  '対象レコード件数
    gir260_sMaxCnt = sMaxCnt
End Property
Public Property Let gir260_Print(sPrint As Integer) '対象レコード件数
    gir260_sPrint = sPrint
End Property

'☆☆☆☆☆☆　　仕入管理　　☆☆☆☆☆☆　　仕入管理　　☆☆☆☆☆☆　　仕入管理　　☆☆☆☆☆☆
'◆ GSR070 ◆
Public Property Let gsr070_Nengappi(sNengappi As String)            '対象年月日
    gsr070_sNengappi = sNengappi
End Property
Public Property Let gsr070_ShuturyokuTani(sShuturyokuTani As String) '出力単位
    gsr070_sShuturyokuTani = sShuturyokuTani
End Property
Public Property Let gsr070_TenpoKbn(sTenpoKbn As String)            '店舗区分
    gsr070_sTenpoKbn = sTenpoKbn
End Property
Public Property Let gsr070_KamokuKbn(sKamokuKbn As String)          '科目集計区分
    gsr070_sKamokuKbn = sKamokuKbn
End Property

'◆ GSR080 ◆
Public Property Let gsr080_Kikan(sKikan As String)                  '対象期間
    gsr080_sKikan = sKikan
End Property
Public Property Let gsr080_KeyTani(sKeyTani As String)              'キー単位
    gsr080_sKeyTani = sKeyTani
End Property
Public Property Let gsr080_Flg(sFlg As String)                      'フラグ
    gsr080_sFlg = sFlg
End Property

'◆ GSR090 ◆
Public Property Let gsr090_Kikan(sKikan As String)                  '対象期間
    gsr090_sKikan = sKikan
End Property
Public Property Let gsr090_KeyTani(sKeyTani As String)              'キー単位
    gsr090_sKeyTani = sKeyTani
End Property
Public Property Let gsr090_Flg(sFlg As String)                      'フラグ
    gsr090_sFlg = sFlg
End Property

'◆ GSR100 ◆
Public Property Let gsr100_KikanFrom(sKikanFrom As String)          '対象期間FROM
    gsr100_sKikanFrom = sKikanFrom
End Property
Public Property Let gsr100_KikanTo(sKikanTo As String)              '対象期間TO
    gsr100_sKikanTo = sKikanTo
End Property
Public Property Let gsr100_SyuFlg(sSyuFlg As String)                'フラグ
    gsr100_sSyuFlg = sSyuFlg
End Property
Public Property Let gsr100_SyuTani(sSyuTani As String)              '集計単位(地区or業態)
    gsr100_sSyuTani = sSyuTani
End Property

'◆ GSR110 ◆
Public Property Let gsr110_KikanFrom(sKikanFrom As String)          '対象期間FROM
    gsr110_sKikanFrom = sKikanFrom
End Property
Public Property Let gsr110_KikanTo(sKikanTo As String)              '対象期間TO
    gsr110_sKikanTo = sKikanTo
End Property
Public Property Let gsr110_SyukeiFlg(sSyukeiFlg As String)          'フラグ
    gsr110_sSyukeiFlg = sSyukeiFlg
End Property

'◆ GSR160 ◆
Public Property Let gsr160_Kikan(sKikan As String)                  '対象期間
    gsr160_sKikan = sKikan
End Property
Public Property Let gsr160_Tani(sFlg As String)                     '出力単位
    gsr160_sTani = sFlg
End Property

'◆ gur050 ◆
Public Property Let gur050_YMD(sTaisyobi As String)                '対象日データ
    gur050_sYMD = sTaisyobi
End Property
Public Property Let gur050_DispKbn(sDispKbn As Integer)             '企業CD
    gur050_sDispKbn = sDispKbn
End Property
Public Property Let gur050_KigyoNM(sKigyoNm As String)              '企業名称
    gur050_sKigyoNM = sKigyoNm
End Property
Public Property Let gur050_OutKbn(OutKbn As Integer)                 '出力区分
    gur050_sOutKbn = OutKbn
End Property
Public Property Let gur050_Zandaka(sDispKbn As Integer)             '残高表示
    gur050_sZandaka = sDispKbn
End Property
Public Property Let gur050_DispMoneyKbn(sDispMoneyKbn As Integer)   '金額表示区分
    gur050_sDispMoneyKbn = sDispMoneyKbn
End Property

