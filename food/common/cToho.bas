Attribute VB_Name = "cToho"

Option Explicit

'************************************************************************
'   プログラム名 ：TOHOプロジェクト専用
'************************************************************************

Public Function cfGetTanka(xKigyo As Currency, xTenpo As Long, _
                           xDate As String, ByRef xTanka() As String) As Boolean
'************************************************************************
'*  関数名　　: afGetTankaTime()
'*  版数　　　: 001
'*  機能概要　: 単価時間の取得
'*  引数　　　: xKigyo:企業CD xTenpo:店舗CD xDate:対象日付
'*  戻り値　　: xTanka():単価時間(1列目)＆パターン(2列目) True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: 2002/01/09 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xSql As String  'SQL

    cfGetTanka = False      '戻値初期化

    '単価ｶﾚﾝﾀﾞｰよりﾃﾞｰﾀを取得
    xSql = "PB_時間帯 " & xKigyo & ",'" & xDate & "'," & xTenpo & ",',M_企業勤務ﾊﾟﾀｰﾝ.開始時間'"
    Select Case cDaoSel2Mem(xSql, xTanka)
    Case SQL_DATA_NONE
        ReDim Preserve xTanka(1, 0)
        xTanka(0, 0) = "00:00"
        xTanka(1, 0) = "1"
    Case SQL_NG
        'NG
        Exit Function
    End Select

    cfGetTanka = True       '戻値設定
    
End Function

Public Function cfRecipe(apstrKigyoCd As Long, apstrTenpoCd As Integer, ByRef apstrMenuTbl() As String, ByRef apstrRecBuf() As String)
'*************************************************************************************
'*  関数名　　: function cfRecipe()
'*  版数　　　: 001
'*  機能概要　: M_ﾚｼﾋﾟを参照し、指定されたﾒﾆｭｰの構成原材料を抽出する
'*  引数　　　: apstrKigyoCd           企業コード
'*  　　　　　: apstrTenpoCd           店舗コード
'*  　　　　　: apstrMenuTbl           ﾒﾆｭｰ配列(ﾒﾆｭｰCD,数量,ﾒﾆｭｰ区分(0:ﾒﾆｭｰ,1:半製品))
'*  　　　　　: apstrRecBuf() (OUT)    抽出ﾃﾞｰﾀ(ﾌｨｰﾙﾄﾞ,ﾚｺｰﾄﾞ)
'*                                             (0,n) :原材料コード
'*                                             (1,n) :使用量
'*                                             (2,n) :使用量（廃棄率込み）
'*                                             ※使用量は少数第４位を切上
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　: 速度向上のためDB接続は前もって行っておいてください
'*  更新履歴　: 2001/02/09 Ver 001 版数を001とする  by 志藤
'*  更新履歴　: 2002/02/12 Ver 002 ASPからVBに対応(M_レシピにないﾒﾆｭｰCDは無視)  by 宮城
'*************************************************************************************
    Dim apstrGyotaiCd   As Long            '業態コード
    Dim apstrWkTable()  As String           'ワーク配列
    Dim xIdx1           As Integer         'ループカウンタ１
    Dim xIdx2           As Integer         'ループカウンタ２
    Dim apintKensu      As Currency         '原材料件数
    Dim apstrFindFlg    As Integer         '配列検索用フラグ
    Dim apintRecipeCnt  As Currency         '原材料件数カウント（集計前）
    Dim apFlg           As Integer
    
    cfRecipe = False            '関数の戻り値
    apintKensu = 0              '原材料件数（集計後）
    apintRecipeCnt = 0          '原材料件数カウント（集計前）
    apFlg = 0                   'レシピ情報の有無
    
    '業態コード取得
    If cDaoGetData("M_店舗", "業態CD", "企業CD = " & apstrKigyoCd & " AND 店舗CD = " & apstrTenpoCd & "", apstrGyotaiCd, False) = False Then Exit Function
    
    For xIdx1 = 0 To UBound(apstrMenuTbl, 2)
        'レシピ情報取得
        If cfGetRecipe(apstrKigyoCd, apstrGyotaiCd, apstrMenuTbl(0, xIdx1), CCur(apstrMenuTbl(2, xIdx1)), CCur(apstrMenuTbl(1, xIdx1)), 0, 1, 1, apintRecipeCnt, apstrWkTable) = False Then
            '展開できないメニューがあっても無視 2002/02/18 miyagi
            'Exit Function
        Else
            'メニュー展開成功
            apFlg = 1
        End If
    Next
    If apFlg = 0 Then Exit Function
    '原材料集計
    ReDim Preserve apstrRecBuf(2, 0)
    For xIdx1 = 0 To UBound(apstrWkTable, 2)
        apstrFindFlg = False
        For xIdx2 = 0 To apintKensu - 1
            If CStr(apstrWkTable(0, xIdx1)) = CStr(apstrRecBuf(0, xIdx2)) Then
                '配列に原材料コードが存在していたとき
                apstrRecBuf(1, xIdx2) = Int((CCur(apstrRecBuf(1, xIdx2)) + CCur(apstrWkTable(1, xIdx1)) + 0.0009) * 1000) / 1000
                apstrRecBuf(2, xIdx2) = Int((CCur(apstrRecBuf(2, xIdx2)) + CCur(apstrWkTable(2, xIdx1)) + 0.0009) * 1000) / 1000
                apstrFindFlg = True
                Exit For
            End If
        Next
        If apstrFindFlg = False Then
            '配列に原材料コードが存在しなかったとき
            ReDim Preserve apstrRecBuf(2, apintKensu)
            apstrRecBuf(0, apintKensu) = apstrWkTable(0, xIdx1)
            apstrRecBuf(1, apintKensu) = Int((CCur(apstrWkTable(1, xIdx1)) + 0.0009) * 1000) / 1000
            apstrRecBuf(2, apintKensu) = Int((CCur(apstrWkTable(2, xIdx1)) + 0.0009) * 1000) / 1000
            apintKensu = apintKensu + 1
        End If
    Next
    
    cfRecipe = True                 '関数の戻り値
End Function

Public Function cfGetRecipe(apstrKigyoCd As Long, apstrGyotaiCd As Long, apstrMenuCd As String, apstrMenuKbn As Currency, apstrSuryo As Currency, _
apstrLevel As Long, apcurBairitsu As Currency, apcurSiyouRuiseki As Currency, apintRecipeCnt As Currency, apstrRecBuf() As String)
'************************************************************************
'*  関数名      : function cfGetRecipe
'*  版数        : 001
'*  機能概要    : ﾚｼﾋﾟ展開補助関数（共通関数cfRecipeから呼び出される。）
'*  引数        : apstrKigyoCd                企業コード
'*              : apstrGyotaiCd           業態コード
'*              : apstrMenuCd             メニューコード
'*              : apstrMenuKbn                メニュー区分
'*  　　　　　  : apstrSuryo              数量
'*  　　　　　  : apstrLevel              レシピ階層
'*  　　　　　  : apcurBairitsu           調理倍率の累積
'*  　　　　　  : apcurSiyouRuiseki       廃棄率込みの使用率累積
'*  　　　　　  : apintRecipeCnt          原材料件数カウント
'*  　　　　　  : apstrRecBuf() (OUT)     抽出ﾃﾞｰﾀ(ﾌｨｰﾙﾄﾞ,ﾚｺｰﾄﾞ)
'*              :                               (0,n) :原材料コード
'*              :                               (1,n) :使用量
'*              :                               (2,n) :使用量（廃棄率込み）
'*  戻り値      : True 成功, False 失敗
'*  備考        :
'*  更新履歴    : 2001/02/09 Ver 001 版数を001とする  by 志藤
'*              : 2002/02/12 Ver 002 ASPからVBに対応  by 宮城
'*              : 2011/05/27 Rev 11.5.27 調理倍率が入力された場合の出庫数量算出バグ修正 by 鈴木
'*              : Rev 12.5.26 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'************************************************************************
    Dim apstrZairyoData()   As String            '原材料マスタ用
    Dim xTemp               As Currency         'Temp
    Dim xIdx1               As Integer         'ループカウンタ１
    Dim xSql                As String
    cfGetRecipe = False             '関数の戻り値
    
    'レシピ階層チェック
    apstrLevel = apstrLevel + 1
    If apstrLevel > 3 Then              'レシピが３階層を超えるとエラー
        Exit Function
    End If
    
    xSql = "SELECT M_ﾚｼﾋﾟ.食材CD,M_企業食材.半製品区分,M_ﾚｼﾋﾟ.使用数量,M_企業食材.調理倍率,M_企業食材.廃棄率 "
    xSql = xSql & "FROM M_ﾚｼﾋﾟ INNER JOIN M_企業食材 ON (M_ﾚｼﾋﾟ.食材CD = M_企業食材.企業食材CD) "
    xSql = xSql & "AND (M_ﾚｼﾋﾟ.企業CD = M_企業食材.企業CD) "
    xSql = xSql & "WHERE M_ﾚｼﾋﾟ.企業CD = " & apstrKigyoCd & " AND M_ﾚｼﾋﾟ.業態CD = " & apstrGyotaiCd & " "
    xSql = xSql & "AND M_ﾚｼﾋﾟ.ﾒﾆｭｰCD = '" & apstrMenuCd & "' AND M_ﾚｼﾋﾟ.ﾒﾆｭｰ区分 = " & apstrMenuKbn
    Select Case cDaoSel2Mem(xSql, apstrZairyoData())
    Case SQL_DATA_NONE
        Exit Function
    Case SQL_NG
    'エラー
        Exit Function
    End Select
    
    ' 調理倍率と廃棄率を一時保存
    Dim xcurTempBairitsu
    Dim xcurTempSiyouRuiseki
    xcurTempBairitsu = apcurBairitsu
    xcurTempSiyouRuiseki = apcurSiyouRuiseki
    
    For xIdx1 = 0 To UBound(apstrZairyoData, 2)
        '調理倍率の累積
        apcurBairitsu = CCur(apcurBairitsu) * CCur(apstrZairyoData(3, xIdx1))
        '廃棄率込みの使用率累積
        apcurSiyouRuiseki = CCur(apcurSiyouRuiseki) * (1 - CCur(apstrZairyoData(4, xIdx1)) / 100)
        
        If apstrZairyoData(1, xIdx1) = "0" Then
        '原材料     使用量をテーブルに読み込む
            ReDim Preserve apstrRecBuf(2, apintRecipeCnt)
            '原材料コード
            apstrRecBuf(0, apintRecipeCnt) = apstrZairyoData(0, xIdx1)
            If apcurBairitsu = 0 Then
                '使用量
                apstrRecBuf(1, apintRecipeCnt) = 0
                '使用量（廃棄率込み）
                apstrRecBuf(2, apintRecipeCnt) = 0
            Else
                '使用量
                apstrRecBuf(1, apintRecipeCnt) = CCur(apstrSuryo) * CCur(apstrZairyoData(2, xIdx1)) / CCur(apcurBairitsu)
                '使用量（廃棄率込み）
                apstrRecBuf(2, apintRecipeCnt) = CCur(apstrSuryo) * CCur(apstrZairyoData(2, xIdx1)) * CCur(apcurSiyouRuiseki) / CCur(apcurBairitsu)
            End If
            '原材料件数カウント
            apintRecipeCnt = apintRecipeCnt + 1
        Else
        '半製品     さらにレシピ展開する
            If cfGetRecipe(apstrKigyoCd, apstrGyotaiCd, apstrZairyoData(0, xIdx1), 1, CCur(apstrSuryo) * apstrZairyoData(2, xIdx1), _
                        apstrLevel, apcurBairitsu, apcurSiyouRuiseki, apintRecipeCnt, apstrRecBuf) = False Then
                '展開できない半製品食材があっても無視   2002/02/18 miyagi
                'Exit Function
            End If
            'レベルを戻す
            apstrLevel = apstrLevel - 1
        End If
        
        apcurBairitsu = xcurTempBairitsu
        apcurSiyouRuiseki = xcurTempSiyouRuiseki
        'apcurBairitsu = 1           '調理倍率のクリア
        'apcurSiyouRuiseki = 1       '廃棄率込みの使用率のクリア
    Next
    
    cfGetRecipe = True              '関数の戻り値
End Function

Public Function cfExpandMenu(ByVal apstrKigyoCd As Long, ByRef apstrMenuTbl() As String, ByRef apstrRecBuf() As String) As Boolean
'*************************************************************************************
'*  関数名      : function cfExpandMenu()
'*  版数        : 001
'*  機能概要    : ﾚｼﾋﾟを参照し、指定されたﾒﾆｭｰの構成原材料を抽出する
'*  引数        : apstrKigyoCd           企業コード
'*              : apstrMenuTbl           ﾒﾆｭｰ配列(ﾒﾆｭｰCD,数量,ﾒﾆｭｰ区分(0:ﾒﾆｭｰ,1:半製品),新旧区分(0:共通,1:旧ﾒﾆｭｰ,2:新ﾒﾆｭｰ),業態CD,店舗CD
'*              : apstrRecBuf() (OUT)    抽出ﾃﾞｰﾀ(ﾌｨｰﾙﾄﾞ,ﾚｺｰﾄﾞ)
'*              :                              (0,n) :原材料コード
'*              :                              (1,n) :使用量
'*              :                              (2,n) :使用量（廃棄率込み）
'*              :                              ※使用量は少数第４位を切上
'*  戻り値      : True 成功, False 失敗
'*  備考        : 速度向上のためDB接続は前もって行っておいてください
'*  更新履歴    : 2006/08/09 Rev 6.8.9 新規作成 by 安倍
'*              : 2008/01/08 Rev 8.1.8 数量の計算部分バグ修正 by 大庭
'*              : 2011/05/27 Rev 11.5.27 調理倍率が入力された場合の出庫数量算出バグ修正 by 鈴木
'*************************************************************************************
    Dim apIdx As Long
    Dim apCnt As Long
    Dim apbSuccess As Boolean
    Dim apintRecipeCnt As Long
    Dim apintKensu As Long
    Dim apstrWkTbl() As String
    Dim apbFindFlg As Boolean

    cfExpandMenu = False
    apbSuccess = False
    apintRecipeCnt = 0

    For apIdx = 0 To UBound(apstrMenuTbl, 2)
        ' 引数:企業CD, 業態CD, 店舗CD, ﾒﾆｭｰCD, 数量, ﾒﾆｭｰ区分, 新旧区分, ﾚｼﾋﾟ階層, 調理倍率の累積, 廃棄率込みの使用率累積, 原材料件数のｶｳﾝﾄ, 食材情報受取ﾊﾞｯﾌｧ
        If cfExpandRecipe(apstrKigyoCd, CLng(apstrMenuTbl(4, apIdx)), CLng(apstrMenuTbl(5, apIdx)), CStr(apstrMenuTbl(0, apIdx)) _
                , CCur(apstrMenuTbl(1, apIdx)), CLng(apstrMenuTbl(2, apIdx)), CLng(apstrMenuTbl(3, apIdx)), 0, 1, 1, apintRecipeCnt, apstrWkTbl) = False Then
            ' レシピ展開に失敗しているが無視して次のメニューの処理を実行
        Else
            ' レシピ展開に成功
            apbSuccess = True
        End If
    Next apIdx

    apintKensu = 0
    ' 1メニューでもレシピ展開に成功していれば材料の集計処理を実行
    If apbSuccess = True Then
        '原材料集計
        ReDim Preserve apstrRecBuf(7, 0)
        For apIdx = 0 To UBound(apstrWkTbl, 2)
            apbFindFlg = False
            For apCnt = 0 To apintKensu - 1
''                If CStr(apstrWkTbl(0, apIdx)) = CStr(apstrRecBuf(0, apCnt)) Then
                If (CStr(apstrWkTbl(0, apIdx)) = CStr(apstrRecBuf(0, apCnt)) _
                 And CStr(apstrWkTbl(4, apIdx)) = CStr(apstrRecBuf(4, apCnt)) _
                 And CStr(apstrWkTbl(5, apIdx)) = CStr(apstrRecBuf(5, apCnt)) _
                 And CStr(apstrWkTbl(6, apIdx)) = CStr(apstrRecBuf(6, apCnt))) Then
                    '配列に原材料コードが存在していたとき
                    apstrRecBuf(1, apCnt) = Int((CCur(apstrRecBuf(1, apCnt)) + (CCur(apstrWkTbl(1, apIdx) * apstrRecBuf(3, apCnt) / CCur(apstrWkTbl(3, apIdx))) + 0.0009)) * 1000) / 1000
                    apstrRecBuf(2, apCnt) = Int((CCur(apstrRecBuf(2, apCnt)) + (CCur(apstrWkTbl(2, apIdx) * apstrRecBuf(3, apCnt) / CCur(apstrWkTbl(3, apIdx))) + 0.0009)) * 1000) / 1000
                    apbFindFlg = True
                    Exit For
                End If
            Next

            If apbFindFlg = False Then
                '配列に原材料コードが存在しなかったとき
                ReDim Preserve apstrRecBuf(7, apintKensu)
                ' 原材料コード(企業食材コード)を保存
                apstrRecBuf(0, apintKensu) = apstrWkTbl(0, apIdx)
                ' 使用量を保存
                apstrRecBuf(1, apintKensu) = Int((CCur(apstrWkTbl(1, apIdx)) + 0.0009) * 1000) / 1000
                ' 使用量(廃棄分込み)を保存
                apstrRecBuf(2, apintKensu) = Int((CCur(apstrWkTbl(2, apIdx)) + 0.0009) * 1000) / 1000
                ' 調理倍率を保存
                apstrRecBuf(3, apintKensu) = CCur(apstrWkTbl(3, apIdx))
                ' 基本食材コードを保存
                apstrRecBuf(4, apintKensu) = CStr(apstrWkTbl(4, apIdx))
                ' 業者食材コードを保存
                apstrRecBuf(5, apintKensu) = CStr(apstrWkTbl(5, apIdx))
                ' 業者コードを保存
                apstrRecBuf(6, apintKensu) = CStr(apstrWkTbl(6, apIdx))
                ' 調理単位区分を保存
                apstrRecBuf(7, apintKensu) = CStr(apstrWkTbl(7, apIdx))
                apintKensu = apintKensu + 1
            End If
        Next
    End If

    cfExpandMenu = True
    Exit Function
End Function

Public Function cfExpandRecipe(ByVal aplngKigyoCd As Long, ByVal aplngGyotaiCd As Long, ByVal aplngTenpoCd As Long _
                        , ByVal apstrMenuCd As String, ByVal apcurSuryo As Currency, ByVal aplngMenuKbn As Long, ByVal aplngOldKbn As Long _
                        , ByRef aplngLevel As Long, ByRef apcurBairitsu As Currency, ByRef apcurSiyouRuiseki As Currency _
                        , ByRef aplngZairyouCnt As Long, ByRef apstrRecBuf() As String) As Boolean
'************************************************************************
'*  関数名　　: function cfExpandRecipe
'*  版数　　　: 001
'*  機能概要　: ﾚｼﾋﾟ展開補助関数（共通関数cfExpandMenuから呼び出される。）
'*  引数　　　: aplngKigyoCd            企業コード
'*  　　　　　: aplngGyotaiCd           業態コード
'*  　　　　　: aplngTenpoCd            店舗コード
'*  　　　　　: apstrMenuCd             メニューコード
'*  　　　　　: apcurSuryo              数量
'*  　　　　　: aplngMenuKbn            メニュー区分(0:ﾒﾆｭｰ 1:半製品)
'*  　　　　　: aplngOldKbn             新旧区分(0:共通 1:旧ﾒﾆｭｰ 2:新ﾒﾆｭｰ)
'*  　　　　　: aplngLevel              レシピ階層
'*  　　　　　: apcurBairitsu           調理倍率の累積
'*  　　　　　: apcurSiyouRuiseki       廃棄率込みの使用率累積
'*  　　　　　: aplngZairyouCnt         原材料件数カウント
'*  　　　　　: apstrRecBuf() (OUT)     抽出ﾃﾞｰﾀ(ﾌｨｰﾙﾄﾞ,ﾚｺｰﾄﾞ)
'*                                              (0,n) :原材料コード(企業食材コード)
'*                                              (1,n) :使用量
'*                                              (2,n) :使用量（廃棄率込み）
'*                                              (3,n) :基本食材コード
'*                                              (4,n) :業者食材コード
'*                                              (5,n) :業者コード
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2006/09/01 Rev6.8.9 新規作成 by 安倍
'************************************************************************
    Dim aplngResult As Long
    Dim apstrZairyoData() As String
    Dim apstrTemp() As String
    Dim xSql As String
    Dim apIdx As Long
    cfExpandRecipe = False

    ' 現在のﾚｼﾋﾟ階層を1階層深める
    aplngLevel = aplngLevel + 1
    ' レシピ展開の現在階層チェック(最大深度は3)
    If aplngLevel > 3 Then
        ' これ以上はレシピ展開を行わないので現在の半製品情報を原材料情報として保存
        ReDim Preserve apstrRecBuf(7, aplngZairyouCnt)

        xSql = "select 調理倍率, 廃棄率 from M_企業食材 "
        xSql = xSql & " where 企業CD = " & aplngKigyoCd
        xSql = xSql & " and 企業食材CD = '" & apstrMenuCd & "' "
        xSql = xSql & " and 半製品区分 = 1 "
        Select Case cDaoSel2Mem(xSql, apstrTemp)
        Case SQL_NG, SQL_DATA_NONE
            Exit Function
        End Select

        ' 原材料(半製品の企業食材CD)
        apstrRecBuf(0, aplngZairyouCnt) = apstrMenuCd
        ' 調理倍率の累積
        apcurBairitsu = CCur(apcurBairitsu) * CCur(apstrTemp(0, 0))
        ' 廃棄率を含めた使用率の累積
        apcurSiyouRuiseki = CCur(apcurSiyouRuiseki) * (1 + CCur(apstrTemp(1, 0)) / 100)
        If apcurBairitsu = 0 Then
            ' 使用量
            apstrRecBuf(1, aplngZairyouCnt) = 0
            ' 使用量(廃棄込み)
            apstrRecBuf(2, aplngZairyouCnt) = 0
        Else
            ' 使用量
            apstrRecBuf(1, aplngZairyouCnt) = CCur(apcurSuryo)
            ' 使用量(廃棄込み)
            apstrRecBuf(2, aplngZairyouCnt) = CCur(apcurSuryo) * CCur(apcurSiyouRuiseki)
        End If
        ' 調理倍率
        apstrRecBuf(3, aplngZairyouCnt) = apcurBairitsu
        ' 基本食材CD
        apstrRecBuf(4, aplngZairyouCnt) = ""
        ' 業者食材CD
        apstrRecBuf(5, aplngZairyouCnt) = ""
        ' 業者CD
        apstrRecBuf(6, aplngZairyouCnt) = 0
        ' 調理単位区分
        apstrRecBuf(7, aplngZairyouCnt) = 1
        ' 原材料件数カウンタインクリメント
        aplngZairyouCnt = aplngZairyouCnt + 1

        Exit Function
    End If

    ' 該当メニューのレシピ情報を検索
    ' 新旧設定が新もしくは旧で店舗レシピに登録されているか調べる
    aplngResult = cfGetTenpoRecipeInfo(aplngKigyoCd, aplngTenpoCd, apstrMenuCd, aplngMenuKbn, aplngOldKbn, apstrZairyoData)
    Select Case aplngResult
    Case SQL_NG
        Exit Function
    Case SQL_DATA_NONE
        ' 新旧設定が共通の店舗レシピに登録されているか調べる
        aplngResult = cfGetTenpoRecipeInfo(aplngKigyoCd, aplngTenpoCd, apstrMenuCd, aplngMenuKbn, 0, apstrZairyoData)
        Select Case aplngResult
        Case SQL_NG
            Exit Function
        Case SQL_DATA_NONE
            ' 新旧設定が新もしくは旧で業態専用レシピとして登録されているか調べる
            aplngResult = cfGetGyotaiRecipeInfo(aplngKigyoCd, aplngGyotaiCd, apstrMenuCd, aplngMenuKbn, aplngOldKbn, 0, apstrZairyoData)
            Select Case aplngResult
            Case SQL_NG
                Exit Function
            Case SQL_DATA_NONE
                ' 新旧設定が共通で業態専用レシピとして登録されているか調べる
                aplngResult = cfGetGyotaiRecipeInfo(aplngKigyoCd, aplngGyotaiCd, apstrMenuCd, aplngMenuKbn, 0, 0, apstrZairyoData)
                Select Case aplngResult
                Case SQL_NG
                    Exit Function
                Case SQL_DATA_NONE
                    ' 新旧設定が新もしくは旧で業態/店舗共通レシピに登録されているか調べる
                    aplngResult = cfGetGyotaiRecipeInfo(aplngKigyoCd, aplngGyotaiCd, apstrMenuCd, aplngMenuKbn, aplngOldKbn, 1, apstrZairyoData)
                    Select Case aplngResult
                    Case SQL_NG
                        Exit Function
                    Case SQL_DATA_NONE
                        ' 新旧設定が共通の業態/店舗共通レシピに登録されているか調べる
                        aplngResult = cfGetGyotaiRecipeInfo(aplngKigyoCd, aplngGyotaiCd, apstrMenuCd, aplngMenuKbn, 0, 1, apstrZairyoData)
                        Select Case aplngResult
                        Case SQL_NG
                            Exit Function
                        Case SQL_DATA_NONE
                            ' 企業専用レシピとして登録されているか調べる(この登録がされるのは半製品のみ)
                            aplngResult = cfGetGyotaiRecipeInfo(aplngKigyoCd, 0, apstrMenuCd, aplngMenuKbn, 0, 3, apstrZairyoData)
                            Select Case aplngResult
                            Case SQL_NG
                                Exit Function
                            Case SQL_DATA_NONE
                                ' 2階層目以下のチェック中で上記の全てのパターンで見つからなかった(レシピ登録のされていない半製品)
                                If aplngLevel > 1 Then
                                    ' 現在の半製品の情報を保存
                                    ReDim Preserve apstrRecBuf(7, aplngZairyouCnt)

                                    xSql = "select 調理倍率, 廃棄率 from M_企業食材 "
                                    xSql = xSql & " where 企業CD = " & aplngKigyoCd
                                    xSql = xSql & " and 企業食材CD = '" & apstrMenuCd & "' "
                                    xSql = xSql & " and 半製品区分 = 1 "
                                    Select Case cDaoSel2Mem(xSql, apstrTemp)
                                    Case SQL_NG, SQL_DATA_NONE
                                        Exit Function
                                    End Select
                                    
                                    ' 原材料(半製品の企業食材)CD
                                    apstrRecBuf(0, aplngZairyouCnt) = apstrMenuCd
                                    ' 調理倍率の累積
                                    apcurBairitsu = CCur(apcurBairitsu) * CCur(apstrTemp(0, 0))
                                    ' 廃棄率を含めた使用率の累積
                                    apcurSiyouRuiseki = CCur(apcurSiyouRuiseki) * (1 + CCur(apstrTemp(1, 0)) / 100)
                                    If apcurBairitsu = 0 Then
                                        ' 使用量
                                        apstrRecBuf(1, aplngZairyouCnt) = 0
                                        ' 使用量(廃棄込み)
                                        apstrRecBuf(2, aplngZairyouCnt) = 0
                                    Else
                                        ' 使用量
                                        apstrRecBuf(1, aplngZairyouCnt) = CCur(apcurSuryo)
                                        ' 使用量(廃棄込み)
                                        apstrRecBuf(2, aplngZairyouCnt) = CCur(apcurSuryo) * CCur(apcurSiyouRuiseki)
                                    End If
                                    ' 調理倍率
                                    apstrRecBuf(3, aplngZairyouCnt) = apcurBairitsu
                                    ' 基本食材CD
                                    apstrRecBuf(4, aplngZairyouCnt) = ""
                                    ' 業者食材CD
                                    apstrRecBuf(5, aplngZairyouCnt) = ""
                                    ' 業者CD
                                    apstrRecBuf(6, aplngZairyouCnt) = 0
                                    ' 調理単位区分
                                    apstrRecBuf(7, aplngZairyouCnt) = 1
                                    ' 原材料件数カウンタをインクリメント
                                    aplngZairyouCnt = aplngZairyouCnt + 1
                                End If
                                Exit Function
                            End Select
                        End Select
                    End Select
                End Select
            End Select
        End Select
    End Select
    
    ' 調理倍率と廃棄率を一時保存
    Dim xcurTempBairitsu
    Dim xcurTempSiyouRuiseki
    xcurTempBairitsu = apcurBairitsu
    xcurTempSiyouRuiseki = apcurSiyouRuiseki
    
    ' 取得した材料情報でループしながら食材情報を保存
    For apIdx = 0 To UBound(apstrZairyoData, 2)
        If apstrZairyoData(0, apIdx) = "" Then
            ' 食材CD(企業食材CD)が空の場合は基本食材情報から取得
            xSql = "select top 1 isnull(M_基本食材選択.企業食材CD, '') as 企業食材CD "
            xSql = xSql & ", isnull(M_基本食材選択.調理倍率, 1) as 調理倍率 "
            xSql = xSql & ", isnull(VM_企業店舗食材.業者食材CD, '') as 業者食材CD "
            xSql = xSql & ", isnull(VM_企業店舗食材.仕入先CD, 0) as 仕入先CD "
            xSql = xSql & ", VM_企業店舗食材.廃棄率"
            xSql = xSql & " from M_基本食材選択 left join ( "
            xSql = xSql & " select * from VM_企業店舗食材 "
            xSql = xSql & " where 企業CD = " & aplngKigyoCd & " and 店舗CD = " & aplngTenpoCd
            xSql = xSql & " ) as VM_企業店舗食材 on "
            xSql = xSql & " M_基本食材選択.企業CD = VM_企業店舗食材.企業CD "
            xSql = xSql & " and M_基本食材選択.企業食材CD = VM_企業店舗食材.企業食材CD "
            xSql = xSql & " where M_基本食材選択.企業CD = " & aplngKigyoCd
            xSql = xSql & " and M_基本食材選択.基本食材CD = '" & apstrZairyoData(5, apIdx) & "' "
            xSql = xSql & " and VM_企業店舗食材.業者食材CD is not null "
            xSql = xSql & " order by M_基本食材選択.優先順位, M_基本食材選択.企業食材CD "
            Select Case cDaoSel2Mem(xSql, apstrTemp)
            Case SQL_NG
                Exit Function
            Case SQL_SUCCESS
                ' 取得した基本食材の情報を設定
                ' 企業食材CD
                apstrZairyoData(0, apIdx) = apstrTemp(0, 0)
                ' 調理倍率
                apstrZairyoData(3, apIdx) = apstrTemp(1, 0)
                ' 業者食材CD
                apstrZairyoData(6, apIdx) = apstrTemp(2, 0)
                ' 仕入先CD
                apstrZairyoData(7, apIdx) = apstrTemp(3, 0)
                ' 廃棄率
                apstrZairyoData(4, apIdx) = apstrTemp(4, 0)
            End Select

            ' 調理単位区分を基本食材を基準に設定
            apstrZairyoData(8, apIdx) = 0
        End If

        ' 調理倍率の累積
        apcurBairitsu = CCur(apcurBairitsu) * CCur(apstrZairyoData(3, apIdx))
        ' 廃棄率を含めた使用率の累積
        apcurSiyouRuiseki = CCur(apcurSiyouRuiseki) * (1 + CCur(apstrZairyoData(4, apIdx)) / 100)

        If apstrZairyoData(1, apIdx) = "0" Then
            ' 食材についての処理
            ReDim Preserve apstrRecBuf(7, aplngZairyouCnt)

            ' 原材料(企業食材)コード
            apstrRecBuf(0, aplngZairyouCnt) = apstrZairyoData(0, apIdx)
            If apcurBairitsu = 0 Then
                ' 使用量
                apstrRecBuf(1, aplngZairyouCnt) = 0
                ' 使用量(廃棄込み)
                apstrRecBuf(2, aplngZairyouCnt) = 0
            Else
                ' 使用量
                apstrRecBuf(1, aplngZairyouCnt) = CCur(apcurSuryo) * CCur(apstrZairyoData(2, apIdx))
                ' 使用量(廃棄込み)
                apstrRecBuf(2, aplngZairyouCnt) = CCur(apcurSuryo) * CCur(apstrZairyoData(2, apIdx)) * CCur(apcurSiyouRuiseki)
            End If
            ' 調理倍率
            apstrRecBuf(3, aplngZairyouCnt) = apcurBairitsu
            ' 基本食材コード
            apstrRecBuf(4, aplngZairyouCnt) = CStr(apstrZairyoData(5, apIdx))
            ' 業者食材コード
            apstrRecBuf(5, aplngZairyouCnt) = CStr(apstrZairyoData(6, apIdx))
            ' 業者コード
            apstrRecBuf(6, aplngZairyouCnt) = CStr(apstrZairyoData(7, apIdx))
            ' 調理単位区分
            apstrRecBuf(7, aplngZairyouCnt) = CStr(apstrZairyoData(8, apIdx))

            ' 原材料件数カウンタをインクリメント
            aplngZairyouCnt = aplngZairyouCnt + 1
        Else
            ' 半製品に対しての処理(企業CD,業態CD,店舗CD,ﾒﾆｭｰCD(半製品の食材CD),数量,半製品区分
            ' ,新旧区分,階層レベル,調理倍率,廃棄込使用率,食材カウンタ,データ受取バッファ
            If cfExpandRecipe(aplngKigyoCd, aplngGyotaiCd, aplngTenpoCd, apstrZairyoData(0, apIdx) _
                    , CCur(apcurSuryo) * CCur(apstrZairyoData(2, apIdx)), 1, aplngOldKbn, aplngLevel _
                    , apcurBairitsu, apcurSiyouRuiseki, aplngZairyouCnt, apstrRecBuf) = False Then
                ' 半製品の場合も展開に失敗しても無視して処理続行
            End If

            ' 1階層上へ戻る
            aplngLevel = aplngLevel - 1
        End If

        apcurBairitsu = xcurTempBairitsu
        apcurSiyouRuiseki = xcurTempSiyouRuiseki
        'apcurBairitsu = 1
        'apcurSiyouRuiseki = 1
    Next apIdx

    cfExpandRecipe = True
    Exit Function
End Function


Public Function cfGetTenpoRecipeInfo(ByVal aplngKigyoCd As Long, ByVal aplngTenpoCd As Long, ByVal apstrMenuCd As String _
                            , ByVal aplngMenuKbn As Long, ByVal aplngOldKbn As Long, ByRef apstrZairyoData() As String) As Long
'************************************************************************
'* 関数名     : Function  cfGetTenpoRecipeInfo()
'* 版数       : 001
'* 機能概要   : 引数情報から店舗レシピに該当メニューがあるか調べ、あればそのレシピ情報を取得する
'* 引数       : aplngKigyoCd            企業CD
'*            : aplngTenpoCd            店舗CD
'*            : apstrMenuCd             メニューCD
'*            : aplngMenuKbn            メニュー区分(0:メニュー 1:半製品)
'*            : aplngOldKbn             新旧区分(0:共通 1:旧ﾒﾆｭｰ 2:新ﾒﾆｭｰ)
'*            : apstrZairyoData         材料情報(食材CD,半製品区分,使用数量,調理倍率,廃棄率
'*            :                         ,基本食材CD,業者食材CD,仕入先CD,調理単位区分)
'* 戻り値     : SQL_SUCCESS: 成功　それ以外:失敗など
'* 備考       :
'* 更新履歴   : 2006/09/02 Rev6.8.9 新規作成 by 安倍
'*            : 2007/01/18 Rev7.1.18 処理の見直し by 安倍
'*            : Rev14.1.17 使用不可食材の場合に調理倍率・廃棄率が取得できないバグ修正 by 鈴木
'************************************************************************
    Dim xSql As String

    On Error GoTo ErrorHandler
    cfGetTenpoRecipeInfo = SQL_NG

    If CLng(aplngTenpoCd) <> 0 Then
        ' 店舗レシピから該当メニューの情報を検索
        xSql = "select isnull(M_店舗ﾚｼﾋﾟ.食材CD, '') as 食材CD "
        xSql = xSql & ", isnull(M_企業食材.半製品区分, 0) as 半製品区分 "
        xSql = xSql & ", isnull(M_店舗ﾚｼﾋﾟ.使用数量, 1) as 使用数量 "
        xSql = xSql & ", isnull(M_企業食材.調理倍率, 1) as 調理倍率 "
        xSql = xSql & ", isnull(M_企業食材.廃棄率, 1) as 廃棄率 "
        xSql = xSql & ", isnull(M_店舗ﾚｼﾋﾟ.基本食材CD, '') as 基本食材CD "
        xSql = xSql & ", isnull(VM_企業店舗食材.業者食材CD, '') as 業者食材CD "
        xSql = xSql & ", isnull(VM_企業店舗食材.仕入先CD, 0) as 仕入先CD "
        xSql = xSql & ", 1 as 調理単位区分 "
''        xSql = xSql & " from M_店舗ﾚｼﾋﾟ left join VM_企業店舗食材 on "
        xSql = xSql & " from ( "
        xSql = xSql & " select * from M_店舗ﾚｼﾋﾟ where 企業CD = " & aplngKigyoCd
        xSql = xSql & " and 店舗CD = " & aplngTenpoCd
        xSql = xSql & " and ﾒﾆｭｰCD = '" & apstrMenuCd & "'"
        xSql = xSql & " and ﾒﾆｭｰ区分 = " & aplngMenuKbn
        xSql = xSql & " and 新旧区分 = " & aplngOldKbn
        xSql = xSql & " ) as M_店舗ﾚｼﾋﾟ "
        xSql = xSql & " left join (select * from VM_企業店舗食材 "
        xSql = xSql & " where 企業CD = " & aplngKigyoCd & " and 店舗CD = " & aplngTenpoCd & ") as VM_企業店舗食材 on "
        xSql = xSql & " M_店舗ﾚｼﾋﾟ.食材CD = VM_企業店舗食材.企業食材CD "
        xSql = xSql & " and M_店舗ﾚｼﾋﾟ.企業CD = VM_企業店舗食材.企業CD "
        xSql = xSql & " and M_店舗ﾚｼﾋﾟ.店舗CD = VM_企業店舗食材.店舗CD "
        xSql = xSql & " LEFT JOIN M_企業食材"
        xSql = xSql & " ON M_店舗ﾚｼﾋﾟ.企業CD = M_企業食材.企業CD "
        xSql = xSql & " AND M_店舗ﾚｼﾋﾟ.食材CD = M_企業食材.企業食材CD "
        xSql = xSql & " where M_店舗ﾚｼﾋﾟ.企業CD = " & aplngKigyoCd
        xSql = xSql & " and M_店舗ﾚｼﾋﾟ.店舗CD = " & aplngTenpoCd
        xSql = xSql & " and M_店舗ﾚｼﾋﾟ.ﾒﾆｭｰCD = '" & apstrMenuCd & "'"
        xSql = xSql & " and M_店舗ﾚｼﾋﾟ.ﾒﾆｭｰ区分 = " & aplngMenuKbn
        xSql = xSql & " and M_店舗ﾚｼﾋﾟ.新旧区分 = " & aplngOldKbn

        cfGetTenpoRecipeInfo = cDaoSel2Mem(xSql, apstrZairyoData())
    Else
        cfGetTenpoRecipeInfo = SQL_DATA_NONE
    End If
    
    Exit Function
ErrorHandler:
End Function

Public Function cfGetGyotaiRecipeInfo(ByVal aplngKigyoCd As Long, ByVal aplngGyotaiCd As Long, ByVal apstrMenuCd As String _
                            , ByVal aplngMenuKbn As Long, ByVal aplngOldKbn As Long, ByVal aplngRecipeKbn As Long, ByRef apstrZairyoData() As String) As Long
'************************************************************************
'* 関数名     : Function  cfGetGyotaiRecipeInfo()
'* 版数       : 001
'* 機能概要   : 引数情報から業態レシピに該当メニューがあるか調べ、あればそのレシピ情報を取得する
'* 引数       : aplngKigyoCd            企業CD
'*            : aplngGyotaiCd           業態CD
'*            : apstrMenuCd             メニューCD
'*            : aplngMenuKbn            メニュー区分(0:メニュー 1:半製品)
'*            : aplngOldKbn             新旧区分(0:共通 1:旧ﾒﾆｭｰ 2:新ﾒﾆｭｰ)
'*            : aplngRecipeKbn          レシピ区分(0:業態専用ﾚｼﾋﾟ 1:業態/店舗共通ﾚｼﾋﾟ 3:企業専用ﾚｼﾋﾟ)
'*            : apstrZairyoData         材料情報(食材CD,半製品区分,使用数量,調理倍率,廃棄率
'*            :                         ,基本食材CD,業者食材CD,仕入先CD,調理単位区分)
'* 戻り値     : SQL_SUCCESS: 成功　それ以外:失敗など
'* 備考       :
'* 更新履歴   : 2006/09/02 Rev6.8.9 新規作成 by 安倍
'*            : 2007/01/18 Rev7.1.18 処理対象のﾋﾞｭｰを変更 by 安倍
'*            : 2008/01/08 Rev7.1.18 処理対象のﾋﾞｭｰをVM_企業業態食材→VM_ﾚｼﾋﾟ用_企業業態食材に変更
'*            :                    　 (半製品も取得するため)　　by 大庭
'*            : Rev14.1.17 使用不可食材の場合に調理倍率・廃棄率が取得できないバグ修正 by 鈴木
'************************************************************************
    Dim xSql As String

    On Error GoTo ErrorHandler
    
    cfGetGyotaiRecipeInfo = SQL_NG

    If CLng(aplngGyotaiCd) = 0 And CLng(aplngRecipeKbn) <> 3 Then
        ' 業態CDの指定がなく、かつ企業専用レシピでもないので処理しない
        cfGetGyotaiRecipeInfo = SQL_DATA_NONE
    Else
        ' 業態レシピから該当メニューの情報を検索
        xSql = "select isnull(M_ﾚｼﾋﾟ.食材CD, '') as 食材CD  "
        xSql = xSql & " , isnull(M_企業食材.半製品区分, 0) as 半製品区分 "
        xSql = xSql & " , isnull(M_ﾚｼﾋﾟ.使用数量, 0) as 使用数量 "
        xSql = xSql & " , isnull(M_企業食材.調理倍率, 1) as 調理倍率 "
        xSql = xSql & " , isnull(M_企業食材.廃棄率, 1) as 廃棄率 "
        xSql = xSql & " , isnull(M_ﾚｼﾋﾟ.基本食材CD, '') as 基本食材CD "
        xSql = xSql & " , isnull(VM_ﾚｼﾋﾟ用_企業業態食材.業者食材CD, '') as 業者食材CD "
        xSql = xSql & " , isnull(VM_ﾚｼﾋﾟ用_企業業態食材.仕入先CD, 0) as 仕入先CD "
        xSql = xSql & " , 1 as 調理単位区分 "
        xSql = xSql & " from ( "
        xSql = xSql & " select * from M_ﾚｼﾋﾟ where 企業CD = " & aplngKigyoCd
        xSql = xSql & " and 業態CD = " & aplngGyotaiCd
        xSql = xSql & " and ﾒﾆｭｰCD = '" & apstrMenuCd & "'"
        xSql = xSql & " and ﾒﾆｭｰ区分 = " & aplngMenuKbn
        xSql = xSql & " and 新旧区分 = " & aplngOldKbn
        xSql = xSql & " and ﾚｼﾋﾟ区分 = " & aplngRecipeKbn
        xSql = xSql & " ) as M_ﾚｼﾋﾟ left join ( "
        xSql = xSql & " select * from VM_ﾚｼﾋﾟ用_企業業態食材 where 企業CD = " & aplngKigyoCd
        If CLng(aplngRecipeKbn) <> 3 Then
            ' 企業専用ﾚｼﾋﾟでない場合
            xSql = xSql & " and 業態CD = " & aplngGyotaiCd
        End If
        xSql = xSql & " ) as VM_ﾚｼﾋﾟ用_企業業態食材 on "
        xSql = xSql & " M_ﾚｼﾋﾟ.企業CD = VM_ﾚｼﾋﾟ用_企業業態食材.企業CD "
        xSql = xSql & " and M_ﾚｼﾋﾟ.食材CD = VM_ﾚｼﾋﾟ用_企業業態食材.企業食材CD "
        If CLng(aplngRecipeKbn) <> 3 Then
            ' 企業専用ﾚｼﾋﾟでない場合
            xSql = xSql & " and M_ﾚｼﾋﾟ.業態CD = VM_ﾚｼﾋﾟ用_企業業態食材.業態CD "
        End If
        xSql = xSql & " LEFT JOIN M_企業食材"
        xSql = xSql & " ON M_ﾚｼﾋﾟ.企業CD = M_企業食材.企業CD "
        xSql = xSql & " AND M_ﾚｼﾋﾟ.食材CD = M_企業食材.企業食材CD "
        xSql = xSql & " where M_ﾚｼﾋﾟ.企業CD = " & aplngKigyoCd
        xSql = xSql & " and M_ﾚｼﾋﾟ.業態CD = " & aplngGyotaiCd
        xSql = xSql & " and M_ﾚｼﾋﾟ.ﾒﾆｭｰCD = '" & apstrMenuCd & "'"
        xSql = xSql & " and M_ﾚｼﾋﾟ.ﾒﾆｭｰ区分 = " & aplngMenuKbn
        xSql = xSql & " and M_ﾚｼﾋﾟ.新旧区分 = " & aplngOldKbn
        xSql = xSql & " and M_ﾚｼﾋﾟ.ﾚｼﾋﾟ区分 = " & aplngRecipeKbn
''    xSql = "select isnull(M_ﾚｼﾋﾟ.食材CD, '') as 食材CD  "
''    xSql = xSql & " , isnull(VM_企業食材一覧.半製品区分, 0) as 半製品区分 "
''    xSql = xSql & " , isnull(M_ﾚｼﾋﾟ.使用数量, 0) as 使用数量 "
''    xSql = xSql & " , isnull(VM_企業食材一覧.調理倍率, 1) as 調理倍率 "
''    xSql = xSql & " , isnull(VM_企業食材一覧.廃棄率, 1) as 廃棄率 "
''    xSql = xSql & " , isnull(M_ﾚｼﾋﾟ.基本食材CD, '') as 基本食材CD "
''    xSql = xSql & " , isnull(VM_企業食材一覧.業者食材CD, '') as 業者食材CD "
''    xSql = xSql & " , isnull(VM_企業食材一覧.業者CD, 0) as 仕入先CD "
''    xSql = xSql & " , 1 as 調理単位区分 "
''    xSql = xSql & " from M_ﾚｼﾋﾟ left join ( "
''    xSql = xSql & " select * from VM_企業食材一覧 where 企業CD = " & aplngKigyoCd
''    xSql = xSql & " ) as VM_企業食材一覧 on "
''    xSql = xSql & " M_ﾚｼﾋﾟ.企業CD = VM_企業食材一覧.企業CD "
''    xSql = xSql & " and M_ﾚｼﾋﾟ.食材CD = VM_企業食材一覧.企業食材CD "
''    xSql = xSql & " where M_ﾚｼﾋﾟ.企業CD = " & aplngKigyoCd
''    xSql = xSql & " and M_ﾚｼﾋﾟ.業態CD = " & aplngGyotaiCd
''    xSql = xSql & " and M_ﾚｼﾋﾟ.ﾒﾆｭｰCD = " & apstrMenuCd
''    xSql = xSql & " and M_ﾚｼﾋﾟ.ﾒﾆｭｰ区分 = " & aplngMenuKbn
''    xSql = xSql & " and M_ﾚｼﾋﾟ.新旧区分 = " & aplngOldKbn
''    xSql = xSql & " and M_ﾚｼﾋﾟ.ﾚｼﾋﾟ区分 = " & aplngRecipeKbn

        cfGetGyotaiRecipeInfo = cDaoSel2Mem(xSql, apstrZairyoData())
    End If
    Exit Function
ErrorHandler:
End Function


