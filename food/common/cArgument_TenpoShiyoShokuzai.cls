VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "cArgument_TenpoShiyoShokuzai"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'************************************************************************
'*  モジュール名    : 共通SQL関数(食材関連)
'*  機能概要        :
'*  備考            :
'*  更新履歴        : Rev YY.MM.DD 新規作成 by 田坂
'*  　　　　        : Rev 13.11.27 M_企業食材.更新日付追加 by 福岡
'*  　　　　        : Rev 14. 1.31 本部売価・店舗売価のN価対応 by 福岡
'************************************************************************
'************************************************************************
' 使い方(店舗使用食材)
'************************************************************************
'1.当ファイルをインクルード
'    <!--#INCLUDE FILE="../../common_t/vbs_sql_shokuzai.asp"-->
'2.オブジェクト格納用の変数を宣言
'    Dim xObjArgument
'3.オブジェクト生成
'    Set xObjArgument = New Argument_TenpoShiyoShokuzai
'4.取得したい項目にTrueを格納
'    xObjArgument.Select_KigyoItem = True
'    xObjArgument.Select_ShiiresakiItem = True
'    xObjArgument.Select_HaisoPatternCd = True
'    xObjArgument.Select_BaikaItem = True
'5.仕入先ログインの場合、抽出対象の企業を指定
'    xObjArgument.Condition_KigyoCd = 55555555
'6.生成したオブジェクトを引数として関数を呼び出す
'    xSql = xSql & cfGetSubQuery_TenpoShiyoShokuzai(xObjArgument)

'************************************************************************
' 使い方(企業業態食材)
'************************************************************************
'1.当ファイルをインクルード
'    <!--#INCLUDE FILE="../../common_t/vbs_sql_shokuzai.asp"-->
'2.オブジェクト格納用の変数を宣言
'    Dim xObjArgument
'3.オブジェクト生成
'    Set xObjArgument = New Argument_KigyoGyotaiShokuzai
'4.取得したい項目にTrueを格納
'    xObjArgument.Select_KigyoItem = True
'    xObjArgument.Select_ShiiresakiItem = True
'5.生成したオブジェクトを引数として関数を呼び出す
'    xSql = xSql & cfGetSubQuery_KigyoGyotaiShokuzai(xObjArgument)

'************************************************************************
'*  クラス名　: Argument_TenpoShiyoShokuzai
'*  機能概要　: cfGetSubQuery_TenpoShiyoShokuzaiの引数用
'*  備考　　　:
'*  更新履歴　: Rev YY.MM.DD 新規作成 by 田坂
'************************************************************************

  '************************************************************************
  ' 取得可能項目
  ' 変数をTrueにする事で配下の項目名が取得項目に加わる
    Private xSelect_KigyoItem As Boolean         '企業項目
    Private xSelect_ShiiresakiItem As Boolean    '仕入先項目
    Private xSelect_BaikaItem As Boolean         '売価項目
    Private xSelect_HaisoPatternCd As Boolean    '配送パターンCD
  '************************************************************************
  '************************************************************************
  ' 取得条件指定
  ' 変数に値を格納する事で不要なJOINを無くす
    Private xCondition_KigyoCd   '企業CD
  '************************************************************************

    ' コンストラクタ
    Private Sub Class_Initialize()
      ' 処理
        Call Clear
    End Sub

    ' デストラクタ
    Private Sub Class_Terminate()
      ' 処理
    End Sub

    
    Public Property Let letSelect_KigyoItem(pVal As Boolean)
        xSelect_KigyoItem = pVal
    End Property
    Public Property Let letSelect_ShiiresakiItem(pVal As Boolean)
        xSelect_ShiiresakiItem = pVal
    End Property
    Public Property Let letSelect_BaikaItem(pVal As Boolean)
        xSelect_BaikaItem = pVal
    End Property
    Public Property Let letSelect_HaisoPatternCd(pVal As Boolean)
        xSelect_HaisoPatternCd = pVal
    End Property
    
    Public Property Get getSelect_KigyoItem() As Boolean
        getSelect_KigyoItem = xSelect_KigyoItem
    End Property
    Public Property Get getSelect_ShiiresakiItem() As Boolean
        getSelect_ShiiresakiItem = xSelect_ShiiresakiItem
    End Property
    Public Property Get getSelect_BaikaItem() As Boolean
        getSelect_BaikaItem = xSelect_BaikaItem
    End Property
    Public Property Get getSelect_HaisoPatternCd() As Boolean
        getSelect_HaisoPatternCd = xSelect_HaisoPatternCd
    End Property
      
    Public Property Let letCondition_KigyoCd(pVal As Long)
        xCondition_KigyoCd = pVal
    End Property
    
    Public Property Get getCondition_KigyoCd() As Long
        getCondition_KigyoCd = xCondition_KigyoCd
    End Property

    '==================================================================
    '   必ず取得する項目(ここから)
    '==================================================================
        '企業CD
        '店舗CD
        '企業食材CD
        '開始日
        '終了日
    '==================================================================
    '   必ず取得する項目(ここまで)
    '==================================================================

    '==================================================================
    '企業項目
    '
    '   新仕入先開始日による新旧が無い項目(ここから)
    '   Select_KigyoItem = True とした場合、取得可
    '==================================================================
        '企業食材名称
        '企業食材ｶﾅ名称
        '半製品区分
        '大分類CD
        '中分類CD
        '調理単位CD
        '調理倍率
        '棚番CD
        '本部在庫単位
        '本部発注単位
        '本部入数
        '新振替単価開始日
        '振替単価適用区分
        '振替単価
        '新振替単価適用区分
        '新振替単価
        '半製品原価
        '本部配送ﾊﾟﾀｰﾝCD
        'ロス管理対象区分
        '新半製品開始日
        '新半製品原価
        '更新日付
   '==================================================================
    '   新仕入先開始日による新旧が無い項目(ここまで)
    '==================================================================

    '==================================================================
    '仕入先項目
    '
    '   新仕入先開始日による新旧が有る項目を取得したい場合は
    '       Select_ShiiresakiItem = True とし 開始日、終了日をJOIN条件とする
    '       例)
    '       xSql = xSql & "開始日 <= " & x指定日付
    '       xSql = xSql & "終了日 > "  & x指定日付
    '   新仕入先開始日による新旧が有る項目(ここから)
    '   Select_ShiiresakiItem = True とした場合、取得可
    '==================================================================
        '食材ID
        '食材ID枝番
        '仕入先CD
        '自動検品区分
        '取扱終了日_在庫
        '配送区分
        '配送部門CD
        '配送部門名称
        '業者食材CD
        '業者食材名称
        '業者食材ｶﾅ名称
        '規格
        '規格ｶﾅ名称
        '取扱開始日
        '取扱終了日
        '業者本部旧売価
        '業者本部新売価
        '業者店舗旧売価
        '業者店舗新売価
        '業者前回本部旧売価
        '業者前回本部新売価
        '業者前回店舗旧売価
        '業者前回店舗新売価
        '業者店舗旧単価適用区分
        '業者店舗新単価適用区分
        '新単価開始日
        '本部旧売価
        '本部新売価
        '店舗旧売価
        '店舗新売価
        '店舗旧単価適用区分
        '店舗新単価適用区分
        '前回本部旧売価
        '前回本部新売価
        '前回店舗旧売価
        '前回店舗新売価
        '発注入数
        '発注単位
        '元店舗旧売価
        '元店舗新売価
        '単価単位
        '消費税区分
        '発注区分
        '諸口区分
        '相場品区分
        '小数発注
        '店舗単価適用ﾌﾗｸﾞ
    '==================================================================
    '   新仕入先開始日による新旧が有る項目(ここまで)
    '==================================================================

    '==================================================================
    '配送パターンCD
    '
    '   配送パターンCDを取得したい場合は
    '       Select_HaisoPatternCd = True とし 開始日、終了日をJOIN条件とする
    '       例)
    '       xSql = xSql & "開始日 <= " & x指定日付
    '       xSql = xSql & "終了日 > "  & x指定日付
    '   Select_HaisoPatternCd = True とした場合、取得可
    '   追加配送パターンが存在する場合、追加配送パターン分 同一食材のレコードが抽出される
    '   仕入先、配送部門を考慮した値が入る
    '==================================================================
        '配送パターンCD
        '配送パターン名称

    '==================================================================
    '売価項目
    '
    '   売価の情報を取得したい場合は
    '       Select_BaikaItem = True とし 開始日、終了日をJOIN条件とする
    '       例)
    '       xSql = xSql & "開始日 <= " & x指定日付
    '       xSql = xSql & "終了日 > "  & x指定日付

    '   売価項目(ここから)
    '   Select_BaikaItem = True とした場合、取得可
    '==================================================================
        '本部売価
        '店舗売価
    '==================================================================
    '   売価項目(ここまで)
    '==================================================================

    'クリア
    Public Sub Clear()
        xSelect_KigyoItem = False         '企業項目
        xSelect_ShiiresakiItem = False    '仕入先項目
        xSelect_BaikaItem = False         '売価項目
        xSelect_HaisoPatternCd = False    '配送パターンCD
    End Sub

