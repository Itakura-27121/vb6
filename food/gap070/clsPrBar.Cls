VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsProgressBar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'   最も基本的な使い方
'
' Dim objPrBar1 As New clsProgressBar'ｵﾌﾞｼﾞｪｸﾄの生成と初期化
' Set objPrBar1.Target = Picture1 'ﾀｰｹﾞｯﾄのﾋﾞｸﾁｬｰﾎﾞｯｸｽをｾｯﾄ
' objPrBar1.Value = 75                        'ﾊﾞｰの値をｾｯﾄ
'     :
' Set objPrBar1 = Nothing     'ｵﾌﾞｼﾞｪｸﾄの破棄
'--------------------------------------------------------
'   ﾌﾟﾛﾊﾟﾃｨ(新規に追加したものや修正したものには*がついています)
'
'*BackColor ﾌﾟﾛｸﾞﾚｽﾊﾞｰの背景色を設定・取得      読書両用
'*BarColor  ﾌﾟﾛｸﾞﾚｽﾊﾞｰのﾊﾞｰの色を設定・取得     読書両用
'*Max       ﾌﾟﾛｸﾞﾚｽﾊﾞｰの値の最大値を設定・取得   読書両用
'*Style     ﾌﾟﾛｸﾞﾚｽﾊﾞｰのｽﾀｲﾙを設定・取得        読書両用
' Target    ﾌﾟﾛｸﾞﾚｽﾊﾞｰにするPictureBoxを設定    書込専用
'*Unit      ﾌﾟﾛｸﾞﾚｽﾊﾞｰのﾊﾞｰの値の単位を設定     読書両用
'*Value     ﾌﾟﾛｸﾞﾚｽﾊﾞｰのﾊﾞｰの値を設定・取得     読書両用
'*ValueShow ﾌﾟﾛｸﾞﾚｽﾊﾞｰに値を表示するか否か      読書両用
'
'--------------------------------------------------------
Option Explicit

'ﾌﾟﾛﾊﾟﾃｨ変数
Private picTarget As PictureBox 'ﾀｰｹﾞｯﾄｺﾝﾄﾛｰﾙ
Private lngValue As Long        '現在の値を格納
Private lngBarColor As Long     'ﾌﾟﾛｸﾞﾚｽﾊﾞｰの色
Private lngBackColor As Long    'ﾌﾟﾛｸﾞﾚｽﾊﾞｰの背景色
Private lngMaxValue As Long     '値の最大値
Private strUnit As String       '表示する数値の単位
Private bolValueShow As Boolean '数値の表示を設定
Private lngStyle As Long        '表示ｽﾀｲﾙを設定
'--------------------------------------------------------
'   関数名  : RefreshBar
'   用途    : ﾊﾞｰを再描画する
'   引数    : なし
'   戻り値  : なし
'   備考    : 内部でのみ利用可能です
'--------------------------------------------------------
Private Sub RefreshBar()

    'ﾊﾞｰを再描画する処理

    Value = lngValue

End Sub

'--------------------------------------------------------
'  ﾌﾟﾛﾊﾟﾃｨ名: Target(書き込み)
'   用途    : ﾌﾟﾛｸﾞﾚｽﾊﾞｰにするPictureBoxを設定
'   引数    : ﾌﾟﾛｸﾞﾚｽﾊﾞｰにするPictureBox
'   戻り値  : なし
'   備考    : なし
'--------------------------------------------------------
Public Property Set Target(picNewTarget As PictureBox)

    'ﾌﾟﾛｸﾞﾚｽﾊﾞｰとなるPictureBoxをｾｯﾄ

    Set picTarget = picNewTarget
    
    '初期化
    picTarget.Cls
    picTarget.AutoRedraw = True
    picTarget.ScaleWidth = lngMaxValue

    Value = 0
    
End Property

'--------------------------------------------------------
'  ﾌﾟﾛﾊﾟﾃｨ名: Value(読み込み)
'   用途    : ﾌﾟﾛｸﾞﾚｽﾊﾞｰのﾊﾞｰの値を取得
'   引数    : なし
'   戻り値  : ﾌﾟﾛｸﾞﾚｽﾊﾞｰのﾊﾞｰの値
'   備考    : なし
'--------------------------------------------------------
Public Property Get Value() As Long

    '読み取りﾌﾟﾛﾊﾟﾃｨ
    Value = lngValue
    
End Property

'--------------------------------------------------------
'  ﾌﾟﾛﾊﾟﾃｨ名: Value(書き込み)
'   用途    : ﾌﾟﾛｸﾞﾚｽﾊﾞｰのﾊﾞｰの値を設定
'   引数    : ﾌﾟﾛｸﾞﾚｽﾊﾞｰのﾊﾞｰの値
'   戻り値  : なし
'   備考    : 不正な値は調整されます
'--------------------------------------------------------
Public Property Let Value(lngNewValue As Long)
    
    Dim strNumber As String '一時的に文字列を保持する
    Dim lngTargetWidth As Long
    Dim lngTargetHeight As Long

    '値の調整
    If lngNewValue < 0 Then
        'ﾏｲﾅｽ値だった場合、0に
        lngNewValue = 0
    ElseIf lngNewValue > lngMaxValue Then
        'Maxﾌﾟﾛﾊﾟﾃｨの値よりも大きかった場合、Max値に
        lngNewValue = lngMaxValue
    End If

    '値の保持
    lngValue = lngNewValue
        
    With picTarget
    
        '頻繁に呼び出されるﾌﾟﾛﾊﾟﾃｨの値を変数に格納しておく
        lngTargetWidth = .ScaleWidth
        lngTargetHeight = .ScaleHeight
    
        'ﾀｰｹﾞｯﾄのPictureBoxの内容を消去
        .Cls
        'いったん白色で初期化する
        .DrawMode = 13  '塗りつぶしﾓｰﾄﾞ
        picTarget.Line (0, 0)-(lngTargetWidth, lngTargetHeight), &HFFFFFF, BF
        .DrawMode = 10  '反転ﾓｰﾄﾞ
        
        'ﾌﾟﾛｸﾞﾚｽﾊﾞｰの文字色設定
        '基本的にﾊﾞｰ色と同一色を使用します(表示する値によっては色を反転させる必要があるためです)
        .ForeColor = lngBarColor

        '数値を表示する場合
        If bolValueShow Then
            strNumber = lngValue & strUnit
        Else
            strNumber = strUnit
        End If
        
        '値の表示位置をPictureBox中央に設定
        .CurrentX = lngMaxValue / 2 - .TextWidth(strNumber) / 2
        .CurrentY = (lngTargetHeight - .TextHeight(strNumber)) / 2
        'Valueﾌﾟﾛﾊﾟﾃｨの値をﾀｰｹﾞｯﾄのPictureBoxに表示する
        picTarget.Print strNumber

        'ｺﾞﾐ表示対策(このｺｰﾄﾞをｺﾒﾝﾄｱｳﾄして、動作をみれば必要性が見えてきます)
        If lngValue = 0 Then lngTargetHeight = 0
        
        'ﾊﾞｰのｽﾀｲﾙによって、描画ﾀｲﾌﾟ範囲を変更
        Select Case Style
        Case 0
            '横型ﾊﾞｰの場合
            'ﾀｰｹﾞｯﾄのPictureBoxに四角形を描く
            picTarget.Line (0, 0)-(lngValue, lngTargetHeight), lngBarColor, BF
            '背景色を描く
            picTarget.Line (lngValue, 0)-(lngTargetWidth, .ScaleHeight), lngBackColor, BF
        Case 1
            '縦型ﾊﾞｰの場合
            'ﾀｰｹﾞｯﾄのPictureBoxに四角形を描く
            picTarget.Line (0, lngTargetHeight)-(lngTargetWidth, lngTargetHeight - lngValue), lngBarColor, BF
            '背景色を描く
            picTarget.Line (0, 0)-(lngTargetWidth, lngValue), lngBackColor, BF
        End Select
        
        'ﾀｰｹﾞｯﾄのPictureBoxの表示を更新
        .Refresh
    
    End With
    
End Property

'--------------------------------------------------------
'  ﾌﾟﾛﾊﾟﾃｨ名: BarColor(読み込み)
'   用途    : ﾌﾟﾛｸﾞﾚｽﾊﾞｰのﾊﾞｰの色を取得
'   引数    : なし
'   戻り値  : ﾌﾟﾛｸﾞﾚｽﾊﾞｰのﾊﾞｰの色
'   備考    : ﾀｰｹﾞｯﾄのPictureBoxのFillColorﾌﾟﾛﾊﾟﾃｨとの関連
'             はありません
'--------------------------------------------------------
Public Property Get BarColor() As Long
    
    BarColor = lngBarColor

End Property

'--------------------------------------------------------
'  ﾌﾟﾛﾊﾟﾃｨ名: BarColor(書き込み)
'   用途    : ﾌﾟﾛｸﾞﾚｽﾊﾞｰのﾊﾞｰの色を設定
'   引数    : ﾌﾟﾛｸﾞﾚｽﾊﾞｰのﾊﾞｰの色
'   戻り値  : なし
'   備考    : ﾀｰｹﾞｯﾄのPictureBoxのFillColorﾌﾟﾛﾊﾟﾃｨとの関連
'             はありません
'--------------------------------------------------------
Public Property Let BarColor(lngNewBarColor As Long)

    lngBarColor = lngNewBarColor

    'ﾊﾞｰを再描画する
    RefreshBar

End Property


'--------------------------------------------------------
'  ﾌﾟﾛﾊﾟﾃｨ名: Max(読み込み)
'   用途    : ﾌﾟﾛｸﾞﾚｽﾊﾞｰの値の最大値を取得
'   引数    : なし
'   戻り値  : ﾌﾟﾛｸﾞﾚｽﾊﾞｰの値の最大値
'   備考    : 初期値は100です
'--------------------------------------------------------
Public Property Get Max() As Long

    '読み取りﾌﾟﾛﾊﾟﾃｨ
    Max = lngMaxValue

End Property

'--------------------------------------------------------
'  ﾌﾟﾛﾊﾟﾃｨ名: Max(書き込み)
'   用途    : ﾌﾟﾛｸﾞﾚｽﾊﾞｰの値の最大値を設定
'   引数    : ﾌﾟﾛｸﾞﾚｽﾊﾞｰの値の最大値
'   戻り値  : なし
'   備考    : 初期値は100です
'--------------------------------------------------------
Public Property Let Max(lngNewMax As Long)
    
    '書き込みﾌﾟﾛﾊﾟﾃｨ
    
    '値の保持
    lngMaxValue = lngNewMax
    
    'ﾀｰｹﾞｯﾄのﾌﾟﾛﾊﾟﾃｨをｾｯﾄ
    picTarget.ScaleWidth = lngMaxValue
    picTarget.ScaleHeight = lngMaxValue

    'ﾊﾞｰを再描画する
    RefreshBar

End Property



Private Sub Class_Initialize()
    
    'ｵﾌﾞｼﾞｪｸﾄの初期化処理
    
    '各変数の初期値をｾｯﾄ
    lngValue = 0
    'ﾌﾟﾛｸﾞﾚｽﾊﾞｰの色を指定
    lngBarColor = &H800000
    'ﾌﾟﾛｸﾞﾚｽﾊﾞｰの背景色を指定(ここでは白)
    lngBackColor = &HFFFFFF
    'ﾌﾟﾛｸﾞﾚｽﾊﾞｰの値の最大値
    lngMaxValue = 100
    'ﾌﾟﾛｸﾞﾚｽﾊﾞｰの数値の単位
    strUnit = "%"
    '数値を表示するようにする
    bolValueShow = True
    
End Sub



'--------------------------------------------------------
'  ﾌﾟﾛﾊﾟﾃｨ名: Unit(読み込み)
'   用途    : ﾌﾟﾛｸﾞﾚｽﾊﾞｰのﾊﾞｰの値の単位を取得
'   引数    : なし
'   戻り値  : ﾌﾟﾛｸﾞﾚｽﾊﾞｰのﾊﾞｰの値の単位
'   備考    : 初期値は"%"です
'--------------------------------------------------------
Public Property Get Unit() As String
    
    Unit = strUnit
    
End Property

'--------------------------------------------------------
'  ﾌﾟﾛﾊﾟﾃｨ名: Unit(書き込み)
'   用途    : ﾌﾟﾛｸﾞﾚｽﾊﾞｰのﾊﾞｰの値の単位を設定
'   引数    : ﾌﾟﾛｸﾞﾚｽﾊﾞｰのﾊﾞｰの値の単位
'   戻り値  : なし
'   備考    : 初期値は"%"です
'--------------------------------------------------------
Public Property Let Unit(strNewUnit As String)

    strUnit = strNewUnit

    'ﾊﾞｰを再描画する
    RefreshBar

End Property

'--------------------------------------------------------
'  ﾌﾟﾛﾊﾟﾃｨ名: ValueShow(読み込み)
'   用途    : ﾌﾟﾛｸﾞﾚｽﾊﾞｰに値を表示するか否かを取得
'   引数    : なし
'   戻り値  : ﾌﾟﾛｸﾞﾚｽﾊﾞｰに値を表示するか否か
'             True  表示する(初期値)
'             False 表示しない
'   備考    : なし
'--------------------------------------------------------
Public Property Get ValueShow() As Boolean

    ValueShow = bolValueShow

End Property

'--------------------------------------------------------
'  ﾌﾟﾛﾊﾟﾃｨ名: ValueShow(書き込み)
'   用途    : ﾌﾟﾛｸﾞﾚｽﾊﾞｰに値を表示するか否かを設定
'   引数    : ﾌﾟﾛｸﾞﾚｽﾊﾞｰに値を表示するか否か
'             True  表示する(初期値)
'             False 表示しない
'   戻り値  : なし
'   備考    : なし
'--------------------------------------------------------
Public Property Let ValueShow(bolNewValue As Boolean)

    bolValueShow = bolNewValue

    'ﾊﾞｰを再描画する
    RefreshBar

End Property

'--------------------------------------------------------
'  ﾌﾟﾛﾊﾟﾃｨ名: BackColor(読み込み)
'   用途    : ﾌﾟﾛｸﾞﾚｽﾊﾞｰの背景色を取得
'   引数    : なし
'   戻り値  : ﾌﾟﾛｸﾞﾚｽﾊﾞｰの背景色
'   備考    : ﾀｰｹﾞｯﾄのPictureBoxのBackColorﾌﾟﾛﾊﾟﾃｨを
'             直接操作しても、変更は反映されません
'             通常は白色(初期値)を使用される事をお勧めします
'--------------------------------------------------------
Public Property Get BackColor() As Long

    BackColor = lngBackColor

End Property

'--------------------------------------------------------
'  ﾌﾟﾛﾊﾟﾃｨ名: BackColor(書き込み)
'   用途    : ﾌﾟﾛｸﾞﾚｽﾊﾞｰの背景色を設定
'   引数    : ﾌﾟﾛｸﾞﾚｽﾊﾞｰの背景色
'   戻り値  : なし
'   備考    : ﾀｰｹﾞｯﾄのPictureBoxのBackColorﾌﾟﾛﾊﾟﾃｨを
'             直接操作しても、変更は反映されません
'             通常は白色(初期値)を使用される事をお勧めします
'--------------------------------------------------------
Public Property Let BackColor(lngNewBackColor As Long)
    
    lngBackColor = lngNewBackColor
    
    'ﾊﾞｰを再描画する
    RefreshBar
    
End Property

'--------------------------------------------------------
'  ﾌﾟﾛﾊﾟﾃｨ名: Style(読み込み)
'   用途    : ﾌﾟﾛｸﾞﾚｽﾊﾞｰのｽﾀｲﾙを取得
'   引数    : なし
'   戻り値  : ﾌﾟﾛｸﾞﾚｽﾊﾞｰのｽﾀｲﾙ
'             0 横型ﾊﾞｰ
'             1 縦型ﾊﾞｰ
'   備考    : ﾃﾞﾌｫﾙﾄは横型です
'--------------------------------------------------------
Public Property Get Style() As Long

    Style = lngStyle

End Property

'--------------------------------------------------------
'  ﾌﾟﾛﾊﾟﾃｨ名: Style(書き込み)
'   用途    : ﾌﾟﾛｸﾞﾚｽﾊﾞｰのｽﾀｲﾙを設定
'   引数    : ﾌﾟﾛｸﾞﾚｽﾊﾞｰのｽﾀｲﾙ
'             0 横型ﾊﾞｰ
'             1 縦型ﾊﾞｰ
'   戻り値  : なし
'   備考    : ﾃﾞﾌｫﾙﾄは横型です
'--------------------------------------------------------
Public Property Let Style(lngNewStyle As Long)

    lngStyle = lngNewStyle
    
    '最大値を再設定
    Max = lngMaxValue

    'ﾊﾞｰを再描画する
    RefreshBar

End Property
