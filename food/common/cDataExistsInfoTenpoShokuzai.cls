VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "cDataExistsInfoTenpoShokuzai"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'************************************************************************
'*  クラス名　: DataExistsInformationForTenpoShiyoShokuzai
'*  機能概要　: 各テーブルのレコード有無の保持用
'*  備考　　　: cfGetSubQuery_TenpoShiyoShokuzai内で使用
'*  更新履歴　: Rev YY.MM.DD 新規作成 by 田坂
'************************************************************************

    Private xShinShokuzai As Boolean                             '新食材
    Private xM_ShokuzaiChikuTanka As Boolean                     'M_食材地区単価
    Private xM_ShokuzaiTenpoTanka As Boolean                     'M_食材店舗単価
    Private xM_HaisoTenpoSettei As Boolean                       'M_配送店舗設定
    Private xM_TempobetsuShokuzaiShuryobiSettei As Boolean       'M_店舗別食材終了日設定
    Private xM_ShiyoShokuzaiSentaku_Gyotai As Boolean            'M_使用食材選択(業態)
    Private xM_ShiyoShokuzaiSentaku_Tenpo As Boolean             'M_使用食材選択(店舗)
    Private xM_TenpoShireTankaSettei As Boolean                  'M_店舗仕入単価設定
    Private xM_TenpoShireTankaHasuSettei As Boolean              'M_店舗仕入単価端数設定
    Private xM_GyoshaKigyoShokuzai_Tanka As Boolean              'M_業者企業食材_単価

    ' コンストラクタ
    Private Sub Class_Initialize()
      ' 処理
        Call Clear
    End Sub

    Public Property Let letShinShokuzai(pVal As Boolean)
        xShinShokuzai = pVal
    End Property

    Public Property Let letM_ShokuzaiChikuTanka(pVal As Boolean)
        xM_ShokuzaiChikuTanka = pVal
    End Property

    Public Property Let letM_ShokuzaiTenpoTanka(pVal As Boolean)
        xM_ShokuzaiTenpoTanka = pVal
    End Property

    Public Property Let letM_HaisoTenpoSettei(pVal As Boolean)
        xM_HaisoTenpoSettei = pVal
    End Property

    Public Property Let letM_TempobetsuShokuzaiShuryobiSettei(pVal As Boolean)
        xM_TempobetsuShokuzaiShuryobiSettei = pVal
    End Property

    Public Property Let letM_ShiyoShokuzaiSentaku_Gyotai(pVal As Boolean)
        xM_ShiyoShokuzaiSentaku_Gyotai = pVal
    End Property

    Public Property Let letM_ShiyoShokuzaiSentaku_Tenpo(pVal As Boolean)
        xM_ShiyoShokuzaiSentaku_Tenpo = pVal
    End Property

    Public Property Let letM_TenpoShireTankaSettei(pVal As Boolean)
        xM_TenpoShireTankaSettei = pVal
    End Property

    Public Property Let letM_TenpoShireTankaHasuSettei(pVal As Boolean)
        xM_TenpoShireTankaHasuSettei = pVal
    End Property

    Public Property Let letM_GyoshaKigyoShokuzai_Tanka(pVal As Boolean)
        xM_GyoshaKigyoShokuzai_Tanka = pVal
    End Property

    Public Property Get getShinShokuzai() As Boolean
        getShinShokuzai = xShinShokuzai
    End Property

    Public Property Get getM_ShokuzaiChikuTanka() As Boolean
        getM_ShokuzaiChikuTanka = xM_ShokuzaiChikuTanka
    End Property

    Public Property Get getM_ShokuzaiTenpoTanka() As Boolean
        getM_ShokuzaiTenpoTanka = xM_ShokuzaiTenpoTanka
    End Property

    Public Property Get getM_HaisoTenpoSettei() As Boolean
        getM_HaisoTenpoSettei = xM_HaisoTenpoSettei
    End Property

    Public Property Get getM_TempobetsuShokuzaiShuryobiSettei() As Boolean
        getM_TempobetsuShokuzaiShuryobiSettei = xM_TempobetsuShokuzaiShuryobiSettei
    End Property

    Public Property Get getM_ShiyoShokuzaiSentaku_Gyotai() As Boolean
        getM_ShiyoShokuzaiSentaku_Gyotai = xM_ShiyoShokuzaiSentaku_Gyotai
    End Property

    Public Property Get getM_ShiyoShokuzaiSentaku_Tenpo() As Boolean
        getM_ShiyoShokuzaiSentaku_Tenpo = xM_ShiyoShokuzaiSentaku_Tenpo
    End Property

    Public Property Get getM_TenpoShireTankaSettei() As Boolean
        getM_TenpoShireTankaSettei = xM_TenpoShireTankaSettei
    End Property

    Public Property Get getM_TenpoShireTankaHasuSettei() As Boolean
        getM_TenpoShireTankaHasuSettei = xM_TenpoShireTankaHasuSettei
    End Property

    Public Property Get getM_GyoshaKigyoShokuzai_Tanka() As Boolean
        getM_GyoshaKigyoShokuzai_Tanka = xM_GyoshaKigyoShokuzai_Tanka
    End Property

    'クリア
    Private Sub Clear()
        xShinShokuzai = False                        'M_食材地区単価一覧
        xM_ShokuzaiChikuTanka = False                'M_食材地区単価一覧
        xM_ShokuzaiTenpoTanka = False                'M_食材店舗単価一覧
        xM_HaisoTenpoSettei = False                  'M_配送店舗設定
        xM_TempobetsuShokuzaiShuryobiSettei = False  'M_店舗別食材終了日設定
        xM_ShiyoShokuzaiSentaku_Gyotai = False       'M_使用食材選択(業態)
        xM_ShiyoShokuzaiSentaku_Tenpo = False        'M_使用食材選択(店舗)
        xM_TenpoShireTankaSettei = False             'M_店舗仕入単価設定
        xM_TenpoShireTankaHasuSettei = False         'M_店舗仕入単価端数設定
        xM_GyoshaKigyoShokuzai_Tanka = False         'M_業者企業食材_単価
    End Sub

