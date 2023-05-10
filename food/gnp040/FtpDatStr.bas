Attribute VB_Name = "FtpDatStr"
'************************************************************************
'   ＦＴＰ.ＤＡＴファイルの変数セット
'************************************************************************
Option Explicit
Option Base 0
    
'ヘッダー部
Public apRcdKbn As Variant              'レコード区分
Public apDataKbn As Variant             'データ種別
Public apDenpyoNo As Variant            '伝票番号
Public apKigyoCd As Variant             '企業CD
Public apTenpoCd As Variant             '店舗CD
Public apBumonCd As Variant             '部門CD
Public apDenpyoKbn As Variant           '伝票区分
Public apShiharaiKbn As Variant         '支払区分
Public apHattyubi As String             '発注日
Public apShiirebi As String             '仕入日
Public apSShiirebi As String            '精算仕入日
Public apSKigyoCd As Variant            '仕入先企業CD
Public apSKigyoEigyoCd As Variant       '仕入先企業営業所CD
Public apShiireKbn As Variant           '仕入区分
Public apKamoku As Variant              '科目CD
Public apHattyuNo As Variant            '発注NO
Public apBiko As Variant                '備考

'明細部
Public apMRcdKbn As Variant             'レコード区分
Public apMDataKbn As Variant            'データ種別
Public apMDenpyoNo As Variant           '伝票番号
Public apMGyoNo As Variant              '行番号
Public apMKigyoSyohinCd As String       '企業商品コード
Public apMShiireSyohinCd As String      '仕入先商品コード
Public apMTaniSu As Variant             '発注単位数
Public apMLotSu As Variant              '発注ロット数
Public apMHattyuTani As Variant         '発注単位
Public apMFugo As Variant               '数量符号
Public apMSuryo As Variant              '数量
Public apMGentanka As Variant           '原単価
Public apMGenkaFugo As Variant          '原価金額符号
Public apMGenkaKin As Variant           '原価金額
Public apMBiko As String                '備考
