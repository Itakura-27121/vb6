Attribute VB_Name = "cGrobal"
'ANV020ｸﾞﾛｰﾊﾞﾙ変数
Public anv020_aglngKigyoKBN As Integer      '企業区分
Public anv020_aglngKigyoCd As Long          '企業ｺｰﾄﾞ
Public anv020_aglngKigyoNM As String        '企業名称
Public anv020_agstrSimeYM   As String       '今回締年月


'ASV030ｸﾞﾛｰﾊﾞﾙ変数
Public asv020_agintFlg As Integer           '企業区分
Public asv020_aglngCode As Long             'ｺｰﾄﾞ
Public asv020_agstrName As String           '名称
Public asv020_agintRow As Integer           'ｽﾌﾟﾚｯﾄﾞの選択行

'ASV040ｸﾞﾛｰﾊﾞﾙ変数
Public asv040_aglngTaisyo As String         '対象日

'ASV050ｸﾞﾛｰﾊﾞﾙ変数
Public asv050_agintKbn As Integer           '企業区分
Public asv050_agvalId As Variant            '締ID
Public asv050_agstrMeisyo As String         '締名称
Public asv050_agstrSeikyuNo As String       '請求書番号
Public asv050_agstrKigyoCd As String        '企業ｺｰﾄﾞ
Public asv050_agstrKigyoNM As String        '企業名称
Public asv050_aglngKingaku As Long          '請求金額
Public asv050_agintHakkoFlg As Integer      '発行ﾌﾗｸﾞ
Public asv050_agstrSimebi As String         '締日

'ASV080ｸﾞﾛｰﾊﾞﾙ変数
Public asv080_cgbytTaishoKbn As Byte        '対象区分
Public asv080_cgstrNengetu_K As String      '年月度（企業）
Public asv080_cgstrNengetu_T As String      '年月度（取引先）
Public asv080_cgintGyo As Integer           'ｽﾌﾟﾚｯﾄﾞのｱｸﾃｨﾌﾞ行
'Public asv080_cgstrMeisai(11) As String     'ｽﾌﾟﾚｯﾄﾞの明細配列
Public asv080_cgstrMeisai(27) As String     'ｽﾌﾟﾚｯﾄﾞの明細配列：列追加 → 追加
Public asv080_cgcurZei As Currency          '消費税

'ASV110ｸﾞﾛｰﾊﾞﾙ変数 → 追加
Public asv110_cgbytTaishoKbn As Byte        '対象区分
Public asv110_cgstrNengetu_K As String      '年月度（企業）
Public asv110_cgstrNengetu_T As String      '年月度（取引先）

'GDP030ｸﾞﾛｰﾊﾞﾙ変数
Public GDP030_cgbytTaishoKbn As Byte        '対象区分
Public GDP030_cgstrNengetu_K As String      '年月度（企業）
Public GDP030_cgstrNengetu_T As String      '年月度（取引先）
Public GDP030_cgcurZei As Currency          '消費税

