Attribute VB_Name = "ErrMsg"
'************************************************************************
'   エラーメッセージ一覧
'************************************************************************
Option Explicit
Option Base 0

Public Const OpenErr = "でOPENエラーが発生しました"
Public Const FmtErr1 = "データ更新処理で以下のエラーが発生しました"
Public Const FmtErr2 = "件目でフォーマットエラーが発生しました"
Public Const FmtErr3 = "データ更新処理は、上記エラーの為失敗しました"

'業者向け正常時・エラー時メール一覧(ヘッダー部)
Public Const HFieldErr1 = "データ更新処理で以下のエラーが発生しました"
Public Const HFieldErr2 = "数値エラー"
Public Const HFieldErr3 = "対象範囲エラー"
Public Const HFieldErr4 = "日付エラー"
Public Const HFieldErr5 = "仕入先営業所マスタに存在しません"
Public Const HFieldErr6 = "対象の仕入先ではありません"
Public Const HFieldErr7 = "企業マスタに存在しません"
Public Const HFieldErr8 = "企業・店舗の組み合わせが正しくない可能性があります"
Public Const HFieldErr9 = "企業・店舗・部門の組み合わせが正しくない可能性があります"
Public Const HFieldErr10 = "対象企業でない可能性があります"
Public Const HFieldErr11 = "対象店舗ではない可能性があります"
Public Const HFieldErr12 = "変更はできません"
Public Const HFieldErr13 = "伝票更新対象外のため更新しません"
Public Const HFieldErr14 = "合計金額がオーバーフローしました"
Public Const HFieldErr15 = "科目コードはマスタに存在しません"


'業者向け正常時・エラー時メール一覧(明細部)
Public Const MFieldErr1 = "数値エラー"
Public Const MFieldErr2 = "対象範囲エラー"
Public Const MFieldErr3 = "単位マスタに存在しません"
Public Const MFieldErr4 = "企業・店舗・食材コードの組み合わせが正しくない可能性があります"
Public Const MFieldErr5 = "伝票番号がヘッダーと異なります"
Public Const MFieldErr6 = "行番号が昇順になっていません"
Public Const MFieldErr7 = "業者企業食材マスタに存在しません"
Public Const MFieldErr8 = "発注単位が存在しません"
Public Const MFieldErr9 = "入出荷予定伝票に存在しません"
Public Const MFieldErr10 = "明細金額計算が誤っています"
Public Const MFieldErr11 = "明細行数が誤っています"
Public Const MFieldErr12 = "明細金額がオーバーフローしました"
Public Const MFieldErr13 = "企業・店舗・仕入先の組み合わせが正しくない可能性があります"
Public Const MFieldErr14 = "企業食材コードが存在しません"

