Attribute VB_Name = "cConst"
'************************************************************************
'   プログラム名 ：変数・定数定義
'************************************************************************

'データベース関連
Public adoConn As New ADODB.Connection
Public adoCmd As New ADODB.Command
Public adoRS As New ADODB.Recordset
Public dbJetPath As String

'データベース接続用変数
Public dbTrans As Boolean
Public dbTransSw As Boolean

'ｴﾗｰｺｰﾄﾞ
Public aglngError As Long

'データベース共通変数
Public dbSQL As String
Public dbRecCnt As Long  '更新、取得件数格納
    
'データベースエラー情報
Public dbErrNumber As Long
Public dbErrDescription As Variant
Public dbErr As Long
Public dbErrMsg As Variant

'***    関数戻り値  ***
Public Const SQL_SUCCESS = 0
Public Const SQL_CANCEL = -300
Public Const SQL_FAILD = -1
Public Const SQL_NG = -99
Public Const SQL_DATA_NONE = -100
Public Const SQL_LOCK = -200

'カラー
Public Const BACK_WHI = &HFFFFFF             '白
Public Const BACK_BLU = &H800000             '青
Public Const BACK_BLA = &H0&                 '黒
Public Const BACK_GLY = &H808080             '灰
Public Const BACK_GLY_NO_ACTIVE = &HC0C0C0   '灰
Public Const BACK_BLUE = &HFFFF80
Public Const BACK_SKY = &HFFFFC0             '水色
Public Const BACK_RIGHT_GLY = &HE0E0E0       '薄い灰色

'更新モード
Public Const MODE_INIT = 0              '初期状態
Public Const MODE_ADD = 1               '登録
Public Const MODE_COPYADD = 2           '複写登録
Public Const MODE_UPD = 3               '更新
Public Const MODE_DEL = 4               '削除

'画面フェイズ
Public Const PHASE_INIT = 0             '初期状態
Public Const PHASE_SELECT = 1           '一覧選択状態
Public Const PHASE_UPDATE = 2           '更新状態

'===================================================================
'一般変数
'===================================================================
Public gMSG As String              'メッセージボックスのメッセージ
Public gRET As Integer             'Ｙ／Ｎパターンメッセージボックスの結果ステータス

'アプリケーション情報
Public gAppDir          As String           'ホームディレクトリ
Public gCompName        As String           '自コンピュータ名
Public gExecName        As String           'EXEC名
Public gTempDir         As String           'Tempﾌｧｲﾙ出力ﾃﾞｨﾚｸﾄﾘ

'課金区分
Public Const KAKINKBN_UNI = 0   '一律
Public Const KAKINKBN_FIX = 1   '固定
Public Const KAKINKBN_RATE = 2  '料率
Public Const KAKINKBN_LINE = 3  '行数
Public Const KAKINKBN_FAX = 4   'FAX
Public Const KAKINKBN_GOODS = 5 '商品
Public Const KAKINKBN_ALL = 9   '複合
Public Const KAKINKBN_0 = "一律"
Public Const KAKINKBN_1 = "固定"
Public Const KAKINKBN_2 = "料率"
Public Const KAKINKBN_3 = "行数"
Public Const KAKINKBN_4 = "FAX"
Public Const KAKINKBN_5 = "商品"
Public Const KAKINKBN_9 = "複合"

'履歴明細行番号：調整項目追加 → 追加
'Public Const conkihonRyokin    As Integer = 9992   '基本料金
'Public Const conNebiki         As Integer = 9993   '値引き
'Public Const conKanyukin       As Integer = 9994   '加入金額
'Public Const conCyosei1        As Integer = 9995   '調整項目名1
'Public Const conCyosei2        As Integer = 9996   '調整項目名2
'Public Const conMaster         As Integer = 9997   'マスタ登録料
'Public Const conSousa          As Integer = 9998   '操作指導料
'Public Const conSyohizei       As Integer = 9999   '消費税
Public Const conkihonRyokin     As Integer = 9984   '基本料金
Public Const conNebiki          As Integer = 9985   '値引き
Public Const conKanyukin        As Integer = 9986   '加入金額
Public Const conCyosei1         As Integer = 9987   '調整項目名1
Public Const conCyosei2         As Integer = 9988   '調整項目名2
Public Const conCyosei3         As Integer = 9989   '調整項目名3
Public Const conCyosei4         As Integer = 9990   '調整項目名4
Public Const conCyosei5         As Integer = 9991   '調整項目名5
Public Const conCyosei6         As Integer = 9992   '調整項目名6
Public Const conCyosei7         As Integer = 9993   '調整項目名7
Public Const conCyosei8         As Integer = 9994   '調整項目名8
Public Const conCyosei9         As Integer = 9995   '調整項目名9
Public Const conCyosei10        As Integer = 9996   '調整項目名10
Public Const conMaster          As Integer = 9997   'マスタ登録料
Public Const conSousa           As Integer = 9998   '操作指導料
Public Const conSyohizei        As Integer = 9999   '消費税

Public Const CON_NEBIKI_SAFETY  As Integer = 9971   '食の安心情報値引き
Public Const CON_KAKINKEI       As Integer = 9972   '今回課金額計
Public Const CON_NULL           As Integer = 9973   '空行

Public Const conSystem1         As Integer = 9974   'システム明細項目1
Public Const conSystem2         As Integer = 9975   'システム明細項目2
Public Const conSystem3         As Integer = 9976   'システム明細項目3
Public Const conSystem4         As Integer = 9977   'システム明細項目4
Public Const conSystem5         As Integer = 9978   'システム明細項目5
Public Const conSystem6         As Integer = 9979   'システム明細項目6
Public Const conSystem7         As Integer = 9980   'システム明細項目7
Public Const conSystem8         As Integer = 9981   'システム明細項目8
Public Const conSystem9         As Integer = 9982   'システム明細項目9
Public Const conSystem10        As Integer = 9983   'システム明細項目10

'企業区分
Public Const KBN_KIGYO = 3
Public Const KBN_TORIHIKISAKI = 2
Public Const KBN_MAKER = 6

'ログカテゴリ情報
Public Const G_LOG_START = "start program"  'プログラムスタート時
Public Const G_LOG_END = "end program"      'プログラム終了時
Public Const G_LOG_ABORT = "abort program"  'プログラム異常終了時（プログラムフック可能）
Public Const G_LOG_SQLEXEC = "SQL execute"  'SQL実行時
Public Const G_LOG_SQLERROR = "SQL ExecError"  'SQL実行時 エラー
Public Const G_LOG_APPEXEC = "app execute"  'アプリケーション固有処理(帳票出力、バッチなど)

'単価数
Public Const TANKA_MAX = 4  '追加　2002/01/31 by yamamura

'LOG出力ﾊﾟｽ
Public gLogPutPath As String
Public Const LOGFILE_MAXSIZE As Long = 1048576   ' 1024KB

Public agstrLogData() As String     'L_ﾒｰﾙＦ用
Public agstrError() As String       'ｴﾗｰ配列

'ACTIONLOG出力ﾊﾟｽ
Public gActionLogPutPath As String
