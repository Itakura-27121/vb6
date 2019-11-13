Attribute VB_Name = "const"
'************************************************************************
'   プログラム名 ：変数・定数定義
'************************************************************************

'データベース関連
Public adoConn As New ADODB.Connection
Public adoCmd As New ADODB.Command
Public adoRS As New ADODB.Recordset

'ｴﾗｰｺｰﾄﾞ
Public agintError As Long

'データベース変数
Public dbType As String
Public dbUserName As String
Public dbPassword As String
Public dbdsName As String
Public dbJetPath As String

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

Public agstrLogData() As String     'L_ﾒｰﾙＦ用
Public agstrError() As String       'ｴﾗｰ配列

'データベース接続用変数
'Public dbWS As Workspace
'Public dbDB As DataBase
'Public dbTrans As Boolean
'Public dbConnect As Connection
'Public dbTransSw As Boolean

'ログ出力用データベース変数
Public dbLogType As String
Public dbLogJetPath As String

'ログ出力用データベース接続用変数
'Public dbLogWS As Workspace
'Public dbLogDB As DataBase
'Public dbLogTrans As Boolean
'Public dbLogConnect As Connection
'Public dbLogTransSw As Boolean

'色情報
Public Const G_COLOR_RED = &HFF&
Public Const G_COLOR_BLUE = &HFF0000
Public Const G_COLOR_GREEN = &H8000&
Public Const G_COLOR_PURPLE = &HC000C0

'アプリケーション情報
Public gAppDir          As String           'ホームディレクトリ
Public gCompName        As String           '自コンピュータ名
Public gExecName        As String           'EXEC名
Public gTempDir         As String           'Tempﾌｧｲﾙ出力ﾃﾞｨﾚｸﾄﾘ
Public gStartTime       As String           'ﾌﾟﾛｸﾞﾗﾑ起動時の日時’YYYYMMDDHHMMSS"で格納
Public gDataDel         As Integer          'データ削除端末の設定
Public gTouchPanel As String                'タッチパネル

'ログカテゴリ情報
Public Const G_LOG_START = "start program"  'プログラムスタート時
Public Const G_LOG_END = "end program"      'プログラム終了時
Public Const G_LOG_ABORT = "abort program"  'プログラム異常終了時（プログラムフック可能）
Public Const G_LOG_SQLEXEC = "SQL execute"  'SQL実行時
Public Const G_LOG_SQLERROR = "SQL ExecError"  'SQL実行時 エラー
Public Const G_LOG_APPEXEC = "app execute"  'アプリケーション固有処理(帳票出力、バッチなど)

'===================================================================
'一般変数
'===================================================================
Public gProcID As String * 8       'プログラムＩＤ
Public gMSG As String              'メッセージボックスのメッセージ
Public gRET As Integer             'Ｙ／Ｎパターンメッセージボックスの結果ステータス
'===================================================================
'一般ワーク用変数
'===================================================================
Public gCnt As Integer            'Do Loop 処理で利用
Public gIdx As Long               'for Loop 処理で利用


'ログ出力時、時系列で並び替えを行うための変数
Public gCntInSecond_LogFlash   As Long     'カウント
Public gPreTime_LogFlash       As Date     '前回のログ出力時間
'**************************************************************
'   プログラム名 ：共通定数定義
'   説明    　　： システム共通で使用する変数および定数
'**************************************************************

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

'cComForm情報
Public gWinSellSwitch As Boolean

'カラー
Public Const BACK_WHI = &HFFFFFF             '白
Public Const BACK_BLU = &H800000             '青
Public Const BACK_BLA = &H0&                 '黒
Public Const BACK_GLY = &H808080             '灰
Public Const BACK_GLY_NO_ACTIVE = &HC0C0C0   '灰
Public Const BACK_BLUE = &HFFFF80

Public Const TIME_OUT = 300  'ストアドタイムアウト

Public Const TANKA_MAX = 4  '単価数

'LOG出力ﾊﾟｽ
Public gLogPutPath As String
Public Const LOGFILE_MAXSIZE As Long = 1048576   ' 1024KB
'ACTIONLOG出力ﾊﾟｽ
Public gActionLogPutPath As String

'履歴保持件数
Public Const FDB_RIREKI_CNT = 5
