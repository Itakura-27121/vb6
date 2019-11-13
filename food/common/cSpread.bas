Attribute VB_Name = "cSpread"
Option Explicit
'*******************************************************************
'*　　　　　　　　　　　　　スプレッド共通　　　　　　　　　　　　　　　*
'*******************************************************************
'===================================================================
'スプレッド用ワーク定数
'===================================================================
Public Const GSPD_CURRENT = 0
Public Const GSPD_FIRST = 1
Public Const GSPD_LAST = 2

'===================================================================
'スプレッドカラー定数
'===================================================================
Private Const G_SPDCOL_FO_ADD = &H80C0FF
Private Const G_SPDCOL_FO_UPD = &HFFFF00
Private Const G_SPDCOL_FO_DEL = &HFF80FF
Private Const G_SPDCOL_FO_NORMAL = &HFFFFFF
Private Const G_SPDCOL_FI_ADD = &HC0E0FF
Private Const G_SPDCOL_FI_UPD = &HFFFF80
Private Const G_SPDCOL_FI_DEL = &HFFC0FF
Private Const G_SPDCOL_FI_NORMAL = &H80FFFF
'===================================================================
'スプレッド用ワーク変数
'===================================================================
Public gCmdColumn As Long          'コマンド格納列を指定
Public gRow As Long                '行ワーク
Public gCol As Long                '列ワーク
Public gSpdInitRows As Long         'スプレッドの初期行数格納

'===================================================================
'スプレッドＯＣＸ標準提供分
'===================================================================
'ｽﾌﾟﾚｯﾄﾞｼｰﾄの操作機能 (Action ﾌﾟﾛﾊﾟﾃｨ)
Public Const SS_ACTION_ACTIVE_CELL = 0
Public Const SS_ACTION_GOTO_CELL = 1
Public Const SS_ACTION_SELECT_BLOCK = 2
Public Const SS_ACTION_CLEAR = 3
Public Const SS_ACTION_DELETE_COL = 4
Public Const SS_ACTION_DELETE_ROW = 5
Public Const SS_ACTION_INSERT_COL = 6
Public Const SS_ACTION_INSERT_ROW = 7
Public Const SS_ACTION_RECALC = 11
Public Const SS_ACTION_CLEAR_TEXT = 12
Public Const SS_ACTION_PRINT = 13
Public Const SS_ACTION_DESELECT_BLOCK = 14
Public Const SS_ACTION_DSAVE = 15
Public Const SS_ACTION_SET_CELL_BORDER = 16
Public Const SS_ACTION_ADD_MULTISELBLOCK = 17
Public Const SS_ACTION_GET_MULTI_SELECTION = 18
Public Const SS_ACTION_COPY_RANGE = 19
Public Const SS_ACTION_MOVE_RANGE = 20
Public Const SS_ACTION_SWAP_RANGE = 21
Public Const SS_ACTION_CLIPBOARD_COPY = 22
Public Const SS_ACTION_CLIPBOARD_CUT = 23
Public Const SS_ACTION_CLIPBOARD_PASTE = 24
Public Const SS_ACTION_SORT = 25
Public Const SS_ACTION_COMBO_CLEAR = 26
Public Const SS_ACTION_COMBO_REMOVE = 27
Public Const SS_ACTION_RESET = 28
Public Const SS_ACTION_SEL_MODE_CLEAR = 29
Public Const SS_ACTION_VMODE_REFRESH = 30
Public Const SS_ACTION_SMARTPRINT = 32

'ﾌﾞﾛｯｸ選択範囲の設定 (SelectBlockOptions ﾌﾟﾛﾊﾟﾃｨ)
Public Const SS_SELBLOCKOPT_COLS = 1
Public Const SS_SELBLOCKOPT_ROWS = 2
Public Const SS_SELBLOCKOPT_BLOCKS = 4
Public Const SS_SELBLOCKOPT_ALL = 8

'ﾌｨｰﾙﾄﾞに対する列幅の調整(DAutoSizeCols ﾌﾟﾛﾊﾟﾃｨ)
Public Const SS_AUTOSIZE_NO = 0
Public Const SS_AUTOSIZE_MAX_COL_WIDTH = 1
Public Const SS_AUTOSIZE_BEST_GUESS = 2

'罫線と背景色の表示 (BackColorStyle ﾌﾟﾛﾊﾟﾃｨ)
Public Const SS_BACKCOLORSTYLE_OVERGRID = 0
Public Const SS_BACKCOLORSTYLE_UNDERGRID = 1
Public Const SS_BACKCOLORSTYLE_HORZGRIDONLY = 2
Public Const SS_BACKCOLORSTYLE_VERTGRIDONLY = 3

'ｾﾙ型の設定 (CellType ﾌﾟﾛﾊﾟﾃｨ)
Public Const SS_CELL_TYPE_DATE = 0
Public Const SS_CELL_TYPE_EDIT = 1
Public Const SS_CELL_TYPE_FLOAT = 2
Public Const SS_CELL_TYPE_INTEGER = 3
Public Const SS_CELL_TYPE_PIC = 4
Public Const SS_CELL_TYPE_STATIC_TEXT = 5
Public Const SS_CELL_TYPE_TIME = 6
Public Const SS_CELL_TYPE_BUTTON = 7
Public Const SS_CELL_TYPE_COMBOBOX = 8
Public Const SS_CELL_TYPE_PICTURE = 9
Public Const SS_CELL_TYPE_CHECKBOX = 10
Public Const SS_CELL_TYPE_OWNER_DRAWN = 11

'ｾﾙの罫線の描画範囲 (CellBorderType ﾌﾟﾛﾊﾟﾃｨ)
Public Const SS_BORDER_TYPE_NONE = 0
Public Const SS_BORDER_TYPE_OUTLINE = 16
Public Const SS_BORDER_TYPE_LEFT = 1
Public Const SS_BORDER_TYPE_RIGHT = 2
Public Const SS_BORDER_TYPE_TOP = 4
Public Const SS_BORDER_TYPE_BOTTOM = 8

'ｾﾙの罫線ｽﾀｲﾙ (CellBorderStyle ﾌﾟﾛﾊﾟﾃｨ)
Public Const SS_BORDER_STYLE_DEFAULT = 0
Public Const SS_BORDER_STYLE_SOLID = 1
Public Const SS_BORDER_STYLE_DASH = 2
Public Const SS_BORDER_STYLE_DOT = 3
Public Const SS_BORDER_STYLE_DASH_DOT = 4
Public Const SS_BORDER_STYLE_DASH_DOT_DOT = 5
Public Const SS_BORDER_STYLE_BLANK = 6
Public Const SS_BORDER_STYLE_FINE_SOLID = 11
Public Const SS_BORDER_STYLE_FINE_DASH = 12
Public Const SS_BORDER_STYLE_FINE_DOT = 13
Public Const SS_BORDER_STYLE_FINE_DASH_DOT = 14
Public Const SS_BORDER_STYLE_FINE_DASH_DOT_DOT = 15

'列/行のﾀｲﾄﾙの設定 (ColHeaderDisplay/RowHeaderDisplay ﾌﾟﾛﾊﾟﾃｨ)
Public Const SS_HEADER_BLANK = 0
Public Const SS_HEADER_NUMBERS = 1
Public Const SS_HEADER_LETTERS = 2

'ﾁｪｯｸﾎﾞｯｸｽ型ｾﾙのﾃｷｽﾄの配置 (TypeCheckTextAlign ﾌﾟﾛﾊﾟﾃｨ)
Public Const SS_CHECKBOX_TEXT_LEFT = 0
Public Const SS_CHECKBOX_TEXT_RIGHT = 1

'ﾏｳｽｶｰｿﾙの形状 (CursorStyle ﾌﾟﾛﾊﾟﾃｨ)
Public Const SS_CURSOR_STYLE_USER_DEFINED = 0
Public Const SS_CURSOR_STYLE_DEFAULT = 1
Public Const SS_CURSOR_STYLE_ARROW = 2
Public Const SS_CURSOR_STYLE_DEFCOLRESIZE = 3
Public Const SS_CURSOR_STYLE_DEFROWRESIZE = 4

'ﾏｳｽﾎﾟｲﾝﾀの位置 (CursorType ﾌﾟﾛﾊﾟﾃｨ)
Public Const SS_CURSOR_TYPE_DEFAULT = 0
Public Const SS_CURSOR_TYPE_COLRESIZE = 1
Public Const SS_CURSOR_TYPE_ROWRESIZE = 2
Public Const SS_CURSOR_TYPE_BUTTON = 3
Public Const SS_CURSOR_TYPE_GRAYAREA = 4
Public Const SS_CURSOR_TYPE_LOCKEDCELL = 5
Public Const SS_CURSOR_TYPE_COLHEADER = 6
Public Const SS_CURSOR_TYPE_ROWHEADER = 7

'ｵﾍﾟﾚｰｼｮﾝﾓｰﾄﾞの設定 (OperationMode ﾌﾟﾛﾊﾟﾃｨ)
Public Const SS_OP_MODE_NORMAL = 0
Public Const SS_OP_MODE_READONLY = 1
Public Const SS_OP_MODE_ROWMODE = 2
Public Const SS_OP_MODE_SINGLE_SELECT = 3
Public Const SS_OP_MODE_MULTI_SELECT = 4
Public Const SS_OP_MODE_EXT_SELECT = 5

'ｿｰﾄ順序[昇順/降順] (SortKeyOrder ﾌﾟﾛﾊﾟﾃｨ)
Public Const SS_SORT_ORDER_NONE = 0
Public Const SS_SORT_ORDER_ASCENDING = 1
Public Const SS_SORT_ORDER_DESCENDING = 2

'ｿｰﾄ対象[列/行] (SortBy ﾌﾟﾛﾊﾟﾃｨ)
Public Const SS_SORT_BY_ROW = 0
Public Const SS_SORT_BY_COL = 1

'列幅/行の高さの変更の対象 (UserResize ﾌﾟﾛﾊﾟﾃｨ)
Public Const SS_USER_RESIZE_NONE = 0
Public Const SS_USER_RESIZE_COL = 1
Public Const SS_USER_RESIZE_ROW = 2

'列幅/行の高さの変更の可/不可 (UserResizeCol / UserResizeRow ﾌﾟﾛﾊﾟﾃｨ)
Public Const SS_USER_RESIZE_DEFAULT = 0
Public Const SS_USER_RESIZE_ON = 1
Public Const SS_USER_RESIZE_OFF = 2

'拡張ｽｸﾛｰﾙﾊﾞｰの表示 (VScrollSpecialType ﾌﾟﾛﾊﾟﾃｨ)
Public Const SS_VSCROLLSPECIAL_NO_HOME_END = 1
Public Const SS_VSCROLLSPECIAL_NO_PAGE_UP_DOWN = 2
Public Const SS_VSCROLLSPECIAL_NO_LINE_UP_DOWN = 4

'ｱｸﾃｨﾌﾞｾﾙのｼｰﾄ上の配置 (Position ﾌﾟﾛﾊﾟﾃｨ)
Public Const SS_POSITION_UPPER_LEFT = 0
Public Const SS_POSITION_UPPER_CENTER = 1
Public Const SS_POSITION_UPPER_RIGHT = 2
Public Const SS_POSITION_CENTER_LEFT = 3
Public Const SS_POSITION_CENTER_CENTER = 4
Public Const SS_POSITION_CENTER_RIGHT = 5
Public Const SS_POSITION_BOTTOM_LEFT = 6
Public Const SS_POSITION_BOTTOM_CENTER = 7
Public Const SS_POSITION_BOTTOM_RIGHT = 8

'ｽｸﾛｰﾙﾊﾞｰの設定 (ScrollBars ﾌﾟﾛﾊﾟﾃｨ)
Public Const SS_SCROLLBAR_NONE = 0
Public Const SS_SCROLLBAR_H_ONLY = 1
Public Const SS_SCROLLBAR_V_ONLY = 2
Public Const SS_SCROLLBAR_BOTH = 3

'印刷時の用紙の向き (PrintOrientation ﾌﾟﾛﾊﾟﾃｨ)
Public Const SS_PRINTORIENT_DEFAULT = 0
Public Const SS_PRINTORIENT_PORTRAIT = 1
Public Const SS_PRINTORIENT_LANDSCAPE = 2

'印刷範囲 (PrintType ﾌﾟﾛﾊﾟﾃｨ)
Public Const SS_PRINT_ALL = 0
Public Const SS_PRINT_CELL_RANGE = 1
Public Const SS_PRINT_CURRENT_PAGE = 2
Public Const SS_PRINT_PAGE_RANGE = 3

'ﾎﾞﾀﾝ型ｾﾙのﾎﾞﾀﾝの種類 (TypeButtonType ﾌﾟﾛﾊﾟﾃｨ)
Public Const SS_CELL_BUTTON_NORMAL = 0
Public Const SS_CELL_BUTTON_TWO_STATE = 1

'ﾎﾞﾀﾝ型ｾﾙのﾋﾟｸﾁｬｰの配置 (TypeButtonAlign ﾌﾟﾛﾊﾟﾃｨ)
Public Const SS_CELL_BUTTON_ALIGN_BOTTOM = 0
Public Const SS_CELL_BUTTON_ALIGN_TOP = 1
Public Const SS_CELL_BUTTON_ALIGN_LEFT = 2
Public Const SS_CELL_BUTTON_ALIGN_RIGHT = 3

'ｺﾏﾝﾄﾞﾎﾞﾀﾝ/ｺﾝﾎﾞﾎﾞｯｸｽ型ｾﾙの表示 (ButtonDrawMode ﾌﾟﾛﾊﾟﾃｨ)
Public Const SS_BDM_ALWAYS = 0
Public Const SS_BDM_CURRENT_CELL = 1
Public Const SS_BDM_CURRENT_COLUMN = 2
Public Const SS_BDM_CURRENT_ROW = 4

'日付の表示形式 (TypeDateFormat ﾌﾟﾛﾊﾟﾃｨ)
Public Const SS_CELL_DATE_FORMAT_DDMONYY = 0
Public Const SS_CELL_DATE_FORMAT_DDMMYY = 1
Public Const SS_CELL_DATE_FORMAT_MMDDYY = 2
Public Const SS_CELL_DATE_FORMAT_YYMMDD = 3
Public Const SS_CELL_DATE_FORMAT_YYMM = 4
Public Const SS_CELL_DATE_FORMAT_MMDD = 5
Public Const SS_CELL_DATE_FORMAT_NYYMMDD = 6
Public Const SS_CELL_DATE_FORMAT_NNYYMMDD = 7
Public Const SS_CELL_DATE_FORMAT_NNNNYYMMDD = 8

'文字型ｾﾙの入力文字の変換 (TypeEditCharCase ﾌﾟﾛﾊﾟﾃｨ)
Public Const SS_CELL_EDIT_CASE_LOWER_CASE = 0
Public Const SS_CELL_EDIT_CASE_NO_CASE = 1
Public Const SS_CELL_EDIT_CASE_UPPER_CASE = 2

'文字型ｾﾙの入力文字種 (TypeEditCharSet ﾌﾟﾛﾊﾟﾃｨ)
Public Const SS_CELL_EDIT_CHAR_SET_ASCII = 0
Public Const SS_CELL_EDIT_CHAR_SET_ALPHA = 1
Public Const SS_CELL_EDIT_CHAR_SET_ALPHANUMERIC = 2
Public Const SS_CELL_EDIT_CHAR_SET_NUMERIC = 3
Public Const SS_CELL_EDIT_CHAR_SET_KANJI_ONLY = 4
Public Const SS_CELL_EDIT_CHAR_SET_KANJI_ONLY_IME = 5
Public Const SS_CELL_EDIT_CHAR_SET_ALL_IME = 6

'ﾗﾍﾞﾙ型ｾﾙの文字列の縦方向の配置 (TypeTextAlignVert ﾌﾟﾛﾊﾟﾃｨ)
Public Const SS_CELL_STATIC_V_ALIGN_BOTTOM = 0
Public Const SS_CELL_STATIC_V_ALIGN_CENTER = 1
Public Const SS_CELL_STATIC_V_ALIGN_TOP = 2

'時刻の表示形式 (TypeTime24Hour ﾌﾟﾛﾊﾟﾃｨ)
Public Const SS_CELL_TIME_12_HOUR_CLOCK = 0
Public Const SS_CELL_TIME_24_HOUR_CLOCK = 1
Public Const SS_CELL_TIME_12_HOUR_CLOCK_AM = 2
Public Const SS_CELL_TIME_12_AM_HOUR_CLOCK = 3

'列/行の表示位置の設定単位 (Unittype ﾌﾟﾛﾊﾟﾃｨ)
Public Const SS_CELL_UNIT_NORMAL = 0
Public Const SS_CELL_UNIT_VGA = 1
Public Const SS_CELL_UNIT_TWIPS = 2

'ｾﾙ内でのﾃｷｽﾄの配置 (TypeHAlign ﾌﾟﾛﾊﾟﾃｨ)
Public Const SS_CELL_H_ALIGN_LEFT = 0
Public Const SS_CELL_H_ALIGN_RIGHT = 1
Public Const SS_CELL_H_ALIGN_CENTER = 2

'改行ｷｰ押下時の移動先ｾﾙ (EditEnterAction ﾌﾟﾛﾊﾟﾃｨ)
Public Const SS_CELL_EDITMODE_EXIT_NONE = 0
Public Const SS_CELL_EDITMODE_EXIT_UP = 1
Public Const SS_CELL_EDITMODE_EXIT_DOWN = 2
Public Const SS_CELL_EDITMODE_EXIT_LEFT = 3
Public Const SS_CELL_EDITMODE_EXIT_RIGHT = 4
Public Const SS_CELL_EDITMODE_EXIT_NEXT = 5
Public Const SS_CELL_EDITMODE_EXIT_PREVIOUS = 6
Public Const SS_CELL_EDITMODE_EXIT_SAME = 7
Public Const SS_CELL_EDITMODE_EXIT_NEXTROW = 8

'ﾕｰｻﾞ定義関数のﾊﾟﾗﾒｰﾀ型 (CFGetParamInfo ﾒｿｯﾄﾞ)
Public Const SS_VALUE_TYPE_LONG = 0
Public Const SS_VALUE_TYPE_DOUBLE = 1
Public Const SS_VALUE_TYPE_STR = 2
Public Const SS_VALUE_TYPE_CELL = 3
Public Const SS_VALUE_TYPE_RANGE = 4

'ﾕｰｻﾞ定義関数の戻り値 (CFGetParamInfo ﾒｿｯﾄﾞ)
Public Const SS_VALUE_STATUS_OK = 0
Public Const SS_VALUE_STATUS_ERROR = 1
Public Const SS_VALUE_STATUS_EMPTY = 2

'数式のｾﾙ参照形式 (GetRefStyle/SetRefStyle ﾒｿｯﾄﾞ)
Public Const SS_REFSTYLE_DEFAULT = 0
Public Const SS_REFSTYLE_A1 = 1
Public Const SS_REFSTYLE_R1C1 = 2

'引数の数が可変のﾕｰｻﾞ定義関数の登録 (AddCustomFunctionExt ﾒｿｯﾄﾞ)
Public Const SS_CUSTFUNC_WANTCELLREF = 1
Public Const SS_CUSTFUNC_WANTRANGEREF = 2


Public Sub cSpdColorFIn(pSpd As vaSpread, pRow As Long)
'************************************************************************
'*  関数名　　: Public Sub cSpdColorFIn()
'*  版数　　　: 001
'*  機能概要　: ｽﾌﾟﾚｯﾄﾞ行単位の背景色ｾｯﾄ処理(ﾌｫｰｶｽ取得時）
'*  引数　　　: pSpd As vaSpread(IN) 対象ｽﾌﾟﾚｯﾄﾞ , pRow As Long(IN) 対象行
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 1999/06/14 Ver 001 版数を001とする  by 田代
'************************************************************************
    '色変え（ブロック指定）
    pSpd.Row = pRow
    pSpd.Col = -1
    pSpd.Row2 = pRow
    pSpd.BlockMode = True
    pSpd.BackColorStyle = SS_BACKCOLORSTYLE_UNDERGRID
    pSpd.BackColor = G_SPDCOL_FI_NORMAL
    'ブロックモード解除
    pSpd.BlockMode = False
End Sub

Public Sub cSpdColorFOut(pSpd As vaSpread, pRow As Long)
'************************************************************************
'*  関数名　　: Public Sub cSpdColorFIn()
'*  版数　　　: 001
'*  機能概要　: ｽﾌﾟﾚｯﾄﾞ行単位の背景色ｾｯﾄ処理(ﾌｫｰｶｽ喪失時）
'*  引数　　　: pSpd As vaSpread(IN) 対象ｽﾌﾟﾚｯﾄﾞ , pRow As Long(IN) 対象行
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 1999/06/14 Ver 001 版数を001とする  by 田代
'************************************************************************
    '色変え（ブロック指定）
    pSpd.Row = pRow
    pSpd.Col = -1
    pSpd.Row2 = pRow
    pSpd.BlockMode = True
    pSpd.BackColor = G_SPDCOL_FO_NORMAL
    'ブロックモード解除
    pSpd.BlockMode = False
End Sub

Public Sub cSpdClear(pSpd As vaSpread, Optional pInitLine As Long = 0)
'************************************************************************
'*  関数名　　: Public Sub cSpdColorFIn()
'*  版数　　　: 001
'*  機能概要　: ｽﾌﾟﾚｯﾄﾞ全体の初期化処理
'*  引数　　　: pSpd As vaSpread(IN) 対象ｽﾌﾟﾚｯﾄﾞ ,
'*  　　　　　: Optional pInitLine As Long = 0(IN) 初期行数
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 1999/06/14 Ver 001 版数を001とする  by 田代
'************************************************************************
    'スプレッドクリア
    pSpd.Row = 1
    pSpd.Col = -1
    pSpd.Row2 = pSpd.MaxRows
    pSpd.BlockMode = True
    pSpd.Action = SS_ACTION_CLEAR
    pSpd.BlockMode = False
    pSpd.MaxRows = pInitLine
End Sub

Public Sub cSpdClear_2(pSpd As vaSpread, pInitLine As Long)
'************************************************************************
'*  関数名　　: Public Sub cSpdClear_2()
'*  版数　　　: 001
'*  機能概要　: ｽﾌﾟﾚｯﾄﾞｸﾘｱ(罫線,色についても初期化)
'*  引数　　　: pSpd As vaSpread(IN) 対象ｽﾌﾟﾚｯﾄﾞ, pInitLine As Long(IN) 初期行数
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 1999/06/14 Ver 001 版数を001とする  by 田代
'************************************************************************
    Call cSpdClear(pSpd, pInitLine)
    
    With pSpd
        '色の設定
        .Col = -1
        .Row = -1
        .BackColor = BACK_WHI
        .ForeColor = BACK_BLA
        .CellBorderType = SS_BORDER_TYPE_NONE
        .Action = SS_ACTION_SET_CELL_BORDER
        .Enabled = False
    End With
End Sub

Public Sub cSpdGetSelectValue(pSpd As vaSpread, pCol As String, pBuf() As String, Optional pCnt As Integer)
'************************************************************************************************
'*  関数名　　: Public Sub cSpdGetSelectValue()
'*  版数　　　: 001
'*  機能概要　: 対象行(BackColor)より列の値の抽出を行う
'*  引数　　　: pSpd As vaSpread(IN) 対象ｽﾌﾟﾚｯﾄﾞ,
'*  　　　　　: pCol As Integer(IN) 対象列(ｶﾝﾏ区切りで入れる), pBuf() As String(OUT) 抽出結果,
'*  　　　　　: pCnt As Integer(OUT) 抽出数
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/05/11 Ver 001 by 林田
'************************************************************************************************
    Dim xIdx As Integer     'ループカウンタ
    Dim xCnt As Integer     '対象カウンタ
    Dim xValue As Variant
    Dim xTaisyoCol() As String
    Dim xCount As Integer
    
    '対象列を取り出す
    xTaisyoCol = Split(pCol, ",")
    
    xCnt = 0
    With pSpd
        For xIdx = 1 To .MaxRows
            .Col = -1
            .Row = xIdx
            .Row2 = xIdx
            If .BackColor = G_SPDCOL_FI_NORMAL Then
                ReDim Preserve pBuf(UBound(xTaisyoCol), xCnt)
                For xCount = 0 To UBound(xTaisyoCol)
                    gRET = .GetText(xTaisyoCol(xCount), xIdx, xValue)
                    pBuf(xCount, xCnt) = xValue
                Next xCount
                xCnt = xCnt + 1
            End If
        Next xIdx
    End With
    pCnt = xCnt
End Sub

Public Sub cSpdCollock(pSpd As vaSpread, pColF As Long, pColT As Long, pMode As Boolean)
'************************************************************************
'*  関数名　　: Public Sub cFSpdCollock()
'*  版数　　　: 001
'*  機能概要　: ｽﾌﾟﾚｯﾄﾞの指定列を入力ロック、ロック解除を行う。
'*  引数　　　: pSpd As vaSpread(IN) 対象ｽﾌﾟﾚｯﾄﾞ ,
'*  　　　　　: pColF As Long 対象列(from)
'*  　　　　　: pColT As Long 対象列(to)
'*  　　　　　: pMode As boolean true:ロック,false:ロック解除
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/07/11 Ver 001 版数を001とする  by 荒木
'************************************************************************
Dim xBlockMode As Boolean   'BlockMode保存用
    
    pSpd.Row = 1
    pSpd.Col = pColF
    pSpd.Row2 = -1
    pSpd.Col2 = pColT
    xBlockMode = pSpd.BlockMode
    pSpd.BlockMode = True
    pSpd.Lock = pMode
    pSpd.BlockMode = xBlockMode
End Sub

Public Sub cSpdRowlock(pSpd As vaSpread, pRowF As Long, pRowT As Long, pMode As Boolean)
'************************************************************************
'*  関数名　　: Public Sub cFSpdRowlock()
'*  版数　　　: 001
'*  機能概要　: ｽﾌﾟﾚｯﾄﾞの指定行を入力ロック、ロック解除を行う。
'*  引数　　　: pSpd As vaSpread(IN) 対象ｽﾌﾟﾚｯﾄﾞ ,
'*  　　　　　: pRowF As Long 対象行(from)
'*  　　　　　: pRowT As Long 対象行(to)
'*  　　　　　: pMode As boolean true:ロック,false:ロック解除
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/07/11 Ver 001 版数を001とする  by 荒木
'************************************************************************
Dim xBlockMode As Boolean   'BlockMode保存用
    
    pSpd.Row = pRowF
    pSpd.Col = 1
    pSpd.Row2 = pRowT
    pSpd.Col2 = -1
    xBlockMode = pSpd.BlockMode
    pSpd.BlockMode = True
    pSpd.Lock = pMode
    pSpd.BlockMode = xBlockMode
End Sub

Public Sub cSpdAddLine(pSpd As vaSpread, Optional pCur As Integer = GSPD_CURRENT)
'************************************************************************
'*  関数名　　: Public Sub cSpdAddLine()
'*  版数　　　: 001
'*  機能概要　: ｽﾌﾟﾚｯﾄﾞに行を追加する
'*  引数　　　: pSpd As vaSpread(IN) 対象ｽﾌﾟﾚｯﾄﾞ ,
'*  　　　　　: Optional pCur As Integer = GSPD_CURRENT(IN) 挿入位置
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 1999/06/14 Ver 001 版数を001とする  by 田代
'************************************************************************
    Select Case pCur
    Case GSPD_CURRENT
        gRow = pSpd.ActiveRow
    Case GSPD_FIRST
        gRow = 1
    Case GSPD_LAST
        gRow = pSpd.MaxRows + 1
    End Select
     
    gCol = pSpd.ActiveCol
    
    'スプレッドちらつき防止
    pSpd.Redraw = False
    
    Call cSpdColorFOut(pSpd, pSpd.ActiveRow)
    
    '行挿入
    pSpd.MaxRows = pSpd.MaxRows + 1
    pSpd.Row = gRow
    pSpd.Col = gCol
    pSpd.Action = SS_ACTION_INSERT_ROW
    pSpd.Action = SS_ACTION_ACTIVE_CELL
    pSpd.SetFocus

    Call cSpdColorFIn(pSpd, pSpd.ActiveRow)
    
    pSpd.Redraw = True

End Sub

Public Sub cSpdDellLine(pSpd As vaSpread)
'************************************************************************
'*  関数名　　: Public Sub cSpdDellLine()
'*  版数　　　: 001
'*  機能概要　: ｽﾌﾟﾚｯﾄﾞに行を削除する
'*  引数　　　: pSpd As vaSpread(IN) 対象ｽﾌﾟﾚｯﾄﾞ
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 1999/06/14 Ver 001 版数を001とする  by 田代
'************************************************************************
    'スプレッドちらつき防止
    pSpd.Redraw = False

    gRow = pSpd.ActiveRow
    gCol = pSpd.ActiveCol
    
    If (pSpd.MaxRows > 0) Then
        '行削除
        pSpd.Action = SS_ACTION_DELETE_ROW
        'Ｍａｘｒｏｗｓの調整
        pSpd.MaxRows = pSpd.MaxRows - 1
    End If
    
    pSpd.Row = gRow
    pSpd.Col = gCol
    pSpd.Action = SS_ACTION_ACTIVE_CELL
    pSpd.SetFocus

    Call cSpdColorFIn(pSpd, pSpd.ActiveRow)
    
    pSpd.Redraw = True

End Sub

Public Function cSpdSet_Ado(pSQL As String, pSpd As vaSpread, pInitDataFlg, Optional pLeftCol As Integer = 1) As Boolean
'************************************************************************
'*  関数名　　: Public Function cSpdSet_Ado() As Boolean
'*  版数　　　: 002
'*  機能概要　: ｽﾌﾟﾚｯﾄﾞｼｰﾄ表示(DBから)
'*  引数　　　: pSQL As String(IN) SQL文,pSpd As vaSpread(IN) 対象ｽﾌﾟﾚｯﾄﾞ,
'*  　　　　　: pInitDataFlg(IO) 初期化ﾌﾗｸﾞ,
'*  　　　　　: Optional pLeftCol As Integer = 1(IN) 最左列
'*  戻り値　　: True : 成功 ,False : 異常終了
'*  備考　　　:
'*  更新履歴　: 1999/06/14 Ver 001 版数を001とする  by 田代
'*  　　　　　: 1999/07/22 Ver 002 バグ吸収(pSqlであるべき所がdbSqlだった)
'*  　　　　　:                                                  by 田代
'************************************************************************
    Dim xTmpFile As String
    Dim xSave As Boolean

    cSpdSet_Ado = False

   'ＤＢ→Ｔｅｍｐ
    Select Case cfAdoSel2File(pSQL, "File", xTmpFile, True)
    Case SQL_SUCCESS   '正常
    Case SQL_DATA_NONE 'データ無し
        'スプレッドクリア
        pSpd.Redraw = False
        Call cSpdClear(pSpd)
        pSpd.Redraw = True
        Exit Function
    Case Else          '異常
        gMSG = "ファイル読み込みエラー！！" & Chr(13) & Chr(10) & dbErrNumber & " : " & dbErrDescription
        Call cXMsg(gMSG, "DB Access Error!!")
        Exit Function
    End Select


    '**********************************
    '* スプレッド
    '**********************************

    'ｽﾌﾟﾚｯﾄﾞｸﾘｱ
    If pSpd.Visible = True And pSpd.Enabled = True Then
            Call cSpdColorFOut(pSpd, pSpd.ActiveRow)
    End If

    With pSpd
        'ちらつき防止
        .Redraw = False

        'Ｔｅｍｐ→Ｓｐｒｅａｄ
        If .LoadTabFile(xTmpFile) = False Then
            gMSG = "データの読み込みに失敗しました"
            Call cXMsg(gMSG, "Spread Load Error!!")
            Exit Function
        Else
            Kill xTmpFile   '削除
        End If

        'スプレッドのロック
        .Row = 1
        .Col = 1
        .Row2 = -1
        .Col2 = -1
        .BlockMode = True
        .Lock = True
        'ブロックモード解除
        .BlockMode = False

        pInitDataFlg = False  '初期化フラグ
        .Enabled = True

        'カーソルの復帰（外枠の表示）
        .SelectBlockOptions = SS_SELBLOCKOPT_BLOCKS
        'フォーカス設定
        xSave = .EditModePermanent
        .EditModePermanent = False
        .Row = 1
        .Col = pLeftCol
        .Action = SS_ACTION_ACTIVE_CELL
        .EditModePermanent = xSave
        'ちらつき防止解除
        .Redraw = True
    End With

    cSpdSet_Ado = True
End Function


Public Function cSpdSet_Mem(pMem() As String, pSpd As vaSpread, pInitDataFlg, Optional pLeftCol As Integer = 1) As Boolean
'************************************************************************
'*  関数名　　: Public Function cSpdSet_Mem() As Boolean
'*  版数　　　: 002
'*  機能概要　: ｽﾌﾟﾚｯﾄﾞｼｰﾄ表示(2次元配列から)
'*  引数　　　: pMem() As String(IN) 出力2次元配列,
'*  　　　　　: pSpd As vaSpread(IN) 対象ｽﾌﾟﾚｯﾄﾞ,pInitDataFlg(IO) 初期化ﾌﾗｸﾞ,
'*  　　　　　: Optional pLeftCol As Integer = 1(IN) 最左列
'*  戻り値　　: True : 成功 ,False : 異常終了
'*  備考　　　:
'*  更新履歴　: 1999/06/14 Ver 001 版数を001とする  by 田代
'*  　　　　　: 1999/08/12 Ver 002 一部あった #1を #FreeFileNo に修正
'************************************************************************
    Dim xTmpFile As String  'TempFileName
    Dim xRow As Integer     'ループカウンタ
    Dim xCol As Integer     'ループカウンタ
    Dim xMaxRow As Integer  '行数
    Dim xMaxCol As Integer  '列数
    Dim xRecBuf As String   '１レコード読み込みワーク
    Dim xFreeFileNo As Integer
    Dim xSave As Boolean
    
    cSpdSet_Mem = False

    'メモリ→Ｔｅｍｐ
    xMaxRow = UBound(pMem, 2)
    xMaxCol = UBound(pMem, 1)
    
    xTmpFile = gTempDir & "\" & gCompName & gExecName & "Mem"
    xFreeFileNo = FreeFile
    Open xTmpFile For Output As #xFreeFileNo
    
    For xRow = 0 To xMaxRow
        xRecBuf = ""
        For xCol = 0 To xMaxCol
            If (xCol = 0) Then
                xRecBuf = xRecBuf & pMem(xCol, xRow)            'ﾃﾞｰﾀｾｯﾄ
            Else
                xRecBuf = xRecBuf & Chr(9) & pMem(xCol, xRow)   'ﾃﾞｰﾀｾｯﾄ
            End If
        Next xCol
        Print #xFreeFileNo, xRecBuf           'ファイルへの出力
    Next xRow
    
    Close #xFreeFileNo
    
    '**********************************
    '* スプレッド
    '**********************************
    
    'ｽﾌﾟﾚｯﾄﾞｸﾘｱ
    If pSpd.Visible = True And pSpd.Enabled = True Then
            Call cSpdColorFOut(pSpd, pSpd.ActiveRow)
    End If
    
    With pSpd
        'ちらつき防止
        .Redraw = False
        
        'Ｔｅｍｐ→Ｓｐｒｅａｄ
        If pSpd.LoadTabFile(xTmpFile) = False Then
            gMSG = "データの読み込みに失敗しました"
            Call cXMsg(gMSG, "Spread Load Error!!")
            Exit Function
        Else
            Kill xTmpFile   '削除
        End If
        
        'スプレッドのロック
        .Row = 1
        .Col = 1
        .Row2 = -1
        .Col2 = -1
        .BlockMode = True
        .Lock = True
        'ブロックモード解除
        .BlockMode = False
    
        pInitDataFlg = False  '初期化フラグ
        .Enabled = True
    
        'カーソルの復帰（外枠の表示）
        .SelectBlockOptions = SS_SELBLOCKOPT_BLOCKS
        'フォーカス設定
        xSave = .EditModePermanent
        .EditModePermanent = False
        .Row = 1
        .Col = pLeftCol
        .Action = SS_ACTION_ACTIVE_CELL
        .EditModePermanent = xSave
        'ちらつき防止解除
        .Redraw = True
    End With
    
    cSpdSet_Mem = True
End Function

Public Function cSpdGetGokei(ByVal pObj As Object, ByVal pRow As Long, ByVal pRow2 As Long, _
                           ByVal pCol As Long, Optional ByVal pGensanFLG As Boolean = False, _
                           Optional ByVal pGensanHikakuCol As Long = 0, _
                           Optional ByVal pGensanStr As String = "") As String
'********************************************************************************************************
'*  関数名　　: Public Function cSpdGetGokei() As String
'*  版数　　　: 001
'*  機能概要　: ｽﾌﾟﾚｯﾄﾞｼｰﾄから情報を抽出する
'*  　　　　　: 列の値の合計を計算する
'*  引数　　　: ByVal pObj As Object(IN):ｵﾌﾞｼﾞｪｸﾄ
'*  　　　　　: ByVal pRow As Long(IN):FROM行
'*  　　　　　: ByVal pRow2 As Long(IN):TO行
'*  　　　　　: ByVal pCol As Long(IN):合計対象列
'*  　　　　　: Optional ByVal pGensanFLG As Boolean(IN):減算するものがあるか(既定値:減算する項目はない)
'*  　　　　　: Optional ByVal pGensanHikakuCol As Long(IN):減算判断対象行(既定値:対象行無し)
'*  　　　　　: Optional ByVal pGensanStr As String(IN):減算判断文字(既定値:"")
'*  戻り値　　: 合計された値(String値)
'*  備考　　　:
'*  更新履歴　: 2000/08/09 Ver 001 版数を001とする  林田
'********************************************************************************************************
    Dim ret As Boolean
    Dim xVar As Variant
    Dim xVarHikaku As Variant
    Dim xGokei As Currency
    Dim xIdx As Long
    
    With pObj
        For xIdx = pRow To pRow2
            ret = .GetText(pCol, xIdx, xVar)
            
            '減算するものがあったら
            If pGensanFLG = True Then
                ret = .GetText(pGensanHikakuCol, xIdx, xVarHikaku)
                '減算対象行だったら
                If xVarHikaku = pGensanStr Then
                    xGokei = xGokei - CCur(xVar)
                Else
                    xGokei = xGokei + CCur(xVar)
                End If
            Else
                xGokei = xGokei + CCur(xVar)
            End If
            
        Next xIdx
    End With
    
    cSpdGetGokei = CStr(xGokei)
    
End Function

Public Sub cSpdSelect(pSpd As vaSpread, Optional pRow As Long = 0)
'************************************************************************
'*  関数名　　: Public Sub cSpdSelect()
'*  版数　　　: 001
'*  機能概要　: ｽﾌﾟﾚｯﾄﾞ行選択（白→青、青→白）
'*  引数　　　: pSpd As vaSpread(IN) 対象ｽﾌﾟﾚｯﾄﾞ,
'*  　　　　　: Optional pRow As Long = 0(IN) 対象行(省略時はActiveRow)
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 1999/06/14 Ver 001 版数を001とする  by 田代
'************************************************************************
    With pSpd
        If pRow = 0 Then
            pRow = .ActiveRow
        End If
        .Row = pRow
        .Col = -1
        .Row2 = pRow
        .Redraw = False
        .BlockMode = True
        If .BackColor = BACK_WHI Then
            .BackColor = BACK_BLU
            .ForeColor = BACK_WHI
            .CellBorderType = SS_BORDER_TYPE_LEFT Or SS_BORDER_TYPE_RIGHT _
                            Or SS_BORDER_TYPE_TOP Or SS_BORDER_TYPE_BOTTOM
            .CellBorderStyle = SS_BORDER_STYLE_SOLID
            .CellBorderColor = BACK_WHI
            .Action = SS_ACTION_SET_CELL_BORDER
        ElseIf .BackColor = BACK_BLU Then
            .BackColor = BACK_WHI
            .ForeColor = BACK_BLA
            .CellBorderStyle = SS_BORDER_STYLE_SOLID
            .CellBorderColor = BACK_GLY_NO_ACTIVE
            .Action = SS_ACTION_SET_CELL_BORDER
        End If
        .BlockMode = False
        .Redraw = True
    End With
End Sub

