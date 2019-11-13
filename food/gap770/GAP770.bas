Attribute VB_Name = "gap770"
'************************************************************************
'*  ファイル名　  : CXD
'*  版数　　　　　: 9.9.4
'*  機能概要　　　: カシオネットレジ対応
'*  備考　　　　　:
'*  更新履歴　　　: 2009/09/04 Rev 9.09.4 カシオネットレジ（CXDnext)
'*                : 2010/04/21 Rev 10.4.21 ログ追加 by M.Iiduka
'*      　　　　　: Rev 12.6.13 金種取込みのバグ対応　by 土井
'*      　　　　　: Rev 15.3.5  売上区分マスタの「iD」の区分値変更、日別売上Update時のWhere句追加　by 土井
'*      　　　　　: Rev 16.2.9  №15_060 取消項目追加及びレシート取消情報内訳機能対応　by T.Toyonaga
'*                : Rev 17.3.9  ﾚｼﾞ残高の計算から「+入金」と「-出金」の削除 by 力久
'*                : Rev 18.7.20 No.18_031 CXD値引連携(s-852) by 八太
'*                : Rev 19.8.9  No.18_015 軽減税率対応(s-57) by 川村
'************************************************************************

Option Explicit

'◆◆◆　変数・定数定義  ◆◆◆
Private Const apPosMaker = "CASIOPOS"        'POSﾒｰｶｰ(INI項目名称)
Private Const CON_URIAGE = "SSZ011"            '日別売上
Private Const CON_URIMEI = "SSZ012"            '日別売上
Private Const CON_MENU = "SSZ014"              'ﾒﾆｭｰ別売上
Private Const CON_JIKAN = "SSZ019"             '時間帯別売上
Private Const CON_RECEIPTH = "DIZ001"          'IDC合計(取消ﾚｼｰﾄHF)
Private Const CON_RECEIPTM = "DIZ003"          'IDC売上明細(取消ﾚｼｰﾄMF)
Private Const CON_MenuMst = "FILE004P.CSV"
Private Const P_CON_POSTYPE_CXD As Long = 3     'CXDのPOS種別値
'CSV共通項目
Private SV_KIGYO As Long        '企業CD
Private SV_TENPO As Long        '店舗CD

Private Const CON_KIGYO As Integer = 3      '企業CD
Private Const CON_TENPO As Integer = 4      '店舗CD
Private Const CON_URIDATE As Integer = 0    '売上日
'売上日報日別項目
Private Const CNI_KOUMOKUCD As Integer = 6      '項目コード
Private Const CNI_KOUMOKSUU As Integer = 7      '数量
Private Const CNI_KOUMOKKIN As Integer = 8      '金額

Private Const CNI_KENSU As Integer = 0      '取扱件数
Private Const CNI_CANCEL As Integer = 27     '取消件数(戻しモード）
Private Const CNI_CANCEL1 As Integer = 33    '取消件数(戻し）　指定訂正も含む

Private Const CNI_GUEST As Integer = 28      '客数(純客)
Private Const CNI_URI As Integer = 43       '内税対象売上
Private Const CNI_GENKINURI As Integer = 3  '現金売上売上
Private Const CNI_NUKIURI As Integer = 1   '総売り上げ　　税抜売上額?
Private Const CNI_JUNNURI As Integer = 2   '総売り上げ　　税抜売上額?
Private Const CNI_ZEIKIN As Integer = 45    '消費税額(外税)
Private Const CNI_ZEIKIN_UTI As Integer = 42    '消費税額(内税)


'支払種別項目
Private Const CNI_TORICD As Integer = 6      '取引キーＣＤ　’
Private Const CNI_TORINA As Integer = 7      '取引名
Private Const CNI_TORIKEY As Integer = 8      '機能コード  現金、クレジットなど
Private Const CNI_TORISU As Integer = 9      '数量
Private Const CNI_TORIKIN As Integer = 10      '金額

'メニュー別売上日別項目
Private Const CMN_PLUNO As Integer = 6       'PLUメモリ番号（商品価格識別番号）
Private Const CMN_ITEM As Integer = 10       'メニュー№（スキャニングコード）
Private Const CMN_MAI As Integer = 11        '売上枚数（日計）
Private Const CMN_URI As Integer = 12        '売上額（日計）
Private Const CMN_TIMEMAI As Integer = 0    '時間別売上枚数（開始位置）
Private Const CMN_TIMEURI As Integer = 0    '時間別売上額（開始位置）
Private Const CMN_CARDSBT As Integer = 0 'カード種別(00:現金 02:SUICA) 2008/10/07 ADD by doi
'時間帯別売上日別項目
Private Const CTM_Zikan  As Integer = 6     '時間帯コード
Private Const CTM_PERSON As Integer = 9     '時間別売上客数（開始位置）
Private Const CTM_MAI As Integer = 7        '時間別売上枚数（開始位置）
Private Const CTM_URI As Integer = 8        '時間別売上額（開始位置）
Private Const CTM_CARDSBT As Integer = 0  'カード種別(00:現金 02:SUICA) 2008/10/07 ADD by doi

Private aglogKigyo As Long                      '企業CD
Private aglogTenpo As Long                      '店舗CD
Private aglngMenuCdShutokumoto As Long          'ﾒﾆｭｰCD取得元区分
Private aglngServerPriority As Long             'ｻｰﾊﾞ優先ﾌﾗｸﾞ
Private aglngServerPriorityMenuTaikei As Long   'ｻｰﾊﾞ優先ﾌﾗｸﾞ_ﾒﾆｭｰ体系
Private agarrTorikomiFlag(3) As Long            '売上取込設定の取込ﾌﾗｸﾞ保持用Array
Private Const P_CON_IDX_TORIOKMIFLAG_JIKANBETSU         As Long = 0 '時間別取込ﾌﾗｸﾞ
Private Const P_CON_IDX_TORIOKMIFLAG_MENUBETSU          As Long = 1 'ﾒﾆｭｰ別取込ﾌﾗｸﾞ
Private Const P_CON_IDX_TORIKOMIFLAG_SHIHARAIMEISAI     As Long = 2 '支払明細取込ﾌﾗｸﾞ
Private Const P_CON_IDX_TORIKOMIFLAG_TORIKESHIMEISAI    As Long = 3 '取消明細取込ﾌﾗｸﾞ
Private apstrNewTaxTypeStartDate As String      '新税種類開始日

Private agstrCsvData() As String        'DATA一時保存配列
Private agintNoMstFlg As Integer        'ﾏｽﾀ存在ﾁｪｯｸ用
Private apstrSysDate As String          '更新日付
Private apInsAK As Boolean              '保留テーブル登録
Private apblnArchive As Integer         '圧縮ﾌﾗｸﾞ(1:圧縮済)
Private apintJikantaiKbn As Integer

Private apblnEeeor As Integer               'エラーﾌﾗｸﾞ（0：正常　1：エラー）
Private Const apstrGENKIN As String = "00"  'カード種別:現金
Private Const apstrSUICA As String = "02"   'カード種別:SUICA
Private apblnAK As Integer                  'AKﾃｰﾌﾞﾙUpdateﾌﾗｸﾞ（0：Aﾃｰﾌﾞﾙ　1：AKﾃｰﾌﾞﾙ）
Private ERR_Chk_Flg As Integer  'ＡＫ＿履歴処理でのチェックﾌﾗｸﾞ
Private agstrMailMsg() As String            'Lﾒｰﾙ用ﾒｯｾｰｼﾞ配列
Private WkAgagPosDataPath As String         '絶対パス保持
Private apblnHFExistFlg As Integer          '取消ﾚｼｰﾄHF情報存在ﾌﾗｸﾞ（0:データなし，1:データあり）
Private apblnMFExistFlg As Integer          '取消ﾚｼｰﾄMF情報存在ﾌﾗｸﾞ（0:データなし，1:データあり）
Private apstrTOUriageDate As String         '取消ﾚｼｰﾄ処理用売上日

'M_売上ﾃﾞｰﾀ取込_税種類設定用項目
Private apintTaxTable(2, 3) As Integer
Private Const P_CON_TAX_TABLE_IDX      As Integer = 0     '税種類CD（税テーブル）
Private Const P_CON_TAX_TABLE_TAX      As Integer = 1     '消費税区分
Private Const P_CON_TAX_TABLE_TAX_RATE As Integer = 2     '消費税率区分
Private Const TAX_TABLE_IDX_FIRST   As Integer = 1        '税種類CD（税テーブル）：1
Private Const TAX_TABLE_IDX_SECOND  As Integer = 2        '税種類CD（税テーブル）：2
Private Const TAX_TABLE_IDX_THIRD   As Integer = 3        '税種類CD（税テーブル）：3
Private Const TAX_TABLE_IDX_FOURTH  As Integer = 4        '税種類CD（税テーブル）：4
Private Const TAX_TABLE_TAX_SOTOZEI As Integer = 0        '消費税区分：外税
Private Const TAX_TABLE_TAX_UTIZEI  As Integer = 1        '消費税区分：内税
Private Const TAX_TABLE_TAX_HIKAZEI As Integer = 2        '消費税区分：非課税
Private Const TAX_TABLE_TAX_RATE_REDUCE   As Integer = 0  '消費税率区分：軽減税率
Private Const TAX_TABLE_TAX_RATE_STANDARD  As Integer = 1 '消費税率区分：標準税率
Private apblnExistTaxTable As Boolean

Private apdicTorikomiKekka As New Scripting.Dictionary  'L_POS取込結果F設定用


'◆◆◆　カシオﾒｲﾝ処理　◆◆◆
Private Sub Main()
'************************************************************************
'*  関数名　　: Main()
'*  機能概要　: Main
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: Rev 18.7.20 No.18_031 CXD値引連携(s-852) by 八太
'************************************************************************

Dim xTemp As Variant
Dim xCommand As String

    '二重起動チェック
    If Not cAppDupChk() Then
        Call csPutLog("Main", "二重起動エラー", "Err_gap770")
        End
    End If
    
    xCommand = Command()
    If xCommand = "" Then
        apblnArchive = 0
    Else
        apblnArchive = xCommand
    End If
    agLogFlg = Trim(INIGetSettingString("LOG", "gap770", CurDir & "\CONST.INI"))
    If agLogFlg = "" Then agLogFlg = "0"

    Erase agstrTenpo
    'POSメイン処理
    Call cPosMain(apPosMaker)
        
End Sub

Public Function cfDatSyori(xFolderNm As String)
'************************************************************************
'*  関数名　　: cfDatSyori()
'*  機能概要　: 共通処理から呼ばれるメイン処理部分
'*  引数　　　: xFolderNm 処理対象フォルダのフォルダ名
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: Rev 18.7.20 No.18_031 CXD値引連携(s-852) by 八太
'************************************************************************

'On Error GoTo Error_Proc
Dim xFileNmWk As String

Dim xDatNm As String
Dim xWkCdNoChk As String
Dim xFileMvFlg As Integer '　ファイルコピー処理成否のﾌﾗｸﾞ
Dim xDirString As String ' 検索対象とする文字を格納する
Dim xCuntIntWk As Integer 'ループ用
Dim xbackuppass As String

WkAgagPosDataPath = agPosDataPath '作業用
xbackuppass = agPosDataPath 'バックアップ用

    If Len(xFolderNm) = 8 And IsNumeric(xFolderNm) Then
        aglngKey = 0
        Erase agstrKey
        
        'フォルダ名取得
                    
        'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
        Call csPutLog("Casio_main", "フォルダ【" & xFolderNm & "】", agPosExeID, CInt(agLogFlg))
        
        WkAgagPosDataPath = WkAgagPosDataPath & xFolderNm & "\"
        
        For xCuntIntWk = 2 To 3   'メニューマスタ読み込みが無い為　２からｶｳﾝﾄ開始
                            
            Select Case xCuntIntWk
                
                Case 1 'メニューマスタ読み込み
                    xDirString = "FILE004P.CSV"
                    
                Case 2 '売上データ読み込み
                    xDirString = "*.DAT"
                    
                Case 3 '上記以外のファイル
                    xDirString = "*.*"
                    
                Case Else
                
            End Select
                                    
            '********* 作業エリアにファイル移動
            Dim xLoopFlg
            Dim wXkigyoutenp
            Dim wxWkfile
            
            xDatNm = Dir(WkAgagPosDataPath & xDirString) 'ファイル取得
                                    
            Do While xDatNm <> "" 'work内のループ
                
                '作業ﾌｫﾙﾀﾞを作成
                If Dir(xbackuppass & "Work\", vbDirectory) = "" Then
                    MkDir xbackuppass & "Work\"
                End If
                
                '作業ﾌｫﾙﾀﾞに企業店舗単位で移動し処理
                xDatNm = Dir(WkAgagPosDataPath & xDirString) 'ファイル取得
                xWkCdNoChk = xDatNm
                wXkigyoutenp = Left(xDatNm, Len(xDatNm) - 4)
                If xCuntIntWk <> 3 Then  '売上データ取込処理
                    If Len(xDatNm) = 21 Then '処理対象ファイル以外は除外
                        xWkCdNoChk = Left(xDatNm, 11)  '企業店舗ＣＤ
                        wXkigyoutenp = Left(xDatNm, 11) '企業、店舗ＣＤ取得
                    End If
                End If
                
                wxWkfile = Dir(WkAgagPosDataPath & wXkigyoutenp & xDirString)
                
                Do While wxWkfile <> ""
                    'ファイル移動、移動後削除
                    SetAttr WkAgagPosDataPath & wxWkfile, vbNormal  '読み取り専用のファイルも　ﾉｰﾏﾙに変更する関数
                    FileCopy WkAgagPosDataPath & wxWkfile, xbackuppass & "Work\" & wxWkfile
                    Kill WkAgagPosDataPath & wxWkfile
                    wxWkfile = Dir(WkAgagPosDataPath & wXkigyoutenp & xDirString)
                Loop
                    
                wxWkfile = Dir(xbackuppass & "Work\" & xDirString)
                
                apblnEeeor = 0 'エラー判断ﾌﾗｸﾞ
                
                ERR_Chk_Flg = 0 'エラーチェックﾌﾗｸﾞの初期化

                apstrTOUriageDate = ""  '取消ﾚｼｰﾄ処理用売上日初期化

                '取消ﾚｼｰﾄ情報存在ﾌﾗｸﾞ初期化
                apblnHFExistFlg = 0
                apblnMFExistFlg = 0

                adoConn.BeginTrans
                
                If Dir(xbackuppass & "Work\" & xWkCdNoChk & "SSZ011.DAT") = "" Then
                'SSZ011.DATは必須ファイルなので無いと他の対象ファイルを読み飛ばす
                    ERR_Chk_Flg = 9
                    Call csPutLog("Casio_main", "処理必須ファイル　SSZ011.DAT　がありません", "gap770", CInt(agLogFlg))
                End If
                
                Do While wxWkfile <> "" 'work内のループ
                    
                    'DATﾌｧｲﾙ（売上データ対象ファイル）分だけ処理を行う( CASIO)
                    Do While Dir(xbackuppass & "Work\" & wxWkfile) <> ""
                        'DAT(CSV)ﾌｧｲﾙ名称取得
                        
                        '******* SSZ0011 と　SSZ0012 がある場合は同時に処理する
                        xDatNm = Dir(xbackuppass & "Work\" & xDirString)
                        SetAttr xbackuppass & "Work\" & xDatNm, vbNormal  '読み取り専用のファイルも　ﾉｰﾏﾙに変更する関数
                        
                        If xCuntIntWk <> 3 Then  '売上データ取込処理
                            'xWkFileNoChk = 0
                            If Len(xDatNm) = 21 Then '処理対象ファイル以外は除外
                                xWkCdNoChk = Left(xDatNm, 11)  '企業店舗ＣＤ
                                If Dir(xbackuppass & "Work\" & xWkCdNoChk & "SSZ011.DAT") <> "" Then
                                    xDatNm = xWkCdNoChk & "SSZ011.DAT" '　SSZ011 を先に処理するため
                                    SetAttr xbackuppass & "Work\" & xDatNm, vbNormal  '読み取り専用のファイルも　ﾉｰﾏﾙに変更する関数
                                End If
                            
                                'POSﾃﾞｰﾀ更新(POS単位に関数を設定)
                                Call cfDatSyori_casio(xDatNm)
                                
                            End If
                        End If
                                
                        'ﾊﾞｯｸｱｯﾌﾟﾌｫﾙﾀﾞに移動
                        If Dir(agPosDataBkupPath, vbDirectory) = "" Then
                            MkDir agPosDataBkupPath
                        End If
                        'ﾊﾞｯｸｱｯﾌﾟﾌｫﾙﾀﾞの日付フォルダに移動
                        
                        ' ファイル移動、移動後削除
                        If afFileMove(xbackuppass & "Work\", xFolderNm, xDatNm) = False Then
                            xFileMvFlg = 1 ' ファイル移動処理失敗
                        End If
                    Loop

                    wxWkfile = Dir(xbackuppass & "Work\" & xDirString)
                Loop
                
                'L_POS取込結果Fのステータス更新（対象ありの場合のみ更新）
                If apdicTorikomiKekka.Count > 0 Then
                    If Not (afUpdPosTorikomiKekkaF()) Then
                       GoTo Error_Proc
                    End If
                    'POS取込結果用設定値クリア
                    apdicTorikomiKekka.RemoveAll
                End If
                                        
                '***********   コミット＆ﾛｰﾙﾊﾞｯｸ
                If apblnEeeor = 0 Then
                    adoConn.CommitTrans     'ｺﾐｯﾄ
                    Call csPutLog("Casio_main", "コミット実行", "gap770", CInt(agLogFlg))
                Else

                End If

                xDatNm = Dir(WkAgagPosDataPath & xDirString) 'ファイル取得
            Loop
        Next
                            
        '念のために　処理に入る前の　WkAgagPosDataPath　と　WkAgagPosDataPath変更後のパスが同じであれば削除しない
        'xFileMvFlg移動処理失敗時はフォルダを消すとファイルが消えるため処理失敗時は削除しない
        
        If xbackuppass <> WkAgagPosDataPath And xFileMvFlg = 0 Then
            RmDir WkAgagPosDataPath '処理済フォルダ削除
            'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
            Call csPutLog("Casio_main", "ﾌｫﾙﾀﾞﾊﾞｯｸｱｯﾌﾟ【" & WkAgagPosDataPath & "】", agPosExeID, CInt(agLogFlg))
            
            WkAgagPosDataPath = xbackuppass 'agPosDataPahtに以前のﾌｫﾙﾀﾞ情報がはいっているのでクリアーする
            xFolderNm = Dir(WkAgagPosDataPath, vbDirectory)
        End If
        
        xFileMvFlg = 0
    Else
        xFolderNm = Dir
    End If

    Exit Function
                
Error_Proc:
    adoConn.RollbackTrans   'ﾛｰﾙﾊﾞｯｸ
    ERR_Chk_Flg = 7 'エラー　afArrayToDB　内エラー処理
    apblnEeeor = 1 'ｴﾗｰﾌﾗｸﾞ　コミット＆ﾛｰﾙﾊﾞｯｸ判別用
    Call csPutLog("Casio_main", "ﾛｰﾙﾊﾞｯｸ", "gap770", CInt(agLogFlg))
    
    Call asSetLogData                 'Lﾒｰﾙ用ﾒｯｾｰｼﾞ作成
    Call csLMailSet(agstrLogData())   'Lﾒｰﾙ登録
    
End Function

Public Function cfDatSyori_casio(pFile As String) As Boolean
'************************************************************************
'*  関数名　　: cfDatSyori_casio()
'*  機能概要　: DAT(CSV)ﾌｧｲﾙのﾃﾞｰﾀ処理
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2009/09/04 Ver 001 新規登録 by 東嶋
'************************************************************************

On Error GoTo Error_Proc
    agintNoMstFlg = 0   'ﾌﾗｸﾞ初期化
    
    '**** 該当ファイルのみ処理
    If Mid(pFile, 12, 6) = CON_URIAGE Or _
       Mid(pFile, 12, 6) = CON_URIMEI Or _
       Mid(pFile, 12, 6) = CON_MENU Or _
       Mid(pFile, 12, 6) = CON_JIKAN Or _
       Mid(pFile, 12, 6) = CON_RECEIPTH Or _
       Mid(pFile, 12, 6) = CON_RECEIPTM Then
       
     
    
        If Not (afCsvToArray(pFile)) Then
            Exit Function
        End If
        
        
        If Not (afArrayToDB(pFile)) Then
            Exit Function
        End If
        Call csErrorSet(pFile & " ： 正常終了", agDatError())   'POS集信ｾﾝﾀｰﾒｰﾙ設定

    End If

Exit Function

'☆☆☆　異常処理  ☆☆☆
Error_Proc:

End Function

Private Function afCsvToArray(pFile As String) As Boolean
'************************************************************************
'*  関数名　　: afCsvToArray()
'*  機能概要　: CSV → 配列
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2002/06/20 Ver 001 新規登録 by 山村
'************************************************************************
Dim xFreefile As Integer    'ﾌｧｲﾙﾅﾝﾊﾞｰ
Dim xIdx As Integer         'ｶｳﾝﾀ
Dim xFileNm As String       'ﾌｧｲﾙ名称

On Error GoTo Error_Proc

    'ﾃﾞﾊﾞｯｸ用
    Call csPutLog("afCsvToArray", "CSV→配列 [" & Left(WkAgagPosDataPath, Len(WkAgagPosDataPath) - 9) & "work\" & pFile & "]", "gap770", CInt(agLogFlg))
    
    afCsvToArray = False

    xFreefile = FreeFile
    xFileNm = Left(WkAgagPosDataPath, Len(WkAgagPosDataPath) - 9) & "work\" & pFile
    Open xFileNm For Input As xFreefile             'ｼｰｹﾝｼｬﾙ入力ﾓｰﾄﾞで開く
    Do                                              'ﾌｧｲﾙの終端までﾙｰﾌﾟを繰り返す
        ReDim Preserve agstrCsvData(xIdx)
        Line Input #xFreefile, agstrCsvData(xIdx)   'ﾃﾞｰﾀを変数に代入
        xIdx = xIdx + 1
    Loop Until EOF(xFreefile)
    
    Close xFreefile

    afCsvToArray = True
    
Exit Function

'☆☆☆　異常処理  ☆☆☆
Error_Proc:
    agstrDBError = Err.Description
    Call csPutLog("afCsvToArray", Err.Description, "Err_gap770")
    Call csErrorSet(agstrDBError, agSysError())     'ASPITﾒｰﾙ設定
    apblnEeeor = 1 'ｴﾗｰﾌﾗｸﾞ　コミット＆ﾛｰﾙﾊﾞｯｸ判別用　１＝はﾛｰﾙﾊﾞｯｸ対象
End Function

Private Function afArrayToDB(pFile As String) As Boolean
'************************************************************************
'*  関数名　　: afCsvToArray()
'*  機能概要　: 配列 → DB
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2002/06/20 Ver 001 新規登録 by 山村  ▲メイン処理
'*  更新履歴　: 2009/10/27 Ver 001 casio取込　by 東嶋
'*            : Rev 18.7.20 No.18_031 CXD値引連携(s-852) by 八太
'************************************************************************
Dim xTempArray() As String  '一時格納配列
Dim xIdx As Integer         'ｶｳﾝﾀ
Dim xRow As Integer         'ﾚｺｰﾄﾞ件数
Dim xDateTime As String     'ﾃﾞｰﾀ更新日付
Dim xUriageDate As String   '売上日
Dim xMenuDelFlg As Boolean  '削除ﾌﾗｸﾞ
Dim xRet As String          '戻り値 2003/02/18 ADD
Dim xSql As String
Dim xTemp() As String

Dim xFilelNoWk As String

On Error GoTo Error_Proc
    
    
    afArrayToDB = False
        
    xRow = cGetArrayCount2(agstrCsvData)

    apstrSysDate = Format(Now, "yyyy/mm/dd hh:nn:ss")
    
    xMenuDelFlg = True    '初期化 Split(strVal, ",")
    xFilelNoWk = Left(pFile, 11)
    If IsNumeric(xFilelNoWk) And Len(xFilelNoWk) = 11 Then
    '**********************************　企業ＣＤ　と　店舗ＣＤ　格納　　始
        aglogKigyo = Mid(xFilelNoWk, 1, 7)
        aglogTenpo = Right(xFilelNoWk, 4)
        
        SV_KIGYO = Mid(aglogKigyo, 4, 4) 'ファイル名についていた企業コードを格納
        SV_TENPO = aglogTenpo  'ファイル名についていた店舗コードを格納
         
        xSql = "SELECT ASPIT企業CD, ASPIT店舗CD "
        xSql = xSql & " , ﾒﾆｭｰCD取得元区分, ｻｰﾊﾞ優先ﾌﾗｸﾞ, ｻｰﾊﾞ優先ﾌﾗｸﾞ_ﾒﾆｭｰ体系"
        xSql = xSql & " , 時間別取込ﾌﾗｸﾞ, ﾒﾆｭｰ別取込ﾌﾗｸﾞ"
        xSql = xSql & " , 支払明細取込ﾌﾗｸﾞ, 取消明細取込ﾌﾗｸﾞ, 新税種類開始日"
        xSql = xSql & " FROM M_ｼｽﾃﾑ連携企業変換 WITH(NOLOCK) "
        xSql = xSql & " INNER JOIN M_売上ﾃﾞｰﾀ取込管理_付加情報 WITH(NOLOCK) "
        xSql = xSql & "    ON M_ｼｽﾃﾑ連携企業変換.ASPIT企業CD = M_売上ﾃﾞｰﾀ取込管理_付加情報.企業CD "
        xSql = xSql & "   AND M_ｼｽﾃﾑ連携企業変換.ASPIT店舗CD = M_売上ﾃﾞｰﾀ取込管理_付加情報.店舗CD "
        xSql = xSql & "   AND M_売上ﾃﾞｰﾀ取込管理_付加情報.POS種別 = " & P_CON_POSTYPE_CXD
        
        xSql = xSql & " WHERE M_ｼｽﾃﾑ連携企業変換.企業CD=" & aglogKigyo
        xSql = xSql & " AND M_ｼｽﾃﾑ連携企業変換.店舗CD=" & aglogTenpo
    
        Select Case cDaoSel2Mem(xSql, xTemp())  'ﾃﾞｰﾀ取得
        Case SQL_SUCCESS
            aglogKigyo = xTemp(0, 0)
            aglogTenpo = xTemp(1, 0)
            aglngMenuCdShutokumoto = xTemp(2, 0)
            aglngServerPriority = xTemp(3, 0)
            aglngServerPriorityMenuTaikei = xTemp(4, 0)
            agarrTorikomiFlag(P_CON_IDX_TORIOKMIFLAG_JIKANBETSU) = xTemp(5, 0)
            agarrTorikomiFlag(P_CON_IDX_TORIOKMIFLAG_MENUBETSU) = xTemp(6, 0)
            agarrTorikomiFlag(P_CON_IDX_TORIKOMIFLAG_SHIHARAIMEISAI) = xTemp(7, 0)
            agarrTorikomiFlag(P_CON_IDX_TORIKOMIFLAG_TORIKESHIMEISAI) = xTemp(8, 0)
            apstrNewTaxTypeStartDate = xTemp(9, 0)
            
            Call csPutLog("afArrayToDB", "ﾒﾆｭｰCD取得元、ｻｰﾊﾞ優先ﾌﾗｸﾞ、ｻｰﾊﾞ優先ﾌﾗｸﾞ_ﾒﾆｭｰ体系：" & _
                                         aglngMenuCdShutokumoto & "," & aglngServerPriority & "," & aglngServerPriorityMenuTaikei, "gap770", CInt(agLogFlg))
            Call csPutLog("afArrayToDB", "取込ﾌﾗｸﾞ設定（時間、ﾒﾆｭｰ、支払明細、取消明細）：" & _
                                         agarrTorikomiFlag(P_CON_IDX_TORIOKMIFLAG_JIKANBETSU) & "," & _
                                         agarrTorikomiFlag(P_CON_IDX_TORIOKMIFLAG_MENUBETSU) & "," & _
                                         agarrTorikomiFlag(P_CON_IDX_TORIKOMIFLAG_SHIHARAIMEISAI) & "," & _
                                         agarrTorikomiFlag(P_CON_IDX_TORIKOMIFLAG_TORIKESHIMEISAI), "gap770", CInt(agLogFlg))
            
        Case SQL_DATA_NONE
            Call csPutLog("afArrayToDB", "M_ｼｽﾃﾑ連携企業変換設定無:[" & pFile & "] " & " 企業= " & aglogKigyo & " 店舗CD= " & aglogTenpo, "Err_gap770", CInt(agLogFlg))
            afArrayToDB = True
            Exit Function
        Case SQL_NG
            Call csErrorSet(dbErrDescription, agSysError())
            Call csPutLog("afArrayToDB", dbErrDescription, "Err_gap770")
            'apblnEeeor = 1 'ｴﾗｰﾌﾗｸﾞ　コミット＆ﾛｰﾙﾊﾞｯｸ判別用　１＝はﾛｰﾙﾊﾞｯｸ対象
            Exit Function
        End Select

        xSql = "SELECT ASPIT企業CD, ASPIT店舗CD FROM M_ｼｽﾃﾑ連携企業変換 "
        xSql = xSql & " INNER JOIN M_店舗 On  M_店舗.企業CD = M_ｼｽﾃﾑ連携企業変換.ASPIT企業CD and M_ｼｽﾃﾑ連携企業変換.ASPIT店舗CD = M_店舗.店舗CD "
        xSql = xSql & " Where M_システム連携企業変換.ASPIT企業CD = " & aglogKigyo
        xSql = xSql & " AND M_ｼｽﾃﾑ連携企業変換.ASPIT店舗CD=" & aglogTenpo
    
        Select Case cDaoSel2Mem(xSql, xTemp())  'ﾃﾞｰﾀ取得
        Case SQL_SUCCESS
            aglogKigyo = xTemp(0, 0)
            aglogTenpo = xTemp(1, 0)
            
        Case SQL_DATA_NONE
            Call csPutLog("afArrayToDB", "M_店舗設定無:[" & pFile & "] " & " 企業= " & aglogKigyo & " 店舗CD= " & aglogTenpo, "Err_gap770", CInt(agLogFlg))
            afArrayToDB = True
            Exit Function
        Case SQL_NG
            Call csErrorSet(dbErrDescription, agSysError())
            Call csPutLog("afArrayToDB", dbErrDescription, "Err_gap770")
            'apblnEeeor = 1 'ｴﾗｰﾌﾗｸﾞ　コミット＆ﾛｰﾙﾊﾞｯｸ判別用　１＝はﾛｰﾙﾊﾞｯｸ対象
            Exit Function
        End Select
   
   '**********************************　企業ＣＤ　と　店舗ＣＤ　格納　　終
    End If
    
    apintJikantaiKbn = 1
    
    
    'ﾃﾞﾊﾞｯｸ用
    Call csPutLog("afArrayToDB", "ﾃﾞｰﾀ処理:企業[" & aglogKigyo & "] 店舗[" & aglogTenpo & "]", "gap770", CInt(agLogFlg))
    
    xTempArray = Split(agstrCsvData(xIdx), ",")
    
    '売上日
    xUriageDate = Left(xTempArray(CON_URIDATE), 4) & "/" & Mid(xTempArray(CON_URIDATE), 5, 2) & "/" & Right(xTempArray(CON_URIDATE), 2)
    '更新日付
    xDateTime = Format(Now(), "yyyy/mm/dd") & " " & Format(Now(), "HH:MM:SS")


'ERR_Chk_Flg = 0 正常処理 : 7 = エラー発生時
'8=AK_履歴に同一日、同じ売上が存在する :9=SSZ0011ファイル無しエラー

    If ERR_Chk_Flg = 0 Then

        Select Case Mid(pFile, 12, 6)

            Case CON_URIAGE
            '日別売上 ▲　'SSZ0011
            
                xRet = afChk_UriYmd(xTempArray(), xRow) 'AK_履歴との取込履歴チェック
                    
                '結果による対象の設定と、POS取込結果Fへの設定値を保持
                Select Case xRet
                    Case "ERR"
                        ERR_Chk_Flg = 8
                        apInsAK = True
                        apdicTorikomiKekka.Add "取込結果", 8
                    
                    Case "OK"
                        apInsAK = False
                        apdicTorikomiKekka.Add "取込結果", 1
                    
                    Case Else   'ERR_AK
                        apInsAK = True
                        apdicTorikomiKekka.Add "取込結果", 2
                    
                End Select
                
                'L_POS取込結果F用データ取得（キー値はDBの項目名を基準とする）
                apdicTorikomiKekka.Add "企業CD", aglogKigyo
                apdicTorikomiKekka.Add "店舗CD", aglogTenpo
                apdicTorikomiKekka.Add "売上日", xUriageDate
                apdicTorikomiKekka.Add "取込日時", apstrSysDate     '※xDateTimeは他も使ってないので使わない
            
                '税種類設定の取得
                If xUriageDate < agstrReduceTaxRateStartDate Then
                    '軽減税率対応前の取込処理
                Else
                    '軽減税率対応の取込処理
                    Call csPutLog("afArrayToDB", "▼▼▼ 軽減税率対応後の処理 ▼▼▼", "gap770", CInt(agLogFlg))
                    xSql = ""
                    xSql = xSql & " SELECT TOP 4"
                    xSql = xSql & "   店舗CD "
                    xSql = xSql & "  ,税種類CD "
                    xSql = xSql & "  ,CASE WHEN '" & xUriageDate & "' < '" & apstrNewTaxTypeStartDate & "' "
                    xSql = xSql & "        THEN 消費税区分 "
                    xSql = xSql & "        ELSE 新消費税区分 "
                    xSql = xSql & "   END AS 消費税区分 "
                    xSql = xSql & "  ,CASE WHEN '" & xUriageDate & "' < '" & apstrNewTaxTypeStartDate & "' "
                    xSql = xSql & "        THEN 消費税率区分 "
                    xSql = xSql & "        ELSE 新消費税率区分 "
                    xSql = xSql & "   END AS 消費税率区分 "
                    xSql = xSql & " FROM M_売上ﾃﾞｰﾀ取込_税種類設定 WITH (NOLOCK) "
                    xSql = xSql & " WHERE 企業CD = " & aglogKigyo
                    xSql = xSql & "   AND 店舗CD IN (0," & aglogTenpo & ") "
                    xSql = xSql & "   AND POS種別 = " & P_CON_POSTYPE_CXD
                    xSql = xSql & " ORDER BY 店舗CD DESC, 税種類CD "
                    Select Case cDaoSel2Mem(xSql, xTemp())  'ﾃﾞｰﾀ取得
                    Case SQL_SUCCESS
                        '税種類取得検証
                        Dim xCount As Integer
                        Dim xTenpoCode As Integer
                        
                        If UBound(xTemp, 2) < 3 Then
                            '設定が4件ない場合、エラー
                            Call csPutLog("afArrayToDB", "M_売上ﾃﾞｰﾀ取込_税種類設定取得エラー（税種類CD不足）", "Err_gap770")
                            GoTo Error_Proc
                        End If
                        
                        xTenpoCode = xTemp(0, 0)    '一行目の店舗CD
                        For xCount = 1 To UBound(xTemp, 2)
                            If xTenpoCode <> CDbl(xTemp(0, xCount)) Then
                                '店舗ごとに4件登録されていない
                                Call csPutLog("afArrayToDB", "M_売上ﾃﾞｰﾀ取込_税種類設定取得エラー（店舗毎税種類CD不足）", "Err_gap770")
                                GoTo Error_Proc
                            End If
                        Next
                        
                        Call csPutLog("afArrayToDB", "M_売上ﾃﾞｰﾀ取込_税種類設定取得成功", "gap770", CInt(agLogFlg))
                        '税種類CD：1
                        apintTaxTable(P_CON_TAX_TABLE_IDX, 0) = xTemp(1, 0)
                        apintTaxTable(P_CON_TAX_TABLE_TAX, 0) = xTemp(2, 0)
                        apintTaxTable(P_CON_TAX_TABLE_TAX_RATE, 0) = xTemp(3, 0)
                        '税種類CD：2
                        apintTaxTable(P_CON_TAX_TABLE_IDX, 1) = xTemp(1, 1)
                        apintTaxTable(P_CON_TAX_TABLE_TAX, 1) = xTemp(2, 1)
                        apintTaxTable(P_CON_TAX_TABLE_TAX_RATE, 1) = xTemp(3, 1)
                        '税種類CD：3
                        apintTaxTable(P_CON_TAX_TABLE_IDX, 2) = xTemp(1, 2)
                        apintTaxTable(P_CON_TAX_TABLE_TAX, 2) = xTemp(2, 2)
                        apintTaxTable(P_CON_TAX_TABLE_TAX_RATE, 2) = xTemp(3, 2)
                        '税種類CD：4
                        apintTaxTable(P_CON_TAX_TABLE_IDX, 3) = xTemp(1, 3)
                        apintTaxTable(P_CON_TAX_TABLE_TAX, 3) = xTemp(2, 3)
                        apintTaxTable(P_CON_TAX_TABLE_TAX_RATE, 3) = xTemp(3, 3)
            
                        '設定あり
                        apblnExistTaxTable = True
            
                    Case SQL_DATA_NONE
                        Call csPutLog("afArrayToDB", "M_売上ﾃﾞｰﾀ取込_税種類設定取得（既定値）", "gap770", CInt(agLogFlg))
                        '-- 税種類の既定値をセット
                        '税種類CD：1
                        apintTaxTable(P_CON_TAX_TABLE_IDX, 0) = TAX_TABLE_IDX_FIRST
                        apintTaxTable(P_CON_TAX_TABLE_TAX, 0) = TAX_TABLE_TAX_UTIZEI
                        apintTaxTable(P_CON_TAX_TABLE_TAX_RATE, 0) = TAX_TABLE_TAX_RATE_STANDARD
                        '税種類CD：2
                        apintTaxTable(P_CON_TAX_TABLE_IDX, 1) = TAX_TABLE_IDX_SECOND
                        apintTaxTable(P_CON_TAX_TABLE_TAX, 1) = TAX_TABLE_TAX_SOTOZEI
                        apintTaxTable(P_CON_TAX_TABLE_TAX_RATE, 1) = TAX_TABLE_TAX_RATE_STANDARD
                        '税種類CD：3
                        apintTaxTable(P_CON_TAX_TABLE_IDX, 2) = TAX_TABLE_IDX_THIRD
                        apintTaxTable(P_CON_TAX_TABLE_TAX, 2) = TAX_TABLE_TAX_UTIZEI
                        apintTaxTable(P_CON_TAX_TABLE_TAX_RATE, 2) = TAX_TABLE_TAX_RATE_REDUCE
                        '税種類CD：4
                        apintTaxTable(P_CON_TAX_TABLE_IDX, 3) = TAX_TABLE_IDX_FOURTH
                        apintTaxTable(P_CON_TAX_TABLE_TAX, 3) = TAX_TABLE_TAX_SOTOZEI
                        apintTaxTable(P_CON_TAX_TABLE_TAX_RATE, 3) = TAX_TABLE_TAX_RATE_REDUCE
                        
                        '設定なし
                        apblnExistTaxTable = False
                        
                    Case SQL_NG
                        Call csPutLog("afArrayToDB", "M_売上ﾃﾞｰﾀ取込_税種類設定取得エラー", "Err_gap770")
                        GoTo Error_Proc
                    End Select
                End If
            
            
                'ERR_Chk_Flgを再設定しているため、売上データ作成実施の判断は当該フラグ値も再度参照する
                If ERR_Chk_Flg = 0 Then
                    xMenuDelFlg = True    '初期化
                    '日別売上F登録
                    If Not (afInsWKUriage(xDateTime, xUriageDate, xTempArray(), xRow)) Then
                        GoTo Error_Proc
                    End If
                    '日別売上F2登録
                    If Not (afInsWKUriage2(xDateTime, xUriageDate, xTempArray(), xRow)) Then
                        GoTo Error_Proc
                    End If
                    
                    apstrTOUriageDate = xUriageDate     '日別売上の売上日を取消ﾚｼｰﾄ処理用に取得
                End If
                
                'L_POS取込結果Fの作成
                If Not (afInsPosTorikomiKekkaF()) Then
                    GoTo Error_Proc
                End If

            Case CON_URIMEI 'SSZ0011 と　SSZ0012　が存在した時、もしくはSSZ0012　のみ存在した時の処理
            '日別支払▲
                xMenuDelFlg = True    '初期化
                '支払明細処理の中で「日別売上」の更新も行っているので、取込ﾌﾗｸﾞによる実施有無判定は行わない
                If Not (afInsWKShiharai(xDateTime, xUriageDate, xTempArray(), xRow)) Then
                    GoTo Error_Proc
                End If
                
            Case CON_MENU
            'ﾒﾆｭｰ別売上
                If agarrTorikomiFlag(P_CON_IDX_TORIOKMIFLAG_MENUBETSU) = 1 Then
                    If Not (afInsWKMenu(xDateTime, xUriageDate, xTempArray(), xMenuDelFlg, xRow)) Then
                        GoTo Error_Proc
                    End If
                    xMenuDelFlg = False   '削除なし
                Else
                    Call csPutLog("afArrayToDB", "取込ﾌﾗｸﾞ設定により、スキップ：ﾒﾆｭｰ別売上", "gap770", CInt(agLogFlg))
                End If
            Case CON_JIKAN
            '時間帯別売上
                If agarrTorikomiFlag(P_CON_IDX_TORIOKMIFLAG_JIKANBETSU) = 1 Then
                    If Not (afInsWKJikan(xDateTime, xUriageDate, xTempArray(), xRow)) Then
                        GoTo Error_Proc
                    End If
                Else
                    Call csPutLog("afArrayToDB", "取込ﾌﾗｸﾞ設定により、スキップ：時間別売上", "gap770", CInt(agLogFlg))
                End If

            Case CON_RECEIPTH
            '取消ﾚｼｰﾄHF
                If agarrTorikomiFlag(P_CON_IDX_TORIKOMIFLAG_TORIKESHIMEISAI) = 1 Then
                    If apstrTOUriageDate <> "" Then
                        If Not (afInsWKReceiptH(xDateTime, apstrTOUriageDate, xTempArray(), xRow)) Then
                            GoTo Error_Proc
                        End If
                        apblnHFExistFlg = 1     '取消ﾚｼｰﾄHF情報あり
                    End If
                Else
                    Call csPutLog("afArrayToDB", "取込ﾌﾗｸﾞ設定により、スキップ：取消明細", "gap770", CInt(agLogFlg))
                End If
            Case CON_RECEIPTM
            '取消ﾚｼｰﾄMF
                If agarrTorikomiFlag(P_CON_IDX_TORIKOMIFLAG_TORIKESHIMEISAI) = 1 Then
                    If apstrTOUriageDate <> "" Then
                        If Not (afInsWKReceiptM(xDateTime, apstrTOUriageDate, xTempArray(), xRow)) Then
                            GoTo Error_Proc
                        End If
                        apblnMFExistFlg = 1     '取消ﾚｼｰﾄMF情報あり
                    End If
                Else
                    Call csPutLog("afArrayToDB", "取込ﾌﾗｸﾞ設定により、スキップ：取消明細", "gap770", CInt(agLogFlg))
                End If

        End Select

'2003/02/18 ADD_S ｲﾝﾃﾞﾝﾄ→修正 終了
    End If
'2003/02/18 ADD_E
    
    '取消ﾚｼｰﾄ取込ﾃﾞｰﾀの計算(取消明細合計、不要ﾃﾞｰﾀ削除)
    If apblnHFExistFlg = 1 And apblnMFExistFlg = 1 Then
        If Not (afCalcWKReceiptHM()) Then
            GoTo Error_Proc
        End If
        apblnHFExistFlg = 0
        apblnMFExistFlg = 0
    End If

    afArrayToDB = True

    Exit Function

'☆☆☆　異常処理  ☆☆☆
Error_Proc:
'    MsgBox Err.Description

    adoConn.RollbackTrans   'ﾛｰﾙﾊﾞｯｸ
    If agintNoMstFlg = 0 Then
        agstrDBError = pFile & "：データフォーマットエラー" & " " & xIdx + 1 & "行目"
        Call csErrorSet(agstrDBError, agDatError())     'POS集信ｾﾝﾀｰﾒｰﾙ設定
        apblnEeeor = 1 'ｴﾗｰﾌﾗｸﾞ　コミット＆ﾛｰﾙﾊﾞｯｸ判別用　１＝はﾛｰﾙﾊﾞｯｸ対象
    End If
    
    
    agFmtError = False
    
   
    
    agintNoMstFlg = 0
    apblnEeeor = 1 'ｴﾗｰﾌﾗｸﾞ　コミット＆ﾛｰﾙﾊﾞｯｸ判別用
End Function

Private Function afInsWKShiharai(pDate As String, pUriage As String, _
                               pTempArray() As String, wkxRow As Integer) As Boolean
'************************************************************************
'*  関数名　　: afInsWKShiharai()
'*  機能概要　: 配列 → DB(日別売上支払明細)
'*  引数　　　: pDate:更新日付 pUriage:売上日 pTempArray:詳細ﾃﾞｰﾀ(CSV)
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2009/10/27 Ver 001 新規登録 by 東嶋
'*            : 2010/04/21 Rev 10.4.21 ログ追加 by M.Iiduka
'*            : Rev 17.3.9 ﾚｼﾞ残高の計算から「+入金」と「-出金」の削除 by 力久
'*            : Rev 18.7.20 No.18_031 CXD値引連携(s-852) by 八太
'************************************************************************
Dim xSql As String          'SQL文
Dim xRsw As New Recordset    'ﾚｺｰﾄﾞｾｯﾄ
Dim xResult As Integer      '検索結果
Dim xTemp As String         'Temp

Dim xUriageNendo As Integer '売上年度
Dim xWeekCd As Long         '週CD
Dim xHoliday As Variant     '休日区分
Dim xKigyoInfo() As String  '企業情報
Dim xNebiki(15) As Integer  '値引区分ﾏｽﾀ
Dim xUriage(21) As Integer  '売上区分ﾏｽﾀ xUriage(0)は未使用
Dim xTempAry() As String    'Temp
Dim xIdx As Integer         'ｶｳﾝﾀ
Dim xUpdNebiki(2, 1) As Currency    '割引・値引・販促券
Dim xUpdUriage(4, 1) As Currency    'ｸﾚｼﾞｯﾄ･金券･ｸｰﾎﾟﾝ(釣銭有/無)･掛売り
Dim xModosiKin(0, 1) As Currency    '戻し件数/金額
Dim xTeiseiKin(0, 1) As Currency    '訂正件数/金額
Dim xNyuKin(0, 1) As Currency       '入金件数/金額
Dim xSyuKin(0, 1) As Currency       '出金件数/金額
Dim xUtiZei As Currency             '内税消費税
Dim xJunUriage As Currency          '純売上
Dim xKabusoku As Currency           '過不足
Dim xKbn As Integer                 '区分添え字
Const CON_NYUKIN = 9                '入金開始位置
Const CON_SYUKIN = 23               '出金開始位置
Dim xJyunbi As Currency             '準備金
Dim xZandaka As Currency            'レジ残高
Dim xWkShiharaKIN As Long           '売上区分用
Dim xWkShiharaSUU As Long           '売上区分用
Dim xWkHikaku As Long               '売上区分用
Dim xTori_Kin(97) As Long    '機能コード分の配列
Dim xTori_Suu(97) As Long    '機能コード分の配列

    Dim xSqlWkmeiF 'SQL前半
    Dim xSqlWkmeiT 'SQL後半
    Dim xSqlWkmeiUP 'SQL UPDATE用
    
Dim xTempArrayWK() As String
Dim xIdxWk As Integer

On Error GoTo Err_Proc

    afInsWKShiharai = False
    
    Call csPutLog("afInsWKShiharai", "配列 → DB(日別売上支払明細)", "gap770", CInt(agLogFlg))
    
    For xIdxWk = 0 To wkxRow - 1    '取引キー合計精算Ｆの最後までループ
        xTempArrayWK = Split(agstrCsvData(xIdxWk), ",")
        
        'ファイルについている企業、店舗コードとファイル内の企業、店舗コードが違う場合
        'エラーとして次のレコードを読み込む
        If CDbl(xTempArrayWK(CON_KIGYO)) = SV_KIGYO And _
           CDbl(xTempArrayWK(CON_TENPO)) = SV_TENPO Then
           
           
                Call csPutLog("afInsWKShiharai", "項目:" & xTempArrayWK(CNI_TORIKEY), "gap770", CInt(agLogFlg))
        
                
                Select Case xTempArrayWK(CNI_TORIKEY)
                
                    Case "0001" '現金
                        xTori_Kin(1) = xTori_Kin(1) + xTempArrayWK(CNI_TORIKIN)
                        xTori_Suu(1) = xTori_Suu(1) + xTempArrayWK(CNI_TORISU)
                        
                    Case "0002" '貸
                        xTori_Kin(2) = xTori_Kin(2) + xTempArrayWK(CNI_TORIKIN)
                        xTori_Suu(2) = xTori_Suu(2) + xTempArrayWK(CNI_TORISU)
                    
                    Case "0003" '券
                        xTori_Kin(3) = xTori_Kin(3) + xTempArrayWK(CNI_TORIKIN)
                        xTori_Suu(3) = xTori_Suu(3) + xTempArrayWK(CNI_TORISU)
                    
                    Case "0004" 'ID
                        xTori_Kin(4) = xTori_Kin(4) + xTempArrayWK(CNI_TORIKIN)
                        xTori_Suu(4) = xTori_Suu(4) + xTempArrayWK(CNI_TORISU)
                    
                    Case "0005" 'クレジット
                        xTori_Kin(5) = xTori_Kin(5) + xTempArrayWK(CNI_TORIKIN)
                        xTori_Suu(5) = xTori_Suu(5) + xTempArrayWK(CNI_TORISU)
                    
                    Case "0006" '仮締め
                    
                        xTori_Kin(6) = xTori_Kin(6) + xTempArrayWK(CNI_TORIKIN)
                        xTori_Suu(6) = xTori_Suu(6) + xTempArrayWK(CNI_TORISU)
                    Case "0019" '釣銭準備
                    
                        xTori_Kin(19) = xTori_Kin(19) + xTempArrayWK(CNI_TORIKIN)
                        xTori_Suu(19) = xTori_Suu(19) + xTempArrayWK(CNI_TORISU)
                    Case "0020" '入金
                    
                        xTori_Kin(20) = xTori_Kin(20) + xTempArrayWK(CNI_TORIKIN)
                        xTori_Suu(20) = xTori_Suu(20) + xTempArrayWK(CNI_TORISU)
                    Case "0021" '出金
                    
                        xTori_Kin(21) = xTori_Kin(21) + xTempArrayWK(CNI_TORIKIN)
                        xTori_Suu(21) = xTori_Suu(21) + xTempArrayWK(CNI_TORISU)
                    Case "0022" '回収
                        xTori_Kin(22) = xTori_Kin(22) + xTempArrayWK(CNI_TORIKIN)
                        xTori_Suu(22) = xTori_Suu(22) + xTempArrayWK(CNI_TORISU)
                    
                    Case "0027" '－
                        xTori_Kin(27) = xTori_Kin(27) + xTempArrayWK(CNI_TORIKIN)
                        xTori_Suu(27) = xTori_Suu(27) + xTempArrayWK(CNI_TORISU)
                    
                    Case "0028" '％－
                        xTori_Kin(28) = xTori_Kin(28) + xTempArrayWK(CNI_TORIKIN)
                        xTori_Suu(28) = xTori_Suu(28) + xTempArrayWK(CNI_TORISU)
                        Call csPutLog("afInsWKShiharai", "項目:[％－]の金額" & xTori_Kin(28), "gap770", CInt(agLogFlg))
                    Case "0029" '＋
                        xTori_Kin(29) = xTori_Kin(29) + xTempArrayWK(CNI_TORIKIN)
                        xTori_Suu(29) = xTori_Suu(29) + xTempArrayWK(CNI_TORISU)
                    
                    Case "0030" '％＋
                        xTori_Kin(30) = xTori_Kin(30) + xTempArrayWK(CNI_TORIKIN)
                        xTori_Suu(30) = xTori_Suu(30) + xTempArrayWK(CNI_TORISU)
                    
                    Case "0033" '戻
                        xTori_Kin(33) = xTori_Kin(33) + xTempArrayWK(CNI_TORIKIN)
                        xTori_Suu(33) = xTori_Suu(33) + xTempArrayWK(CNI_TORISU)
                    
                    Case "0034" '訂正
                        xTori_Kin(34) = xTori_Kin(34) + xTempArrayWK(CNI_TORIKIN)
                        xTori_Suu(34) = xTori_Suu(34) + xTempArrayWK(CNI_TORISU)
                    
                    Case "0035" '指定訂正
                        xTori_Kin(35) = xTori_Kin(35) + xTempArrayWK(CNI_TORIKIN)
                        xTori_Suu(35) = xTori_Suu(35) + xTempArrayWK(CNI_TORISU)
                    
                    Case "0038" 'レシート
                        xTori_Kin(38) = xTori_Kin(38) + xTempArrayWK(CNI_TORIKIN)
                        xTori_Suu(38) = xTori_Suu(38) + xTempArrayWK(CNI_TORISU)
                   
                    Case "0041" '＃/替
                        xTori_Kin(41) = xTori_Kin(41) + xTempArrayWK(CNI_TORIKIN)
                        xTori_Suu(41) = xTori_Suu(41) + xTempArrayWK(CNI_TORISU)
                    
                    Case "0042" '替
                        xTori_Kin(42) = xTori_Kin(42) + xTempArrayWK(CNI_TORIKIN)
                        xTori_Suu(42) = xTori_Suu(42) + xTempArrayWK(CNI_TORISU)
                    
                    Case "0061" '在高申請
                        xTori_Kin(61) = xTori_Kin(61) + xTempArrayWK(CNI_TORIKIN)
                        xTori_Suu(61) = xTori_Suu(61) + xTempArrayWK(CNI_TORISU)
                    
                    Case "0091" '新規伝票
                        xTori_Kin(91) = xTori_Kin(91) + xTempArrayWK(CNI_TORIKIN)
                        xTori_Suu(91) = xTori_Suu(91) + xTempArrayWK(CNI_TORISU)
                    
                    Case "0092" '伝票呼び出し
                        xTori_Kin(92) = xTori_Kin(92) + xTempArrayWK(CNI_TORIKIN)
                        xTori_Suu(92) = xTori_Suu(92) + xTempArrayWK(CNI_TORISU)
                    
                    Case "0093" '別々会計
                        xTori_Kin(93) = xTori_Kin(93) + xTempArrayWK(CNI_TORIKIN)
                        xTori_Suu(93) = xTori_Suu(93) + xTempArrayWK(CNI_TORISU)
                    
                    Case "0094" '伝票合算
                        xTori_Kin(94) = xTori_Kin(94) + xTempArrayWK(CNI_TORIKIN)
                        xTori_Suu(94) = xTori_Suu(94) + xTempArrayWK(CNI_TORISU)
                    
                    Case "0147" 'ポイント値引き
                        xTori_Kin(95) = xTori_Kin(95) + xTempArrayWK(CNI_TORIKIN)
                        xTori_Suu(95) = xTori_Suu(95) + xTempArrayWK(CNI_TORISU)
                    
                    Case "1027" '－
                        xTori_Kin(96) = xTori_Kin(96) + xTempArrayWK(CNI_TORIKIN)
                        xTori_Suu(96) = xTori_Suu(96) + xTempArrayWK(CNI_TORISU)
                    
                    Case "1028" '％－
                        xTori_Kin(97) = xTori_Kin(97) + xTempArrayWK(CNI_TORIKIN)
                        xTori_Suu(97) = xTori_Suu(97) + xTempArrayWK(CNI_TORISU)
                    
                    Case Else
                    
                End Select
        Else
                Call csPutLog("afInsWKShiharai", "配列(日別売上支払明細F)ファイル内の企業、店舗CDが一致していません" & _
                "企業CD:" & CDbl(xTempArrayWK(CON_KIGYO)) & " 店舗CD:" & CDbl(xTempArrayWK(CON_TENPO)), "Err_gap770", CInt(agLogFlg))
                Call csErrorSet(agstrDBError, agDatError())     'POS集信ｾﾝﾀｰﾒｰﾙ設定
                'apblnEeeor = 1 'ｴﾗｰﾌﾗｸﾞ　コミット＆ﾛｰﾙﾊﾞｯｸ判別用　１＝はﾛｰﾙﾊﾞｯｸ対象

        End If
        
    Next
        
    'ﾃﾞﾊﾞｯｸ用
    Call csPutLog("afInsWKShiharai", "配列→DB(日別売上支払明細F)", "gap770", CInt(agLogFlg))
    
    '***************** 売上区分振分け　開始 '===区分が無い場合は前の処理にて追加処理を実行
    xSql = " SELECT * FROM M_売上区分 "

    xSql = xSql & "WHERE 企業CD = " & aglogKigyo & " AND 店舗CD = " & aglogTenpo & " " & "AND POS区分 = 3 "
    xRsw.ActiveConnection = adoConn
    xRsw.Source = xSql
    xRsw.CursorType = adOpenKeyset
    xRsw.LockType = adLockOptimistic
    xRsw.Open
    

    If Not xRsw.EOF Then
            xRsw.Close
            Set xRsw = Nothing
   
            xSql = "SELECT * FROM M_売上区分 "
            xSql = xSql & "WHERE 企業CD = " & aglogKigyo & " AND 店舗CD = " & aglogTenpo & " AND POS区分 = 3 ORDER BY 売上区分"
            xRsw.ActiveConnection = adoConn
            xRsw.Source = xSql
            xRsw.CursorType = adOpenForwardOnly
            xRsw.LockType = adLockOptimistic
            xRsw.Open
          
            
            xSqlWkmeiF = ""
            xSqlWkmeiT = ""
            
            xWkShiharaKIN = xTori_Kin(xRsw("売上区分CD"))          '売上区分用
            xWkShiharaSUU = xTori_Suu(xRsw("売上区分CD"))          '売上区分用
            xWkHikaku = xRsw("売上区分CD")
            
            Do Until xRsw.EOF
                
                xRsw.MoveNext
                If xRsw.EOF Then
                    xSqlWkmeiF = xSqlWkmeiF & ",計" & xWkHikaku & "回数,計" & xWkHikaku & "金額"
                    xSqlWkmeiT = xSqlWkmeiT & "," & xWkShiharaSUU & "," & xWkShiharaKIN
            
                    '********* UPDATE用
                    xSqlWkmeiUP = xSqlWkmeiUP & "計" & xWkHikaku & "回数 = " & xWkShiharaSUU & ", "
                    xSqlWkmeiUP = xSqlWkmeiUP & "計" & xWkHikaku & "金額 = " & xWkShiharaKIN & ", "
                   
                    Exit Do
                End If
                
                If xWkHikaku <> xRsw(2) Then
                
                    '********* INSERT用
                    xSqlWkmeiF = xSqlWkmeiF & ",計" & xWkHikaku & "回数,計" & xWkHikaku & "金額"
                    xSqlWkmeiT = xSqlWkmeiT & "," & xWkShiharaSUU & "," & xWkShiharaKIN
            
                    '********* UPDATE用
                    xSqlWkmeiUP = xSqlWkmeiUP & "計" & xWkHikaku & "回数 = " & xWkShiharaSUU & ", "
                    xSqlWkmeiUP = xSqlWkmeiUP & "計" & xWkHikaku & "金額 = " & xWkShiharaKIN & ", "
                    
                    xWkShiharaKIN = xTori_Kin(xRsw("売上区分CD"))
                    xWkShiharaSUU = xTori_Suu(xRsw("売上区分CD"))
                    xWkHikaku = xRsw("売上区分CD")
                    
                Else
                    
                    
                    xWkShiharaKIN = xWkShiharaKIN + xTori_Kin(xRsw("売上区分CD"))
                    xWkShiharaSUU = xWkShiharaSUU + xTori_Suu(xRsw("売上区分CD"))

                End If
            
               
            Loop
            
            xRsw.Close

    Else
        xRsw.Close
        Set xRsw = Nothing
        
    End If
    
    '***************** 売上区分振分け　終了
        
    If agarrTorikomiFlag(P_CON_IDX_TORIKOMIFLAG_SHIHARAIMEISAI) = 1 Then
        '支払明細の取込ﾌﾗｸﾞの設定が「1」の場合のみ、支払明細の処理実施
    
        'ﾃﾞｰﾀ残ﾁｪｯｸ
        If apInsAK = False Then
            xSql = "SELECT * FROM WA_POS日別売上支払明細F "
        Else
            xSql = "SELECT * FROM WAK_POS日別売上支払明細F "
        End If
        xSql = xSql & "WHERE 企業CD = " & aglogKigyo & " AND 店舗CD = " & aglogTenpo & " AND 売上日 = '" & pUriage & "'"
        xRsw.ActiveConnection = adoConn
        xRsw.Source = xSql
        xRsw.CursorType = adOpenForwardOnly
        xRsw.LockType = adLockOptimistic
        xRsw.Open
        
        If xRsw.EOF Then
        'ﾃﾞｰﾀ無の場合Insert
            xRsw.Close
            Set xRsw = Nothing
            '売上日正常の場合はWA_POS日別売上支払明細F、エラーの場合はAK_日別売上支払明細F登録
            If xSqlWkmeiF <> "" Then
    
                If apInsAK = False Then
                    xSql = "INSERT INTO WA_POS日別売上支払明細F ("
                Else
                    'ﾃﾞﾊﾞｯｸ用
                    Call csPutLog("afInsWKShiharai", "保留[" & pUriage & "]", "gap770", CInt(agLogFlg))
                    xSql = "INSERT INTO WAK_POS日別売上支払明細F ("
                End If
                
                xSql = xSql & "企業CD,店舗CD,売上日 "
                xSql = xSql & xSqlWkmeiF
                xSql = xSql & ",ﾕｰｻﾞID,更新日付)"
                
                xSql = xSql & "VALUES(" & aglogKigyo & "," & aglogTenpo & ",'" & pUriage & "'"
                xSql = xSql & xSqlWkmeiT
                xSql = xSql & "," & "'gap770','" & apstrSysDate & "')"
                
                'Call csPutLog("afInsWKShiharai", "売上区分=" & xSql, "gap770", CInt(agLogFlg))
                
                adoConn.Execute xSql
                        
            Else
                Call csPutLog("afInsWKShiharai", "集計対象となる売上区分がありません", "gap770", CInt(agLogFlg))
            End If
        Else
        'ﾃﾞｰﾀ有の場合Update
            If xSqlWkmeiF <> "" Then
       
                If apInsAK = False Then
                    xSql = "UPDATE WA_POS日別売上支払明細F SET "
                Else
                    xSql = "UPDATE WAK_POS日別売上支払明細F SET "
                End If
                
                xSql = xSql & xSqlWkmeiUP
                
                xSql = xSql & "ﾕｰｻﾞID = 'gap770', 更新日付 = '" & apstrSysDate & "' "
                xSql = xSql & "WHERE 企業CD = " & aglogKigyo & " AND 店舗CD = " & aglogTenpo & " AND 売上日 ='" & pUriage & "'"
                
                'Call csPutLog("afInsWKShiharai", "売上区分=" & xSql, "gap770", CInt(agLogFlg))
                
            Else
                Call csPutLog("afInsWKShiharai", "集計対象となる売上区分がありません", "gap770", CInt(agLogFlg))
            End If
            
            
            adoConn.Execute xSql
            xRsw.Close
            Set xRsw = Nothing
        End If
    
    Else
        Call csPutLog("afInsWkShiharai", "取込ﾌﾗｸﾞ設定により、スキップ：支払明細", "gap770", CInt(agLogFlg))
    End If
    
    
    '＊＊＊＊＊＊＊＊＊＊＊＊＊＊＊＊＊＊＊　日別売上に追加
    
    If apInsAK = False Then
        xSql = "SELECT * FROM WA_POS日別売上F "
    Else
        xSql = "SELECT * FROM WAK_POS日別売上F "
    End If
    xSql = xSql & "WHERE 企業CD = " & aglogKigyo & " AND 店舗CD = " & aglogTenpo & " AND 売上日 = '" & pUriage & "'"
    xRsw.ActiveConnection = adoConn
    xRsw.Source = xSql
    xRsw.CursorType = adOpenForwardOnly
    xRsw.LockType = adLockOptimistic
    xRsw.Open
    
    If xRsw.EOF Then
    
        xRsw.Close
        Set xRsw = Nothing
        xSql = "SELECT 企業CD,決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ,週初日,週初曜日 " & _
               "FROM M_企業 WITH (NOLOCK) " & _
               "WHERE 企業CD = " & aglogKigyo
        xResult = cDaoSel2Mem(xSql, xKigyoInfo())      'ﾃﾞｰﾀ取得（戻り値ｾｯﾄ）
        Select Case xResult
        Case SQL_SUCCESS
            '売上年度取得
            xTemp = csGetGetudo(pUriage, CInt(xKigyoInfo(2, 0)), CInt(xKigyoInfo(4, 0)))
            If CInt(xKigyoInfo(2, 0)) <> 99 And CInt(xKigyoInfo(4, 0)) = 0 Then
                xKigyoInfo(3, 0) = xKigyoInfo(3, 0) - 1
            End If
            xUriageNendo = cfGetNendo(xTemp, CInt(xKigyoInfo(1, 0)), CInt(xKigyoInfo(3, 0))) '年度
            '週CD取得
            xWeekCd = cfGetWeekCd(pUriage, CInt(xKigyoInfo(6, 0)), xKigyoInfo(5, 0), CStr(Right("0" & xKigyoInfo(1, 0), 2) & "/" & Right("0" & xKigyoInfo(2, 0), 2)), CInt(xKigyoInfo(3, 0)), CInt(xKigyoInfo(4, 0)))                 '週CD
            'xWeekCd = 1
            '休日区分取得
            xHoliday = ""
            Call cDaoGetData("M_祝祭日", "年月日", "年月日='" & pUriage & "'", xHoliday)
            If xHoliday = "" Then
                Select Case Weekday(pUriage)
                Case 1
                    xHoliday = 2            '休日区分
                Case 7
                    xHoliday = 1
                Case Else
                    xHoliday = 0
                End Select
            Else
                xHoliday = 2
            End If
            'ここまで
        Case SQL_NG
            Call csErrorSet(dbErrDescription, agSysError())
            apblnEeeor = 1 'ｴﾗｰﾌﾗｸﾞ　コミット＆ﾛｰﾙﾊﾞｯｸ判別用　１＝はﾛｰﾙﾊﾞｯｸ対象
            Exit Function
        Case SQL_DATA_NONE
            agstrDBError = "企業CD(" & aglogKigyo & ")はマスタに存在しません"
            Call csPutLog("afInsWKUriage", agstrDBError, "Err_gap770")
            Call csErrorSet(agstrDBError, agDatError())     'POS集信ｾﾝﾀｰﾒｰﾙ設定
            apblnEeeor = 1 'ｴﾗｰﾌﾗｸﾞ　コミット＆ﾛｰﾙﾊﾞｯｸ判別用　１＝はﾛｰﾙﾊﾞｯｸ対象
            agintNoMstFlg = 1
            Exit Function
        End Select
        
        
        
        
        '売上日正常の場合はWA_POS日別売上F、エラーの場合はAK_日別売上F登録
        If apInsAK = False Then
            xSql = "INSERT INTO WA_POS日別売上F ("
        Else
            'ﾃﾞﾊﾞｯｸ用
            Call csPutLog("afInsWKShiharai →　uriage", "保留[" & pUriage & "]", "gap770", CInt(agLogFlg))
            xSql = "INSERT INTO WAK_POS日別売上F ("
        End If
        xSql = xSql & "企業CD, 店舗CD, 売上日, 売上年度, 週CD, 曜日区分, 休日区分, 天候, 割引件数, 割引金額,"
        xSql = xSql & "値引件数, 値引金額, "
        xSql = xSql & "現金売上件数, 現金売上金額, "
        xSql = xSql & "ｸﾚｼﾞｯﾄ売上件数, ｸﾚｼﾞｯﾄ売上金額, 金券売上件数, 金券売上金額, "
        xSql = xSql & " 掛売売上件数, 掛売売上金額, 端数値引件数, 端数値引金額, 訂正件数, "
        xSql = xSql & "訂正金額, 準備金, 入金件数, 入金金額, 出金件数, 出金金額, 返金件数, 返金金額, "
        xSql = xSql & "ﾚｼﾞ残高, 銀行入金額, 釣銭回収額, 過不足, 仕入準備金, 仕入金, 繰越準備金, "
        xSql = xSql & "入金後過不足, "
        xSql = xSql & "ﾕｰｻﾞID, 更新日付 "
        xSql = xSql & " ) "
        
            'xSql = xSql & "計1回数 = " & xTori_Kin(3) & ", "
            'xSql = xSql & "計1金額 = " & xTori_Suu(3) & ", "

        xSql = xSql
        xSql = xSql & "VALUES (" & aglogKigyo  '企業cd
        xSql = xSql & "," & aglogTenpo '店舗cd
        xSql = xSql & ",'" & pUriage '売上日
        xSql = xSql & "'," & xUriageNendo '売上年度
        xSql = xSql & "," & xWeekCd '週CD
        xSql = xSql & "," & Format(pUriage, "w") '曜日区分
        xSql = xSql & "," & xHoliday '休日区分
        xSql = xSql & ",0" '天候
        xSql = xSql & "," & xTori_Suu(28) + xTori_Suu(97)  '割引件数
        xSql = xSql & "," & xTori_Kin(28) + xTori_Kin(97)  '割引金額
        xSql = xSql & "," & xTori_Suu(27) + xTori_Suu(96)  '値引件数
        xSql = xSql & "," & xTori_Kin(27) + xTori_Kin(96)  '値引金額
        xSql = xSql & "," & xTori_Suu(1)  '現金件数
        xSql = xSql & "," & xTori_Kin(1)  '現金金額
        xSql = xSql & "," & xTori_Suu(5) + xTori_Suu(4) 'ｸﾚｼﾞｯﾄ件数
        xSql = xSql & "," & xTori_Kin(5) + xTori_Kin(4) 'ｸﾚｼﾞｯﾄ金額
        xSql = xSql & "," & xTori_Suu(3)  '金券件数
        xSql = xSql & "," & xTori_Kin(3)  '金券金額
        xSql = xSql & "," & xTori_Suu(2)  '掛け件数
        xSql = xSql & "," & xTori_Kin(2)  '掛け金額
        xSql = xSql & ",0"  '端数値引件数
        xSql = xSql & ",0"  '端数値引金額
        xSql = xSql & "," & xTori_Suu(33) + xTori_Suu(34) + xTori_Suu(35)  '訂正件数
        xSql = xSql & "," & xTori_Kin(33) + xTori_Kin(34) + xTori_Kin(35)  '訂正金額
        xSql = xSql & "," & xTori_Kin(19)  '準備金
        xSql = xSql & "," & xTori_Suu(20)  '入金件数
        xSql = xSql & "," & xTori_Kin(20)  '入金金額
        xSql = xSql & "," & xTori_Suu(21)  '出金件数
        xSql = xSql & "," & xTori_Kin(21)  '出金金額
        xSql = xSql & ",0"  '返金件数
        xSql = xSql & ",0"  '返金金額
        xSql = xSql & ",0"   '" & xTori_Kin(20) - xTori_Kin(21) 'レジ残高
        xSql = xSql & ",0"  '" & xTori_Kin(20) - xTori_Kin(21) '銀行入金額
        xSql = xSql & "," & xTori_Kin(22)  '釣銭回収額
        xSql = xSql & ",0"  '過不足
        xSql = xSql & ",0"  '仕入準備金
        xSql = xSql & ",0"  '仕入金
        xSql = xSql & ",0"  '繰越準備金
        xSql = xSql & ",0"  '入金後過不足
        xSql = xSql & "," & "'gap770','" 'ﾕｰｻﾞID
        xSql = xSql & apstrSysDate & "')" '更新日付
        
        adoConn.Execute xSql
    Else
            If apInsAK = False Then
                xSql = "UPDATE WA_POS日別売上F SET "
            Else
                xSql = "UPDATE WAK_POS日別売上F SET "
            End If
                xSql = xSql & "割引件数 = " & xTori_Suu(28) + xTori_Suu(97)
                xSql = xSql & "," & "割引金額 = " & xTori_Kin(28) + xTori_Kin(97)
                xSql = xSql & "," & "値引件数 = " & xTori_Suu(27) + xTori_Suu(96)
                xSql = xSql & "," & "値引金額 = " & xTori_Kin(27) + xTori_Kin(96)
                xSql = xSql & "," & "現金売上件数 = " & xTori_Suu(1)
                xSql = xSql & "," & "現金売上金額 = " & xTori_Kin(1)
                xSql = xSql & "," & "ｸﾚｼﾞｯﾄ売上件数 = " & xTori_Suu(5) + xTori_Suu(4)
                xSql = xSql & "," & "ｸﾚｼﾞｯﾄ売上金額 = " & xTori_Kin(5) + xTori_Kin(4)
                xSql = xSql & "," & "金券売上件数 = " & xTori_Suu(3)
                xSql = xSql & "," & "金券売上金額 = " & xTori_Kin(3)
                xSql = xSql & "," & "掛売売上件数 = " & xTori_Suu(2)
                xSql = xSql & "," & "掛売売上金額 = " & xTori_Kin(2)
                xSql = xSql & "," & "訂正件数 = " & xTori_Suu(33) + xTori_Suu(34) + xTori_Suu(35)
                xSql = xSql & "," & "訂正金額 = " & xTori_Kin(33) + xTori_Kin(34) + xTori_Kin(35)
                xSql = xSql & "," & "準備金 = " & xTori_Kin(19)
                xSql = xSql & "," & "入金件数 = " & xTori_Suu(20)
                xSql = xSql & "," & "入金金額 = " & xTori_Kin(20)
                xSql = xSql & "," & "出金件数 = " & xTori_Suu(21)
                xSql = xSql & "," & "出金金額 = " & xTori_Kin(21)
                xSql = xSql & "," & "ﾚｼﾞ残高 = " & xRsw(49) '49:ﾚｼﾞ残高
                xSql = xSql & "," & "銀行入金額 = 0" '& xRsw(49) + xTori_Kin(20) - xTori_Kin(21) - xTori_Kin(22)
                xSql = xSql & "," & "釣銭回収額 = " & xTori_Kin(22)
                xSql = xSql & "," & "過不足 = " & xRsw(49) - xTori_Kin(19) - xTori_Kin(1) '19:準備金 1:現金金額
                xSql = xSql & "," & "ユーザID = 'gap770', "
                xSql = xSql & "更新日付 = '" & apstrSysDate & "' "
                xSql = xSql & "WHERE 企業CD = " & aglogKigyo & " AND 店舗CD = " & aglogTenpo & " AND 売上日 = '" & pUriage & "'"

             adoConn.Execute xSql
        xRsw.Close
        Set xRsw = Nothing
    End If

    afInsWKShiharai = True
    
Exit Function
Err_Proc:

    Call csPutLog("afInsWKShiharai", Err.Description & "[SQL]:" & xSql, "Err_gap770")
    
    ERR_Chk_Flg = 7 'エラー　afArrayToDB　内エラー処理
    apblnEeeor = 1 'ｴﾗｰﾌﾗｸﾞ　コミット＆ﾛｰﾙﾊﾞｯｸ判別用
    
End Function

Private Function afInsWKUriage(pDate As String, pUriage As String, _
                               pTempArray() As String, wkxRow As Integer) As Boolean
'************************************************************************
'*  関数名　　: afInsWKUriage()
'*  機能概要　: 配列 → DB(日別売上)
'*  引数　　　: pDate:更新日付 pUriage:売上日 pTempArray:詳細ﾃﾞｰﾀ(CSV)
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2002/06/20 Ver 001 新規登録 by 山村
'*  　　　　　: 2004/05/04 Ver 002 休日区分セット：バグ対応 by toho大森
'*  　　　　　: 2009/09/07 Ver 001 新規作成　　BY 東嶋
'*  　　　　　: Rev 12.6.13　　    金種取込みのバグ対応　by 土井
'*            : Rev 17.3.9 ﾚｼﾞ残高の計算から「+入金」と「-出金」の削除 by 力久
'*            : Rev 18.7.20 No.18_031 CXD値引連携(s-852) by 八太
'************************************************************************
Dim xSql As String          'SQL文
Dim xRs As New Recordset    'ﾚｺｰﾄﾞｾｯﾄ
Dim xResult As Integer      '検索結果
Dim xTemp As String         'Temp
Dim xUriageNendo As Integer '売上年度
Dim xWeekCd As Long         '週CD
Dim xHoliday As Variant     '休日区分
Dim xKigyoInfo() As String  '企業情報
Dim xNebiki(15) As Integer  '値引区分ﾏｽﾀ
Dim xUriage(21) As Integer  '売上区分ﾏｽﾀ xUriage(0)は未使用
Dim xTempAry() As String    'Temp
Dim xIdx As Integer         'ｶｳﾝﾀ
Dim xUpdNebiki(2, 1) As Currency    '割引・値引・販促券
Dim xUpdUriage(4, 1) As Currency    'ｸﾚｼﾞｯﾄ･金券･ｸｰﾎﾟﾝ(釣銭有/無)･掛売り
Dim xModosiKin(0, 1) As Currency    '戻し件数/金額
Dim xTeiseiKin(0, 1) As Currency    '訂正件数/金額
Dim xNyuKin(0, 1) As Currency       '入金件数/金額
Dim xSyuKin(0, 1) As Currency       '出金件数/金額
Dim xUtiZei As Currency             '内税消費税
Dim xJunUriage As Currency          '純売上
Dim xKabusoku As Currency           '過不足
Dim xKbn As Integer                 '区分添え字
Const CON_NYUKIN = 9                '入金開始位置
Const CON_SYUKIN = 23               '出金開始位置
Dim xJyunbi As Currency             '準備金
Dim xZandaka As Currency            'レジ残高

Dim xFlgUriage As Integer           '更新か追加の判定ﾌﾗｸﾞ

Dim xIsReducedTaxRate As Boolean    '軽減税率対応後かどうかの判定ﾌﾗｸﾞ

Dim xSotozeiUriageStandard As Currency  '外税対象売上_標準税率分
Dim xSotozeiUriageReduced As Currency   '外税対象売上_軽減税率分
Dim xUtizeiUriageStandard As Currency   '内税対象売上_標準税率分
Dim xUtizeiUriageReduced As Currency    '内税対象売上_軽減税率分
Dim xTaxStandard As Currency            '消費税_標準税率分
Dim xTaxReduced As Currency             '消費税_軽減税率分
Dim xUtizeiTaxStandard As Currency      '内税消費税_標準税率分
Dim xUtizeiTaxReduced As Currency       '内税消費税_軽減税率分

Dim xAddTargetKingaku As Currency       '登録対象金額
Dim xAddTargetTax As Currency           '登録対象消費税

Dim xTempArrayWK() As String
Dim xIdxWk As Integer
Dim xTori_KoumKin(65) As Long    '項目コード分の配列（金額）
Dim xTori_KoumSuu(65) As Long    '項目コード分の配列（数量）
On Error GoTo Err_Proc

    afInsWKUriage = False

    xFlgUriage = 0 '更新か追加の判定ﾌﾗｸﾞ

    
    'ﾃﾞﾊﾞｯｸ用
    Call csPutLog("afInsWKUriage", "配列→DB(日別売上F)", "gap770", CInt(agLogFlg))

    'ﾃﾞｰﾀ残ﾁｪｯｸ(ﾃﾞｰﾀ有→更新対象とならない,ﾃﾞｰﾀ無→更新対象)
    If cfUriageKbn = False Then
    
    End If
    
    
    If apInsAK = False Then
        xSql = "SELECT * FROM WA_POS日別売上F "
    Else
        xSql = "SELECT * FROM WAK_POS日別売上F "
    End If
    xSql = xSql & "WHERE 企業CD = " & aglogKigyo & " AND 店舗CD = " & aglogTenpo & " AND 売上日 = '" & pUriage & "'"
    xRs.ActiveConnection = adoConn
    xRs.Source = xSql
    xRs.CursorType = adOpenForwardOnly
    xRs.LockType = adLockOptimistic
    xRs.Open
    
    If xRs.EOF Then
        xFlgUriage = 1 '追加
    End If
    
    
   
        xRs.Close
        Set xRs = Nothing
        xSql = "SELECT 企業CD,決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ,週初日,週初曜日 " & _
               "FROM M_企業 WITH (NOLOCK) " & _
               "WHERE 企業CD = " & aglogKigyo
        xResult = cDaoSel2Mem(xSql, xKigyoInfo())      'ﾃﾞｰﾀ取得（戻り値ｾｯﾄ）
        Select Case xResult
        Case SQL_SUCCESS
            '売上年度取得
            xTemp = csGetGetudo(pUriage, CInt(xKigyoInfo(2, 0)), CInt(xKigyoInfo(4, 0)))
            If CInt(xKigyoInfo(2, 0)) <> 99 And CInt(xKigyoInfo(4, 0)) = 0 Then
                xKigyoInfo(3, 0) = xKigyoInfo(3, 0) - 1
            End If
            xUriageNendo = cfGetNendo(xTemp, CInt(xKigyoInfo(1, 0)), CInt(xKigyoInfo(3, 0))) '年度
            '週CD取得
            xWeekCd = cfGetWeekCd(pUriage, CInt(xKigyoInfo(6, 0)), xKigyoInfo(5, 0), CStr(Right("0" & xKigyoInfo(1, 0), 2) & "/" & Right("0" & xKigyoInfo(2, 0), 2)), CInt(xKigyoInfo(3, 0)), CInt(xKigyoInfo(4, 0)))                 '週CD
            'xWeekCd = 1
            '休日区分取得
            xHoliday = ""
            Call cDaoGetData("M_祝祭日", "年月日", "年月日='" & pUriage & "'", xHoliday)
            '休日区分セット：バグ対応
'            If xHoliday = "" Then
'                If Format(pUriage, "w") = 1 Then
'                    xHoliday = 1
'                Else
'                    xHoliday = 0
'                End If
'            Else
'                xHoliday = 1
'            End If
            If xHoliday = "" Then
                Select Case Weekday(pUriage)
                Case 1
                    xHoliday = 2            '休日区分
                Case 7
                    xHoliday = 1
                Case Else
                    xHoliday = 0
                End Select
            Else
                xHoliday = 2
            End If
            'ここまで
        Case SQL_NG
            Call csErrorSet(dbErrDescription, agSysError())
            apblnEeeor = 1 'ｴﾗｰﾌﾗｸﾞ　コミット＆ﾛｰﾙﾊﾞｯｸ判別用　１＝はﾛｰﾙﾊﾞｯｸ対象
            Exit Function
        Case SQL_DATA_NONE
            agstrDBError = "企業CD(" & aglogKigyo & ")はマスタに存在しません"
            Call csPutLog("afInsWKUriage", agstrDBError, "Err_gap770")
            Call csErrorSet(agstrDBError, agDatError())     'POS集信ｾﾝﾀｰﾒｰﾙ設定
            apblnEeeor = 1 'ｴﾗｰﾌﾗｸﾞ　コミット＆ﾛｰﾙﾊﾞｯｸ判別用　１＝はﾛｰﾙﾊﾞｯｸ対象
            agintNoMstFlg = 1
            Exit Function
        End Select
        
        
        For xIdxWk = 0 To wkxRow - 1    '取引キー合計精算Ｆの最後までループ
            xTempArrayWK = Split(agstrCsvData(xIdxWk), ",")
            
            'ファイルについている企業、店舗コードとファイル内の企業、店舗コードが違う場合
            'エラーとして次のレコードを読み込む
            If CDbl(xTempArrayWK(CON_KIGYO)) = SV_KIGYO And _
               CDbl(xTempArrayWK(CON_TENPO)) = SV_TENPO Then
               
                
                If 65 >= CInt(xTempArrayWK(CNI_KOUMOKUCD)) Then  '2009年9月の時点で存在する項目ＣＤは６５なのでそれ以上の数値は読み飛ばす
                    xTori_KoumKin(CDbl(xTempArrayWK(CNI_KOUMOKUCD))) = xTori_KoumKin(CDbl(xTempArrayWK(CNI_KOUMOKUCD))) + CDbl(xTempArrayWK(CNI_KOUMOKKIN))
                    xTori_KoumSuu(CDbl(xTempArrayWK(CNI_KOUMOKUCD))) = xTori_KoumSuu(CDbl(xTempArrayWK(CNI_KOUMOKUCD))) + CDbl(xTempArrayWK(CNI_KOUMOKSUU))
                End If
        
            Else
                Call csPutLog("afInsWKUriage", "配列(日別ﾒﾆｭｰF)ファイル内の企業、店舗CDが一致していません" & _
                "企業CD:" & CDbl(xTempArrayWK(CON_KIGYO)) & " 店舗CD:" & CDbl(xTempArrayWK(CON_TENPO)), "Err_gap770", CInt(agLogFlg))
                Call csErrorSet(agstrDBError, agDatError())     'POS集信ｾﾝﾀｰﾒｰﾙ設定
                'apblnEeeor = 1 'ｴﾗｰﾌﾗｸﾞ　コミット＆ﾛｰﾙﾊﾞｯｸ判別用　１＝はﾛｰﾙﾊﾞｯｸ対象
            
            End If
        
        Next
        
'            Select Case xTempArrayWK(CNI_KOUMOKUCD)
'                Case "00001" '総売上
'                Case "00002" '純売上
'                Case "00003" '現金在高
'                Case "00004" '貸在高
'                Case "00005" '商品券在高
'                Case "00006" 'クレジット在高
'                Case "00007" '他国現金１
'                Case "00008" '他国券１
'                Case "00009" '他国現金２
'                Case "00010" '他国券２
'                Case "00011" '他国現金３
'                Case "00012" '他国券３
'                Case "00013" '他国現金４
'                Case "00014" '他国券４
'                Case "00015" '現金
'                Case "00016" '現金－
'                Case "00017" '現金＋
'                Case "00018" '貸計
'                Case "00019" '貸－
'                Case "00020" '貸＋
'                Case "00021" '商品券系
'                Case "00022" '商品券－
'                Case "00023" '商品権＋
'                Case "00024" 'クレジット計
'                Case "00025" 'クレジット－
'                Case "00026" 'クレジット＋
'                Case "00027" '戻モード
'                Case "00028" '純客
'                Case "00029" '客単価
'                Case "00030" '仮締め合計
'                Case "00031" '値引
'                Case "00032" 'サービス券
'                Case "00033" '戻
'                Case "00034" '万円
'                Case "00035" 'サービス
'                Case "00036" '取引中止
'                Case "00037" '電卓
'                Case "00038" '領収書印紙
'                Case "00039" '領収書
'                Case "00040" '顧客ポイント
'                Case "00041" '内税対象計
'                Case "00042" '内税
'                Case "00043" '内税免税額
'                Case "00044" '外税対象額
'                Case "00045" '外税額
'                Case "00046" '外税免税額
'                Case "00047" '内税対象系２
'                Case "00048" '内税２
'                Case "00049" '内税免税額２
'                Case "00050" '外税対象額２
'                Case "00051" '外税額２
'                Case "00052" '外税免税額２
'                Case "00053" '消費税合計
'                Case "00054" '非課税合計
'                Case "00055" '奉仕料
'                Case "00056" '１万円札
'                Case "00057" '５千円札
'                Case "00058" '２千円札
'                Case "00059" '千円札
'                Case "00060" '５００円玉
'                Case "00061" '１００円玉
'                Case "00062" '５０円玉
'                Case "00063" '１０円玉
'                Case "00064" '５円玉
'                Case "00065" '１円玉
        
        xJyunbi = 0  '準備金
        
        '残高の設定
        If (xTori_KoumKin(15) <> 0) Then
            xZandaka = xTori_KoumKin(15)
        Else
            xZandaka = xTori_KoumKin(3)
        End If
        
        '軽減税率対応後かどうか
        If pUriage < agstrReduceTaxRateStartDate Then
            xIsReducedTaxRate = False
        Else
            xIsReducedTaxRate = True
        End If
    
    
        '登録する金額・消費税の制御
        xSotozeiUriageStandard = 0  '外税対象売上_標準税率分
        xSotozeiUriageReduced = 0   '外税対象売上_軽減税率分
        xUtizeiUriageStandard = 0  '内税対象売上_標準税率分
        xUtizeiUriageReduced = 0   '内税対象売上_軽減税率分
        xTaxStandard = 0           '消費税_標準税率分
        xTaxReduced = 0            '消費税_軽減税率分
        xUtizeiTaxStandard = 0     '内税消費税_標準税率分
        xUtizeiTaxReduced = 0      '内税消費税_軽減税率分
        
        If xIsReducedTaxRate Then
            '軽減税率対応後の場合、登録する値をマスタ設定値によって制御する（対応前の場合NULLで登録）
            For xIdx = 0 To UBound(apintTaxTable, 2)
                
                xAddTargetKingaku = 0
                xAddTargetTax = 0
                
                Select Case apintTaxTable(P_CON_TAX_TABLE_IDX, xIdx)
                    Case TAX_TABLE_IDX_FIRST
                        '税種類CD = 1：内税対象計、内税
                        xAddTargetKingaku = xTori_KoumKin(41)
                        xAddTargetTax = xTori_KoumKin(42)
                    Case TAX_TABLE_IDX_SECOND
                        '税種類CD = 2：外税対象額、外税額
                        xAddTargetKingaku = xTori_KoumKin(44)
                        xAddTargetTax = xTori_KoumKin(45)
                    Case TAX_TABLE_IDX_THIRD
                        '税種類CD = 3: 内税対象計２、内税２
                        xAddTargetKingaku = xTori_KoumKin(47)
                        xAddTargetTax = xTori_KoumKin(48)
                    Case TAX_TABLE_IDX_FOURTH
                        '税種類CD = 4: 外税対象額２、外税額２
                        xAddTargetKingaku = xTori_KoumKin(50)
                        xAddTargetTax = xTori_KoumKin(51)
                End Select
            
                If apintTaxTable(P_CON_TAX_TABLE_TAX, xIdx) = TAX_TABLE_TAX_UTIZEI _
                And apintTaxTable(P_CON_TAX_TABLE_TAX_RATE, xIdx) = TAX_TABLE_TAX_RATE_STANDARD Then
                    '内税対象売上_標準税率分 ／ 消費税_標準税率分 ／ 内税消費税_標準税率分 に加算
                    xUtizeiUriageStandard = xUtizeiUriageStandard + xAddTargetKingaku
                    xTaxStandard = xTaxStandard + xAddTargetTax
                    xUtizeiTaxStandard = xUtizeiTaxStandard + xAddTargetTax
                    
                ElseIf apintTaxTable(P_CON_TAX_TABLE_TAX, xIdx) = TAX_TABLE_TAX_SOTOZEI _
                And apintTaxTable(P_CON_TAX_TABLE_TAX_RATE, xIdx) = TAX_TABLE_TAX_RATE_STANDARD Then
                    '外税対象売上_標準税率分 ／ 消費税_標準税率分 に加算
                    xSotozeiUriageStandard = xSotozeiUriageStandard + xAddTargetKingaku
                    xTaxStandard = xTaxStandard + xAddTargetTax
                    
                ElseIf apintTaxTable(P_CON_TAX_TABLE_TAX, xIdx) = TAX_TABLE_TAX_UTIZEI _
                And apintTaxTable(P_CON_TAX_TABLE_TAX_RATE, xIdx) = TAX_TABLE_TAX_RATE_REDUCE Then
                    '内税対象売上_軽減税率分 ／ 消費税_軽減税率分 ／ 内税消費税_軽減税率分 に加算
                    xUtizeiUriageReduced = xUtizeiUriageReduced + xAddTargetKingaku
                    xTaxReduced = xTaxReduced + xAddTargetTax
                    xUtizeiTaxReduced = xUtizeiTaxReduced + xAddTargetTax
                    
                ElseIf apintTaxTable(P_CON_TAX_TABLE_TAX, xIdx) = TAX_TABLE_TAX_SOTOZEI _
                And apintTaxTable(P_CON_TAX_TABLE_TAX_RATE, xIdx) = TAX_TABLE_TAX_RATE_REDUCE Then
                    '外税対象売上_軽減税率分 ／ 消費税_軽減税率分 に加算
                    xSotozeiUriageReduced = xSotozeiUriageReduced + xAddTargetKingaku
                    xTaxReduced = xTaxReduced + xAddTargetTax
                    
                End If
            Next
        End If
        
    If xFlgUriage = 1 Then
          

        '売上日正常の場合はWA_POS日別売上F、エラーの場合はAK_日別売上F登録
        If apInsAK = False Then
            xSql = "INSERT INTO WA_POS日別売上F ("
        Else
            'ﾃﾞﾊﾞｯｸ用
            Call csPutLog("afInsWKUriage", "保留[" & pUriage & "]", "gap770", CInt(agLogFlg))
            xSql = "INSERT INTO WAK_POS日別売上F ("
        End If
        'xSql = xSql & "企業CD,店舗CD,売上日,売上年度,週CD,曜日区分,休日区分,天候,総売上," & _
               "純売上,内税対象売上,消費税,内税消費税,組数,客数,現金売上件数,現金売上金額," & _
               "訂正件数,訂正金額,準備金,ﾚｼﾞ残高,ﾕｰｻﾞID,更新日付) "
        

        xSql = xSql & "企業CD, 店舗CD, 売上日, 売上年度, 週CD, 曜日区分, 休日区分, 天候, 総売上, "
        xSql = xSql & "販促券件数, 販促券金額, ｻｰﾋﾞｽ料, 純売上, 外税対象売上, "
        xSql = xSql & "内税対象売上, 非課税対象売上, 消費税, 内税消費税, 組数, 客数, "
        xSql = xSql & "端数値引件数, 端数値引金額, 戻し件数, 戻し金額, "
        xSql = xSql & "ﾚｼﾞ残高, 銀行入金額,  過不足, 仕入準備金, 仕入金, 繰越準備金, "
        xSql = xSql & "入金後過不足, "
        xSql = xSql & "金種10000, 金種5000, 金種2000, 金種1000, 金種500, 金種100, 金種50, 金種10, 金種5, 金種1, ﾕｰｻﾞID, 更新日付 "
        
        xSql = xSql & ",外税対象売上_標準税率分, 外税対象売上_軽減税率分 "
        xSql = xSql & ",内税対象売上_標準税率分, 内税対象売上_軽減税率分 "
        xSql = xSql & ",消費税_標準税率分, 消費税_軽減税率分 "
        xSql = xSql & ",内税消費税_標準税率分, 内税消費税_軽減税率分"
        
        xSql = xSql & " ) "

        xSql = xSql
        xSql = xSql & "VALUES (" & aglogKigyo  '企業cd
        xSql = xSql & "," & aglogTenpo '店舗cd
        xSql = xSql & ",'" & pUriage '売上日
        xSql = xSql & "'," & xUriageNendo '売上年度
        xSql = xSql & "," & xWeekCd '週CD
        xSql = xSql & "," & Format(pUriage, "w") '曜日区分
        xSql = xSql & "," & xHoliday '休日区分
        xSql = xSql & ",0" '天候
        If xIsReducedTaxRate Then
            xSql = xSql & "," & xTori_KoumKin(1) - (xUtizeiTaxStandard + xUtizeiTaxReduced) '総売上
        Else
            xSql = xSql & "," & xTori_KoumKin(1) - (xTori_KoumKin(42) + xTori_KoumKin(48))  '総売上
        End If
        xSql = xSql & ",0" '  "," & xTori_KoumSuu(32) '販促券件数
        xSql = xSql & ",0" '  "," & xTori_KoumKin(32) '販促券金額
        xSql = xSql & "," & xTori_KoumKin(55) 'ｻｰﾋﾞｽ料
        xSql = xSql & "," & xTori_KoumKin(2) - xTori_KoumKin(53)  '純売上
        
        If xIsReducedTaxRate Then
            xSql = xSql & "," & xSotozeiUriageStandard + xSotozeiUriageReduced  '外税対象売上
            xSql = xSql & "," & xUtizeiUriageStandard + xUtizeiUriageReduced  '内税対象売上
        Else
            xSql = xSql & "," & xTori_KoumKin(44) + xTori_KoumKin(50)  '外税対象売上
            xSql = xSql & "," & xTori_KoumKin(41) + xTori_KoumKin(47)  '- (xTori_KoumKin(42) + xTori_KoumKin(48)) '内税対象売上
        End If
        
        xSql = xSql & "," & xTori_KoumKin(54) '非課税対象売上
        
        If xIsReducedTaxRate Then
            xSql = xSql & "," & xTaxStandard + xTaxReduced             '消費税
            xSql = xSql & "," & xUtizeiTaxStandard + xUtizeiTaxReduced '内税消費税
        Else
            xSql = xSql & "," & xTori_KoumKin(53)                     '消費税
            xSql = xSql & "," & xTori_KoumKin(42) + xTori_KoumKin(48) '内税消費税
        End If
        
        xSql = xSql & "," & xTori_KoumSuu(2) '組数
        xSql = xSql & "," & xTori_KoumSuu(28) '客数
        xSql = xSql & ",0" '端数値引件数
        xSql = xSql & ",0" '端数値引金額
        xSql = xSql & "," & xTori_KoumSuu(27) '戻し件数
        xSql = xSql & "," & xTori_KoumKin(27) '戻し金額
        xSql = xSql & "," & xZandaka          'レジ残高
        xSql = xSql & ", 0" '& (xTori_KoumKin(3) + xTori_KoumKin(4) + xTori_KoumKin(5) + xTori_KoumKin(6)) '銀行入金額
        xSql = xSql & "," & (xZandaka + xTori_KoumKin(4) + xTori_KoumKin(5) + xTori_KoumKin(6)) '過不足金
        xSql = xSql & ",0" '仕入準備金
        xSql = xSql & ",0" '仕入金
        xSql = xSql & ",0" '繰越準備金
        xSql = xSql & ",0" '入金過不足
        xSql = xSql & "," & xTori_KoumSuu(56) '金種10000
        xSql = xSql & "," & xTori_KoumSuu(57) '金種5000
        xSql = xSql & "," & xTori_KoumSuu(58) '金種2000
        xSql = xSql & "," & xTori_KoumSuu(59) '金種1000
        xSql = xSql & "," & xTori_KoumSuu(60) '金種500
        xSql = xSql & "," & xTori_KoumSuu(61) '金種100
        xSql = xSql & "," & xTori_KoumSuu(62) '金種50
        xSql = xSql & "," & xTori_KoumSuu(63) '金種10
        xSql = xSql & "," & xTori_KoumSuu(64) '金種5
        xSql = xSql & "," & xTori_KoumSuu(65) '金種1
        xSql = xSql & "," & "'gap770'" 'ﾕｰｻﾞID
        xSql = xSql & ",'" & apstrSysDate & "'" '更新日付
        If xIsReducedTaxRate Then
            xSql = xSql & "," & xSotozeiUriageStandard  '外税対象売上_標準税率分
            xSql = xSql & "," & xSotozeiUriageReduced   '外税対象売上_軽減税率分
            xSql = xSql & "," & xUtizeiUriageStandard   '内税対象売上_標準税率分
            xSql = xSql & "," & xUtizeiUriageReduced    '内税対象売上_軽減税率分
            xSql = xSql & "," & xTaxStandard            '消費税_標準税率分
            xSql = xSql & "," & xTaxReduced             '消費税_軽減税率分
            xSql = xSql & "," & xUtizeiTaxStandard      '内税消費税_標準税率分
            xSql = xSql & "," & xUtizeiTaxReduced       '内税消費税_軽減税率分
        Else
            xSql = xSql & ",NULL"
            xSql = xSql & ",NULL"
            xSql = xSql & ",NULL"
            xSql = xSql & ",NULL"
            xSql = xSql & ",NULL"
            xSql = xSql & ",NULL"
            xSql = xSql & ",NULL"
            xSql = xSql & ",NULL"
        End If
        xSql = xSql & ")"
        
        adoConn.Execute xSql
    Else
                
        If apInsAK = False Then
            xSql = "SELECT * FROM WA_POS日別売上F "
        Else
            xSql = "SELECT * FROM WAK_POS日別売上F "
        End If
        xSql = xSql & "WHERE 企業CD = " & aglogKigyo & " AND 店舗CD = " & aglogTenpo & " AND 売上日 = '" & pUriage & "'"
        xRs.ActiveConnection = adoConn
        xRs.Source = xSql
        xRs.CursorType = adOpenForwardOnly
        xRs.LockType = adLockOptimistic
        xRs.Open
    
        If apInsAK = False Then
            xSql = "UPDATE WA_POS日別売上F SET "
        Else
            xSql = "UPDATE WAK_POS日別売上F SET "
        End If
           
        xSql = xSql & " 総売上= " & xTori_KoumKin(1) - (xTori_KoumKin(42) + xTori_KoumKin(48))   '総売上　外税抜き金額なので内税だけ引く
        'xSql = xSql & "," & " 販促券件数= " & xTori_KoumSuu(32)   '販促券件数
        'xSql = xSql & "," & " 販促券金額= " & xTori_KoumKin(32)   '販促券金額
        xSql = xSql & "," & " ｻｰﾋﾞｽ料= " & xTori_KoumKin(55)   'ｻｰﾋﾞｽ料
        xSql = xSql & "," & " 純売上= " & xTori_KoumKin(2) - xTori_KoumKin(53)   '純売上＝税込み金額なので　税を引く
        
        If xIsReducedTaxRate Then
            xSql = xSql & "," & " 外税対象売上= " & xSotozeiUriageStandard + xSotozeiUriageReduced '外税対象売上
            xSql = xSql & "," & " 内税対象売上= " & xUtizeiUriageStandard + xUtizeiUriageReduced '内税対象売上
        Else
            xSql = xSql & "," & " 外税対象売上= " & xTori_KoumKin(44) + xTori_KoumKin(50)    '外税対象売上
            xSql = xSql & "," & " 内税対象売上= " & xTori_KoumKin(41) + xTori_KoumKin(47) '- (xTori_KoumKin(42) + xTori_KoumKin(48))  '内税対象売上　-　内税
        End If
        
        xSql = xSql & "," & " 非課税対象売上= " & xTori_KoumKin(54)   '非課税対象売上
        
        If xIsReducedTaxRate Then
            xSql = xSql & "," & " 消費税= " & xTaxStandard + xTaxReduced                 '消費税
            xSql = xSql & "," & " 内税消費税= " & xUtizeiTaxStandard + xUtizeiTaxReduced '内税消費税
        Else
            xSql = xSql & "," & " 消費税= " & xTori_KoumKin(53)                         '消費税
            xSql = xSql & "," & " 内税消費税= " & xTori_KoumKin(42) + xTori_KoumKin(48) '内税消費税
        End If
        
        xSql = xSql & "," & " 組数= " & xTori_KoumSuu(2)   '組数
        xSql = xSql & "," & " 客数= " & xTori_KoumSuu(28)   '客数
        'xSql = xSql & ",0" '端数値引件数
        'xSql = xSql & ",0" '端数値引金額
        xSql = xSql & "," & " 戻し件数= " & xTori_KoumSuu(27)   '戻し件数
        xSql = xSql & "," & " 戻し金額= " & xTori_KoumKin(27)   '戻し金額
        xSql = xSql & "," & " レジ残高= " & xZandaka 'レジ残高
        xSql = xSql & "," & " 銀行入金額= 0" '& xZandaka - xRs(51) '　51=レジ回収額
        xSql = xSql & "," & " 過不足= " & xZandaka - xRs(42) - xRs(25) '過不足金  42=準備金　 25=現金売上
        'xSql = xSql & ",0" '仕入準備金
        'xSql = xSql & ",0" '仕入金
        'xSql = xSql & ",0" '繰越準備金
        'xSql = xSql & ",0" '入金過不足
        xSql = xSql & "," & " 金種10000= " & xTori_KoumSuu(56)   '金種10000
        xSql = xSql & "," & " 金種5000= " & xTori_KoumSuu(57)   '金種5000
        xSql = xSql & "," & " 金種2000= " & xTori_KoumSuu(58)   '金種2000
        xSql = xSql & "," & " 金種1000= " & xTori_KoumSuu(59)   '金種1000
        xSql = xSql & "," & " 金種500= " & xTori_KoumSuu(60)   '金種500
        xSql = xSql & "," & " 金種100= " & xTori_KoumSuu(61)   '金種100
        xSql = xSql & "," & " 金種50= " & xTori_KoumSuu(62)   '金種50
        xSql = xSql & "," & " 金種10= " & xTori_KoumSuu(63)   '金種10
        xSql = xSql & "," & " 金種5= " & xTori_KoumSuu(64)  '金種5
        xSql = xSql & "," & " 金種1= " & xTori_KoumSuu(65) '金種1
        xSql = xSql & "," & " ユーザID = 'gap770' "
        xSql = xSql & "," & " 更新日付 = '" & apstrSysDate & "' "
        If xIsReducedTaxRate Then
            xSql = xSql & ",外税対象売上_標準税率分 = " & xSotozeiUriageStandard '外税対象売上_標準税率分
            xSql = xSql & ",外税対象売上_軽減税率分 = " & xSotozeiUriageReduced  '外税対象売上_軽減税率分
            xSql = xSql & ",内税対象売上_標準税率分 = " & xUtizeiUriageStandard  '内税対象売上_標準税率分
            xSql = xSql & ",内税対象売上_軽減税率分 = " & xUtizeiUriageReduced   '内税対象売上_軽減税率分
            xSql = xSql & ",消費税_標準税率分 = " & xTaxStandard                 '消費税_標準税率分
            xSql = xSql & ",消費税_軽減税率分 = " & xTaxReduced                  '消費税_軽減税率分
            xSql = xSql & ",内税消費税_標準税率分 = " & xUtizeiTaxStandard       '内税消費税_標準税率分
            xSql = xSql & ",内税消費税_軽減税率分 = " & xUtizeiTaxReduced        '内税消費税_軽減税率分
        End If
        xSql = xSql & "WHERE 企業CD = " & aglogKigyo & " AND 店舗CD = " & aglogTenpo & " AND 売上日 = '" & pUriage & "'"
          
        adoConn.Execute xSql
        xRs.Close
        Set xRs = Nothing
    End If

    afInsWKUriage = True
    
Exit Function
Err_Proc:

    Call csPutLog("afInsWKUriage", Err.Description & "[SQL]:" & xSql, "Err_gap770")
    ERR_Chk_Flg = 7 'エラー　afArrayToDB　内エラー処理
    'apblnEeeor = 1 'ｴﾗｰﾌﾗｸﾞ　コミット＆ﾛｰﾙﾊﾞｯｸ判別用

End Function

Private Function afInsWKUriage2(pDate As String, pUriage As String, _
                               pTempArray() As String, wkxRow As Integer) As Boolean
'************************************************************************
'*  関数名　　: afInsWKUriage2()
'*  機能概要　: 配列 → DB(日別売上F2)
'*  引数　　　: pDate:更新日付 pUriage:売上日 pTempArray:詳細ﾃﾞｰﾀ(CSV)
'*            : wkxRow:読込件数(CSV)
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2016/02/16 Ver 001 新規登録 by T.Toyonaga
'************************************************************************
Dim xSql As String          'SQL文
Dim xRs As New Recordset    'ﾚｺｰﾄﾞｾｯﾄ

Dim xFlgUriage As Integer           '更新か追加の判定ﾌﾗｸﾞ

Dim xTempArrayWK() As String
Dim xIdxWk As Integer
Dim xTori_KoumKin(65) As Long    '項目コード分の配列（金額）
Dim xTori_KoumSuu(65) As Long    '項目コード分の配列（数量）
On Error GoTo Err_Proc

    afInsWKUriage2 = False

    xFlgUriage = 0 '更新か追加の判定ﾌﾗｸﾞ

    'ﾃﾞﾊﾞｯｸ用
    Call csPutLog("afInsWKUriage2", "配列→DB(日別売上F2)", "gap770", CInt(agLogFlg))

    If apInsAK = False Then
        xSql = "SELECT * FROM WA_POS日別売上F2 "
    Else
        xSql = "SELECT * FROM WAK_POS日別売上F2 "
    End If
    xSql = xSql & "WHERE 企業CD = " & aglogKigyo & " AND 店舗CD = " & aglogTenpo & " AND 売上日 = '" & pUriage & "'"
    xRs.ActiveConnection = adoConn
    xRs.Source = xSql
    xRs.CursorType = adOpenForwardOnly
    xRs.LockType = adLockOptimistic
    xRs.Open

    If xRs.EOF Then
        xFlgUriage = 1 '追加
    End If

    xRs.Close
    Set xRs = Nothing

    '＊＊＊＊＊＊＊＊＊＊
    For xIdxWk = 0 To wkxRow - 1    '取引キー合計精算Ｆの最後までループ
        xTempArrayWK = Split(agstrCsvData(xIdxWk), ",")

        'ファイルについている企業、店舗コードとファイル内の企業、店舗コードが違う場合
        'エラーとして次のレコードを読み込む
        If CDbl(xTempArrayWK(CON_KIGYO)) = SV_KIGYO And _
           CDbl(xTempArrayWK(CON_TENPO)) = SV_TENPO Then

            If 65 >= CInt(xTempArrayWK(CNI_KOUMOKUCD)) Then  '2009年9月の時点で存在する項目ＣＤは６５なのでそれ以上の数値は読み飛ばす
                xTori_KoumKin(CDbl(xTempArrayWK(CNI_KOUMOKUCD))) = xTori_KoumKin(CDbl(xTempArrayWK(CNI_KOUMOKUCD))) + CDbl(xTempArrayWK(CNI_KOUMOKKIN))
                xTori_KoumSuu(CDbl(xTempArrayWK(CNI_KOUMOKUCD))) = xTori_KoumSuu(CDbl(xTempArrayWK(CNI_KOUMOKUCD))) + CDbl(xTempArrayWK(CNI_KOUMOKSUU))
            End If

        Else

            Call csPutLog("afInsWKUriage2", "配列(日別売上F2)ファイル内の企業、店舗CDが一致していません" & _
                          "企業CD:" & CDbl(xTempArrayWK(CON_KIGYO)) & " 店舗CD:" & CDbl(xTempArrayWK(CON_TENPO)), "Err_gap770", CInt(agLogFlg))
            Call csErrorSet(agstrDBError, agDatError())     'POS集信ｾﾝﾀｰﾒｰﾙ設定

        End If

    Next

    If xFlgUriage = 1 Then

        '売上日正常の場合はWA_POS日別売上F2、エラーの場合はAK_日別売上F2登録
        If apInsAK = False Then
            xSql = "INSERT INTO WA_POS日別売上F2 ("
        Else
            'ﾃﾞﾊﾞｯｸ用
            Call csPutLog("afInsWKUriage2", "保留[" & pUriage & "]", "gap770", CInt(agLogFlg))
            xSql = "INSERT INTO WAK_POS日別売上F2 ("
        End If

        xSql = xSql & "企業CD"
        xSql = xSql & ", 店舗CD"
        xSql = xSql & ", 売上日"
        xSql = xSql & ", 会計前一括取消件数"
        xSql = xSql & ", 会計前一括取消金額"
        xSql = xSql & ", ﾕｰｻﾞID"
        xSql = xSql & ", 更新日付"
        xSql = xSql & " ) "

        xSql = xSql
        xSql = xSql & "VALUES (" & aglogKigyo       '企業cd
        xSql = xSql & ", " & aglogTenpo             '店舗cd
        xSql = xSql & ", '" & pUriage & "'"         '売上日
        xSql = xSql & ", " & xTori_KoumSuu(36)      '会計前一括取消件数
        xSql = xSql & ", " & xTori_KoumKin(36)      '会計前一括取消金額
        xSql = xSql & ", 'gap770'"                  'ﾕｰｻﾞID
        xSql = xSql & ", '" & apstrSysDate & "')"   '更新日付

        adoConn.Execute xSql
    Else

        If apInsAK = False Then
            xSql = "SELECT * FROM WA_POS日別売上F2 "
        Else
            xSql = "SELECT * FROM WAK_POS日別売上F2 "
        End If
        xSql = xSql & "WHERE 企業CD = " & aglogKigyo & " AND 店舗CD = " & aglogTenpo & " AND 売上日 = '" & pUriage & "'"
        xRs.ActiveConnection = adoConn
        xRs.Source = xSql
        xRs.CursorType = adOpenForwardOnly
        xRs.LockType = adLockOptimistic
        xRs.Open

        If apInsAK = False Then
            xSql = "UPDATE WA_POS日別売上F2 SET "
        Else
            xSql = "UPDATE WAK_POS日別売上F2 SET "
        End If

        xSql = xSql & "会計前一括取消件数 = " & xTori_KoumSuu(36)          '会計前一括取消件数
        xSql = xSql & ", " & "会計前一括取消金額 = " & xTori_KoumKin(36)   '会計前一括取消金額
        xSql = xSql & ", " & "ﾕｰｻﾞID = 'gap770'"
        xSql = xSql & ", " & "更新日付 = '" & apstrSysDate & "'"
        xSql = xSql & " WHERE 企業CD = " & aglogKigyo & " AND 店舗CD = " & aglogTenpo & " AND 売上日 = '" & pUriage & "'"

        adoConn.Execute xSql
        xRs.Close
        Set xRs = Nothing
    End If

    afInsWKUriage2 = True

Exit Function
Err_Proc:

    Call csPutLog("afInsWKUriage2", Err.Description & "[SQL]:" & xSql, "Err_gap770")
    ERR_Chk_Flg = 7 'エラー　afArrayToDB　内エラー処理

End Function

Private Function afInsWKMenu(pDate As String, pUriage As String, _
                               pTempArray() As String, pMenuDelFlg As Boolean, wkxRow As Integer) As Boolean
'************************************************************************
'*  関数名　　: afInsWKMenu()
'*  機能概要　: 配列 → DB(ﾒﾆｭｰ売上)
'*  引数　　　: pDate:更新日付 pUriage:売上日 pTempArray:詳細ﾃﾞｰﾀ(CSV) pMenuDelFlg:削除ﾌﾗｸﾞ
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2009/10/27 Ver 001 新規登録 by 東嶋
'*            : Rev 18.7.20 No.18_031 CXD値引連携(s-852) by 八太
'************************************************************************
Dim xSql As String          'SQL文
Dim xRs As New Recordset    'ﾚｺｰﾄﾞｾｯﾄ
Dim xTempAry() As String    'Temp
Dim xResult As Integer      '検索結果
Dim xIdx As Integer         'ｶｳﾝﾀ
Dim xHh As Integer          '時間
Dim xMm As Integer          '分
Dim xShyo As Integer        '商
Dim xAmari As Integer       '余
Dim xTblNm As String
Dim xFldNm As String
Dim xBmnNm As String
Dim xFrom As String
Dim xCnt As Integer
Dim xstrUseMenuCd As String
Dim XGrpNmStr As String 'ﾒﾆｭｰＣＤから取得したｸﾞﾙｰﾌﾟ名
Dim xBmnNmStr As String 'ﾒﾆｭｰＣＤから取得した部門名
Dim XGrpNmNo As Long     'ﾒﾆｭｰＣＤから取得したｸﾞﾙｰﾌﾟCD
Dim xBmnNmNo As Long     'ﾒﾆｭｰＣＤから取得した部門CD

Dim xSyoriFlg As Integer '更新、追加ﾌﾗｸﾞ

Dim xUrikihonData() As String   '売上基本格納
Dim xTempArrayWK() As String
Dim xIdxWk As Integer
Dim xErrorFlg As Integer

On Error GoTo Err_Proc

    afInsWKMenu = False
    
    'ﾃﾞﾊﾞｯｸ用
    Call csPutLog("afInsWKMenu", "配列→DB(ﾒﾆｭｰ売上)", "gap770", CInt(agLogFlg))

    For xIdxWk = 0 To wkxRow - 1
        xTempArrayWK = Split(agstrCsvData(xIdxWk), ",")
        
        'ファイルについている企業、店舗コードとファイル内の企業、店舗コードが違う場合
        'エラーとして次のレコードを読み込む
        If CDbl(xTempArrayWK(CON_KIGYO)) = SV_KIGYO And _
           CDbl(xTempArrayWK(CON_TENPO)) = SV_TENPO Then

            Set xRs = Nothing
            
            xErrorFlg = 0 'エラーフラグ　エラー時は=1 を入れる E
            
            '使用するﾒﾆｭｰCDを、PLUとスキャニングコード、どちらか判定して取得する
            If aglngMenuCdShutokumoto = 0 Then
                xstrUseMenuCd = xTempArrayWK(CMN_PLUNO)
            Else
                xstrUseMenuCd = xTempArrayWK(CMN_ITEM)
            End If
            If afMenuChkCXD(xstrUseMenuCd) = True Then
                If apInsAK = False Then
                    xSql = "SELECT * FROM WA_POS日別ﾒﾆｭｰF "
                Else
                    xSql = "SELECT * FROM WAK_POS日別ﾒﾆｭｰF "
                End If
        
            Else
            
                If apInsAK = False Then 'エラー対象の場合はエラーメニュに書き込む
                    xSql = "SELECT * FROM WA_POSｴﾗｰ日別ﾒﾆｭｰF "
                Else
                    xSql = "SELECT * FROM WAK_POSｴﾗｰ日別ﾒﾆｭｰF "
                End If
                xstrUseMenuCd = 0 'エラー時はメニューＣＤ　０とする
                xErrorFlg = 1
            
            End If
            XGrpNmStr = "": XGrpNmNo = 0
            xBmnNmStr = "": xBmnNmNo = 0
            '********* 部門、ｸﾞﾙｰﾌﾟ検索
            If aglngServerPriority = 0 Or (aglngServerPriority = 2 And aglngServerPriorityMenuTaikei = 0) Then 'ローカル優先
                xBmnNmStr = xTempArrayWK(9)
                xBmnNmNo = xTempArrayWK(8)
            End If
            
            '**********　部門、ｸﾞﾙｰﾌﾟ取得
            If afMenuBumonChk(xstrUseMenuCd, aglogKigyo, XGrpNmStr, xBmnNmStr, XGrpNmNo, xBmnNmNo) = False Then
            
                Call csPutLog("afInsWKMenu", "ﾒﾆｭｰが存在しないかﾒﾆｭｰに該当する部門、ｸﾞﾙｰﾌﾟが存在しません =" & agstrCsvData(xIdxWk), "gap770", CInt(agLogFlg))
            
            End If
            
            '***************************
            xSql = xSql & " WHERE 企業CD = " & aglogKigyo
            xSql = xSql & "   AND 店舗CD = " & aglogTenpo
            xSql = xSql & "   AND 売上日 = '" & pUriage & "'"
            If xErrorFlg <> 1 Then
                xSql = xSql & " AND ﾒﾆｭｰCD = '" & xstrUseMenuCd & "'"
            Else
                xSql = xSql & " AND ﾒﾆｭｰCD = '0'"
            End If
            
            xRs.ActiveConnection = adoConn
            xRs.Source = xSql
            xRs.CursorType = adOpenForwardOnly
            xRs.LockType = adLockOptimistic
            xRs.Open
            
            If xRs.EOF Then
            '更新対象の場合
                xRs.Close
                Set xRs = Nothing
                '売上日正常の場合はWA_POS日別ﾒﾆｭｰF、エラーの場合はAK_日別ﾒﾆｭｰF登録
                'ﾃﾞﾊﾞｯｸ用
                Call csPutLog("afInsWKMenu(登録)", "ﾒﾆｭｰCD:" & xstrUseMenuCd & " 保留:" & apInsAK, "gap770", CInt(agLogFlg))
                If apInsAK = False Then
                    xSql = "INSERT INTO WA_POS日別ﾒﾆｭｰF ("
                Else
                    xSql = "INSERT INTO WAK_POS日別ﾒﾆｭｰF ("
                End If
                
                If xErrorFlg = 1 Then   'メニューＣＤのエラー時は　エラーのほうに書き込み
                    'ﾃﾞﾊﾞｯｸ用
                    Call csPutLog("afInsWKMenu(ｴﾗｰ登録)", "ﾒﾆｭｰCD:" & xstrUseMenuCd & " 保留:" & apInsAK, "gap770", CInt(agLogFlg))
                    If apInsAK = False Then
                        xSql = "INSERT INTO WA_POSｴﾗｰ日別ﾒﾆｭｰF ("
                    Else
                        xSql = "INSERT INTO WAK_POSｴﾗｰ日別ﾒﾆｭｰF ("
                    End If
                End If
                
                'ﾛｰｶﾙ優先、ｻｰﾊﾞ優先とも入力データを基準に値を設定（ｻｰﾊﾞ優先の場合は後続のストアドで上書きされる項目あり）
                xSql = xSql & "企業CD,店舗CD,売上日,ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,ﾒﾆｭｰ部門CD,ﾒﾆｭｰCD,ﾒﾆｭｰ名称,ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称,ﾒﾆｭｰ部門名称,数量,売価,原価,売価金額,ﾕｰｻﾞID,更新日付) " & _
                              "VALUES (" & aglogKigyo & "," & aglogTenpo & ",'" & pUriage & _
                              "'," & XGrpNmNo & ", " & xBmnNmNo & ",'" & xstrUseMenuCd & "','" & xTempArrayWK(7) & "','" & XGrpNmStr & "','" & xBmnNmStr & "'," & xTempArrayWK(CMN_MAI) & _
                              ",0,0," & xTempArrayWK(CMN_URI) & ",'gap770','" & apstrSysDate & "')"
                
                adoConn.Execute xSql
    
            Else
            '更新対象でない場合
                If xErrorFlg = 1 Then   'メニューＣＤのエラー時は　エラーのほうに書き込み
                    'ﾃﾞﾊﾞｯｸ用
                    Call csPutLog("afInsWKMenu(ｴﾗｰ更新)", "ﾒﾆｭｰCD:" & xstrUseMenuCd & " 保留:" & apInsAK, "gap770", CInt(agLogFlg))
                    If apInsAK = False Then
                        xSql = "UPDATE WA_POSｴﾗｰ日別ﾒﾆｭｰF SET "
                    Else
                        xSql = "UPDATE WAK_POSｴﾗｰ日別ﾒﾆｭｰF SET "
                    End If
                  
                Else
                    'ﾃﾞﾊﾞｯｸ用
                    Call csPutLog("afInsWKMenu(更新)", "ﾒﾆｭｰCD:" & xstrUseMenuCd & " 保留:" & apInsAK, "gap770", CInt(agLogFlg))
                    If apInsAK = False Then
                        xSql = "UPDATE WA_POS日別ﾒﾆｭｰF SET "
                    Else
                        xSql = "UPDATE WAK_POS日別ﾒﾆｭｰF SET "
                    End If
                End If
               
               'ﾛｰｶﾙ優先、ｻｰﾊﾞ優先とも入力データを基準に値を設定（ｻｰﾊﾞ優先の場合は後続のストアドで上書きされる項目あり）
                xSql = xSql & " ﾒﾆｭｰ名称 = '" & xTempArrayWK(7) & "', "
                xSql = xSql & "ﾒﾆｭｰｸﾞﾙｰﾌﾟCD = " & XGrpNmNo & ", "
                xSql = xSql & "ﾒﾆｭｰ部門CD = " & xBmnNmNo & ", "
                xSql = xSql & "ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称 = '" & XGrpNmStr & "', "
                xSql = xSql & "ﾒﾆｭｰ部門名称 = '" & xBmnNmStr & "', "
                
                xSql = xSql & "数量 = " & xRs(9) + xTempArrayWK(CMN_MAI) & ", "
                xSql = xSql & "売価金額 = " & xRs(12) + xTempArrayWK(CMN_URI) & ", "
                xSql = xSql & "ﾕｰｻﾞID = 'gap770', "
                xSql = xSql & "更新日付 = '" & apstrSysDate & "' "
                xSql = xSql & "WHERE 企業CD = " & aglogKigyo & " AND 店舗CD = " & aglogTenpo & " "
                xSql = xSql & "AND 売上日 = '" & pUriage & "'" & " AND ﾒﾆｭｰCD = '" & xstrUseMenuCd & "'"
               
                adoConn.Execute xSql
                xRs.Close
                Set xRs = Nothing
                                
            End If
        Else
        
            Call csPutLog("afInsWKMenu", "配列(日別ﾒﾆｭｰF)ファイル内の企業、店舗CDが一致していません" & _
            "企業CD:" & CDbl(xTempArrayWK(CON_KIGYO)) & " 店舗CD:" & CDbl(xTempArrayWK(CON_TENPO)), "Err_gap770", CInt(agLogFlg))
            Call csErrorSet(agstrDBError, agDatError())     'POS集信ｾﾝﾀｰﾒｰﾙ設定
            'apblnEeeor = 1 'ｴﾗｰﾌﾗｸﾞ　コミット＆ﾛｰﾙﾊﾞｯｸ判別用　１＝はﾛｰﾙﾊﾞｯｸ対象
               
        End If
        
    Next
    
    '「売価」の設定
    If Not apInsAK Then
        xSql = "UPDATE WA_POS日別ﾒﾆｭｰF "
    Else
        xSql = "UPDATE WAK_POS日別ﾒﾆｭｰF "
    End If
    xSql = xSql & "   SET 売価 = CASE WHEN 数量 = 0 THEN 0 "
    xSql = xSql & "                   ELSE 売価金額 / 数量 "
    xSql = xSql & "              END "
    xSql = xSql & " WHERE 企業CD = " & aglogKigyo
    xSql = xSql & "   AND 店舗CD = " & aglogTenpo
    xSql = xSql & "   AND 売上日 = '" & pUriage & "'"
    adoConn.Execute xSql
    
    afInsWKMenu = True
    
Exit Function
    
Err_Proc:

    Call csPutLog("afInsWKMenu", Err.Description & "[SQL]:" & xSql, "Err_gap770")
    ERR_Chk_Flg = 7 'エラー　afArrayToDB　内エラー処理
    apblnEeeor = 1 'ｴﾗｰﾌﾗｸﾞ　コミット＆ﾛｰﾙﾊﾞｯｸ判別用

       
End Function


Private Function afInsWKJikan(pDate As String, pUriage As String, _
                               pTempArray() As String, wkxRow As Integer) As Boolean
'************************************************************************
'*  関数名　　: afInsWKJikan()
'*  機能概要　: 配列 → DB(時間別)
'*  引数　　　: pDate:更新日付 pUriage:売上日 pTempArray:詳細ﾃﾞｰﾀ(CSV)
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2009/10/27 Ver 001 新規登録 by 東嶋
'************************************************************************
Dim xSql As String          'SQL文
Dim xIdx As Integer         'ｶｳﾝﾀ
Dim xHh As Integer          '時間
Dim xMm As Integer          '分
Dim xShyo As Integer        '商
Dim xAmari As Integer       '余
Dim xResult As Integer      '検索結果
Dim xUrikihonData() As String   '検索結果格納配列
Dim xOrJikanKinFlg As Integer
Dim xTempArrayWK() As String
Dim xIdxWk As Long
On Error GoTo Err_Proc

    afInsWKJikan = False
               
    'ﾃﾞﾊﾞｯｸ用
    Call csPutLog("afInsWKJikan", "配列→DB(日別時間売上F)", "gap770", CInt(agLogFlg))
               
    '売上基本／売上業態基本から分析時間単位と出力順0～47を取得
    xSql = " SELECT"
    xSql = xSql & "  IsNull(M_売上業態基本.分析時間単位,M_売上基本.分析時間単位), IsNull(M_売上業態基本.出力順0,M_売上基本.出力順0)"
    For xIdx = 1 To 47
        If apintJikantaiKbn <> 0 Or Not (xIdx Mod 2 = 1) Then
            xSql = xSql & ",IsNull(M_売上業態基本.出力順" & xIdx & ",M_売上基本.出力順" & xIdx & ")"
        End If
    Next
    xSql = xSql & " FROM M_売上基本"
    xSql = xSql & " LEFT JOIN (SELECT M_売上業態基本.* FROM M_売上業態基本 INNER JOIN M_店舗"
    xSql = xSql & "            ON M_売上業態基本.企業CD=M_店舗.企業CD AND M_売上業態基本.業態CD=M_店舗.業態CD"
    xSql = xSql & "            WHERE M_店舗.企業CD= " & aglogKigyo & " AND 店舗CD=" & aglogTenpo & ") M_売上業態基本"
    xSql = xSql & " ON M_売上基本.企業CD=M_売上業態基本.企業CD"
    xSql = xSql & " WHERE M_売上基本.企業CD = " & aglogKigyo
    
    xResult = cDaoSel2Mem(xSql, xUrikihonData())      'ﾃﾞｰﾀ取得（戻り値ｾｯﾄ）
    Select Case xResult
        Case SQL_SUCCESS
            '分析時間単位
            apintJikantaiKbn = xUrikihonData(0, 0)
            
        Case SQL_NG
            Call csErrorSet(dbErrDescription, agSysError())
            Call csPutLog("afInsWKJikan", dbErrDescription, "Err_gap770")
            apblnEeeor = 1 'ｴﾗｰﾌﾗｸﾞ　コミット＆ﾛｰﾙﾊﾞｯｸ判別用　１＝はﾛｰﾙﾊﾞｯｸ対象
            Exit Function
        
        Case SQL_DATA_NONE
            '売上基本ﾏｽﾀが未設定の場合は全ﾃﾞｰﾀを反映する(全時間ﾌﾗｸﾞを立てる)
            If apintJikantaiKbn = 1 Then
            '30分単位
                ReDim Preserve xUrikihonData(48, 0)
            Else
            '1時間単位
                ReDim Preserve xUrikihonData(23, 0)
            End If
            For xIdx = 1 To UBound(xUrikihonData, 1)
                xUrikihonData(xIdx, 0) = 1
            Next
    
    End Select
    
    For xIdxWk = 1 To UBound(xUrikihonData, 1)
    '30分単位なら48回,60分対応なら24回繰り返す

        If CInt(xUrikihonData(xIdxWk, 0)) <> 0 Then
            ' 固定で時間帯設定 30分単位 cint(pTempArray(CTM_Zikan))
            If apintJikantaiKbn = 1 Then
                xHh = (xIdxWk - 1) \ 2
                xAmari = xIdxWk Mod 2
                If xAmari <> 0 Then
                    xMm = 0
                Else
                    xMm = 30
                End If
            Else
                xHh = (xIdxWk - 1) \ 2
                xMm = 0
                xAmari = xIdxWk Mod 2   'insert判断用 １時間単位なので３０分単位を読み飛ばす
            End If
            'ﾃﾞﾊﾞｯｸ用
            Call csPutLog("afInsWKJikan(登録1)", "時間:" & xHh & " 分:" & xMm & " 保留:" & apInsAK, "gap770", CInt(agLogFlg))

            '売上日正常の場合はWA_POS日別時間売上F、エラーの場合はAK_日別時間売上F登録
            '既存データがWA(K)に残存している場合は新規INSERTはせずにそのデータをそのまま使うため、EXISTSで判定
            If Not apInsAK Then
                xSql = "INSERT INTO WA_POS日別時間売上F ("
            Else
                'ﾃﾞﾊﾞｯｸ用
                xSql = "INSERT INTO WAK_POS日別時間売上F ("
            End If
            
            If xAmari = 0 And apintJikantaiKbn = 0 Then
            
            Else
                xSql = xSql & "   企業CD "
                xSql = xSql & "  ,店舗CD "
                xSql = xSql & "  ,売上日 "
                xSql = xSql & "  ,時間 "
                xSql = xSql & "  ,分 "
                xSql = xSql & "  ,O組数 "
                xSql = xSql & "  ,O客数 "
                xSql = xSql & "  ,O金額 "
                xSql = xSql & "  ,S組数 "
                xSql = xSql & "  ,S客数 "
                xSql = xSql & "  ,S金額 "
                xSql = xSql & "  ,ﾕｰｻﾞID "
                xSql = xSql & "  ,更新日付 "
                xSql = xSql & " ) "
                xSql = xSql & " SELECT "
                xSql = xSql & "   " & aglogKigyo
                xSql = xSql & "  ," & aglogTenpo
                xSql = xSql & "  ,'" & pUriage & "'"
                xSql = xSql & "  ," & xHh
                xSql = xSql & "  ," & xMm
                xSql = xSql & "  , 0, 0, 0, 0, 0, 0"
                xSql = xSql & "  ,'gap770'"
                xSql = xSql & "  ,'" & apstrSysDate & "'"
                xSql = xSql & " WHERE "
                xSql = xSql & "   NOT EXISTS ("
                If Not apInsAK Then
                    xSql = xSql & "     SELECT * FROM WA_POS日別時間売上F TBL_EXISTS "
                Else
                    xSql = xSql & "     SELECT * FROM WAK_POS日別時間売上F TBL_EXISTS "
                End If
                xSql = xSql & "     WHERE "
                xSql = xSql & "           TBL_EXISTS.企業CD = " & aglogKigyo
                xSql = xSql & "       AND TBL_EXISTS.店舗CD = " & aglogTenpo
                xSql = xSql & "       AND TBL_EXISTS.売上日 = '" & pUriage & "'"
                xSql = xSql & "       AND TBL_EXISTS.時間   = " & xHh
                xSql = xSql & "       AND TBL_EXISTS.分     = " & xMm
                xSql = xSql & "   ) "
            
                adoConn.Execute xSql
            End If
            
            
        End If
    Next
    
    '************************************
    '入力ファイルの行ごとのループ
    For xIdxWk = 1 To wkxRow
        xTempArrayWK = Split(agstrCsvData(xIdxWk - 1), ",")

        'ファイルについている企業、店舗コードとファイル内の企業、店舗コードが違う場合
        'エラーとして次のレコードを読み込む
        If CDbl(xTempArrayWK(CON_KIGYO)) = SV_KIGYO And _
           CDbl(xTempArrayWK(CON_TENPO)) = SV_TENPO Then
            
            '時間別売上客数、時間別売上枚数、時間別売上額のすべてが0の場合は読み飛ばす
            If CCur(xTempArrayWK(CTM_PERSON)) <> 0 Or CCur(xTempArrayWK(CTM_MAI)) <> 0 Or CCur(xTempArrayWK(CTM_URI)) <> 0 Then
            
                ' 固定で時間帯設定 30分単位 cint(pTempArray(CTM_Zikan))
                If apintJikantaiKbn = 1 Then
                    xHh = (CInt(xTempArrayWK(CTM_Zikan)) - 1) \ 2
                    xAmari = CInt(xTempArrayWK(CTM_Zikan)) Mod 2
                    If xAmari = 1 Then
                        xMm = 0
                    Else
                        xMm = 30
                    End If
                Else
                    xHh = (CInt(xTempArrayWK(CTM_Zikan)) - 1) \ 2
                    xMm = 0
                End If
                            
                'ﾃﾞﾊﾞｯｸ用
                Call csPutLog("afInsWKJikan(更新1)", "時間:" & xHh & " 分:" & xMm & " 保留:" & apInsAK, "gap770", CInt(agLogFlg))
            
                If apInsAK = False Then
                    xSql = "UPDATE WA_POS日別時間売上F SET "
                Else
                    xSql = "UPDATE WAK_POS日別時間売上F SET "
                End If
                xSql = xSql & "O組数 = O組数+" & xTempArrayWK(CTM_PERSON) & ", "
                xSql = xSql & "O客数 = O客数+" & xTempArrayWK(CTM_PERSON) & ", "
                xSql = xSql & "O金額 = O金額+" & xTempArrayWK(CTM_URI) & ", "
                xSql = xSql & "S組数 = S組数+" & xTempArrayWK(CTM_PERSON) & ", "
                xSql = xSql & "S客数 = S客数+" & xTempArrayWK(CTM_PERSON) & ", "
                xSql = xSql & "S金額 = S金額+" & xTempArrayWK(CTM_URI) & ", "
                xSql = xSql & "ユーザID = 'gap770', "
                xSql = xSql & "更新日付 = '" & apstrSysDate & "' "
                xSql = xSql & "WHERE 企業CD = " & aglogKigyo & " AND 店舗CD = " & aglogTenpo & " AND 売上日 = '" & pUriage & "' "
                xSql = xSql & "AND 時間 = " & xHh & " AND 分 = " & xMm
                
                adoConn.Execute xSql
            End If
                        
        Else
            Call csPutLog("afInsWKJikan", "配列(日別時間売上F)ファイル内の企業、店舗CDが一致していません" & _
            "企業CD:" & CDbl(xTempArrayWK(CON_KIGYO)) & " 店舗CD:" & CDbl(xTempArrayWK(CON_TENPO)), "Err_gap770", CInt(agLogFlg))
            Call csErrorSet(agstrDBError, agDatError())     'POS集信ｾﾝﾀｰﾒｰﾙ設定
            apblnEeeor = 1 'ｴﾗｰﾌﾗｸﾞ　コミット＆ﾛｰﾙﾊﾞｯｸ判別用　１＝はﾛｰﾙﾊﾞｯｸ対象
        End If
                        
    Next

    afInsWKJikan = True

Exit Function
Err_Proc:
    Call csPutLog("afInsWKJikan", Err.Description & "[SQL]:" & xSql & " data= " & agstrCsvData(xIdxWk), "Err_gap770")
    ERR_Chk_Flg = 7 'エラー　afArrayToDB　内エラー処理
    apblnEeeor = 1 'ｴﾗｰﾌﾗｸﾞ　コミット＆ﾛｰﾙﾊﾞｯｸ判別用

End Function

Private Function afInsWKReceiptH(pDate As String, pUriage As String, _
                               pTempArray() As String, wkxRow As Integer) As Boolean
'************************************************************************
'*  関数名　　: afInsWKReceiptH()
'*  機能概要　: 配列 → DB(取消ﾚｼｰﾄHF)
'*  引数　　　: pDate:更新日付 pUriage:売上日 pTempArray:詳細ﾃﾞｰﾀ(CSV)
'*            : wkxRow:読込件数(CSV)
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2016/02/09 Ver 001 新規登録 by T.Toyonaga
'************************************************************************
Dim xSql As String              'SQL文
Dim xTempArrayWK() As String    'CSV格納配列
Dim xIdxWk As Long              'ｲﾝﾃﾞｯｸｽ
Dim xKaikeiDate As String       '会計日時
Dim xNumberGuests As Integer    '客数
Dim xTax As Currency            '内税消費税
Dim xOutsideTax As Currency     '外税消費税
Dim xAmountTax1 As Currency     '税額1
Dim xAmountTax2 As Currency     '税額2
Dim xAmountTax3 As Currency     '税額3
Dim xAmountTax4 As Currency     '税額4
Dim xCancelAmount As Currency   '取消金額

Const CTR_H_KIGYO = 1           '会社ｺｰﾄﾞ
Const CTR_H_TENPO = 2           '店舗ｺｰﾄﾞ
Const CTR_H_REGNO = 3           'ﾚｼﾞｽﾀｺｰﾄﾞ
Const CTR_H_KAIDT = 5           'ﾚｼｰﾄ日時
Const CTR_H_RCPNO = 6           'ﾚｼｰﾄ番号
Const CTR_H_SLPNO = 7           '伝票番号
Const CTR_H_TBLNO = 10          'ﾃｰﾌﾞﾙNo
Const CTR_H_CNKBN = 12          '登録区分(0:登録,1:戻,2:ﾚｼﾞﾏｲﾅｽ)
Const CTR_H_CANAM = 14          '合計金額(取消金額)
Const CTR_H_CTAX1 = 16          '税金1
Const CTR_H_CTAX2 = 17          '税金2
Const CTR_H_CTAX3 = 18          '税金3
Const CTR_H_CTAX4 = 19          '税金4
Const CTR_H_TAXT1 = 26          '税種1
Const CTR_H_TAXT2 = 29          '税種2
Const CTR_H_TAXT3 = 32          '税種3
Const CTR_H_TAXT4 = 35          '税種4
Const CTR_H_SERVC = 37          '奉仕料(ｻｰﾋﾞｽ料)
Const CTR_H_DISCT = 39          '丸め金額(端数値引金額)
Const CTR_H_REGCD = 40          '担当者番号
Const CTR_H_REGNM = 41          '担当者名
Const CTR_H_GUNUM = 43          '客数
Const CTR_H_MENU_CANCEL = "0"   'ﾒﾆｭｰ取消
Const CTR_H_CANCEL_NO = 1       '取消無し
Const CTR_H_CANCEL_YES = 2      '会計前一括取消
Const CTR_TAX_IN = "1"          '税種:内税
Const CTR_TAX_OUT = "2"         '税種:外税

On Error GoTo Err_Proc

    afInsWKReceiptH = False

    'ﾃﾞﾊﾞｯｸ用
    Call csPutLog("afInsWKReceiptH", "配列→DB(取消ﾚｼｰﾄHF)", "gap770", CInt(agLogFlg))

    For xIdxWk = 0 To wkxRow - 1
        xTempArrayWK = Split(agstrCsvData(xIdxWk), ",")

        'ファイルについている企業、店舗コードとファイル内の企業、店舗コードが違う場合
        'エラーとして次のレコードを読み込む
        If CDbl(xTempArrayWK(CTR_H_KIGYO)) = SV_KIGYO And _
           CDbl(xTempArrayWK(CTR_H_TENPO)) = SV_TENPO Then

            '会計日時の整形 ﾌｫｰﾏｯﾄ変更
            If Trim(xTempArrayWK(CTR_H_KAIDT)) = "" Then
                xKaikeiDate = ""
            Else
                xKaikeiDate = Left(xTempArrayWK(CTR_H_KAIDT), 4) & "/" & Mid(xTempArrayWK(CTR_H_KAIDT), 5, 2) & "/" & Mid(xTempArrayWK(CTR_H_KAIDT), 7, 2) & " " & _
                              Mid(xTempArrayWK(CTR_H_KAIDT), 9, 2) & ":" & Mid(xTempArrayWK(CTR_H_KAIDT), 11, 2)
            End If

            '客数の計算 登録区分により正負逆転操作
            If CDbl(xTempArrayWK(CTR_H_CNKBN)) = CTR_H_MENU_CANCEL Then
                xNumberGuests = CDbl(xTempArrayWK(CTR_H_GUNUM))
            Else
                xNumberGuests = CDbl(xTempArrayWK(CTR_H_GUNUM)) * (-1)
            End If

            '消費税の計算 税収により外税/内税を判定
            xTax = 0
            xOutsideTax = 0
            '登録区分により正負逆転操作
            If CDbl(xTempArrayWK(CTR_H_CNKBN)) = CTR_H_MENU_CANCEL Then
                xAmountTax1 = CDbl(xTempArrayWK(CTR_H_CTAX1))
                xAmountTax2 = CDbl(xTempArrayWK(CTR_H_CTAX2))
                xAmountTax3 = CDbl(xTempArrayWK(CTR_H_CTAX3))
                xAmountTax4 = CDbl(xTempArrayWK(CTR_H_CTAX4))
            Else
                xAmountTax1 = CDbl(xTempArrayWK(CTR_H_CTAX1)) * (-1)
                xAmountTax2 = CDbl(xTempArrayWK(CTR_H_CTAX2)) * (-1)
                xAmountTax3 = CDbl(xTempArrayWK(CTR_H_CTAX3)) * (-1)
                xAmountTax4 = CDbl(xTempArrayWK(CTR_H_CTAX4)) * (-1)
            End If
            '税金1
            If Trim(xTempArrayWK(CTR_H_TAXT1)) = CTR_TAX_IN Then
                xTax = xTax + xAmountTax1
                xOutsideTax = xOutsideTax + 0
            Else
                xTax = xTax + 0
                xOutsideTax = xOutsideTax + xAmountTax1
            End If
            '税金2
            If Trim(xTempArrayWK(CTR_H_TAXT2)) = CTR_TAX_IN Then
                xTax = xTax + xAmountTax2
                xOutsideTax = xOutsideTax + 0
            Else
                xTax = xTax + 0
                xOutsideTax = xOutsideTax + xAmountTax2
            End If
            '税金3
            If Trim(xTempArrayWK(CTR_H_TAXT3)) = CTR_TAX_IN Then
                xTax = xTax + xAmountTax3
                xOutsideTax = xOutsideTax + 0
            Else
                xTax = xTax + 0
                xOutsideTax = xOutsideTax + xAmountTax3
            End If
            '税金4
            If Trim(xTempArrayWK(CTR_H_TAXT4)) = CTR_TAX_IN Then
                xTax = xTax + xAmountTax4
                xOutsideTax = xOutsideTax + 0
            Else
                xTax = xTax + 0
                xOutsideTax = xOutsideTax + xAmountTax4
            End If

            '取消金額の計算 登録区分により正負逆転操作
            If Trim(xTempArrayWK(CTR_H_CNKBN)) = CTR_H_MENU_CANCEL Then
                xCancelAmount = CDbl(xTempArrayWK(CTR_H_CANAM))
            Else
                xCancelAmount = CDbl(xTempArrayWK(CTR_H_CANAM)) * (-1)
            End If

            '売上日正常の場合はWA_POS取消ﾚｼｰﾄHF、エラーの場合はAK_取消ﾚｼｰﾄHF登録
            If apInsAK = False Then
                xSql = "INSERT INTO WA_POS取消ﾚｼｰﾄHF ( "
            Else
                'ﾃﾞﾊﾞｯｸ用
                Call csPutLog("afInsWKReceiptH →　ReceiptHF", "保留[" & pUriage & "]", "gap770", CInt(agLogFlg))
                xSql = "INSERT INTO WAK_POS取消ﾚｼｰﾄHF ( "
            End If
            xSql = xSql & "企業CD"
            xSql = xSql & ", 店舗CD"
            xSql = xSql & ", 売上日"
            xSql = xSql & ", ﾚｼﾞNo"
            xSql = xSql & ", 会計日時"
            xSql = xSql & ", ﾚｼｰﾄNo"
            xSql = xSql & ", 取消区分"
            xSql = xSql & ", ﾚｼﾞ担当者CD"
            xSql = xSql & ", ﾚｼﾞ担当者名"
            xSql = xSql & ", 伝票No"
            xSql = xSql & ", ﾃｰﾌﾞﾙNo"
            xSql = xSql & ", 客数"
            xSql = xSql & ", ｻｰﾋﾞｽ料"
            xSql = xSql & ", 外税消費税"
            xSql = xSql & ", 内税消費税"
            xSql = xSql & ", 端数値引金額"
            xSql = xSql & ", 取消金額"
            xSql = xSql & ", 取消後合計金額"
            xSql = xSql & ", ﾕｰｻﾞID"
            xSql = xSql & ", 更新日付"
            xSql = xSql & " ) "

            xSql = xSql & "VALUES ( " & aglogKigyo                          '企業cd
            xSql = xSql & ", " & aglogTenpo                                 '店舗cd
            xSql = xSql & ", '" & pUriage & "'"                             '売上日
            xSql = xSql & ", '" & Trim(xTempArrayWK(CTR_H_REGNO)) & "'"     'ﾚｼﾞNo
            xSql = xSql & ", '" & xKaikeiDate & "'"                         '会計日時
            xSql = xSql & ", '" & Trim(xTempArrayWK(CTR_H_RCPNO)) & "'"     'ﾚｼｰﾄNo
            If CDbl(xTempArrayWK(CTR_H_CNKBN)) = CTR_H_MENU_CANCEL Then
                xSql = xSql & ", " & CTR_H_CANCEL_NO                        '取消区分:取消無し
            Else
                xSql = xSql & ", " & CTR_H_CANCEL_YES                       '取消区分:会計前一括取消
            End If
            xSql = xSql & ", '" & Trim(xTempArrayWK(CTR_H_REGCD)) & "'"     'ﾚｼﾞ担当者CD
            xSql = xSql & ", '" & Trim(xTempArrayWK(CTR_H_REGNM)) & "'"     'ﾚｼﾞ担当者名
            xSql = xSql & ", '" & Trim(xTempArrayWK(CTR_H_SLPNO)) & "'"     '伝票No
            xSql = xSql & ", '" & Trim(xTempArrayWK(CTR_H_TBLNO)) & "'"     'ﾃｰﾌﾞﾙNo
            xSql = xSql & ", " & xNumberGuests                              '客数
            xSql = xSql & ", " & Trim(xTempArrayWK(CTR_H_SERVC))            'ｻｰﾋﾞｽ料
            xSql = xSql & ", " & xOutsideTax                                '外税消費税
            xSql = xSql & ", " & xTax                                       '内税消費税
            xSql = xSql & ", " & Trim(xTempArrayWK(CTR_H_DISCT))            '端数値引金額
            If Trim(xTempArrayWK(CTR_H_CNKBN)) = CTR_H_MENU_CANCEL Then     '登録区分:登録(ﾒﾆｭｰ取消)
                xSql = xSql & ", 0"                                         ' 取消金額
                xSql = xSql & ", " & Trim(xTempArrayWK(CTR_H_CANAM))        ' 取消後合計金額
            Else                                                            '登録区分:戻 or ﾚｼﾞﾏｲﾅｽ
                xSql = xSql & ", " & xCancelAmount                          ' 取消金額
                xSql = xSql & ", 0"                                         ' 取消後合計金額
            End If
            xSql = xSql & ", 'gap770'"                                      'ﾕｰｻﾞID
            xSql = xSql & ", '" & apstrSysDate & "' ) "                     '更新日付

            adoConn.Execute xSql

        Else
            Call csPutLog("afInsWKReceiptH", "配列(取消ﾚｼｰﾄHF)ファイル内の企業、店舗CDが一致していません" & _
                 "企業CD:" & CDbl(xTempArrayWK(CTR_H_KIGYO)) & " 店舗CD:" & CDbl(xTempArrayWK(CTR_H_TENPO)), "Err_gap770", CInt(agLogFlg))
            Call csErrorSet(agstrDBError, agDatError())     'POS集信ｾﾝﾀｰﾒｰﾙ設定
            apblnEeeor = 1 'ｴﾗｰﾌﾗｸﾞ　コミット＆ﾛｰﾙﾊﾞｯｸ判別用　１＝はﾛｰﾙﾊﾞｯｸ対象
        End If
                    
    Next

    afInsWKReceiptH = True

Exit Function
Err_Proc:
    Call csPutLog("afInsWKReceiptH", Err.Description & "[SQL]:" & xSql & " data= " & agstrCsvData(xIdxWk), "Err_gap770")
    ERR_Chk_Flg = 7 'エラー　afArrayToDB　内エラー処理
    apblnEeeor = 1 'ｴﾗｰﾌﾗｸﾞ　コミット＆ﾛｰﾙﾊﾞｯｸ判別用

End Function

Private Function afInsWKReceiptM(pDate As String, pUriage As String, _
                               pTempArray() As String, wkxRow As Integer) As Boolean
'************************************************************************
'*  関数名　　: afInsWKReceiptM()
'*  機能概要　: 配列 → DB(取消ﾚｼｰﾄMF)
'*  引数　　　: pDate:更新日付 pUriage:売上日 pTempArray:詳細ﾃﾞｰﾀ(CSV)
'*            : wkxRow:読込件数(CSV)
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2016/02/09 Ver 001 新規登録 by T.Toyonaga
'************************************************************************
Dim xSql As String              'SQL文
Dim xTempArrayWK() As String    'CSV格納配列
Dim xIdxWk As Long              'ｲﾝﾃﾞｯｸｽ
Dim xTaxTableIndex As Long      'M_売上ﾃﾞｰﾀ取込_税種類設定ﾃｰﾌﾞﾙ用ｲﾝﾃﾞｯｸｽ
Dim xRowNo As Long              '行番号
Dim xKaikeiDate As String       '会計日時
Dim xBreakKey As String         'ﾌﾞﾚｲｸｷｰ:ﾚｼﾞNo+会計日時+ﾚｼｰﾄNo(比較用)
Dim xTaxKBN As Integer          '消費税区分(0:外税,1:内税,2:非課税,9:該当無し ※2は未使用)
Dim xTaxRate As Integer         '消費税率区分(0:軽減税率,1:標準税率)
Dim xNumber As Currency         '数量(正負判定済)
Dim xAmount As Currency         '金額(正負判定済)

Dim xIsReducedTaxRate As Boolean    '軽減税率対応後かどうかの判定ﾌﾗｸﾞ

Const CTR_M_KIGYO = 1           '会社ｺｰﾄﾞ
Const CTR_M_TENPO = 2           '店舗ｺｰﾄﾞ
Const CTR_M_REGNO = 3           'ﾚｼﾞｽﾀｺｰﾄﾞ
Const CTR_M_KAIDT = 5           'ﾚｼｰﾄ日時
Const CTR_M_RCPNO = 6           'ﾚｼｰﾄ番号
Const CTR_M_MDKBN = 11          '登録区分(0:登録,1:戻,2:ﾚｼﾞﾏｲﾅｽ)
Const CTR_M_SFCCD = 14          'ｻﾌﾞFCｺｰﾄﾞ(ﾒﾆｭｰｺｰﾄﾞ)
Const CTR_M_MNUNM = 17          '商品名称(ﾒﾆｭｰ名称)
Const CTR_M_AMONT = 18          '金額
Const CTR_M_CHTYP = 19          '変更種別
Const CTR_M_NUMBR = 22          '個数
Const CTR_M_ZEINO = 23          '税ﾃｰﾌﾞﾙNo
Const CTR_M_TAXT1 = 24          '税種1
Const CTR_M_TAXT2 = 25          '税種2
Const CTR_M_TAXT3 = 26          '税種3
Const CTR_M_TAXT4 = 27          '税種4
Const CTR_M_MODE_NORMAL = "0"   '登録(登録区分)
Const CTR_M_CANCEL_NO = 1       '登録
Const CTR_M_CANCEL_YES = 3      'POSﾒﾆｭｰ取消
Const CTR_M_TAX_TBLNO1 = "1"    '税種1
Const CTR_M_TAX_TBLNO2 = "2"    '税種2
Const CTR_M_TAX_TBLNO3 = "3"    '税種3
Const CTR_M_TAX_TBLNO4 = "4"    '税種4
Const CTR_M_TAX_IN = "1"        '内税(税種)
Const CTR_M_TAX_OUT = "2"       '外税(税種)
Const CTR_M_TAXKBN_OUT = 0      '外税(ASPIT消費税区分)
Const CTR_M_TAXKBN_IN = 1       '内税(ASPIT消費税区分)
Const CTR_M_TAXKBN_ETC = 9      '該当無し(ASPIT消費税区分)

On Error GoTo Err_Proc

    afInsWKReceiptM = False

    'ﾃﾞﾊﾞｯｸ用
    Call csPutLog("afInsWKReceiptM", "配列→DB(取消ﾚｼｰﾄMF)", "gap770", CInt(agLogFlg))

    '変数初期化
    xRowNo = 0
    xBreakKey = ""

    For xIdxWk = 0 To wkxRow - 1
        xTempArrayWK = Split(agstrCsvData(xIdxWk), ",")

        'ファイルについている企業、店舗コードとファイル内の企業、店舗コードが違う場合
        'エラーとして次のレコードを読み込む
        If CDbl(xTempArrayWK(CTR_M_KIGYO)) = SV_KIGYO And _
           CDbl(xTempArrayWK(CTR_M_TENPO)) = SV_TENPO Then

            '行番号設定 ﾚｼﾞNo+会計日時+ﾚｼｰﾄNoを基準とする
            If Left(xTempArrayWK(CTR_M_REGNO) & "      ", 6) & _
               Left(xTempArrayWK(CTR_M_KAIDT) & "             ", 13) & _
               Left(xTempArrayWK(CTR_M_RCPNO) & "                   ", 19) = xBreakKey Then

                xRowNo = xRowNo + 1
            Else
                xRowNo = 1
                xBreakKey = Left(xTempArrayWK(CTR_M_REGNO) & "      ", 6) & _
                            Left(xTempArrayWK(CTR_M_KAIDT) & "             ", 13) & _
                            Left(xTempArrayWK(CTR_M_RCPNO) & "                   ", 19)

            End If

            '会計日時の整形 ﾌｫｰﾏｯﾄ変更
            If Trim(xTempArrayWK(CTR_M_KAIDT)) = "" Then
                xKaikeiDate = ""
            Else
                xKaikeiDate = Left(xTempArrayWK(CTR_M_KAIDT), 4) & "/" & Mid(xTempArrayWK(CTR_M_KAIDT), 5, 2) & "/" & Mid(xTempArrayWK(CTR_M_KAIDT), 7, 2) & " " & _
                              Mid(xTempArrayWK(CTR_M_KAIDT), 9, 2) & ":" & Mid(xTempArrayWK(CTR_M_KAIDT), 11, 2)
            End If
            
            '軽減税率対応後かどうか
            If pUriage < agstrReduceTaxRateStartDate Then
                xIsReducedTaxRate = False
            Else
                xIsReducedTaxRate = True
            End If
            
            '消費税区分の設定 税ﾃｰﾌﾞﾙNoや税種の設定による外税/内税/該当無し判定
            If xIsReducedTaxRate And apblnExistTaxTable Then
                '軽減税率対応かつ、M_売上ﾃﾞｰﾀ取込_税種類設定に設定がある場合
                For xTaxTableIndex = 0 To UBound(apintTaxTable, 2)
                    If apintTaxTable(P_CON_TAX_TABLE_IDX, xTaxTableIndex) = CInt(Trim(xTempArrayWK(CTR_M_ZEINO))) Then
                        '税テーブルNoと同じ税種類CDの設定データから、消費税区分をセット
                        xTaxKBN = apintTaxTable(P_CON_TAX_TABLE_TAX, xTaxTableIndex)
                        Exit For
                    End If
                Next
            Else
                '軽減税率対応前
                Select Case Trim(xTempArrayWK(CTR_M_ZEINO)) '税ﾃｰﾌﾞﾙNo
                    Case CTR_M_TAX_TBLNO1               '税種1
                        If xTempArrayWK(CTR_M_TAXT1) = CTR_M_TAX_IN Then    '内税
                            xTaxKBN = CTR_M_TAXKBN_IN
                        Else                                                '外税
                            xTaxKBN = CTR_M_TAXKBN_OUT
                        End If
                    Case CTR_M_TAX_TBLNO2               '税種2
                        If xTempArrayWK(CTR_M_TAXT2) = CTR_M_TAX_IN Then    '内税
                            xTaxKBN = CTR_M_TAXKBN_IN
                        Else                                                '外税
                            xTaxKBN = CTR_M_TAXKBN_OUT
                        End If
                    Case CTR_M_TAX_TBLNO3               '税種3
                        If xTempArrayWK(CTR_M_TAXT3) = CTR_M_TAX_IN Then    '内税
                            xTaxKBN = CTR_M_TAXKBN_IN
                        Else                                                '外税
                            xTaxKBN = CTR_M_TAXKBN_OUT
                        End If
                    Case CTR_M_TAX_TBLNO4               '税種4
                        If xTempArrayWK(CTR_M_TAXT4) = CTR_M_TAX_IN Then    '内税
                            xTaxKBN = CTR_M_TAXKBN_IN
                        Else                                                '外税
                            xTaxKBN = CTR_M_TAXKBN_OUT
                        End If
                    Case Else                           '上記以外
                        '税種1～4が一致する場合
                        If Trim(xTempArrayWK(CTR_M_TAXT1)) = Trim(xTempArrayWK(CTR_M_TAXT2)) And _
                           Trim(xTempArrayWK(CTR_M_TAXT1)) = Trim(xTempArrayWK(CTR_M_TAXT3)) And _
                           Trim(xTempArrayWK(CTR_M_TAXT1)) = Trim(xTempArrayWK(CTR_M_TAXT4)) Then
    
                            If Trim(xTempArrayWK(CTR_M_TAXT1)) = CTR_M_TAX_IN Then  '内税
                                xTaxKBN = CTR_M_TAXKBN_IN
                            Else                                                    '外税
                                xTaxKBN = CTR_M_TAXKBN_OUT
                            End If
                        Else    '上記以外
                            xTaxKBN = CTR_M_TAXKBN_ETC                      '該当無し
                        End If
                End Select
            End If
            
            '消費税率区分の設定 M_売上ﾃﾞｰﾀ取込_税種類設定による標準税率/軽減税率判定
            If xIsReducedTaxRate Then
                For xTaxTableIndex = 0 To UBound(apintTaxTable, 2)
                    If apintTaxTable(P_CON_TAX_TABLE_IDX, xTaxTableIndex) = CInt(Trim(xTempArrayWK(CTR_M_ZEINO))) Then
                        '税テーブルNoと同じ税種類CDの設定データから、消費税率区分をセット
                        xTaxRate = apintTaxTable(P_CON_TAX_TABLE_TAX_RATE, xTaxTableIndex)
                        Exit For
                    End If
                Next
            End If

            '数量･金額の計算 登録区分により正負逆転操作
            If Trim(xTempArrayWK(CTR_M_MDKBN)) = CTR_M_MODE_NORMAL Then '登録
                xNumber = CDbl(xTempArrayWK(CTR_M_NUMBR))
                xAmount = CDbl(xTempArrayWK(CTR_M_AMONT))
            Else                                                        '戻･ﾚｼﾞﾏｲﾅｽ
                xNumber = CDbl(xTempArrayWK(CTR_M_NUMBR)) * (-1)
                xAmount = CDbl(xTempArrayWK(CTR_M_AMONT)) * (-1)
            End If

            '売上日正常の場合はWA_POS取消ﾚｼｰﾄHF、エラーの場合はAK_取消ﾚｼｰﾄHF登録
            If apInsAK = False Then
                xSql = "INSERT INTO WA_POS取消ﾚｼｰﾄMF ( "
            Else
                'ﾃﾞﾊﾞｯｸ用
                Call csPutLog("afInsWKReceiptM →　ReceiptMF", "保留[" & pUriage & "]", "gap770", CInt(agLogFlg))
                xSql = "INSERT INTO WAK_POS取消ﾚｼｰﾄMF ( "
            End If
            xSql = xSql & "企業CD"
            xSql = xSql & ", 店舗CD"
            xSql = xSql & ", 売上日"
            xSql = xSql & ", ﾚｼﾞNo"
            xSql = xSql & ", 会計日時"
            xSql = xSql & ", ﾚｼｰﾄNo"
            xSql = xSql & ", 行番号"
            xSql = xSql & ", ﾒﾆｭｰ取消区分"
            xSql = xSql & ", ﾒﾆｭｰCD"
            xSql = xSql & ", ﾒﾆｭｰ名称"
            xSql = xSql & ", 消費税区分"
            xSql = xSql & ", 数量"
            xSql = xSql & ", 金額"
            xSql = xSql & ", ﾕｰｻﾞID"
            xSql = xSql & ", 更新日付"
            If xIsReducedTaxRate Then
                xSql = xSql & ", 消費税率区分"
            End If
            xSql = xSql & " ) "

            xSql = xSql & "VALUES (" & aglogKigyo                           '企業cd
            xSql = xSql & ", " & aglogTenpo                                 '店舗cd
            xSql = xSql & ", '" & pUriage & "'"                             '売上日
            xSql = xSql & ", '" & Trim(xTempArrayWK(CTR_M_REGNO)) & "'"     'ﾚｼﾞNo
            xSql = xSql & ", '" & xKaikeiDate & "'"                         '会計日時
            xSql = xSql & ", '" & Trim(xTempArrayWK(CTR_M_RCPNO)) & "'"     'ﾚｼｰﾄNo
            xSql = xSql & ", " & xRowNo                                     '行番号
            If Trim(xTempArrayWK(CTR_M_MDKBN)) = CTR_M_MODE_NORMAL Then     '登録区分:登録
                If Trim(xTempArrayWK(CTR_M_CHTYP)) = "" And _
                   CDbl(xTempArrayWK(CTR_M_NUMBR)) < 0 Then
                    xSql = xSql & ", " & CTR_M_CANCEL_YES                   'ﾒﾆｭｰ取消区分:POSﾒﾆｭｰ取消
                Else
                    xSql = xSql & ", " & CTR_M_CANCEL_NO                    'ﾒﾆｭｰ取消区分:取消無し
                End If
            Else                                                            '登録区分:戻･ﾚｼﾞﾏｲﾅｽ
                xSql = xSql & ", " & CTR_M_CANCEL_NO                        'ﾒﾆｭｰ取消区分:取消無し ※ﾒﾆｭｰ取消+一括取消の操作はなし
            End If
            xSql = xSql & ", '" & Trim(xTempArrayWK(CTR_M_SFCCD)) & "'"     'ﾒﾆｭｰCD(ｻﾌﾞFCｺｰﾄﾞ)
            xSql = xSql & ", '" & Trim(xTempArrayWK(CTR_M_MNUNM)) & "'"     'ﾒﾆｭｰ名称
            xSql = xSql & ", " & xTaxKBN                                    '消費税区分
            xSql = xSql & ", " & xNumber                                    '数量
            xSql = xSql & ", " & xAmount                                    '金額
            xSql = xSql & ", 'gap770'"                                      'ﾕｰｻﾞID
            xSql = xSql & ", '" & apstrSysDate & "'"                        '更新日付
            If xIsReducedTaxRate Then
                xSql = xSql & ", " & xTaxRate                               '消費税率
            End If
            xSql = xSql & ")"
            adoConn.Execute xSql

        Else
            Call csPutLog("afInsWKReceiptM", "配列(取消ﾚｼｰﾄMF)ファイル内の企業、店舗CDが一致していません" & _
                 "企業CD:" & CDbl(xTempArrayWK(CTR_M_KIGYO)) & " 店舗CD:" & CDbl(xTempArrayWK(CTR_M_TENPO)), "Err_gap770", CInt(agLogFlg))
            Call csErrorSet(agstrDBError, agDatError())     'POS集信ｾﾝﾀｰﾒｰﾙ設定
            apblnEeeor = 1 'ｴﾗｰﾌﾗｸﾞ　コミット＆ﾛｰﾙﾊﾞｯｸ判別用　１＝はﾛｰﾙﾊﾞｯｸ対象
        End If

    Next

    afInsWKReceiptM = True

Exit Function
Err_Proc:
    Call csPutLog("afInsWKReceiptM", Err.Description & "[SQL]:" & xSql & " data= " & agstrCsvData(xIdxWk), "Err_gap770")
    ERR_Chk_Flg = 7 'エラー　afArrayToDB　内エラー処理
    apblnEeeor = 1 'ｴﾗｰﾌﾗｸﾞ　コミット＆ﾛｰﾙﾊﾞｯｸ判別用

End Function

Private Function afInsPosTorikomiKekkaF() As Boolean
'************************************************************************
'*  関数名　　: afInsPosTorikomiKekkaF()
'*  機能概要　: L_POS取込結果Fを初期状態で作成する
'*  引数　　　: なし
'*  戻り値　　: True/False
'*  備考　　　:
'*  更新履歴　: Rev 18.7.20 新規作成 No.18_031 CXD値引連携(s-852) by 八太
'************************************************************************

    Dim xSql As String              'SQL文
    
    afInsPosTorikomiKekkaF = False

On Error GoTo Err_Proc
    xSql = ""
    xSql = xSql & " INSERT INTO L_POS取込結果F ( "
    xSql = xSql & "    企業CD"
    xSql = xSql & "  , 店舗CD"
    xSql = xSql & "  , 売上日"
    xSql = xSql & "  , 取込日時"
    xSql = xSql & "  , 取込結果"
    xSql = xSql & "  , 備考"
    xSql = xSql & "  , POS種別"
    xSql = xSql & "  , メーカーCD"
    xSql = xSql & "  , プログラムID"
    xSql = xSql & "  , 結果送信メールアドレス"
    xSql = xSql & " ) "
    xSql = xSql & " SELECT "
    xSql = xSql & "    企業CD"
    xSql = xSql & "  , 店舗CD"
    xSql = xSql & "  , '" & apdicTorikomiKekka.Item("売上日") & "'"
    xSql = xSql & "  , '" & apdicTorikomiKekka.Item("取込日時") & "'"
    xSql = xSql & "  , " & "-1"
    xSql = xSql & "  , " & "'ファイル変換処理開始'"
    xSql = xSql & "  , POS種別"
    xSql = xSql & "  , ﾒｰｶｰCD"
    xSql = xSql & "  , " & "'gap770'"
    xSql = xSql & "  , " & "''"
    xSql = xSql & " FROM M_売上ﾃﾞｰﾀ取込管理_付加情報"
    xSql = xSql & " WHERE"
    xSql = xSql & "      企業CD = " & aglogKigyo
    xSql = xSql & "  AND 店舗CD = " & aglogTenpo
    xSql = xSql & "  AND POS種別 = " & P_CON_POSTYPE_CXD
    
    adoConn.Execute xSql

    afInsPosTorikomiKekkaF = True

Exit Function
Err_Proc:
    Call csPutLog("afInsPosTorikomiKekkaF", Err.Description & "[SQL]:" & xSql, "Err_gap770")
    ERR_Chk_Flg = 7 'エラー　afArrayToDB　内エラー処理
    apblnEeeor = 1 'ｴﾗｰﾌﾗｸﾞ　コミット＆ﾛｰﾙﾊﾞｯｸ判別用

End Function

Private Function afUpdPosTorikomiKekkaF() As Boolean
'************************************************************************
'*  関数名　　: afUpdPosTorikomiKekkaF()
'*  機能概要　: L_POS取込結果Fを更新する
'*  引数　　　: なし
'*  戻り値　　: True/False
'*  備考　　　:
'*  更新履歴　: Rev 18.7.20 新規作成 No.18_031 CXD値引連携(s-852) by 八太
'************************************************************************

    Dim xSql As String              'SQL文
    Dim xstrBiko As String
    
    afUpdPosTorikomiKekkaF = False

On Error GoTo Err_Proc

    Select Case apdicTorikomiKekka.Item("取込結果")
    
    Case 1
        xstrBiko = "正常取込み完了"
    Case 2
        xstrBiko = "(保留)営業日確定画面よりご確認ください"
    Case 8
        xstrBiko = "既に取り込まれている売上データです"
    End Select
    
    xSql = ""
    xSql = xSql & " UPDATE L_POS取込結果F SET "
    xSql = xSql & "    取込結果 = " & apdicTorikomiKekka.Item("取込結果")
    xSql = xSql & "  , 備考 = '" & xstrBiko & "'"
    xSql = xSql & " WHERE"
    xSql = xSql & "      企業CD = " & apdicTorikomiKekka.Item("企業CD")
    xSql = xSql & "  AND 店舗CD = " & apdicTorikomiKekka.Item("店舗CD")
    xSql = xSql & "  AND 売上日 = '" & apdicTorikomiKekka.Item("売上日") & "'"
    xSql = xSql & "  AND 取込日時 = '" & apdicTorikomiKekka.Item("取込日時") & "'"
    
    adoConn.Execute xSql

    afUpdPosTorikomiKekkaF = True

Exit Function
Err_Proc:
    Call csPutLog("afUpdPosTorikomiKekkaF", Err.Description & "[SQL]:" & xSql, "Err_gap770")
    ERR_Chk_Flg = 7 'エラー　afArrayToDB　内エラー処理
    apblnEeeor = 1 'ｴﾗｰﾌﾗｸﾞ　コミット＆ﾛｰﾙﾊﾞｯｸ判別用

End Function

Private Function afCalcWKReceiptHM() As Boolean
'************************************************************************
'*  関数名　　: afCalcWKReceiptHM()
'*  機能概要　: DB(取消ﾚｼｰﾄHF･MF)の計算
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2016/02/09 Ver 001 新規登録 by T.Toyonaga
'************************************************************************
Dim xSql As String              'SQL文
Dim xTableNmHF As String        'WA/WAK_POS取消ﾚｼｰﾄHF
Dim xTableNmMF As String        'WA/WAK_POS取消ﾚｼｰﾄMF

Const CTR_CANCEL_NO_HF = 1      '取消ﾚｼｰﾄHF.取消区分:取消無し
Const CTR_CANCEL_NO_MF = 1      '取消ﾚｼｰﾄMF.ﾒﾆｭｰ取消区分:取消無し

On Error GoTo Err_Proc

    afCalcWKReceiptHM = False

    'ﾃﾞﾊﾞｯｸ用
    Call csPutLog("afCalcWKReceiptHM", "DB(取消ﾚｼｰﾄHF･MF)の計算", "gap770", CInt(agLogFlg))

    'ﾃｰﾌﾞﾙ名の決定
    If apInsAK = False Then
        xTableNmHF = "WA_POS取消ﾚｼｰﾄHF"
        xTableNmMF = "WA_POS取消ﾚｼｰﾄMF"
    Else
        xTableNmHF = "WAK_POS取消ﾚｼｰﾄHF"
        xTableNmMF = "WAK_POS取消ﾚｼｰﾄMF"
    End If

    '取消明細を含まないﾃﾞｰﾀの削除
    '1.取消ﾚｼｰﾄMF
    xSql = "DELETE FROM " & xTableNmMF & " "
    xSql = xSql & "WHERE EXISTS( "
    xSql = xSql & "SELECT 'X' FROM ( "
    xSql = xSql & "SELECT " & xTableNmHF & ".企業CD, "
    xSql = xSql & xTableNmHF & ".店舗CD, "
    xSql = xSql & xTableNmHF & ".売上日, "
    xSql = xSql & xTableNmHF & ".ﾚｼﾞNo, "
    xSql = xSql & xTableNmHF & ".会計日時, "
    xSql = xSql & xTableNmHF & ".ﾚｼｰﾄNo "
    xSql = xSql & "FROM " & xTableNmHF & " "
    xSql = xSql & "WHERE " & xTableNmHF & ".取消区分 = " & CTR_CANCEL_NO_HF & " "
    xSql = xSql & "AND NOT EXISTS ( "
    xSql = xSql & "SELECT 'X' FROM " & xTableNmMF & " "
    xSql = xSql & "WHERE " & xTableNmMF & ".企業CD = " & xTableNmHF & ".企業CD "
    xSql = xSql & "AND " & xTableNmMF & ".店舗CD = " & xTableNmHF & ".店舗CD "
    xSql = xSql & "AND " & xTableNmMF & ".売上日 = " & xTableNmHF & ".売上日 "
    xSql = xSql & "AND " & xTableNmMF & ".ﾚｼﾞNo = " & xTableNmHF & ".ﾚｼﾞNo "
    xSql = xSql & "AND " & xTableNmMF & ".会計日時 = " & xTableNmHF & ".会計日時 "
    xSql = xSql & "AND " & xTableNmMF & ".ﾚｼｰﾄNo = " & xTableNmHF & ".ﾚｼｰﾄNo "
    xSql = xSql & "AND " & xTableNmMF & ".ﾒﾆｭｰ取消区分 <> " & CTR_CANCEL_NO_MF & ")) 取消明細 "
    xSql = xSql & "WHERE 取消明細.企業CD = " & xTableNmMF & ".企業CD "
    xSql = xSql & "AND 取消明細.店舗CD = " & xTableNmMF & ".店舗CD "
    xSql = xSql & "AND 取消明細.売上日 = " & xTableNmMF & ".売上日 "
    xSql = xSql & "AND 取消明細.ﾚｼﾞNo = " & xTableNmMF & ".ﾚｼﾞNo "
    xSql = xSql & "AND 取消明細.会計日時 = " & xTableNmMF & ".会計日時 "
    xSql = xSql & "AND 取消明細.ﾚｼｰﾄNo = " & xTableNmMF & ".ﾚｼｰﾄNo) "

    adoConn.Execute xSql

    '2.取消ﾚｼｰﾄHF
    xSql = "DELETE FROM " & xTableNmHF & " "
    xSql = xSql & "WHERE NOT EXISTS( "
    xSql = xSql & "SELECT 'X' FROM " & xTableNmMF & " "
    xSql = xSql & "WHERE " & xTableNmMF & ".企業CD = " & xTableNmHF & ".企業CD "
    xSql = xSql & "AND " & xTableNmMF & ".店舗CD = " & xTableNmHF & ".店舗CD "
    xSql = xSql & "AND " & xTableNmMF & ".売上日 = " & xTableNmHF & ".売上日 "
    xSql = xSql & "AND " & xTableNmMF & ".ﾚｼﾞNo = " & xTableNmHF & ".ﾚｼﾞNo "
    xSql = xSql & "AND " & xTableNmMF & ".会計日時 = " & xTableNmHF & ".会計日時 "
    xSql = xSql & "AND " & xTableNmMF & ".ﾚｼｰﾄNo = " & xTableNmHF & ".ﾚｼｰﾄNo) "

    adoConn.Execute xSql

    'POSﾒﾆｭｰ取消明細の合計を符号逆転して反映（取消ﾚｼｰﾄMF→取消ﾚｼｰﾄHF）
    xSql = "UPDATE 取消伝票 "
    xSql = xSql & "SET 取消伝票.取消金額 = 取消明細.合計金額 * (-1) "
    xSql = xSql & "FROM " & xTableNmHF & " 取消伝票 "
    xSql = xSql & "INNER JOIN ( "
    xSql = xSql & "SELECT "
    xSql = xSql & xTableNmMF & ".企業CD, "
    xSql = xSql & xTableNmMF & ".店舗CD, "
    xSql = xSql & xTableNmMF & ".売上日, "
    xSql = xSql & xTableNmMF & ".ﾚｼﾞNo, "
    xSql = xSql & xTableNmMF & ".会計日時, "
    xSql = xSql & xTableNmMF & ".ﾚｼｰﾄNo, "
    xSql = xSql & "SUM(" & xTableNmMF & ".金額) AS 合計金額 "
    xSql = xSql & "FROM " & xTableNmMF & " "
    xSql = xSql & "WHERE " & xTableNmMF & ".ﾒﾆｭｰ取消区分 <> " & CTR_CANCEL_NO_MF & " "
    xSql = xSql & "GROUP BY "
    xSql = xSql & xTableNmMF & ".企業CD, "
    xSql = xSql & xTableNmMF & ".店舗CD, "
    xSql = xSql & xTableNmMF & ".売上日, "
    xSql = xSql & xTableNmMF & ".ﾚｼﾞNo, "
    xSql = xSql & xTableNmMF & ".会計日時, "
    xSql = xSql & xTableNmMF & ".ﾚｼｰﾄNo) 取消明細 "
    xSql = xSql & "ON 取消伝票.企業CD = 取消明細.企業CD "
    xSql = xSql & "AND 取消伝票.店舗CD = 取消明細.店舗CD "
    xSql = xSql & "AND 取消伝票.売上日 = 取消明細.売上日 "
    xSql = xSql & "AND 取消伝票.ﾚｼﾞNo = 取消明細.ﾚｼﾞNo "
    xSql = xSql & "AND 取消伝票.会計日時 = 取消明細.会計日時 "
    xSql = xSql & "AND 取消伝票.ﾚｼｰﾄNo = 取消明細.ﾚｼｰﾄNo "
    xSql = xSql & "WHERE 取消伝票.取消区分 = " & CTR_CANCEL_NO_HF & " "

    adoConn.Execute xSql

    afCalcWKReceiptHM = True

Exit Function
Err_Proc:
    Call csPutLog("afCalcWKReceiptHM", Err.Description & "[SQL]:" & xSql, "Err_gap770")
    ERR_Chk_Flg = 7 'エラー　afArrayToDB　内エラー処理
    apblnEeeor = 1 'ｴﾗｰﾌﾗｸﾞ　コミット＆ﾛｰﾙﾊﾞｯｸ判別用

End Function

Public Function cfGetWeekCd(xDate As String, xWeekFirst As Integer, xWeekDay As String, _
                            xKessan As String, xYFlg As Integer, xMFlg As Integer) As Long
'************************************************************************
'*  関数名　　: cfGetWeekCd()
'*  版数　　　: 001
'*  機能概要　: 週CDを返す
'*  引数　　　: xDate:対象日付(yyyy/mm/dd)
'*  引数　　　: xWeekFist:週初曜日, xWeedDay:週初日(mm/dd)
'*  引数　　　: xKessan:決算月&決算日(mm/dd), xYFlg:年度ﾌﾗｸﾞ, xMFlg:月度ﾌﾗｸﾞ
'*  戻り値　　: 週CD(yyyy99)
'*  備考　　　:
'*  更新履歴　: 2009/10/27 Ver 001 新規登録 by 東嶋
'************************************************************************
Dim xFirstDay As String
Dim xEndDay As String
Dim xTempDay As String
Dim xTempWeekDay As String
Dim xYoubi As Integer
Dim xIdx As Integer
Dim xCnt As Integer
Dim xMonth As String
Dim xNendo As Long
Dim xSpan As Integer

    xTempWeekDay = DateAdd("yyyy", 1, Format(xDate, "yyyy") & "/" & xWeekDay)
    xYoubi = CInt(Format(xTempWeekDay, "w"))                        '週初日の曜日を取得
    xCnt = IIf(xYoubi - xWeekFirst < 0, xYoubi - xWeekFirst + 7, xYoubi - xWeekFirst)
    xTempDay = Format(DateAdd("d", -xCnt, xTempWeekDay), "yyyy/mm/dd")

    If xTempDay > xDate Then
        xTempWeekDay = Format(xDate, "yyyy") & "/" & xWeekDay
        xYoubi = CInt(Format(xTempWeekDay, "w"))                        '週初日の曜日を取得
        xCnt = IIf(xYoubi - xWeekFirst < 0, xYoubi - xWeekFirst + 7, xYoubi - xWeekFirst)
        xTempDay = Format(DateAdd("d", -xCnt, xTempWeekDay), "yyyy/mm/dd")
        
        If xTempDay <= xDate Then
            xFirstDay = xTempDay
        Else
            xTempWeekDay = DateAdd("yyyy", -1, Format(xDate, "yyyy") & "/" & xWeekDay)
            xYoubi = CInt(Format(xTempWeekDay, "w"))                        '週初日の曜日を取得
            xCnt = IIf(xYoubi - xWeekFirst < 0, xYoubi - xWeekFirst + 7, xYoubi - xWeekFirst)
            xFirstDay = Format(DateAdd("d", -xCnt, xTempWeekDay), "yyyy/mm/dd")
        End If
    Else
        xFirstDay = xTempDay
    End If
    
    xMonth = csGetGetudo(xTempWeekDay, CInt(Right(xKessan, 2)), xMFlg)      '月度取得
    xNendo = cfGetNendo(xMonth, CInt(Left(xKessan, 2)), xYFlg)                 '年度取得
       
    xSpan = DateDiff("w", xFirstDay, xDate) + 1        '日付の間隔を取得

    cfGetWeekCd = CCur(CStr(xNendo) & CStr(Format(xSpan, "00")))
End Function

Function csGetGetudo(xDate As String, xShime As Integer, xFlg As Integer) As String
'************************************************************************
'*  関数名　　: csGetGetudo()
'*  版数　　　: 001
'*  機能概要　: 月度を返す
'*  引数　　　: xDate:入力日付, xShime:締日
'*  戻り値　　: 月度
'*  備考　　　:
'*  更新履歴　: 2001/07/18 Ver 001 版数を001とする  by 山村
'************************************************************************
    
    If CInt(xFlg) = 0 Then
        If CInt(Format(xDate, "d")) > CInt(xShime) Or CInt(xShime) = 99 Then
            csGetGetudo = Format(xDate, "yyyy/mm")
        Else
            csGetGetudo = Format(DateAdd("m", -1, xDate), "yyyy/mm")
        End If
    Else
        If CInt(Format(xDate, "d")) <= CInt(xShime) Then
            csGetGetudo = Format(xDate, "yyyy/mm")
        Else
            csGetGetudo = Format(DateAdd("m", 1, xDate), "yyyy/mm")
        End If
    End If
        
End Function


Function cfGetNendo(apstrTaishoYM, apstrKessanM, apintNendoFlg)
'************************************************************************
'*  関数名　　: function cfGetNendo(apstrTaishoYM,apstrKessanM,apstrNendoFlg)
'*  版数　　　: 001
'*  機能概要　: 年度を取得する
'*  引数　　　: apstrTaishoM：対象年月度(yyyy/mm)、apstrKessanM：決算月度(mm)、apstrNendoFlg：年度ﾌﾗｸﾞ
'*  戻り値　　: 年度(yyyy)
'*  備考　　　:
'*  更新履歴　: 2001/08/22 Ver 001 版数を001とする  by 大谷
'************************************************************************
    If (apstrKessanM = "12") Then
        cfGetNendo = DatePart("yyyy", apstrTaishoYM & "/01")
    Else
        If (DatePart("m", apstrTaishoYM) > CInt(apstrKessanM)) Then
            cfGetNendo = DatePart("yyyy", DateAdd("yyyy", apintNendoFlg, apstrTaishoYM & "/01"))
        Else
            cfGetNendo = DatePart("yyyy", DateAdd("yyyy", -1, DateAdd("yyyy", apintNendoFlg, apstrTaishoYM & "/01")))
        End If
    End If
End Function

Private Function afChk_UriYmd(xTempArrayWK() As String, wkxRow As Integer) As String
'************************************************************************
'*  関数名　　: afChk_UriYmd()
'*  版数　　　: 001
'*  機能概要　: 売上日チェック
'*  引数　　　: Fld():フィールド配列　UriYmd:売上日 pFile:DATファィル名
'*  戻り値　　: "OK":正常　"ERR":エラー　"ERR_AK":エラー(要、保留テーブル登録)
'*  備考　　　: 正常：
'*  　　　　　: 1.日別売上データに同一売上日のデータがない AND SYSTEM日付 <= 7Day
'*  　　　　　: 2.日別売上データに同一売上日のデータが存在 AND CSV.総売上=A_日別売上F.総売上
'*  　　　　　: 異常:
'*  　　　　　: 上記、1.2.以外
'*  　　　　　: 保留テーブル(AK_＊＊＊)に保存  ※CSV.売上日 = AK_＊＊＊.売上日 が存在しない場合
'*  更新履歴　: 2003/02/18 Ver 001 版数を001とする  by 不老
'************************************************************************
Dim xUri As Currency
Dim xStr As String
Dim xTblNm As String
Dim xIdx As Long
Dim xHiuri As Currency
Dim xTempArray() As String  '一時格納配列
Dim xIdxWk As Integer
Dim UriYmd As String
    '初期化
    afChk_UriYmd = "ERR"
    xHiuri = 0
                
        For xIdxWk = 0 To wkxRow - 1    '最後までループ
            xTempArrayWK = Split(agstrCsvData(xIdxWk), ",")
            
            'ファイルについている企業、店舗コードとファイル内の企業、店舗コードが違う場合
            'エラーとして次のレコードを読み込む
            If CDbl(xTempArrayWK(CON_KIGYO)) = SV_KIGYO And _
               CDbl(xTempArrayWK(CON_TENPO)) = SV_TENPO Then
               
                
                Select Case CInt(xTempArrayWK(CNI_KOUMOKUCD))    '純売りを比較 項目2=純売り
                
                Case 2
                    UriYmd = Left(xTempArrayWK(0), 4) & "/" & Mid(xTempArrayWK(0), 5, 2) & "/" & Right(xTempArrayWK(0), 2)
                    xHiuri = xHiuri + CDbl(xTempArrayWK(CNI_KOUMOKKIN))
                
                Case 53 '外税
                    xHiuri = xHiuri - CDbl(xTempArrayWK(CNI_KOUMOKKIN))
                    
                End Select
                
        
            End If
        
        Next
            
    
    '処理条件判定
    xTblNm = "AK_履歴F"
    If cDaoGetData("A_日別売上F", "総売上", "企業CD = " & aglogKigyo & " AND 店舗CD = " & aglogTenpo & " AND 売上日 = '" & UriYmd & "'", xUri) = True Then
        If xHiuri = xUri Then
            afChk_UriYmd = "OK"              'Aに出力
        Else
            If cDaoGetData(xTblNm, "企業CD", "企業CD = " & aglogKigyo & " AND 店舗CD = " & aglogTenpo & " AND 旧売上日 = '" & UriYmd & "' AND 売上額 = " & xHiuri, xStr) = True Then
                afChk_UriYmd = "ERR"         '出力しない
            Else
                afChk_UriYmd = "ERR_AK"      'AKに出力
            End If
        End If
    Else
        If cDaoGetData(xTblNm, "企業CD", "企業CD = " & aglogKigyo & " AND 店舗CD = " & aglogTenpo & " AND 旧売上日 = '" & UriYmd & "' AND 売上額 = " & xHiuri, xStr) = True Then
            afChk_UriYmd = "ERR"             '出力しない
        Else
            If Format(Now(), "YYYY/MM/DD") <= Format(DateAdd("d", agintSpan, UriYmd), "YYYY/MM/DD") Then
                afChk_UriYmd = "OK"          'Aに出力
            Else
                afChk_UriYmd = "ERR_AK"      'AKに出力
            End If
        End If
    End If

End Function

Function cfUriageKbn()
'************************************************************************
'*  関数名　　: function cfUriageKbn()
'*  版数　　　: 001
'*  機能概要　: 売上区分のマスタ存在チェック　無い場合は追加する（CASIO用)
'*  引数　　　:
'*  戻り値　　:
'*  備考　　　:
'*  更新履歴　: 2009/09/14 Ver 001 版数を001とする  by 東嶋
'*      　　　　　: Rev 15.3.5  売上区分マスタの「iD」の区分値変更　by 土井
'************************************************************************
Dim xSql As String          'SQL文
Dim xRs As New Recordset    'ﾚｺｰﾄﾞｾｯﾄ
Dim xTempAry() As String    'Temp
Dim xResult As Integer      '検索結果
Dim xIdx As Integer         'ｶｳﾝﾀ

Dim xKbnCd(5) As Integer '売上区分格納
Dim xKbnNm(5) As String '売上区分名称格納

xKbnCd(1) = 5
xKbnNm(1) = "現金"
xKbnCd(2) = 6
xKbnNm(2) = "貸"
xKbnCd(3) = 2
xKbnNm(3) = "券"
xKbnCd(4) = 1
xKbnNm(4) = "iD"
xKbnCd(5) = 1
xKbnNm(5) = "ｸﾚｼﾞｯﾄ"

On Error GoTo Err_Proc

    cfUriageKbn = False

    'ﾃﾞﾊﾞｯｸ用
    Call csPutLog("afInsWKMenu", "売上区分チェック", "gap770", CInt(agLogFlg))

   
    
        xSql = "SELECT * FROM M_売上区分 "
    
        xSql = xSql & "WHERE 企業CD = " & aglogKigyo & " AND 店舗CD = " & aglogTenpo & " " ' & "AND POS区分 = 3 "
        xRs.ActiveConnection = adoConn
        xRs.Source = xSql
        xRs.CursorType = adOpenForwardOnly
        xRs.LockType = adLockOptimistic
        xRs.Open
            
        If xRs.EOF Then
            xRs.Close
            Set xRs = Nothing
            
            For xIdx = 2 To 5   '現金はｾｯﾄしてはいけないので２からスタート
            
                xSql = "INSERT INTO M_売上区分 ("
                xSql = xSql & "企業CD,店舗CD,売上区分CD,売上区分,支払項目名,POS区分,ﾁｹｯﾄCD,優先順位,ﾕｰｻﾞID,更新日付) "
                xSql = xSql & "VALUES ("
                xSql = xSql & aglogKigyo
                xSql = xSql & "," & aglogTenpo
                xSql = xSql & "," & xIdx
                xSql = xSql & "," & xKbnCd(xIdx)
                xSql = xSql & ",'" & xKbnNm(xIdx) & "'"
                xSql = xSql & ",3 "
                xSql = xSql & ",0"
                xSql = xSql & ",99"
                xSql = xSql & ",'gap770','" & apstrSysDate & "')"
            
                adoConn.Execute xSql
            Next
            Call csPutLog("afInsWKMenu", "売上区分登録", "gap770", CInt(agLogFlg))
        Else
            xRs.Close
            Set xRs = Nothing
            
        End If
        
Exit Function

Err_Proc:

    ERR_Chk_Flg = 7 'エラー　afArrayToDB　内エラー処理
    apblnEeeor = 1 'ｴﾗｰﾌﾗｸﾞ　コミット＆ﾛｰﾙﾊﾞｯｸ判別用
    Call csPutLog("cfUriageKbn", Err.Description & "[SQL]:" & xSql & " 売上区分登録処理時にエラーが発生しました", "Err_gap770")
    Call csErrorSet(agstrDBError, agDatError())     'POS集信ｾﾝﾀｰﾒｰﾙ設定
    
    Call asSetLogData                 'Lﾒｰﾙ用ﾒｯｾｰｼﾞ作成
    Call csLMailSet(agstrLogData())   'Lﾒｰﾙ登録


End Function
Private Function afFileMove(xDirNmSta As String, xDirNmEnd As String, xFileNmMove As String) As Boolean
'************************************************************************
'*  関数名　　: afFileMove()
'*  機能概要　: 必要情報の取得
'*  引数　　　: xDirNmSta=移動元フォルダ(フルパス）　xDirNmEnd=移動先フォルダ（フォルダ名のみ）　　　xFileNmMove=移動ファイル名
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2009/09/25 Ver 001 新規登録 by 東嶋
'************************************************************************
Dim xResult As Integer      '検索結果
Dim xTempArray() As String  '検索結果格納配列

    afFileMove = False
On Error GoTo Error_Proc

        'ﾊﾞｯｸｱｯﾌﾟﾌｫﾙﾀﾞに移動
        If Dir(agPosDataBkupPath, vbDirectory) = "" Then
            MkDir agPosDataBkupPath
        End If
        'ﾊﾞｯｸｱｯﾌﾟﾌｫﾙﾀﾞの日付フォルダに移動
        If Dir(agPosDataBkupPath & xDirNmEnd & "\", vbDirectory) = "" Then
            MkDir agPosDataBkupPath & xDirNmEnd & "\"
        End If
        FileCopy xDirNmSta & xFileNmMove, agPosDataBkupPath & xDirNmEnd & "\" & xFileNmMove
        Kill xDirNmSta & xFileNmMove

    afFileMove = True
Exit Function

Error_Proc:
    agstrDBError = Err.Description
    Call csErrorSet(agstrDBError, agSysError(), "afFileMove")    'ASPITﾒｰﾙ設定
    ERR_Chk_Flg = 7 'エラー　afArrayToDB　内エラー処理
    apblnEeeor = 1 'ｴﾗｰﾌﾗｸﾞ　コミット＆ﾛｰﾙﾊﾞｯｸ判別用
    
End Function

Private Function afMenuChkCXD(xNmSta As String) As Boolean
'************************************************************************
'*  関数名　　: afMenuChkCXD()
'*  機能概要　: ﾒﾆｭｰＣＤの不必要な文字列の除去とチェック
'*  引数　　　: ﾒﾆｭｰＣＤ（スキャニングコードまたはPLUNo）
'*  戻り値　　: True=正常　Fales=異常
'*  備考　　　:
'*  更新履歴　: 2009/11/13 Ver 001 新規登録 by 東嶋
'*            : Rev 18.7.20 No.18_031 CXD値引連携(s-852) by 八太
'************************************************************************
Dim xResult As Integer      '検索結果
Dim xTempArray() As String  '検索結果格納配列
Dim xWkCdNo As Long
Dim wkstrMsg As String
Dim xICntInt As Integer

    afMenuChkCXD = False
On Error GoTo Error_Proc
    
    If aglngMenuCdShutokumoto = 1 Then
        'スキャニングコードからとっている場合は、「E」を取り除く
        'この際、「後ろ6文字がスペースではない」「先頭からすべてE」のケースを考慮する
        xICntInt = 0
        xNmSta = RTrim(xNmSta)
        If Len(xNmSta) > 0 Then
            For xICntInt = 0 To Len(xNmSta) - 1
                wkstrMsg = Mid(xNmSta, Len(xNmSta) - xICntInt, 1)
                If (Mid(xNmSta, Len(xNmSta) - xICntInt, 1) <> "E") Then
                    Exit For
                End If
            Next
         End If
        xNmSta = Left(xNmSta, Len(xNmSta) - xICntInt)
    End If
    
    'メニューコードがなければエラー扱い
    If xNmSta = "" Then
        GoTo Error_Proc:
    End If
    
    If Len(Trim(xNmSta)) > 20 Then
        GoTo Error_Proc:
    End If
    
    afMenuChkCXD = True

    Exit Function

Error_Proc:
        
End Function

Private Function afMenuBumonChk(xMenuNoWk As String, xKgyouNo As Long, _
                XGrpNm As String, xBmnNm As String, XGrpNo As Long, xBmnNo As Long) As Boolean
'************************************************************************
'*  関数名　　: afMenuBumonChk()
'*  機能概要　: ﾒﾆｭｰの部門名、ｸﾞﾙｰﾌﾟ名を検索
'*  引数　　　: xMenuNoWk=ﾒﾆｭｰ№  xKgyouNo = 企業CD  XGrpNm=ｸﾞﾙｰﾌﾟ名　xBmnNm = 部門名
'*  戻り値　　: True=正常　Fales=異常
'*  備考　　　:
'*  更新履歴　: 2009/11/13 Ver 001 新規登録 by 東嶋
'*            : Rev 18.7.20 No.18_031 CXD値引連携(s-852) by 八太
'************************************************************************
Dim xSql As String          'SQL文
Dim xRs As New Recordset    'ﾚｺｰﾄﾞｾｯﾄ
Dim xTempAry() As String    'Temp
Dim xResult As Integer      '検索結果
Dim xIdx As Integer         'ｶｳﾝﾀ


On Error GoTo Error_Proc

afMenuBumonChk = False
    
    If aglngServerPriority = 0 Or (aglngServerPriority = 2 And aglngServerPriorityMenuTaikei = 0) Then 'ローカル優先
    
        If xBmnNo > 0 Then
            xSql = " select"
            xSql = xSql & "      M_ﾒﾆｭｰ部門.メニュー部門CD,"
            xSql = xSql & "      M_ﾒﾆｭｰ部門.ﾒﾆｭｰ部門名称,"
            xSql = xSql & "      M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,"
            xSql = xSql & "      M_メニューグループ.メニューグループ名称"
            xSql = xSql & " From M_ﾒﾆｭｰ部門 left join"
            xSql = xSql & "      M_メニューグループ ON   M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD = M_ﾒﾆｭｰ部門.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD AND"
            xSql = xSql & "      M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.企業CD = M_ﾒﾆｭｰ部門.企業CD AND"
            xSql = xSql & "      M_メニューグループ.業態CD = M_メニュー部門.業態CD"
            xSql = xSql & " INNER JOIN M_店舗 ON"
            xSql = xSql & "      M_店舗.企業CD = M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.企業CD AND"
            xSql = xSql & "      M_店舗.業態CD = M_メニューグループ.業態CD"
            xSql = xSql & " Where"
            xSql = xSql & "     M_ﾒﾆｭｰ部門.メニュー部門CD = " & xBmnNo & " AND"
            xSql = xSql & "     M_店舗.企業CD = " & xKgyouNo & " AND"
            xSql = xSql & "     M_店舗.店舗CD = " & aglogTenpo
            
            xRs.ActiveConnection = adoConn
            xRs.Source = xSql
            xRs.CursorType = adOpenForwardOnly
            xRs.LockType = adLockOptimistic
            xRs.Open
   
            If Not xRs.EOF Then
                XGrpNo = xRs(2) 'ｸﾞﾙｰﾌﾟcd
                XGrpNm = xRs(3) 'ｸﾞﾙｰﾌﾟ名
            End If
            
            xRs.Close
            
        End If
        
        XGrpNo = XGrpNo 'ｸﾞﾙｰﾌﾟcd
        XGrpNm = XGrpNm 'ｸﾞﾙｰﾌﾟ名
        xBmnNo = xBmnNo '部門cd
        xBmnNm = xBmnNm '部門名
        
        afMenuBumonChk = True
        Exit Function
    Else
    

        xSql = " SELECT"
        xSql = xSql & "      M_店舗ﾒﾆｭｰ.企業CD,"
        xSql = xSql & "      M_店舗ﾒﾆｭｰ.ﾒﾆｭｰCD,"
        xSql = xSql & "      M_店舗ﾒﾆｭｰ.メニュー部門CD,"
        xSql = xSql & "      M_店舗ﾒﾆｭｰ部門.ﾒﾆｭｰ部門名称,"
        xSql = xSql & "      M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,"
        xSql = xSql & "      M_メニューグループ.メニューグループ名称"
        xSql = xSql & "   From"
        xSql = xSql & "       M_店舗ﾒﾆｭｰ   left JOIN M_店舗ﾒﾆｭｰ部門  ON   M_店舗ﾒﾆｭｰ部門.企業CD = M_店舗ﾒﾆｭｰ.企業CD AND"
        xSql = xSql & "       M_店舗ﾒﾆｭｰ部門.店舗CD = M_店舗ﾒﾆｭｰ.店舗CD AND"
        xSql = xSql & "       M_店舗メニュー部門.メニュー部門CD = M_店舗メニュー.メニュー部門CD"

        xSql = xSql & "   LEFT JOIN  M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ ON"
        xSql = xSql & "       M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD = M_店舗ﾒﾆｭｰ部門.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD AND"
        xSql = xSql & "       M_メニューグループ.企業CD = M_店舗メニュー部門.企業CD"
        xSql = xSql & "   INNER JOIN M_店舗 ON"
        xSql = xSql & "       M_店舗.企業CD = M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.企業CD AND"
        xSql = xSql & "       M_店舗.業態CD = M_メニューグループ.業態CD"
        xSql = xSql & "   Where"
        xSql = xSql & "      M_店舗ﾒﾆｭｰ.メニューCD = '" & xMenuNoWk & "' AND"
        xSql = xSql & "      M_店舗.企業CD = " & xKgyouNo & " AND"
        xSql = xSql & "      M_店舗.店舗CD = " & aglogTenpo
        
        xRs.ActiveConnection = adoConn
        xRs.Source = xSql
        xRs.CursorType = adOpenForwardOnly
        xRs.LockType = adLockOptimistic
        xRs.Open
   
        If xRs.EOF Then
                xRs.Close
                
        xSql = "      SELECT"
        xSql = xSql & "         M_ﾒﾆｭｰ.企業CD,"
        xSql = xSql & "         M_ﾒﾆｭｰ.ﾒﾆｭｰCD,"
        xSql = xSql & "         M_ﾒﾆｭｰ.メニュー部門CD,"
        xSql = xSql & "         M_ﾒﾆｭｰ部門.ﾒﾆｭｰ部門名称,"
        xSql = xSql & "         M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,"
        xSql = xSql & "         M_メニューグループ.メニューグループ名称"
        xSql = xSql & "      From"
        xSql = xSql & "          M_ﾒﾆｭｰ   left JOIN M_ﾒﾆｭｰ部門  ON   M_ﾒﾆｭｰ部門.企業CD = M_ﾒﾆｭｰ.企業CD AND"
        xSql = xSql & "          M_ﾒﾆｭｰ部門.業態CD = M_ﾒﾆｭｰ.業態CD AND"
        xSql = xSql & "          M_メニュー部門.メニュー部門CD = M_メニュー.メニュー部門CD"
        xSql = xSql & "      LEFT JOIN  M_メニューグループ ON   M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD = M_ﾒﾆｭｰ部門.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD AND"
        xSql = xSql & "          M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.企業CD = M_ﾒﾆｭｰ部門.企業CD AND"
        xSql = xSql & "          M_メニューグループ.業態CD = M_メニュー部門.業態CD"
        xSql = xSql & "      INNER JOIN M_店舗 ON"
        xSql = xSql & "         M_店舗.企業CD = M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.企業CD AND"
        xSql = xSql & "         M_店舗.業態CD = M_メニューグループ.業態CD"
        xSql = xSql & "      Where"
        xSql = xSql & "      M_ﾒﾆｭｰ.メニューCD = '" & xMenuNoWk & "' AND"
        xSql = xSql & "      M_店舗.企業CD = " & xKgyouNo & " AND"
        xSql = xSql & "      M_店舗.店舗CD = " & aglogTenpo
        
                xRs.ActiveConnection = adoConn
                xRs.Source = xSql
                xRs.CursorType = adOpenForwardOnly
                xRs.LockType = adLockOptimistic
                xRs.Open
                  
            If xRs.EOF Then
                xRs.Close
                Exit Function
            End If
        End If
    End If
    
    XGrpNo = xRs(4) 'ｸﾞﾙｰﾌﾟ名
    XGrpNm = xRs(5) 'ｸﾞﾙｰﾌﾟ名
    xBmnNo = xRs(2) '部門名
    xBmnNm = xRs(3) '部門名
    
    afMenuBumonChk = True
    xRs.Close
Exit Function

Error_Proc:
    Call csPutLog("afMenuBumonChk", "ﾒﾆｭｰの部門名、ｸﾞﾙｰﾌﾟ名を検索中にエラーが発生しました：" & Err.Description, "Err_gap770")
End Function

Sub asSetLogData()
'************************************************************************
'* 関数名　　: asSetLogData()
'* 版数　　　: 001
'* 機能概要　: Lメール用メッセージ作成
'* 引数　　　: なし
'* 戻り値　　: なし
'* 備考　　　:
'* 更新履歴　: 2008/08/26 新規作成　 by 大庭
'************************************************************************
Dim xIdx As Long
Dim xstrMail As String
Dim xMsgCnt As Long
    
On Error Resume Next

    
    '担当者ﾒｰﾙｱﾄﾞﾚｽ取得
    Call cDaoGetData("M_ｺﾝﾄﾛｰﾙ", "ASP担当ﾒｰﾙｱﾄﾞﾚｽ", "ID=1", xstrMail)
    
    xMsgCnt = cGetArrayCount2(agstrMailMsg)
        
    ReDim Preserve agstrLogData(6, xMsgCnt + 3)
    For xIdx = 0 To UBound(agstrLogData, 2)
        agstrLogData(0, xIdx) = "gap770"    'ﾌﾟﾛｸﾞﾗﾑID
        agstrLogData(1, xIdx) = xstrMail    'ﾒｰﾙｱﾄﾞﾚｽ
        agstrLogData(2, xIdx) = ""          'ﾌｧｲﾙ名
        agstrLogData(3, xIdx) = xIdx        '行番号
        agstrLogData(4, xIdx) = ""          '企業名
        agstrLogData(5, xIdx) = ""          '営業所名
        'ﾒｯｾｰｼﾞ
       
        Select Case xIdx
        Case 0
            If apblnEeeor = 0 Then  '正常
                agstrLogData(6, xIdx) = "～CXDNEXT連携データ取込処理_結果報告～"
            Else                        'ｴﾗｰ有
                agstrLogData(6, xIdx) = "～CXDNEXT連携データ取込処理_異常終了～"
            End If
            
        Case 1
            If apblnEeeor = 0 Then  '正常
                agstrLogData(6, xIdx) = "正常終了"
            Else                        'ｴﾗｰ有
                agstrLogData(6, xIdx) = "データ更新処理で以下のエラーが発生しました"
            End If
            
        Case xMsgCnt + 2
            agstrLogData(6, xIdx) = "処理開始時間：" & apstrSysDate
            
        Case xMsgCnt + 3
            agstrLogData(6, xIdx) = "処理終了時間：" & Format(Now(), "yyyy/mm/dd hh:mm:ss")
            agstrLogData(3, xIdx) = 99999      '行番号
    
        Case Else
            agstrLogData(6, xIdx) = agstrMailMsg(xIdx - 2)
        End Select
    Next
    
End Sub
Sub asSetMailMsg(ByRef vMsg As String)
'********************************************************************************
'*  関数名　　: asSetMailMsg
'*  版数　　　: 001
'*  機能概要　: Lメール用メッセージを配列にセット
'*  引数　　　: vMsg:メッセージ
'*  戻り値　　: なし
'*  備考　　　:
'* 更新履歴 　: 2008/08/26 新規作成　 by 大庭
'********************************************************************************
Dim xIdx As Long
    
    xIdx = cGetArrayCount2(agstrMailMsg)
    vMsg = Replace(vMsg, "'", "")
    
    ReDim Preserve agstrMailMsg(xIdx)
    agstrMailMsg(xIdx) = vMsg
    
End Sub
