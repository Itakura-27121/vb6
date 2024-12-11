Attribute VB_Name = "gjp170"
Option Explicit
Option Base 0
'*****************************************************************************
'* プログラム名 : 自動出荷確定
'* 仕様         : 出荷確定可能になっている発注データもしくは新規伝票を出荷確定する
'* 引数         : なし
'* 更新履歴     : 2006/10/18 Rev6.10.20 by 安倍 新規作成
'*              : 2007/06/21 Rev7.6.21 by 飯塚 発注入力摘要文言追加対応
'*              : Rev 14.3.25  消費税対応(ｻﾌﾞHF作成処理追加) by 土井
'*              : Rev 16.5.27  No.16_007 ホンダ開発 [S_売上伝票ｻﾌﾞMF]の登録を追加 by 吉村
'*              : Rev 18.6.19  No.18_029  【ウオクニ様対応含む】使用日対応(s-856)対応 by 石川
'*              : Rev 19.4.23  No.18_015 軽減税率対応(s-57) by 藤本
'*              : Rev 19.12.26 【保守】No.71 ～自動出荷確定＿異常終了～ by 松尾
'*              : Rev 24.11.28 V2A9-868 納品明細書の改正電子帳簿保存法対応（s-1257） by 横尾
'*****************************************************************************

' 定数定義
Private Const D_PROGRAM_ID As String = "GJP170"     ' ProgramID
Private Const D_LOGFILENAME As String = "GJP170"        ' ログファイル名
Private Const D_ERR_LOGFILENAME As String = "Err_GJP170"    ' エラーログファイル名
Private Const D_ERROR_VALUE As Long = -1
Private Const D_NO_PUT_LOG As Integer = 0           ' ログ出力なし
Private Const D_PUT_LOG As Integer = 1              ' ログ出力有り
Private Const D_TRANS_NO_EXIST As Integer = 0       ' トランザクション未発生
Private Const D_TRANS_EXIST As Integer = 1          ' トランザクション発生中

' 配列インデックス用定数定義
' 出荷確定対象データ列挙型
Private Enum E_SyukkaTaisyo
    m_Min = -1
    m_KigyoCd                               ' 企業CD
    m_KigyoDenpyoNo                         ' 企業伝票番号
    m_UseSoftMerit                          ' ｿﾌﾒﾘ使用ﾌﾗｸﾞ
    m_apUsingDayFlg                         ' 使用日区分利用
    m_KowakeRecNumFlg                       ' 小分入力利用
    m_Max
End Enum

' コントロールマスタデータ列挙型
Private Enum E_InfoControlMaster
    m_Min = -1
    m_SyohiZeiRitsu                         ' 旧消費税率
    m_NewSyohiZeiRitsu                      ' 新消費税率
    m_StartDate                             ' 新消費税開始日
    m_MailAddress                           ' ASP担当メールアドレス
    m_Max
End Enum

' 取引設定データ列挙型
Private Enum E_InfoTorihikiSettei
    m_Min = -1
    m_KigyoCd                               ' 企業CD
    m_ShiiresakiCd                          ' 仕入先CD
    m_JidoSyukkaKbn                         ' 自動出荷区分(0:自動出荷しない 1:発注分のみ 2:全伝票)
    m_DenpyoSeigyoKbn                       ' 伝票制御区分(0: 制御なし 1:発注分のみ 2:双方確定後(発注分は常時) 3:双方確定後)
    m_Max
End Enum

' 自動出荷区分列挙型
Private Enum E_JidoSyukkaKbn
    m_Min = -1
    m_None                                  ' 自動出荷しない
    m_OnlyHattyu                            ' 発注分のみ
    m_All                                   ' 全伝票
    m_Max
End Enum

' 伝票制御区分
Private Enum E_DenpyoSeigyoKbn
    m_Min = -1
    m_None                                  ' 制御なし
    m_OnlyHattyu                            ' 発注分のみ
    m_AfterKakuteiAtKihyoDenpyo             ' 双方確定後(発注分は常時)
    m_AfterKakutei                          ' 双方確定後
    m_Max
End Enum

' グローバル変数定義
Private agintLogFlg As String              ' ログ出力フラグ(0:出力なし 1:出力有り)
Private agintTransFlg As Integer            ' トランザクション判定フラグ
                                            ' (0:トランザクション未発生 1: トランザクション中)
Private agStartDateTime As String           ' 処理開始日時
Private agEndDateTime As String             ' 処理終了日時
Private agErrorFlg As Boolean               ' 処理判定フラグ(True:正常 False:異常)

'*******************************************************************************
' 関数定義
'*******************************************************************************
'メイン処理
Private Sub Main()
    ' INIファイルからログ出力設定値を取得
    agintLogFlg = Trim(INIGetSettingString("LOG", D_LOGFILENAME, CurDir & "\CONST.INI"))
    If CStr(agintLogFlg) = "" Then agintLogFlg = 0

    ' 処理開始をログに出力
    Call csPutLog("Main", "処理開始", D_LOGFILENAME, CInt(agintLogFlg))

    ' メイン処理を実行
    If afGJP170_Main Then
        ' 処理終了をログに出力
        Call csPutLog("Main", "処理終了", D_LOGFILENAME, CInt(agintLogFlg))
    Else
        ' 異常終了をログに出力
        Call csPutLog("Main", "異常終了", D_LOGFILENAME, CInt(agintLogFlg))
        'Call csPutLog("Main", "異常終了", D_ERR_LOGFILENAME, D_PUT_LOG)
        dbErrDescription = Replace(dbErrDescription, "'", "")
        Call csPutLog("Main", "異常終了 : " & dbErrDescription, D_ERR_LOGFILENAME, D_PUT_LOG)
    End If
End Sub

'*******************************************************************************
' 関数名    : Function afGJP170_Main()
' 処理概要  : メイン処理
' 引数      : なし
' 戻り値    : True:正常終了 False:異常終了
' 更新履歴  : 2006/10/18 Rev6.10.20 by 安倍 新規作成
'*******************************************************************************
Private Function afGJP170_Main() As Boolean
    Dim apArraySyukkaTaisyo() As String     ' 出荷確定対象データ保持配列
    Dim apInfoCtrlMaster() As String        ' コントロールマスタ情報保持配列
    Dim apInfoTorihiki() As String          ' 取引設定情報保持配列
    Dim apCnt As Long
    Dim apIdx As Long
    Dim apMsg As String
    Dim apDenpyoCnt As Long

    On Error GoTo Error_Handler
    afGJP170_Main = False

    ' 初期処理を実行
    If afInit(apInfoCtrlMaster) = False Then
        GoTo Error_Handler
        Exit Function
    End If

    ' 自動出荷対象の企業/仕入先を取得
    apCnt = afGetInfoTorihikiSettei(apInfoTorihiki)
    Select Case apCnt
        Case Is > 0
            For apIdx = 0 To apCnt - 1
                apDenpyoCnt = afGetInfoSyukkaTaisyo(apArraySyukkaTaisyo, apInfoTorihiki, apIdx)

                apMsg = "企業CD(" & Right("        " & CStr(apInfoTorihiki(E_InfoTorihikiSettei.m_KigyoCd, apIdx)), 8) & ") "
                apMsg = apMsg & "仕入先CD(" & Right("        " & CStr(apInfoTorihiki(E_InfoTorihikiSettei.m_ShiiresakiCd, apIdx)), 8) & ") "
                apMsg = apMsg & "  伝票件数 : " & apDenpyoCnt & " 件"
                Call csPutLog("afGJP170_Main", "処理対象: " & apMsg, D_LOGFILENAME, CLng(agintLogFlg))

                Select Case apDenpyoCnt
                    Case Is > 0
                        If afMainSyukkaKakutei(apArraySyukkaTaisyo) < 0 Then
                            apMsg = apMsg & " : 出荷確定処理失敗 "
                            Call asErrorSet(apMsg)
                            GoTo Error_Handler
                            Exit Function
                        End If

                        Call asErrorSet(apMsg)
                    Case Is < 0
                        ' エラーが発生
                        GoTo Error_Handler
                        Exit Function
                    Case Else
                End Select

''                ' 自動出荷確定対象伝票を検索
''                Select Case afGetInfoSyukkaTaisyo(apArraySyukkaTaisyo, apInfoTorihiki, apIdx)
''                    Case Is > 0
''                        ' 自動出荷確定処理実行
''                        If (apDenpyoCnt = afMainSyukkaKakutei(apArraySyukkaTaisyo)) < 0 Then
''                            apMsg = apMsg & " : 出荷確定処理失敗 "
''                            Call asErrorSet(apMsg)
''                            GoTo Error_Handler
''                            Exit Function
''                        End If
''                        apMsg = apMsg & " : 確定伝票件数: " & apDenpyoCnt
''                        Call asErrorSet(apMsg)
''                    Case Is < 0
''                        ' エラーが発生
''                        GoTo Error_Handler
''                        Exit Function
''                    Case Else
''                        ' 自動出荷確定対象の伝票がなかった
''                End Select
            Next apIdx
        Case Is < 0
            GoTo Error_Handler
            Exit Function
        Case Else
            ' 自動出荷確定対象がなかった
            Call csPutLog("afGJP170_Main", "処理対象企業/仕入先がありませんでした", D_LOGFILENAME, CLng(agintLogFlg))
    End Select

    ' 終了処理実行
    afGJP170_Main = afEnd(apInfoCtrlMaster, True)
    Exit Function

Error_Handler:
    ' 終了処理実行
    Call afEnd(apInfoCtrlMaster, False)
End Function

'*******************************************************************************
' 関数名    : Function afInit()
' 処理概要  : 初期設定処理
' 引数      : apBuff: 消費税関係データ受取バッファ
' 戻り値    : True:正常終了 False:異常終了
' 更新履歴  : 2006/10/18 Rev6.10.20 by 安倍 新規作成
'*******************************************************************************
Private Function afInit(ByRef apBuff() As String) As Boolean
    Dim apMsg As String

    On Error GoTo Error_Handler
    afInit = False

    ' トランザクション判定フラグに初期値(トランザクション未発生)を設定
    agintTransFlg = D_TRANS_NO_EXIST
    ' 現在日時を処理開始日時に設定
    agStartDateTime = cSetTime()
    ' エラー判定フラグに初期値を設定
    agErrorFlg = False
    ' エラーメッセージ配列をクリア
    Erase agstrError

    ' データベースに接続
    If cfConnectDatabase = False Then
        apMsg = "データベース接続失敗"
        'Call csPutLog("afInit", apMsg, D_ERR_LOGFILENAME, D_PUT_LOG)
        dbErrDescription = Replace(dbErrDescription, "'", "")
        Call csPutLog("afInit", apMsg & " : " & dbErrDescription, D_ERR_LOGFILENAME, D_PUT_LOG)
        Call asErrorSet(apMsg)
        GoTo Error_Handler
        Exit Function
    End If

    ' M_コントロールマスタから消費税関係の情報を取得
    If afGetInfoControlMaster(apBuff) = False Then
        GoTo Error_Handler
        Exit Function
    End If
    
    afInit = True
    Exit Function

Error_Handler:
    Call csPutLog("afInit", "異常終了", D_LOGFILENAME, CLng(agintLogFlg))
End Function

'*******************************************************************************
' 関数名    : Function afEnd()
' 処理概要  : 終了処理
' 引数      : apInfo: コントロールマスタデータ配列
'           : apType: True:処理正常時 False:処理異常時
' 戻り値    : True:正常終了 False:異常終了
' 更新履歴  : 2006/10/18 Rev6.10.20 by 安倍 新規作成
'*******************************************************************************
Function afEnd(ByRef apInfo() As String, ByVal apType As Boolean) As Boolean
    Dim apMsg As String

    On Error GoTo Error_Handler
    afEnd = False

    ' 現在日時を処理終了日時に設定
    agEndDateTime = cSetTime()

    If apType Then
        ' 正常処理時
        apMsg = "正常終了"
        If CLng(agintTransFlg) = D_TRANS_EXIST Then
            ' トランザクションが発生しているのでコミットする
            ' ただしここまでトランザクションがいきているのはおかしい
            adoConn.CommitTrans
        End If
        agErrorFlg = True
    Else
        ' 異常処理時
        apMsg = "異常終了"
        If CLng(agintTransFlg) = D_TRANS_EXIST Then
            ' トランザクションが発生しているのでロールバックする
            ' ただしここまでトランザクションがいきているのはおかしい
            adoConn.RollbackTrans
        End If
    End If

    ' バッチ管理Fへの登録
    Call csInsBatchLog(D_PROGRAM_ID, agStartDateTime, agEndDateTime, apMsg)
    ' L_メールF用への登録
    Call asSetLogData(apInfo)

    ' データベース接続を切断
    Call cfCloseDatabase

    afEnd = True
    Exit Function

Error_Handler:
    'Call csPutLog("afEnd", "異常終了", D_LOGFILENAME, CLng(agintLogFlg))
    dbErrDescription = Replace(dbErrDescription, "'", "")
    Call csPutLog("afEnd", "異常終了 : " & dbErrDescription, D_ERR_LOGFILENAME, D_PUT_LOG)
End Function

'*******************************************************************************
' 関数名    : Function afGetInfoControlMaster()
' 処理概要  : 消費税関係の情報をM_コントロールマスタから取得
' 引数      : apBuff:消費税関係データバッファ
' 戻り値    : True:正常終了 False:異常終了
' 更新履歴  : 2006/10/18 Rev6.10.20 by 安倍 新規作成
'*******************************************************************************
Function afGetInfoControlMaster(ByRef apBuff() As String) As Boolean
    Dim apSql As String
    Dim apMsg As String

    On Error GoTo Error_Handler
    afGetInfoControlMaster = False

    apSql = "select 旧消費税率, 新消費税率, 新消費税開始日, ASP担当ﾒｰﾙｱﾄﾞﾚｽ from M_ｺﾝﾄﾛｰﾙ where ID = 1 "
    If cDaoSel2Mem(apSql, apBuff()) <> SQL_SUCCESS Then
        ' データ取得に失敗
        apMsg = "コントロールマスタ取得失敗"
        dbErrDescription = Replace(dbErrDescription, "'", "")
        Call csPutLog("afGetInfoControlMaster", apMsg & " : " & dbErrDescription & " : " & apSql, D_ERR_LOGFILENAME, D_PUT_LOG)
        Call asErrorSet(apMsg)
        GoTo Error_Handler
        Exit Function
    End If

    afGetInfoControlMaster = True
    Exit Function

Error_Handler:
    Call csPutLog("afGetInfoControlMaster", "異常終了", D_LOGFILENAME, CLng(agintLogFlg))
End Function

'*******************************************************************************
' 関数名    : Function afGetInfoTorihikiSettei
' 処理概要  : 取引設定マスタから自動出荷を行う企業、仕入先の情報を取得
' 引数      : apBuff:取引設定データバッファ
' 戻り値    : 対象データ取得件数 (> 0:データ有り = 0: データ無し < 0:エラー)
' 更新履歴  : 2006/10/18 Rev6.10.20 by 安倍 新規作成
'*******************************************************************************
Private Function afGetInfoTorihikiSettei(ByRef apBuff() As String) As Long
    Dim apSql As String
    Dim apCnt As Long
    Dim apMsg As String

    On Error GoTo Error_Handler
    afGetInfoTorihikiSettei = D_ERROR_VALUE
    
    apSql = "select M_取引設定.企業CD, M_取引設定.仕入先CD, M_取引設定.自動出荷区分, M_企業仕入先.伝票制御区分 "
    apSql = apSql & " from M_取引設定 inner join M_企業仕入先 on "
    apSql = apSql & " M_取引設定.企業CD = M_企業仕入先.企業CD and M_取引設定.仕入先CD = M_企業仕入先.仕入先CD "
    apSql = apSql & " where M_取引設定.自動出荷区分 in (1, 2) "
    apSql = apSql & " order by M_取引設定.企業CD, M_取引設定.仕入先CD "

    Select Case cDaoSel2Mem(apSql, apBuff())
        Case SQL_SUCCESS
            ' 戻り値に件数を設定
            afGetInfoTorihikiSettei = UBound(apBuff, 2) + 1
        Case SQL_DATA_NONE
            ' 対象データなし
            afGetInfoTorihikiSettei = 0
        Case Else
            ' データ取得に失敗
            apMsg = "取引設定マスタ取得失敗"
            dbErrDescription = Replace(dbErrDescription, "'", "")
            Call csPutLog("afGetInfoTorihikiSettei", apMsg & " : " & dbErrDescription & " : " & apSql, D_ERR_LOGFILENAME, D_PUT_LOG)
            Call asErrorSet(apMsg)
            GoTo Error_Handler
            Exit Function
    End Select

    Exit Function

Error_Handler:
    Call csPutLog("afGetInfoTorihikiSettei", "異常終了", D_LOGFILENAME, D_PUT_LOG)
End Function

'*******************************************************************************
' 関数名    : Function afGetInfoSyukkaTaisyo
' 処理概要  : 出荷確定対象の伝票を調べる
' 引数      : apBuff:出荷確定対象データへの参照
'           : apInfo:取引設定データ情報を保持する配列
'           : apIdx :処理対象となる取引設定データ情報配列の1次元目の要素番号
' 戻り値    : 対象データ取得件数 (> 0:データ有り = 0: データ無し < 0:エラー)
' 更新履歴  : 2006/10/18 Rev6.10.20 by 安倍 新規作成
' 更新履歴  : 2007/07/04 Rev7.6.21 by 飯塚 レスポンス改善
'           : Rev 18.6.19  No.18_029  【ウオクニ様対応含む】使用日対応(s-856)対応 by 石川
'*******************************************************************************
Function afGetInfoSyukkaTaisyo(ByRef apBuff() As String, ByRef apInfo() As String, ByVal apIdx As Long) As Long
    Dim apSql As String
    Dim apMsg As String
    Dim apShime() As String
    Dim apShimeYMD As String

    On Error GoTo Error_Handler
    afGetInfoSyukkaTaisyo = D_ERROR_VALUE

'    apSql = " select S_入出荷予定伝票HF.企業CD, S_入出荷予定伝票HF.企業伝票番号 "
'    apSql = apSql & " from S_入出荷予定伝票HF left join S_仕入伝票HF on "
'    apSql = apSql & "   S_入出荷予定伝票HF.企業CD = S_仕入伝票HF.企業CD "
'    apSql = apSql & "   and S_入出荷予定伝票HF.仕入先CD = S_仕入伝票HF.仕入先CD "
'    apSql = apSql & "   and S_入出荷予定伝票HF.企業伝票番号 = S_仕入伝票HF.企業伝票番号 "
'    apSql = apSql & " where "
'    apSql = apSql & "   S_入出荷予定伝票HF.企業CD = " & apInfo(E_InfoTorihikiSettei.m_KigyoCd, apIdx)
'    apSql = apSql & "   and S_入出荷予定伝票HF.仕入先CD = " & apInfo(E_InfoTorihikiSettei.m_ShiiresakiCd, apIdx)
'    If CLng(apInfo(E_InfoTorihikiSettei.m_JidoSyukkaKbn, apIdx)) = E_JidoSyukkaKbn.m_OnlyHattyu Then
'        ' 「発注分のみ」自動出荷と設定されている場合
'        apSql = apSql & "   and S_入出荷予定伝票HF.発注日 <> '' "
'    End If
'    apSql = apSql & "   and S_入出荷予定伝票HF.出荷確定ﾌﾗｸﾞ = 0 "
'    If CLng(apInfo(E_InfoTorihikiSettei.m_DenpyoSeigyoKbn, apIdx)) > E_DenpyoSeigyoKbn.m_OnlyHattyu Then
'        ' 伝票制御対象となっている伝票は除外
'        apSql = apSql & "   and S_入出荷予定伝票HF.企業伝票番号 not in ( "
'        apSql = apSql & "       select S_入出荷予定伝票HF.企業伝票番号 "
'        apSql = apSql & "       from S_入出荷予定伝票HF left join M_企業仕入先 on "
'        apSql = apSql & "           S_入出荷予定伝票HF.企業CD = M_企業仕入先.企業CD and S_入出荷予定伝票HF.仕入先CD = M_企業仕入先.仕入先CD "
'        apSql = apSql & "       left join S_仕入伝票HF on "
'        apSql = apSql & "           S_入出荷予定伝票HF.企業CD = S_仕入伝票HF.企業CD "
'        apSql = apSql & "           and S_入出荷予定伝票HF.仕入先CD = S_仕入伝票HF.仕入先CD "
'        apSql = apSql & "           and S_入出荷予定伝票HF.企業伝票番号 = S_仕入伝票HF.企業伝票番号 "
'        apSql = apSql & "       where S_入出荷予定伝票HF.企業CD = " & apInfo(E_InfoTorihikiSettei.m_KigyoCd, apIdx)
'        apSql = apSql & "           and S_入出荷予定伝票HF.仕入先CD = " & apInfo(E_InfoTorihikiSettei.m_ShiiresakiCd, apIdx)
'        apSql = apSql & "           and ((case when (M_企業仕入先.締日 >= right(S_入出荷予定伝票HF.精算仕入日, 2)) then "
'        apSql = apSql & "                   left(S_入出荷予定伝票HF.精算仕入日, 7) else "
'        apSql = apSql & "                   left(convert(varchar, dateadd(mm, 1, S_入出荷予定伝票HF.精算仕入日), 111), 7) "
'        apSql = apSql & "                   end <> case when (M_企業仕入先.締日 >= right(S_仕入伝票HF.精算仕入日, 2)) then "
'        apSql = apSql & "                       left(S_仕入伝票HF.精算仕入日, 7) else "
'        apSql = apSql & "                       left(convert(varchar, dateadd(mm, 1, S_仕入伝票HF.精算仕入日), 111), 7) end "
'        apSql = apSql & "               ) or (S_入出荷予定伝票HF.伝票合計金額 <> S_仕入伝票HF.伝票合計金額) "
'        apSql = apSql & "               or (S_入出荷予定伝票HF.店舗伝票合計金額 <> S_仕入伝票HF.店舗伝票合計金額) "
'        apSql = apSql & "               or (S_入出荷予定伝票HF.伝票外税消費税金額 <> S_仕入伝票HF.伝票外税消費税金額) "
'        apSql = apSql & "               or (S_入出荷予定伝票HF.店舗伝票外税消費税金額 <> S_仕入伝票HF.店舗伝票外税消費税金額) )) "
'    End If
'    ' 買掛締済となっている伝票は除外
'    apSql = apSql & "   and S_入出荷予定伝票HF.企業伝票番号 not in ( "
'    apSql = apSql & "       select S_入出荷予定伝票HF.企業伝票番号 "
'    apSql = apSql & "       from S_入出荷予定伝票HF left join M_企業仕入先 on "
'    apSql = apSql & "           S_入出荷予定伝票HF.企業CD = M_企業仕入先.企業CD "
'    apSql = apSql & "           and S_入出荷予定伝票HF.仕入先CD = M_企業仕入先.仕入先CD "
'    apSql = apSql & "       left join S_仕入伝票HF on "
'    apSql = apSql & "           S_入出荷予定伝票HF.企業CD = S_仕入伝票HF.企業CD "
'    apSql = apSql & "           and S_入出荷予定伝票HF.仕入先CD = S_仕入伝票HF.仕入先CD "
'    apSql = apSql & "           and S_入出荷予定伝票HF.企業伝票番号 = S_仕入伝票HF.企業伝票番号 "
'    apSql = apSql & "       left join (select 企業CD, 仕入先CD, max(買掛締年月日) as 買掛締年月日 from S_買掛締F group by 企業CD, 仕入先CD) as S_買掛締F on "
'    apSql = apSql & "           S_入出荷予定伝票HF.企業CD = S_買掛締F.企業CD "
'    apSql = apSql & "           and S_入出荷予定伝票HF.仕入先CD = S_買掛締F.仕入先CD "
'    apSql = apSql & "       where S_入出荷予定伝票HF.企業CD = " & apInfo(E_InfoTorihikiSettei.m_KigyoCd, apIdx)
'    apSql = apSql & "           and S_入出荷予定伝票HF.仕入先CD = " & apInfo(E_InfoTorihikiSettei.m_ShiiresakiCd, apIdx)
'    apSql = apSql & "       and ((case when (M_企業仕入先.締日 >= right(S_入出荷予定伝票HF.精算仕入日, 2)) then "
'    apSql = apSql & "               left(S_入出荷予定伝票HF.精算仕入日, 7) else "
'    apSql = apSql & "               left(convert(varchar, dateadd(mm, 1, S_入出荷予定伝票HF.精算仕入日), 111), 7) "
'    apSql = apSql & "               end <> case when (M_企業仕入先.締日 >= right(S_仕入伝票HF.精算仕入日, 2)) then "
'    apSql = apSql & "                       left(S_仕入伝票HF.精算仕入日, 7) else "
'    apSql = apSql & "                       left(convert(varchar, dateadd(mm, 1, S_仕入伝票HF.精算仕入日), 111), 7) end) "
'    apSql = apSql & "               or (S_入出荷予定伝票HF.伝票合計金額 <> S_仕入伝票HF.伝票合計金額) "
'    apSql = apSql & "               or (S_入出荷予定伝票HF.店舗伝票合計金額 <> S_仕入伝票HF.店舗伝票合計金額) "
'    apSql = apSql & "               or (S_入出荷予定伝票HF.伝票外税消費税金額 <> S_仕入伝票HF.伝票外税消費税金額) "
'    apSql = apSql & "               or (S_入出荷予定伝票HF.店舗伝票外税消費税金額 <> S_仕入伝票HF.店舗伝票外税消費税金額)) "
'    apSql = apSql & "       and S_買掛締F.買掛締年月日 >= isnull(S_仕入伝票HF.精算仕入日, S_入出荷予定伝票HF.精算仕入日)) "
'    ' 買掛締済かつ未検品の伝票は除外
'    apSql = apSql & "   and S_入出荷予定伝票HF.企業伝票番号 not in ( "
'    apSql = apSql & "       select S_入出荷予定伝票HF.企業伝票番号 from S_入出荷予定伝票HF "
'    apSql = apSql & "       left join (select 企業CD, 仕入先CD, max(買掛締年月日) as 買掛締年月日 from S_買掛締F group by 企業CD, 仕入先CD) as S_買掛締F on "
'    apSql = apSql & "           S_入出荷予定伝票HF.企業CD = S_買掛締F.企業CD and S_入出荷予定伝票HF.仕入先CD = S_買掛締F.仕入先CD "
'    apSql = apSql & "       where S_入出荷予定伝票HF.企業CD = " & apInfo(E_InfoTorihikiSettei.m_KigyoCd, apIdx)
'    apSql = apSql & "       and S_入出荷予定伝票HF.仕入先CD = " & apInfo(E_InfoTorihikiSettei.m_ShiiresakiCd, apIdx)
'    apSql = apSql & "       and S_入出荷予定伝票HF.精算仕入日 <= S_買掛締F.買掛締年月日 "
'    apSql = apSql & "       and S_入出荷予定伝票HF.企業伝票番号 not in ("
'    apSql = apSql & "       select 企業伝票番号 from S_仕入伝票HF where 企業CD = " & apInfo(E_InfoTorihikiSettei.m_KigyoCd, apIdx)
'    apSql = apSql & "       and 仕入先CD = " & apInfo(E_InfoTorihikiSettei.m_ShiiresakiCd, apIdx) & " )) "
'
'    apSql = apSql & " order by S_入出荷予定伝票HF.企業CD, S_入出荷予定伝票HF.企業伝票番号 "

    '買掛締年月日取得
    apSql = " select 企業CD,仕入先CD,max(買掛締年月日) as 買掛締年月日 from S_買掛締F "
    apSql = apSql & " where 企業CD = " & apInfo(E_InfoTorihikiSettei.m_KigyoCd, apIdx)
    apSql = apSql & " and 仕入先CD = " & apInfo(E_InfoTorihikiSettei.m_ShiiresakiCd, apIdx)
    apSql = apSql & " group by 企業CD,仕入先CD "
    Select Case cDaoSel2Mem(apSql, apShime())
        Case SQL_SUCCESS
            ' データ取得に成功
            apShimeYMD = apShime(2, 0)
        Case SQL_DATA_NONE
            ' 対象データなし
            apShimeYMD = ""
        Case Else
            ' データ取得に失敗
            afGetInfoSyukkaTaisyo = D_ERROR_VALUE
            apMsg = "処理対象伝票検索時エラー"
            dbErrDescription = Replace(dbErrDescription, "'", "")
            Call csPutLog("afGetInfoSyukkaTaisyo", apMsg & " : " & dbErrDescription & " : " & apSql, D_ERR_LOGFILENAME, D_PUT_LOG)
            Call asErrorSet(apMsg)
            GoTo Error_Handler
            Exit Function
    End Select

    ' 対象データ取得
    apSql = " select S_入出荷予定伝票.企業CD, S_入出荷予定伝票.企業伝票番号, ISNULL(M_発注ｺﾝﾄﾛｰﾙ.ｿﾌﾒﾘ使用ﾌﾗｸﾞ, 0) AS ｿﾌﾒﾘ使用ﾌﾗｸﾞ "
    apSql = apSql & " , ISNULL(M_発注ｺﾝﾄﾛｰﾙ.使用日利用区分, 0) AS 使用日利用区分 "
    apSql = apSql & " , ISNULL(M_発注ｺﾝﾄﾛｰﾙ.小分け入力利用区分, 0) AS 小分け入力利用区分 "
    apSql = apSql & " from (select * from S_入出荷予定伝票HF "
    apSql = apSql & "       where 企業CD = " & apInfo(E_InfoTorihikiSettei.m_KigyoCd, apIdx)
    apSql = apSql & "       and 仕入先CD = " & apInfo(E_InfoTorihikiSettei.m_ShiiresakiCd, apIdx)
    If CLng(apInfo(E_InfoTorihikiSettei.m_JidoSyukkaKbn, apIdx)) = E_JidoSyukkaKbn.m_OnlyHattyu Then
        ' 「発注分のみ」自動出荷と設定されている場合
        apSql = apSql & "   and S_入出荷予定伝票HF.発注日 <> '' "
    End If
    apSql = apSql & "       and S_入出荷予定伝票HF.精算仕入日 > '" & apShimeYMD & "'"
    apSql = apSql & "       and S_入出荷予定伝票HF.出荷確定ﾌﾗｸﾞ = 0) S_入出荷予定伝票"
    apSql = apSql & " left join S_仕入伝票HF "
    apSql = apSql & " on S_入出荷予定伝票.企業CD = S_仕入伝票HF.企業CD "
    apSql = apSql & " and S_入出荷予定伝票.仕入先CD = S_仕入伝票HF.仕入先CD "
    apSql = apSql & " and S_入出荷予定伝票.企業伝票番号 = S_仕入伝票HF.企業伝票番号 "
    apSql = apSql & " left join M_企業仕入先 "
    apSql = apSql & " on S_入出荷予定伝票.企業CD = M_企業仕入先.企業CD "
    apSql = apSql & " and S_入出荷予定伝票.仕入先CD = M_企業仕入先.仕入先CD "
    apSql = apSql & " left join M_発注ｺﾝﾄﾛｰﾙ "
    apSql = apSql & " on S_入出荷予定伝票.企業CD = M_発注ｺﾝﾄﾛｰﾙ.企業CD "
    apSql = apSql & " where ( S_入出荷予定伝票.検品ﾌﾗｸﾞ = 0 or "
    If CLng(apInfo(E_InfoTorihikiSettei.m_DenpyoSeigyoKbn, apIdx)) > E_DenpyoSeigyoKbn.m_OnlyHattyu Then
        ' 伝票制御対象となっている伝票
        apSql = apSql & "(    S_入出荷予定伝票.検品ﾌﾗｸﾞ = 1 "
        apSql = apSql & " and IsNull(S_仕入伝票HF.精算仕入日,S_入出荷予定伝票.精算仕入日) > '" & apShimeYMD & "'"
        apSql = apSql & " and (case when (M_企業仕入先.締日 >= right(S_入出荷予定伝票.精算仕入日,2)) "
        apSql = apSql & "      then left(S_入出荷予定伝票.精算仕入日,7) "
        apSql = apSql & "      else left(convert(varchar,dateadd(mm,1,S_入出荷予定伝票.精算仕入日),121),7) end "
        apSql = apSql & "      = "
        apSql = apSql & "      case when (M_企業仕入先.締日 >= right(S_仕入伝票HF.精算仕入日,2)) "
        apSql = apSql & "      then left(S_仕入伝票HF.精算仕入日,7) "
        apSql = apSql & "      else left(convert(varchar,dateadd(mm,1,S_仕入伝票HF.精算仕入日),121),7) end "
        apSql = apSql & "     ) "
        apSql = apSql & " and (S_入出荷予定伝票.伝票合計金額 = S_仕入伝票HF.伝票合計金額) "
        apSql = apSql & " and (S_入出荷予定伝票.店舗伝票合計金額 = S_仕入伝票HF.店舗伝票合計金額) "
        apSql = apSql & " and (S_入出荷予定伝票.伝票外税消費税金額 = S_仕入伝票HF.伝票外税消費税金額) "
        apSql = apSql & " and (S_入出荷予定伝票.店舗伝票外税消費税金額 = S_仕入伝票HF.店舗伝票外税消費税金額) "
        apSql = apSql & ")"
    Else
        apSql = apSql & "(    S_入出荷予定伝票.検品ﾌﾗｸﾞ = 1 "
        apSql = apSql & " and IsNull(S_仕入伝票HF.精算仕入日,S_入出荷予定伝票.精算仕入日) > '" & apShimeYMD & "'"
        apSql = apSql & ")"
    End If
    apSql = apSql & " ) "
    
    '伝票明細入力対象区分が必須の食材で伝票明細備考が登録されていない明細が存在する伝票は自動出荷の対象外とする
    apSql = apSql & "   AND NOT EXISTS ( "
    apSql = apSql & "     SELECT * "
    apSql = apSql & "     FROM S_入出荷予定伝票MF WITH(NOLOCK) "
    apSql = apSql & "       LEFT JOIN S_伝票明細備考 WITH(NOLOCK) "
    apSql = apSql & "          ON S_伝票明細備考.企業CD       = S_入出荷予定伝票MF.企業CD "
    apSql = apSql & "         AND S_伝票明細備考.企業伝票番号 = S_入出荷予定伝票MF.企業伝票番号 "
    apSql = apSql & "         AND S_伝票明細備考.行番号       = S_入出荷予定伝票MF.行番号 "
    apSql = apSql & "       LEFT JOIN M_業者企業食材 WITH(NOLOCK) "
    apSql = apSql & "          ON M_業者企業食材.企業CD     = S_入出荷予定伝票MF.企業CD "
    apSql = apSql & "         AND M_業者企業食材.企業食材CD = S_入出荷予定伝票MF.企業食材CD "
    apSql = apSql & "         AND M_業者企業食材.業者食材CD = S_入出荷予定伝票MF.業者食材CD "
    apSql = apSql & "     WHERE M_業者企業食材.伝票明細入力対象区分 = 1 AND ISNULL(S_伝票明細備考.明細備考, '') = '' "
    apSql = apSql & "       AND S_入出荷予定伝票.企業CD       = S_入出荷予定伝票MF.企業CD "
    apSql = apSql & "       AND S_入出荷予定伝票.企業伝票番号 = S_入出荷予定伝票MF.企業伝票番号 "
    apSql = apSql & "   ) "
    
    apSql = apSql & " order by S_入出荷予定伝票.企業CD, S_入出荷予定伝票.企業伝票番号 "
    
    Select Case cDaoSel2Mem(apSql, apBuff())
        Case SQL_SUCCESS
            ' 戻り値に件数を設定
            afGetInfoSyukkaTaisyo = UBound(apBuff, 2) + 1
        Case SQL_DATA_NONE
            ' 対象データなし
            afGetInfoSyukkaTaisyo = 0
            Call csPutLog("afGetInfoSyukkaTaisyo", "処理対象データ無", D_LOGFILENAME, CLng(agintLogFlg))
        Case Else
            ' データ取得に失敗
            afGetInfoSyukkaTaisyo = D_ERROR_VALUE
            apMsg = "処理対象伝票検索時エラー"
            dbErrDescription = Replace(dbErrDescription, "'", "")
            Call csPutLog("afGetInfoSyukkaTaisyo", apMsg & " : " & dbErrDescription & " : " & apSql, D_ERR_LOGFILENAME, D_PUT_LOG)
            Call asErrorSet(apMsg)
            GoTo Error_Handler
            Exit Function
    End Select

    Exit Function

Error_Handler:
    ' 念のため
    afGetInfoSyukkaTaisyo = D_ERROR_VALUE
    Call csPutLog("afGetInfoSyukkaTaisyo", "異常終了", D_LOGFILENAME, D_PUT_LOG)
End Function

'*******************************************************************************
' 関数名    : Function afMainSyukkaKakutei
' 処理概要  : 出荷確定処理を実行
' 引数      : apSyukkaTaisyo: 出荷確定処理対象伝票データ配列
' 戻り値    : >= 0:正常(出荷確定伝票件数) < 0:異常
' 更新履歴  : 2006/10/19 Rev6.10.20 by 安倍 新規作成
'           : Rev 16.5.27  No.16_007 ホンダ開発 [S_売上伝票ｻﾌﾞMF]の登録を追加 by 吉村
'           : Rev 18.6.19  No.18_029  【ウオクニ様対応含む】使用日対応(s-856)対応 by 石川
'           : Rev 19.4.23  No.18_015 軽減税率対応(s-57) by 藤本
'*******************************************************************************
Function afMainSyukkaKakutei(ByRef apSyukkaTaisyo() As String) As Long
    Dim apIdx As Long
    Dim apKigyoCd As String
    Dim apDenpyoNo As String
    Dim apUseSoftMerit As String
    Dim apUsingDayFlg As String
    Dim apKowakeNyuryokuRiyouFlg As String
    Dim apMsg As String

    On Error GoTo Error_Handler
    afMainSyukkaKakutei = D_ERROR_VALUE

    ' トランザクションを発生
    If agintTransFlg = D_TRANS_NO_EXIST Then
        adoConn.BeginTrans
        agintTransFlg = D_TRANS_EXIST
    End If

    ' 取得した企業伝票番号配列をIN句用に文字列にする
    apKigyoCd = CStr(apSyukkaTaisyo(E_SyukkaTaisyo.m_KigyoCd, 0))
    apDenpyoNo = CStr(apSyukkaTaisyo(E_SyukkaTaisyo.m_KigyoDenpyoNo, 0))
    apUseSoftMerit = CInt(apSyukkaTaisyo(E_SyukkaTaisyo.m_UseSoftMerit, 0))
    apUsingDayFlg = CInt(apSyukkaTaisyo(E_SyukkaTaisyo.m_apUsingDayFlg, 0))
    apKowakeNyuryokuRiyouFlg = CInt(apSyukkaTaisyo(E_SyukkaTaisyo.m_KowakeRecNumFlg, 0))
    For apIdx = 1 To UBound(apSyukkaTaisyo, 2)
        apDenpyoNo = apDenpyoNo & "," & CStr(apSyukkaTaisyo(E_SyukkaTaisyo.m_KigyoDenpyoNo, apIdx))
    Next apIdx

    ' 対象売上伝票を入出荷予定伝票から作成
    If afCreateUriageDenpyo(apKigyoCd, apDenpyoNo, apUseSoftMerit, apUsingDayFlg, apKowakeNyuryokuRiyouFlg) = False Then
        ' エラー発生
        GoTo Error_Handler
        Exit Function
    End If
    
    ' 違算チェック用のワークを作成
    If Not afCreateWIsanCheckTargetDenpyo(apKigyoCd, apDenpyoNo) Then
        ' エラー発生
        GoTo Error_Handler
        Exit Function
    End If
    
    '違算チェック処理(プロシージャ呼び出し)を行う
    If Not afExecuteProcedure Then
        GoTo Error_Handler
        Exit Function
    End If

    ' 対象入出荷予定伝票を更新
    If afUpdateNyusyukkaYoteiDenpyo(apKigyoCd, apDenpyoNo) = False Then
        ' エラー発生
        GoTo Error_Handler
        Exit Function
    End If
    
    '売上伝票更新処理(プロシージャ呼び出し)を行う
    If Not afExecuteProcedureUriageDenpyoUpdate(apKigyoCd, apSyukkaTaisyo) Then
        GoTo Error_Handler
        Exit Function
    End If
    
''    For apIdx = 0 To UBound(apSyukkaTaisyo, 2)
''        ' 処理対象となる企業CD, 企業伝票番号を取得
''        apKigyoCd = CLng(apSyukkaTaisyo(E_SyukkaTaisyo.m_KigyoCd, apIdx))
''        apDenpyoNo = CLng(apSyukkaTaisyo(E_SyukkaTaisyo.m_KigyoDenpyoNo, apIdx))
''
''        ' 売上伝票を作成
''        If afCreateUriageDenpyo(apKigyoCd, apDenpyoNo) = False Then
''            ' エラー発生
''            GoTo Error_Handler
''            Exit Function
''        End If
''
''        ' 入出荷予定伝票を更新
''        If afUpdateNyusyukkaYoteiDenpyo(apKigyoCd, apDenpyoNo) = False Then
''            ' エラー発生
''            GoTo Error_Handler
''            Exit Function
''        End If
''    Next apIdx

    ' トランザクションを終了
    If agintTransFlg = D_TRANS_EXIST Then
        adoConn.CommitTrans
        agintTransFlg = D_TRANS_NO_EXIST
    End If

    ' 処理伝票数を戻り値として返す
    afMainSyukkaKakutei = apIdx - 1
    Exit Function

Error_Handler:
    If agintTransFlg = D_TRANS_EXIST Then
        ' トランザクションが発生している場合はロールバックを実行
        adoConn.RollbackTrans
        agintTransFlg = D_TRANS_NO_EXIST
    End If
    Call csPutLog("afMainSyukkaKakutei", "異常終了", D_LOGFILENAME, D_PUT_LOG)
End Function

'*******************************************************************************
' 関数名    : Function afCreateUriageDenpyo
' 処理概要  : 売上伝票を作成
' 引数      : apKigyoCd  : 処理対象企業CD
'           : apDenpyoNo : 処理対象企業伝票番号文字列(IN句用)
'           : apUseSoftMerit : ｿﾌﾒﾘ使用ﾌﾗｸﾞ
'           : apUsingDayFlg : 使用日利用区分
' 戻り値    : True:正常 False:異常
' 更新履歴  : 2006/10/19 Rev6.10.20 by 安倍 新規作成
'           : Rev 14.3.25  消費税対象(ｻﾌﾞHF作成処理追加) by 土井
'           : Rev 16.5.27  No.16_007 ホンダ開発 [S_売上伝票ｻﾌﾞMF]の登録を追加 by 吉村
'           : Rev 18.6.19  No.18_029  【ウオクニ様対応含む】使用日対応(s-856)対応 by 石川
'*******************************************************************************
Function afCreateUriageDenpyo(ByVal apKigyoCd As String, ByVal apDenpyoNo As String, _
            ByVal apUseSoftMerit As Integer, ByVal apUsingDayFlg As Integer, ByVal apKowakeNyuryokuRiyouFlg As Integer) As Boolean
    Dim apMsg As String

    On Error GoTo Error_Handler
    afCreateUriageDenpyo = False

    If agintTransFlg = D_TRANS_NO_EXIST Then
        ' トランザクション未発生なので処理しない
        Exit Function
    End If

'' del-sta 2006/10/27 ありえないので見ないようにする
''    ' 念のためこの企業/企業伝票番号で既に売上伝票が作成されていないか調べる
''    Select Case afCheckUriageDenpyo(apKigyoCd, apDenpyoNo)
''        Case Is > 0
''            ' 売上伝票が既にあった
''            apMsg = "未処理伝票(売上伝票既存) 企業CD: [" & apKigyoCd & "] 企業伝票番号: [" & apDenpyoNo & "]"
''            Call csPutLog("afCreateUriageDenpyo", apMsg, D_LOGFILENAME, CLng(agintLogFlg))
''            afCreateUriageDenpyo = True
''            Exit Function
''        Case Is < 0
''            ' エラー発生
''            GoTo Error_Handler
''            Exit Function
''    End Select
'' del-end 2006/10/27 ありえないので見ないようにする

    ' 売上伝票明細(S_売上伝票MF)を作成
    If afCreateUriageMeisai(apKigyoCd, apDenpyoNo) = False Then
        GoTo Error_Handler
        Exit Function
    End If

    ' 売上伝票ヘッダー(S_売上伝票HF)を作成
    If afCreateUriageHeadder(apKigyoCd, apDenpyoNo) = False Then
        GoTo Error_Handler
        Exit Function
    End If

    'Rev 14.3.25 add
    ' 売上伝票サブヘッダー(S_売上伝票ｻﾌﾞHF)を作成
    If afCreateUriageSubHeadder(apKigyoCd, apDenpyoNo) = False Then
        GoTo Error_Handler
        Exit Function
    End If
    
    If apUseSoftMerit = 1 Or apUsingDayFlg <> 0 Or apKowakeNyuryokuRiyouFlg <> 0 Then
        ' 売上伝票サブ明細(S_売上伝票ｻﾌﾞMF)を作成
        If afCreateUriageSubMeisai(apKigyoCd, apDenpyoNo) = False Then
            GoTo Error_Handler
            Exit Function
        End If
    End If

    afCreateUriageDenpyo = True
    Exit Function

Error_Handler:
    Call csPutLog("afCreateUriageDenpyo", "異常終了", D_LOGFILENAME, D_PUT_LOG)
End Function

'*******************************************************************************
' 関数名    : Function afCheckUriageDenpyo
' 処理概要  : 売上伝票存在チェック
' 引数      : apKigyoCd  : 企業CD
'           : apDenpyoNo : 企業伝票番号文字列(IN句用)
' 戻り値    : > 0:対象データ有り = 0:対象データなし < 0:異常発生
' 更新履歴  : 2006/10/19 Rev6.10.20 by 安倍 新規作成
'*******************************************************************************
Function afCheckUriageDenpyo(ByVal apKigyoCd As String, ByVal apDenpyoNo As String) As Integer
    Dim apSql As String
    Dim apTemp() As String
    Dim apMsg As String

    On Error GoTo Error_Handler
    afCheckUriageDenpyo = D_ERROR_VALUE
    apSql = "select count(*) from S_売上伝票HF where 企業CD = " & apKigyoCd
    apSql = apSql & " and 企業伝票番号 in (" & apDenpyoNo & ") "
    
    Select Case cDaoSel2Mem(apSql, apTemp())
        Case SQL_SUCCESS
            ' 該当の売上伝票が既に有る
            afCheckUriageDenpyo = apTemp(0, 0)
        Case SQL_DATA_NONE
            ' 該当の売上伝票はまだない(正常状態)
            afCheckUriageDenpyo = 0
        Case Else
            ' 異常発生
            apMsg = "売上伝票検索時エラー"
            dbErrDescription = Replace(dbErrDescription, "'", "")
            Call csPutLog("afCheckUriageDenpyo", apMsg & " : " & dbErrDescription & " : " & apSql, D_ERR_LOGFILENAME, D_PUT_LOG)
            Call asErrorSet(apMsg)
            afCheckUriageDenpyo = D_ERROR_VALUE
            GoTo Error_Handler
            Exit Function
    End Select

    Exit Function

Error_Handler:
    Call csPutLog("afCheckUriageDenpyo", "異常終了", D_LOGFILENAME, D_PUT_LOG)
End Function

'*******************************************************************************
' 関数名    : Function afCreateUriageMeisai
' 処理概要  : 売上伝票明細を作成
' 引数      : apKigyoCd  : 企業CD
'           : apDenpyoNo : 企業伝票番号文字列(IN句用)
' 戻り値    : True:正常 False :異常
' 更新履歴  : 2006/10/20 Rev6.10.20 by 安倍 新規作成
' 更新履歴  : 2007/06/21 Rev7.6.21 by 飯塚 発注入力摘要文言追加対応
'           : Rev 19.4.23  No.18_015 軽減税率対応(s-57) by 藤本
'*******************************************************************************
Function afCreateUriageMeisai(ByVal apKigyoCd As String, ByVal apDenpyoNo As String) As Long
    Dim apSql As String
    Dim apMsg As String

    On Error GoTo Error_Handler
    afCreateUriageMeisai = False

    If agintTransFlg = D_TRANS_NO_EXIST Then
        ' トランザクション未発生なので処理しない
        Exit Function
    End If
    
    apSql = "INSERT INTO S_売上伝票MF( "
    apSql = apSql & "    企業CD "
    apSql = apSql & "  , 企業伝票番号 "
    apSql = apSql & "  , 行番号 "
    apSql = apSql & "  , 企業食材CD "
    apSql = apSql & "  , 業者食材CD "
    apSql = apSql & "  , 発注数量 "
    apSql = apSql & "  , 出荷数量 "
    apSql = apSql & "  , 売上数量 "
    apSql = apSql & "  , 店舗売上単価 "
    apSql = apSql & "  , 店舗売上金額 "
    apSql = apSql & "  , 売上単価 "
    apSql = apSql & "  , 売上金額 "
    apSql = apSql & "  , 摘要CD "
    apSql = apSql & "  , 摘要文言 "
    apSql = apSql & "  , 消費税区分 "
    apSql = apSql & "  , 消費税率区分 "
    apSql = apSql & "  , 税抜単価 "
    apSql = apSql & "  , 店舗税抜単価 "
    apSql = apSql & "  , 単価消費税 "
    apSql = apSql & "  , 店舗単価消費税 "
    apSql = apSql & "  , ﾕｰｻﾞID "
    apSql = apSql & "  , 更新日付 "
    apSql = apSql & ") "
    apSql = apSql & " SELECT "
    apSql = apSql & "    企業CD "
    apSql = apSql & "  , 企業伝票番号 "
    apSql = apSql & "  , 行番号 "
    apSql = apSql & "  , 企業食材CD "
    apSql = apSql & "  , 業者食材CD "
    apSql = apSql & "  , 発注数量 "
    apSql = apSql & "  , 出荷数量 "
    apSql = apSql & "  , 仕入数量 "
    apSql = apSql & "  , 店舗仕入単価 "
    apSql = apSql & "  , 店舗仕入金額 "
    apSql = apSql & "  , 仕入単価 "
    apSql = apSql & "  , 仕入金額 "
    apSql = apSql & "  , 摘要CD "
    apSql = apSql & "  , 摘要文言 "
    apSql = apSql & "  , 消費税区分 "
    apSql = apSql & "  , 消費税率区分 "
    apSql = apSql & "  , 税抜単価 "
    apSql = apSql & "  , 店舗税抜単価 "
    apSql = apSql & "  , 単価消費税 "
    apSql = apSql & "  , 店舗単価消費税 "
    apSql = apSql & "  , '" & D_PROGRAM_ID & "' "
    apSql = apSql & "  , '" & agStartDateTime & "' "
    apSql = apSql & "  FROM S_入出荷予定伝票MF WITH(NOLOCK) "
    apSql = apSql & " WHERE S_入出荷予定伝票MF.企業CD = " & apKigyoCd
    apSql = apSql & "   AND S_入出荷予定伝票MF.企業伝票番号 IN (" & apDenpyoNo & ") "

    If cAdoExecSql(apSql, False) = False Then
        ' 異常発生
        apMsg = "売上伝票明細作成時エラー"
        dbErrDescription = Replace(dbErrDescription, "'", "")
        Call csPutLog("afCreateUriageMeisai", apMsg & " : " & dbErrDescription & " : " & apSql, D_ERR_LOGFILENAME, D_PUT_LOG)
        GoTo Error_Handler
        Exit Function
    End If

    afCreateUriageMeisai = True
    Exit Function

Error_Handler:
    Call csPutLog("afCreateUriageMeisai", "異常終了", D_LOGFILENAME, D_PUT_LOG)
End Function

'*******************************************************************************
' 関数名    : Function afCreateUriageHeadder
' 処理概要  : 売上伝票ヘッダーを作成
' 引数      : apKigyoCd  : 企業CD
'           : apDenpyoNo : 企業伝票番号文字列(IN句用)
' 戻り値    : True:正常 False:異常
' 更新履歴  : 2006/10/20 Rev6.10.20 by 安倍 新規作成
' 更新履歴  : 2007/06/21 Rev7.6.21 by 飯塚 発注入力摘要文言追加対応
' 更新履歴  : 2007/06/28 Rev7.6.21 by 飯塚 伝票発行区分は入出荷予定伝票のデータを登録するよう修正
'           : Rev 19.4.23  No.18_015 軽減税率対応(s-57) by 藤本
'*******************************************************************************
Function afCreateUriageHeadder(ByVal apKigyoCd As String, ByVal apDenpyoNo As String) As Long
    Dim apSql As String
    Dim apMsg As String

    On Error GoTo Error_Handler
    afCreateUriageHeadder = False

    If agintTransFlg = D_TRANS_NO_EXIST Then
        ' トランザクション未発生なので処理しない
        Exit Function
    End If

    apSql = "INSERT INTO S_売上伝票HF( "
    apSql = apSql & "    企業CD "
    apSql = apSql & "  , 企業伝票番号 "
    apSql = apSql & "  , 元企業伝票番号 "
    apSql = apSql & "  , 仕入先企業伝票番号 "
    apSql = apSql & "  , 店舗CD "
    apSql = apSql & "  , 部門CD "
    apSql = apSql & "  , 仕入先CD "
    apSql = apSql & "  , 仕入先営業所CD "
    apSql = apSql & "  , 科目CD "
    apSql = apSql & "  , 発注日 "
    apSql = apSql & "  , 出荷日 "
    apSql = apSql & "  , 売上日 "
    apSql = apSql & "  , 検品区分 "
    apSql = apSql & "  , 伝票区分 "
    apSql = apSql & "  , 支払区分 "
    apSql = apSql & "  , 店舗伝票合計金額 "
    apSql = apSql & "  , 店舗伝票外税対象金額 "
    apSql = apSql & "  , 店舗伝票外税消費税金額 "
    apSql = apSql & "  , 伝票合計金額 "
    apSql = apSql & "  , 伝票外税対象金額 "
    apSql = apSql & "  , 伝票外税消費税金額 "
    apSql = apSql & "  , 確定日時 "
    apSql = apSql & "  , 伝票発行区分 "
    apSql = apSql & "  , 更新ﾌﾗｸﾞ "
    apSql = apSql & "  , 摘要設定 "
    apSql = apSql & "  , 返品元年月 "
    apSql = apSql & "  , 旧税率ﾌﾗｸﾞ "
    apSql = apSql & "  , 店舗伝票外税対象金額_標準税率対象 "
    apSql = apSql & "  , 店舗伝票外税対象金額_軽減税率対象 "
    apSql = apSql & "  , 店舗伝票外税消費税金額_標準税率対象 "
    apSql = apSql & "  , 店舗伝票外税消費税金額_軽減税率対象 "
    apSql = apSql & "  , 伝票外税対象金額_標準税率対象 "
    apSql = apSql & "  , 伝票外税対象金額_軽減税率対象 "
    apSql = apSql & "  , 伝票外税消費税金額_標準税率対象 "
    apSql = apSql & "  , 伝票外税消費税金額_軽減税率対象 "
    apSql = apSql & "  , ﾕｰｻﾞID "
    apSql = apSql & "  , 更新日付 "
    apSql = apSql & ") "
    apSql = apSql & " SELECT "
    apSql = apSql & "    企業CD "
    apSql = apSql & "  , 企業伝票番号 "
    apSql = apSql & "  , 元企業伝票番号 "
    apSql = apSql & "  , 仕入先伝票番号 "
    apSql = apSql & "  , 店舗CD "
    apSql = apSql & "  , 部門CD "
    apSql = apSql & "  , 仕入先CD "
    apSql = apSql & "  , 仕入先営業所CD "
    apSql = apSql & "  , 科目CD "
    apSql = apSql & "  , 発注日 "
    apSql = apSql & "  , 仕入日 "
    apSql = apSql & "  , 精算仕入日 "
    apSql = apSql & "  , 検品区分 "
    apSql = apSql & "  , 伝票区分 "
    apSql = apSql & "  , 支払区分 "
    apSql = apSql & "  , 店舗伝票合計金額 "
    apSql = apSql & "  , 店舗伝票外税対象金額 "
    apSql = apSql & "  , 店舗伝票外税消費税金額 "
    apSql = apSql & "  , 伝票合計金額 "
    apSql = apSql & "  , 伝票外税対象金額 "
    apSql = apSql & "  , 伝票外税消費税金額 "
    apSql = apSql & "  , '" & agStartDateTime & "' "
    apSql = apSql & "  , 伝票発行区分 "
    apSql = apSql & "  , 0 "
    apSql = apSql & "  , 摘要設定 "
    apSql = apSql & "  , 返品元年月 "
    apSql = apSql & "  , 旧税率ﾌﾗｸﾞ "
    apSql = apSql & "  , 店舗伝票外税対象金額_標準税率対象 "
    apSql = apSql & "  , 店舗伝票外税対象金額_軽減税率対象 "
    apSql = apSql & "  , 店舗伝票外税消費税金額_標準税率対象 "
    apSql = apSql & "  , 店舗伝票外税消費税金額_軽減税率対象 "
    apSql = apSql & "  , 伝票外税対象金額_標準税率対象 "
    apSql = apSql & "  , 伝票外税対象金額_軽減税率対象 "
    apSql = apSql & "  , 伝票外税消費税金額_標準税率対象 "
    apSql = apSql & "  , 伝票外税消費税金額_軽減税率対象 "
    apSql = apSql & "  , '" & D_PROGRAM_ID & "' "
    apSql = apSql & "  , '" & agStartDateTime & "' "
    apSql = apSql & "  FROM S_入出荷予定伝票HF WITH(NOLOCK) "
    apSql = apSql & " WHERE S_入出荷予定伝票HF.企業CD = " & apKigyoCd
    apSql = apSql & "   AND S_入出荷予定伝票HF.企業伝票番号 IN (" & apDenpyoNo & ") "

    If cAdoExecSql(apSql, False) = False Then
        ' 異常発生
        apMsg = "売上伝票ヘッダ作成時エラー"
        dbErrDescription = Replace(dbErrDescription, "'", "")
        Call csPutLog("afCreateUriageHeadder", apMsg & " : " & dbErrDescription & " : " & apSql, D_ERR_LOGFILENAME, D_PUT_LOG)
        Call asErrorSet(apMsg)
        GoTo Error_Handler
        Exit Function
    End If

    afCreateUriageHeadder = True
    Exit Function

Error_Handler:
    Call csPutLog("afCreateUriageHeadder", "異常終了", D_LOGFILENAME, D_PUT_LOG)
End Function

'*******************************************************************************
' 関数名    : Function afCreateUriageSubHeadder
' 処理概要  : 売上伝票サブヘッダーを作成
' 引数      : apKigyoCd  : 企業CD
'           : apDenpyoNo : 企業伝票番号文字列(IN句用)
' 戻り値    : True:正常 False:異常
' 更新履歴  : Rev 14.3.25  新規作成 by 土井
'           : Rev 19.4.23  No.18_015 軽減税率対応(s-57) by 藤本
'*******************************************************************************
Function afCreateUriageSubHeadder(ByVal apKigyoCd As String, ByVal apDenpyoNo As String) As Long
    Dim apSql As String
    Dim apMsg As String

    On Error GoTo Error_Handler
    afCreateUriageSubHeadder = False

    If agintTransFlg = D_TRANS_NO_EXIST Then
        ' トランザクション未発生なので処理しない
        Exit Function
    End If

    apSql = "INSERT INTO S_売上伝票ｻﾌﾞHF( "
    apSql = apSql & "    企業CD "
    apSql = apSql & "  , 企業伝票番号 "
    apSql = apSql & "  , 配送ﾊﾟﾀｰﾝCD "
    apSql = apSql & "  , 消費税率 "
    apSql = apSql & "  , ﾋﾟｯｷﾝｸﾞ日 "
    apSql = apSql & "  , 伝票内税消費税金額 "
    apSql = apSql & "  , 店舗伝票内税消費税金額 "
    apSql = apSql & "  , 消費税率_軽減 "
    apSql = apSql & "  , 店舗伝票内税対象金額 "
    apSql = apSql & "  , 店舗伝票内税対象金額_標準税率対象 "
    apSql = apSql & "  , 店舗伝票内税対象金額_軽減税率対象 "
    apSql = apSql & "  , 店舗伝票内税消費税金額_標準税率対象 "
    apSql = apSql & "  , 店舗伝票内税消費税金額_軽減税率対象 "
    apSql = apSql & "  , 伝票内税対象金額 "
    apSql = apSql & "  , 伝票内税対象金額_標準税率対象 "
    apSql = apSql & "  , 伝票内税対象金額_軽減税率対象 "
    apSql = apSql & "  , 伝票内税消費税金額_標準税率対象 "
    apSql = apSql & "  , 伝票内税消費税金額_軽減税率対象 "
    apSql = apSql & "  , 伝票非課税対象金額 "
    apSql = apSql & "  , 店舗伝票非課税対象金額 "
    apSql = apSql & "  , ﾕｰｻﾞID "
    apSql = apSql & "  , 更新日付 "
    apSql = apSql & ") "
    apSql = apSql & " SELECT "
    apSql = apSql & "    企業CD "
    apSql = apSql & "  , 企業伝票番号 "
    apSql = apSql & "  , 配送ﾊﾟﾀｰﾝCD "
    apSql = apSql & "  , 消費税率 "
    apSql = apSql & "  , ﾋﾟｯｷﾝｸﾞ日 "
    apSql = apSql & "  , 伝票内税消費税金額 "
    apSql = apSql & "  , 店舗伝票内税消費税金額 "
    apSql = apSql & "  , 消費税率_軽減 "
    apSql = apSql & "  , 店舗伝票内税対象金額 "
    apSql = apSql & "  , 店舗伝票内税対象金額_標準税率対象 "
    apSql = apSql & "  , 店舗伝票内税対象金額_軽減税率対象 "
    apSql = apSql & "  , 店舗伝票内税消費税金額_標準税率対象 "
    apSql = apSql & "  , 店舗伝票内税消費税金額_軽減税率対象 "
    apSql = apSql & "  , 伝票内税対象金額 "
    apSql = apSql & "  , 伝票内税対象金額_標準税率対象 "
    apSql = apSql & "  , 伝票内税対象金額_軽減税率対象 "
    apSql = apSql & "  , 伝票内税消費税金額_標準税率対象 "
    apSql = apSql & "  , 伝票内税消費税金額_軽減税率対象 "
    apSql = apSql & "  , 伝票非課税対象金額 "
    apSql = apSql & "  , 店舗伝票非課税対象金額 "
    apSql = apSql & "  , '" & D_PROGRAM_ID & "' "
    apSql = apSql & "  , '" & agStartDateTime & "' "
    apSql = apSql & "  FROM S_入出荷予定伝票ｻﾌﾞHF WITH(NOLOCK) "
    apSql = apSql & " WHERE S_入出荷予定伝票ｻﾌﾞHF.企業CD = " & apKigyoCd
    apSql = apSql & "   AND S_入出荷予定伝票ｻﾌﾞHF.企業伝票番号 IN (" & apDenpyoNo & ") "

    If cAdoExecSql(apSql, False) = False Then
        ' 異常発生
        apMsg = "売上伝票サブヘッダ作成時エラー"
        dbErrDescription = Replace(dbErrDescription, "'", "")
        Call csPutLog("afCreateUriageSubHeadder", apMsg & " : " & dbErrDescription & " : " & apSql, D_ERR_LOGFILENAME, D_PUT_LOG)
        Call asErrorSet(apMsg)
        GoTo Error_Handler
        Exit Function
    End If

    afCreateUriageSubHeadder = True
    Exit Function

Error_Handler:
    Call csPutLog("afCreateUriageSubHeadder", "異常終了", D_LOGFILENAME, D_PUT_LOG)
End Function


'*******************************************************************************
' 関数名    : Function afCreateUriageSubMeisai
' 処理概要  : 売上伝票サブ明細を作成
' 引数      : apKigyoCd  : 企業CD
'           : apDenpyoNo : 企業伝票番号文字列(IN句用)
' 戻り値    : True:正常 False:異常
' 備考      : [M_発注ｺﾝﾄﾛｰﾙ].[ｿﾌﾒﾘ使用ﾌﾗｸﾞ]≠1なら０件登録になる
' 更新履歴  : Rev 16.5.27  No.16_007 ホンダ開発 新規作成 by 吉村
'           : Rev 18.6.19  No.18_029  【ウオクニ様対応含む】使用日対応(s-856)対応 by 石川
'*******************************************************************************
Function afCreateUriageSubMeisai(ByVal apKigyoCd As String, ByVal apDenpyoNo As String) As Long
    Dim apSql As String
    Dim apMsg As String

    On Error GoTo Error_Handler
    afCreateUriageSubMeisai = False

    If agintTransFlg = D_TRANS_NO_EXIST Then
        ' トランザクション未発生なので処理しない
        Exit Function
    End If

    apSql = ""
    apSql = apSql & "INSERT INTO [S_売上伝票ｻﾌﾞMF] "
    apSql = apSql & "([企業CD]"
    apSql = apSql & ",[企業伝票番号]"
    apSql = apSql & ",[行番号]"
    apSql = apSql & ",[発注書兼納品書番号]"
    apSql = apSql & ",[実施日]"
    apSql = apSql & ",[食種名]"
    apSql = apSql & ",[提供時間CD]"
    apSql = apSql & ",[料理名]"
    apSql = apSql & ",[発注者]"
    apSql = apSql & ",[責任者]"
    apSql = apSql & ",[小分け行番号]"
    apSql = apSql & ",[ﾕｰｻﾞID]"
    apSql = apSql & ",[更新日付]"
    apSql = apSql & ") "
    apSql = apSql & "SELECT"
    apSql = apSql & " [企業CD]"
    apSql = apSql & ",[企業伝票番号]"
    apSql = apSql & ",[行番号]"
    apSql = apSql & ",[発注書兼納品書番号]"
    apSql = apSql & ",[実施日]"
    apSql = apSql & ",[食種名]"
    apSql = apSql & ",[提供時間CD]"
    apSql = apSql & ",[料理名]"
    apSql = apSql & ",[発注者]"
    apSql = apSql & ",[責任者]"
    apSql = apSql & ",[小分け行番号]"
    apSql = apSql & ",'" & D_PROGRAM_ID & "' AS [ﾕｰｻﾞID]"
    apSql = apSql & ",'" & agStartDateTime & "' AS [更新日付]"
    apSql = apSql & " FROM [S_入出荷予定伝票ｻﾌﾞMF]"
    apSql = apSql & " WHERE [企業CD] = " & apKigyoCd
    apSql = apSql & " AND [企業伝票番号] IN (" & apDenpyoNo & ")"

    If cAdoExecSql(apSql, False) = False Then
        ' 異常発生
        apMsg = "売上伝票サブ明細作成時エラー"
        dbErrDescription = Replace(dbErrDescription, "'", "")
        Call csPutLog("afCreateUriageSubMeisai", apMsg & " : " & dbErrDescription & " : " & apSql, D_ERR_LOGFILENAME, D_PUT_LOG)
        Call asErrorSet(apMsg)
        GoTo Error_Handler
        Exit Function
    End If

    afCreateUriageSubMeisai = True
    Exit Function

Error_Handler:
    Call csPutLog("afCreateUriageSubMeisai", "異常終了", D_LOGFILENAME, D_PUT_LOG)
End Function


Function afCreateWIsanCheckTargetDenpyo(ByVal apKigyoCd As String, ByVal apDenpyoNo As String)
'*******************************************************************************
' 関数名    : Function afCreateWIsanCheckTargetDenpyo
' 処理概要  : 違算チェック用のワークを作成
' 引数      : apKigyoCd  : 企業CD
'           : vWorkCreateDate  : 作成日時
'           : apDenpyoNo : 企業伝票番号文字列
' 戻り値    : True:正常 False:異常
' 更新履歴  : Rev 19.4.23 新規作成 (No.18_015 軽減税率対応(s-57)) by 藤本
'           : Rev 19.12.26 【保守】No.71 ～自動出荷確定＿異常終了～ by 松尾
'*******************************************************************************
    Dim apSql As String
    Dim apInsertSql As String
    Dim apValuesSql As String
    Dim apMsg As String
    Dim xArrDenpyoNo() As String
    Dim xIdx As Long
    Dim xCount As Long
    
    afCreateWIsanCheckTargetDenpyo = False
    
    'ワークの事前削除を行う
    apSql = " DELETE FROM [W_違算チェック_対象伝票] "
    apSql = apSql & " WHERE [作成日時] = '" & agStartDateTime & "'"
    apSql = apSql & "   AND  [AspitID] = '" & D_PROGRAM_ID & "'"

    If cAdoExecSql(apSql, False) = False Then
        ' 異常発生
        apMsg = "違算チェック用ワーク削除時エラー"
        dbErrDescription = Replace(dbErrDescription, "'", "")
        Call csPutLog("afCreateWIsanCheckTargetDenpyo", apMsg & " : " & dbErrDescription & " : " & apSql, D_ERR_LOGFILENAME, D_PUT_LOG)
        Call asErrorSet(apMsg)
        GoTo Error_Handler
        Exit Function
    End If
    
    xArrDenpyoNo = Split(apDenpyoNo, ",")

    apInsertSql = " INSERT INTO [W_違算チェック_対象伝票] ( "
    apInsertSql = apInsertSql & "   [作成日時] "
    apInsertSql = apInsertSql & " , [AspitID] "
    apInsertSql = apInsertSql & " , [企業CD] "
    apInsertSql = apInsertSql & " , [企業伝票番号] "
    apInsertSql = apInsertSql & ") VALUES "
    
    xCount = 0
    While xCount <= UBound(xArrDenpyoNo)
        ' SqlServerのInsert上限を考慮して 999件 ずつ処理
        For xIdx = 0 To 998
            If (xIdx + xCount) > UBound(xArrDenpyoNo) Then
                Exit For
            End If
            If xIdx > 0 Then
                apValuesSql = apValuesSql & " , "
            Else
                apValuesSql = ""
            End If
            apValuesSql = apValuesSql & "( "
            apValuesSql = apValuesSql & "  '" & agStartDateTime & "'"
            apValuesSql = apValuesSql & " ,'" & D_PROGRAM_ID & "'"
            apValuesSql = apValuesSql & " , " & apKigyoCd
            apValuesSql = apValuesSql & " , " & xArrDenpyoNo(xIdx + xCount)
            apValuesSql = apValuesSql & ") "
        Next
        apSql = apInsertSql & apValuesSql
        xCount = xCount + xIdx

        If cAdoExecSql(apSql, False) = False Then
            ' 異常発生
            apMsg = "違算チェック用ワーク作成時エラー"
            dbErrDescription = Replace(dbErrDescription, "'", "")
            Call csPutLog("afCreateWIsanCheckTargetDenpyo", apMsg & " : " & dbErrDescription & " : " & apSql, D_ERR_LOGFILENAME, D_PUT_LOG)
            Call asErrorSet(apMsg)
            GoTo Error_Handler
            Exit Function
        End If
    Wend

    afCreateWIsanCheckTargetDenpyo = True
    Exit Function

Error_Handler:
    Call csPutLog("afCreateWIsanCheckTargetDenpyo", "異常終了", D_LOGFILENAME, D_PUT_LOG)
End Function


'*******************************************************************************
' 関数名    : Function afUpdateNyusyukkaYoteiDenpyo
' 処理概要  : 入出荷予定伝票を更新
' 引数      : apKigyoCd  : 企業CD
'           : apDenpyoNo : 企業伝票番号文字列(IN句用)
' 戻り値    : True:正常 False:異常
' 更新履歴  : 2006/10/20 Rev6.10.20 by 安倍 新規作成
'*******************************************************************************
Function afUpdateNyusyukkaYoteiDenpyo(ByVal apKigyoCd As String, ByVal apDenpyoNo As String) As Boolean
    Dim apSql As String
    Dim apMsg As String

    On Error GoTo Error_Handler
    afUpdateNyusyukkaYoteiDenpyo = False

    If agintTransFlg = D_TRANS_NO_EXIST Then
        ' トランザクション未発生なので処理しない
        Exit Function
    End If

    apSql = "update S_入出荷予定伝票HF set "
    apSql = apSql & " 出荷確定ﾌﾗｸﾞ = 1 "
    apSql = apSql & " , 出荷修正ﾌﾗｸﾞ = 1 "
    apSql = apSql & " , ﾕｰｻﾞID = '" & D_PROGRAM_ID & "' "
    apSql = apSql & " , 更新日付 = '" & agStartDateTime & "' "
    apSql = apSql & " where 企業CD = " & apKigyoCd
    apSql = apSql & " and 企業伝票番号 in (" & apDenpyoNo & ") "

    If cAdoExecSql(apSql, False) = False Then
        ' 異常発生
        apMsg = "入出荷予定伝票更新時エラー"
        dbErrDescription = Replace(dbErrDescription, "'", "")
        Call csPutLog("afUpdateNyusyukkaYoteiDenpyo", apMsg & " : " & dbErrDescription & " : " & apSql, D_ERR_LOGFILENAME, D_PUT_LOG)
        Call asErrorSet(apMsg)
        GoTo Error_Handler
        Exit Function
    End If

    afUpdateNyusyukkaYoteiDenpyo = True
    Exit Function

Error_Handler:
    Call csPutLog("afUpdateNyusyukkaYoteiDenpyo", "異常終了", D_LOGFILENAME, D_PUT_LOG)
End Function


Function afExecuteProcedure() As Boolean
'*******************************************************************************
' 関数名    : Function afExecuteProcedure
' 処理概要  : ﾌﾟﾛｼｰｼﾞｬ[PW_違算チェック_複数伝票]を起動
' 引数      : 無し
' 戻り値    : True:正常 False:異常
'           : Rev 19.4.23  No.18_015 軽減税率対応(s-57) by 藤本
'*******************************************************************************
Dim xObjCommand As Variant 'ｺﾏﾝﾄﾞ
Dim xErrCd      As Integer 'ｴﾗｰCD

On Error GoTo Error_Handler

    afExecuteProcedure = False

    'ｵﾌﾞｼﾞｪｸﾄ生成
    Set xObjCommand = CreateObject("ADODB.Command")
    
    'PB_勤怠ｻﾌﾞ更新
    With xObjCommand
        'ｺﾈｸﾄ
        Set .ActiveConnection = adoConn
        'TimeOut時間の設定
        .CommandTimeout = TIME_OUT
        'ｺﾏﾝﾄﾞﾀｲﾌﾟをｽﾄｱﾄﾞに設定
        .CommandType = 4
        'ｽﾄｱﾄﾞ名設定
        .CommandText = "PW_違算チェック_複数伝票"
        'ﾊﾟﾗﾒｰﾀ設定
        .Parameters.Append .CreateParameter("Return_Value", adInteger, 4)                   '結果戻り値
        .Parameters.Append .CreateParameter("AspitID", adVarChar, adParamInput, 60, D_PROGRAM_ID)     'AspitID
        .Parameters.Append .CreateParameter("CreateDateTime", adVarChar, adParamInput, 19, agStartDateTime)  '作成日時
        
        '実行
        .Execute
    End With
        
    'ｴﾗｰｺｰﾄﾞｾｯﾄ
    xErrCd = xObjCommand.Parameters("Return_Value").Value

    'ｴﾗｰﾁｪｯｸ
    If xErrCd <> 0 Then
        Call asErrorSet("ﾌﾟﾛｼｰｼﾞｬ[PW_違算チェック_複数伝票]の起動に失敗しました。【エラーコード】：" & xErrCd)
        Call csPutLog("afExecuteProcedure", "ﾌﾟﾛｼｰｼﾞｬ[PW_違算チェック_複数伝票]の起動に失敗しました【作成日時】:" & agStartDateTime & "【AspitID】:" & D_PROGRAM_ID, D_LOGFILENAME)
        Exit Function
    End If

    afExecuteProcedure = True
    
    Exit Function

Error_Handler:
    Call asErrorSet(Err.Description)
    Call csPutLog("afExecuteProcedure", "異常終了 : " & Err.Description, D_LOGFILENAME, D_PUT_LOG)
End Function

Function afExecuteProcedureUriageDenpyoUpdate(ByVal apKigyoCode As String, ByRef apSyukkaTaisyo() As String) As Boolean
'*******************************************************************************
' 関数名    : Function afExecuteProcedure
' 処理概要  : ﾌﾟﾛｼｰｼﾞｬ[PJ_売上伝票更新]を起動
' 引数      : 無し
' 戻り値    : True:正常 False:異常
'           : Rev 24.11.28 V2A9-868 納品明細書の改正電子帳簿保存法対応（s-1257） by 横尾
'*******************************************************************************
Dim xObjCommand As Variant 'ｺﾏﾝﾄﾞ
Dim xErrCd      As Integer 'ｴﾗｰCD
Dim apIdx As Long

On Error GoTo Error_Handler

    afExecuteProcedureUriageDenpyoUpdate = False

    For apIdx = 1 To UBound(apSyukkaTaisyo, 2)
    
        'ｵﾌﾞｼﾞｪｸﾄ生成
        Set xObjCommand = CreateObject("ADODB.Command")
        
        With xObjCommand
            'ｺﾈｸﾄ
            Set .ActiveConnection = adoConn
            'TimeOut時間の設定
            .CommandTimeout = TIME_OUT
            'ｺﾏﾝﾄﾞﾀｲﾌﾟをｽﾄｱﾄﾞに設定
            .CommandType = 4
            'ｽﾄｱﾄﾞ名設定
            .CommandText = "PJ_売上伝票更新"
            'ﾊﾟﾗﾒｰﾀ設定
            .Parameters.Append .CreateParameter("Return_Value", adInteger, 4)                                                                        '結果戻り値
            .Parameters.Append .CreateParameter("kigyoCD", adInteger, adParamInput, 8, apKigyoCode)                                                  '企業CD
            .Parameters.Append .CreateParameter("kigyoDenpyoNo", adInteger, adParamInput, 8, apSyukkaTaisyo(E_SyukkaTaisyo.m_KigyoDenpyoNo, apIdx))  '企業伝票番号
            
            '実行
            .Execute
        End With
            
        'ｴﾗｰｺｰﾄﾞｾｯﾄ
        xErrCd = xObjCommand.Parameters("Return_Value").Value
    
        'ｴﾗｰﾁｪｯｸ
        If xErrCd <> 0 Then
            Call asErrorSet("ﾌﾟﾛｼｰｼﾞｬ[PJ_売上伝票更新]の起動に失敗しました。【エラーコード】：" & xErrCd)
            Call csPutLog("afExecuteProcedureUriageDenpyoUpdate", "ﾌﾟﾛｼｰｼﾞｬ[PJ_売上伝票更新]の起動に失敗しました【作成日時】:" & agStartDateTime & "【AspitID】:" & D_PROGRAM_ID, D_LOGFILENAME)
            Exit Function
        End If
        
    Next apIdx
    
    afExecuteProcedureUriageDenpyoUpdate = True
    
    Exit Function

Error_Handler:
    Call asErrorSet(Err.Description)
    Call csPutLog("afExecuteProcedureUriageDenpyoUpdate", "異常終了 : " & Err.Description, D_LOGFILENAME, D_PUT_LOG)
End Function

Sub asSetLogData(ByRef apInfo() As String)
'************************************************************************
' 関数名　　: asSetLogData()
' 機能概要　: L_メールF登録用ﾒｯｾｰｼﾞ作成
' 引数　　　: apInfo : コントロールマスタデータ配列
' 戻り値　　: なし
' 備考　　　:
' 更新履歴　: 2006/10/20 Rev6.10.20 by 安倍 新規作成
'************************************************************************
    Dim apIdx As Long
    Dim apstrMail As String
    Dim aplngCnt As Long

    ' エラーメッセージ配列から要素数を取得
    aplngCnt = cGetArrayCount2(agstrError)

    ReDim Preserve agstrLogData(6, aplngCnt + 4)

    For apIdx = 0 To UBound(agstrLogData, 2)
        agstrLogData(0, apIdx) = D_PROGRAM_ID   'ﾌﾟﾛｸﾞﾗﾑID
        agstrLogData(1, apIdx) = apInfo(E_InfoControlMaster.m_MailAddress, 0)
        agstrLogData(2, apIdx) = ""         'ﾌｧｲﾙ名
        agstrLogData(3, apIdx) = apIdx      '行番号
        agstrLogData(4, apIdx) = ""         '企業名
        agstrLogData(5, apIdx) = ""         '営業所名

        If agErrorFlg = False Then
            ' 異常終了時
            Select Case apIdx
                Case 0
                    agstrLogData(6, apIdx) = "～自動出荷確定_異常終了～"
                Case 1
                    agstrLogData(6, apIdx) = "データ更新処理で以下のエラーが発生しました"
                Case aplngCnt + 2
                    agstrLogData(6, apIdx) = "処理開始時間：" & agStartDateTime
                Case aplngCnt + 3
                    agstrLogData(6, apIdx) = "処理終了時間：" & agEndDateTime
                Case aplngCnt + 4
                    agstrLogData(3, apIdx) = 99999
                    agstrLogData(6, apIdx) = "データ更新処理は､上記エラーの為失敗しました"
                Case Else
                    agstrLogData(6, apIdx) = agstrError(apIdx - 2)
            End Select
        Else
            ' 正常処理時
            Select Case apIdx
                Case 0
                    agstrLogData(6, apIdx) = "～出荷データ更新_結果報告～"
                Case 1
                    agstrLogData(6, apIdx) = "正常終了"
                Case aplngCnt + 2
                    agstrLogData(6, apIdx) = "処理開始時間：" & agStartDateTime
                Case aplngCnt + 3
                    agstrLogData(6, apIdx) = "処理終了時間：" & agEndDateTime
                Case aplngCnt + 4
                    agstrLogData(3, apIdx) = 99999
                    agstrLogData(6, apIdx) = ""
                Case Else
                    agstrLogData(6, apIdx) = agstrError(apIdx - 2)
            End Select
        End If

    Next apIdx

    ' 作成した文字配列をL_メールFに登録
    Call csLMailSet(agstrLogData())
    Exit Sub
End Sub

Sub asErrorSet(ByRef apstrMsg As Variant)
'********************************************************************************
'*  関数名　　: asErrorSet
'*  機能概要　: ｴﾗｰﾒｯｾｰｼﾞｾｯﾄ
'*  引数　　　: apstrMsg: メッセージ文字列
'*  戻り値　　: なし
'*  更新履歴　: 2006/10/20 Rev6.10.20 by 安倍 新規作成
'********************************************************************************
    Dim aplngIdx As Long

    aplngIdx = cGetArrayCount2(agstrError)
    ReDim Preserve agstrError(aplngIdx)
    agstrError(aplngIdx) = Replace(apstrMsg, "'", "")
End Sub






