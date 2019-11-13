Attribute VB_Name = "gkp110"
Option Explicit
Option Base 0
'************************************************************************
'* プログラム名 : 買掛締処理
'* 更新履歴　   : 2001/04/17 Ver 001 版数を001とする  by 中本
'*              : 2006/03/13 Rev 6.3.13 PK_買掛締の廃止(処理ﾙｰﾌﾟの変更) by 山村
'*              : 2010/12/22 Rev 10.12.22 部門別買掛締対応(ストアド修正のみ) by 鈴木
'*              : 2012/06/15 Rev 12.6.15 締解除のエラー処理バグ(On error next追加)対応 by 山村
'*              : 2013/07/03 Rev 13.7.3 センターフィー対応（広島駅弁当） by 酒匂
'*              : Rev 16.7.25 仕入アップロードで作成されたｾﾝﾀｰﾌｨｰ伝票の買掛締解除対応 by 森川
'*              : Rev 19.7.26 No.18_015 軽減税率対応(s-57) - ②受発注：入力機能 by 鈴木
'************************************************************************

'■ 変数宣言
Private aplngKigyoCd    As Long     '企業CD
Private apstrShimeYm    As String   '締年月
Private apstrUserID     As String   'ﾕｰｻﾞｰID
Private apintAspitType  As Integer  '起動元判断
Private apintShimeKbn   As Integer  '締区分(0:本締,1:仮締)
Private apintSyoriKbn   As Integer  '処理区分(0:締,1:締解除)

Private agLogFlg        As String   'ﾛｸﾞ出力判断ﾌﾗｸﾞ


Private Sub Main()
'************************************************************************
'* 関数名　　: Main()
'* 版数　　　: 001
'* 機能概要　: 買掛締処理
'* 引数　　　:
'* 戻り値　　:
'* 備考　　　:
'* 更新履歴　: 2001/04/17 Ver 001 版数を001とする  by 中本
'************************************************************************
    Dim xCommand As String      'ｺﾏﾝﾄﾞ引数
    
    'ログ出力フラグ取得
    agLogFlg = Trim(INIGetSettingString("LOG", "GKP110", CurDir & "\CONST.INI"))
    If agLogFlg = "" Then agLogFlg = "0"
    
    '**** LOG ****
    Call csPutLog("Main", "処理開始", "gkp110", CInt(agLogFlg))
   
    '引数チェック
    xCommand = Command()
    If xCommand = "" Then
        Call csPutLog("Main", "引数が設定されていません", "Err_gkp110")
        Exit Sub
    End If
    
    '**** LOG ****
    Call csPutLog("Main", "引数：" & xCommand, "gkp110", CInt(agLogFlg))
    
    '引数取得
    aplngKigyoCd = CLng(Left(xCommand, 8))              '起動企業
    apstrShimeYm = Mid(xCommand, 9, 7)                  '締年月
    apstrUserID = Trim(Mid(xCommand, 16, 8))
    apintAspitType = Mid(xCommand, 24, 1)               '起動元ﾌﾗｸﾞ
    If Len(xCommand) = 26 Then
        apintShimeKbn = CInt(Mid(xCommand, 25, 1))          '締区分
        apintSyoriKbn = CInt(Mid(xCommand, 26, 1))          '処理区分
    Else
        apintShimeKbn = 0
        apintSyoriKbn = 0
    End If
    
    'DB接続
    If Not (cfConnectDatabase2(apintAspitType)) Then
        Call csPutLog("Main", "ﾃﾞｰﾀﾍﾞｰｽ接続失敗", "Err_gkp110")
        Exit Sub
    End If
    
    If apintSyoriKbn = 0 Then
        '買掛締処理
        Call asShimeSyori
    Else
        '締解除処理
        Call asShimeKaijo
    End If
    
    'DB接続解除
    Call cfCloseDatabase
    
    '**** LOG ****
    Call csPutLog("Main", "処理終了", "gkp110", CInt(agLogFlg))

End Sub


Private Sub asShimeSyori()
'************************************************************************
'*  関数名　　: Private Sub asShimeSyori()
'*  版数　　　: 001
'*  機能概要　: 買掛締処理
'*  引数　　　:
'*  戻り値　　:
'*  備考　　　:
'*  更新履歴　: 2006/03/13 Ver 001 版数を001とする  by 山村
'************************************************************************
    Dim xSql As String  'SQL
    Dim xIdx As Integer 'インデックス
    Dim xMsg As String  '処理メッセージ
    Dim xStatus As Integer
    Dim xTblNm As String
    Dim xSimeTaisyo() As String '締対象仕入先
    
    Const COL_SIIRECD As Integer = 0
    Const COL_SHIMEBI As Integer = 1
    Const COL_KEISANKBN As Integer = 2

    '**** LOG ****
    Call csPutLog("asShimeSyori", "買掛締処理　【企業】" & aplngKigyoCd, "gkp110", CInt(agLogFlg))
    
    '処理対象テーブル名をセット
    If apintShimeKbn = 0 Then
        xTblNm = "WS_買掛締め管理"
    Else
        xTblNm = "WS_買掛仮締め管理"
    End If
    
    '処理対象仕入先の一覧を取得
    xSql = ""
    xSql = xSql & "SELECT TBL_MAIN.仕入先CD"
    xSql = xSql & "     , TBL_MAIN.締年月日"
    xSql = xSql & "     , M_企業仕入先.消費税計算区分"
    xSql = xSql & "  FROM " & xTblNm & " AS TBL_MAIN"
    xSql = xSql & "  LEFT JOIN"
    xSql = xSql & "       M_企業仕入先"
    xSql = xSql & "    ON TBL_MAIN.企業CD=M_企業仕入先.企業CD"
    xSql = xSql & "   AND TBL_MAIN.仕入先CD=M_企業仕入先.仕入先CD"
    xSql = xSql & " WHERE TBL_MAIN.企業CD=" & aplngKigyoCd
    xSql = xSql & "   AND 処理ｽﾃｰﾀｽ = 0"
    xSql = xSql & " ORDER BY"
    xSql = xSql & "        TBL_MAIN.仕入先CD "
    Select Case cDaoSel2Mem(xSql, xSimeTaisyo())
        Case SQL_DATA_NONE
            '**** LOG ****
            Call csPutLog("asShimeSyori", "ﾃﾞｰﾀが取得できませんでした" & "　【SQL】" & xSql, "Err_gkp110")
            Exit Sub
        Case SQL_NG
            '**** LOG ****
            Call csPutLog("asShimeSyori", dbErrDescription & "　【SQL】" & xSql, "Err_gkp110")
            Exit Sub
    End Select
    
On Error Resume Next
    
    '▽▽▽▽▽ 仕入先別ループ処理 ▽▽▽▽▽
    For xIdx = 0 To UBound(xSimeTaisyo, 2)
        
        '**** LOG ****
        Call csPutLog("asShimeSyori", "開始処理ｽﾃｰﾀｽ更新　【企業】" & aplngKigyoCd, "gkp110", CInt(agLogFlg))
        
        '処理ステータス更新
        xSql = ""
        xSql = xSql & "UPDATE " & xTblNm
        xSql = xSql & "   SET 処理ｽﾃｰﾀｽ = 1"
        xSql = xSql & "     , 処理開始日 = '" & Format(Now, "yyyy/mm/dd hh:nn:ss") & "'"
        xSql = xSql & "     , 処理ﾒｯｾｰｼﾞ = '締処理実行中・・・'"
        xSql = xSql & " WHERE 企業CD = " & aplngKigyoCd
        xSql = xSql & "   AND 仕入先CD = " & xSimeTaisyo(COL_SIIRECD, xIdx)
        xSql = xSql & "   AND 締年月日 = '" & xSimeTaisyo(COL_SHIMEBI, xIdx) & "'"
        adoConn.Execute xSql
        
        xStatus = 9
        
        '**** LOG ****
        Call csPutLog("asShimeSyori", "買掛締処理　【仕入先】" & xSimeTaisyo(COL_SIIRECD, xIdx), "gkp110", CInt(agLogFlg))
        
        'ストアド処理実行
        With adoCmd
            'ｺﾈｸﾄ
            .ActiveConnection = adoConn
            'ｺﾏﾝﾄﾞﾀｲﾌﾟをｽﾄｱﾄﾞに設定
            .CommandType = adCmdStoredProc
            'ｽﾄｱﾄﾞ名設定
            .CommandText = "PK_買掛締F作成"
            .CommandTimeout = 120
            'ﾊﾟﾗﾒｰﾀ設定
            .Parameters.Append .CreateParameter("ShimeKbn", 3, 1, , apintShimeKbn)      '締区分
            .Parameters.Append .CreateParameter("KigyoCd", 3, 1, , aplngKigyoCd)        '企業CD
            .Parameters.Append .CreateParameter("vcrShimeYM", 200, 1, 7, Left(xSimeTaisyo(COL_SHIMEBI, xIdx), 7))   '締年月
            .Parameters.Append .CreateParameter("vcrShimeD", 200, 1, 2, Right(xSimeTaisyo(COL_SHIMEBI, xIdx), 2))   '締日
            .Parameters.Append .CreateParameter("ShiiresakiCode", 3, 1, , xSimeTaisyo(COL_SIIRECD, xIdx))   '仕入先CD
            .Parameters.Append .CreateParameter("TaxKeisanKubun", 3, 1, , xSimeTaisyo(COL_KEISANKBN, xIdx)) '消費税計算区分
            .Parameters.Append .CreateParameter("UserID", 200, 1, 8, apstrUserID)       'ﾕｰｻﾞｰID
            .Parameters.Append .CreateParameter("AspitID", 200, 1, 60, "gkp110" & apstrUserID)  'AspitID
            .Parameters.Append .CreateParameter("intRetFlg", 3, 4)                      '戻り値
            .Parameters.Append .CreateParameter("intErrorNo", 3, 4)                     'エラーCD
            '実行
            .Execute
            
            '戻り値判定
            Select Case adoCmd.Parameters("intRetFlg").Value
                Case 5
                    xMsg = "　前月買掛残高の取得に失敗しました"
                Case 6
                    xMsg = "　当月支払高の取得に失敗しました"
                Case 7
                    xMsg = "　当月仕入高、当月仕入消費税高の取得に失敗しました"
                Case 8
                    xMsg = "　本部当月消費税高、店舗当月消費税高の取得に失敗しました"
                Case 9
                    xMsg = "　最新伝票番号の取得に失敗しました"
                Case 10
                    xMsg = "　仕入最終伝票番号の更新に失敗しました"
                Case 11
                    xMsg = "　S_仕入伝票HFの作成に失敗しました"
                Case 12
                    xMsg = "　S_仕入伝票MFの作成に失敗しました"
                Case 13
                    xMsg = "　S_買掛締Fの作成に失敗しました"
                Case 14
                    xMsg = "　ｾﾝﾀｰﾌｨｰ対象ﾃﾞｰﾀの取得に失敗しました"
                Case 15
                    xMsg = "　S_売上伝票HFの作成に失敗しました"
                Case 16
                    xMsg = "　S_売上伝票MFの作成に失敗しました"
                Case 17
                    xMsg = "　S_ｾﾝﾀｰﾌｨｰ伝票の作成に失敗しました"
                Case Else
                    If Err.Number = 0 Then
                        xMsg = "正常に終了しました"
                        xStatus = 2
                    Else
                        xMsg = "処理が失敗しました"
                    End If
            End Select
            
            'エラーチェック
            If Err.Number <> 0 Then
               Call csPutLog("PK_買掛締F作成", Err.Description & "　【SQL】" & aplngKigyoCd & " 【仕入先】" & xSimeTaisyo(COL_SIIRECD, xIdx) & " 【締日】" & xSimeTaisyo(COL_SHIMEBI, xIdx), "Err_gkp110")
            End If
           
            Set adoCmd = Nothing
        End With
           
        '**** LOG ****
        Call csPutLog("asShimeSyori", "終了処理ｽﾃｰﾀｽ更新　【企業】" & aplngKigyoCd, "gkp110", CInt(agLogFlg))
        
        '処理ステータス更新
        xSql = ""
        xSql = xSql & "UPDATE " & xTblNm
        xSql = xSql & "   SET 処理ｽﾃｰﾀｽ = " & xStatus
        xSql = xSql & "     , 処理終了日 = '" & Format(Now, "yyyy/mm/dd hh:nn:ss") & "'"
        xSql = xSql & "     , 処理ﾒｯｾｰｼﾞ = '" & xMsg & "'"
        xSql = xSql & " WHERE 企業CD = " & aplngKigyoCd
        xSql = xSql & "   AND 仕入先CD = " & xSimeTaisyo(COL_SIIRECD, xIdx)
        xSql = xSql & "   AND 締年月日 = '" & xSimeTaisyo(COL_SHIMEBI, xIdx) & "'"
        adoConn.Execute xSql
        
    Next
    '△△△△△ 仕入先別ループ処理 △△△△△
    
On Error GoTo 0
    
End Sub



Private Sub asShimeKaijo()
'************************************************************************
'*  関数名　　: Private Sub asShimeKaijo()
'*  版数　　　: 001
'*  機能概要　: 買掛締解除
'*  引数　　　:
'*  戻り値　　:
'*  備考　　　:
'*  更新履歴　: 2010/08/18 Ver 001 版数を001とする  by 山村
'*  更新履歴　: 2013/07/03 Rev 13.7.3 センターフィー対応（広島駅弁当） by 酒匂
'************************************************************************
    Dim xSql As String  'SQL
    Dim xIdx As Integer
    Dim xMsg As String
    Dim xStatus As Integer
    Dim xTblNm As String
    Dim xTblNm2 As String
    Dim xSeisansiirebi As String
    Dim xSimeTaisyo() As String '締対象仕入先
    
    Const COL_SIIRECD As Integer = 0
    Const COL_SHIMEBI As Integer = 1
    Const COL_KEISANKBN As Integer = 2
    Const COL_SYONINKBN As Integer = 3

On Error Resume Next

    '**** LOG ****
    Call csPutLog("asShimeKaijo", "買掛締解除処理　【企業】" & aplngKigyoCd, "gkp110", CInt(agLogFlg))
    
    '処理対象テーブル名をセット
    If apintShimeKbn = 0 Then
        xTblNm = "WS_買掛締め管理"
        xTblNm2 = "S_買掛締F"
    Else
        xTblNm = "WS_買掛仮締め管理"
        xTblNm2 = "S_買掛仮締F"
    End If
    
    '締解除対象の仕入先一覧を取得
    xSql = ""
    xSql = xSql & "SELECT TBL_MAIN.仕入先CD"
    xSql = xSql & "     , TBL_MAIN.締年月日"
    xSql = xSql & "     , M_企業仕入先.消費税計算区分"
    xSql = xSql & "     , IsNull(M_企業仕入先.買掛締承認区分, 0)"
    xSql = xSql & "  FROM " & xTblNm & " AS TBL_MAIN"
    xSql = xSql & "  LEFT JOIN"
    xSql = xSql & "       M_企業仕入先"
    xSql = xSql & "    ON TBL_MAIN.企業CD = M_企業仕入先.企業CD"
    xSql = xSql & "   AND TBL_MAIN.仕入先CD = M_企業仕入先.仕入先CD"
    xSql = xSql & " WHERE TBL_MAIN.企業CD = " & aplngKigyoCd
    xSql = xSql & "   AND 処理ｽﾃｰﾀｽ = 0"
    xSql = xSql & " ORDER BY TBL_MAIN.仕入先CD"
    Select Case cDaoSel2Mem(xSql, xSimeTaisyo())
        Case SQL_DATA_NONE
            '**** LOG ****
            Call csPutLog("asShimeKaijo", "締解除対象データが取得できませんでした" & "　【SQL】" & xSql, "Err_gkp110")
            Exit Sub
        Case SQL_NG
            '**** LOG ****
            Call csPutLog("asShimeKaijo", dbErrDescription & "　【SQL】" & xSql, "Err_gkp110")
            Exit Sub
    End Select
    
    '▽▽▽▽▽ 仕入先別ループ処理 ▽▽▽▽▽
    For xIdx = 0 To UBound(xSimeTaisyo, 2)
        
        '**** LOG ****
        Call csPutLog("asShimeSyori", "開始処理ｽﾃｰﾀｽ更新　【仕入先】" & xSimeTaisyo(COL_SIIRECD, xIdx), "gkp110", CInt(agLogFlg))
        
        '変数初期化
        xMsg = ""
        xStatus = 9
        
        '処理ステータス更新
        xSql = ""
        xSql = xSql & "UPDATE " & xTblNm
        xSql = xSql & "   SET 処理ｽﾃｰﾀｽ = 1"
        xSql = xSql & "     , 処理開始日 = '" & Format(Now, "yyyy/mm/dd hh:nn:ss") & "'"
        xSql = xSql & "     , 処理ﾒｯｾｰｼﾞ = '締解除処理実行中・・・'"
        xSql = xSql & " WHERE 企業CD = " & aplngKigyoCd
        xSql = xSql & "   AND 仕入先CD = " & xSimeTaisyo(COL_SIIRECD, xIdx)
        xSql = xSql & "   AND 締年月日 = '" & xSimeTaisyo(COL_SHIMEBI, xIdx) & "'"
        adoConn.Execute xSql
        
        '●トランザクション開始●
        adoConn.BeginTrans
        
        '締ファイルを削除
        xSql = ""
        xSql = xSql & "DELETE "
        xSql = xSql & "  FROM " & xTblNm2
        xSql = xSql & " WHERE 企業CD = " & aplngKigyoCd
        xSql = xSql & "   AND 仕入先CD = " & xSimeTaisyo(COL_SIIRECD, xIdx)
        xSql = xSql & "   AND 買掛締年月日 = '" & xSimeTaisyo(COL_SHIMEBI, xIdx) & "'"
        adoConn.Execute xSql
        If Err <> 0 Then
            dbErrDescription = Err.Description
            '●ロールバック●
            adoConn.RollbackTrans
            '**** LOG ****
            Call csPutLog("asShimeKaijo", dbErrDescription & "　【SQL】" & xSql, "Err_gkp110")
            xMsg = "締ファイルの削除に失敗しました"
        Else
            
            '精算仕入日取得
            If Right(xSimeTaisyo(COL_SHIMEBI, xIdx), 2) = "99" Then
                xSeisansiirebi = Format(DateAdd("d", -1, DateAdd("m", 1, Left(xSimeTaisyo(COL_SHIMEBI, xIdx), 8) & "01")), "yyyy/mm/dd")
            Else
                xSeisansiirebi = xSimeTaisyo(COL_SHIMEBI, xIdx)
            End If
            
            If CInt(xSimeTaisyo(COL_SYONINKBN, xIdx)) = 0 Or apintShimeKbn = 1 Then
                
                '**** LOG ****
                Call csPutLog("asShimeSyori", "伝票明細削除　【仕入先】" & xSimeTaisyo(COL_SIIRECD, xIdx), "gkp110", CInt(agLogFlg))
                
                '消費税調整伝票(明細)削除
                xSql = ""
                xSql = xSql & "DELETE "
                xSql = xSql & "  FROM S_仕入伝票MF"
                xSql = xSql & " WHERE 企業CD = " & aplngKigyoCd
                xSql = xSql & "   AND 企業伝票番号 IN ("
                xSql = xSql & "       SELECT 企業伝票番号 FROM S_仕入伝票HF"
                xSql = xSql & "        WHERE 企業CD = " & aplngKigyoCd
                xSql = xSql & "          AND 仕入先CD = " & xSimeTaisyo(COL_SIIRECD, xIdx)
                xSql = xSql & "          AND 精算仕入日 = '" & xSeisansiirebi & "'"
                xSql = xSql & "          AND 伝票区分 = 2)"
                adoConn.Execute xSql
                If Err <> 0 Then
                    dbErrDescription = Err.Description
                    '●ロールバック●
                    adoConn.RollbackTrans
                    '**** LOG ****
                    Call csPutLog("asShimeKaijo", dbErrDescription & "　【SQL】" & xSql, "Err_gkp110")
                    xMsg = "伝票明細の削除に失敗しました"
                Else
                    '**** LOG ****
                    Call csPutLog("asShimeSyori", "伝票ヘッダ削除　【仕入先】" & xSimeTaisyo(COL_SIIRECD, xIdx), "gkp110", CInt(agLogFlg))
                    
                    '消費税調整伝票(サブヘッダ)削除
                    xSql = ""
                    xSql = xSql & "DELETE "
                    xSql = xSql & "  FROM S_仕入伝票ｻﾌﾞHF"
                    xSql = xSql & " WHERE 企業CD = " & aplngKigyoCd
                    xSql = xSql & "   AND 企業伝票番号 IN ("
                    xSql = xSql & "       SELECT 企業伝票番号 FROM S_仕入伝票HF"
                    xSql = xSql & "        WHERE 企業CD = " & aplngKigyoCd
                    xSql = xSql & "          AND 仕入先CD = " & xSimeTaisyo(COL_SIIRECD, xIdx)
                    xSql = xSql & "          AND 精算仕入日 = '" & xSeisansiirebi & "'"
                    xSql = xSql & "          AND 伝票区分 = 2)"
                    adoConn.Execute xSql
                    If Err <> 0 Then
                        dbErrDescription = Err.Description
                        '●ロールバック●
                        adoConn.RollbackTrans
                        xMsg = "伝票サブヘッダの削除に失敗しました"
                        '**** LOG ****
                        Call csPutLog("asShimeKaijo", dbErrDescription & "　【SQL】" & xSql, "Err_gkp110")
                    Else
                        '消費税調整伝票(ヘッダ)削除
                        xSql = ""
                        xSql = xSql & "DELETE "
                        xSql = xSql & "  FROM S_仕入伝票HF"
                        xSql = xSql & " WHERE 企業CD = " & aplngKigyoCd
                        xSql = xSql & "   AND 仕入先CD = " & xSimeTaisyo(COL_SIIRECD, xIdx)
                        xSql = xSql & "   AND 精算仕入日 = '" & xSeisansiirebi & "'"
                        xSql = xSql & "   AND 伝票区分 = 2"
                        adoConn.Execute xSql
                        If Err <> 0 Then
                            dbErrDescription = Err.Description
                            '●ロールバック●
                            adoConn.RollbackTrans
                            xMsg = "伝票ヘッダの削除に失敗しました"
                            '**** LOG ****
                            Call csPutLog("asShimeKaijo", dbErrDescription & "　【SQL】" & xSql, "Err_gkp110")
                        Else
                            'ｾﾝﾀｰﾌｨｰ関連伝票の0Update　Rev 13.7.13
                            If asShimeKaijoCenterfee(Left(xSimeTaisyo(COL_SHIMEBI, xIdx), 7), xSimeTaisyo(COL_SIIRECD, xIdx), xMsg) = False Then
                                '●ロールバック●
                                adoConn.RollbackTrans
                            Else
                                '●コミット●
                                adoConn.CommitTrans
                                xMsg = "締解除が正常に終了しました"
                                xStatus = 2
                            End If
                        End If
                    End If
                End If
            Else
                '●コミット●
                adoConn.CommitTrans
                xMsg = "締解除が正常に終了しました"
                xStatus = 2
            End If
            
        End If
           
        '**** LOG ****
        Call csPutLog("asShimeSyori", "終了処理ｽﾃｰﾀｽ更新　【仕入先】" & xSimeTaisyo(COL_SIIRECD, xIdx), "gkp110", CInt(agLogFlg))
        
        '処理ステータス更新
        xSql = ""
        xSql = xSql & "UPDATE " & xTblNm
        xSql = xSql & "   SET 処理ｽﾃｰﾀｽ = " & xStatus
        xSql = xSql & "     , 処理終了日 = '" & Format(Now, "yyyy/mm/dd hh:nn:ss") & "'"
        xSql = xSql & "     , 処理ﾒｯｾｰｼﾞ = '" & xMsg & "'"
        xSql = xSql & " WHERE 企業CD = " & aplngKigyoCd
        xSql = xSql & "   AND 仕入先CD = " & xSimeTaisyo(COL_SIIRECD, xIdx)
        xSql = xSql & "   AND 締年月日 = '" & xSimeTaisyo(COL_SHIMEBI, xIdx) & "'"
        
        adoConn.Execute xSql
        
    Next
    '△△△△△ 仕入先別ループ処理 △△△△△
    
End Sub


Private Function asShimeKaijoCenterfee(vShimeYM, vShiiresakiCd, rMsg)
'************************************************************************
'*  関数名　　: Private Sub asShimeKaijo()
'*  機能概要　: 買掛締解除にともなうｾﾝﾀｰﾌｨｰ関連伝票の0Update
'*  引数　　　: vShimeYM(IN) 締処理対象年月
'*  引数　　　: vShiiresakiCd(IN) 仕入先CD
'*      　　　: rMsg(OUT)    処理結果メッセージ
'*  戻り値　　: True 成功　false 失敗
'*  備考　　　: 仕入アップロードで作成されたｾﾝﾀｰﾌｨｰ伝票は0UPDATEの対象外とする
'*  更新履歴　: 2013/07/03 Rev 13.7.3 センターフィー対応（広島駅弁当） by 酒匂
'*  　　　　　: Rev 16.7.25 仕入アップロードで作成されたｾﾝﾀｰﾌｨｰ伝票の買掛締解除対応 by 森川
'************************************************************************
Const X_CON_KAIKAESHIME_DENPYOSAKUSEIKUBUN_SAKUSEI = 1  'M_ｾﾝﾀｰﾌｨｰ.買掛締時伝票作成区分（0:作成しない 1：作成する）
Dim xSql As String
Dim xWhere As String
Dim xNow As String
Dim xCnt As Integer


    asShimeKaijoCenterfee = False
        
    xNow = Format(Now, "yyyy/mm/dd hh:nn:ss")
    
    'WHERE文作成
    xWhere = " 企業CD = " & aplngKigyoCd
    xWhere = xWhere & " AND 企業伝票番号 IN ("
    xWhere = xWhere & "     SELECT 企業伝票番号 FROM S_ｾﾝﾀｰﾌｨｰ伝票"
    xWhere = xWhere & "         WHERE 企業CD = " & aplngKigyoCd
    xWhere = xWhere & "         AND 年月 = '" & vShimeYM & "'"
    xWhere = xWhere & "         AND 仕入先CD = " & vShiiresakiCd
    xWhere = xWhere & "         AND EXISTS ( "
    xWhere = xWhere & "             SELECT * FROM M_ｾﾝﾀｰﾌｨｰ "
    xWhere = xWhere & "             WHERE M_ｾﾝﾀｰﾌｨｰ.企業CD = S_ｾﾝﾀｰﾌｨｰ伝票.企業CD "
    xWhere = xWhere & "               AND M_ｾﾝﾀｰﾌｨｰ.仕入先CD = S_ｾﾝﾀｰﾌｨｰ伝票.仕入先CD "
    xWhere = xWhere & "               AND M_ｾﾝﾀｰﾌｨｰ.買掛締時伝票作成区分 = " & X_CON_KAIKAESHIME_DENPYOSAKUSEIKUBUN_SAKUSEI
    xWhere = xWhere & "             ) "
    xWhere = xWhere & "     )"
    
    'S_仕入伝票HFの更新
    xSql = ""
    xSql = xSql & "UPDATE S_仕入伝票HF"
    xSql = xSql & "   SET 店舗伝票合計金額                    = 0"
    xSql = xSql & "     , 店舗伝票外税対象金額                = 0"
    xSql = xSql & "     , 店舗伝票外税消費税金額              = 0"
    xSql = xSql & "     , 伝票合計金額                        = 0"
    xSql = xSql & "     , 伝票外税対象金額                    = 0"
    xSql = xSql & "     , 伝票外税消費税金額                  = 0"
    xSql = xSql & "     , ﾕｰｻﾞID                              = '" & apstrUserID & "'"
    xSql = xSql & "     , 更新日付                            = '" & xNow & "'"
    xSql = xSql & "     , 店舗伝票外税対象金額_標準税率対象   = 0"
    xSql = xSql & "     , 店舗伝票外税対象金額_軽減税率対象   = 0"
    xSql = xSql & "     , 店舗伝票外税消費税金額_標準税率対象 = 0"
    xSql = xSql & "     , 店舗伝票外税消費税金額_軽減税率対象 = 0"
    xSql = xSql & "     , 伝票外税対象金額_標準税率対象       = 0"
    xSql = xSql & "     , 伝票外税対象金額_軽減税率対象       = 0"
    xSql = xSql & "     , 伝票外税消費税金額_標準税率対象     = 0"
    xSql = xSql & "     , 伝票外税消費税金額_軽減税率対象     = 0"
    xSql = xSql & " WHERE " & xWhere
    'SQL実行
    adoConn.Execute xSql, xCnt
    If Err <> 0 Then
        dbErrDescription = Err.Description
        rMsg = "S_仕入伝票HFの更新に失敗しました"
        '**** LOG ****
        Call csPutLog("asShimeKaijoCenterfee", dbErrDescription & "　【SQL】" & xSql, "Err_gkp110")
        Exit Function
    End If
    
    'S_仕入伝票ｻﾌﾞHFの更新
    xSql = ""
    xSql = xSql & "UPDATE S_仕入伝票ｻﾌﾞHF"
    xSql = xSql & "   SET 伝票内税消費税金額                  = 0"
    xSql = xSql & "     , 店舗伝票内税消費税金額              = 0"
    xSql = xSql & "     , ﾕｰｻﾞID                              = '" & apstrUserID & "'"
    xSql = xSql & "     , 更新日付                            = '" & xNow & "'"
    xSql = xSql & "     , 店舗伝票内税対象金額                = 0"
    xSql = xSql & "     , 店舗伝票内税対象金額_標準税率対象   = 0"
    xSql = xSql & "     , 店舗伝票内税対象金額_軽減税率対象   = 0"
    xSql = xSql & "     , 店舗伝票内税消費税金額_標準税率対象 = 0"
    xSql = xSql & "     , 店舗伝票内税消費税金額_軽減税率対象 = 0"
    xSql = xSql & "     , 伝票内税対象金額                    = 0"
    xSql = xSql & "     , 伝票内税対象金額_標準税率対象       = 0"
    xSql = xSql & "     , 伝票内税対象金額_軽減税率対象       = 0"
    xSql = xSql & "     , 伝票内税消費税金額_標準税率対象     = 0"
    xSql = xSql & "     , 伝票内税消費税金額_軽減税率対象     = 0"
    xSql = xSql & "     , 伝票非課税対象金額                  = 0"
    xSql = xSql & "     , 店舗伝票非課税対象金額              = 0"
    xSql = xSql & " WHERE " & xWhere
    'SQL実行
    adoConn.Execute xSql, xCnt
    If Err <> 0 Then
        dbErrDescription = Err.Description
        rMsg = "S_仕入伝票ｻﾌﾞHFの更新に失敗しました"
        '**** LOG ****
        Call csPutLog("asShimeKaijoCenterfee", dbErrDescription & "　【SQL】" & xSql, "Err_gkp110")
        Exit Function
    End If
    
    'S_仕入伝票MFの更新
    xSql = ""
    xSql = xSql & "UPDATE S_仕入伝票MF"
    xSql = xSql & "   SET 店舗仕入金額 = 0"
    xSql = xSql & "     , 仕入金額     = 0"
    xSql = xSql & "     , ﾕｰｻﾞID       = '" & apstrUserID & "'"
    xSql = xSql & "     , 更新日付     = '" & xNow & "'"
    xSql = xSql & " WHERE " & xWhere
    'SQL実行
    adoConn.Execute xSql, xCnt
    If Err <> 0 Then
        dbErrDescription = Err.Description
        rMsg = "S_仕入伝票MFの更新に失敗しました"
        '**** LOG ****
        Call csPutLog("asShimeKaijoCenterfee", dbErrDescription & "　【SQL】" & xSql, "Err_gkp110")
        Exit Function
    End If
    
    'S_売上伝票HFの更新
    xSql = ""
    xSql = xSql & "UPDATE S_売上伝票HF"
    xSql = xSql & "   SET 店舗伝票合計金額                    = 0"
    xSql = xSql & "     , 店舗伝票外税対象金額                = 0"
    xSql = xSql & "     , 店舗伝票外税消費税金額              = 0"
    xSql = xSql & "     , 伝票合計金額                        = 0"
    xSql = xSql & "     , 伝票外税対象金額                    = 0"
    xSql = xSql & "     , 伝票外税消費税金額                  = 0"
    xSql = xSql & "     , ﾕｰｻﾞID                              = '" & apstrUserID & "'"
    xSql = xSql & "     , 更新日付                            = '" & xNow & "'"
    xSql = xSql & "     , 店舗伝票外税対象金額_標準税率対象   = 0"
    xSql = xSql & "     , 店舗伝票外税対象金額_軽減税率対象   = 0"
    xSql = xSql & "     , 店舗伝票外税消費税金額_標準税率対象 = 0"
    xSql = xSql & "     , 店舗伝票外税消費税金額_軽減税率対象 = 0"
    xSql = xSql & "     , 伝票外税対象金額_標準税率対象       = 0"
    xSql = xSql & "     , 伝票外税対象金額_軽減税率対象       = 0"
    xSql = xSql & "     , 伝票外税消費税金額_標準税率対象     = 0"
    xSql = xSql & "     , 伝票外税消費税金額_軽減税率対象     = 0"
    xSql = xSql & " WHERE " & xWhere
    'SQL実行
    adoConn.Execute xSql, xCnt
    If Err <> 0 Then
        dbErrDescription = Err.Description
        rMsg = "S_売上伝票HFの更新に失敗しました"
        '**** LOG ****
        Call csPutLog("asShimeKaijoCenterfee", dbErrDescription & "　【SQL】" & xSql, "Err_gkp110")
        Exit Function
    End If
    
    'S_売上伝票ｻﾌﾞHFの更新
    xSql = ""
    xSql = xSql & "UPDATE S_売上伝票ｻﾌﾞHF"
    xSql = xSql & "   SET 伝票内税消費税金額                  = 0"
    xSql = xSql & "     , 店舗伝票内税消費税金額              = 0"
    xSql = xSql & "     , ﾕｰｻﾞID                              = '" & apstrUserID & "'"
    xSql = xSql & "     , 更新日付                            = '" & xNow & "'"
    xSql = xSql & "     , 店舗伝票内税対象金額                = 0"
    xSql = xSql & "     , 店舗伝票内税対象金額_標準税率対象   = 0"
    xSql = xSql & "     , 店舗伝票内税対象金額_軽減税率対象   = 0"
    xSql = xSql & "     , 店舗伝票内税消費税金額_標準税率対象 = 0"
    xSql = xSql & "     , 店舗伝票内税消費税金額_軽減税率対象 = 0"
    xSql = xSql & "     , 伝票内税対象金額                    = 0"
    xSql = xSql & "     , 伝票内税対象金額_標準税率対象       = 0"
    xSql = xSql & "     , 伝票内税対象金額_軽減税率対象       = 0"
    xSql = xSql & "     , 伝票内税消費税金額_標準税率対象     = 0"
    xSql = xSql & "     , 伝票内税消費税金額_軽減税率対象     = 0"
    xSql = xSql & "     , 伝票非課税対象金額                  = 0"
    xSql = xSql & "     , 店舗伝票非課税対象金額              = 0"
    xSql = xSql & " WHERE " & xWhere
    'SQL実行
    adoConn.Execute xSql, xCnt
    If Err <> 0 Then
        dbErrDescription = Err.Description
        rMsg = "S_売上伝票ｻﾌﾞHFの更新に失敗しました"
        '**** LOG ****
        Call csPutLog("asShimeKaijoCenterfee", dbErrDescription & "　【SQL】" & xSql, "Err_gkp110")
        Exit Function
    End If
    
    'S_売上伝票MFの更新
    xSql = "
    xSql = xSql & "UPDATE S_売上伝票MF"
    xSql = xSql & "   SET 店舗売上金額 = 0"
    xSql = xSql & "     , 売上金額     = 0"
    xSql = xSql & "     , ﾕｰｻﾞID       = '" & apstrUserID & "'"
    xSql = xSql & "     , 更新日付     = '" & xNow & "'"
    xSql = xSql & " WHERE " & xWhere
    'SQL実行
    adoConn.Execute xSql, xCnt
    If Err <> 0 Then
        dbErrDescription = Err.Description
        rMsg = "S_売上伝票MFの更新に失敗しました"
        '**** LOG ****
        Call csPutLog("asShimeKaijoCenterfee", dbErrDescription & "　【SQL】" & xSql, "Err_gkp110")
        Exit Function
    End If
    
    '正常終了
    asShimeKaijoCenterfee = True

End Function
