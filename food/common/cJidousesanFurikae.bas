Attribute VB_Name = "cJidouseisanFurikae"
'************************************************************************
'*  モジュール名    : VB6汎用関数
'*  機能概要        : 振替入力処理共通
'*  備考            :
'*  更新履歴        : Rev 13.12.11 新規作成 by 福岡
'*                　: Rev 14.11.13 『G_出庫F』、『G_自動生産F_振替』へのキー項目追加対応 by 鈴木
'************************************************************************
Option Explicit
Option Base 0
'**************************************************************
'共通定数定義
'**************************************************************
'**************************************************************
'共通変数定義
'**************************************************************

'◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆
'　振替時自動生産専用共通モジュール
'◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆
Public Function cfJidouSeisanFurikae(ByVal vKigyoCd As Long, _
                                     ByVal vMotoTenpoCd As Integer, _
                                     ByVal vMotoBumonCd As Integer, _
                                     ByVal vSakiTenpoCd As Integer, _
                                     ByVal vSakiBumonCd As Integer, _
                                     ByVal vFurikaebi As String, _
                                     ByVal vKamokuCd As Integer, _
                                     ByVal vKanriNo As Double, _
                                     ByVal vKigyoSyokuzaiCd As String, _
                                     ByVal vFurikaesu As String, _
                                     ByVal vDenpyoNo As Long, _
                                     ByVal vGyoNo As Integer, _
                                     ByVal vKessanDay As Integer, _
                                     ByVal vGetsudoFlg As Integer, _
                                     ByVal vZaikoNengetsu As String, _
                                     ByVal vUserId As String, _
                                     ByVal vUpdDate As String, _
                                     ByVal vLogFileNm As String) As Boolean
'************************************************************************
'*  関数名　　: Function cfJidouSeisanFurikae()
'*  版数　　　: 001
'*  機能概要　: 振替用自動生産処理
'*  引数　　　: vKigyoCd          ：企業CD
'*      　　　: vMotoTenpoCd      ：振替元店舗CD
'*      　　　: vMotoBumonCd      ：振替元部門CD
'*      　　　: vSakiTenpoCd      ：振替先店舗CD
'*      　　　: vSakiBumonCd      ：振替先部門CD
'*      　　　: vFurikaebi        ：振替日
'*  　　　　　: vKamokuCd         ：科目CD
'*  　　　　　: vKanriNo          ：管理番号
'*      　　　: vKigyoSyokuzaiCd  ：企業食材CD
'*  　　　　　: vFurikaesu        ：振替数量
'*  　　　　　: vDenpyoNo         ：伝票番号
'*  　　　　　: vGyoNo            ：行番号
'*  　　　　　: vKessanDay        ：決算日
'*  　　　　　: vGetsudoFlg       ：月度フラグ
'*  　　　　　: vZaikoNengetsu    ：在庫年月
'*  　　　　　: vUserId           ：ユーザID
'*  　　　　　: vUpdDate          ：更新日付
'*  　　　　　: vLogFileNm        ：ログファイル名
'*  戻り値　　: 正常 ： True / 異常 ： Flse
'*  備考　　　:
'*  更新履歴　: 2013/12/11 Rev 13.12.11 新規作成 by 福岡
'************************************************************************
'■■■ 在庫・棚卸関連 ■■■
    Dim xZaikoYM As String
    Dim xFurikaeYM As String
    Dim xMonthFlg As Integer
    Dim xLastTanaDay  As String
    Dim xMonthLastTanaDay As String
    Dim xMonthDateF As String
    Dim xMonthDateT As String
    
    Dim xUserId As String               ' ユーザID
    Dim xUpdDate As String              ' 更新日

    Dim xIdx As Long                    ' 添え字
    Dim xSql As String                  ' SQL文字列
    
    Dim xFlgExecJidouSeisan As Integer  ' 自動生産実行フラグ

    Dim xRendoDataIn() As String        ' 連動自動生産食材データ(入庫)
    Dim xRendoCntIn As Long             ' 連動自動生産食材件数  (入庫)
    Dim xRendoDataOut() As String       ' 連動自動生産食材データ(出庫)
    Dim xRendoCntOut As Long            ' 連動自動生産食材件数  (出庫)
    Dim xJidouDataIn() As String        ' 自動生産データ(入庫)
    Dim xJidouCntIn As Long             ' 自動生産件数  (入庫)
    Dim xJidouDataOut() As String       ' 自動生産データ(出庫)
    Dim xJidouCntOut As Long            ' 自動生産件数  (出庫)

    Dim xKeyCd  As String               ' 存在チェック用CD
    Dim xMotoTenpoKbn As Integer        ' 振替元店舗区分

    cfJidouSeisanFurikae = False

    ' □□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□
    ' 変数のセット
    ' □□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□
    xUserId = vUserId
    xUpdDate = vUpdDate
    
    ' □□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□
    ' 在庫関連変数のセット
    ' □□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□
    '在庫年月の設定
    xZaikoYM = vZaikoNengetsu

    '振替年月の設定
    Call csGetGetudo(vFurikaebi, vKessanDay, vGetsudoFlg, xFurikaeYM)
    
    '当月・翌月の設定
    If xFurikaeYM = xZaikoYM Then
        xMonthFlg = G_CON_MONTH_THIS
    ElseIf xFurikaeYM = Format(DateAdd("m", 1, xZaikoYM & "/01"), "yyyy/mm") Then
        xMonthFlg = G_CON_MONTH_NEXT
    Else
        cfJidouSeisanFurikae = False
        Exit Function
    End If

    '処理対象期間の取得
    Call csGetGetudoDate(xFurikaeYM, vKessanDay, vGetsudoFlg, xMonthDateF, xMonthDateT)

    ' 処理に必要なパラメータをセット
    Call csP_SetParameter(xUserId, _
                          xUpdDate, _
                          vLogFileNm, _
                          vKigyoCd, _
                          vMotoTenpoCd, _
                          vMotoBumonCd, _
                          vKigyoSyokuzaiCd, _
                          vFurikaesu, _
                          vFurikaebi, _
                          xFurikaeYM, _
                          xZaikoYM, _
                          xMonthFlg, _
                          xMonthDateF, _
                          xMonthDateT)
                          
    ' 振替処理に必要なパラメータをセット
    Call csP_SetParameterHuri(vSakiTenpoCd, _
                              vSakiBumonCd, _
                              vKamokuCd, _
                              vKanriNo, _
                              vDenpyoNo, _
                              vGyoNo, _
                              0)

    ' ■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■
    ' ■  前回振替時の自動生産データを消し込み
    ' ■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■

    ' ■ G_生産入庫Fの消し込み
    If cfP_UpdateSeisanNyuukoF(G_CON_EXEC_HURI, "-", "") = False Then Exit Function

    ' ■ G_出庫Fの消し込み
    If cfP_UpdateSyukkoF(G_CON_EXEC_HURI, "-", "") = False Then Exit Function

    ' ■ G_在庫Fの消し込み

    '------------------------------
    '入出庫区分： 1(入庫)
    '------------------------------
    If cfP_SelectJidouSeisanF(G_CON_EXEC_HURI, G_CON_INOUT_NYUK, 9, xJidouDataIn, xJidouCntIn) = False Then Exit Function

    If xJidouCntIn > 0 Then
        For xIdx = 0 To UBound(xJidouDataIn, 2)
            If cfP_UpdateZaikoF(G_CON_EXEC_HURI, "-", xJidouDataIn(G_CON_RECDATA_SYKZCD, xIdx), G_CON_INOUT_NYUK) = False Then Exit Function
        Next
    End If

    '------------------------------
    '入出庫区分： 2(出庫)
    '------------------------------
    If cfP_SelectJidouSeisanF(G_CON_EXEC_HURI, G_CON_INOUT_SYUK, 9, xJidouDataOut, xJidouCntOut) = False Then Exit Function
    
    If xJidouCntOut > 0 Then
        For xIdx = 0 To UBound(xJidouDataOut, 2)
            If cfP_UpdateZaikoF(G_CON_EXEC_HURI, "-", xJidouDataOut(G_CON_RECDATA_SYKZCD, xIdx), G_CON_INOUT_SYUK) = False Then Exit Function
        Next
    End If

    ' ■ G_自動生産F_振替の削除
    If cfP_DeleteJidouSeisanF(G_CON_EXEC_HURI) = False Then Exit Function

    ' ■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■
    ' ■  自動生産処理を実行
    ' ■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■

    ' 自動生産の実行要否チェック
    Call csChkExecJidouSeisan(vKigyoCd, vMotoTenpoCd, vKigyoSyokuzaiCd, xFlgExecJidouSeisan)
    
    ' 自動生産対象ではないので処理を抜ける
    If xFlgExecJidouSeisan = False Then
        cfJidouSeisanFurikae = True
        Exit Function
    End If

    ' ■ ≪振替対象食材≫のレシピ展開処理を実行
    If cfExecExpandRecipe(1, xUpdDate, vKigyoCd, vMotoTenpoCd, 0, vKigyoSyokuzaiCd, vLogFileNm) = False Then Exit Function

    ' ■ 生成されたレシピ展開情報が他処理から削除されるのを防ぐためにロック取得
    If cfLockRecipe(G_CON_RECIPE_HANS, vKigyoCd, vMotoTenpoCd, vKigyoSyokuzaiCd, vFurikaebi, vLogFileNm) = False Then Exit Function

    ' ■ ≪振替対象食材≫自身の自動生産入庫データをG_自動生産F_振替に登録
    If cfP_CreateJidouSeisanF(G_CON_EXEC_HURI, G_CON_RECIPE_HANS, G_CON_INOUT_NYUK, "", 0, 0, 0, 0) = False Then Exit Function

    ' ■ ≪振替対象食材≫の自動生産に連動して自動生産が発生する≪連動自動生産食材≫の一覧を取得
    xRendoCntIn = 0

    If cfP_GetTmpRecipe(G_CON_RECIPE_HANS, G_CON_INOUT_NYUK, xRendoCntIn, xRendoDataIn) = False Then Exit Function

    ' ▽▽▽ 取得した≪連動自動生産食材≫毎にループ ここから ▽▽▽
    If xRendoCntIn > 0 Then
        For xIdx = 0 To UBound(xRendoDataIn, 2)
            xKeyCd = ""
            If cfP_ChkJidouSeisanF(G_CON_EXEC_HURI, G_CON_INOUT_NYUK, xRendoDataIn(G_CON_RECDATA_SYKZCD, xIdx), xKeyCd) = False Then Exit Function

            ' 存在チェックでデータがある場合、入庫数量、金額を加算する
            If xKeyCd <> "" Then
                If cfP_UpdateJidouSeisanF(G_CON_EXEC_HURI, G_CON_INOUT_NYUK, xRendoDataIn(G_CON_RECDATA_SYKZCD, xIdx), xRendoDataIn(G_CON_RECDATA_SYKCNT, xIdx)) = False Then Exit Function

            ' 存在チェックでデータがない場合、データを新規登録する
            Else
                If cfP_CreateJidouSeisanF(G_CON_EXEC_HURI, G_CON_RECIPE_HANS, G_CON_INOUT_NYUK, xRendoDataIn(G_CON_RECDATA_SYKZCD, xIdx), _
                                          xRendoDataIn(G_CON_RECDATA_SYKCNT, xIdx), xRendoDataIn(G_CON_RECDATA_KAISOU, xIdx), _
                                          xRendoDataIn(G_CON_RECDATA_JOUI_1, xIdx), xRendoDataIn(G_CON_RECDATA_JOUI_2, xIdx)) = False Then Exit Function
            End If
    
        Next
    End If
    ' △△△ 取得した≪連動自動生産食材≫毎にループ ここまで △△△

    ' ■ ≪振替対象食材≫と≪連動自動生産食材≫が自動生産入庫されることにより発生する自動生産出庫を
    ' 　 ≪自動生産出庫食材≫の一覧として取得する
    xRendoCntOut = 0

    If cfP_GetTmpRecipe(G_CON_RECIPE_HANS, G_CON_SYUKO_SYUK, xRendoCntOut, xRendoDataOut) = False Then Exit Function

    ' ▽▽▽ 取得した≪自動生産出庫食材≫毎にループ ここから ▽▽▽
    If xRendoCntOut > 0 Then
        For xIdx = 0 To UBound(xRendoDataOut, 2)
            xKeyCd = ""
            If cfP_ChkJidouSeisanF(G_CON_EXEC_HURI, G_CON_INOUT_SYUK, xRendoDataOut(G_CON_RECDATA_SYKZCD, xIdx), xKeyCd) = False Then Exit Function

            ' 存在チェックでデータがある場合、入庫数量、金額を加算する
            If xKeyCd <> "" Then
                If cfP_UpdateJidouSeisanF(G_CON_EXEC_HURI, G_CON_INOUT_SYUK, xRendoDataOut(G_CON_RECDATA_SYKZCD, xIdx), xRendoDataOut(G_CON_RECDATA_SYKCNT, xIdx)) = False Then Exit Function
            ' 存在チェックでデータがない場合、データを新規登録する
            Else

                ' G_在庫Fの存在チェック
                xKeyCd = ""

                If cfP_ChkTankaSetZaikoF(xRendoDataOut(G_CON_RECDATA_SYKZCD, xIdx), xKeyCd) = False Then Exit Function

                ' 食材の場合
                If CInt(xRendoDataOut(G_CON_RECDATA_HANKBN, xIdx)) = 0 Then
                    If cfP_CreateJidouSeisanFZaikoOrMaster(G_CON_EXEC_HURI, G_CON_INOUT_SYUK, xRendoDataOut(G_CON_RECDATA_SYKZCD, xIdx), xRendoDataOut(G_CON_RECDATA_SYKCNT, xIdx), xRendoDataOut(G_CON_RECDATA_HAISOU, xIdx)) = False Then Exit Function
                ' 半製品の場合
                Else
                    ' 手動半製品、かつ在庫が存在する場合
                    If (CInt(xRendoDataOut(G_CON_RECDATA_LOSKBN, xIdx)) = 1 Or CInt(xRendoDataOut(G_CON_RECDATA_HAISOU, xIdx)) = 1) And xKeyCd <> "" Then
                        If cfP_CreateJidouSeisanFFromZaiko(G_CON_EXEC_HURI, G_CON_INOUT_SYUK, xRendoDataOut(G_CON_RECDATA_SYKZCD, xIdx), xRendoDataOut(G_CON_RECDATA_SYKCNT, xIdx)) = False Then Exit Function
                    ' 配送部門設定=1(設定あり)、または最下層(4階層)の場合
                    ElseIf CInt(xRendoDataOut(G_CON_RECDATA_HAISOU, xIdx)) = 1 Or CInt(xRendoDataOut(G_CON_RECDATA_KAISOU, xIdx)) = 4 Then
                        If cfP_CreateJidouSeisanFZaikoOrMaster(G_CON_EXEC_HURI, G_CON_INOUT_SYUK, xRendoDataOut(G_CON_RECDATA_SYKZCD, xIdx), xRendoDataOut(G_CON_RECDATA_SYKCNT, xIdx), xRendoDataOut(G_CON_RECDATA_HAISOU, xIdx)) = False Then Exit Function
                    Else
                        If cfP_CreateJidouSeisanF(G_CON_EXEC_HURI, G_CON_RECIPE_HANS, G_CON_INOUT_SYUK, xRendoDataOut(G_CON_RECDATA_SYKZCD, xIdx), _
                                                  xRendoDataOut(G_CON_RECDATA_SYKCNT, xIdx), xRendoDataOut(G_CON_RECDATA_KAISOU, xIdx), _
                                                  xRendoDataOut(G_CON_RECDATA_JOUI_1, xIdx), xRendoDataOut(G_CON_RECDATA_JOUI_2, xIdx)) = False Then

                            Exit Function
                        End If
                    End If
                End If
            End If
    
        Next
    End If
    ' △△△ 取得した≪自動生産出庫食材≫毎にループ ここまで △△△

    ' G_自動生産F_振替に登録された自動生産入庫データを元にG_生産入庫Fを登録する

    ' 自動生産入庫データの取得
    xJidouCntIn = 0
    If cfP_SelectJidouSeisanF(G_CON_EXEC_HURI, G_CON_INOUT_NYUK, 9, xJidouDataIn, xJidouCntIn) = False Then Exit Function

    ' ▽▽▽ 取得した≪自動生産入庫データ≫毎にループ ここから ▽▽▽
    If xJidouCntIn > 0 Then
        For xIdx = 0 To UBound(xJidouDataIn, 2)
            ' G_生産入庫Fの存在チェック
            xKeyCd = ""
            If cfP_ChkSeisanNyuukoF(xJidouDataIn(G_CON_RECDATA_SYKZCD, xIdx), xKeyCd) = False Then Exit Function
    
            ' 既にデータが存在する場合は更新を行う
            If xKeyCd <> "" Then
                If cfP_UpdateSeisanNyuukoF(G_CON_EXEC_HURI, "+", xJidouDataIn(G_CON_RECDATA_SYKZCD, xIdx)) = False Then Exit Function
            ' データが無い場合は登録を行う
            Else
                If cfP_CreateSeisanNyuukoF(G_CON_EXEC_HURI, xJidouDataIn(G_CON_RECDATA_SYKZCD, xIdx)) = False Then Exit Function
            End If
        Next
    End If
    ' △△△ 取得した≪自動生産入庫データ≫毎にループ ここまで △△△

    ' G_自動生産F_振替に登録された自動生産出庫データを元にG_出庫Fを登録する

    ' 自動生産出庫データの取得
    xJidouCntOut = 0

    If cfP_SelectJidouSeisanF(G_CON_EXEC_HURI, G_CON_INOUT_SYUK, 9, xJidouDataOut, xJidouCntOut) = False Then Exit Function

    ' ▽▽▽ 取得した≪自動生産出庫データ≫毎にループ ここから ▽▽▽
    If xJidouCntOut > 0 Then
        For xIdx = 0 To UBound(xJidouDataOut, 2)
            ' G_出庫Fの存在チェック
            xKeyCd = ""
            If cfP_ChkSyukkooF(xJidouDataOut(G_CON_RECDATA_SYKZCD, xIdx), xKeyCd) = False Then Exit Function
    
            ' 既にデータが存在する場合は更新を行う
            If xKeyCd <> "" Then
                If cfP_UpdateSyukkoF(G_CON_EXEC_HURI, "+", xJidouDataOut(G_CON_RECDATA_SYKZCD, xIdx)) = False Then Exit Function
            ' データが無い場合は登録を行う
            Else
                If cfP_CreateSyukkoF(G_CON_EXEC_HURI, xJidouDataOut(G_CON_RECDATA_SYKZCD, xIdx)) = False Then Exit Function
            End If
        Next
    End If
    ' △△△ 取得した≪自動生産出庫データ≫毎にループ ここまで △△△

    ' G_自動生産F_振替に登録された自動生産入庫・出庫データを元にG_在庫Fを登録する

    ' ○入庫

    ' ▽▽▽ 取得した≪自動生産入庫データ≫毎にループ ここから ▽▽▽
    If xJidouCntIn > 0 Then
        For xIdx = 0 To UBound(xJidouDataIn, 2)

            '------------------------------
            '入出庫区分： 1(入庫)
            '------------------------------
            ' G_在庫Fの存在チェック
            xKeyCd = ""
            If cfP_ChkZaikoF(xJidouDataIn(G_CON_RECDATA_SYKZCD, xIdx), xKeyCd) = False Then Exit Function
    
            ' 既にデータが存在する場合は更新を行う
            If xKeyCd <> "" Then
                If cfP_UpdateZaikoF(G_CON_EXEC_HURI, "+", xJidouDataIn(G_CON_RECDATA_SYKZCD, xIdx), G_CON_INOUT_NYUK) = False Then Exit Function

            ' データが無い場合は登録を行う
            Else
                If cfP_CreateZaikoF(G_CON_EXEC_HURI, xJidouDataIn(G_CON_RECDATA_SYKZCD, xIdx), G_CON_INOUT_NYUK) = False Then Exit Function
            End If
        Next
    End If
    ' △△△ 取得した≪自動生産入庫データ≫毎にループ ここまで △△△

    ' ○出庫

    ' ▽▽▽ 取得した≪自動生産出庫データ≫毎にループ ここから ▽▽▽
    If xJidouCntOut > 0 Then
        For xIdx = 0 To UBound(xJidouDataOut, 2)

            '------------------------------
            '入出庫区分： 2(出庫)
            '------------------------------
            ' G_在庫Fの存在チェック
            xKeyCd = ""
            If cfP_ChkZaikoF(xJidouDataOut(G_CON_RECDATA_SYKZCD, xIdx), xKeyCd) = False Then Exit Function
    
            ' 既にデータが存在する場合は更新を行う
            If xKeyCd <> "" Then
                If cfP_UpdateZaikoF(G_CON_EXEC_HURI, "+", xJidouDataOut(G_CON_RECDATA_SYKZCD, xIdx), G_CON_INOUT_SYUK) = False Then Exit Function
            ' データが無い場合は登録を行う
            Else
                If cfP_CreateZaikoF(G_CON_EXEC_HURI, xJidouDataOut(G_CON_RECDATA_SYKZCD, xIdx), G_CON_INOUT_SYUK) = False Then Exit Function
            End If
        Next
    End If
    ' △△△ 取得した≪自動生産出庫データ≫毎にループ ここまで △△△

    cfJidouSeisanFurikae = True

End Function
