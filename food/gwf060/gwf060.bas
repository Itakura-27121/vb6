Attribute VB_Name = "gwf060"
'************************************************************************
'*  ファイル名  : GWF060
'*  Revision    : 18.7.11
'*  機能概要    : 日次集計起動
'*  備考        :
'*              :
'*  更新履歴    : 2001/03/01 Ver 001 版数を001とする  by 山口
'*              : 2006/03/15 Rev 6.3.15 以下の対応  by toho大森
'*              :                       集計ストアドの呼出方法の変更(各業務単位の集計ストアドをVBより呼出)
'*              :                       ログの出力機能追加
'*              : 2009/07/06 Rev 9.7.6 集計対象を1日前より行うよう変更  by 山村
'*              : Rev 12.2.14 クレジット集計処理追加  by 土井
'*              : Rev 13.3.1  A_～F2テーブル処理追加  by 土井
'*              : Rev 13.4.14 INOUT集計処理追加  by 土井
'*              : Rev 17.3.24  [No.16_083] TECPOS 客層別売上集信対応 by 江崎
'*              : Rev 18.7.11 No.18_034 売上データダウンロード項目追加の件②(s-853)対応 by 八太
'*              : Rev 22.3.8  No.319 日次集計バッチの.NET対応 VB.NET化により当VB6プログラムは廃止 by tamura
'************************************************************************
Option Explicit
Option Base 0

'追加 2001/06/20 by yamamura----s
Private agstrStartTime As String    '起動時間
Private agstrEndTime As String      '終了時間
'-------------------------------e

Private agLogFlg As String          'ﾛｸﾞ吐出しﾌﾗｸﾞ(INIより取得)

Private Sub Main()
'************************************************************************
'* 関数名　　: Main()
'* 版数　　　: 001
'* 機能概要　: 日次集計起動
'* 引数　　　:
'* 戻り値　　:
'* 備考　　　:
'* 更新履歴　: 2001/03/01 Ver 001 版数を001とする  by 山口
'* 更新履歴　: 2006/03/15 Rev 6.3.15 以下の対応  by toho大森
'* 　　　　　                        集計ストアドの呼出方法の変更(各業務単位の集計ストアドをVBより呼出)
'* 　　　　　                        ログの出力機能追加
'* 更新履歴　: 2009/07/06 Rev 9.7.6 集計対象を1日前より行うよう変更  by 山村
'* 更新履歴　: Rev 12.2.14 クレジット集計処理追加  by 土井
'* 更新履歴　: Rev 13.3.1  A_～F2テーブル処理追加  by 土井
'* 更新履歴　: Rev 13.4.14 INOUT集計処理追加  by 土井
'* 　　　　　: Rev 17.3.24 No.16_083 TECPOS 客層別売上集信対応 2重起動チェックを追加 by 江崎
'************************************************************************

    '二重起動チェック
    If Not (cAppDupChk) Then
        Call csPutLog("Main", "2重起動ｴﾗｰ", "Err_gwf060")
        End
    End If

'追加 2001/06/20 by yamamura----s
    Erase agstrError
    
    agstrStartTime = Format(Now, "yyyy/mm/dd hh:nn:ss") '起動時間取得
'-------------------------------e
    
    agLogFlg = Trim(INIGetSettingString("LOG", "gwf060", CurDir & "\CONST.INI"))
    If agLogFlg = "" Then agLogFlg = "0"
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("Main", "処理開始", "gwf060", CInt(agLogFlg))

    'ﾃﾞｰﾀﾍﾞｰｽ接続
    If Not (cfConnectDatabase) Then
        Call csPutLog("cfConnectDatabase", "ﾃﾞｰﾀﾍﾞｰｽ接続ｴﾗｰ", "Err_gwf060")
        Exit Sub
    End If

    If afMainProc = False Then
        'ﾃﾞｰﾀﾍﾞｰｽ接続解除
        Call cfCloseDatabase
        Exit Sub
    End If
        
    agstrEndTime = Format(Now, "yyyy/mm/dd hh:nn:ss") '終了時間取得
    Call csInsBatchLog("gwf060", agstrStartTime, agstrEndTime, "正常終了")
    Call asSetLogData(agstrStartTime, agstrEndTime)
    Call csLMailSet(agstrLogData())

    'ﾃﾞｰﾀﾍﾞｰｽ接続解除
    Call cfCloseDatabase
'    Call ExitProcess(0)
'    xmsgBox "正常に終了しました"
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("Main", "処理終了", "gwf060", CInt(agLogFlg))

    Exit Sub

ErrorHandler:

    'ロールバック
    adoConn.RollbackTrans
    'ﾃﾞｰﾀﾍﾞｰｽ接続解除
    Call cfCloseDatabase
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("Main", "処理終了", "gwf060", CInt(agLogFlg))

End Sub

Private Function afMainProc() As Boolean
'************************************************************************
'*  関数名　　: Private Function afMainProc() As Boolean
'*  版数　　　: 001
'*  機能概要　: ストアドプロシージャを起動
'*  引数　　　:
'*  戻り値　　: True : 成功 ,False : 異常終了
'*  備考　　　:
'*  更新履歴　: 2001/04/12 Ver 001 版数を001とする  by 山口
'*  更新履歴　: 2006/03/15 Ver 002 以下の対応  by toho大森
'* 　　　　　                      集計ストアドの呼出方法の変更(各業務単位の集計ストアドをVBより呼出)
'* 　　　　　                      ログの出力機能追加
'*  更新履歴　: Rev 12.2.14 クレジット集計処理追加  by 土井
'*            : Rev 17.3.24  [No.16_083] TECPOS 客層別売上集信対応 PW_時間別客層集計を追加 by 江崎
'*            : Rev 18.7.11 NO.18_034 売上データダウンロード項目追加の件②(s-853)対応 by 八太
'************************************************************************
    Dim intxretCd    As Integer
    
    Dim xZenkaiTime As String   '前回更新日時
    Dim xKonkaiTime As String   '今回集計日時
    Dim xret        As Integer
    Dim xMsg        As String

    On Error GoTo ErrProc
    
    afMainProc = False

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afMainProc", "ﾒｲﾝ処理", "gwf060", CInt(agLogFlg))

'個別にストアドをコールする
'    With adoCmd
'        .ActiveConnection = adoConn
'        .CommandType = adCmdStoredProc
'        .CommandText = "PW_日次集計"
'        .CommandTimeout = 600
'        .Parameters.Append .CreateParameter("Return_Value", adInteger, adParamxreturnValue)                     '結果戻り値
'        .Parameters.Append .CreateParameter("retmsg", adVarChar , adParamOutput, 8000)                    '結果戻り値
'        .Execute
'    End With

    '日次集計処理

    '今回集計日時
    xKonkaiTime = Format(Now, "yyyy/mm/dd hh:nn:ss")
    '前回更新日時取得
    If Not (cDaoGetData("M_ｺﾝﾄﾛｰﾙ", "前回集計日時", " ID = 1", xZenkaiTime, False)) Then
        '【ｴﾗｰ】
        If dbErrNumber <> 0 Then
            Exit Function
        End If
    End If
    xZenkaiTime = Format(DateAdd("d", -1, xZenkaiTime), "yyyy/mm/dd hh:nn:ss")

'    '売上集計
'    dbSQL = "PW_売上集計 '" & xZenkaiTime & "','" & xKonkaiTime & "'," & xmsg & " output"
'    xret = cAdoExecSql(dbSQL)
'    If xret <> 0 Then GoTo ErrProc
'
'    '売上支払明細集計
'    dbSQL = "PW_売上支払明細集計 " & xZenkaiTime & "," & xKonkaiTime & "," & xmsg & " output"
'    xret = cAdoExecSql(dbSQL)
'    If xret <> 0 Then GoTo ErrProc
'
'    '値引細集計
'    dbSQL = "PW_値引明細集計 " & xZenkaiTime & "," & xKonkaiTime & "," & xmsg & " output"
'    xret = cAdoExecSql(dbSQL)
'    If xret <> 0 Then GoTo ErrProc
'
'    'ﾁｹｯﾄ売上集計
'    dbSQL = "PW_ﾁｹｯﾄ売上集計 " & xZenkaiTime & "," & xKonkaiTime & "," & xmsg & " output"
'    xret = cAdoExecSql(dbSQL)
'    If xret <> 0 Then GoTo ErrProc
'
'    '時間売上集計
'    dbSQL = "PW_時間売上集計 " & xZenkaiTime & "," & xKonkaiTime & "," & xmsg & " output"
'    xret = cAdoExecSql(dbSQL)
'    If xret <> 0 Then GoTo ErrProc
'
'    'ﾒﾆｭｰ集計
'    dbSQL = "PW_ﾒﾆｭｰ集計 " & xZenkaiTime & "," & xKonkaiTime & "," & xmsg & " output"
'    xret = cAdoExecSql(dbSQL)
'    If xret <> 0 Then GoTo ErrProc
'
'    '客層集計
'    dbSQL = "PW_客層集計 " & xZenkaiTime & "," & xKonkaiTime & "," & xmsg & " output"
'    xret = cAdoExecSql(dbSQL)
'    If xret <> 0 Then GoTo ErrProc
'
'    '時間別ﾒﾆｭｰ集計
'    dbSQL = "PW_時間別ﾒﾆｭｰ集計 " & xZenkaiTime & "," & xKonkaiTime & "," & xmsg & " output"
'    xret = cAdoExecSql(dbSQL)
'    If xret <> 0 Then GoTo ErrProc
'
'    '実働時間集計
'    dbSQL = "PW_実働時間集計 " & xZenkaiTime & "," & xKonkaiTime & "," & xmsg & " output"
'    xret = cAdoExecSql(dbSQL)
'    If xret <> 0 Then GoTo ErrProc
'
'    '人件費集計
'    dbSQL = "PW_時間別人件費集計 " & xZenkaiTime & "," & xKonkaiTime & "," & xmsg & " output"
'    xret = cAdoExecSql(dbSQL)
'    If xret <> 0 Then GoTo ErrProc
'
'    With adoCmd
'        .ActiveConnection = adoConn
'        .CommandType = adCmdStoredProc
'        .Parameters.Append .CreateParameter("varZenkaiTime", adVarChar, , 19)       '前回集計日時
'        .Parameters.Append .CreateParameter("varKonkaiTime", adVarChar, , 19)       '今回集計日時
'        .Parameters.Append .CreateParameter("msg", adVarChar, adParamOutput, 8000)  '結果戻り値
'        .Parameters("varZenkaiTime").Value = xZenkaiTime
'        .Parameters("varKonkaiTime").Value = xKonkaiTime
'        .CommandTimeout = 0
'         'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
'        Call csPutLog("afMainProc", "前回時間:" & xZenkaiTime & ",今回時間：" & xKonkaiTime, "gwf060", CInt(agLogFlg))
'
'        .CommandText = "PW_売上集計"
'        .Execute
'
'        .CommandText = "PW_売上支払明細集計"
'        .Execute
'
'        .CommandText = "PW_値引明細集計"
'        .Execute
'
'        .CommandText = "PW_ﾁｹｯﾄ売上集計"
'        .Execute
'
'        .CommandText = "PW_時間売上集計"
'        .Execute
'
'        .CommandText = "PW_ﾒﾆｭｰ集計"
'        .Execute
'
'        .CommandText = "PW_客層集計"
'        .Execute
'
'        .CommandText = "PW_時間別ﾒﾆｭｰ集計"
'        .Execute
'
'        .CommandText = "PW_実働時間集計"
'        .Execute
'
'        .CommandText = "PW_時間別人件費集計"
'        .Execute
'    End With
    
    adoConn.CommandTimeout = 0
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afMainProc", "PW_売上集計", "gwf060", CInt(agLogFlg))
    '売上集計
    dbSQL = "PW_売上集計 '" & xZenkaiTime & "','" & xKonkaiTime & "'," & xMsg & " output"
    adoConn.Execute dbSQL
'    If Not (cAdoExecSql(dbSQL, False)) Then GoTo ErrProc

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afMainProc", "PW_売上支払明細集計", "gwf060", CInt(agLogFlg))
    '売上支払明細集計
    dbSQL = "PW_売上支払明細集計 '" & xZenkaiTime & "','" & xKonkaiTime & "'," & xMsg & " output"
    adoConn.Execute dbSQL
'    If Not (cAdoExecSql(dbSQL, False)) Then GoTo ErrProc

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afMainProc", "PW_値引明細集計", "gwf060", CInt(agLogFlg))
    '値引細集計
    dbSQL = "PW_値引明細集計 '" & xZenkaiTime & "','" & xKonkaiTime & "'," & xMsg & " output"
    adoConn.Execute dbSQL
'    If Not (cAdoExecSql(dbSQL, False)) Then GoTo ErrProc

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afMainProc", "PW_ﾁｹｯﾄ売上集計", "gwf060", CInt(agLogFlg))
    'ﾁｹｯﾄ売上集計
    dbSQL = "PW_ﾁｹｯﾄ売上集計 '" & xZenkaiTime & "','" & xKonkaiTime & "'," & xMsg & " output"
    adoConn.Execute dbSQL
'    If Not (cAdoExecSql(dbSQL, False)) Then GoTo ErrProc

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afMainProc", "PW_時間売上集計", "gwf060", CInt(agLogFlg))
    '時間売上集計
    dbSQL = "PW_時間売上集計 '" & xZenkaiTime & "','" & xKonkaiTime & "'," & xMsg & " output"
    adoConn.Execute dbSQL
'    If Not (cAdoExecSql(dbSQL, False)) Then GoTo ErrProc

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afMainProc", "PW_ﾒﾆｭｰ集計", "gwf060", CInt(agLogFlg))
    'ﾒﾆｭｰ集計
    dbSQL = "PW_ﾒﾆｭｰ集計 '" & xZenkaiTime & "','" & xKonkaiTime & "'," & xMsg & " output"
    adoConn.Execute dbSQL
'    If Not (cAdoExecSql(dbSQL, False)) Then GoTo ErrProc

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afMainProc", "PW_客層集計", "gwf060", CInt(agLogFlg))
    '客層集計
    dbSQL = "PW_客層集計 '" & xZenkaiTime & "','" & xKonkaiTime & "'," & xMsg & " output"
    adoConn.Execute dbSQL
'    If Not (cAdoExecSql(dbSQL, False)) Then GoTo ErrProc

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afMainProc", "PW_時間別ﾒﾆｭｰ集計", "gwf060", CInt(agLogFlg))
    '時間別ﾒﾆｭｰ集計
    dbSQL = "PW_時間別ﾒﾆｭｰ集計 '" & xZenkaiTime & "','" & xKonkaiTime & "'," & xMsg & " output"
    adoConn.Execute dbSQL
'    If Not (cAdoExecSql(dbSQL, False)) Then GoTo ErrProc

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afMainProc", "PW_実働時間集計", "gwf060", CInt(agLogFlg))
    '実働時間集計
    dbSQL = "PW_実働時間集計 '" & xZenkaiTime & "','" & xKonkaiTime & "'," & xMsg & " output"
    adoConn.Execute dbSQL
'    If Not (cAdoExecSql(dbSQL, False)) Then GoTo ErrProc

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afMainProc", "PW_時間別人件費集計", "gwf060", CInt(agLogFlg))
    '人件費集計
    dbSQL = "PW_時間別人件費集計 '" & xZenkaiTime & "','" & xKonkaiTime & "'," & xMsg & " output"
    adoConn.Execute dbSQL
'    If Not (cAdoExecSql(dbSQL, False)) Then GoTo ErrProc

  'Rev 12.2.14 add --sta
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afMainProc", "PW_ｸﾚｼﾞｯﾄ集計", "gwf060", CInt(agLogFlg))
    'ｸﾚｼﾞｯﾄ集計
    dbSQL = "PW_ｸﾚｼﾞｯﾄ集計 '" & xZenkaiTime & "','" & xKonkaiTime & "'," & xMsg & " output"
    adoConn.Execute dbSQL
  'Rev 12.2.14 --end

  'Rev 13.3.1 add --sta
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afMainProc", "PW_値引明細集計2", "gwf060", CInt(agLogFlg))
    '値引明細集計2
    dbSQL = "PW_値引明細集計2 '" & xZenkaiTime & "','" & xKonkaiTime & "'," & xMsg & " output"
    adoConn.Execute dbSQL

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afMainProc", "PW_売上支払明細集計2", "gwf060", CInt(agLogFlg))
    '売上支払明細集計2
    dbSQL = "PW_売上支払明細集計2 '" & xZenkaiTime & "','" & xKonkaiTime & "'," & xMsg & " output"
    adoConn.Execute dbSQL

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afMainProc", "PW_売上集計2", "gwf060", CInt(agLogFlg))
    '売上集計2
    dbSQL = "PW_売上集計2 '" & xZenkaiTime & "','" & xKonkaiTime & "'," & xMsg & " output"
    adoConn.Execute dbSQL
  'Rev 13.3.1 --end

  'Rev 13.4.14 add --sta
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afMainProc", "PW_INOUTﾒﾆｭｰ集計", "gwf060", CInt(agLogFlg))
    '日別INOUTﾒﾆｭｰF
    dbSQL = "PW_INOUTﾒﾆｭｰ集計 '" & xZenkaiTime & "','" & xKonkaiTime & "'," & xMsg & " output"
    adoConn.Execute dbSQL

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afMainProc", "PW_INOUT時間別ﾒﾆｭｰ集計", "gwf060", CInt(agLogFlg))
    '日別INOUT時間別ﾒﾆｭｰF
    dbSQL = "PW_INOUT時間別ﾒﾆｭｰ集計 '" & xZenkaiTime & "','" & xKonkaiTime & "'," & xMsg & " output"
    adoConn.Execute dbSQL

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afMainProc", "PW_INOUT時間売上集計", "gwf060", CInt(agLogFlg))
    '日別INOUT時間売上F
    dbSQL = "PW_INOUT時間売上集計 '" & xZenkaiTime & "','" & xKonkaiTime & "'," & xMsg & " output"
    adoConn.Execute dbSQL
  'Rev 13.4.14 --end

    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afMainProc", "PW_時間別客層集計", "gwf060", CInt(agLogFlg))
    '時間別客層集計
    dbSQL = "PW_時間別客層集計 '" & xZenkaiTime & "','" & xKonkaiTime & "'," & xMsg & " output"
    adoConn.Execute dbSQL
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afMainProc", "PW_ﾒﾆｭｰﾌﾘｰ集計", "gwf060", CInt(agLogFlg))
    '時間別客層集計
    dbSQL = "PW_ﾒﾆｭｰﾌﾘｰ集計 '" & xZenkaiTime & "','" & xKonkaiTime & "'," & xMsg & " output"
    adoConn.Execute dbSQL
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afMainProc", "M_ｺﾝﾄﾛｰﾙ更新：" & xKonkaiTime, "gwf060", CInt(agLogFlg))
    dbSQL = "UPDATE M_ｺﾝﾄﾛｰﾙ SET 前回集計日時 ='" & xKonkaiTime & "' Where ID = 1"
    adoConn.Execute dbSQL
'    If Not (cAdoExecSql(dbSQL, False)) Then GoTo ErrProc

    afMainProc = True
    Exit Function

ErrProc:

'    Call ExitProcess(1)
'    xmsgBox Err.Number & ":" & Err.Description
    ReDim Preserve agstrError(0)
    agstrError(0) = Err.Description

'    If adoCmd.Parameters("retmsg") <> "" Then
'    If adoCmd.Parameters("msg") <> "" Then
'        ReDim Preserve agstrError(1)
''        agstrError(1) = adoCmd.Parameters("retmsg")
'        agstrError(1) = adoCmd.Parameters("msg")
'    End If

    'ﾛｸﾞ出力
    Call csPutLog("afMainProc", agstrError(0), "Err_gwf060")

    agstrEndTime = Format(Now, "yyyy/mm/dd hh:nn:ss") '終了時間取得
    Call csInsBatchLog("gwf060", agstrStartTime, agstrEndTime, CStr(agstrError(0)))
    Call asSetLogData(agstrStartTime, agstrEndTime)
    Call csLMailSet(agstrLogData())

End Function

Sub asSetLogData(apstrST As String, apstrET As String)
'************************************************************************
'* 関数名　　: asSetLogData()
'* 版数　　　: 001
'* 機能概要　: ﾒｯｾｰｼﾞ作成
'* 引数　　　:
'* 戻り値　　:
'* 備考　　　:
'* 更新履歴　: 2001/06/19 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apIdx As Long
Dim apstrMail As String
Dim aplngCnt As Long

    aplngCnt = cGetArrayCount2(agstrError)
    
    Call cDaoGetData("M_ｺﾝﾄﾛｰﾙ", "ASP担当ﾒｰﾙｱﾄﾞﾚｽ", "ID=1", apstrMail)
    
    If aplngCnt <> 0 Then
        ReDim Preserve agstrLogData(6, aplngCnt + 4)
        For apIdx = 0 To UBound(agstrLogData, 2)
            agstrLogData(0, apIdx) = "gwf060"   'ﾌﾟﾛｸﾞﾗﾑID
            agstrLogData(1, apIdx) = apstrMail  'ﾒｰﾙｱﾄﾞﾚｽ
            agstrLogData(2, apIdx) = ""         'ﾌｧｲﾙ名
            agstrLogData(3, apIdx) = apIdx      '行番号
            agstrLogData(4, apIdx) = ""         '企業名
            agstrLogData(5, apIdx) = ""         '営業所名
            
            'ﾒｯｾｰｼﾞ
            Select Case apIdx
            Case 0
                agstrLogData(6, apIdx) = "～日次集計_異常終了～"   'subject
            Case 1
                agstrLogData(6, apIdx) = "データ更新処理で以下のエラーが発生しました"
            Case aplngCnt + 2
                agstrLogData(6, apIdx) = "処理開始時間：" & apstrST
            Case aplngCnt + 3
                agstrLogData(6, apIdx) = "処理終了時間：" & apstrET
            Case aplngCnt + 4
                agstrLogData(6, apIdx) = "データ更新処理は､上記エラーの為失敗しました"
                agstrLogData(3, apIdx) = 99999      '行番号
            Case Else
                agstrLogData(6, apIdx) = agstrError(apIdx - 2)
            End Select
        Next
    Else
        ReDim Preserve agstrLogData(6, 3)
        For apIdx = 0 To UBound(agstrLogData, 2)
            agstrLogData(0, apIdx) = "gwf060"   'ﾌﾟﾛｸﾞﾗﾑID
            agstrLogData(1, apIdx) = apstrMail  'ﾒｰﾙｱﾄﾞﾚｽ
            agstrLogData(2, apIdx) = ""         'ﾌｧｲﾙ名
            agstrLogData(3, apIdx) = apIdx      '行番号
            agstrLogData(4, apIdx) = ""         '企業名
            agstrLogData(5, apIdx) = ""         '営業所名
            'ﾒｯｾｰｼﾞ
            Select Case apIdx
            Case 0
                agstrLogData(6, apIdx) = "～日次集計_結果報告～"   'subject
            Case 1
                agstrLogData(6, apIdx) = "正常終了"
            Case 2
                agstrLogData(6, apIdx) = "処理開始時間：" & apstrST
            Case 3
                agstrLogData(6, apIdx) = "処理終了時間：" & apstrET
                agstrLogData(3, apIdx) = 99999      '行番号
            End Select
        Next
    End If
    
End Sub
