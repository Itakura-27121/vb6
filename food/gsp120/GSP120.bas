Attribute VB_Name = "GSP120"
'************************************************************************
'*  プログラム名    : 自動検品(GSP120)
'*  更新履歴        : 2003/10/17 Rev 3.10.21 相場品以外で企業で単価を変えたものは企業の単価を優先  by 山村
'*                  : 2005/01/24 Rev 5.1.24 検品区分追加による修正  by 山村
'*                  : 2006/10/18 Rev 6.10.18 伝票制御機能追加 by T.Yoshimura
'*                  : 2007/07/02 Rev 7.7.2 発注入力摘要文言追加対応 by Iiduka
'*                  : 2008/08/08 Rev 8.8.8 処理高速化 by 安倍
'*                  : 2012/01/23 Rev 12.1.23 店舗単価のみ修正があった場合に入出荷予定の更新対象にならないバグ修正 by 山村
'*                  : 2013/05/27 Rev13.5.27 経費科目在庫計上区分および単価計算区分2対応(PS_自動検品処理を修正) by 酒匂
'*                  : 2014/03/24 Rev 14.3.24 S_入出荷予定伝票ｻﾌﾞHFの消費税計算対応 by 佐藤
'*                  : Rev 15.4.9 レスポンス改善 by 土井
'*                  : Rev 18.11.28 【保守対応】レスポンス対応 (LOOP JOIN 追加) by tamura
'*                  : Rev 19.5.14 No.18_015 軽減税率対応(s-57)  by 藤本
'************************************************************************
Option Explicit
Option Base 0

Private Const CON_PROGRAM_ID As String = "GSP120"     ' ProgramID
Private Const D_LOGFILENAME  As String = "gsp120"
Private Const D_ERR_LOGFILENAME  As String = "Err_gsp120"

Private agstrErrMsg As String
Private agLogFlg As String          'ﾛｸﾞ吐出しﾌﾗｸﾞ(INIより取得)
Private agCreateDateTime As String  'ワーク登録作成日時

Private Sub Main()
'************************************************************************
'*  関数名      : Private Sub Main()
'*  版数        : 001
'*  機能概要    : ｽﾄｱﾄﾞﾌﾟﾛｼｰｼﾞｬ起動
'*  引数        : なし
'*  戻り値      : なし
'*  備考        :
'*  更新履歴    : 2001/02/21 Ver 001 版数を001とする  by 山村
'*              : 2006/10/18 Rev 6.10.18 伝票制御機能追加 by T.Yoshimura
'*              : Rev 18.11.28 【保守対応】レスポンス対応 (LOOP JOIN 追加) by tamura
'************************************************************************
Dim apintCnt As Long             '処理件数
Dim apstrStartTime As String     '実行開始時間
Dim apstrEndTime As String       '実行終了時間
Dim apstrMsg As String           'ﾒｯｾｰｼﾞ

Dim xSql As String
Dim xCnt As Long
Dim xDenp() As String
Dim xDelDenp() As String
Dim xResult As Integer
Dim xIdx As Integer

On Error Resume Next
    
    If Not (cAppDupChk) Then
        Call csPutLog("Main", "2重起動ｴﾗｰ", "Err_gsp120")
        Exit Sub
    End If
    
    agLogFlg = Trim(INIGetSettingString("LOG", "GSP120", CurDir & "\CONST.INI"))
    If agLogFlg = "" Then agLogFlg = "0"
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("Main", "処理開始", "gsp120", CInt(agLogFlg))
    
    Erase agstrLogData
    
    apstrStartTime = Format(Now, "yyyy/mm/dd hh:nn:ss")
    agCreateDateTime = apstrStartTime
    'ﾃﾞｰﾀﾍﾞｰｽ接続
    If Not (cfConnectDatabase) Then
        Exit Sub
    End If
    adoConn.CommandTimeout = TIME_OUT
    
    '入出荷予定伝票加工
    If afDenpUpd() Then
        
        'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
        Call csPutLog("Main", "ﾃｰﾌﾞﾙ削除【WS_自動検品】", "gsp120", CInt(agLogFlg))
        '@@@@@@@@@@@@@@@@@@@@@@@@@@ １．WS_自動検品DELETE
        xSql = "DELETE FROM WS_自動検品"
        adoConn.Execute xSql
        If Err <> 0 Then
            apstrMsg = Err.Description
            agintError = Err.Number
            Call csPutLog("Main", "ﾃｰﾌﾞﾙ削除【WS_自動検品】ｴﾗｰ:" & apstrMsg, "Err_gsp120")
            GoTo End_Proc
        End If
        
        'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
        Call csPutLog("Main", "ﾃｰﾌﾞﾙ登録【WS_自動検品】", "gsp120", CInt(agLogFlg))
        '@@@@@@@@@@@@@@@@@@@@@@@@@@ ２．WS_自動検品にINSERT（S_買掛締F）
        xSql = "INSERT INTO WS_自動検品(企業CD,仕入先CD,買掛締年月日)"
        xSql = xSql & "SELECT S_買掛締F.企業CD,S_買掛締F.仕入先CD,MAX(買掛締年月日) FROM S_買掛締F"
        xSql = xSql & " GROUP BY S_買掛締F.企業CD,S_買掛締F.仕入先CD"
        adoConn.Execute xSql
        If Err <> 0 Then
            apstrMsg = Err.Description
            agintError = Err.Number
            Call csPutLog("Main", "ﾃﾞｰﾀ取得【WS_自動検品】ｴﾗｰ:" & apstrMsg, "Err_gsp120")
            GoTo End_Proc
        End If
        
        'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
        Call csPutLog("Main", "ﾃｰﾌﾞﾙ削除【WS_自動検品対象】", "gsp120", CInt(agLogFlg))
        '@@@@@@@@@@@@@@@@@@@@@@@@@@ ３．WS_自動検品対象DELETE
        xSql = "DELETE FROM WS_自動検品対象"
        adoConn.Execute xSql
        If Err <> 0 Then
            apstrMsg = Err.Description
            agintError = Err.Number
            Call csPutLog("Main", "ﾃｰﾌﾞﾙ削除【WS_自動検品対象】ｴﾗｰ:" & apstrMsg, "Err_gsp120")
            GoTo End_Proc
        End If
        
        'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
        Call csPutLog("Main", "ﾃｰﾌﾞﾙ登録【WS_自動検品対象】", "gsp120", CInt(agLogFlg))
        '@@@@@@@@@@@@@@@@@@@@@@@@@@ ４．WS_自動検品対象にINSERT（S_入出荷予定伝票HF、S_入出荷予定伝票MF）
        xSql = "INSERT INTO WS_自動検品対象 (企業CD,企業伝票番号,店舗CD,検品区分)"
        xSql = xSql & vbCrLf & " SELECT A_未検品分.企業CD,A_未検品分.企業伝票番号,A_未検品分.店舗CD,A_未検品分.検品区分"
        'FROM句
        'A_未検品分
        xSql = xSql & " FROM ("
            xSql = xSql & "SELECT S_入出荷予定伝票MF.企業CD"
            xSql = xSql & ",S_入出荷予定伝票MF.企業伝票番号"
            xSql = xSql & ",S_入出荷予定伝票HF.検品区分"
            xSql = xSql & ",S_入出荷予定伝票HF.店舗CD"
            xSql = xSql & ",COUNT(S_入出荷予定伝票MF.企業伝票番号) AS 明細数"
            xSql = xSql & ",M_在庫ｺﾝﾄﾛｰﾙ.企業CD AS 在庫管理ﾌﾗｸﾞ"
            'FROM
            'S_入出荷予定伝票HF
            xSql = xSql & " FROM ("
                xSql = xSql & "SELECT * FROM S_入出荷予定伝票HF"
                '検品区分：委任         出荷確定済み＆未検品
                xSql = xSql & " WHERE (S_入出荷予定伝票HF.検品区分=1"
                xSql = xSql & " AND S_入出荷予定伝票HF.出荷確定ﾌﾗｸﾞ=1 AND S_入出荷予定伝票HF.検品ﾌﾗｸﾞ=0)"
                '検品区分：委任         出荷確定済み＆修正発生分
                xSql = xSql & " OR (S_入出荷予定伝票HF.検品区分=1"
                xSql = xSql & " AND S_入出荷予定伝票HF.出荷確定ﾌﾗｸﾞ=1 AND S_入出荷予定伝票HF.出荷修正ﾌﾗｸﾞ=1)"
                '検品区分：初回のみ     出荷確定済み＆未検品
                xSql = xSql & " OR (S_入出荷予定伝票HF.検品区分=2"
                xSql = xSql & " AND S_入出荷予定伝票HF.出荷確定ﾌﾗｸﾞ=1 AND S_入出荷予定伝票HF.検品ﾌﾗｸﾞ=0)"
                '検品区分：発注分のみ   発注分＆出荷確定済み＆未検品
                xSql = xSql & " OR (S_入出荷予定伝票HF.検品区分=3 AND S_入出荷予定伝票HF.発注日<>''"
                xSql = xSql & " AND S_入出荷予定伝票HF.出荷確定ﾌﾗｸﾞ=1 AND S_入出荷予定伝票HF.検品ﾌﾗｸﾞ=0)"
                '検品区分：発注分のみ   発注分＆出荷確定済み＆修正発生分
                xSql = xSql & " OR (S_入出荷予定伝票HF.検品区分=3 AND S_入出荷予定伝票HF.発注日<>''"
                xSql = xSql & " AND S_入出荷予定伝票HF.出荷確定ﾌﾗｸﾞ=1 AND S_入出荷予定伝票HF.出荷修正ﾌﾗｸﾞ=1)"
                '検品区分：変更無分のみ 発注分＆出荷確定済み＆未検品
                xSql = xSql & " OR (S_入出荷予定伝票HF.検品区分=4 AND S_入出荷予定伝票HF.発注日<>''"
                xSql = xSql & " AND S_入出荷予定伝票HF.出荷確定ﾌﾗｸﾞ=1 AND S_入出荷予定伝票HF.検品ﾌﾗｸﾞ=0)"
            xSql = xSql & ") S_入出荷予定伝票HF"
            'M_企業
            xSql = xSql & " INNER JOIN M_企業"
            xSql = xSql & " ON M_企業.企業CD=S_入出荷予定伝票HF.企業CD"
            'WS_自動検品
            xSql = xSql & " LEFT JOIN WS_自動検品"
            xSql = xSql & " ON WS_自動検品.企業CD=S_入出荷予定伝票HF.企業CD"
            xSql = xSql & " AND WS_自動検品.仕入先CD=S_入出荷予定伝票HF.仕入先CD"
            'M_在庫ｺﾝﾄﾛｰﾙ
            xSql = xSql & " LEFT JOIN M_在庫ｺﾝﾄﾛｰﾙ"
            xSql = xSql & " ON M_在庫ｺﾝﾄﾛｰﾙ.企業CD=S_入出荷予定伝票HF.企業CD"
            'S_入出荷予定伝票MF
            xSql = xSql & " INNER JOIN S_入出荷予定伝票MF"
            xSql = xSql & " ON S_入出荷予定伝票MF.企業CD=S_入出荷予定伝票HF.企業CD"
            xSql = xSql & " AND S_入出荷予定伝票MF.企業伝票番号=S_入出荷予定伝票HF.企業伝票番号"
            'M_企業仕入先
            xSql = xSql & " LEFT JOIN M_企業仕入先"
            xSql = xSql & " ON M_企業仕入先.企業CD=S_入出荷予定伝票HF.企業CD"
            xSql = xSql & " AND M_企業仕入先.仕入先CD=S_入出荷予定伝票HF.仕入先CD"
            'S_売上伝票HF
            xSql = xSql & " LEFT JOIN S_売上伝票HF"
            xSql = xSql & " ON S_売上伝票HF.企業CD=S_入出荷予定伝票HF.企業CD"
            xSql = xSql & " AND S_売上伝票HF.企業伝票番号=S_入出荷予定伝票HF.企業伝票番号"
            'WHERE
            xSql = xSql & " WHERE (S_入出荷予定伝票HF.精算仕入日>WS_自動検品.買掛締年月日 OR WS_自動検品.買掛締年月日 IS NULL)"
            xSql = xSql & " AND (M_企業仕入先.伝票制御区分=0"
            xSql = xSql & " OR (M_企業仕入先.伝票制御区分=1 AND S_入出荷予定伝票HF.発注日='')"
            xSql = xSql & " OR (S_売上伝票HF.伝票合計金額=S_入出荷予定伝票HF.伝票合計金額"
            xSql = xSql & " AND S_売上伝票HF.店舗伝票合計金額=S_入出荷予定伝票HF.店舗伝票合計金額)"
            xSql = xSql & ")"  '伝票制御対象除去
            'GROUP BY
            xSql = xSql & " GROUP BY S_入出荷予定伝票MF.企業CD,S_入出荷予定伝票MF.企業伝票番号"
            xSql = xSql & ",S_入出荷予定伝票HF.検品区分,M_在庫ｺﾝﾄﾛｰﾙ.企業CD,S_入出荷予定伝票HF.店舗CD"
        xSql = xSql & ") A_未検品分"  'ｻﾌﾞｸｴﾘ1
        'A_検品対象分
        xSql = xSql & " LEFT JOIN ("
            xSql = xSql & "SELECT S_入出荷予定伝票MF.企業CD"
            xSql = xSql & ",S_入出荷予定伝票MF.企業伝票番号"
            xSql = xSql & ",COUNT(S_入出荷予定伝票MF.企業伝票番号) AS 検品対象明細数"
            'FROM
            'S_入出荷予定伝票HF
            xSql = xSql & " FROM ("
                xSql = xSql & "SELECT * FROM S_入出荷予定伝票HF"
                '検品区分：委任         出荷確定済み＆未検品
                xSql = xSql & " WHERE (S_入出荷予定伝票HF.検品区分=1"
                xSql = xSql & " AND S_入出荷予定伝票HF.出荷確定ﾌﾗｸﾞ=1 AND S_入出荷予定伝票HF.検品ﾌﾗｸﾞ=0)"
                '検品区分：委任         出荷確定済み＆修正発生分
                xSql = xSql & " OR (S_入出荷予定伝票HF.検品区分=1"
                xSql = xSql & " AND S_入出荷予定伝票HF.出荷確定ﾌﾗｸﾞ=1 AND S_入出荷予定伝票HF.出荷修正ﾌﾗｸﾞ=1)"
                '検品区分：初回のみ     出荷確定済み＆未検品
                xSql = xSql & " OR (S_入出荷予定伝票HF.検品区分=2"
                xSql = xSql & " AND S_入出荷予定伝票HF.出荷確定ﾌﾗｸﾞ=1 AND S_入出荷予定伝票HF.検品ﾌﾗｸﾞ=0)"
                '検品区分：発注分のみ   発注分＆出荷確定済み＆未検品
                xSql = xSql & " OR (S_入出荷予定伝票HF.検品区分=3 AND S_入出荷予定伝票HF.発注日<>''"
                xSql = xSql & " AND S_入出荷予定伝票HF.出荷確定ﾌﾗｸﾞ=1 AND S_入出荷予定伝票HF.検品ﾌﾗｸﾞ=0)"
                '検品区分：発注分のみ   発注分＆出荷確定済み＆修正発生分
                xSql = xSql & " OR (S_入出荷予定伝票HF.検品区分=3 AND S_入出荷予定伝票HF.発注日<>''"
                xSql = xSql & " AND S_入出荷予定伝票HF.出荷確定ﾌﾗｸﾞ=1 AND S_入出荷予定伝票HF.出荷修正ﾌﾗｸﾞ=1)"
                '検品区分：変更無分のみ 発注分＆出荷確定済み＆未検品
                xSql = xSql & " OR (S_入出荷予定伝票HF.検品区分=4 AND S_入出荷予定伝票HF.発注日<>''"
                xSql = xSql & " AND S_入出荷予定伝票HF.出荷確定ﾌﾗｸﾞ=1 AND S_入出荷予定伝票HF.検品ﾌﾗｸﾞ=0)"
                xSql = xSql & "           "
            xSql = xSql & ") S_入出荷予定伝票HF"
            'M_企業
            xSql = xSql & " INNER JOIN M_企業"
            xSql = xSql & " ON M_企業.企業CD=S_入出荷予定伝票HF.企業CD"
            'M_在庫ｺﾝﾄﾛｰﾙ
            xSql = xSql & " LEFT JOIN (SELECT 締年月 AS 在庫締日,M_在庫ｺﾝﾄﾛｰﾙ.企業CD FROM M_在庫ｺﾝﾄﾛｰﾙ) 在庫締F"
            xSql = xSql & " ON S_入出荷予定伝票HF.企業CD=在庫締F.企業CD"
            'WS_自動検品
            xSql = xSql & " LEFT JOIN WS_自動検品"
            xSql = xSql & " ON S_入出荷予定伝票HF.企業CD=WS_自動検品.企業CD"
            xSql = xSql & " AND S_入出荷予定伝票HF.仕入先CD=WS_自動検品.仕入先CD"
            'S_入出荷予定伝票MF
            xSql = xSql & " INNER JOIN S_入出荷予定伝票MF"
            xSql = xSql & " ON S_入出荷予定伝票MF.企業CD=S_入出荷予定伝票HF.企業CD"
            xSql = xSql & " AND S_入出荷予定伝票MF.企業伝票番号=S_入出荷予定伝票HF.企業伝票番号"
            'G_在庫F
            xSql = xSql & " LEFT  JOIN (SELECT 年月 AS 在庫管理年月,企業CD,企業食材CD,店舗CD,部門CD FROM G_在庫F) 在庫F"
            xSql = xSql & " ON S_入出荷予定伝票MF.企業CD=在庫F.企業CD"
            xSql = xSql & " AND S_入出荷予定伝票MF.企業食材CD=在庫F.企業食材CD"
            xSql = xSql & " AND S_入出荷予定伝票HF.店舗CD=在庫F.店舗CD"
            xSql = xSql & " AND S_入出荷予定伝票HF.部門CD=在庫F.部門CD"
            'WHERE
            '精算仕入日が未締日付 or 買掛締未実行
            xSql = xSql & " WHERE (S_入出荷予定伝票HF.精算仕入日 > WS_自動検品.買掛締年月日 or WS_自動検品.買掛締年月日 IS NULL)"
            '精算仕入月度(yyyy/mm) が (前月度or在庫締翌月度) ～ (当月度or在庫締翌々月度)
            xSql = xSql & " AND (dbo.fn_GetGetsudo(S_入出荷予定伝票HF.精算仕入日,決算日,月度ﾌﾗｸﾞ)"
            xSql = xSql & " BETWEEN (CASE WHEN 在庫締日 IS NULL OR 在庫締日 = ''"
            xSql = xSql & " THEN"
            xSql = xSql & " dbo.fn_GetGetsudo(REPLACE(CONVERT(varchar,DATEADD(m,-1,GETDATE()),120),'-','/'),決算日,月度ﾌﾗｸﾞ)"
            xSql = xSql & " ELSE"
            xSql = xSql & " LEFT(REPLACE(CONVERT(varchar,DATEADD(m,1,在庫締日+'/01'),120),'-','/'),7)"
            xSql = xSql & " END)"
            xSql = xSql & " AND (CASE WHEN 在庫締日 IS NULL OR 在庫締日 = ''"
            xSql = xSql & " THEN"
            xSql = xSql & " dbo.fn_GetGetsudo(REPLACE(CONVERT(varchar,GETDATE(),120),'-','/'),決算日,月度ﾌﾗｸﾞ)"
            xSql = xSql & " ELSE"
            xSql = xSql & " LEFT(REPLACE(CONVERT(varchar,DATEADD(m,2,在庫締日+'/01'),120),'-','/'),7)"
            xSql = xSql & " END))"
            '在庫管理年月=(前月度or在庫締翌月度) or 在庫管理年月=(当月度or在庫締翌々月度) or 在庫管理年月=NULL
            xSql = xSql & " AND ((CASE WHEN 在庫締日 IS NULL OR 在庫締日 = ''"
            xSql = xSql & " THEN"
            xSql = xSql & " dbo.fn_GetGetsudo(REPLACE(CONVERT(varchar,DATEADD(m,-1,GETDATE()),120),'-','/'),決算日,月度ﾌﾗｸﾞ)"
            xSql = xSql & " ELSE"
            xSql = xSql & " LEFT(REPLACE(CONVERT(varchar,DATEADD(m,1,在庫締日+'/01'),120),'-','/'),7)"
            xSql = xSql & " END = 在庫管理年月)"
            xSql = xSql & " OR (CASE WHEN 在庫締日 IS NULL OR 在庫締日 = ''"
            xSql = xSql & " THEN"
            xSql = xSql & " dbo.fn_GetGetsudo(REPLACE(CONVERT(varchar,GETDATE(),120),'-','/'),決算日,月度ﾌﾗｸﾞ)"
            xSql = xSql & " ELSE"
            xSql = xSql & " LEFT(REPLACE(CONVERT(varchar,DATEADD(m,2,在庫締日+'/01'),120),'-','/'),7)"
            xSql = xSql & " END = 在庫管理年月)"
            xSql = xSql & " OR 在庫管理年月 IS NULL)"
            'GROUP BY
            xSql = xSql & " GROUP BY S_入出荷予定伝票MF.企業CD,S_入出荷予定伝票MF.企業伝票番号"
        xSql = xSql & ") A_検品対象分"    'ｻﾌﾞｸｴﾘ2
        xSql = xSql & " ON A_未検品分.企業CD=A_検品対象分.企業CD"
        xSql = xSql & " AND A_未検品分.企業伝票番号=A_検品対象分.企業伝票番号"
        'WHERE
        xSql = xSql & " WHERE A_未検品分.明細数=A_検品対象分.検品対象明細数"
        xSql = xSql & " OR A_未検品分.在庫管理ﾌﾗｸﾞ IS NULL"
        'Call csPutLog("Main", "ﾃｰﾌﾞﾙ登録SQL" & vbCrLf & xSql , "gsp120", CInt(agLogFlg))
        
        adoConn.Execute xSql
        If Err <> 0 Then
            apstrMsg = Err.Description
            agintError = Err.Number
            Call csPutLog("Main", "自動検品対象ﾃﾞｰﾀ取得【WS_自動検品対象】ｴﾗｰ:" & apstrMsg, "Err_gsp120")
            GoTo End_Proc
        End If
        
        'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
        Call csPutLog("Main", "対象外ﾃﾞｰﾀ検索【WS_自動検品対象】", "gsp120", CInt(agLogFlg))
        '@@@@@@@@@@@@@@@@@@@@@@@@@@ ５．WS_自動検品対象をSELECT（対象外データ検品区分=4検索）
        xSql = " SELECT 企業CD,企業伝票番号,店舗CD FROM WS_自動検品対象 WHERE 検品区分=4"
        xResult = cDaoSel2Mem(xSql, xDenp())    'ﾃﾞｰﾀ取得（戻り値ｾｯﾄ）
        Select Case xResult
        Case SQL_DATA_NONE
        Case SQL_NG
            agintError = dbErrNumber
            apstrMsg = dbErrDescription
            Call csPutLog("Main", "検品区分=4ﾃﾞｰﾀ取得【WS_自動検品対象】ｴﾗｰ:" & apstrMsg, "Err_gsp120")
            GoTo End_Proc
        Case SQL_SUCCESS
            '@@@@@@@@@@@@@@@@@@@@@@ ６．自動検品対象外検索
            '発注数量(在庫単位へ換算)＜＞出荷数量は自動検品しない
            For xIdx = 0 To UBound(xDenp, 2)
                xSql = "SELECT 伝票HF.企業CD FROM"
                xSql = xSql & " (SELECT * FROM S_入出荷予定伝票HF"
                xSql = xSql & " WHERE 企業CD=" & xDenp(0, xIdx) & " AND 企業伝票番号=" & xDenp(1, xIdx)
                xSql = xSql & ") 伝票HF"
                xSql = xSql & " LEFT JOIN (SELECT * FROM S_入出荷予定伝票MF"
                xSql = xSql & " WHERE 企業CD=" & xDenp(0, xIdx) & " AND 企業伝票番号=" & xDenp(1, xIdx)
                xSql = xSql & ") 伝票MF"
                xSql = xSql & " ON 伝票HF.企業CD=伝票MF.企業CD AND 伝票HF.企業伝票番号=伝票MF.企業伝票番号"
                xSql = xSql & " LEFT LOOP JOIN (SELECT * FROM VM_企業店舗食材"
                xSql = xSql & " WHERE 企業CD=" & xDenp(0, xIdx) & " AND 店舗CD=" & xDenp(2, xIdx)
                xSql = xSql & ") TBL食材"
                xSql = xSql & " ON 伝票HF.企業CD=TBL食材.企業CD"
                xSql = xSql & " AND 伝票HF.店舗CD=TBL食材.店舗CD"
                xSql = xSql & " AND 伝票MF.企業食材CD=TBL食材.企業食材CD"
                xSql = xSql & " WHERE 伝票MF.発注数量*(CASE WHEN 精算仕入日>=新仕入先開始日 THEN 新発注入数 ELSE 発注入数 END)"
                xSql = xSql & "<>伝票MF.出荷数量"
                xResult = cDaoSel2Mem(xSql, xDelDenp())    'ﾃﾞｰﾀ取得（戻り値ｾｯﾄ）
                Select Case xResult
                Case SQL_DATA_NONE
                Case SQL_NG
                    agintError = dbErrNumber
                    apstrMsg = dbErrDescription
                    Call csPutLog("Main", "ﾃﾞｰﾀﾁｪｯｸ【WS_自動検品対象】ｴﾗｰ:" & apstrMsg, "Err_gsp120")
                    GoTo End_Proc
                Case SQL_SUCCESS
                    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
                    Call csPutLog("Main", "対象外ﾃﾞｰﾀ削除【WS_自動検品対象】" _
                        & " 企業(" & xDenp(0, xIdx) & ") 企業伝票番号(" & xDenp(1, xIdx) & ")", "gsp120", CInt(agLogFlg))
                    '@@@@@@@@@@@@@@ ７．自動検品対象外をDELETE
                    xSql = "DELETE FROM WS_自動検品対象 WHERE 企業CD=" & xDenp(0, xIdx) & " AND 企業伝票番号=" & xDenp(1, xIdx)
                    adoConn.Execute xSql
                    If Err <> 0 Then
                        agintError = Err.Number
                        apstrMsg = Err.Description
                        Call csPutLog("Main", "一部ﾃﾞｰﾀ削除【WS_自動検品対象】ｴﾗｰ:" & apstrMsg, "Err_gsp120")
                        GoTo End_Proc
                    End If
                    
                    '@@@@@@@@@@@@@@ ８．S_入出荷予定伝票HFをUPDATE
                    xSql = "UPDATE S_入出荷予定伝票HF SET"
                    xSql = xSql & " 出荷修正ﾌﾗｸﾞ = 0"
                    xSql = xSql & ",ﾕｰｻﾞID = 'GSP120'"
                    xSql = xSql & ",更新日付 = '" & apstrStartTime & "'"
                    xSql = xSql & " FROM S_入出荷予定伝票HF"
                    xSql = xSql & " WHERE S_入出荷予定伝票HF.企業CD=" & xDenp(0, xIdx)
                    xSql = xSql & "   AND S_入出荷予定伝票HF.企業伝票番号=" & xDenp(1, xIdx)
                    adoConn.Execute xSql
                    If Err <> 0 Then
                        agintError = Err.Number
                        apstrMsg = Err.Description
                        Call csPutLog("Main", "一部ﾃﾞｰﾀ更新【WS_自動検品対象】ｴﾗｰ:" & apstrMsg, "Err_gsp120")
                        GoTo End_Proc
                    End If
               End Select
            Next
        End Select
        
        'W_違算チェック_対象伝票の登録を行う
        If Not afCreateWIsanCheckTaishoDenpyo(agCreateDateTime, CON_PROGRAM_ID) Then
            apstrMsg = Replace(CStr(dbErrDescription), "'", "")
            agintError = 4
            GoTo End_Proc
        End If
        
        'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
        Call csPutLog("ｽﾄｱﾄﾞ", "自動検品処理", "gsp120", CInt(agLogFlg))
        
        '自動検品処理
        With adoCmd
            'ｺﾈｸﾄ
            Set .ActiveConnection = adoConn
            'TimeOut時間の設定
            .CommandTimeout = TIME_OUT
            'ｺﾏﾝﾄﾞﾀｲﾌﾟをｽﾄｱﾄﾞに設定
            .CommandType = 4
            'ｽﾄｱﾄﾞ名設定
            .CommandText = "PS_自動検品"
            'ﾊﾟﾗﾒｰﾀ設定
            .Parameters.Append .CreateParameter("R_value", 3, 4)                '実行結果
            .Parameters.Append .CreateParameter("numCnt", 3, 2)                 '処理件数
            
            '実行
            .Execute
            
            'ｴﾗｰｺｰﾄﾞｾｯﾄ
            agintError = adoCmd.Parameters("R_value").Value
            '処理件数ｾｯﾄ
            apintCnt = adoCmd.Parameters("numCnt").Value
            
        End With
        
    End If
    
    'エラーチェック
    Select Case agintError
    Case 1
        apstrMsg = "S_仕入伝票HFの作成に失敗しました"
    Case 2
        apstrMsg = "S_仕入伝票MFの作成に失敗しました"
    Case 3
        apstrMsg = "S_入出荷予定伝票の更新に失敗しました"
    Case 4
        apstrMsg = agstrErrMsg
    Case 5
        apstrMsg = "コントロールマスタが設定されていません"
    Case Else
        apstrMsg = "正常終了"
    End Select
    
    If apstrMsg <> "正常終了" Then
        If Err.Description <> "" Then
            dbErrDescription = Err.Description
        Else
            dbErrDescription = apstrMsg
        End If
        Call csPutLog("Main", "自動検品【PS_自動検品】ｴﾗｰ:" & dbErrDescription, "Err_gsp120")
    End If
    
    '[PW_違算チェック_複数伝票]の実行
    If Not afExecutePWIsanCheckMultiDenpyo(agCreateDateTime, CON_PROGRAM_ID) Then
        apstrMsg = Replace(CStr(dbErrDescription), "'", "")
        agintError = 4
        GoTo End_Proc
    End If
    
End_Proc:
    
    apstrMsg = Replace(apstrMsg, "'", "")
    apstrEndTime = Format(Now, "yyyy/mm/dd hh:nn:ss")
    Call csInsBatchLog("gsp120", apstrStartTime, apstrEndTime, apstrMsg)
    Call asSetLogData(apintCnt, apstrStartTime, apstrEndTime, apstrMsg)
    Call csLMailSet(agstrLogData())
    
    'ﾃﾞｰﾀﾍﾞｰｽ接続解除
    Call cfCloseDatabase
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("Main", "処理終了", "gsp120", CInt(agLogFlg))
    
End Sub

Private Function afDenpUpd() As Boolean
'************************************************************************
'*  関数名      : Private Function afDenpUpd() As Boolean
'*  版数        : 001
'*  機能概要    : 単価が入出荷予定伝票≠仕入伝票の伝票を抽出し、
'*              : 修正後伝票の単価で、入出荷予定伝票の金額を修正
'*  引数        : なし
'*  戻り値      : True:成功, False:データベースエラー
'*  備考        :
'*  更新履歴    : 2003/10/17 Ver 001 版数を001とする  by 山村
'*              : 2006/10/17 Rev 6.10.18 伝票制御機能追加 by T.Yoshimura
'*              : 2007/07/02 Rev 7.7.2 発注入力摘要文言追加対応 by Iiduka
'*              : 2014/03/24 Rev 14.3.24 消費税計算対応 by 佐藤
'*              : Rev 15.4.9 レスポンス改善 by 土井
'*              : Rev 19.5.14 No.18_015 軽減税率対応(s-57) by 藤本
'************************************************************************
Dim xSql As String          'SQL
Dim xResult As Integer      'データ検索結果
Dim xDenpData() As String   '伝票取得用
Dim xMstInfo() As String    'M_企業仕入先取得用
Dim xTemp() As String       '対象伝票取得用
Dim xZei() As String        '消費税率取得
Dim xIdx As Integer         'カウンタ
Dim xDenpIdx As Integer     'カウンタ
Dim xSysDate As String      'SYSTEM日付

Dim xGoukei As Currency             '伝票合計金額
Dim xSyouhiZei As Currency          '外税消費税
Dim xSyouhizeiTaisyo As Currency    '外税対象金額
Dim xCurrency As Currency           '一時数値

Dim xTGoukei As Currency            '伝票合計金額
Dim xTSyouhiZei As Currency         '外税消費税
Dim xTSyouhizeiTaisyo As Currency   '外税対象金額
Dim xTCurrency As Currency          '一時数値

Const CON_KIGYO As Integer = 0
Const CON_DENPNO As Integer = 1
Const CON_GYO As Integer = 2
Const CON_SU As Integer = 3
Const CON_TANKA As Integer = 4
Const CON_KINGAKU As Integer = 5
Const CON_ZEIKBN As Integer = 6
Const CON_TTANKA As Integer = 7
Const CON_TKINGAKU As Integer = 8

On Error GoTo Err_Proc

    afDenpUpd = False
    
    '@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@
    '@ １．消費税率取得                                     @
    '@ ２．入出荷予定伝票≠仕入伝票の単価修正伝票取得       @
    '@ ３．合計端数・消費税端数の処理区分取得               @
    '@ ４．企業仕入先ごとの仕入単価、消費税区分データ取得   @
    '@ ５．入出荷予定伝票の明細を処理                       @
    '@     （「仕入金額」の計算・更新）                     @
    '@ ６．入出荷予定伝票のヘッダを処理                     @
    '@     （「伝票合計金額」・「伝票外税対象金額」         @
    '@       ・「伝票外税消費税金額」の計算・更新）         @
    '@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afDenpUpd", "単価修正伝票更新", "gsp120", CInt(agLogFlg))
    
    '税率取得
    xSql = " SELECT 新消費税開始日,旧消費税率,新消費税率"
    xSql = xSql & " FROM M_ｺﾝﾄﾛｰﾙ"
    xSql = xSql & " WHERE ID=1"
    
    xResult = cDaoSel2Mem(xSql, xZei())    'ﾃﾞｰﾀ取得（戻り値ｾｯﾄ）
    Select Case xResult
    Case SQL_DATA_NONE
        '何もしない
        agintError = 5
        Exit Function
    Case SQL_NG
        Call csPutLog("afDenpUpd", "消費税率取得 ｴﾗｰ:" & dbErrDescription, "Err_gsp120")
        'Call asErrorLog_text(0, CStr(dbErrDescription), "err_gsp120")
        agstrErrMsg = Replace(CStr(dbErrDescription), "'", "")
        agintError = 4
        Exit Function
    End Select
    
    'ﾛｸﾞ出力 ☆☆☆☆☆☆☆☆☆☆(基本的にはﾃﾞﾊﾞｯｸﾞ用)
    Call csPutLog("afDenpUpd", "単価修正伝票取得", "gsp120", CInt(agLogFlg))
    
    '単価修正しているデータを検索(再計算対象伝票)
'    xSql = "SELECT 伝票HF.企業CD,伝票HF.企業伝票番号,伝票HF.仕入先CD,伝票HF.仕入日"
'    'add-sta 2014/03/24
'    xSql = xSql & " ,S_入出荷予定伝票ｻﾌﾞHF.消費税率"
'    'add-end 2014/03/24
'
'    'FROM
'    'S_入出荷予定伝票HF
'    xSql = xSql & " FROM (SELECT * FROM S_入出荷予定伝票HF"
'    xSql = xSql & " WHERE 検品ﾌﾗｸﾞ=1 AND 検品区分=1"
'    xSql = xSql & ") AS 伝票HF"
'    'S_入出荷予定伝票MF
'    xSql = xSql & " LEFT JOIN S_入出荷予定伝票MF"
'    xSql = xSql & " ON S_入出荷予定伝票MF.企業CD=伝票HF.企業CD"
'    xSql = xSql & " AND S_入出荷予定伝票MF.企業伝票番号=伝票HF.企業伝票番号"
'    'S_仕入伝票MF
'    xSql = xSql & " LEFT JOIN S_仕入伝票MF"
'    xSql = xSql & " ON S_仕入伝票MF.企業CD=S_入出荷予定伝票MF.企業CD"
'    xSql = xSql & " AND S_仕入伝票MF.企業伝票番号=S_入出荷予定伝票MF.企業伝票番号"
'    xSql = xSql & " AND S_仕入伝票MF.行番号=S_入出荷予定伝票MF.行番号"
'    'M_企業仕入先
'    xSql = xSql & " LEFT JOIN M_企業仕入先"
'    xSql = xSql & " ON M_企業仕入先.企業CD=伝票HF.企業CD"
'    xSql = xSql & " AND M_企業仕入先.仕入先CD=伝票HF.仕入先CD"
'    'add-sta 2014/03/24
'    'S_入出荷予定伝票ｻﾌﾞHF
'    xSql = xSql & " LEFT JOIN S_入出荷予定伝票ｻﾌﾞHF"
'    xSql = xSql & " ON 伝票HF.企業CD=S_入出荷予定伝票ｻﾌﾞHF.企業CD"
'    xSql = xSql & " AND 伝票HF.企業伝票番号=S_入出荷予定伝票ｻﾌﾞHF.企業伝票番号"
'    'add-end 2014/03/24
'
'    'WHERE
''' chg-sta 2008/08/08
'''  xSql = xSql & " WHERE S_入出荷予定伝票MF.仕入単価<>S_仕入伝票MF.仕入単価"
'    xSql = xSql & " WHERE (S_入出荷予定伝票MF.仕入単価 - S_仕入伝票MF.仕入単価 <> 0 "
'    xSql = xSql & "    OR S_入出荷予定伝票MF.店舗仕入単価 - S_仕入伝票MF.店舗仕入単価 <> 0) "
''' chg-end 2008/08/08
'    xSql = xSql & " AND (M_企業仕入先.伝票制御区分=0"
'    xSql = xSql & " OR (M_企業仕入先.伝票制御区分=1 AND 伝票HF.発注日='')"
'    xSql = xSql & ")"  '伝票制御対象除去
'    'GROUP BY
'    xSql = xSql & " GROUP BY 伝票HF.企業CD,伝票HF.企業伝票番号,伝票HF.仕入先CD,伝票HF.仕入日"
'    'add-sta 2014/03/24
'    xSql = xSql & " ,S_入出荷予定伝票ｻﾌﾞHF.消費税率"
'    'add-end 2014/03/24
    
    xSql = "SELECT "
    xSql = xSql & "伝票HF.企業CD,"
    xSql = xSql & "伝票HF.企業伝票番号,"
    xSql = xSql & "伝票HF.仕入先CD,"
    xSql = xSql & "伝票HF.仕入日,"
    xSql = xSql & "S_入出荷予定伝票サブHF.消費税率"
    xSql = xSql & " FROM M_企業仕入先"
    xSql = xSql & " INNER JOIN "
    xSql = xSql & " S_入出荷予定伝票HF 伝票HF"
    xSql = xSql & " ON"
    xSql = xSql & " M_企業仕入先.企業CD=伝票HF.企業CD AND"
    xSql = xSql & " M_企業仕入先.仕入先CD = 伝票HF.仕入先CD"
    xSql = xSql & " AND 伝票HF.検品ﾌﾗｸﾞ=1 AND 伝票HF.検品区分 = 1"
    xSql = xSql & " LEFT JOIN"
    xSql = xSql & " S_入出荷予定伝票MF ON"
    xSql = xSql & " S_入出荷予定伝票MF.企業CD=伝票HF.企業CD AND"
    xSql = xSql & " S_入出荷予定伝票MF.企業伝票番号 = 伝票HF.企業伝票番号"
    xSql = xSql & " INNER JOIN"
    xSql = xSql & " S_仕入伝票MF ON"
    xSql = xSql & " S_仕入伝票MF.企業CD=S_入出荷予定伝票MF.企業CD AND"
    xSql = xSql & " S_仕入伝票MF.企業伝票番号=S_入出荷予定伝票MF.企業伝票番号 AND"
    xSql = xSql & " S_仕入伝票MF.行番号 = S_入出荷予定伝票MF.行番号"
    xSql = xSql & " AND"
    xSql = xSql & " (S_入出荷予定伝票MF.仕入単価 <> S_仕入伝票MF.仕入単価 OR S_入出荷予定伝票MF.店舗仕入単価 <> S_仕入伝票MF.店舗仕入単価)"
    xSql = xSql & " LEFT JOIN"
    xSql = xSql & " S_入出荷予定伝票ｻﾌﾞHF ON"
    xSql = xSql & " 伝票HF.企業CD=S_入出荷予定伝票ｻﾌﾞHF.企業CD AND"
    xSql = xSql & " 伝票HF.企業伝票番号 = S_入出荷予定伝票サブHF.企業伝票番号"
    xSql = xSql & " WHERE (M_企業仕入先.伝票制御区分=0 OR (M_企業仕入先.伝票制御区分=1 AND 伝票HF.発注日=''))"
    xSql = xSql & " GROUP BY"
    xSql = xSql & " 伝票HF.企業CD,"
    xSql = xSql & " 伝票HF.企業伝票番号,"
    xSql = xSql & " 伝票HF.仕入先CD,"
    xSql = xSql & " 伝票HF.仕入日,"
    xSql = xSql & " S_入出荷予定伝票サブHF.消費税率"
    
    xResult = cDaoSel2Mem(xSql, xTemp())    'ﾃﾞｰﾀ取得（戻り値ｾｯﾄ）
    Select Case xResult
    Case SQL_DATA_NONE
        '何もしない
'' add-sta 2008/08/08
        Call csPutLog("afDenpUpd", "単価変更無", "gsp120", CInt(agLogFlg))
'' add-end 2008/08/08
    Case SQL_NG
        Call csPutLog("afDenpUpd", "単価修正伝票取得 ｴﾗｰ:" & dbErrDescription, "Err_gsp120")
        'Call asErrorLog_text(1, CStr(dbErrDescription), "err_gsp120")
        agstrErrMsg = Replace(CStr(dbErrDescription), "'", "")
        agintError = 4
        Exit Function
    Case SQL_SUCCESS
        '単価変更データあり
'' add-sta 2008/08/08
        Call csPutLog("afDenpUpd", "単価変更有(" & UBound(xTemp, 2) & "件)", "gsp120", CInt(agLogFlg))
'' add-end 2008/08/08
        
        For xIdx = 0 To UBound(xTemp, 2)    '伝票分ループ
            
            '[W_消費税計算_伝票単位HF]の登録
            If Not afCreateWTaxCalcDenpyoUnitHF(agCreateDateTime, CON_PROGRAM_ID, xTemp(CON_KIGYO, xIdx), xTemp(CON_DENPNO, xIdx)) Then
                agstrErrMsg = Replace(CStr(dbErrDescription), "'", "")
                agintError = 4
                Exit Function
            End If
            
            '[W_消費税計算_伝票単位MF]の登録
            If Not afCreateWTaxCalcDenpyoUnitMF(agCreateDateTime, CON_PROGRAM_ID, xTemp(CON_KIGYO, xIdx), xTemp(CON_DENPNO, xIdx)) Then
                agstrErrMsg = Replace(CStr(dbErrDescription), "'", "")
                agintError = 4
                Exit Function
            End If
            
            '[PW_消費税計算_伝票単位]の実行
            If Not afExecutePWTaxCalcDenpyoUnit(agCreateDateTime, CON_PROGRAM_ID) Then
                agstrErrMsg = Replace(CStr(dbErrDescription), "'", "")
                agintError = 4
                Exit Function
            End If
            
            'トランザクション開始
            adoConn.BeginTrans
            
            xSysDate = Format(Now, "yyyy/mm/dd hh:nn:ss")
                    
            '入出荷予定伝票MF 更新
            If Not afUpdateNyushukkaYoteiDenpyoMF(agCreateDateTime, CON_PROGRAM_ID, xTemp(CON_KIGYO, xIdx), xTemp(CON_DENPNO, xIdx), xSysDate) Then
                GoTo Err_Proc
            End If
            
            '入出荷予定伝票HF 更新
            If Not afUpdateNyushukkaYoteiDenpyoHF(agCreateDateTime, CON_PROGRAM_ID, xTemp(CON_KIGYO, xIdx), xTemp(CON_DENPNO, xIdx), xSysDate) Then
                GoTo Err_Proc
            End If
            
            '入出荷予定伝票ｻﾌﾞHF 更新
            If Not afUpdateNyushukkaYoteiDenpyoSubHF(agCreateDateTime, CON_PROGRAM_ID, xTemp(CON_KIGYO, xIdx), xTemp(CON_DENPNO, xIdx), xSysDate) Then
                GoTo Err_Proc
            End If
            
            adoConn.CommitTrans 'コミット
        Next
        '単価変更データあり 処理END
    End Select
    
    afDenpUpd = True
    
Exit Function

Err_Proc:
    adoConn.RollbackTrans
    Call csPutLog("afDenpUpd", "単価修正伝票再計算 ｴﾗｰ:" & dbErrDescription, "Err_gsp120")
    If Err.Description <> "" Then
        agstrErrMsg = Replace(Err.Description, "'", "")
    Else
        agstrErrMsg = Replace(CStr(dbErrDescription), "'", "")
    End If
    agintError = 4
    
End Function

Private Function afHasuSyori(xSyoriKubun As Integer, xKetaKubun As Integer, xNum As Currency) As Currency
'************************************************************************
'*  関数名      : Private Function afHasuSyori() As Currency
'*  版数        : 001
'*  機能概要    : 端数桁,処理区分により端数処理を行う
'*  引数        : xSyoriKubun 端数処理区分(0=切り捨て,1=四捨五入,2=切り上げ)
'*              : xKetaKubun 端数桁数(1=1円,2=10円,3=100円)
'*              : xNum 処理対象の数値
'*  戻り値      : 計算結果数値
'*  備考        :
'*  更新履歴    : 2003/10/17 Ver 001 版数を001とする  by 山村
'************************************************************************
On Error GoTo ErrorHandler

    afHasuSyori = 0
    If xNum <> 0 Then
        Select Case xSyoriKubun
        Case 0  '切り捨て
            '端数桁
            Select Case xKetaKubun
            Case 1  '1円
                xNum = RoundDown(xNum, 0)
            Case 2  '10円
                xNum = RoundDown(xNum, -1)
            Case 3  '100円
                xNum = RoundDown(xNum, -2)
            Case Else
                GoTo ErrorHandler
            End Select
        Case 1  '四捨五入
            '端数桁
            Select Case xKetaKubun
            Case 1  '1円
                xNum = Round2(xNum, 0)
            Case 2  '10円
                xNum = Round2(xNum, -1)
            Case 3  '100円
                xNum = Round2(xNum, -2)
            Case Else
                GoTo ErrorHandler
            End Select
        Case 2  '切り上げ
            '端数桁
            Select Case xKetaKubun
            Case 1  '1円
                xNum = RoundUp(xNum, 0)
            Case 2  '10円
                xNum = RoundUp(xNum, -1)
            Case 3  '100円
                xNum = RoundUp(xNum, -2)
            Case Else
                GoTo ErrorHandler
            End Select
        Case Else
            GoTo ErrorHandler
        End Select
    End If
    afHasuSyori = xNum
    
Exit Function
'*------------------*
'*   異常終了処理    *
'*------------------*
ErrorHandler:
    afHasuSyori = 0
End Function


Function afCreateWTaxCalcDenpyoUnitHF(ByVal vCreateDateTime As String, ByVal vAspitID As String, ByVal vKigyoCode As Long, ByVal vDenpyoNumber As Long)
'*******************************************************************************
' 関数名    : Function afCreateWTaxCalcDenpyoUnitHF
' 処理概要  : [W_消費税計算_伝票単位HF]を作成
' 引数      : vCreateDateTime  : 作成日時
'           : vAspitID         : AspitID
'           : vKigyoCode       : 企業CD
'           : vDenpyoNumber    : 企業伝票番号
' 戻り値    : True:正常 False:異常
' 更新履歴  : Rev 19.5.14 新規作成 (No.18_015 軽減税率対応(s-57)) by 藤本
'*******************************************************************************
    Dim xSql As String
    Dim xIdx As Long
    
    afCreateWTaxCalcDenpyoUnitHF = False
    
    'ワークの事前削除を行う
    xSql = " DELETE FROM [W_消費税計算_伝票単位HF] "
    xSql = xSql & " WHERE [作成日時] = '" & vCreateDateTime & "'"
    xSql = xSql & "   AND  [AspitID] = '" & vAspitID & "'"

    If cAdoExecSql(xSql, False) = False Then
        ' 異常発生
        dbErrDescription = Replace(dbErrDescription, "'", "")
        Call csPutLog("afCreateWTaxCalcDenpyoUnitHF", "[W_消費税計算_伝票単位HF] 事前削除時エラー : " & dbErrDescription & " : " & xSql, D_ERR_LOGFILENAME)
        GoTo Error_Handler
    End If

    xSql = ""
    xSql = xSql & " INSERT INTO [W_消費税計算_伝票単位HF] ( "
    xSql = xSql & "     [作成日時] "
    xSql = xSql & "   , [AspitID] "
    xSql = xSql & "   , [IN_伝票種類区分] "
    xSql = xSql & "   , [IN_企業CD] "
    xSql = xSql & "   , [IN_企業伝票番号] "
    xSql = xSql & "   , [IN_店舗CD] "
    xSql = xSql & "   , [IN_仕入先CD] "
    xSql = xSql & "   , [IN_仕入先営業所CD] "
    xSql = xSql & "   , [IN_基準日] "
    xSql = xSql & "   , [IN_伝票区分] "
    xSql = xSql & "   , [IN_返品元年月] "
    xSql = xSql & "   , [IN_旧税率フラグ] "
    xSql = xSql & "   , [IN_M企業仕入先_締日] "
    xSql = xSql & "   , [IN_M企業仕入先_消費税端数処理区分] "
    xSql = xSql & "   , [IN_M企業仕入先_合計端数桁数] "
    xSql = xSql & "   , [IN_M企業仕入先_合計端数処理区分] "
    xSql = xSql & "   , [IN_M企業仕入先_消費税計算方法切替月度] "
    xSql = xSql & "   , [IN_M企業仕入先_消費税計算方法区分] "
    xSql = xSql & "   , [IN_M企業仕入先_消費税端数桁数] "
    xSql = xSql & " ) "
    xSql = xSql & " SELECT "
    xSql = xSql & "     '" & vCreateDateTime & "' AS [作成日時] "
    xSql = xSql & "   , '" & vAspitID & "'    AS [AspitID] "
    xSql = xSql & "   , 1 AS [IN_伝票種類区分] "
    xSql = xSql & "   , [S_入出荷予定伝票HF].[企業CD]         AS [IN_企業CD] "
    xSql = xSql & "   , [S_入出荷予定伝票HF].[企業伝票番号]   AS [IN_企業伝票番号] "
    xSql = xSql & "   , [S_入出荷予定伝票HF].[店舗CD]         AS [IN_店舗CD] "
    xSql = xSql & "   , [S_入出荷予定伝票HF].[仕入先CD]       AS [IN_仕入先CD] "
    xSql = xSql & "   , [S_入出荷予定伝票HF].[仕入先営業所CD] AS [IN_仕入先営業所CD] "
    xSql = xSql & "   , [S_入出荷予定伝票HF].[精算仕入日]     AS [IN_基準日] "
    xSql = xSql & "   , [S_入出荷予定伝票HF].[伝票区分]       AS [IN_伝票区分] "
    xSql = xSql & "   , ISNULL([S_入出荷予定伝票HF].[返品元年月],'') AS [IN_返品元年月] "
    xSql = xSql & "   , [S_入出荷予定伝票HF].[旧税率フラグ]   AS [IN_旧税率フラグ] "
    xSql = xSql & "   , [M_企業仕入先].[締日]                   AS [IN_M企業仕入先_締日] "
    xSql = xSql & "   , [M_企業仕入先].[消費税端数処理区分]     AS [IN_M企業仕入先_消費税端数処理区分] "
    xSql = xSql & "   , [M_企業仕入先].[合計端数桁数]           AS [IN_M企業仕入先_合計端数桁数] "
    xSql = xSql & "   , [M_企業仕入先].[合計端数処理区分]       AS [IN_M企業仕入先_合計端数処理区分] "
    xSql = xSql & "   , [M_企業仕入先].[消費税計算方法切替月度] AS [IN_M企業仕入先_消費税計算方法切替月度] "
    xSql = xSql & "   , [M_企業仕入先].[消費税計算方法区分]     AS [IN_M企業仕入先_消費税計算方法区分] "
    xSql = xSql & "   , [M_企業仕入先].[消費税端数桁数]         AS [IN_M企業仕入先_消費税端数桁数] "
    xSql = xSql & "  FROM S_入出荷予定伝票HF WITH(NOLOCK) "
    xSql = xSql & "  INNER JOIN M_企業仕入先 WITH(NOLOCK) "
    xSql = xSql & "   ON M_企業仕入先.企業CD   = S_入出荷予定伝票HF.企業CD "
    xSql = xSql & "  AND M_企業仕入先.仕入先CD = S_入出荷予定伝票HF.仕入先CD "
    xSql = xSql & " WHERE S_入出荷予定伝票HF.企業CD   = " & vKigyoCode
    xSql = xSql & "   AND S_入出荷予定伝票HF.企業伝票番号 = " & vDenpyoNumber

    If cAdoExecSql(xSql, False) = False Then
        ' 異常発生
        Call csPutLog("afCreateWTaxCalcDenpyoUnitHF", "[W_消費税計算_伝票単位HF] 作成時エラー : " & dbErrDescription & " : " & xSql, D_ERR_LOGFILENAME)
        GoTo Error_Handler
    End If

    afCreateWTaxCalcDenpyoUnitHF = True
    Exit Function

Error_Handler:
    Call csPutLog("afCreateWTaxCalcDenpyoUnitHF", "異常終了", D_ERR_LOGFILENAME)
End Function


Function afCreateWTaxCalcDenpyoUnitMF(ByVal vCreateDateTime As String, ByVal vAspitID As String, ByVal vKigyoCode As Long, ByVal vDenpyoNumber As Long)
'*******************************************************************************
' 関数名    : Function afCreateWTaxCalcDenpyoUnitMF
' 処理概要  : [W_消費税計算_伝票単位MF]を作成
' 引数      : vCreateDateTime  : 作成日時
'           : vAspitID         : AspitID
'           : vKigyoCode       : 企業CD
'           : vDenpyoNumber    : 企業伝票番号
' 戻り値    : True:正常 False:異常
' 更新履歴  : Rev 19.5.14 新規作成 (No.18_015 軽減税率対応(s-57)) by 藤本
'*******************************************************************************
    Dim xSql As String
    Dim xIdx As Long
    
    afCreateWTaxCalcDenpyoUnitMF = False
    
    'ワークの事前削除を行う
    xSql = " DELETE FROM [W_消費税計算_伝票単位MF] "
    xSql = xSql & " WHERE [作成日時] = '" & vCreateDateTime & "'"
    xSql = xSql & "   AND  [AspitID] = '" & vAspitID & "'"

    If cAdoExecSql(xSql, False) = False Then
        ' 異常発生
        dbErrDescription = Replace(dbErrDescription, "'", "")
        Call csPutLog("afCreateWTaxCalcDenpyoUnitMF", "[W_消費税計算_伝票単位MF] 事前削除時エラー : " & dbErrDescription & " : " & xSql, D_ERR_LOGFILENAME)
        GoTo Error_Handler
    End If

    xSql = ""
    xSql = xSql & " INSERT INTO [W_消費税計算_伝票単位MF] ( "
    xSql = xSql & "     [作成日時] "
    xSql = xSql & "   , [AspitID] "
    xSql = xSql & "   , [IN_伝票種類区分] "
    xSql = xSql & "   , [IN_企業CD] "
    xSql = xSql & "   , [IN_企業伝票番号] "
    xSql = xSql & "   , [IN_行番号] "
    xSql = xSql & "   , [IN_企業食材CD] "
    xSql = xSql & "   , [IN_業者食材CD] "
    xSql = xSql & "   , [IN_仕入数量] "
    xSql = xSql & "   , [IN_店舗単価] "
    xSql = xSql & "   , [IN_単価] "
    xSql = xSql & "   , [IN_消費税区分] "
    xSql = xSql & "   , [IN_消費税率区分] "
    xSql = xSql & " ) "
    
    xSql = xSql & " SELECT "
    xSql = xSql & "     '" & vCreateDateTime & "' AS [作成日時] "
    xSql = xSql & "   , '" & vAspitID & "'    AS [AspitID] "
    xSql = xSql & "   , 1 AS [IN_伝票種類区分] "  '1:入出荷予定伝票
    xSql = xSql & "   , [S_入出荷予定伝票MF].[企業CD]       AS [IN_企業CD] "
    xSql = xSql & "   , [S_入出荷予定伝票MF].[企業伝票番号] AS [IN_企業伝票番号] "
    xSql = xSql & "   , [S_入出荷予定伝票MF].[行番号]       AS [IN_行番号] "
    xSql = xSql & "   , [S_入出荷予定伝票MF].[企業食材CD]   AS [IN_企業食材CD] "
    xSql = xSql & "   , [S_入出荷予定伝票MF].[業者食材CD]   AS [IN_業者食材CD] "
    xSql = xSql & "   , [S_入出荷予定伝票MF].[仕入数量]     AS [IN_仕入数量] "
    xSql = xSql & "   , CASE WHEN ( "
    xSql = xSql & "       CASE WHEN VM_企業店舗食材.新仕入先開始日 > S_入出荷予定伝票HF.仕入日 "
    xSql = xSql & "         THEN VM_企業店舗食材.相場品区分 ELSE VM_企業店舗食材.新相場品区分 END ) = 2 " '2:相場品
    xSql = xSql & "     THEN S_入出荷予定伝票MF.店舗仕入単価 "
    xSql = xSql & "     ELSE       S_仕入伝票MF.店舗仕入単価 END AS [IN_店舗単価] "
    xSql = xSql & "   , CASE WHEN ( "
    xSql = xSql & "       CASE WHEN VM_企業店舗食材.新仕入先開始日 > S_入出荷予定伝票HF.仕入日 "
    xSql = xSql & "         THEN VM_企業店舗食材.相場品区分 ELSE VM_企業店舗食材.新相場品区分 END ) = 2 " '2:相場品
    xSql = xSql & "     THEN S_入出荷予定伝票MF.仕入単価 "
    xSql = xSql & "     ELSE       S_仕入伝票MF.仕入単価 END AS [IN_単価] "
    xSql = xSql & " , CASE WHEN VM_企業店舗食材.新仕入先開始日 <= S_入出荷予定伝票HF.仕入日 "
    xSql = xSql & "   THEN ( "
    xSql = xSql & "     CASE WHEN ( "
    xSql = xSql & "        CASE WHEN ISNULL(VM_企業店舗食材.新消費税新区分開始日, '') = '' "
    xSql = xSql & "             THEN '9999/99/99' "
    xSql = xSql & "             ELSE VM_企業店舗食材.新消費税新区分開始日 END ) <= S_入出荷予定伝票HF.仕入日 "
    xSql = xSql & "          THEN VM_企業店舗食材.新消費税新区分 "
    xSql = xSql & "          ELSE VM_企業店舗食材.新消費税区分 END "
    xSql = xSql & "   ) "
    xSql = xSql & "   ELSE ( "
    xSql = xSql & "     CASE WHEN ( "
    xSql = xSql & "       CASE WHEN ISNULL(VM_企業店舗食材.消費税新区分開始日, '') = '' "
    xSql = xSql & "            THEN '9999/99/99' "
    xSql = xSql & "            ELSE VM_企業店舗食材.消費税新区分開始日 END ) <= S_入出荷予定伝票HF.仕入日 "
    xSql = xSql & "       THEN VM_企業店舗食材.消費税新区分 "
    xSql = xSql & "       ELSE VM_企業店舗食材.消費税区分 END "
    xSql = xSql & "   ) "
    xSql = xSql & "   END AS [IN_消費税区分] "
    xSql = xSql & "   , CASE WHEN VM_企業店舗食材.新仕入先開始日 <= S_入出荷予定伝票HF.仕入日 "
    xSql = xSql & "          THEN VM_企業店舗食材.[新消費税率区分] "
    xSql = xSql & "          ELSE VM_企業店舗食材.[消費税率区分] END AS [IN_消費税率区分] "
    
    xSql = xSql & "  FROM S_入出荷予定伝票HF WITH(NOLOCK) "
    xSql = xSql & "  INNER JOIN S_入出荷予定伝票MF WITH(NOLOCK) "
    xSql = xSql & "    ON S_入出荷予定伝票MF.企業CD       = S_入出荷予定伝票HF.企業CD "
    xSql = xSql & "   AND S_入出荷予定伝票MF.企業伝票番号 = S_入出荷予定伝票HF.企業伝票番号 "
    xSql = xSql & "  LEFT JOIN S_仕入伝票MF WITH(NOLOCK)"
    xSql = xSql & "    ON S_入出荷予定伝票MF.企業CD       = S_仕入伝票MF.企業CD"
    xSql = xSql & "   AND S_入出荷予定伝票MF.企業伝票番号 = S_仕入伝票MF.企業伝票番号"
    xSql = xSql & "   AND S_入出荷予定伝票MF.行番号       = S_仕入伝票MF.行番号"
    xSql = xSql & "  INNER JOIN VM_企業店舗食材 "
    xSql = xSql & "    ON S_入出荷予定伝票HF.企業CD     = VM_企業店舗食材.企業CD "
    xSql = xSql & "   AND S_入出荷予定伝票HF.店舗CD     = VM_企業店舗食材.店舗CD "
    xSql = xSql & "   AND S_入出荷予定伝票MF.企業食材CD = VM_企業店舗食材.企業食材CD "
    
    
    xSql = xSql & " WHERE S_入出荷予定伝票MF.企業CD   = " & vKigyoCode
    xSql = xSql & "   AND S_入出荷予定伝票MF.企業伝票番号 = " & vDenpyoNumber

    If cAdoExecSql(xSql, False) = False Then
        ' 異常発生
        Call csPutLog("afCreateWTaxCalcDenpyoUnitMF", "[W_消費税計算_伝票単位MF] 作成時エラー : " & dbErrDescription & " : " & xSql, D_ERR_LOGFILENAME)
        GoTo Error_Handler
    End If

    afCreateWTaxCalcDenpyoUnitMF = True
    Exit Function

Error_Handler:
    Call csPutLog("afCreateWTaxCalcDenpyoUnitMF", "異常終了", D_ERR_LOGFILENAME)
End Function


Function afExecutePWTaxCalcDenpyoUnit(ByVal vCreateDateTime As String, ByVal vAspitID As String) As Boolean
'*******************************************************************************
' 関数名    : Function afExecutePWTaxCalcDenpyoUnit
' 処理概要  : ﾌﾟﾛｼｰｼﾞｬ[PW_消費税計算_伝票単位]を起動
' 引数      : vCreateDateTime  : 作成日時
'           : vAspitID         : AspitID
' 戻り値    : True:正常 False:異常
'           : Rev 19.5.14  No.18_015 軽減税率対応(s-57) by 藤本
'*******************************************************************************
Dim xObjCommand As Variant 'ｺﾏﾝﾄﾞ
Dim xErrCd      As Integer 'ｴﾗｰCD

On Error GoTo Error_Handler

    afExecutePWTaxCalcDenpyoUnit = False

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
        .CommandText = "PW_消費税計算_伝票単位"
        'ﾊﾟﾗﾒｰﾀ設定
        .Parameters.Append .CreateParameter("Return_Value", adInteger, 4)                   '結果戻り値
        .Parameters.Append .CreateParameter("CreateDateTime", adVarChar, adParamInput, 19, vCreateDateTime)  '作成日時
        .Parameters.Append .CreateParameter("AspitID", adVarChar, adParamInput, 60, vAspitID)     'AspitID
        
        '実行
        .Execute
    End With
        
    'ｴﾗｰｺｰﾄﾞｾｯﾄ
    xErrCd = xObjCommand.Parameters("Return_Value").Value

    'ｴﾗｰﾁｪｯｸ
    If xErrCd <> 0 Then
        dbErrDescription = "ﾌﾟﾛｼｰｼﾞｬ[PW_消費税計算_伝票単位]の起動に失敗しました。エラーコード：" & xErrCd
        Call csPutLog("afExecuteProcedure", "ﾌﾟﾛｼｰｼﾞｬ[PW_消費税計算_伝票単位]の起動に失敗しました【作成日時】:" & vCreateDateTime & "【AspitID】:" & vAspitID & "【エラーコード】：" & xErrCd, D_ERR_LOGFILENAME)
        Exit Function
    End If

    afExecutePWTaxCalcDenpyoUnit = True
    
    Exit Function

Error_Handler:
    dbErrDescription = Err.Description
    Call csPutLog("afExecuteProcedure", "異常終了 : " & Err.Description, D_ERR_LOGFILENAME)
End Function


Function afUpdateNyushukkaYoteiDenpyoMF(ByVal vCreateDateTime As String, ByVal vAspitID As String, ByVal vKigyoCode As Long, ByVal vDenpyoNumber As Long, ByVal vUpdateDateTime As String)
'*******************************************************************************
' 関数名    : Function afUpdateNyushukkaYoteiDenpyoMF
' 処理概要  : [S_入出荷予定伝票MF]の更新
' 引数      : vCreateDateTime  : 作成日時
'           : vAspitID         : AspitID
'           : vKigyoCode       : 企業CD
'           : vDenpyoNumber    : 企業伝票番号
'           : vUpdateDateTime  : 更新日時
' 戻り値    : True:正常 False:異常
' 更新履歴  : Rev 19.5.14 新規作成 (No.18_015 軽減税率対応(s-57)) by 藤本
'*******************************************************************************
    Dim xSql As String
    Dim xIdx As Long
    
    afUpdateNyushukkaYoteiDenpyoMF = False

    xSql = ""
    xSql = xSql & "UPDATE [S_入出荷予定伝票MF] "
    xSql = xSql & "SET [仕入単価]       = [W_消費税計算_伝票単位MF].[IN_単価] "
    xSql = xSql & "  , [仕入金額]       = [W_消費税計算_伝票単位MF].[OUT_仕入金額] "
    xSql = xSql & "  , [店舗仕入単価]   = [W_消費税計算_伝票単位MF].[IN_店舗単価] "
    xSql = xSql & "  , [店舗仕入金額]   = [W_消費税計算_伝票単位MF].[OUT_店舗仕入金額] "
    xSql = xSql & "  , [ﾕｰｻﾞID]         = '" & CON_PROGRAM_ID & "'"
    xSql = xSql & "  , [更新日付]       = '" & vUpdateDateTime & "'"
    xSql = xSql & "  , [消費税区分]     = [W_消費税計算_伝票単位MF].[IN_消費税区分] "
    xSql = xSql & "  , [消費税率区分]   = [W_消費税計算_伝票単位MF].[IN_消費税率区分] "
    xSql = xSql & "  , [税抜単価]       = [W_消費税計算_伝票単位MF].[OUT_税抜単価] "
    xSql = xSql & "  , [店舗税抜単価]   = [W_消費税計算_伝票単位MF].[OUT_店舗税抜単価] "
    xSql = xSql & "  , [単価消費税]     = [W_消費税計算_伝票単位MF].[OUT_単価消費税] "
    xSql = xSql & "  , [店舗単価消費税] = [W_消費税計算_伝票単位MF].[OUT_店舗単価消費税] "
    
    xSql = xSql & " FROM [S_入出荷予定伝票MF] WITH(NOLOCK) "
    xSql = xSql & " INNER JOIN W_消費税計算_伝票単位MF WITH(NOLOCK) "
    xSql = xSql & "  ON W_消費税計算_伝票単位MF.作成日時 = '" & vCreateDateTime & "'"
    xSql = xSql & " AND W_消費税計算_伝票単位MF.AspitID  = '" & vAspitID & "'"
    xSql = xSql & " AND W_消費税計算_伝票単位MF.IN_伝票種類区分 = 1 " '1:入出荷予定伝票
    xSql = xSql & " AND W_消費税計算_伝票単位MF.IN_企業CD       = S_入出荷予定伝票MF.企業CD "
    xSql = xSql & " AND W_消費税計算_伝票単位MF.IN_企業伝票番号 = S_入出荷予定伝票MF.企業伝票番号 "
    xSql = xSql & " AND W_消費税計算_伝票単位MF.IN_行番号       = S_入出荷予定伝票MF.行番号 "
    
    xSql = xSql & " WHERE S_入出荷予定伝票MF.企業CD   = " & vKigyoCode
    xSql = xSql & "   AND S_入出荷予定伝票MF.企業伝票番号 = " & vDenpyoNumber

    If cAdoExecSql(xSql, False) = False Then
        ' 異常発生
        Call csPutLog("afUpdateNyushukkaYoteiDenpyoMF", "[S_入出荷予定伝票MF] 更新時エラー : " & dbErrDescription & " : " & xSql, D_ERR_LOGFILENAME)
        GoTo Error_Handler
    End If

    afUpdateNyushukkaYoteiDenpyoMF = True
    Exit Function

Error_Handler:
    Call csPutLog("afUpdateNyushukkaYoteiDenpyoMF", "異常終了", D_ERR_LOGFILENAME)
End Function


Function afUpdateNyushukkaYoteiDenpyoHF(ByVal vCreateDateTime As String, ByVal vAspitID As String, ByVal vKigyoCode As Long, ByVal vDenpyoNumber As Long, ByVal vUpdateDateTime As String)
'*******************************************************************************
' 関数名    : Function afUpdateNyushukkaYoteiDenpyoHF
' 処理概要  : [S_入出荷予定伝票HF]の更新
' 引数      : vCreateDateTime  : 作成日時
'           : vAspitID         : AspitID
'           : vKigyoCode       : 企業CD
'           : vDenpyoNumber    : 企業伝票番号
'           : vUpdateDateTime  : 更新日時
' 戻り値    : True:正常 False:異常
' 更新履歴  : Rev 19.5.14 新規作成 (No.18_015 軽減税率対応(s-57)) by 藤本
'*******************************************************************************
    Dim xSql As String
    Dim xIdx As Long
    
    afUpdateNyushukkaYoteiDenpyoHF = False

    xSql = ""
    xSql = xSql & "UPDATE [S_入出荷予定伝票HF] "
    xSql = xSql & "SET [伝票合計金額]           = W_消費税計算_伝票単位HF.OUT_伝票合計金額 "
    xSql = xSql & "  , [伝票外税対象金額]       = W_消費税計算_伝票単位HF.OUT_伝票外税対象金額 "
    xSql = xSql & "  , [伝票外税消費税金額]     = W_消費税計算_伝票単位HF.OUT_伝票外税消費税金額 "
    xSql = xSql & "  , [店舗伝票合計金額]       = W_消費税計算_伝票単位HF.OUT_店舗伝票合計金額 "
    xSql = xSql & "  , [店舗伝票外税対象金額]   = W_消費税計算_伝票単位HF.OUT_店舗伝票外税対象金額 "
    xSql = xSql & "  , [店舗伝票外税消費税金額] = W_消費税計算_伝票単位HF.OUT_店舗伝票外税消費税金額 "
    xSql = xSql & "  , [ﾕｰｻﾞID]   = '" & CON_PROGRAM_ID & "'"
    xSql = xSql & "  , [更新日付] = '" & vUpdateDateTime & "'"
    xSql = xSql & "  , [店舗伝票外税対象金額_標準税率対象]   = W_消費税計算_伝票単位HF.OUT_店舗伝票外税対象金額_標準税率対象 "
    xSql = xSql & "  , [店舗伝票外税対象金額_軽減税率対象]   = W_消費税計算_伝票単位HF.OUT_店舗伝票外税対象金額_軽減税率対象 "
    xSql = xSql & "  , [店舗伝票外税消費税金額_標準税率対象] = W_消費税計算_伝票単位HF.OUT_店舗伝票外税消費税金額_標準税率対象 "
    xSql = xSql & "  , [店舗伝票外税消費税金額_軽減税率対象] = W_消費税計算_伝票単位HF.OUT_店舗伝票外税消費税金額_軽減税率対象 "
    xSql = xSql & "  , [伝票外税対象金額_標準税率対象]       = W_消費税計算_伝票単位HF.OUT_伝票外税対象金額_標準税率対象 "
    xSql = xSql & "  , [伝票外税対象金額_軽減税率対象]       = W_消費税計算_伝票単位HF.OUT_伝票外税対象金額_軽減税率対象 "
    xSql = xSql & "  , [伝票外税消費税金額_標準税率対象]     = W_消費税計算_伝票単位HF.OUT_伝票外税消費税金額_標準税率対象 "
    xSql = xSql & "  , [伝票外税消費税金額_軽減税率対象]     = W_消費税計算_伝票単位HF.OUT_伝票外税消費税金額_軽減税率対象 "
    
    xSql = xSql & " FROM [S_入出荷予定伝票HF] WITH (NOLOCK) "
    xSql = xSql & " INNER JOIN W_消費税計算_伝票単位HF WITH (NOLOCK) "
    xSql = xSql & "  ON W_消費税計算_伝票単位HF.作成日時 = '" & vCreateDateTime & "'"
    xSql = xSql & " AND W_消費税計算_伝票単位HF.AspitID  = '" & vAspitID & "'"
    xSql = xSql & " AND W_消費税計算_伝票単位HF.IN_伝票種類区分 = 1 " '1:入出荷予定伝票
    xSql = xSql & " AND W_消費税計算_伝票単位HF.IN_企業CD       = S_入出荷予定伝票HF.企業CD "
    xSql = xSql & " AND W_消費税計算_伝票単位HF.IN_企業伝票番号 = S_入出荷予定伝票HF.企業伝票番号 "
    
    xSql = xSql & " WHERE S_入出荷予定伝票HF.企業CD   = " & vKigyoCode
    xSql = xSql & "   AND S_入出荷予定伝票HF.企業伝票番号 = " & vDenpyoNumber

    If cAdoExecSql(xSql, False) = False Then
        ' 異常発生
        Call csPutLog("afUpdateNyushukkaYoteiDenpyoHF", "[S_入出荷予定伝票HF] 更新時エラー : " & dbErrDescription & " : " & xSql, D_ERR_LOGFILENAME)
        GoTo Error_Handler
    End If

    afUpdateNyushukkaYoteiDenpyoHF = True
    Exit Function

Error_Handler:
    Call csPutLog("afUpdateNyushukkaYoteiDenpyoHF", "異常終了", D_ERR_LOGFILENAME)
End Function


Function afUpdateNyushukkaYoteiDenpyoSubHF(ByVal vCreateDateTime As String, ByVal vAspitID As String, ByVal vKigyoCode As Long, ByVal vDenpyoNumber As Long, ByVal vUpdateDateTime As String)
'*******************************************************************************
' 関数名    : Function afUpdateNyushukkaYoteiDenpyoSubHF
' 処理概要  : [S_入出荷予定伝票ｻﾌﾞHF]の更新
' 引数      : vCreateDateTime  : 作成日時
'           : vAspitID         : AspitID
'           : vKigyoCode       : 企業CD
'           : vDenpyoNumber    : 企業伝票番号
'           : vUpdateDateTime  : 更新日時
' 戻り値    : True:正常 False:異常
' 更新履歴  : Rev 19.5.14 新規作成 (No.18_015 軽減税率対応(s-57)) by 藤本
'*******************************************************************************
    Dim xSql As String
    Dim xIdx As Long
    
    afUpdateNyushukkaYoteiDenpyoSubHF = False

    xSql = ""
    xSql = xSql & "UPDATE [S_入出荷予定伝票ｻﾌﾞHF] SET "
    xSql = xSql & " [消費税率] = [W_消費税計算_伝票単位HF].[OUT_消費税率] "
    xSql = xSql & ",[伝票内税消費税金額]     = [W_消費税計算_伝票単位HF].[OUT_伝票内税消費税金額] "
    xSql = xSql & ",[店舗伝票内税消費税金額] = [W_消費税計算_伝票単位HF].[OUT_店舗伝票内税消費税金額] "
    xSql = xSql & "  , [ﾕｰｻﾞID]   = '" & CON_PROGRAM_ID & "'"
    xSql = xSql & "  , [更新日付] = '" & vUpdateDateTime & "'"
    xSql = xSql & ",[消費税率_軽減]                       = [W_消費税計算_伝票単位HF].[OUT_消費税率_軽減] "
    xSql = xSql & ",[店舗伝票内税対象金額]                = [W_消費税計算_伝票単位HF].[OUT_店舗伝票内税対象金額] "
    xSql = xSql & ",[店舗伝票内税対象金額_標準税率対象]   = [W_消費税計算_伝票単位HF].[OUT_店舗伝票内税対象金額_標準税率対象] "
    xSql = xSql & ",[店舗伝票内税対象金額_軽減税率対象]   = [W_消費税計算_伝票単位HF].[OUT_店舗伝票内税対象金額_軽減税率対象] "
    xSql = xSql & ",[店舗伝票内税消費税金額_標準税率対象] = [W_消費税計算_伝票単位HF].[OUT_店舗伝票内税消費税金額_標準税率対象] "
    xSql = xSql & ",[店舗伝票内税消費税金額_軽減税率対象] = [W_消費税計算_伝票単位HF].[OUT_店舗伝票内税消費税金額_軽減税率対象] "
    xSql = xSql & ",[伝票内税対象金額]                    = [W_消費税計算_伝票単位HF].[OUT_伝票内税対象金額] "
    xSql = xSql & ",[伝票内税対象金額_標準税率対象]       = [W_消費税計算_伝票単位HF].[OUT_伝票内税対象金額_標準税率対象] "
    xSql = xSql & ",[伝票内税対象金額_軽減税率対象]       = [W_消費税計算_伝票単位HF].[OUT_伝票内税対象金額_軽減税率対象] "
    xSql = xSql & ",[伝票内税消費税金額_標準税率対象]     = [W_消費税計算_伝票単位HF].[OUT_伝票内税消費税金額_標準税率対象] "
    xSql = xSql & ",[伝票内税消費税金額_軽減税率対象]     = [W_消費税計算_伝票単位HF].[OUT_伝票内税消費税金額_軽減税率対象] "
    xSql = xSql & ",[伝票非課税対象金額]                  = [W_消費税計算_伝票単位HF].[OUT_伝票非課税対象金額] "
    xSql = xSql & ",[店舗伝票非課税対象金額]              = [W_消費税計算_伝票単位HF].[OUT_店舗伝票非課税対象金額] "
    xSql = xSql & " FROM [S_入出荷予定伝票ｻﾌﾞHF] WITH(NOLOCK) "
    xSql = xSql & " INNER JOIN W_消費税計算_伝票単位HF WITH(NOLOCK) "
    xSql = xSql & "  ON W_消費税計算_伝票単位HF.作成日時 = '" & vCreateDateTime & "'"
    xSql = xSql & " AND W_消費税計算_伝票単位HF.AspitID  = '" & vAspitID & "'"
    xSql = xSql & " AND W_消費税計算_伝票単位HF.IN_伝票種類区分 = 1 " '1:入出荷予定伝票
    xSql = xSql & " AND W_消費税計算_伝票単位HF.IN_企業CD       = S_入出荷予定伝票ｻﾌﾞHF.企業CD "
    xSql = xSql & " AND W_消費税計算_伝票単位HF.IN_企業伝票番号 = S_入出荷予定伝票ｻﾌﾞHF.企業伝票番号 "
    xSql = xSql & " WHERE S_入出荷予定伝票ｻﾌﾞHF.企業CD   = " & vKigyoCode
    xSql = xSql & "   AND S_入出荷予定伝票ｻﾌﾞHF.企業伝票番号 = " & vDenpyoNumber

    If cAdoExecSql(xSql, False) = False Then
        ' 異常発生
        Call csPutLog("afUpdateNyushukkaYoteiDenpyoSubHF", "[S_入出荷予定伝票ｻﾌﾞHF] 更新時エラー : " & dbErrDescription & " : " & xSql, D_ERR_LOGFILENAME)
        GoTo Error_Handler
    End If

    afUpdateNyushukkaYoteiDenpyoSubHF = True
    Exit Function

Error_Handler:
    Call csPutLog("afUpdateNyushukkaYoteiDenpyoSubHF", "異常終了", D_ERR_LOGFILENAME)
End Function


Function afCreateWIsanCheckTaishoDenpyo(ByVal vCreateDateTime As String, ByVal vAspitID As String)
'*******************************************************************************
' 関数名    : Function afCreateWIsanCheckTaishoDenpyo
' 処理概要  : [W_違算チェック_対象伝票]を作成
' 引数      : vCreateDateTime  : 作成日時
'           : vAspitID         : AspitID
' 戻り値    : True:正常 False:異常
' 更新履歴  : Rev 19.5.14 新規作成 (No.18_015 軽減税率対応(s-57)) by 藤本
'*******************************************************************************
    Dim xSql As String
    Dim xIdx As Long
    
    afCreateWIsanCheckTaishoDenpyo = False
    
    xSql = ""
    xSql = xSql & " DELETE FROM [W_違算チェック_対象伝票] "
    xSql = xSql & " WHERE [作成日時] = '" & vCreateDateTime & "'"
    xSql = xSql & "   AND [AspitID]  = '" & vAspitID & "'"
    If cAdoExecSql(xSql, False) = False Then
        ' 異常発生
        Call csPutLog("afCreateWIsanCheckTaishoDenpyo", "[W_違算チェック_対象伝票] 事前削除時エラー : " & dbErrDescription & " : " & xSql, D_ERR_LOGFILENAME)
        GoTo Error_Handler
    End If

    xSql = ""
    xSql = xSql & " INSERT INTO [W_違算チェック_対象伝票] ( "
    xSql = xSql & "     [作成日時] "
    xSql = xSql & "   , [AspitID] "
    xSql = xSql & "   , [企業CD] "
    xSql = xSql & "   , [企業伝票番号] "
    xSql = xSql & " ) "
    xSql = xSql & " SELECT "
    xSql = xSql & "     '" & vCreateDateTime & "'"
    xSql = xSql & "   , '" & vAspitID & "'"
    xSql = xSql & "   , [WS_自動検品対象].[企業CD] "
    xSql = xSql & "   , [WS_自動検品対象].[企業伝票番号] "
    xSql = xSql & " FROM WS_自動検品対象 WITH(NOLOCK) "

    If cAdoExecSql(xSql, False) = False Then
        ' 異常発生
        Call csPutLog("afCreateWIsanCheckTaishoDenpyo", "[W_違算チェック_対象伝票] 作成時エラー : " & dbErrDescription & " : " & xSql, D_ERR_LOGFILENAME)
        GoTo Error_Handler
    End If

    afCreateWIsanCheckTaishoDenpyo = True
    Exit Function

Error_Handler:
    Call csPutLog("afCreateWIsanCheckTaishoDenpyo", "異常終了", D_ERR_LOGFILENAME)
End Function



Function afExecutePWIsanCheckMultiDenpyo(ByVal vCreateDateTime As String, ByVal vAspitID As String) As Boolean
'*******************************************************************************
' 関数名    : Function afExecutePWIsanCheckMultiDenpyo
' 処理概要  : ﾌﾟﾛｼｰｼﾞｬ[PW_違算チェック_複数伝票]を起動
' 引数      : vCreateDateTime  : 作成日時
'           : vAspitID         : AspitID
' 戻り値    : True:正常 False:異常
'           : Rev 19.5.14  No.18_015 軽減税率対応(s-57) by 藤本
'*******************************************************************************
Dim xObjCommand As Variant 'ｺﾏﾝﾄﾞ
Dim xErrCd      As Integer 'ｴﾗｰCD

On Error GoTo Error_Handler

    afExecutePWIsanCheckMultiDenpyo = False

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
        .Parameters.Append .CreateParameter("AspitID", adVarChar, adParamInput, 60, vAspitID)     'AspitID
        .Parameters.Append .CreateParameter("CreateDateTime", adVarChar, adParamInput, 19, vCreateDateTime)  '作成日時
        
        '実行
        .Execute
    End With
        
    'ｴﾗｰｺｰﾄﾞｾｯﾄ
    xErrCd = xObjCommand.Parameters("Return_Value").Value

    'ｴﾗｰﾁｪｯｸ
    If xErrCd <> 0 Then
        dbErrDescription = "ﾌﾟﾛｼｰｼﾞｬ[PW_違算チェック_複数伝票]の起動に失敗しました。エラーコード：" & xErrCd
        Call csPutLog("afExecutePWIsanCheckMultiDenpyo", "ﾌﾟﾛｼｰｼﾞｬ[PW_違算チェック_複数伝票]の起動に失敗しました【作成日時】:" & vCreateDateTime & "【AspitID】:" & vAspitID & "【エラーコード】：" & xErrCd, D_ERR_LOGFILENAME)
        Exit Function
    End If

    afExecutePWIsanCheckMultiDenpyo = True
    
    Exit Function

Error_Handler:
    dbErrDescription = Err.Description
    Call csPutLog("afExecutePWIsanCheckMultiDenpyo", "異常終了 : " & Err.Description, D_ERR_LOGFILENAME)
End Function


Sub asSetLogData(apintCnt As Long, apstrST As String, apstrET As String, apstrMsg As String)
'************************************************************************
'*  関数名      : Sub asSetLogData()
'*  版数        : 001
'*  機能概要    : メッセージ作成
'*  引数        : apintCnt 処理件数
'*              : apstrST 処理開始時間
'*              : apstrET 処理終了時間
'*              : apstrMsg メッセージ
'*  戻り値      : なし
'*  備考        :
'*  更新履歴    : 2001/06/19 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apIdx As Long
Dim apstrMail As String
Dim xSql As String
Dim xTaisyo() As String

    Call cDaoGetData("M_ｺﾝﾄﾛｰﾙ", "ASP担当ﾒｰﾙｱﾄﾞﾚｽ", "ID=1", apstrMail)
    
    xSql = "SELECT WS_自動検品対象.企業CD,企業略称,COUNT(企業伝票番号)"
    xSql = xSql & " FROM WS_自動検品対象"
    xSql = xSql & " LEFT JOIN M_企業 ON WS_自動検品対象.企業CD=M_企業.企業CD"
    xSql = xSql & " GROUP BY WS_自動検品対象.企業CD,企業略称"
    Select Case cDaoSel2Mem(xSql, xTaisyo())    'ﾃﾞｰﾀ取得（戻り値ｾｯﾄ）
    Case SQL_DATA_NONE
        Exit Sub
        'ﾒｰﾙ送信しない
    Case SQL_NG
        Call csPutLog("asSetLogData", "自動検品対象企業取得 ｴﾗｰ:" & dbErrDescription, "Err_gsp120")
        agintError = dbErrNumber
        apstrMsg = Replace(dbErrDescription, "'", "")
    Case SQL_SUCCESS
    End Select
    
    If agintError <> 0 Then
        ReDim Preserve agstrLogData(6, 6)
        For apIdx = 0 To UBound(agstrLogData, 2)
            agstrLogData(0, apIdx) = "gsp120"   'ﾌﾟﾛｸﾞﾗﾑID
            agstrLogData(1, apIdx) = apstrMail  'ﾒｰﾙｱﾄﾞﾚｽ
            agstrLogData(2, apIdx) = ""         'ﾌｧｲﾙ名
            agstrLogData(3, apIdx) = apIdx      '行番号
            agstrLogData(4, apIdx) = ""         '企業名
            agstrLogData(5, apIdx) = ""         '営業所名
            
            'ﾒｯｾｰｼﾞ
            Select Case apIdx
            Case 0
                agstrLogData(6, apIdx) = "～自動検品_異常終了～"   'subject
            Case 1
                agstrLogData(6, apIdx) = "データ更新処理で以下のエラーが発生しました"
            Case 2
                agstrLogData(6, apIdx) = apstrMsg
            Case 3
                agstrLogData(6, apIdx) = "処理開始時間：" & apstrST
            Case 4
                agstrLogData(6, apIdx) = "処理終了時間：" & apstrET
            Case 5
                agstrLogData(6, apIdx) = "処理件数：" & apintCnt & "件"
            Case 6
                agstrLogData(6, apIdx) = "データ更新処理は､上記エラーの為失敗しました"
                 agstrLogData(3, apIdx) = 99999      '行番号
            End Select
        Next
    Else
        ReDim Preserve agstrLogData(6, 4 + UBound(xTaisyo, 2) + 1)
        For apIdx = 0 To UBound(agstrLogData, 2)
            agstrLogData(0, apIdx) = "gsp120"   'ﾌﾟﾛｸﾞﾗﾑID
            agstrLogData(1, apIdx) = apstrMail  'ﾒｰﾙｱﾄﾞﾚｽ
            agstrLogData(2, apIdx) = ""         'ﾌｧｲﾙ名
            agstrLogData(3, apIdx) = apIdx      '行番号
            agstrLogData(4, apIdx) = ""         '企業名
            agstrLogData(5, apIdx) = ""         '営業所名
            'ﾒｯｾｰｼﾞ
            Select Case apIdx
            Case 0
                agstrLogData(6, apIdx) = "～自動検品_結果報告～"   'subject
            Case 1
                agstrLogData(6, apIdx) = apstrMsg
            Case 2
                agstrLogData(6, apIdx) = "処理開始時間：" & apstrST
            Case 3
                agstrLogData(6, apIdx) = "処理終了時間：" & apstrET
            Case 4
                agstrLogData(6, apIdx) = "処理件数：" & apintCnt & "件"
            Case Else
                agstrLogData(6, apIdx) = "処理企業：(" & xTaisyo(0, apIdx - 5) & ") " & xTaisyo(1, apIdx - 5) & "  " & xTaisyo(2, apIdx - 5) & "件"
                If UBound(xTaisyo, 2) = apIdx - 5 Then
                    agstrLogData(3, apIdx) = 99999      '行番号
                End If
            End Select
        Next
    End If
    
End Sub

