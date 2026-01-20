Attribute VB_Name = "Com_EX4"
'EX4 checker program
Option Explicit

'オブジェクト(Class)モジュール内では Public のユーザー定義型は定義できません。

'ＥＸ４チェッカー送信フォーマット
'EX4 checer sending format
Public Type EX4_Snd_FORMAT
  CommandMode As String * 2    '送信モード sending mode
  Header As String * 8         'ヘッダー header
  Length As String * 3         'データ長:[OPC][D00]～[D??] data length
  OPCode As String * 2         'オペレーション operation code
  D(0 To 42) As String         'ﾌｨｰﾙﾄﾞﾃﾞｰﾀ field data
  FCC As String * 2            'FCC
End Type

'ＥＸ４チェッカー受信フォーマット
'EX4 checker receiving format
Public Type EX4_Rcv_FORMAT
  CommandMode As String * 2    '受信モード receiving mode
  Header As String * 8         'ヘッダー header
  Length As String * 3         'データ長 data length
  OPCode As String * 2         'オペレーション operation code
  D(0 To 42) As String         'ﾌｨｰﾙﾄﾞﾃﾞｰﾀ field data
  FCC As String * 2
End Type

'ＥＸ４伝送ﾁｪｯｶｰACKフォーマット
'EX4 checker Ack format
Public Type Ex4_Ack_Format
  Com_Result As Boolean         'Communication result
  Ana_SndData As EX4_Snd_FORMAT 'sending data
  Ana_RcvData As EX4_Rcv_FORMAT 'receiving data
  Data_Snd As String            'data(send)
  Data_Rcv As String            'data(receive)
  ErrCode As Integer            'error code
End Type

Public EX4_Ack As Ex4_Ack_Format
Public EX4_Com As New EX4_Com

Dim EX4_Send As EX4_Snd_FORMAT
Public Function EX4_MainCom(ByRef SqDTmp As SqData_DBFormat, ByRef OpcAck As OpcAckInf, ByVal RefNo As Integer) As Integer
'*************************************************
'機能説明：EX4ﾁｪｯｶｰ通信処理(メイン)
'種類　　：関数
'引数　　：無
'戻り値　：処理結果　True:送信異常　False:送信未処理
'*************************************************

'*************************************************
'function illustration：EX4 checker communication(main program)
'type　　             ：function
'parameter            ：SqDTmp(SqData_DBFormat),OpcAck(OpcAckInf),RefNo(refrigerative type)
'return　             ：1:normality,other:abnormality
'*************************************************

Dim i As Integer
Dim RTmp As EX4_Rcv_FORMAT
Dim Xer As Integer
Dim Ret As Boolean

 'エラー処理の設定
 On Error GoTo Ers_EX4_MainCom
 '初期化処理
 If (InsideSenInit = False) Then
  '製品情報の初期化
  InsideSenInit = OpcInfClear(OpcAck)
 End If
 '初期化が完了していない場合は、以降の処理は実行しない。
 If (EX4_Com.EX4_InitialFlg = False) Then
  Xer = -1
  GoTo EXXD
 Else
  '戻り値の初期化
  Xer = 1
 End If
 '変数の初期化
 Ret = EX4_Com.EX4_Snd_VInit(EX4_Send)
 '送信ﾃﾞｰﾀの振り分け
 EX4_Send.CommandMode = SqDTmp.SND_MD
 '要素分解
 Ret = EX4_Com.DividerForEX4(EX4_Send.D(), SqDTmp.Snd_D, 2)
 If (Ret = False) Then
  '送信ｺﾏﾝﾄﾞ設定異常
  Xer = -4
  '終了処理へ
  GoTo EXXD
 End If
 'OP部の設定
 EX4_Send.OPCode = EX4_Send.D(0)
 'EX4_Send.D()からOP部を削除→ﾌｨｰﾙﾄﾞﾃﾞｰﾀのみに変更
 For i = 0 To 41
  EX4_Send.D(i) = EX4_Send.D(i + 1)
 Next i
 EX4_Send.D(42) = Space(2)
 '各送信ｺﾏﾝﾄﾞ毎の処理
 Select Case Trim(EX4_Send.CommandMode)
  Case "T1", "T2", "T3"
   '送信処理
   EX4_Send.Length = SqDTmp.SND_D_Len
  Case "R1", "R2", "R3"
   '受信処理
   'EX4_Send.Length = "01"
  Case "I"
   '伝送初期化
   'EX4_Send.Length = "01"
  Case "S"
   '伝送ｽﾀｰﾄ
   'EX4_Send.Length = "01"
  Case "C1", "C2", "C3"
   'ﾓｰﾄﾞ指定
   'EX4_Send.Length = "01"
  Case "B"
   'ﾊﾞｯﾌｧｸﾘｱ
   'EX4_Send.Length = "01"
 End Select
 '送受信データの割り込み処理
 If (Len(Trim(EX4_Send.CommandMode)) >= 1) Then
  '送受信処理
  EX4_Ack = EX4_Com.EX4_Com_Main(EX4_Send)
  '送受信処理の結果確認
  If (EX4_Ack.Com_Result = False) Then
   '送受信処理結果が異常の場合、処理を中止する
   Xer = EX4_Ack.ErrCode
   GoTo EXXD
  Else
   '受信ﾃﾞｰﾀの解析
   Ret = EX4_Analysis_Main(EX4_Ack.Ana_RcvData, OpcAck, RefNo)
  End If
 Else
  '送信ｺﾏﾝﾄﾞ設定異常
  Xer = -4
 End If
EXXD:
 '戻り値の設定
 EX4_MainCom = Xer
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers_EX4_MainCom:
 '送受信ﾌﾟﾛｸﾞﾗﾑ異常
 Xer = -5
 GoTo EXXD

End Function
Public Function EX4_Analysis_Main(ByRef Tmp As EX4_Rcv_FORMAT, ByRef OpcInfTmp As OpcAckInf, ByRef RefNo As Integer) As Boolean
'*************************************************
'機能説明：EX4ﾁｪｯｶｰ 製品情報の解析処理
'種類　　：関数
'引数　　：無
'戻り値　：
'*************************************************

'*************************************************
'function illustration：EX4 checker data analysis(main program)
'type　　             ：function
'parameter            ：Tmp(EX4_Rcv_FORMAT),OpcInfTmp(OpcAckInf),RefNo(refrigerative type)
'return　             ：true:normality,false:abnormality
'*************************************************
Dim i As Integer
Dim Xer As Boolean
Dim Ret As Boolean

 'エラー処理の設定
 On Error GoTo Ers_EX4_Analysis_Main
 '
 'If (Left$(Trim(Tmp.CommandMode), 1) <> "R") Then
 If (Left$(Trim(Tmp.CommandMode), 1) = "*") Then
  'R*ｺﾏﾝﾄﾞ以外は処理しない
  Ret = True
  Xer = True
  GoTo EXXD
 ElseIf (Left$(Trim(Tmp.CommandMode), 1) = "?") Then
  GoTo EXXD
 End If
 '戻り値の初期化
 Xer = True
 '情報解析
 Select Case Tmp.CommandMode
  Case "R1"
   '機種ｺｰﾄﾞによる分岐処理
   'Select Case Tmp.D(0)
   ' Case "3D"
   '  'R1ﾗｲﾝ Ve-UpⅡｼﾘｰｽﾞ
   '  Ret = EX4_Analysis_KishuCode3D(Tmp, OpcInfTmp, RefNo)
   ' Case "3E"
   '  'R1ﾗｲﾝ 省工事Ve-UpⅡｼﾘｰｽﾞ
   '  Ret = EX4_Analysis_KishuCode3E(Tmp, OpcInfTmp, RefNo)
   'End Select
   Ret = EX4_Analysis(Tmp, OpcInfTmp, RefNo)
  Case "R2"
   Ret = EX4_Analysis(Tmp, OpcInfTmp, RefNo)
   '
  Case "R3"
   '
  Case "RE"
   '伝送エラー
   ErrCodeSystem = 200
  Case Else
   '特になし
 End Select
EXXD:
 '戻り値の設定
 EX4_Analysis_Main = Ret And Xer
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers_EX4_Analysis_Main:
 Xer = False
 Resume Next

End Function
Public Function EX4_RcvDataCmp(ByRef SqDTmp As SqData_DBFormat) As Integer
'*************************************************
'機能説明：EX4ﾁｪｯｶｰ 製品情報の解析処理
'種類　　：関数
'引数　　：無
'戻り値　：
'*************************************************

'*************************************************
'function illustration：EX4 checker data compare
'type　　             ：function
'parameter            ：SqDTmp(SqData_DBFormat)
'return　             ：true:normality,false:abnormality
'*************************************************
Dim TmpC As String
Dim TmpR As EX4_Rcv_FORMAT
Dim Tmp0(0 To 42) As String
Dim Ret As Boolean
Dim Xer As Boolean
Dim CmpLen As Integer
Dim i As Integer
Dim j As Integer

 'エラー処理の設定
 On Error GoTo Ers_EX4_RcvDataCmp
 '照合ﾃﾞｰﾀの有無確認
 If (Trim(SqDTmp.CmpRcv_MD) = "") Then
  '照合NG
  Xer = False
  '終了処理へ
  GoTo EXXD
 End If
 '照合結果ﾌﾗｸﾞの初期化(照合OK)
 Xer = True
 '受信ｺﾏﾝﾄﾞ
 TmpC = EX4_Ack.Ana_RcvData.CommandMode
 '照合ﾃﾞｰﾀ長:-1は受信ｺﾏﾝﾄﾞ部のﾃﾞｰﾀ長
 'CmpLen = CInt(Val(SqDTmp.CmpRcv_Len)) - 1
 'CmpLen = CInt(Val(SqDTmp.CmpRcv_Len))
 CmpLen = CInt(Val("&H" + SqDTmp.CmpRcv_Len))
 '受信ｺﾏﾝﾄﾞ部の照合
 If (TmpC <> SqDTmp.CmpRcv_MD) Or (EX4_Ack.ErrCode <> 0) Then
  '照合NG
  Xer = False
  '終了処理へ
  GoTo EXXD
 End If
 '照合ﾃﾞｰﾀ長の確認
 If (CmpLen = 0) Then
  '受信ｺﾏﾝﾄﾞ部のみ照合
  '終了処理へ
  GoTo EXXD
 ElseIf (CmpLen < 0) Then
  '照合要求無しの場合
  '照合NG
  Xer = False
  '終了処理へ
  GoTo EXXD
 End If
 '受信ﾃﾞｰﾀ(解析):TmpR(0)～TmpR(41)→D(0)～D(41)
 TmpR = EX4_Ack.Ana_RcvData
 '照合ﾃﾞｰﾀの分割:Tmp0(0)→OP部,Tmp0(1)～Tmp0(42)→D(0)～D(41)
 Ret = EX4_Com.DividerForEX4(Tmp0(), SqDTmp.CmpRcv_D, 2)
 '照合結果ﾌﾗｸﾞの初期化(照合OK)
 Xer = True
 '照合ﾃﾞｰﾀ長：-1は、開始Noを1～(CmpLen) → 0～に変更したために発生した調整値
 For i = 0 To CmpLen - 1
  If (Tmp0(i) <> "  ") Then
   For j = 1 To 2
    If (i = 0) Then
     'OP部の照合
     If (Mid$(Tmp0(i), j, 1) <> Mid$(EX4_Ack.Ana_RcvData.OPCode, j, 1)) And (Mid$(Tmp0(i), j, 1) <> "-") And (Trim(Tmp0(i)) <> "") Then
      '照合ｴﾗｰに設定
      Xer = False
     End If
    Else
     'ﾃﾞｰﾀﾌｨｰﾙﾄﾞの照合：-1は、ﾃﾞｰﾀﾌｨｰﾙﾄﾞ[D0]の開始位置の調整値( Tmp0(1)→[D0],Ana_RcvData.D(0)→[D0] )
     If (Mid$(Tmp0(i), j, 1) <> Mid$(TmpR.D(i - 1), j, 1)) And ((Mid$(Tmp0(i), j, 1) <> "-") And (Trim(Tmp0(i)) <> "")) Then
      '照合ｴﾗｰに設定
      Xer = False
     End If
    End If
   Next j
  End If
  If (Xer = False) Then
   Exit For
  End If
 Next i
EXXD:
 'エラー処理の解除
 On Error GoTo 0
 '戻り値の設定
 If (Xer = True) Then
  EX4_RcvDataCmp = 1
 Else
  EX4_RcvDataCmp = 0
 End If
 '終了
 Exit Function

'エラー処理ルーチン
Ers_EX4_RcvDataCmp:
 Xer = False
 GoTo EXXD

End Function

'no use this program
Private Function EX4_Analysis_KishuCode3D(ByRef Tmp As EX4_Rcv_FORMAT, ByRef OpcInfTmp As OpcAckInf, ByRef RefNo As Integer) As Boolean
'*************************************************
'機能説明：EX4ﾁｪｯｶｰ 製品情報の解析処理(機種ｺｰﾄﾞ:3Dh）
'種類　　：関数
'引数　　：無
'戻り値　：True→正常　False→異常
'備考　　：Ve-UpⅡ･冷暖ﾌﾘｰVe-UpⅡｼﾘｰｽﾞ
'*************************************************
Dim i As Integer
Dim Xer As Boolean
Dim Ret As Boolean
Dim Flg As Integer
Dim SenTmp As Single
Dim thm As Single
Dim RNo As Integer
Dim ReqFraction As Boolean
Dim NextFieldIsOnlyFlg As Boolean
 
 '戻り値の初期設定
 Xer = True
 'エラー処理の設定
 On Error GoTo Ers_EX4_Analysis_KishuCode3D
 '
 Select Case Tmp.OPCode
  Case "E1"
   '
  Case "E2"
   'OPC E2 の場合
   '伝送からエラーコードの取得
   OpcInfTmp.ErrCode = CInt(Val("&H" & Tmp.D(1)))
   '小数部　有
   ReqFraction = True
   'ﾌﾗｸﾞ情報→整数部と同じﾌｨｰﾙﾄﾞ
   NextFieldIsOnlyFlg = False
   '高圧圧力センサ
   RNo = 8
   GoSub CalThm
   thm = SenTmp * CSng(Flg)
   OpcInfTmp.Tc(1) = thm
   OpcInfTmp.Hp(1) = CnvFromThmToPrs(thm, RefNo)
   '低圧圧力センサ
   RNo = 6
   GoSub CalThm
   thm = SenTmp * CSng(Flg)
   OpcInfTmp.Te = thm
   OpcInfTmp.Lp = CnvFromThmToPrs(thm, RefNo)
   '小数部　無
   ReqFraction = False
   'ﾌﾗｸﾞ情報→整数部の次ﾌｨｰﾙﾄﾞ
   NextFieldIsOnlyFlg = True
   'Th3-1温度センサ
   RNo = 10
   GoSub CalThm
   OpcInfTmp.Tdi = SenTmp * CSng(Flg)
   'Th3-2温度センサ
   RNo = 12
   GoSub CalThm
   OpcInfTmp.Tds(1) = SenTmp * CSng(Flg)
   'Th3-3温度センサ
   RNo = 14
   GoSub CalThm
   OpcInfTmp.Tds(2) = SenTmp * CSng(Flg)
   '電流ｾﾝｻ
   OpcInfTmp.InvCT = CSng(Val("&H" + Tmp.D(4)))
   OpcInfTmp.CT(1) = CSng(Val("&H" + Tmp.D(25)))
   OpcInfTmp.CT(2) = CSng(Val("&H" + Tmp.D(26)))
   '圧縮機 周波数
   OpcInfTmp.InvHz = CSng(Val("&H" + Tmp.D(3)))
   'ﾌｧﾝ回転数
   OpcInfTmp.FanRpm(1) = CSng(Val("&H" + Tmp.D(28))) * 10!
   'ﾌｧﾝﾄﾞﾗｲﾊﾞｰﾁｪｯｸ
   OpcInfTmp.FanDrvChk = CInt(Val("&H" + Tmp.D(27))) And &H3
   '小数部　無
   ReqFraction = False
   'ﾌﾗｸﾞ情報→整数部と同じﾌｨｰﾙﾄﾞ
   NextFieldIsOnlyFlg = False
   '外気ｻｰﾐｽﾀ
   RNo = 17
   GoSub CalThm
   OpcInfTmp.Ta = SenTmp * CSng(Flg)
   '熱交ｻｰﾐｽﾀ
   RNo = 18
   GoSub CalThm
   OpcInfTmp.Tb(1) = SenTmp * CSng(Flg)
   '吸入ｻｰﾐｽﾀ
   RNo = 22
   GoSub CalThm
   OpcInfTmp.Ts = SenTmp * CSng(Flg)
   'ﾒｲﾝ室外熱交ｶﾞｽ管
   RNo = 19
   GoSub CalThm
   OpcInfTmp.Tg(1) = SenTmp * CSng(Flg)
   'ｻﾌﾞ室外熱交ｶﾞｽ管
   RNo = 20
   GoSub CalThm
   OpcInfTmp.Tg(2) = SenTmp * CSng(Flg)
   'ﾚｼｰﾊﾞ液管
   RNo = 23
   GoSub CalThm
   OpcInfTmp.Tl(1) = SenTmp * CSng(Flg)
   '過冷却熱交ｻｰﾐｽﾀ
   RNo = 24
   GoSub CalThm
   OpcInfTmp.Tsh = SenTmp * CSng(Flg)
   '均油管
   RNo = 21
   GoSub CalThm
   OpcInfTmp.To = SenTmp * CSng(Flg)
  Case "E3"
   'OPC E3 の場合
   '小数部　無
   ReqFraction = True
   'ﾌﾗｸﾞ情報→E3の場合はﾌｨｰﾙﾄﾞD01によって変わるので、ここではFalseにする。
   NextFieldIsOnlyFlg = False
   Select Case Tmp.D(1)
    Case "00"
     'ファン回転数
     OpcInfTmp.FanRpm(1) = CInt(Val("&H" & Tmp.D(2))) * 10
    Case "10"
     RNo = 2
     GoSub CalThm
     OpcInfTmp.Ta = SenTmp * CSng(Flg)
    Case "11"
     RNo = 2
     GoSub CalThm
     OpcInfTmp.Tb(1) = SenTmp * CSng(Flg)
    Case "12"
     RNo = 2
     GoSub CalThm
     OpcInfTmp.Tdi = SenTmp * CSng(Flg)
    Case "13"
     RNo = 2
     GoSub CalThm
     OpcInfTmp.Tds(1) = SenTmp * CSng(Flg)
    Case "14"
     RNo = 2
     GoSub CalThm
     OpcInfTmp.Tds(2) = SenTmp * CSng(Flg)
    Case "15"
     RNo = 2
     GoSub CalThm
     OpcInfTmp.Tg(1) = SenTmp * CSng(Flg)
    Case "16"
     RNo = 2
     GoSub CalThm
     OpcInfTmp.Tg(2) = SenTmp * CSng(Flg)
    Case "17"
     RNo = 2
     GoSub CalThm
     OpcInfTmp.To = SenTmp * CSng(Flg)
    Case "18"
     RNo = 2
     GoSub CalThm
     OpcInfTmp.Tl(1) = SenTmp * CSng(Flg)
    Case "19"
     RNo = 2
     GoSub CalThm
     OpcInfTmp.Tsh = SenTmp * CSng(Flg)
    Case "1A"
     RNo = 2
     GoSub CalThm
     OpcInfTmp.Ts = SenTmp * CSng(Flg)
    Case "20"
     'SW/JP情報
     OpcInfTmp.DipSW = Tmp.D(4) + Tmp.D(5)
     'ﾏｲｺﾝID
     OpcInfTmp.MiconVer = Tmp.D(8) + Tmp.D(9)
    Case Else
     '特に何もしない
   End Select
  Case "E4"
   '
  Case Else
   '
 End Select
EXXD:
'戻り値の設定
 EX4_Analysis_KishuCode3D = Xer
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'ｻｰﾐｽﾀの計算処理
CalThm:
 '温度センサ情報の取得
 If (((Val("&H" + Tmp.D(1)) And &H80) > 0) And (Tmp.OPCode = "E3")) Or (NextFieldIsOnlyFlg = True) Then
  '符号の算出
  If (CByte(Val("&h" & Tmp.D(RNo + 1))) And &H80) = CByte(&H80) Then
   Flg = -1
  Else
   Flg = 1
  End If
  '温度値の算出
  If (ReqFraction = True) Then
   '小数部が有る場合
   SenTmp = CSng(Val("&h" & Tmp.D(RNo))) + CSng(CByte(Val("&h" & Tmp.D(RNo + 1))) And &H7F) / 128!
  Else
   '小数部が無い場合
   SenTmp = CSng(Val("&h" & Tmp.D(RNo)))
  End If
 Else
  '符号の算出
  If (CByte(Val("&h" & Tmp.D(RNo))) And &H80) = CByte(&H80) Then
   Flg = -1
  Else
   Flg = 1
  End If
  '温度値の算出
  If (ReqFraction = True) Then
   '小数部が有る場合
   SenTmp = CSng(CByte(Val("&h" & Tmp.D(RNo))) And &H7F) + CSng(Val("&h" & Tmp.D(RNo + 1))) / 256!
  Else
   '少数部が無い場合
   SenTmp = CSng(CByte(Val("&h" & Tmp.D(RNo))) And &H7F)
  End If
 End If
 '呼び出し元へ戻る
 Return

'エラー処理ルーチン
Ers_EX4_Analysis_KishuCode3D:
 Xer = False
 Resume Next

End Function

'no use this program
Private Function EX4_Analysis_KishuCode3E(ByRef Tmp As EX4_Rcv_FORMAT, ByRef OpcInfTmp As OpcAckInf, ByRef RefNo As Integer) As Boolean
'*************************************************
'機能説明：EX4ﾁｪｯｶｰ 製品情報の解析処理(機種ｺｰﾄﾞ:3Eh）
'種類　　：関数
'引数　　：無
'戻り値　：True→正常　False→異常
'備考　　：省工事Ve-UpⅡｼﾘｰｽﾞ
'*************************************************
Dim i As Integer
Dim Xer As Boolean
Dim Ret As Boolean
Dim Flg As Integer
Dim SenTmp As Single
Dim thm As Single
Dim RNo As Integer
Dim ReqFraction As Boolean
Dim NextFieldIsOnlyFlg As Boolean

 '初期設定
 ReqFraction = True
 NextFieldIsOnlyFlg = False
 '
 Select Case Tmp.OPCode
  Case "E1"
   '
  Case "E2"
   'OPC E2 の場合
   '伝送からエラーコードの取得
   OpcInfTmp.ErrCode = CInt(CByte("&H" & Tmp.D(1)))
   '小数部　有
   ReqFraction = True
   'ﾌﾗｸﾞ情報→整数部と同じﾌｨｰﾙﾄﾞ
   NextFieldIsOnlyFlg = False
   '高圧圧力センサ１
   RNo = 8
   GoSub CalThm
   thm = SenTmp * CSng(Flg)
   OpcInfTmp.Tc(1) = thm
   OpcInfTmp.Hp(1) = CnvFromThmToPrs(thm, RefNo)
   '高圧圧力センサ２
   RNo = 10
   GoSub CalThm
   thm = SenTmp * CSng(Flg)
   OpcInfTmp.Tc(2) = thm
   OpcInfTmp.Hp(2) = CnvFromThmToPrs(thm, RefNo)
   '低圧圧力センサ
   RNo = 6
   GoSub CalThm
   thm = SenTmp * CSng(Flg)
   OpcInfTmp.Te = thm
   OpcInfTmp.Lp = CnvFromThmToPrs(thm, RefNo)
   '小数部　無
   ReqFraction = False
   'ﾌﾗｸﾞ情報→整数部の次ﾌｨｰﾙﾄﾞ
   NextFieldIsOnlyFlg = True
   'Th3-1温度センサ
   RNo = 12
   GoSub CalThm
   OpcInfTmp.Tdi = SenTmp * CSng(Flg)
   'Th3-2温度センサ
   RNo = 14
   GoSub CalThm
   OpcInfTmp.Tds(1) = SenTmp * CSng(Flg)
   'Th3-3温度センサ
   RNo = 16
   GoSub CalThm
   OpcInfTmp.Tds(2) = SenTmp * CSng(Flg)
   '電流ｾﾝｻ
   OpcInfTmp.InvCT = CSng(CByte("&H" + Tmp.D(4)))
   OpcInfTmp.CT(1) = CSng(CByte("&H" + Tmp.D(29)))
   OpcInfTmp.CT(2) = CSng(CByte("&H" + Tmp.D(30)))
   '圧縮機 周波数
   OpcInfTmp.InvHz = CSng(CByte("&H" + Tmp.D(3)))
   'ﾌｧﾝ回転数
   OpcInfTmp.FanRpm(1) = CSng(CByte("&H" + Tmp.D(32))) * 10!
   'ﾌｧﾝﾄﾞﾗｲﾊﾞｰﾁｪｯｸ
   OpcInfTmp.FanDrvChk = CInt(CByte("&H" + Tmp.D(31)) And &H3)
   '小数部　無
   ReqFraction = False
   'ﾌﾗｸﾞ情報→整数部と同じﾌｨｰﾙﾄﾞ
   NextFieldIsOnlyFlg = False
   '外気ｻｰﾐｽﾀ
   RNo = 19
   GoSub CalThm
   OpcInfTmp.Ta = SenTmp * CSng(Flg)
   '熱交ｻｰﾐｽﾀ
   RNo = 26
   GoSub CalThm
   OpcInfTmp.Tb(1) = SenTmp * CSng(Flg)
   '吸入ｻｰﾐｽﾀ
   RNo = 25
   GoSub CalThm
   OpcInfTmp.Ts = SenTmp * CSng(Flg)
   '受液器ｶﾞｽ抜き
   RNo = 28
   GoSub CalThm
   OpcInfTmp.Tg(1) = SenTmp * CSng(Flg)
   'ｻﾌﾞ室外熱交ｶﾞｽ管
   RNo = 20
   GoSub CalThm
   OpcInfTmp.Tg(2) = SenTmp * CSng(Flg)
   'ﾚｼｰﾊﾞ液管
   RNo = 23
   GoSub CalThm
   OpcInfTmp.Tl(1) = SenTmp * CSng(Flg)
   '冷媒調整器液管
   RNo = 21
   GoSub CalThm
   OpcInfTmp.Tl(3) = SenTmp * CSng(Flg)
   '過冷却熱交ｻｰﾐｽﾀ
   RNo = 22
   GoSub CalThm
   OpcInfTmp.Tsh = SenTmp * CSng(Flg)
   '均油管
   RNo = 27
   GoSub CalThm
   OpcInfTmp.To = SenTmp * CSng(Flg)
  Case "E3"
   'OPC E3 の場合
   '小数部　無
   ReqFraction = True
   'ﾌﾗｸﾞ情報→E3の場合はﾌｨｰﾙﾄﾞD01によって変わるので、ここではFalseにする。
   NextFieldIsOnlyFlg = False
   Select Case Tmp.D(1)
    Case "00"
     '伝送からエラーコードの取得
     OpcInfTmp.ErrCode = CInt(CByte("&H" & Tmp.D(2)))
    Case "10"
     RNo = 2
     GoSub CalThm
     OpcInfTmp.Ta = SenTmp * CSng(Flg)
    Case "11"
     RNo = 2
     GoSub CalThm
     OpcInfTmp.Tb(1) = SenTmp * CSng(Flg)
    Case "12"
     RNo = 2
     GoSub CalThm
     OpcInfTmp.Tdi = SenTmp * CSng(Flg)
    Case "13"
     RNo = 2
     GoSub CalThm
     OpcInfTmp.Tds(1) = SenTmp * CSng(Flg)
    Case "14"
     RNo = 2
     GoSub CalThm
     OpcInfTmp.Tds(2) = SenTmp * CSng(Flg)
    Case "15"
     RNo = 2
     GoSub CalThm
     OpcInfTmp.Tg(1) = SenTmp * CSng(Flg)
    Case "16"
     RNo = 2
     GoSub CalThm
     OpcInfTmp.Tg(2) = SenTmp * CSng(Flg)
    Case "17"
     RNo = 2
     GoSub CalThm
     OpcInfTmp.To = SenTmp * CSng(Flg)
    Case "18"
     RNo = 2
     GoSub CalThm
     OpcInfTmp.Tl(1) = SenTmp * CSng(Flg)
    Case "19"
     RNo = 2
     GoSub CalThm
     OpcInfTmp.Tsh = SenTmp * CSng(Flg)
    Case "1A"
     RNo = 2
     GoSub CalThm
     OpcInfTmp.Ts = SenTmp * CSng(Flg)
    Case "20"
     'SW/JP情報
     OpcInfTmp.DipSW = Tmp.D(4) + Tmp.D(5)
     'ﾏｲｺﾝID
     OpcInfTmp.MiconVer = Tmp.D(8) + Tmp.D(9)
   Case Else
     '特に何もしない
   End Select
  Case "E4"
   '
  Case Else
   '特に何もしない
 End Select
EXXD:
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'ｻｰﾐｽﾀの計算処理
CalThm:
 '温度センサ情報の取得
 If (((CByte("&H" + Tmp.D(1)) And &H80) > 0) And (Tmp.OPCode = "E3")) Or (NextFieldIsOnlyFlg = True) Then
  '符号の算出
  If (CByte("&h" & Tmp.D(RNo + 1)) And &H80) = CByte(&H80) Then
   Flg = -1
  Else
   Flg = 1
  End If
  '温度値の算出
  If (ReqFraction = True) Then
   '小数部が有る場合
   SenTmp = CSng(CByte("&h" & Tmp.D(RNo))) + CSng(CByte("&h" & Tmp.D(RNo + 1)) And &H7F) / 128!
  Else
   '小数部が無い場合
   SenTmp = CSng(CByte("&h" & Tmp.D(RNo)))
  End If
 Else
  '符号の算出
  If (CByte("&h" & Tmp.D(RNo)) And &H80) = CByte(&H80) Then
   Flg = -1
  Else
   Flg = 1
  End If
  '温度値の算出
  If (ReqFraction = True) Then
   '小数部が有る場合
   SenTmp = CSng(CByte("&h" & Tmp.D(RNo)) And &H7F) + CSng(CByte("&h" & Tmp.D(RNo + 1))) / 256!
  Else
   '少数部が無い場合
   SenTmp = CSng(CByte("&h" & Tmp.D(RNo)) And &H7F)
  End If
 End If
 '呼び出し元へ戻る
 Return

End Function
Private Function EX4_Analysis(ByRef Tmp As EX4_Rcv_FORMAT, ByRef OpcInfTmp As OpcAckInf, ByRef RefNo As Integer) As Boolean
'*************************************************
'機能説明：EX4ﾁｪｯｶｰ 製品情報の解析処理
'種類　　：関数
'引数　　：無
'戻り値　：True→正常　False→異常
'備考　　：
'*************************************************

'*************************************************
'function illustration：EX4 checker data analysis
'type　　             ：function
'parameter            ：Tmp(EX4_Rcv_FORMAT),OpcInfTmp(OpcAckInf),RefNo(refrigerative type)
'return　             ：true:normality,false:abnormality
'*************************************************

Dim i As Integer
Dim j As Integer
Dim DtbNo As Integer
Dim Xer As Boolean
Dim Ret As Boolean
Dim Flg As Integer
Dim SenTmp As Single
Dim thm As Single
Dim RNo As Integer
Dim ReqFraction As Boolean
Dim NextFieldIsOnlyFlg As Boolean
Dim tmpstr As String
Dim tmpint As Integer
Dim E3Code As Integer

Dim Temp51 As Single
Dim Temp52 As Single

Dim CMem As CFormat

 '戻り値の初期設定
 Xer = True
 'エラー処理の設定
 On Error GoTo Ers_EX4_Analysis
 '
 OPCCODE = CSng(CByte("&H" + Tmp.OPCode))
 
 For i = 0 To 42
  Ex4_Layout(i) = CSng(CByte("&H" + Tmp.D(i)))
 Next i
 
 Select Case Tmp.OPCode
  Case "E1"
   '
  Case "E2"
   'OPC E2 の場合
   For i = 0 To E2Mem.Len - 1
    For j = 0 To 199
     If E2Mem.DataName(i) = Var_dat(j).Var_Name Then
      DtbNo = j
      Exit For
     ElseIf j >= 199 Then
      Xer = False
      GoTo EXXD
     End If
    Next j
   
    Select Case E2Mem.CalcData(i)
    Case 0 'NONE
     DTB_TMP(DtbNo) = CSng(CByte("&H" + Tmp.D(i)))
    Case 1 'HEX
     DTB_TMP(DtbNo) = CSng(CByte("&H" + Tmp.D(i)))
    Case 2 'BYTE
     DTB_TMP(DtbNo) = CSng(CByte("&H" + Tmp.D(i)))
    Case 3 'TEMP1
     ReqFraction = True
     NextFieldIsOnlyFlg = False
     RNo = i
     GoSub CalThm
     thm = SenTmp * CSng(Flg)
     DTB_TMP(DtbNo) = thm
'     DTB_TMP(DtbNo - 41) = CnvFromThmToPrs(thm, RefNo)
     DTB_TMP(DtbNo) = CnvFromThmToPrs(thm, RefNo)
     i = i + 1
    Case 4 'TEMP2
     ReqFraction = False
     NextFieldIsOnlyFlg = True
     RNo = i
     GoSub CalThm
     DTB_TMP(DtbNo) = SenTmp * CSng(Flg)
     i = i + 1
    Case 5 'TEMP3
     ReqFraction = False
     NextFieldIsOnlyFlg = False
     RNo = i
     GoSub CalThm
     DTB_TMP(DtbNo) = SenTmp * CSng(Flg)
    Case 6 'BYTE*10
     DTB_TMP(DtbNo) = CSng(CByte("&H" + Tmp.D(i))) * 10!
    Case 7 'Press(M)
     tmpstr = "&H" + Tmp.D(i) + Tmp.D(i + 1)
     DTB_TMP(DtbNo) = CSng(CInt(tmpstr)) / 100 * 9.806
     i = i + 1
    Case 8 'Press(K)
     tmpstr = "&H" + Tmp.D(i) + Tmp.D(i + 1)
     DTB_TMP(DtbNo) = CSng(CInt(tmpstr)) / 100
     i = i + 1
    Case 9 '2BYTE/10
     tmpstr = "&H" + Tmp.D(i) + Tmp.D(i + 1)
     DTB_TMP(DtbNo) = CSng(CInt(tmpstr)) / 10
     i = i + 1
    Case 10 '2BYTE
     tmpstr = "&H" + Tmp.D(i) + Tmp.D(i + 1)
     DTB_TMP(DtbNo) = CSng(CInt(tmpstr))
     i = i + 1
    Case 11 'EV
     tmpint = CInt(Tmp.D(i)) And &H7F
     DTB_TMP(DtbNo) = CSng(tmpstr + CByte(Tmp.D(i + 1)))
     i = i + 1
    Case 12 'ID
     OpcInfTmp.MiconVer = Tmp.D(i) + Tmp.D(i + 1)
     DTB_TMP(DtbNo) = OpcInfTmp.MiconVer
     i = i + 1
    Case 13 'ERR
     OpcInfTmp.ErrCode = CInt(CByte("&H" & Tmp.D(i)))
     DTB_TMP(DtbNo) = OpcInfTmp.ErrCode
    Case Else 'ありえない設定の場合はNONEと同じにする
     DTB_TMP(DtbNo) = CSng(Tmp.D(i))
    End Select
   Next i
  Case "E3"
   'OPC E3 の場合
   E3Code = CInt("&H" + Tmp.D(1))
   For i = 0 To E3Mem(E3Code).Len - 1
    For j = 0 To 199
     If E3Mem(E3Code).DataName(i) = Var_dat(j).Var_Name Then
      DtbNo = j
      Exit For
     ElseIf j >= 199 Then
      Xer = False
      GoTo EXXD
     End If
    Next j
   
    Select Case E3Mem(E3Code).CalcData(i)
    Case 0 'NONE
     DTB_TMP(DtbNo) = Tmp.D(i)
    Case 1 'HEX
     DTB_TMP(j) = CSng(CByte("&H" + Tmp.D(i)))
    Case 2 'BYTE
     DTB_TMP(DtbNo) = CSng(CByte("&H" + Tmp.D(i)))
    Case 3 '2BYTE
     tmpstr = "&H" + Tmp.D(i) + Tmp.D(i + 1)
     DTB_TMP(DtbNo) = CSng(CInt(tmpstr))
     i = i + 1
    Case 4 '3BYTE
     tmpstr = "&H" + Tmp.D(i) + Tmp.D(i + 1) + Tmp.D(i + 2)
     DTB_TMP(DtbNo) = CSng(CLng(tmpstr))
     i = i + 2
    Case 5 '4BYTE
     tmpstr = "&H" + Tmp.D(i) + Tmp.D(i + 1) + Tmp.D(i + 2) + Tmp.D(i + 3)
     DTB_TMP(DtbNo) = CSng(CLng(tmpstr))
     i = i + 3
    Case 6 'TEMP4
     RNo = i
     GoSub CalThm
     DTB_TMP(DtbNo) = SenTmp * CSng(Flg)
    Case 7 'BYTE*10
     DTB_TMP(DtbNo) = CSng(CByte("&H" + Tmp.D(i))) * 10!
    Case 8 'Press(M)
     tmpstr = "&H" + Tmp.D(i) + Tmp.D(i + 1)
     DTB_TMP(DtbNo) = CSng(CInt(tmpstr)) / 100 * 9.806
     i = i + 1
    Case 9 'Press(K)
     tmpstr = "&H" + Tmp.D(i) + Tmp.D(i + 1)
     DTB_TMP(DtbNo) = CSng(CInt(tmpstr)) / 100
     i = i + 1
    Case 10 '2BYTE/10
     tmpstr = "&H" + Tmp.D(i) + Tmp.D(i + 1)
     DTB_TMP(DtbNo) = CSng(CInt(tmpstr)) / 10
     i = i + 1
    Case 11 'EV
     tmpint = CInt(Tmp.D(i)) And &H7F
     DTB_TMP(DtbNo) = CSng(tmpstr + CByte(Tmp.D(i + 1)))
     i = i + 1
    Case 12 'ID
     OpcInfTmp.MiconVer = Tmp.D(i) + Tmp.D(i + 1)
     DTB_TMP(DtbNo) = OpcInfTmp.MiconVer
     i = i + 1
    Case 13 'ERR
     OpcInfTmp.ErrCode = CInt(CByte("&H" & Tmp.D(i)))
     DTB_TMP(DtbNo) = OpcInfTmp.ErrCode
    Case 14 'TEMP1
     ReqFraction = True
     NextFieldIsOnlyFlg = False
     RNo = i
     GoSub CalThm
     thm = SenTmp * CSng(Flg)
     DTB_TMP(DtbNo) = thm
'     DTB_TMP(DtbNo - 41) = CnvFromThmToPrs(thm, RefNo)
     DTB_TMP(DtbNo) = CnvFromThmToPrs(thm, RefNo)
     i = i + 1
    Case 15 'TEMP2
     ReqFraction = False
     NextFieldIsOnlyFlg = True
     RNo = i
     GoSub CalThm
     DTB_TMP(DtbNo) = SenTmp * CSng(Flg)
     i = i + 1
    Case 16 'TEMP3
     ReqFraction = False
     NextFieldIsOnlyFlg = False
     RNo = i
     GoSub CalThm
     DTB_TMP(DtbNo) = SenTmp * CSng(Flg)
    Case Else 'ありえない設定の場合はNONEと同じにする
     DTB_TMP(DtbNo) = Tmp.D(i)
    End Select
   Next i
  
  Case "E4"
   '
  '20070822 室内機スイングフラップチェック対応
  Case "C0"
  'OPC C0 D2 bit6 がリミットスイッチ状態
   If (&H40 And CSng(CByte("&H" + Tmp.D(2)))) = &H40 Then
    SwingLimitON = True
   Else
    SwingLimitOFF = True
   End If
   
   If SwingLimitON And SwingLimitOFF Then SwingFlapOK = 1

  '20070821 C2~C6コマンド対応
  Case "C0", "C1", "C2", "C3", "C4", "C5", "C6"
   Select Case Tmp.OPCode
   Case "C0"
    CMem = C0Mem
   Case "C1"
    CMem = C1Mem
   Case "C2"
    CMem = C2Mem
   Case "C3"
    CMem = C3Mem
   Case "C4"
    CMem = C4Mem
   Case "C5"
    CMem = C5Mem
   Case "C6"
    CMem = C6Mem
   End Select
   
   For i = 0 To CMem.Len - 1
    For j = 0 To 199
     If CMem.DataName(i) = Var_dat(j).Var_Name Then
      DtbNo = j
      Exit For
     ElseIf j >= 199 Then
      Xer = False
      GoTo EXXD
     End If
    Next j
   
    Select Case CMem.CalcData(i)
    Case 0 'NONE
     DTB_TMP(DtbNo) = CSng(CByte("&H" + Tmp.D(i)))
    Case 1 'HEX
     DTB_TMP(DtbNo) = CSng(CByte("&H" + Tmp.D(i)))
    Case 2 'BYTE
     DTB_TMP(DtbNo) = CSng(CByte("&H" + Tmp.D(i)))
    Case 3 'TEMP1
     ReqFraction = True
     NextFieldIsOnlyFlg = False
     RNo = i
     GoSub CalThm
     thm = SenTmp * CSng(Flg)
     DTB_TMP(DtbNo) = thm
'     DTB_TMP(DtbNo - 41) = CnvFromThmToPrs(thm, RefNo)
     DTB_TMP(DtbNo) = CnvFromThmToPrs(thm, RefNo)
     i = i + 1
    Case 4 'TEMP2
     ReqFraction = False
     NextFieldIsOnlyFlg = True
     RNo = i
     GoSub CalThm
     DTB_TMP(DtbNo) = SenTmp * CSng(Flg)
     i = i + 1
    Case 5 'TEMP3
     ReqFraction = False
     NextFieldIsOnlyFlg = False
     RNo = i
     GoSub CalThm
     DTB_TMP(DtbNo) = SenTmp * CSng(Flg)
    Case 6 'BYTE*10
     DTB_TMP(DtbNo) = CSng(CByte("&H" + Tmp.D(i))) * 10!
    Case 7 'Press(M)
     tmpstr = "&H" + Tmp.D(i) + Tmp.D(i + 1)
     DTB_TMP(DtbNo) = CSng(CInt(tmpstr)) / 100 * 9.806
     i = i + 1
    Case 8 'Press(K)
     tmpstr = "&H" + Tmp.D(i) + Tmp.D(i + 1)
     DTB_TMP(DtbNo) = CSng(CInt(tmpstr)) / 100
     i = i + 1
    Case 9 '2BYTE/10
     tmpstr = "&H" + Tmp.D(i) + Tmp.D(i + 1)
     DTB_TMP(DtbNo) = CSng(CInt(tmpstr)) / 10
     i = i + 1
    Case 10 '2BYTE
     tmpstr = "&H" + Tmp.D(i) + Tmp.D(i + 1)
     DTB_TMP(DtbNo) = CSng(CInt(tmpstr))
     i = i + 1
    Case 11 'EV
     tmpint = CInt(Tmp.D(i)) And &H7F
     DTB_TMP(DtbNo) = CSng(tmpstr + CByte(Tmp.D(i + 1)))
     i = i + 1
    Case 12 'ID
     OpcInfTmp.MiconVer = Tmp.D(i) + Tmp.D(i + 1)
     DTB_TMP(DtbNo) = OpcInfTmp.MiconVer
     i = i + 1
    Case 13 'ERR
     OpcInfTmp.ErrCode = CInt(CByte("&H" & Tmp.D(i)))
     DTB_TMP(DtbNo) = OpcInfTmp.ErrCode
    Case 14 'TEMP5
     tmpint = CInt(CByte("&H" & Tmp.D(i)))
     
     If (tmpint And &H40) = &H40 Then
      Flg = -1
     Else
      Flg = 1
     End If
     
     Temp51 = CSng(CByte("&H" & Tmp.D(i + 1)))
     
     If (tmpint And &H1) = &H1 Then
      Temp51 = Temp51 + 256
     End If
     
     Temp52 = CSng(CByte("&H" & Tmp.D(i + 1))) / 256
     
     DTB_TMP(DtbNo) = (Temp51 + Temp52) * Flg
     i = i + 2
    Case 15 'TEMP6
     '2の補数形式
     DTB_TMP(DtbNo) = CSng(CByte("&h0" + Tmp.D(1 + i)))
     If (DTB_TMP(DtbNo) > 128) Then
      DTB_TMP(DtbNo) = DTB_TMP(DtbNo) - &H100
     End If
     DTB_TMP(DtbNo) = DTB_TMP(DtbNo) + CSng(CInt(CByte("&h" + Tmp.D(i)) And &HFE)) / 256
     i = i + 1
    Case 16 'TEMP7
     DTB_TMP(DtbNo) = CSng(CByte("&h0" + Tmp.D(1 + i)))
     DTB_TMP(DtbNo) = DTB_TMP(DtbNo) + CSng(CInt(CByte("&h" + Tmp.D(i)) And &HFE)) / 256
     i = i + 1
    Case 17 'R2Byte/10
     tmpstr = "&H" + Tmp.D(i + 1) + Tmp.D(i)
     DTB_TMP(DtbNo) = CSng(CInt(tmpstr)) / 10
     i = i + 1
    
    Case Else 'ありえない設定の場合はNONEと同じにする
     DTB_TMP(DtbNo) = CSng(Tmp.D(i))
    End Select
   Next i

'  Case "C0"
'   'OPC C0 の場合
'   For i = 0 To C0Mem.Len - 1
'    For j = 0 To 199
'     If C0Mem.DataName(i) = Var_dat(j).Var_Name Then
'      DtbNo = j
'      Exit For
'     ElseIf j >= 199 Then
'      Xer = False
'      GoTo EXXD
'     End If
'    Next j
'
'    Select Case C0Mem.CalcData(i)
'    Case 0 'NONE
'     DTB_TMP(DtbNo) = CSng(CByte("&H" + Tmp.D(i)))
'    Case 1 'HEX
'     DTB_TMP(DtbNo) = CSng(CByte("&H" + Tmp.D(i)))
'    Case 2 'BYTE
'     DTB_TMP(DtbNo) = CSng(CByte("&H" + Tmp.D(i)))
'    Case 3 'TEMP1
'     ReqFraction = True
'     NextFieldIsOnlyFlg = False
'     RNo = i
'     GoSub CalThm
'     thm = SenTmp * CSng(Flg)
'     DTB_TMP(DtbNo) = thm
''     DTB_TMP(DtbNo - 41) = CnvFromThmToPrs(thm, RefNo)
'     DTB_TMP(DtbNo) = CnvFromThmToPrs(thm, RefNo)
'     i = i + 1
'    Case 4 'TEMP2
'     ReqFraction = False
'     NextFieldIsOnlyFlg = True
'     RNo = i
'     GoSub CalThm
'     DTB_TMP(DtbNo) = SenTmp * CSng(Flg)
'     i = i + 1
'    Case 5 'TEMP3
'     ReqFraction = False
'     NextFieldIsOnlyFlg = False
'     RNo = i
'     GoSub CalThm
'     DTB_TMP(DtbNo) = SenTmp * CSng(Flg)
'    Case 6 'BYTE*10
'     DTB_TMP(DtbNo) = CSng(CByte("&H" + Tmp.D(i))) * 10!
'    Case 7 'Press(M)
'     tmpstr = "&H" + Tmp.D(i) + Tmp.D(i + 1)
'     DTB_TMP(DtbNo) = CSng(CInt(tmpstr)) / 100 * 9.806
'     i = i + 1
'    Case 8 'Press(K)
'     tmpstr = "&H" + Tmp.D(i) + Tmp.D(i + 1)
'     DTB_TMP(DtbNo) = CSng(CInt(tmpstr)) / 100
'     i = i + 1
'    Case 9 '2BYTE/10
'     tmpstr = "&H" + Tmp.D(i) + Tmp.D(i + 1)
'     DTB_TMP(DtbNo) = CSng(CInt(tmpstr)) / 10
'     i = i + 1
'    Case 10 '2BYTE
'     tmpstr = "&H" + Tmp.D(i) + Tmp.D(i + 1)
'     DTB_TMP(DtbNo) = CSng(CInt(tmpstr))
'     i = i + 1
'    Case 11 'EV
'     tmpint = CInt(Tmp.D(i)) And &H7F
'     DTB_TMP(DtbNo) = CSng(tmpstr + CByte(Tmp.D(i + 1)))
'     i = i + 1
'    Case 12 'ID
'     OpcInfTmp.MiconVer = Tmp.D(i) + Tmp.D(i + 1)
'     DTB_TMP(DtbNo) = OpcInfTmp.MiconVer
'     i = i + 1
'    Case 13 'ERR
'     OpcInfTmp.ErrCode = CInt(CByte("&H" & Tmp.D(i)))
'     DTB_TMP(DtbNo) = OpcInfTmp.ErrCode
'    Case 14 'TEMP5
'     tmpint = CInt(CByte("&H" & Tmp.D(i)))
'
'     If (tmpint And &H40) = &H40 Then
'      Flg = -1
'     Else
'      Flg = 1
'     End If
'
'     Temp51 = CSng(CByte("&H" & Tmp.D(i + 1)))
'
'     If (tmpint And &H1) = &H1 Then
'      Temp51 = Temp51 + 256
'     End If
'
'     Temp52 = CSng(CByte("&H" & Tmp.D(i + 1))) / 256
'
'     DTB_TMP(DtbNo) = (Temp51 + Temp52) * Flg
'     i = i + 2
'    Case Else 'ありえない設定の場合はNONEと同じにする
'     DTB_TMP(DtbNo) = CSng(Tmp.D(i))
'    End Select
'   Next i
'
'  Case "C1"
'   'OPC C1 の場合
'   For i = 0 To C1Mem.Len - 1
'    For j = 0 To 199
'     If C1Mem.DataName(i) = Var_dat(j).Var_Name Then
'      DtbNo = j
'      Exit For
'     ElseIf j >= 199 Then
'      Xer = False
'      GoTo EXXD
'     End If
'    Next j
'
'    Select Case C1Mem.CalcData(i)
'    Case 0 'NONE
'     DTB_TMP(DtbNo) = CSng(CByte("&H" + Tmp.D(i)))
'    Case 1 'HEX
'     DTB_TMP(DtbNo) = CSng(CByte("&H" + Tmp.D(i)))
'    Case 2 'BYTE
'     DTB_TMP(DtbNo) = CSng(CByte("&H" + Tmp.D(i)))
'    Case 3 'TEMP1
'     ReqFraction = True
'     NextFieldIsOnlyFlg = False
'     RNo = i
'     GoSub CalThm
'     thm = SenTmp * CSng(Flg)
'     DTB_TMP(DtbNo) = thm
''     DTB_TMP(DtbNo - 41) = CnvFromThmToPrs(thm, RefNo)
'     DTB_TMP(DtbNo) = CnvFromThmToPrs(thm, RefNo)
'     i = i + 1
'    Case 4 'TEMP2
'     ReqFraction = False
'     NextFieldIsOnlyFlg = True
'     RNo = i
'     GoSub CalThm
'     DTB_TMP(DtbNo) = SenTmp * CSng(Flg)
'     i = i + 1
'    Case 5 'TEMP3
'     ReqFraction = False
'     NextFieldIsOnlyFlg = False
'     RNo = i
'     GoSub CalThm
'     DTB_TMP(DtbNo) = SenTmp * CSng(Flg)
'    Case 6 'BYTE*10
'     DTB_TMP(DtbNo) = CSng(CByte("&H" + Tmp.D(i))) * 10!
'    Case 7 'Press(M)
'     tmpstr = "&H" + Tmp.D(i) + Tmp.D(i + 1)
'     DTB_TMP(DtbNo) = CSng(CInt(tmpstr)) / 100 * 9.806
'     i = i + 1
'    Case 8 'Press(K)
'     tmpstr = "&H" + Tmp.D(i) + Tmp.D(i + 1)
'     DTB_TMP(DtbNo) = CSng(CInt(tmpstr)) / 100
'     i = i + 1
'    Case 9 '2BYTE/10
'     tmpstr = "&H" + Tmp.D(i) + Tmp.D(i + 1)
'     DTB_TMP(DtbNo) = CSng(CInt(tmpstr)) / 10
'     i = i + 1
'    Case 10 '2BYTE
'     tmpstr = "&H" + Tmp.D(i) + Tmp.D(i + 1)
'     DTB_TMP(DtbNo) = CSng(CInt(tmpstr))
'     i = i + 1
'    Case 11 'EV
'     tmpint = CInt(Tmp.D(i)) And &H7F
'     DTB_TMP(DtbNo) = CSng(tmpstr + CByte(Tmp.D(i + 1)))
'     i = i + 1
'    Case 12 'ID
'     OpcInfTmp.MiconVer = Tmp.D(i) + Tmp.D(i + 1)
'     DTB_TMP(DtbNo) = OpcInfTmp.MiconVer
'     i = i + 1
'    Case 13 'ERR
'     OpcInfTmp.ErrCode = CInt(CByte("&H" & Tmp.D(i)))
'     DTB_TMP(DtbNo) = OpcInfTmp.ErrCode
'    Case 14 'TEMP5
'     tmpint = CInt(CByte("&H" & Tmp.D(i)))
'
'     If (tmpint And &H40) = &H40 Then
'      Flg = -1
'     Else
'      Flg = 1
'     End If
'
'     Temp51 = CSng(CByte("&H" & Tmp.D(i + 1)))
'
'     If (tmpint And &H1) = &H1 Then
'      Temp51 = Temp51 + 256
'     End If
'
'     Temp52 = CSng(CByte("&H" & Tmp.D(i + 1))) / 256
'
'     DTB_TMP(DtbNo) = (Temp51 + Temp52) * Flg
'     i = i + 2
'    Case Else 'ありえない設定の場合はNONEと同じにする
'     DTB_TMP(DtbNo) = CSng(Tmp.D(i))
'    End Select
'   Next i
  
  Case Else
   '
 End Select
EXXD:
'戻り値の設定
 EX4_Analysis = Xer
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'ｻｰﾐｽﾀの計算処理
CalThm:
 '温度センサ情報の取得
 If (((Val("&H" + Tmp.D(1)) And &H80) > 0) And (Tmp.OPCode = "E3")) Or (NextFieldIsOnlyFlg = True) Then
  '符号の算出
  If (CByte(Val("&h" & Tmp.D(RNo + 1))) And &H80) = CByte(&H80) Then
   Flg = -1
  Else
   Flg = 1
  End If
  '温度値の算出
  If (ReqFraction = True) Then
   '小数部が有る場合
   SenTmp = CSng(Val("&h" & Tmp.D(RNo))) + CSng(CByte(Val("&h" & Tmp.D(RNo + 1))) And &H7F) / 128!
  Else
   '小数部が無い場合
   SenTmp = CSng(Val("&h" & Tmp.D(RNo)))
  End If
 Else
  '符号の算出
  If (CByte(Val("&h" & Tmp.D(RNo))) And &H80) = CByte(&H80) Then
   Flg = -1
  Else
   Flg = 1
  End If
  '温度値の算出
  If (ReqFraction = True) Then
   '小数部が有る場合
   SenTmp = CSng(CByte(Val("&h" & Tmp.D(RNo))) And &H7F) + CSng(Val("&h" & Tmp.D(RNo + 1))) / 256!
  Else
   '少数部が無い場合
   SenTmp = CSng(CByte(Val("&h" & Tmp.D(RNo))) And &H7F)
  End If
 End If
 '呼び出し元へ戻る
 Return

'エラー処理ルーチン
Ers_EX4_Analysis:
 Xer = False
 Resume Next

End Function
Private Function CnvFromThmToPrs(ByRef thm As Single, ByRef KindOfRef As Integer) As Single
'*************************************************
'機能説明：飽和温度→圧力換算処理
'種類　　：関数
'引数　　：無
'戻り値　：圧力値
'*************************************************

'*************************************************
'function illustration：calculate data form thermistor to pressure
'type　　             ：function
'parameter            ：thm(receive data),KindOfRef(refrigerative type)
'return　             ：pressure
'*************************************************

Dim Prs As Single
Dim a As Single
Dim b As Single

 '飽和温度→圧力換算式
 Select Case KindOfRef
  Case 1
   '冷媒：R407C
   If thm < 61.602 Then a = 1.809: b = 14.989 Else a = 1.509: b = 22.388
   If thm < 49.36 Then a = 2.283: b = 6.165
   If thm < 36.757 Then a = 2.905: b = -2.081
   If thm < 25.517 Then a = 3.727: b = -9.816
   If thm < 14.037 Then a = 4.76: b = -16.385
   If thm < 5.035 Then a = 6.029: b = -22.131
   If thm < -4.647 Then a = 7.737: b = -27.273
   If thm < -13.346 Then a = 10.143: b = -31.76
   If thm < -22.631 Then a = 15.943: b = -36.98
  Case 2
   '冷媒：R410A
   If (thm < 48.88) Then a = 1.694: b = -0.382 Else a = 1.24: b = 12.82
   If (thm < 29.01) Then a = 2.549: b = -15.22
   If (thm < 8.46) Then a = 4.046: b = -29.13
   If (thm < -11.99) Then a = 7.074: b = -41.98
   If (thm < -32.98) Then a = 14.37: b = -51.23
  Case Else
   '冷媒：R22
   If (thm < 61.13) Then a = 2.082: b = 10.731 Else a = 1.621: b = 21.897
   If (thm < 45.71) Then a = 2.703: b = 0.302
   If (thm < 31.11) Then a = 3.548: b = -9.333
   If (thm < 17.28) Then a = 4.729: b = -18.188
   If (thm < 4.04) Then a = 6.387: b = -25.978
   If (thm < -8.1) Then a = 8.711: b = -32.487
   If (thm < -19.42) Then a = 12.09: b = -37.555
   If (thm < -30.3) Then a = 17.106: b = -40.565
 End Select
 '圧力値への変換式
 CnvFromThmToPrs = (thm - b) / a

End Function

