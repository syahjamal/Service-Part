Attribute VB_Name = "Com_QA"
'QA checker communication program

Option Explicit

'オブジェクト(Class)モジュール内では Public のユーザー定義型は定義できません。
'ＱＡチェッカー送信フォーマット
'QA checker sending format
Public Type QA_Snd_FORMAT
  CommandMode As String * 2    '送信モード
  Length As String * 3         'データ長
  RoomCode As String * 2
  TblMode As String * 2
  OPCode As String * 2         'オペレーション
  Headre As String * 2
  Flag As String * 2
  D(0 To 16) As String        'ﾌｨｰﾙﾄﾞﾃﾞｰﾀ
  Sum As String * 2
  Bcc As String * 2
End Type
'ＱＡチェッカー受信フォーマット
'QA checker receiving format
Public Type QA_Rcv_FORMAT
  CommandMode As String * 2    '受信モード
  Length As String * 3         'データ長
  RoomCode As String * 2
  ComResult As String * 2
  OPCode As String * 2         'オペレーション
  Headre As String * 2
  Flag As String * 2
  D(0 To 16) As String        'ﾌｨｰﾙﾄﾞﾃﾞｰﾀ
  Sum As String * 2
  Bcc As String * 2
End Type
'ＱＡ伝送ﾁｪｯｶｰACKフォーマット
'QA checker ack format
Public Type QA_Ack_Format
  Com_Result As Boolean
  Ana_SndData As QA_Snd_FORMAT
  Ana_RcvData As QA_Rcv_FORMAT
  Data_Snd As String
  Data_Rcv As String
  ErrCode As Integer
End Type

Public QA_Ack As QA_Ack_Format
Public QA_Com As New QA_Com

Dim QA_Send As QA_Snd_FORMAT
Public Function QA_MainCom(ByRef SqDTmp As SqData_DBFormat, ByRef OpcAck As OpcAckInf, ByRef RefNo As Integer) As Integer
'*************************************************
'機能説明：ＱＡ伝送チェッカー　送受信処理
'種類　　：関数
'引数　　：無
'戻り値　：1:正常　-1:送信異常　0:送信未処理
'*************************************************

'*************************************************
'function illustration：QA checker communication(main program)
'type　　             ：function
'parameter            ：SqDTmp(SqData_DBFormat),OpcAck(OpcAckInf),RefNo(refrigerative type)
'return　             ：1:normality,other:abnormality
'*************************************************
Dim i As Integer
Dim STmp As QA_Snd_FORMAT
Dim RTmp As QA_Rcv_FORMAT
Dim Xer As Integer
Dim Ret As Boolean

 'エラー処理の設定
 On Error GoTo Ers
 '戻り値の初期化
 Xer = 1
 'クラス モジュール内の Public 変数は、クラスの特定インスタンスへの参照を含むオブジェクト変数を
 '持っている場合にのみ、アクセスが可能です。
 '変数の初期化
 Ret = QA_Com.QA_Snd_VInit(QA_Send)
 '送信ﾃﾞｰﾀの振り分け
 QA_Send.CommandMode = SqDTmp.SND_MD
 '要素分解
 Ret = QA_Com.DividerForQa(QA_Send.D(), SqDTmp.Snd_D, 2)
 If (Ret = False) Then
  '送信ｺﾏﾝﾄﾞ設定異常
  Xer = -4
  '終了処理へ
  GoTo EXXD
 End If
 'OP部の設定
 QA_Send.OPCode = QA_Send.D(0)
 'Qa_Send.D()からOP部を削除→ﾌｨｰﾙﾄﾞﾃﾞｰﾀのみに変更
 For i = 0 To 15
  QA_Send.D(i) = QA_Send.D(i + 1)
 Next i
 QA_Send.D(16) = Space(2)
 '各送信ｺﾏﾝﾄﾞ毎の処理
 Select Case QA_Send.CommandMode
  Case "SQ", "MQ"
   QA_Send.Headre = Left$(SqDTmp.SND_HD, 2)
   QA_Send.Flag = Mid$(SqDTmp.SND_HD, 3, 2)
   QA_Send.RoomCode = SqDTmp.SND_DFL
   QA_Send.Length = "24"
  Case "RQ"
   QA_Send.RoomCode = SqDTmp.SND_DFL
   QA_Send.Length = "05"
  Case "EW", "MW"
   QA_Send.Headre = Left$(SqDTmp.SND_HD, 2)
   QA_Send.Flag = Mid$(SqDTmp.SND_HD, 3, 2)
   QA_Send.Length = "24"
   QA_Send.TblMode = SqDTmp.SND_DFL
  Case "ER", "MR"
   QA_Send.Length = "05"
  Case "EC", "MC"
   QA_Send.Length = "04"
   QA_Send.TblMode = SqDTmp.SND_DFL
  Case "IM"
   QA_Send.Length = "09"
  Case "IS"
   QA_Send.RoomCode = SqDTmp.SND_DFL
   QA_Send.Length = "04"
 End Select
 '送受信データ処理
 If (Len(Trim(QA_Send.CommandMode)) = 2) Then
  '送受信処理
  QA_Ack = QA_Com.QA_Com_Main(QA_Send)
  '送受信処理の結果確認
  If (QA_Ack.Com_Result = False) Then
   '送受信処理結果が異常の場合、処理を中止する
   Xer = False
   GoTo EXXD
  Else
   '受信ﾃﾞｰﾀの解析
   Ret = QA_Analysis(QA_Ack.Ana_RcvData, OpcAck)
  End If
 Else
  '送信ｺﾏﾝﾄﾞ設定異常
  Xer = -4
 End If
EXXD:
 QA_MainCom = Xer
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers:
 '送受信ﾌﾟﾛｸﾞﾗﾑ異常
 Xer = -5
 Resume Next

End Function
Private Function QA_Analysis(ByRef Tmp As QA_Rcv_FORMAT, ByRef InfAck As OpcAckInf) As Boolean
'*************************************************
'機能説明：受信ﾃﾞｰﾀの解析処理
'種類　　：関数
'引数　　：
'戻り値　：
'*************************************************

'*************************************************
'function illustration：QA checker receiving data analysis
'type　　             ：function
'parameter            ：Tmp(QA_Rcv_FORMAT),InfAck(OpcAckInf)
'return　             ：true:normality,false:abnormality
'*************************************************
Dim i As Integer
Dim Xer As Boolean
Dim Ret As Boolean
Dim ThTmp(8) As String

 If (Tmp.CommandMode <> "RQ") Then
  'RQｺﾏﾝﾄﾞ以外は処理しない
  GoTo EXXD
 End If
 'エラー処理の設定
 On Error GoTo Ers
 '戻り値の初期化
 Xer = True
 
 OPCCODE = CSng(CByte("&H" + Tmp.OPCode))
 
 For i = 0 To 16
  Ex4_Layout(i) = CSng(CByte("&H" + Tmp.D(i)))
 Next i
 
 '情報解析
 Select Case Tmp.OPCode
  Case "7C"
   '受信OPC 70h
   For i = 0 To 7
    'センサー値等は､2の補数形式
    ThTmp(i) = CSng(CByte("&h0" + Tmp.D(1 + i * 2)))
    If (ThTmp(i) > 128) Then
     ThTmp(i) = ThTmp(i) - &H100
    End If
    ThTmp(i) = ThTmp(i) + CSng(CInt(CByte("&h" + Tmp.D(i * 2)) And &HFE)) / 256
   Next i
   InfAck.Ta = ThTmp(0)
   InfAck.Tb(1) = ThTmp(1)
   InfAck.Tdi = ThTmp(2)
   InfAck.Tds(1) = ThTmp(3)
   InfAck.Ts = ThTmp(4)
   InfAck.Tsh = ThTmp(5)
   InfAck.Lp = ThTmp(6)
   InfAck.Hp(1) = ThTmp(7)
    
    If InfAck.Ta < 0 Or InfAck.Ta > 40 Then Data_TBL(31) = 0 Else Data_TBL(31) = 1
    If InfAck.Tb(1) < 0 Or InfAck.Tb(1) > 40 Then Data_TBL(32) = 0 Else Data_TBL(32) = 1
    If InfAck.Tdi < 0 Or InfAck.Tdi > 40 Then Data_TBL(33) = 0 Else Data_TBL(33) = 1
    If InfAck.Tds(1) < 0 Or InfAck.Tds(1) > 40 Then Data_TBL(34) = 0 Else Data_TBL(34) = 1
    If InfAck.Ts < 0 Or InfAck.Ts > 40 Then Data_TBL(38) = 0 Else Data_TBL(38) = 1
    If InfAck.Tsh < 0 Or InfAck.Tsh > 40 Then Data_TBL(39) = 0 Else Data_TBL(39) = 1

  Case "7D"
   '受信OPC 7Dh
   InfAck.ErrCode = CInt(CByte("&h" + Tmp.D(1)))
   InfAck.InvCT = CSng(CLng("&h0" + Tmp.D(5) + Tmp.D(4))) * 0.1
   
   '2007.09.18
   InfAck.InvCT2 = CSng(CLng("&h0" + Tmp.D(7) + Tmp.D(6))) * 0.1
   '2007.09.18
   
   InfAck.CT(1) = CSng(CLng("&h0" + Tmp.D(9) + Tmp.D(8))) * 0.1
   InfAck.DipSW = Tmp.D(11)
   
   
   '2007.09.18
   Dim thm As Single

   thm = CSng("&H" + Tmp.D(13))
   
   If (thm > 127) Then
    thm = thm - &H100
   End If
   
   InfAck.Tl(1) = thm + (CSng("&H" + Tmp.D(12)) And &HFE) / 256
   '2007.09.18
   
  Case "7A"
   '受信OPC 7Ah
   InfAck.MiconVer = Tmp.D(8) + Tmp.D(7)
   InfAck.SwBoxID = Tmp.D(3)
  Case "7B"
   '受信OPC 7Bh
   InfAck.InvHz = CSng(CByte("&h" + Tmp.D(1)))
   InfAck.FanRpm(1) = CSng(CLng("&h" + Tmp.D(3) + Tmp.D(2)))
   InfAck.FanRpm(2) = CSng(CLng("&h" + Tmp.D(5) + Tmp.D(4)))
   InfAck.EV(1) = CSng(CLng("&h" + Tmp.D(10) + Tmp.D(9)))
   InfAck.EV(2) = CSng(CLng("&h" + Tmp.D(12) + Tmp.D(11)))
   InfAck.FanDrvChk = CInt(CByte("&h" + Tmp.D(14)))
   If ((CInt(CByte("&h" + Tmp.D(0))) And &H1) > 0) Then
    InfAck.M52C(1) = True
   Else
    InfAck.M52C(1) = False
   End If
   If ((CInt(CByte("&h" + Tmp.D(0))) And &H2) > 0) Then
    InfAck.M52C(2) = True
   Else
    InfAck.M52C(2) = False
   End If
   If ((CInt(CByte("&h" + Tmp.D(0))) And &H10) > 0) Then
    InfAck.CH(1) = True
   Else
    InfAck.CH(1) = False
   End If
   If ((CInt(CByte("&h" + Tmp.D(0))) And &H20) > 0) Then
    InfAck.CH(2) = True
   Else
    InfAck.CH(2) = False
   End If
   For i = 0 To 7
    If ((CInt(CByte("&h" + Tmp.D(7))) And CByte(2 ^ i)) > 0) Then
     InfAck.SV(i) = True
    Else
     InfAck.SV(i) = False
    End If
   Next i
   If ((CInt(CByte("&h" + Tmp.D(8))) And &H1) > 0) Then
    InfAck.M20S = True
   Else
    InfAck.M20S = False
   End If
   
  '2007.09.18
  Case "70"
   InfAck.MiconVer = Tmp.D(5) + Tmp.D(6)
   'MICON.Id$ = Mid$(Rcv.D3$, 17, 4)
   'SWBOX.Id$ = Mid$(Rcv.D3$, 13, 2)
  Case "71"
   InfAck.InvHz = CSng(CByte("&h" + Tmp.D(1)))
   InfAck.FanRpm(1) = CSng(CLng("&h" + Tmp.D(2))) + (CSng(CLng("&H" + Tmp.D(3))) And &H1F) * 256
   InfAck.InvCT = CSng(CLng("&h" + Tmp.D(8))) * 0.25
   InfAck.ErrCode = CInt(CByte("&h" + Tmp.D(10)))
   'InfAck.ErrCode = CInt(CByte("&h" + Tmp.D(10)))+(CInt(CByte("&h" + Tmp.D(10))) and &h1)*256
   'INV.CODE = Val("&H" + Mid$(Rcv.D3$, 9, 2))
   'FAN1.RPM = Val("&H" + Mid$(Rcv.D3$, 11, 2)) + (Val("&H" + Mid$(Rcv.D3$, 13, 2)) And &H1F) * 256
   'CT.CUR = Val("&H" + Mid$(Rcv.D3$, 23, 2)) * 0.25
   'Err.EX4 = Val("&H" + Mid$(Rcv.D3$, 27, 2))
  Case "73"
   'EX4.VT = Val("&h" + Mid$(Rcv.D3$, 11, 2))
   For i = 0 To 10
    ThTmp(i) = Val("&H" + Tmp.D(5 + i))
    If (ThTmp(i) > 127) Then ThTmp(i) = ThTmp(i) - &H100
     'EX4.thm(i) = ThTmp(i)
    Next i
    
    InfAck.Ta = ThTmp(2)
    InfAck.Tb(1) = ThTmp(1)
    InfAck.Tdi = ThTmp(0)
    InfAck.Tg(1) = ThTmp(3)
    InfAck.Tl(1) = ThTmp(7)
    InfAck.Tl(2) = ThTmp(8)
    InfAck.Tl(3) = ThTmp(9)
    InfAck.Tl(4) = ThTmp(10)

    TH_Buf(1) = InfAck.Ta
    TH_Buf(2) = InfAck.Tb(1)
    TH_Buf(5) = InfAck.Tg(1)
    TH_Buf(4) = InfAck.Tdi
    TH_Buf(3) = InfAck.Tl(1)

    CmdTHOK_F = 1
    
    'For i = 0 To 10
    ' thm = Val("&H" + Mid$(Rcv.D3$, 17 + i * 2, 2))
    ' If (thm > 127) Then thm = thm - &H100
    '  EX4.thm(i) = thm
    'Next i
    'TH1 = EX4.thm(2): TH2 = EX4.thm(1): TH31 = EX4.thm(0): TH5 = EX4.thm(3)
    'TH41 = EX4.thm(7): TH42 = EX4.thm(8): TH43 = EX4.thm(9): TH44 = EX4.thm(10)
    'EX4.thm(1) = TH1: EX4.thm(2) = TH2: EX4.thm(3) = TH41: EX4.thm(4) = TH31
    'EX4.thm(5) = TH5: Th.Flg = 1
   
    '2007.09.18
   
  Case "76"
   
 End Select
 'エラー処理の解除
 On Error GoTo 0
 '戻り値の設定
 QA_Analysis = Xer
EXXD:
 '終了
 Exit Function

'エラー処理ルーチン
Ers:
 Xer = False
 Resume Next

End Function
Public Function QA_RcvDataCmp(ByRef SqDTmp As SqData_DBFormat) As Integer
'*************************************************
'機能説明：QA伝送ﾁｪｯｶｰ　受信ﾃﾞｰﾀの照合処理
'種類　　：関数
'引数　　：無
'戻り値　：
'*************************************************

'*************************************************
'function illustration：QA checker receiving data compare
'type　　             ：function
'parameter            ：SqDTmp(SqData_DBFormat)
'return　             ：1:normality,other:abnormality
'*************************************************
Dim i As Integer
Dim j As Integer
Dim TmpC As String
Dim TmpR As QA_Rcv_FORMAT
Dim Tmp0(0 To 42) As String
Dim Ret As Boolean
Dim Xer As Boolean
Dim CmpLen As Integer

 '照合ﾃﾞｰﾀの有無確認
 If (Trim(SqDTmp.CmpRcv_MD) = "") Then
  '終了処理へ
  GoTo EXXD
 End If
 'エラー処理の設定
 On Error GoTo Ers_QA_RcvDataCmp
 '受信ｺﾏﾝﾄﾞ
 TmpC = QA_Ack.Ana_RcvData.CommandMode
 '照合ﾃﾞｰﾀ長
 'CmpLen = CInt(Val(SqDTmp.CmpRcv_Len))
 CmpLen = CInt(Val("&H" + SqDTmp.CmpRcv_Len))
 'ｺﾏﾝﾄﾞ部の照合
 If (TmpC <> SqDTmp.CmpRcv_MD) Or (QA_Ack.ErrCode <> 0) Then
  '照合NG
  Xer = False
  '終了処理へ
  GoTo EXXD
 End If
 '受信ﾃﾞｰﾀ(解析):TmpR(0)～TmpR(41)→D(0)～D(41)
 TmpR = QA_Ack.Ana_RcvData
 '照合ﾃﾞｰﾀの分割:Tmp0(0)→OP部,Tmp0(1)～Tmp0(42)→D(0)～D(41)
 Ret = QA_Com.DividerForQa(Tmp0(), SqDTmp.CmpRcv_D, 2)
 '照合結果ﾌﾗｸﾞの初期化(照合OK)
 Xer = True And Ret
 '照合ﾃﾞｰﾀ長：-1は、開始Noを1～(CmpLen) → 0～に変更したために発生した調整値
 'For i = 0 To CmpLen - 1
 For i = 0 To CmpLen
  'If (Tmp0(i) <> "  ") Or (Trim(SqDTmp.CmpRcv_HD) <> "") Then
   For j = 1 To 2
    Select Case i
     Case 0
      'OP部の照合
      If (Mid$(Tmp0(i), j, 1) <> Mid$(TmpR.OPCode, j, 1)) And ((Mid$(Tmp0(i), j, 1) <> "-") And (Trim(Tmp0(i)) <> "")) Then
       '照合ｴﾗｰに設定
       Xer = False
      End If
     Case 1
      'ﾍｯﾀﾞｰ部の照合
      'If (Mid$(SqDTmp.CmpRcv_HD, j, 1) <> Mid$(TmpR.Headre, j, 1)) And ((Mid$(SqDTmp.CmpRcv_HD, j, 1) <> "-") And (Trim(Left$(SqDTmp.CmpRcv_HD, 2)) <> "")) Then
      If (Mid$(SqDTmp.CmpRcv_HD, j, 1) <> Mid$(TmpR.Headre, j, 1)) And ((Mid$(SqDTmp.CmpRcv_HD, j, 1) <> "-") And (Trim(Mid(SqDTmp.CmpRcv_HD, j, 1)) <> "")) Then
       '照合ｴﾗｰに設定
       Xer = False
      End If
     Case 2
      'ﾌﾗｸﾞ部の照合
      If (Mid$(SqDTmp.CmpRcv_HD, j + 2, 1) <> Mid$(TmpR.Flag, j, 1)) And ((Mid$(SqDTmp.CmpRcv_HD, j + 2, 1) <> "-") And (Trim(Mid$(SqDTmp.CmpRcv_HD, 3, 2)) <> "")) Then
       '照合ｴﾗｰに設定
       Xer = False
      End If
     Case Else
      'ﾃﾞｰﾀﾌｨｰﾙﾄﾞの照合：-3は、ﾃﾞｰﾀﾌｨｰﾙﾄﾞ[D0]の開始位置の調整値( Tmp0(3)→[D0],Ana_RcvData.D(0)→[D0] )
      'If (Mid$(Tmp0(i - 2), j, 1) <> Mid$(TmpR.D(i - 3), j, 1)) And ((Mid$(Tmp0(i - 2), j, 1) <> "-") And (Trim(Tmp0(i - 2)) <> "")) Then
      If (Mid$(Tmp0(i - 2), j, 1) <> Mid$(TmpR.D(i - 3), j, 1)) And ((Mid$(Tmp0(i - 2), j, 1) <> "-") And (Trim(Mid(Tmp0(i - 2), j, 1)) <> "")) Then
       '照合ｴﾗｰに設定
       Xer = False
      End If
    End Select
   Next j
  'End If
  If (Xer = False) Then
   Exit For
  End If
 Next i
EXXD:
 'エラー処理の解除
 On Error GoTo 0
 '戻り値の設定
 If (Xer = True) Then
  QA_RcvDataCmp = 1
 Else
  QA_RcvDataCmp = 0
 End If
 '終了
 Exit Function

'エラー処理ルーチン
Ers_QA_RcvDataCmp:
 Xer = False
 GoTo EXXD

End Function
Private Function CnvFromPrsToThm(ByRef Prs As Single, ByRef KindOfRef As Integer) As Single
'*************************************************
'機能説明：圧力→飽和温度換算処理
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

Dim thm As Single
Dim a As Single
Dim b As Single

 '圧力→飽和温度換算式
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
 '飽和温度への変換式
 CnvFromPrsToThm = Prs * a + b

End Function

