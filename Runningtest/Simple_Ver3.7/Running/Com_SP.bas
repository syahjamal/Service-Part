Attribute VB_Name = "Com_SP"
'SP Converter comunication program
Option Explicit                      'このステートメントを記述した場合、変数は、
                                     'Dim、Private、Public、ReDim、Static などの
                                     '各ステートメントで明示的に宣言する必要があります。
                                     '宣言されていない変数名を使うと、コンパイル時にエラーが発生します。

'オブジェクト(Class)モジュール内では Public のユーザー定義型は定義できません。
'Ｓ／Ｐコンバータの送信フォーマット
'SP converter sending format
Public Type SP_Snd_FORMAT
  A1A2 As String * 2        '送信モード
  RoomCode As String * 2    'マルチ各室選択コード
  PortCode As String * 1    'マルチ各室ポート指定コード
  UnitCode As String * 1    'ユニットコード
  TransCode As String * 2   '変換コード
  ErrCode As String * 2     'エラーコード(S/Pコンバータより)
  TimRcv1 As String * 1
  TimRcv2 As String * 1
  TimSnd  As String * 1
  OPCode As String * 2
  OPRand As String * 2
  FlagAorF As String * 1
  FlagBorG As String * 1
  FlagCorH As String * 1
  FlagDorI As String * 1
  FlagEorJ As String * 1
  Bcc As String * 1
End Type
'Ｓ／Ｐコンバータの受信フォーマット
'SP converter receiving format
Public Type SP_RCV_FORMAT
  B1B2 As String * 2        '送信モード
  RoomCode As String * 2    'マルチ各室選択コード
  PortCode As String * 1    'マルチ各室ポート指定コード
  OPCode As String * 2      'オペレーション
  OPRand As String * 2      'オペランド
  SpErrCode As String * 2   'エラーコード(S/Pコンバータより)
  ErrCode As String * 2     'エラーコード(製品より)
  ComMode As String * 1     '伝送状態コード
  TransCode As String * 1   '変換コード
  FlagAorF As String * 1
  FlagBorG As String * 1
  FlagCorH As String * 1
  FlagDorI As String * 1
  FlagEorJ As String * 1
End Type
'ＳＰコンバータACKフォーマット
'SP converter ack format
Public Type SP_Ack_Format
  Com_Result As Boolean
  Ana_SndData As SP_Snd_FORMAT
  Ana_RcvData As SP_RCV_FORMAT
  Data_Snd As String
  Data_Rcv As String
  ErrCode As Integer
End Type

Public SP_RTm151 As Integer
Public SP_RTm152 As Integer
Public SP_STm15 As Integer
Public SP_RTm251 As Integer
Public SP_RTm252 As Integer
Public SP_STm25 As Integer
Public SP_RTm161 As Integer
Public SP_RTm162 As Integer
Public SP_STm16 As Integer
Public SP_RTm261 As Integer
Public SP_RTm262 As Integer
Public SP_STm26 As Integer
Public SP_Ack As SP_Ack_Format
Public SP_ErrCode As Integer
Public SP_ComMode As Integer                  ' 伝送モード
Public SP_Com As New SP_Com

Dim SP_Send As SP_Snd_FORMAT
Dim SP_RcvFlag(5) As String
Dim SP_RcvOprand(256) As Byte

'071201
Dim MiconVerReq As Boolean
Dim ReadDipSwReq As Boolean
Dim ReadEEP1Req As Boolean
Dim ReadEEP2Req As Boolean
Dim ReadEEP3Req As Boolean
Dim ReadEEP4Req As Boolean
Dim ReadEEP5Req As Boolean
Dim ReadCtReq As Boolean
Dim ReadDswReq As Boolean
Dim ReadJpReq As Boolean

Public ReadEpData(1) As String
Public ReadMiconData As String

'071217
Dim ReadTaReq As Boolean
Dim ReadTbReq As Boolean
Dim ReadTdiReq As Boolean

'071219
Dim ReadTh5Req As Boolean

Function SP_MainCom(ByRef SqDTmp As SqData_DBFormat, OpcAck As OpcAckInf) As Integer
'*************************************************
'機能説明：S/P通信処理(メイン)
'種類　　：関数
'引数　　：無
'戻り値　：1:正常　-1:送信異常　0:送信未処理
'*************************************************

'*************************************************
'function illustration：SP converter communication(main program)
'type　　             ：function
'parameter            ：SqDTmp(SqData_DBFormat),OpcAck(OpcAckInf)
'return　             ：1:normality,other:abnormality
'*************************************************
Dim i As Integer
Dim RTmp As SP_RCV_FORMAT
Dim DD(1 To 42) As String
Dim Xer As Boolean

 'エラー処理の設定
 On Error GoTo Ers
 '戻り値の初期化
 SP_MainCom = 1
 '変数の初期化
 Xer = SP_Com.SP_Snd_VInit(SP_Send)
 '要素分解
 Xer = SP_Com.DividerForSp(DD(), SqDTmp.Snd_D, 1)
 '送信ﾃﾞｰﾀの振り分け
 SP_Send.A1A2 = SqDTmp.SND_MD
 '各送信ｺﾏﾝﾄﾞ毎の処理
 Select Case SP_Send.A1A2
  Case "RR"
   'リセットモード
   SP_Send.RoomCode = DD(1) + DD(2)
   SP_Send.OPCode = DD(3) + DD(4)
   SP_Send.OPRand = DD(5) + DD(6)
  Case "SF"
   'スタンバイモードフラグ
   SP_Send.RoomCode = DD(1) + DD(2)
   SP_Send.FlagAorF = DD(3)
   SP_Send.FlagBorG = DD(4)
   SP_Send.FlagCorH = DD(5)
   SP_Send.FlagDorI = DD(6)
   SP_Send.FlagEorJ = DD(7)
  Case "SO"
   'スタンバイモードオペレーション、オペランド
   SP_Send.RoomCode = DD(1) + DD(2)
   SP_Send.OPCode = DD(3) + DD(4)
   SP_Send.OPRand = DD(5) + DD(6)
  Case "CF"
   'チェックモードフラグ
   SP_Send.RoomCode = DD(1) + DD(2)
   SP_Send.FlagAorF = DD(3)
   SP_Send.FlagBorG = DD(4)
   SP_Send.FlagCorH = DD(5)
   SP_Send.FlagDorI = DD(6)
   SP_Send.FlagEorJ = DD(7)
  Case "CO"
   'チェックモードオペレーション、オペランド
   SP_Send.RoomCode = DD(1) + DD(2)
   SP_Send.OPCode = DD(3) + DD(4)
   SP_Send.OPRand = DD(5) + DD(6)
  Case "CE"
   'チェックモード割込みオペレーション、オペランド
   SP_Send.RoomCode = DD(1) + DD(2)
   SP_Send.FlagAorF = DD(3)
   SP_Send.FlagBorG = DD(4)
   SP_Send.FlagCorH = DD(5)
   SP_Send.FlagDorI = DD(6)
   SP_Send.FlagEorJ = DD(7)
   SP_Send.OPCode = DD(8) + DD(9)
   SP_Send.OPRand = DD(10) + DD(11)
  
   '071201
   If SP_Send.OPCode = "90" Then
    'ﾏｲｺﾝID読込処理
    If (SP_Send.OPRand = "80") Then
     MiconVerReq = True
    Else
     MiconVerReq = False
    End If
    'CT値の読込処理
    If (SP_Send.OPRand = "04") Then
     ReadCtReq = True
    Else
     ReadCtReq = False
    End If
    'ﾃﾞｨｯﾌﾟｽｲｯﾁ状態1の読込処理
    If (SP_Send.OPRand = "10") Then
     ReadDswReq = True
    Else
     ReadDswReq = False
    End If
   
   '071217 from
    If (SP_Send.OPRand = "01") Then
     ReadTaReq = True
    Else
     ReadTaReq = False
    End If
    If (SP_Send.OPRand = "02") Then
     ReadTbReq = True
    Else
     ReadTbReq = False
    End If
    If (SP_Send.OPRand = "03") Then
     ReadTdiReq = True
    Else
     ReadTdiReq = False
    End If
   '071217 to
   
   '071219 from
    If (SP_Send.OPRand = "05") Then
     ReadTh5Req = True
    Else
     ReadTh5Req = False
    End If
    '071219 to
   End If
  
   
   '071201
   If SP_Send.OPCode = "32" Then
    'EEP1読込処理
    If (SP_Send.OPRand = "00") Then
     ReadEEP1Req = True
    Else
     ReadEEP1Req = False
    End If
    'EEP2ﾃﾞｰﾀ読込処理
    If (SP_Send.OPRand = "01") Then
     ReadEEP2Req = True
    Else
     ReadEEP2Req = False
    End If
   End If
  
  '071201
  Case "CT"
   SP_Send.PortCode = DD(1)
  Case "CR"
   SP_Send.PortCode = DD(1)
   SP_Send.OPCode = DD(2) + DD(3)
  
  Case "IC"
   'チェッカーの初期化
   SP_Send.RoomCode = DD(1) + DD(2)
  Case "IU"
   'ユニットコード
   SP_Send.UnitCode = DD(1)
  Case "IT"
   SP_Send.RoomCode = DD(1) + DD(2)
   SP_Send.TimRcv1 = DD(3)
   SP_Send.TimRcv2 = DD(4)
   SP_Send.TimSnd = DD(5)
  Case "IS"
   'SP_Send.RoomCode = DD(1)
   SP_Send.RoomCode = DD(1) + DD(2)
  Case "IM"
   SP_Send.PortCode = DD(1)
 End Select
 '送受信データの割り込み処理
 If (Len(Trim(SP_Send.A1A2)) = 2) Then
  '送受信処理
  SP_Ack = SP_Com.SP_Com_Main(SP_Send)
  '送受信処理の結果確認
  'If (SP_Ack.Com_Result <> 1) Then
  If (SP_Ack.Com_Result <> True) Then
   '送受信処理結果が異常の場合、処理を中止する
   SP_MainCom = -2
   Exit Function
  End If
  '受信データの解析
  RTmp = SP_Ack.Ana_RcvData
  
  '071222
  'OpcAck = SP_Analysis(RTmp, SqDTmp)
  Xer = SP_Analysis(RTmp, SqDTmp, OpcAck)
 Else
  SP_MainCom = -1
 End If
EXXD:
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers:
 SP_MainCom = -2
 GoTo EXXD

End Function

'071222
'Function SP_Analysis(ByRef RTmp As SP_RCV_FORMAT, ByRef SqDTmp As SqData_DBFormat) As OpcAckInf
Function SP_Analysis(ByRef RTmp As SP_RCV_FORMAT, ByRef SqDTmp As SqData_DBFormat, ByRef OpcAck As OpcAckInf) As Boolean
'*************************************************
'機能説明：SPｺﾝﾊﾞｰﾀ通信(受信)用変数の初期化
'種類　　：関数
'引数　　：VData　受信用変数
'戻り値　：初期設定値
'*************************************************

'*************************************************
'function illustration：SP converter receiving data analysis
'type　　             ：function
'parameter            ：RTmp(SP_RCV_FORMAT),SqDTmp(SqData_DBFormat),OpcAck(OpcAckInf)
'return　             ：true:normality,false:abnormality
'*************************************************

'071221
'Dim AckTmp As OpcAckInf
'071201
Dim CTmp As Integer

'071219
Dim thm As Single

 '製品情報の取得
 If (RTmp.B1B2 = "CR") Then
  '運転周波数の取得
  Select Case RTmp.OPCode
   Case "43"
    'AckTmp.InvHz = CSng(Val("&H" + RTmp.OPRand))
    OpcAck.InvHz = CSng(Val("&H" + RTmp.OPRand))
   Case "22"
    '異常コードの取得
    'AckTmp.ErrCode = CSng(Val("&H" + RTmp.OPRand))
    OpcAck.ErrCode = CSng(Val("&H" + RTmp.OPRand))

    '071218
'   Case "C0"
'    'サーミスタ"CO"の取得
'    AckTmp.Tb(1) = CSng(Val("&H" + RTmp.OPRand))
'    AckTmp.Tb(1) = AckTmp.Tb(1) And &H7F
'    If ((CInt(AckTmp.Tb(1)) And &H80) > 0) Then
'     AckTmp.Tb(1) = -1 * AckTmp.Tb(1)
'    End If
'   Case "C1"
'    'サーミスタ"C1"の取得
'    AckTmp.Tdi = CSng(CInt(Val("&H" + RTmp.OPRand)) And &H7F)
'    If ((CInt(AckTmp.Tdi) And &H80) > 0) Then
'     AckTmp.Tdi = -1 * AckTmp.Tdi
'    End If

   '071201
   Case "90"
    'ﾏｲｺﾝIDの設定
    If (MiconVerReq = True) Then
     OpcAck.MiconVer = "--" + RTmp.OPRand
     ReadMiconData = RTmp.OPRand
    End If
    'CT値の設定
    If (ReadCtReq = True) Then
     CTmp = CInt(Val("&H" + RTmp.OPRand))
     OpcAck.CT(1) = 8.03 * 1280 * CTmp / 256 / 256 + 1.04
     '071219
     If Right$(RTmp.OPRand, 2) <> "00" Then
      thm = Val("&H" + RTmp.OPRand)
      DTB_TMP(78) = CNV_THM_SP1(thm)
     End If
    End If
    'ﾃﾞｨｯﾌﾟｽｲｯﾁ状態の設定
    If (ReadDswReq = True) Then
     OpcAck.DipSW = RTmp.OPRand + Mid$(OpcAck.DipSW, 3, 2)
    End If
    'ｼﾞｬﾝﾊﾟ-状態の設定
    If (ReadJpReq = True) Then
     OpcAck.DipSW = Left$(OpcAck.DipSW, 2) + RTmp.OPRand
    End If
      
   '071217 from
   Dim str1 As String
   Dim str2 As String
   Dim str3 As String
   Dim i As Integer
   
   Dim SNG1 As Single
   Dim SNG2 As Single
    
    If (ReadTaReq = True) Then
     str1 = TmpAck(RTmp.OPRand)
     For i = Len(str1) To 4
      If i = 4 Then
       Exit For
      End If
      str1 = "0" + str1
     Next i
    
     str2 = Left$(str1, 2)
     str3 = Right$(str1, 2)
     
     SNG1 = CSng(Val("&H" + str2))
     SNG2 = CSng(Val("&H" + str3))
     'sng1 = sng1 And &H7F
    
     If (CInt("&H" + str2) And &H80) > 0 Then
      'sng1 = sng1 * -1
      SNG1 = SNG1 - &HFF
      SNG2 = SNG2 - &HFF
     End If
     
     SNG2 = SNG2 / 256
     
     OpcAck.Ta = SNG1 + SNG2
    
     'AckTmp.Ta = CSng(Val("&H" + RTmp.OPRand))
     'AckTmp.Ta = AckTmp.Ta And &H7F
     'If ((CInt(AckTmp.Ta) And &H80) > 0) Then
     ' AckTmp.Ta = -1 * AckTmp.Ta
     'End If
     '071219
     If Right$(RTmp.OPRand, 2) <> "00" Then
      thm = Val("&H" + RTmp.OPRand)
      DTB_TMP(75) = CNV_THM_SP1(thm)
     End If
    End If
    If (ReadTbReq = True) Then
     str1 = TmpAck(RTmp.OPRand)
     For i = Len(str1) To 4
      If i = 4 Then
       Exit For
      End If
      str1 = "0" + str1
     Next i
    
     str2 = Left$(str1, 2)
     str3 = Right$(str1, 2)
     
     SNG1 = CSng(Val("&H" + str2))
     SNG2 = CSng(Val("&H" + str3))
     'sng1 = sng1 And &H7F
    
     If (CInt("&H" + str2) And &H80) > 0 Then
      'sng1 = sng1 * -1
      SNG1 = SNG1 - &HFF
      SNG2 = SNG2 - &HFF
     End If
     
     SNG2 = SNG2 / 256
     
     OpcAck.Tb(1) = SNG1 + SNG2
    
     'AckTmp.Tb(1) = CSng(Val("&H" + RTmp.OPRand))
     'AckTmp.Tb(1) = AckTmp.Tb(1) And &H7F
     'If ((CInt(AckTmp.Tb(1)) And &H80) > 0) Then
     ' AckTmp.Tb(1) = -1 * AckTmp.Tb(1)
     'End If
     '071219
     If Right$(RTmp.OPRand, 2) <> "00" Then
      thm = Val("&H" + RTmp.OPRand)
      DTB_TMP(76) = CNV_THM_SP1(thm)
     End If
    End If
    If (ReadTdiReq = True) Then
     str1 = TmpAck(RTmp.OPRand)
     For i = Len(str1) To 4
      If i = 4 Then
       Exit For
      End If
      str1 = "0" + str1
     Next i
    
     str2 = Left$(str1, 2)
     str3 = Right$(str1, 2)
     
     SNG1 = CSng(Val("&H" + str2))
     SNG2 = CSng(Val("&H" + str3))
     'sng1 = sng1 And &H7F
    
     If (CInt("&H" + str2) And &H80) > 0 Then
      'sng1 = sng1 * -1
      SNG1 = SNG1 - &HFF
      SNG2 = SNG2 - &HFF
     End If
     
     SNG2 = SNG2 / 256
     
     '20071218
     'AckTmp.Tdi = SNG1 + SNG2
     OpcAck.Tdi = (SNG1 + SNG2) * 2
    
     'AckTmp.Tdi = CSng(CInt(Val("&H" + RTmp.OPRand)) And &H7F)
     'If ((CInt(AckTmp.Tdi) And &H80) > 0) Then
     ' AckTmp.Tdi = -1 * AckTmp.Tdi
     'End If
     '071219
     If Right$(RTmp.OPRand, 2) <> "00" Then
      thm = Val("&H" + RTmp.OPRand)
      DTB_TMP(77) = CNV_THM_SP(thm)
     End If
    End If
    '071217 to
    
    '071219
    If (ReadTh5Req = True) Then
     '071219
     If Right$(RTmp.OPRand, 2) <> "00" Then
      thm = Val("&H" + RTmp.OPRand)
      DTB_TMP(79) = CNV_THM_SP(thm)
     End If
    End If
   
   Case "31"
    'EEPROMﾃﾞｰﾀの設定
    If (ReadEEP1Req = True) Then
     OpcAck.CmpEEP1 = RTmp.OPRand
     ReadEpData(0) = RTmp.OPRand
    ElseIf (ReadEEP2Req = True) Then
     OpcAck.CmpEEP2 = RTmp.OPRand
     ReadEpData(1) = RTmp.OPRand
    End If
  End Select
 End If
 'ＳＰコンバータのモード確認（ＩＭコマンドによる）
 'If (RTmp.ComMode = "IM") Then
 If (RTmp.B1B2 = "IM") Then
  Select Case RTmp.ComMode
   Case "1"
    '表示コメント：リセットモード確認
    SqDTmp.Mode_No = 248
   Case "2"
    '表示コメント：スタンバイモード確認
    SqDTmp.Mode_No = 249
   Case "3"
    'SndRcv_OK = 1
   Case Else
    '特に何もしない
  End Select
 End If
EXXED:
 '戻り値の設定
 '071222
 'SP_Analysis = AckTmp
 SP_Analysis = True

End Function
Public Function SP_RcvDataCmp(ByRef SqDTmp As SqData_DBFormat) As Integer
'*************************************************
'機能説明：EX4ﾁｪｯｶｰ 製品情報の解析処理
'種類　　：関数
'引数　　：無
'戻り値　：
'*************************************************

'*************************************************
'function illustration：SP converter receiving data compare
'type　　             ：function
'parameter            ：SqDTmp(SqData_DBFormat)
'return　             ：1:normality,other:abnormality
'*************************************************
Dim TmpC As String
Dim TmpR As SP_RCV_FORMAT
Dim Tmp0(0 To 41) As String
Dim Ret As Boolean
Dim Xer As Boolean
Dim CmpLen As Integer
Dim i As Integer

 '照合結果ﾌﾗｸﾞの初期化(照合OK)
 'Xer = False
 Xer = True
 '照合ﾃﾞｰﾀの有無確認
 If (Trim(SqDTmp.CmpRcv_MD) = "") Then
  '終了処理へ
  GoTo EXXD
 End If
 'エラー処理の設定
 On Error GoTo Ers
 '照合結果ﾌﾗｸﾞの初期化(照合OK)
 Xer = True
 '受信ｺﾏﾝﾄﾞ
 'TmpC = SP_Ack.Ana_RcvData.ComMode
 TmpC = SP_Ack.Ana_RcvData.B1B2
 '照合ﾃﾞｰﾀ長
 'CmpLen = CInt(Val(SqDTmp.CmpRcv_Len))
 CmpLen = Len(Trim(SqDTmp.CmpRcv_D))
 'ｺﾏﾝﾄﾞ部の照合
 If (TmpC <> SqDTmp.CmpRcv_MD) Then
  '照合NG
  Xer = False
  '終了処理へ
  GoTo EXXD
 End If
 '受信ﾃﾞｰﾀ(解析)
 TmpR = SP_Ack.Ana_RcvData
 '照合ﾃﾞｰﾀの分割
 'Ret = SP_Com.DividerForSp(Tmp0, SqDTmp.CmpRcv_D, 2)
 Ret = SP_Com.DividerForSp(Tmp0, SqDTmp.CmpRcv_D, 1)
 '照合ﾃﾞｰﾀ長
 For i = 0 To CmpLen - 1
  'If (Tmp0(i) <> "  ") Then
  ' If (i = 0) Then
  '  'OP部の照合
  '  If (Tmp0(i) <> SP_Ack.Ana_RcvData.OPCode) Then
  '   '照合ｴﾗｰに設定
  '   Xer = False
  '  End If
  ' Else
  '  'ﾃﾞｰﾀﾌｨｰﾙﾄﾞの照合
  '  If (Tmp0(i) <> SP_Ack.Ana_RcvData.OPRand) Then
  '   '照合ｴﾗｰに設定
  '   Xer = False
  '  End If
  ' End If
  'End If
 
  '071201
  If Tmp0(i) <> " " Then
   If TmpC = "IM" Then
    If (Tmp0(1) <> " ") And (Tmp0(1) <> SP_Ack.Ana_RcvData.PortCode) Then
     Xer = False
    ElseIf (Tmp0(2) <> " ") And (Tmp0(2) <> SP_Ack.Ana_RcvData.ComMode) Then
     Xer = False
    ElseIf (Tmp0(3) <> " ") And (Tmp0(3) <> Left$(SP_Ack.Ana_RcvData.SpErrCode, 1)) Then
     Xer = False
    ElseIf (Tmp0(4) <> " ") And (Tmp0(4) <> Right$(SP_Ack.Ana_RcvData.SpErrCode, 1)) Then
     Xer = False
    End If
   ElseIf TmpC = "CT" Then
    If (Tmp0(1) <> " ") And (Tmp0(1) <> SP_Ack.Ana_RcvData.PortCode) Then
     Xer = False
    ElseIf (Tmp0(2) <> " ") And (Tmp0(2) <> SP_Ack.Ana_RcvData.TransCode) Then
     Xer = False
    ElseIf (Tmp0(3) <> " ") And (Tmp0(3) <> Left$(SP_Ack.Ana_RcvData.SpErrCode, 1)) Then
     Xer = False
    ElseIf (Tmp0(4) <> " ") And (Tmp0(4) <> Right$(SP_Ack.Ana_RcvData.SpErrCode, 1)) Then
     Xer = False
    End If
   ElseIf TmpC = "CR" Then
    If (Tmp0(1) <> " ") And (Tmp0(1) <> SP_Ack.Ana_RcvData.PortCode) Then
     Xer = False
    ElseIf (Tmp0(2) <> " ") And (Tmp0(2) <> SP_Ack.Ana_RcvData.FlagAorF) Then
     Xer = False
    ElseIf (Tmp0(3) <> " ") And (Tmp0(3) <> SP_Ack.Ana_RcvData.FlagBorG) Then
     Xer = False
    ElseIf (Tmp0(4) <> " ") And (Tmp0(4) <> SP_Ack.Ana_RcvData.FlagCorH) Then
     Xer = False
    ElseIf (Tmp0(5) <> " ") And (Tmp0(5) <> SP_Ack.Ana_RcvData.FlagDorI) Then
     Xer = False
    ElseIf (Tmp0(6) <> " ") And (Tmp0(6) <> SP_Ack.Ana_RcvData.FlagEorJ) Then
     Xer = False
    ElseIf (Tmp0(7) <> " ") And (Tmp0(7) <> Left$(SP_Ack.Ana_RcvData.OPCode, 1)) Then
     Xer = False
    ElseIf (Tmp0(8) <> " ") And (Tmp0(8) <> Right$(SP_Ack.Ana_RcvData.OPCode, 1)) Then
     Xer = False
    ElseIf (Tmp0(9) <> " ") And (Tmp0(9) <> Left$(SP_Ack.Ana_RcvData.OPRand, 1)) Then
     Xer = False
    ElseIf (Tmp0(10) <> " ") And (Tmp0(10) <> Right$(SP_Ack.Ana_RcvData.OPRand, 1)) Then
     Xer = False
    ElseIf (Tmp0(11) <> " ") And (Tmp0(11) <> Left$(SP_Ack.Ana_RcvData.SpErrCode, 1)) Then
     Xer = False
    ElseIf (Tmp0(12) <> " ") And (Tmp0(12) <> Right$(SP_Ack.Ana_RcvData.SpErrCode, 1)) Then
     Xer = False
    End If
   End If
  End If
 
 Next i
EXXD:
 'エラー処理の解除
 On Error GoTo 0
 '戻り値の設定
 If (Xer = True) Then
  SP_RcvDataCmp = 1
 Else
  SP_RcvDataCmp = 0
 End If
 '終了
 Exit Function

'エラー処理ルーチン
Ers:
 Xer = False
 GoTo EXXD

End Function

Private Function TmpAck(TmpData As String) As String

'*************************************************
'function illustration：SP converter temperature data make
'type　　             ：function
'parameter            ：TmpData
'return　             ：tempareture data(string)
'*************************************************

Dim str1 As String
Dim TmpSng As Single
Dim i As Long
Dim j As Long

    TmpSng = CSng("&H" + (TmpData))
    str1 = Left$(TmpData, 1)
    
    If (ReadTaReq = True) Or (ReadTbReq = True) Then
        GoTo Ta_Tb_TBL
    ElseIf ReadTdiReq = True Then
        GoTo Tdi_TBL
    End If

Calc:
    TmpAck = Hex(i - j * TmpSng)
    
    If Len(TmpAck) > 4 Then
        TmpAck = Right$(TmpAck, 4)
    End If

    Exit Function

Ta_Tb_TBL:
    Select Case str1
    Case "0"
        i = CLng("&HA75C")
        j = CLng("&H32C")
    Case "1"
        i = CLng("&H8633")
        j = CLng("&H190")
    Case "2"
        i = CLng("&H709E")
        j = CLng("&HE3")
    Case "3"
        i = CLng("&H658C")
        j = CLng("&HA7")
    Case "4"
        i = CLng("&H5D0C")
        j = CLng("&H85")
    Case "5"
        i = CLng("&H56EE")
        j = CLng("&H72")
    Case "6"
        i = CLng("&H5326")
        j = CLng("&H68")
    Case "7"
        i = CLng("&H4FAB")
        j = CLng("&H60")
    Case "8"
        i = CLng("&H4E19")
        j = CLng("&H5D")
    Case "9"
        i = CLng("&H4E11")
        j = CLng("&H5D")
    Case "A"
        i = CLng("&H4FE6")
        j = CLng("&H60")
    Case "B"
        i = CLng("&H5559")
        j = CLng("&H68")
    Case "C"
        i = CLng("&H5F1C")
        j = CLng("&H75")
    Case "D"
        i = CLng("&H7770")
        j = CLng("&H93")
    Case "E"
        i = CLng("&HB499")
        j = CLng("&HD9")
    Case "F"
        i = CLng("&H12066")
        j = CLng("&H14C")
    End Select
    GoTo Calc

Tdi_TBL:
    Select Case str1
    Case "0"
        i = CLng("&H5D20")
        j = CLng("&HEA")
    Case "1"
        i = CLng("&H5D20")
        j = CLng("&HEA")
    Case "2"
        i = CLng("&H50C6")
        j = CLng("&H84")
    Case "3"
        i = CLng("&H4A80")
        j = CLng("&H62")
    Case "4"
        i = CLng("&H4500")
        j = CLng("&H4C")
    Case "5"
        i = CLng("&H4140")
        j = CLng("&H40")
    Case "6"
        i = CLng("&H3FC0")
        j = CLng("&H3C")
    Case "7"
        i = CLng("&H3E00")
        j = CLng("&H38")
    Case "8"
        i = CLng("&H3C00")
        j = CLng("&H34")
    Case "9"
        i = CLng("&H3E40")
        j = CLng("&H38")
    Case "A"
        i = CLng("&H3D00")
        j = CLng("&H36")
    Case "B"
        i = CLng("&H3FC0")
        j = CLng("&H3A")
    Case "C"
        i = CLng("&H4740")
        j = CLng("&H44")
    Case "D"
        i = CLng("&H5440")
        j = CLng("&H54")
    Case "E"
        i = CLng("&H7AC0")
        j = CLng("&H80")
    Case "F"
        i = CLng("&HCE80")
        j = CLng("&HD9")
    End Select
    GoTo Calc

End Function

Private Function CNV_THM_SP(ByRef thm As Single) As Single
'*************************************************
'function illustration：tempareture data make
'type　　             ：function
'parameter            ：thm(SP converter ack data)
'return　             ：tempareture data
'*************************************************

Dim a As Single
Dim b As Single
Dim NUM As Single
    
    If thm <= 0 Then
        CNV_THM_SP = 0
        GoTo CNV_THM_SP_EXIT
    End If
    
    NUM = thm
 
    If NUM < &HF0 Then
        a = 246.8
        b = 1.028125
    Else
        a = 453
        b = 1.8875
    End If
    
    If NUM < &HE0 Then
        a = 171.65
        b = 0.69375
    End If
    
    If NUM < &HD0 Then
        a = 142.5
        b = 0.553125
    End If
    
    If NUM < &HC0 Then
        a = 136.6
        b = 0.51875
    End If
    
    If NUM < &HB0 Then
        a = 120.16
        b = 0.425
    End If
    
    If NUM < &HA0 Then
        a = 122.72
        b = 0.440625
    End If
    
    If NUM < &H90 Then
        a = 122.77
        b = 0.44375
    End If
    
    If NUM < &H80 Then
        a = 124.87
        b = 0.45625
    End If
    
    If NUM < &H70 Then
        a = 128.36
        b = 0.486875
    End If
    
    If NUM < &H60 Then
        a = 133.63
        b = 0.540625
    End If
    
    If NUM < &H50 Then
        a = 140.5
        b = 0.625
    End If
    
    If NUM < &H40 Then
        a = 150.03
        b = 0.775
    End If
    
    If NUM < &H30 Then
        a = 164.35
        b = 1.075
    End If
 
    If NUM < &H20 Then
        a = 189.7
        b = 1.8625
    End If
    
    If NUM < &H10 Then
        a = 222.4
        b = 3.90625
    End If
    
    CNV_THM_SP = (a - b * thm)
 
CNV_THM_SP_EXIT:

End Function

Private Function CNV_THM_SP1(ByRef thm As Single) As Single
'*************************************************
'function illustration：tempareture data make
'type　　             ：function
'parameter            ：thm(SP converter ack data)
'return　             ：tempareture data
'*************************************************

Dim a As Single
Dim b As Single
Dim NUM As Single
    
    If thm <= 0 Then
        CNV_THM_SP1 = 0
        GoTo CNV_THM_SP1_EXIT
    End If
    
    NUM = thm
 
    If NUM < &HF0 Then
        a = 180.6
        b = 0.85
    Else
        a = 288.4
        b = 1.3
    End If
    
    If NUM < &HE0 Then
        a = 119.44
        b = 0.575
    End If
    
    If NUM < &HD0 Then
        a = 95.11
        b = 0.459375
    End If
    
    If NUM < &HC0 Then
        a = 85.35
        b = 0.40625
    End If
    
    If NUM < &HB0 Then
        a = 79.9
        b = 0.378125
    End If
    
    If NUM < &HA0 Then
        a = 78.07
        b = 0.365625
    End If
    
    If NUM < &H90 Then
        a = 78.1
        b = 0.365625
    End If
    
    If NUM < &H80 Then
        a = 79.67
        b = 0.378125
    End If
    
    If NUM < &H70 Then
        a = 83.15
        b = 0.40625
    End If
    
    If NUM < &H60 Then
        a = 86.93
        b = 0.446875
    End If
    
    If NUM < &H50 Then
        a = 93.05
        b = 0.521875
    End If
    
    If NUM < &H40 Then
        a = 1010.55
        b = 0.653125
    End If
    
    If NUM < &H30 Then
        a = 112.62
        b = 0.08875
    End If
 
    If NUM < &H20 Then
        a = 134.2
        b = 1.5625
    End If
    
    If NUM < &H10 Then
        a = 167.36
        b = 3.76
    End If
    
    CNV_THM_SP1 = (a - b * thm)
 
CNV_THM_SP1_EXIT:

End Function


