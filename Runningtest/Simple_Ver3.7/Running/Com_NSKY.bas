Attribute VB_Name = "Com_NSKY"
'now no use
Option Explicit

'オブジェクト(Class)モジュール内では Public のユーザー定義型は定義できません。
'新伝送チェッカー送信フォーマット
Public Type NSKY_Snd_FORMAT
  CommandMode As String * 2   '送信モード
  Header As String * 4        'ヘッダー
  Length As String * 2        'データ長:送信ﾃﾞｰﾀ長の確認：[ｺﾏﾝﾄﾞ]+[ﾃﾞｰﾀ長]+[ﾊﾟﾗﾒｰﾀ]+[OP-H0]+[OP-H1]～[OP-BCC]+[ｺﾏﾝﾄﾞBCC]の合計ﾃﾞｰﾀ数
  OPCode As String * 2        'オペレーション
  D(0 To 42) As String        'ﾌｨｰﾙﾄﾞﾃﾞｰﾀ
  OpcSum As String * 2        'OPC部のSum値
  Sum As String * 2           '送信ﾃﾞｰﾀのSum値
End Type
'新伝送チェッカー受信フォーマット
Public Type NSKY_Rcv_FORMAT
  CommandMode As String * 2   '受信モード
  Header As String * 4        'ヘッダー[H0][H1]
  ErrCode As String * 2       '送受信結果（ﾁｪｯｶｰ⇔ﾊﾟｿｺﾝ）
  Length As String * 2        'データ長
  OPCode As String * 2        'オペレーション
  D(0 To 42) As String        'ﾌｨｰﾙﾄﾞﾃﾞｰﾀ
  SumOpc As String * 2        'OPC部のSum値
  Sum As String * 2           '受信ﾃﾞｰﾀのSum値
End Type
'新伝送ﾁｪｯｶｰACKフォーマット
Public Type NSKY_Ack_Format
  Com_Result As Boolean
  Ana_SndData As NSKY_Snd_FORMAT
  Ana_RcvData As NSKY_Rcv_FORMAT
  Data_Snd As String
  Data_Rcv As String
  ErrCode As Integer
End Type

Public NSky_Ack As NSKY_Ack_Format
Public NSKY_Com As New NSKY_Com
Dim NSky_Send As NSKY_Snd_FORMAT
Dim MiconVerReq As Boolean
Dim ReadDipSwReq As Boolean
Dim ReadEEP1Req As Boolean
Dim ReadEEP2Req As Boolean
Dim ReadEEP3Req As Boolean
Dim ReadEEP4Req As Boolean
Dim ReadEEP5Req As Boolean
Function NSKY_MainCom(SqDTmp As SqData_DBFormat, ByRef OpcInfTmp As OpcAckInf, ByVal RefNo As Integer) As Integer
'*************************************************
'機能説明：新伝送ﾁｪｯｶｰ通信処理(メイン)
'種類　　：関数
'引数　　：無
'戻り値　：1:正常　-1:送信異常　0:送信未処理
'*************************************************
Dim i As Integer
Dim RTmp As NSKY_Rcv_FORMAT
Dim Xer As Integer
Dim Ret As Boolean

 'エラー処理の設定
 On Error GoTo Ers_NSKY_MainCom
 '初期化処理
 If (InsideSenInit = False) Then
  '製品情報の初期化
  InsideSenInit = OpcInfClear(OpcInfTmp)
 End If
 'RS232Cの初期化が完了していない場合は、以降の処理は実行しない。
 If (NSKY_Com.NSKY_InitialFlg = False) Then
  Xer = -1
  GoTo EXXD
 Else
  '戻り値の初期化
  Xer = 1
 End If
 'クラス モジュール内の Public 変数は、クラスの特定インスタンスへの参照を含むオブジェクト変数を
 '持っている場合にのみ、アクセスが可能です。
 '変数の初期化
 Ret = NSKY_Com.NSKY_Snd_VInit(NSky_Send)
 '送信ﾃﾞｰﾀの振り分け
 NSky_Send.CommandMode = SqDTmp.SND_MD
 '要素分解
 Ret = NSKY_Com.DividerForNSky(NSky_Send.D(), SqDTmp.Snd_D, 2)
 If (Ret = False) Then
  '送信ｺﾏﾝﾄﾞ設定異常
  Xer = -4
  '終了処理へ
  GoTo EXXD
 End If
 'OP部の設定
 NSky_Send.OPCode = NSky_Send.D(0)
 'ﾃﾞｰﾀ数(Byte単位:10進数)の設定
 NSky_Send.Length = SqDTmp.SND_D_Len
 'NSky_Send.D()からOP部を削除→ﾌｨｰﾙﾄﾞﾃﾞｰﾀのみに変更
 For i = 0 To 41
  NSky_Send.D(i) = NSky_Send.D(i + 1)
 Next i
 NSky_Send.D(42) = Space(2)
 '各送信ｺﾏﾝﾄﾞ毎の処理
 Select Case NSky_Send.CommandMode
  'Case "10"
  Case "TQ"
   '10:送信処理
   NSky_Send.Header = Trim(SqDTmp.SND_HD) + SqDTmp.SND_DFL
   'ﾏｲｺﾝﾊﾞｰｼｮﾝ読込要求
   If (NSky_Send.D(9) = "80") Then
    '要求あり
    MiconVerReq = True
   Else
    '要求なし
    MiconVerReq = False
   End If
   'ﾃﾞｨｯﾌﾟｽｲｯﾁ読込要求
   If (NSky_Send.D(9) = "10") Then
    '要求あり
    ReadDipSwReq = True
   Else
    '要求なし
    ReadDipSwReq = False
   End If
   'EPPROMの読込要求ﾌﾗｸﾞの初期化
   ReadEEP1Req = False
   ReadEEP2Req = False
   ReadEEP3Req = False
   ReadEEP4Req = False
   ReadEEP5Req = False
   'EPPROMの読込要求
   If (NSky_Send.D(6) = "02") Then
    Select Case NSky_Send.D(7)
     Case "01"
      ReadEEP1Req = True
     Case "02"
      ReadEEP2Req = True
     Case "03"
      ReadEEP3Req = True
    End Select
   End If
  'Case "05", "20", "06", "13", "00", "01", "21"
  Case "RQ", "RM", "IM", "N ", "I ", "C ", "CM"
   '05:OPC指定型受信処理
   '20:受信処理(RAM使用)
   '06:ｵｰﾄｱﾄﾞﾚｽ有無設定
   '13:ﾓｰﾄﾞ変更(擬似室内⇔擬似室外)
   '00:ﾁｪｯｶｰ初期化
   '01:ﾃﾞｰﾀｸﾘｱ
   '21:RAMﾃﾞｰﾀｸﾘｱ
   '特に処理なし
 End Select
 '送受信データの割り込み処理
 'If (Len(Trim(NSky_Send.CommandMode)) = 2) Then
 If (Len(Trim(NSky_Send.CommandMode)) >= 1) Then
  '送受信処理
  NSky_Ack = NSKY_Com.NSKY_Com_Main(NSky_Send)
  '送受信処理の結果確認
  If (NSky_Ack.Com_Result = True) Then
   '受信データの解析
   RTmp = NSky_Ack.Ana_RcvData
   Ret = NSKY_Analysis(RTmp, OpcInfTmp)
   If (Ret = False) Then
    Xer = -6
   End If
  Else
   '送受信処理結果が異常の場合、戻り値は-1～-3となる
   Xer = NSky_Ack.ErrCode
  End If
 Else
  '送信ｺﾏﾝﾄﾞ設定異常
  Xer = -4
 End If
EXXD:
 '戻り値の設定
 NSKY_MainCom = Xer
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers_NSKY_MainCom:
 '送受信ﾌﾟﾛｸﾞﾗﾑ異常
 Xer = -5
 GoTo EXXD

End Function
Private Function NSKY_Analysis(ByRef Tmp As NSKY_Rcv_FORMAT, ByRef AckTmp As OpcAckInf) As Boolean
'*************************************************
'機能説明：新伝送ﾁｪｯｶ-Ack解析処理
'種類　　：関数
'引数　　：無
'戻り値　：True:正常 False:異常
'*************************************************
Dim Flg As Integer
Dim Xer As Boolean

Dim i As Integer

 'エラー処理の設定
 On Error GoTo Ers_NSKY_Analysis
 '戻り値の初期設定
 Xer = True
 '解析処理の分岐
 
 If Trim(Tmp.OPCode) = "" Then
  GoTo EXXD
 End If
 
 OPCCODE = CSng(CByte("&H" + Tmp.OPCode))
 
 For i = 0 To 42
  If Trim(Tmp.D(i)) = "" Then
   Exit For
  End If
  Ex4_Layout(i) = CSng(CByte("&H" + Tmp.D(i)))
 Next i
 
 Select Case Tmp.OPCode
  Case "04"
   'ﾌｧﾝﾄﾞﾗｲﾊﾞｰ確認結果
   AckTmp.FanDrvChk = CInt(Val("&H" + Tmp.D(17))) And &H77
   OutsideSensor(54) = AckTmp.FanDrvChk
   'ﾌｧﾝ1回転数
   AckTmp.FanRpm(1) = CInt(Val("&H" + Tmp.D(11)) * 10)
   OutsideSensor(50) = AckTmp.FanRpm(1)
   'ﾌｧﾝ2回転数
   AckTmp.FanRpm(2) = CInt(Val("&H" + Tmp.D(12)) * 10)
   OutsideSensor(51) = AckTmp.FanRpm(2)
   '圧縮機周波数
   AckTmp.InvHz = CSng(Val("&H" + Tmp.D(13)))
   OutsideSensor(5) = AckTmp.InvHz
   '外気ｻｰﾐｽﾀ
   AckTmp.Ta = Val("&H" + Tmp.D(2))
   If (AckTmp.Ta >= &H80) Then
    AckTmp.Ta = AckTmp.Ta - &H100
   End If
   OutsideSensor(10) = AckTmp.Ta
   '熱交ｻｰﾐｽﾀ
   AckTmp.Tb(1) = CInt(Val("&H" + Tmp.D(4)))
   If (AckTmp.Tb(1) >= &H80) Then
    AckTmp.Tb(1) = AckTmp.Tb(1) - &H100
    Flg = -1
   Else
    Flg = 1
   End If
   AckTmp.Tb(1) = (AckTmp.Tb(1) + (CInt(Val("&H" + Tmp.D(3))) And &HFE) / 2 ^ 8) * Flg
   OutsideSensor(15) = AckTmp.Tb(1)
   '吐出管ｻｰﾐｽﾀ
   AckTmp.Tdi = CSng(Val("&H" + Tmp.D(6)))
   If (AckTmp.Tdi >= &H80) Then
    AckTmp.Tdi = AckTmp.Tdi - &H100
    Flg = -1
   Else
    Flg = 1
   End If
   AckTmp.Tdi = (AckTmp.Tdi + (CInt(Val("&H" + Tmp.D(5))) And &HFE) / 2 ^ 8) * Flg
   '吐出ｻｰﾐｽﾀが1℃以下の場合は割り付け変更(小数点以下なし)
   'If (AckTmp.Tdi <= 1) Then
   ' AckTmp.Tdi = Val("&H" + Tmp.D(5))
   'End If
   OutsideSensor(23) = AckTmp.Tdi
   
   '国内一般の場合のＴＤは下記の計算を使用する
   OutsideSensor(20) = CSng(Val("&H" + Tmp.D(5)))
   OutsideSensor(21) = CSng(Val("&H" + Tmp.D(6)))
   
   '吸入ｻｰﾐｽﾀ
   AckTmp.Ts = CSng(Val("&H" + Tmp.D(8)))
   If (AckTmp.Ts >= &H80) Then
    AckTmp.Ts = AckTmp.Ts - &H100
    Flg = -1
   Else
    Flg = 1
   End If
   AckTmp.Ts = (AckTmp.Ts + (CInt(Val("&H" + Tmp.D(6))) And &HFE) / 2 ^ 8) * Flg
   OutsideSensor(36) = AckTmp.Ts
   
   '国内一般の場合のＨＰは下記の計算を使用する
   OutsideSensor(1) = CSng(Val("&H" + Tmp.D(8)) * 0.5)
   '低圧ｾﾝｻ
   AckTmp.Lp = CSng(Val("&H" + Tmp.D(9)) * 0.5)
   OutsideSensor(0) = AckTmp.Lp
   '電流ｾﾝｻ(1次側)
   AckTmp.CT(1) = Val("&H" + Tmp.D(14)) * 0.2
   OutsideSensor(7) = AckTmp.CT(1)
   '電流ｾﾝｻ(2次側)
   AckTmp.CT(2) = Val("&H" + Tmp.D(14)) * 0.2
   OutsideSensor(8) = AckTmp.CT(2)
   
   '2007.09.18
   TH_Buf(1) = AckTmp.Ta
   TH_Buf(2) = AckTmp.Tb(1)
   TH_Buf(3) = AckTmp.Ts
   TH_Buf(4) = AckTmp.Tdi
   TH_Buf(5) = AckTmp.Tl(1)
   '2007.09.18
   
   CmdTHOK_F = 1
   
   
   

  Case "08"
   'ｴﾗｰｺｰﾄﾞ
   AckTmp.ErrCode = Val("&H" + Tmp.D(2))
   'ﾏｲｺﾝVer
   If (MiconVerReq = True) Then
    AckTmp.MiconVer = Tmp.D(4) + Tmp.D(3)
   End If
   'ﾃﾞｨｯﾌﾟｽｲｯﾁ
   If (ReadDipSwReq = True) Then
    AckTmp.DipSW = Tmp.D(4) + Tmp.D(3)
   End If
   'EEP1-2
   If (ReadEEP1Req = True) Then
    AckTmp.CmpEEP1 = Tmp.D(3)
    AckTmp.CmpEEP2 = Tmp.D(4)
   End If
   'EEP2-3
   If (ReadEEP2Req = True) Then
    AckTmp.CmpEEP2 = Tmp.D(3)
    AckTmp.CmpEEP3 = Tmp.D(4)
   End If
 End Select
EXXD:
 'エラー処理の解除
 On Error GoTo 0
 '戻り値の設定
 NSKY_Analysis = Xer
 '終了
 Exit Function

'エラー処理ルーチン
Ers_NSKY_Analysis:
 Xer = False
 GoTo EXXD

End Function
Public Function NSKY_RcvDataCmp(ByRef SqDTmp As SqData_DBFormat) As Integer
'*************************************************
'機能説明：新伝送ﾁｪｯｶｰ　受信ﾃﾞｰﾀの照合処理
'種類　　：関数
'引数　　：無
'戻り値　：
'*************************************************
Dim i As Integer, j As Integer
Dim TmpC As String
Dim TmpR As NSKY_Rcv_FORMAT
Dim Tmp0(0 To 42) As String
Dim Ret As Boolean
Dim Xer As Boolean
Dim CmpLen As Integer

 'エラー処理の設定
 On Error GoTo Ers_NSKY_RcvDataCmp
 '照合ﾃﾞｰﾀの有無確認
 If (Trim(SqDTmp.CmpRcv_MD) = "") Then
  '終了処理へ
  GoTo EXXD
 End If
 '受信ｺﾏﾝﾄﾞ
 TmpC = NSky_Ack.Ana_RcvData.CommandMode
 '照合ﾃﾞｰﾀ長
 CmpLen = CInt(Val(SqDTmp.CmpRcv_Len))
 'ｺﾏﾝﾄﾞ部の照合
 If (TmpC <> SqDTmp.CmpRcv_MD) Or (NSky_Ack.ErrCode <> 0) Then
  '照合NG
  Xer = False
  '終了処理へ
  GoTo EXXD
 End If
 '受信ﾃﾞｰﾀ(解析):Tmp0(0)～Tmp0(41)→D(0)～D(41)
 TmpR = NSky_Ack.Ana_RcvData
 '照合ﾃﾞｰﾀの分割:Tmp0(0)→OP部,Tmp0(1)～Tmp0(42)→D(0)～D(41)
 Ret = NSKY_Com.DividerForNSky(Tmp0(), SqDTmp.CmpRcv_D, 2)
 '照合結果ﾌﾗｸﾞの初期化(照合OK)
 Xer = True
 '照合ﾃﾞｰﾀ長：-1は、開始Noを1～(CmpLen) → 0～に変更したために発生した調整値
 For i = 0 To CmpLen - 1
  If (Tmp0(i) <> "  ") Then
   For j = 1 To 2
    If (i = 0) Then
     'OP部の照合
     If (Mid$(Tmp0(i), j, 1) <> Mid$(NSky_Ack.Ana_RcvData.OPCode, j, 1)) And (Mid$(Tmp0(0), j, 1) <> "-") Then
      '照合ｴﾗｰに設定
      Xer = False
     End If
    Else
     'ﾃﾞｰﾀﾌｨｰﾙﾄﾞの照合：-1は、ﾃﾞｰﾀﾌｨｰﾙﾄﾞ[D0]の開始位置の調整値( Tmp0(1)→[D0],Ana_RcvData.D(0)→[D0] )
     If (Mid$(Tmp0(i), j, 1) <> Mid$(TmpR.D(i - 1), j, 1)) And (Mid$(Tmp0(i), j, 1) <> "-") And (Tmp0(i) <> "") Then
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
  NSKY_RcvDataCmp = 1
 Else
  NSKY_RcvDataCmp = 0
 End If
 '終了
 Exit Function

'エラー処理ルーチン
Ers_NSKY_RcvDataCmp:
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
Dim thm As Single
Dim a As Single
Dim b As Single

 'エラー処理の設定
 On Error GoTo Ers_CnvFromPrsToThm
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
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers_CnvFromPrsToThm:
 Resume Next

End Function

