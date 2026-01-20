Attribute VB_Name = "Com_63Sky"
'63 checker communication (for PLC port)
Option Explicit              'このステートメントを記述した場合、変数は、
                             'Dim、Private、Public、ReDim、Static などの
                             '各ステートメントで明示的に宣言する必要があります。
                             '宣言されていない変数名を使うと、コンパイル時にエラーが発生します。
                             
'６３チェッカー送信フォーマット
'63 chcker sending format
Public Type Sky63_Snd_Format
  CommandMode As String * 2    '送信モード
  SndFlg As String * 5
  OPCode As String * 2         'オペレーション
  OPRand As String * 2
  SndOk As Boolean
End Type

'６３チェッカー受信フォーマット
'63 chcker receiving format
Public Type Sky63_Rcv_Format
  CommandMode As String       '受信モード
  RcvFlg As String
  OPCode As String            'オペレーション
  OPRand As String
End Type

'６３チェッカーACKフォーマット
'63checker ack format
Public Type SKY63_Ack_Format
  Com_Result As Boolean
  Ana_SndData As Sky63_Snd_Format
  Ana_RcvData As Sky63_Rcv_Format
  Data_Snd As String
  Data_Rcv As String
  ErrCode As Integer
End Type

Const Sky63RcvOpCnt As Integer = 20

Public Sky63_RcvMem(Sky63RcvOpCnt) As Sky63_Rcv_Format
Public Sky63_Ack As SKY63_Ack_Format
Public Sky63_SndData As Sky63_Snd_Format
Public Sky63_SndFin As Sky63_Snd_Format
Public Sky63_RcvData As Sky63_Rcv_Format
Public Sky63ComReq As Boolean
Public Sky63_RcvWaitTimer As Long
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

Public Function Sky63_Snd_Com(ByRef SqDTmp As SqData_DBFormat) As Boolean
'*************************************************
'機能説明：63ﾁｪｯｶｰ通信処理(メイン)
'種類　　：関数
'引数　　：無
'戻り値　：1:正常　-1:送信異常　0:送信未処理
'*************************************************

'*************************************************
'function illustration：63 checker sending
'type　　             ：function
'parameter            ：SqDTmp(SqData_DBFormat)
'return　             ：Boolern(true:normality,false:abnormality)
'*************************************************
Dim Xer As Boolean

 '送信コマンドの確認
 If (SqDTmp.SND_MD <> "TS") Then
  Xer = False
  GoTo EXXD
 End If
 '戻り値の初期設定
 Xer = True
 'エラー処理の設定
 On Error GoTo Ers_Sky63_Snd_Com
 'データの送信
 'DM0020の値と比較して､オペレーションの送信完了を判断
 Sky63_SndData.CommandMode = SqDTmp.SND_MD
 Sky63_SndData.OPCode = Left$(LTrim(SqDTmp.Snd_D), 2)
 Sky63_SndData.OPRand = Mid$(LTrim(SqDTmp.Snd_D), 3, 2)
 '送信ﾃﾞｰﾀの保存
 Sky63_Ack.Data_Snd = Sky63_SndData.OPCode + Sky63_SndData.OPRand
 Sky63_Ack.Ana_SndData.OPCode = Sky63_SndData.OPCode
 Sky63_Ack.Ana_SndData.OPRand = Sky63_SndData.OPRand
 '送信ﾃﾞｰﾀ(解析)の保存
 Sky63_Ack.Ana_SndData = Sky63_SndData
 Sky63_RcvWaitTimer = 10
 '要求識別処理
 Select Case Sky63_SndData.OPCode
  Case "90"
   'ﾏｲｺﾝID読込処理
   If (Sky63_SndData.OPRand = "80") Then
    MiconVerReq = True
   Else
    MiconVerReq = False
   End If
   'CT値の読込処理
   If (Sky63_SndData.OPRand = "04") Then
    ReadCtReq = True
   Else
    ReadCtReq = False
   End If
   'ﾃﾞｨｯﾌﾟｽｲｯﾁ状態1の読込処理
   If (Sky63_SndData.OPRand = "10") Then
    ReadDswReq = True
   Else
    ReadDswReq = False
   End If
   'ｼﾞｬﾝﾊﾟｰ状態の読込処理
   If (Sky63_SndData.OPRand = "11") Then
    ReadJpReq = True
   Else
    ReadJpReq = False
   End If
  Case "32"
   'EEP1読込処理
   If (Sky63_SndData.OPRand = "00") Then
    ReadEEP1Req = True
   Else
    ReadEEP1Req = False
   End If
   'EEP2ﾃﾞｰﾀ読込処理
   If (Sky63_SndData.OPRand = "01") Then
    ReadEEP2Req = True
   Else
    ReadEEP2Req = False
   End If
 End Select
EXXD:
 '戻り値の設定
 Sky63_Snd_Com = Xer
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers_Sky63_Snd_Com:
 Xer = False
 GoTo EXXD

End Function
Public Function Sky63_Rcv_Com() As Sky63_Rcv_Format
'*************************************************
'機能説明：63ﾁｪｯｶｰ通信処理(メイン)
'種類　　：関数
'引数　　：無
'戻り値　：1:正常　-1:送信異常　0:送信未処理
'*************************************************

'*************************************************
'function illustration：63 checker receiving
'type　　             ：function
'parameter            ：nothing
'return　             ：receive data(Sky_Rcv_Format)
'*************************************************
Dim Xer As Boolean

 '送信コマンドの確認
 If (Trim(Sky63_Ack.Data_Rcv) = "") Then
  Xer = False
  GoTo EXXD
 End If
 '戻り値の初期設定
 Xer = True
 'エラー処理の設定
 On Error GoTo Ers
 '受信ﾃﾞｰﾀの解析
 Sky63_RcvData.CommandMode = "RS"
 Sky63_RcvData.OPCode = Left$(LTrim(Sky63_Ack.Data_Rcv), 2)
 Sky63_RcvData.OPRand = Mid$(LTrim(Sky63_Ack.Data_Rcv), 3, 2)
 '受信ﾃﾞｰﾀ(解析)の保存
 Sky63_Ack.Ana_RcvData = Sky63_RcvData
EXXD:
 '戻り値の設定
 Sky63_Rcv_Com = Sky63_RcvData
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers:
 Xer = False
 GoTo EXXD

End Function
Public Function Sky63_RcvDataCmp(ByRef SqDTmp As SqData_DBFormat) As Integer
'*************************************************
'機能説明：EX4ﾁｪｯｶｰ通信処理(メイン)
'種類　　：関数
'引数　　：無
'戻り値　：1:正常　-1:送信異常　0:送信未処理
'*************************************************

'*************************************************
'function illustration：63checker receive data compare
'type　　             ：function
'parameter            ：SqDTmp(SqData_DBFormat)
'return　             ：1:normality,other:abnormality
'*************************************************

Dim TmpC As String
Dim TmpR As Sky63_Rcv_Format
Dim Tmp0(0 To 41) As String
Dim Ret As Boolean
Dim Xer As Boolean
Dim CmpLen As Integer
Dim i As Integer
Dim j As Integer

 '照合ﾃﾞｰﾀの有無確認
 If (Trim(SqDTmp.CmpRcv_MD) = "") Then
  '終了処理へ
  GoTo EXXD
 End If
 'エラー処理の設定
 On Error GoTo Ers
 '照合結果ﾌﾗｸﾞの初期化(照合OK)
 Xer = True
 '照合ﾃﾞｰﾀの分割
 Ret = DividerArray(Tmp0, SqDTmp.CmpRcv_D, 2)
 '受信ﾃﾞｰﾀ(解析)
 Select Case SqDTmp.CmpRcv_MD
  Case "RM"
   'メモリからの読み出し
   For i = 0 To Sky63RcvOpCnt - 1
    If (Tmp0(0) = Sky63_RcvMem(i).OPCode) Then
     TmpR = Sky63_RcvMem(i)
     Exit For
    End If
   Next i
  Case "RS"
   'ﾘｱﾙﾀｲﾑなﾃﾞｰﾀを取得
   TmpR = Sky63_RcvData
  Case Else
   '照合ｴﾗｰに設定
   Xer = False
 End Select
 '受信ｺﾏﾝﾄﾞ
 TmpC = TmpR.CommandMode
 'ｺﾏﾝﾄﾞ部の照合
 If (TmpC <> SqDTmp.CmpRcv_MD) Or (Xer = False) Then
  '照合ｴﾗｰに設定
  Xer = False
  '終了処理へ
  GoTo EXXD
 End If
 '照合ﾃﾞｰﾀ長:63ﾁｪｯｶｰの場合、2ﾊﾞｲﾄ(ｵﾍﾟﾚｰｼｮﾝ＋ｵﾍﾟﾗﾝﾄﾞ)固定とする
 CmpLen = 2 'CInt(Val(SqDTmp.CmpRcv_Len))
 '照合ﾃﾞｰﾀ長
 For i = 0 To CmpLen - 1
  For j = 1 To 2
   Select Case i
    Case 0
     '空白又は"-"の場合は、ｵﾍﾟﾚｰｼｮﾝ部の照合しない
     If (Mid$(Tmp0(i), j, 1) <> " ") And (Mid$(Tmp0(i), j, 1) <> "-") Then
      'OP部の照合
      If (Mid$(Tmp0(i), j, 1) <> Mid$(TmpR.OPCode, j, 1)) Then
       '照合ｴﾗｰに設定
       Xer = False
      End If
     End If
    Case 1
     '空白又は"-"の場合は、ｵﾍﾟﾗﾝﾄﾞ部の照合しない
     If (Mid$(Tmp0(i), j, 1) <> " ") And (Mid$(Tmp0(i), j, 1) <> "-") And (Xer = True) Then
      'ﾃﾞｰﾀﾌｨｰﾙﾄﾞの照合
      If (Mid$(Tmp0(i), j, 1) <> Mid$(TmpR.OPRand, j, 1)) Then
       '照合ｴﾗｰに設定
       Xer = False
      End If
     End If
   End Select
  Next j
 Next i
EXXD:
 'エラー処理の解除
 On Error GoTo 0
 '戻り値の設定
 If (Xer = True) Then
  Sky63_RcvDataCmp = 1
 Else
  Sky63_RcvDataCmp = 0
 End If
 '終了
 Exit Function

'エラー処理ルーチン
Ers:
 '照合ｴﾗｰに設定
 Xer = False
 GoTo EXXD

End Function
Public Function Sky63_Analysis(ByRef AckTmp As OpcAckInf) As Boolean
'*************************************************
'機能説明：63ﾁｪｯｶｰ受信ﾃﾞｰﾀ解析処理
'種類　　：関数
'引数　　：無
'戻り値　：True:正常　False:送信異常
'*************************************************

'*************************************************
'function illustration：63 checker receive data analysis
'type　　             ：functin
'parameter            ：AckTmp(OpcAckInf)
'return　             ：true:normality,false:abnormality
'*************************************************

Dim i As Integer
Dim Xer As Boolean
Dim CTmp As Integer

 'エラー処理の設定
 On Error GoTo Ers_Sky63_Analysis
 '戻り値の初期化
 Xer = True
 '受信ﾃﾞｰﾀのﾊﾞｯﾌｧﾘﾝｸﾞ処理
 For i = 0 To Sky63RcvOpCnt - 1
  If (Sky63_RcvMem(i).OPCode = Sky63_RcvData.OPCode) Then
   'ﾊﾞｯﾌｧﾃﾞｰﾀの更新
   Sky63_RcvMem(i).OPRand = Sky63_RcvData.OPRand
   Exit For
  ElseIf (Trim(Sky63_RcvMem(i).OPCode) = "") Then
   'ﾊﾞｯﾌｧﾃﾞｰﾀの登録
   Sky63_RcvMem(i).CommandMode = "RM"
   Sky63_RcvMem(i).OPCode = Sky63_RcvData.OPCode
   Sky63_RcvMem(i).OPRand = Sky63_RcvData.OPRand
   Exit For
  End If
 Next i
 '
 Select Case Sky63_RcvData.OPCode
  Case "22"
   'ｴﾗｰｺｰﾄﾞの設定
   AckTmp.ErrCode = CInt(Val("&H" & Sky63_RcvData.OPRand))
  Case "90"
   'ﾏｲｺﾝIDの設定
   If (MiconVerReq = True) Then
    AckTmp.MiconVer = "--" + Sky63_RcvData.OPRand
   End If
   'CT値の設定
   If (ReadCtReq = True) Then
    CTmp = CInt(Val("&H" + Sky63_RcvData.OPRand))
    AckTmp.CT(1) = 8.03 * 1280 * CTmp / 256 / 256 + 1.04
   End If
   'ﾃﾞｨｯﾌﾟｽｲｯﾁ状態の設定
   If (ReadDswReq = True) Then
    AckTmp.DipSW = Sky63_RcvData.OPRand + Mid$(AckTmp.DipSW, 3, 2)
   End If
   'ｼﾞｬﾝﾊﾟ-状態の設定
   If (ReadJpReq = True) Then
    AckTmp.DipSW = Left$(AckTmp.DipSW, 2) + Sky63_RcvData.OPRand
   End If
  Case "31"
   'EEPROMﾃﾞｰﾀの設定
   If (ReadEEP1Req = True) Then
    AckTmp.CmpEEP1 = Sky63_RcvData.OPRand
   ElseIf (ReadEEP2Req = True) Then
    AckTmp.CmpEEP2 = Sky63_RcvData.OPRand
   End If
  Case Else
   '特になし
 End Select
EXXD:
 '戻り値の確認
 Sky63_Analysis = Xer
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers_Sky63_Analysis:
 Xer = False
 Resume Next

End Function
Public Function Sky63_MainCom(ByRef SqDTmp As SqData_DBFormat, ByRef OpcInfTmp As OpcAckInf) As Integer
'*************************************************
'機能説明：63伝送ﾁｪｯｶｰ通信処理(メイン)
'種類　　：関数
'引数　　：無
'戻り値　：1:正常　-1:送信異常　0:送信未処理
'*************************************************

'*************************************************
'function illustration：63 checker communication(main program)
'type　　             ：function
'parameter            ：SqDTmp(SqData_DBFormat),OpcInfTmp(OpcAckinf)
'return　             ：1:normality,other:abnormality
'*************************************************

Dim i As Integer
Dim RTmp As Sky63_Rcv_Format
Dim Xer As Integer
Dim Ret As Boolean

 'エラー処理の設定
 On Error GoTo Ers
 '戻り値の初期化
 Xer = 1
 '初期化処理
 If (InsideSenInit = False) Then
  '製品情報の初期化
  InsideSenInit = OpcInfClear(OpcInfTmp)
  '受信メモリの初期化
  Erase Sky63_RcvMem
  '念のため、受信ﾊﾞｯﾌｧをクリアする
  For i = 0 To Sky63RcvOpCnt - 1
   Sky63_RcvMem(i).OPCode = ""
   Sky63_RcvMem(i).OPRand = ""
  Next i
 End If
 '63ﾁｪｯｶｰ通信要求
 Sky63ComReq = True
 '送信完了ﾌﾗｸﾞの初期化
 Sky63_SndData.SndOk = False
 '
 If (Trim(SqDTmp.SND_MD) = "") Then
  '送信ﾃﾞｰﾀが無い場合は、送信せずに受信処理へ移行する
  Ret = True
  GoTo Rcv
 ElseIf (Sky63_RcvWaitTimer > 0) Then
  '受信待ちの場合は、送信せずに受信処理へ移行する
  Ret = True
  GoTo Cmpr
 End If
 '送信処理
 Ret = Sky63_Snd_Com(SqDTmp)
Cmpr:
 '送信完了の確認
 'ｵﾍﾟｺｰﾄﾞ部
 If (Sky63_SndFin.OPCode = Sky63_SndData.OPCode) Then
  'ｵﾍﾟﾗﾝﾄﾞ部
  If (Sky63_SndFin.OPRand = Sky63_SndData.OPRand) Then
   '送信完了
   Sky63_SndData.SndOk = True
   'ﾀｲﾏｰのｸﾘｱ
   Sky63_RcvWaitTimer = 0
  End If
 End If
 '送信完了が未完了の場合は、異常終了の設定
 If (Sky63_SndData.SndOk <> True) Then
  Xer = -3
 End If
Rcv:
 '受信処理
 If (Ret = True) Then
  '受信処理
  RTmp = Sky63_Rcv_Com()
  '受信ﾃﾞｰﾀの解析
  Ret = Sky63_Analysis(OpcInfTmp)
  If (Ret = False) Then
   '解析処理エラー
   Xer = -6
  End If
 Else
  '送信ｺﾏﾝﾄﾞ設定異常
  Xer = -4
 End If
Disp:
 '
EXXD:
 '戻り値の設定
 Sky63_MainCom = Xer
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers:
 '送受信ﾌﾟﾛｸﾞﾗﾑ異常
 Xer = -5
 GoTo EXXD

End Function

