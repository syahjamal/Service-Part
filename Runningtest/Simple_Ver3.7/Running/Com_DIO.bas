Attribute VB_Name = "Com_DIO"
'DIO program(now no use)
Option Explicit              'このステートメントを記述した場合、変数は、
                             'Dim、Private、Public、ReDim、Static などの
                             '各ステートメントで明示的に宣言する必要があります。
                             '宣言されていない変数名を使うと、コンパイル時にエラーが発生します。

Private Const DioInpPortMax = 2
Private Const DioOutPortMax = 2
'ｽｲｯﾁ情報ｱﾄﾞﾚｽ:PIO_Inp(   )
Private Const StepSwAdr As Integer = 0
Private Const DoTestAdr As Integer = 0
Private Const ReadySwAdr As Integer = 0
Private Const StationAdr As Integer = 1
'ｽｲｯﾁ情報抽出用ﾏｽｸ値
Private Const StepSwMask As Byte = &H8
Private Const DoTestMask As Byte = &H2
Private Const ReadySwMask As Byte = &H1
Private Const StationMask As Byte = &H7

Public DioDriverNo As Long
Public DioGroupNo As Integer

Dim hDevice As Long
Dim DioDoInitFlg As Boolean
Public Function ApiDio_Initilize() As Boolean
'*************************************************
'機能説明：ＤＩＯボードの初期設定
'種類　　：関数
'引数　　：無
'戻り値　：True 正常  False 異常
'*************************************************
Dim i As Integer
Dim Ret As Long
Dim Xer As Boolean

 '戻り値の初期化
 Xer = True
 'エラー処理の設定
 On Error GoTo Ers_ApiDio_Initilize
 'ＤＩＯボードの初期設定
 Ret = DioOpen(hDevice, DioDriverNo, DioGroupNo)
 If (Ret > 0) Then
  '読込異常表示
  i = MsgBox("Don't Initialize Dio Board!" + Chr$(13) + "Error =" + Str(i), vbCritical, "Message Box - Dio_Init")
  Xer = False
 End If
EXXD:
 '戻り値の設定
 ApiDio_Initilize = Xer
 '初期設定完了フラグの設定
 DioDoInitFlg = Xer
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers_ApiDio_Initilize:
 Xer = False
 Resume Next

End Function
Public Function ApiDio_Close() As Boolean
'*************************************************
'機能説明：DIOﾎﾞｰﾄﾞのｸﾛｰｽﾞ処理
'種類　　：関数
'引数　　：無
'戻り値　：True 正常  False 異常
'*************************************************
Dim Ret As Long
Dim Xer As Boolean

 '戻り値の初期化
 Xer = True
 'エラー処理の設定
 On Error GoTo Ers_ApiDio_Close
 '終了処理
 Ret = DioClose(hDevice)
 '処理結果の確認
 If (Ret <> 0) Then
  Xer = False
 End If
EXXD:
 '戻り値の設定
 ApiDio_Close = Xer
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers_ApiDio_Close:
 Xer = False
 Resume Next

End Function
Public Function DioComInp() As Boolean
'*************************************************
'機能説明：ＤＩＯボード入力処理
'種類　　：関数
'引数　　：無
'戻り値　：True→正常　False→異常
'*************************************************
Dim i As Integer
Dim Xer As Boolean
Dim Ret As Long
Dim TmpInp(DioInpPortMax) As Byte
Dim DioInpDa As DINP
Dim PortNo(DioInpPortMax) As Integer

 '戻り値の初期設定
 Xer = True
 'エラー処理の設定
 On Error GoTo Ers_DioComInp
 '変数の初期化
 For i = 0 To DioInpPortMax - 1
  TmpInp(i) = 0
  PortNo(i) = i
 Next i
 '入力処理
 DioInpDa.InpPortNo = LpWord(PortNo(0))
 DioInpDa.PortNum = DioInpPortMax
 DioInpDa.Buf = LpByte(TmpInp(0))
 Ret = DioInp(hDevice, DioInpDa)
 'PIO入力の読込
 If (Ret = 0) Then
  'PLC入力情報の解析
  '運転準備
  PlcInp.ReadySW = IIf((TmpInp(ReadySwAdr) And ReadySwMask) > 0, True, False)
  '検査中
  PlcInp.DoTest = IIf((TmpInp(DoTestAdr) And DoTestMask) > 0, True, False)
  'ステップＳＷ
  PlcInp.StepSW = IIf((TmpInp(StepSwAdr) And StepSwMask) > 0, True, False)
  'ｽﾃｰｼｮﾝ番号
  PlcInp.StationNo = CInt(TmpInp(StationAdr) And StationMask)
 Else
  '異常終了
  Xer = False
 End If
EXXD:
 '戻り値の設定
 DioComInp = Xer
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers_DioComInp:
 Xer = False
 Resume Next

End Function
Public Function DioComOut() As Boolean
'*************************************************
'機能説明：ＤＩＯボード出力処理
'種類　　：関数
'引数　　：無
'戻り値　：True→正常　False→異常
'*************************************************
Dim i As Integer
Dim Xer As Boolean
Dim TmpOut(DioOutPortMax) As Byte
Dim DioOutDa As DOUT
Dim PortNo(DioOutPortMax) As Integer
Dim Ret As Long

 '戻り値の初期設定
 Xer = False
 'エラー処理の設定
 On Error GoTo Ers_DioComOut
 '変数の初期化
 For i = 0 To DioOutPortMax - 1
  TmpOut(i) = 0
  PortNo(i) = i
 Next i
 '情報の設定
 If (PlcInp.DoTest = True) Then
  '検査中断出力
  '検査開始直後に、RtJudgeOK/RtJudgeNGがﾘｾｯﾄされる前に実行された場合、すぐに検査中断となるため
  'DoTestOldを追加する(DoTestOldの更新は Main_RunningTest関数のみで実施)
  TmpOut(0) = TmpOut(0) Or IIf((RtJudgeOK Or RtJudgeNG) And DoTestOld, &H0, &H1)
 Else
  'ﾃﾞｰﾀ準備完了
  TmpOut(0) = TmpOut(0) Or IIf(ReadyFlg = True, &H1, &H0)
 End If
 'シグナルタワー（緑）
 TmpOut(1) = TmpOut(1) Or IIf(RtJudgeOK = True, &H20, &H0)
 'シグナルタワー（赤）
 TmpOut(1) = TmpOut(1) Or IIf(RtJudgeNG = True, &H8, &H0)
 'シグナルタワー（青）
 TmpOut(1) = TmpOut(1) Or IIf(PlcInp.DoTest = True, &H40, &H0)
 'シグナルタワー（ブザー）
 TmpOut(1) = TmpOut(1) Or IIf(PlcOut.BuzzReq > 0, &H80, &H0)
 'シグナルタワー（黄）
 TmpOut(1) = TmpOut(1) Or IIf(PlcOut.StepReq > 0, &H10, &H0)
 '出力処理
 DioOutDa.OutPortNo = LpWord(PortNo(0))
 DioOutDa.PortNum = DioOutPortMax
 DioOutDa.Buf = LpByte(TmpOut(0))
 Ret = DioOut(hDevice, DioOutDa)
 '処理結果の確認
 If (Ret <> 0) Then
  Xer = False
 End If
EXXD:
 '戻り値の設定
 DioComOut = Xer
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers_DioComOut:
 Xer = False
 Resume Next

End Function

