Attribute VB_Name = "Com_PLC"
'PLC communication program
Option Explicit

'オブジェクト(Class)モジュール内では Public のユーザー定義型は定義できません。
'送信フォーマット
'sending format
Public Type Plc_SndFormat
  Header As String
  PlcNo As String
  StartAddress As String
  EndAddress As String
  Command As String
  SndD(0 To 128) As String
  FCC As String
End Type
'受信フォーマット
'receiving format
Public Type Plc_RcvFormat
  Header As String
  PlcNo As String
  StartAddress As String
  EndAddress As String
  Command As String
  ErrCode As String
  RcvD(0 To 128) As String
  FCC As String
End Type
'ack format
Public Type Plc_Pc_Ack
  Com_Result As Boolean
  Ana_SndData As Plc_SndFormat
  Ana_RcvData As Plc_RcvFormat
  Data_Snd As String
  Data_Rcv As String
  ErrCode As Integer
End Type
'
'20070822 配管治具チェック結果の追加
'PLC input data infomation
Private Type FromPlcComInfDB
 HzSW As Integer
 ReadySW As Boolean
 PLC_Err As Integer
 StepSW As Boolean
 RtJudgeNG As Boolean
 DoTest As Boolean
 StationNo As String
 FanOK As Integer
 TRANSOK As Integer
 MGSOn As Integer
 StpLock As Integer
 Hz50 As Integer
 Hz60 As Integer
 ChkJig As Integer
End Type
'
'050716 冷媒充填フラグ追加
'PLC output data infomation
Private Type ToPlcComInfDB
 PatternNo As Integer
 BpGas As Boolean
 BpLeq As Boolean
 PLC_Err As Integer
 StepReq As Integer
 BuzzReq As Integer
 CheckerSel As Integer
 BpSel As Integer
 PwOnOff As Integer
 VoltSel As Integer
 HzSel As Integer
 Phase As Integer
 UseAVR As Boolean
 PwJigSel As Integer
 AdToPlcData(AdBoardChMax) As Long
 HataReadOK As Integer
 ChkJig1 As Integer
 ChkJig2 As Integer
 FanNum As Integer
 InOut As Integer
 TRANS As Integer
 TransChecker As Integer
 FST As Integer
 RefCharge As Integer
 StopperDown As Integer
End Type

'AD入力ﾕﾆｯﾄのDMｱﾄﾞﾚｽ
Private Const AdderssPlcAd = "0124"
Private Const PlcSndRcvCount = 5
'オムロンのシーケンサ用通信アドレス
'PLC communication adress(OMRON)
Private Const OmronDmReadStartAdr As String = "0100"
Private Const OmronDmReadEndAdr As String = "0010"
Private Const OmronDmWriteStartAdr As String = "0080"
'シャープのシーケンサ用通信アドレス
'PLC communication adress(SHARP)
Private Const SharpDmReadStartAdr As String = "19000"
Private Const SharpDmReadEndAdr As String = "19077"
Private Const SharpDmWriteStartAdr As String = "19100"
Private Const SharpDmWriteEndAdr As String = "19177"
'ｽｲｯﾁ情報ｱﾄﾞﾚｽ:PIO_Inp(   )
Private Const StepSwAdr As Integer = 2
Private Const DoTestAdr As Integer = 1
Private Const ReadySwAdr As Integer = 0
Private Const HzSwAdr As Integer = 4
Private Const RtJudgeNGAdr As Integer = 3
Private Const FanOKAdr As Integer = 1
Private Const TRANSAdr As Integer = 5

'050531 磁気センサー追加
Private Const MagnetAdr As Integer = 6

'050716ストッパーインターロック追加
Private Const StpLockAdr As Integer = 7

'050729 ５０Hz／６０Hz選択追加
Private Const Hz50Adr As Integer = 8
Private Const Hz60Adr As Integer = 9

'20070822 配管治具チェック結果の追加
Private Const ChkJigAdr As Integer = 10

'ｽｲｯﾁ情報抽出用ﾏｽｸ値
Private Const StepSwMask As Byte = &H4
Private Const DoTestMask As Byte = &H2
Private Const ReadySwMask As Byte = &H1
Private Const HzSwMask As Byte = &H10
Private Const RtJudgeNGMask As Byte = &H20
Private Const FanOKMask As Byte = &H40
Private Const TRANSMask As Byte = &H1

'050531 磁気センサー追加
Private Const MagnetMask As Byte = &H1

'050716ストッパーインターロック追加
Private Const StpLockMask As Byte = &H1

'050729 ５０Hz／６０Hz選択追加
Private Const Hz50Mask As Integer = &H1
Private Const Hz60Mask As Integer = &H1

'20070822 配管治具チェック結果の追加
Private Const ChkJigMask As Integer = &H3

'PLCｵﾌﾞｼﾞｪｸﾄの指定
Public PLC_Com As New PLC_Com
'MachineStatus      :運転検査装置上スイッチの状態
'Step_SW            :ステップスイッチの状態(ＯＮ/ＯＦＦ)
'Step_SW_Old        :ステップスイッチの前の状態
'Step_SW_Push       :ステップスイッチを押した場合のジャンプ先
'HzSw=CInt(Val(MachineStatus)) And &H400) <> &H400
Public PLC_SndRcvDisp As Object
Public Plc_Ack As Plc_Pc_Ack
Public PlcInp As FromPlcComInfDB
Public PlcOut As ToPlcComInfDB

Public RtEndClear_F As Boolean

'070524 50/60Hzを旗入力後変更禁止にする
Public Hz_Back As Integer
Public Hz_NG As Integer

'070627 追加
Public Hz_KeyInp_F As Integer

'DoSndRcv          ：送受信処理実行中(同時に送受信されることを防止するため）
Dim Plc_Snd As Plc_SndFormat
Dim PlcDoInitFlg As Boolean
Dim DoSndRcv As Boolean

'071201
Public PLC_SndRcvOK As Integer

Public Function Plc_MainCom() As Boolean
'*************************************************
'機能説明：シーケンサ通信処理（メイン）
'種類　　：関数
'引数　　：無
'戻り値　：True→正常　False→異常
'*************************************************

'*************************************************
'function illustration：PLC communication(main program)
'type　　             ：function
'parameter            ：nothing
'return　             ：true:normality,false:abnormality
'*************************************************
Dim Xer As Boolean

 'エラー処理の設定
 On Error GoTo Ers_Plc_MainCom
 '初期化が完了していない場合は、以降の処理は実行しない。
 If (PLC_Com.PLC_InitialFlg = False) Or (DoSndRcv = True) Then
  Xer = False
  GoTo EXXD
 Else
  '戻り値の初期化
  Xer = True
 End If
 '実行中に設定
 DoSndRcv = True
 'ｼｰｹﾝｻ通信の初期設定
 'ﾌｫｰﾑ：RunningTestFormの読込時に処理する様に変更したため、削除する。
 'If (PlcDoInitFlg = False) Then
 ' Xer = Plc_Pc_Initilize()
 ' If (Xer = True) Then
   '初期設定 完了
 '  PlcDoInitFlg = True
 ' Else
   '初期設定が未完了の場合は以降の処理は実施しない
 '  GoTo EXXD
 ' End If
 'End If
 'シーケンサのメーカによる分岐
 Select Case Plc_UsefulFlg
  Case 1
   'シーケンサからの入力(オムロン)
   Xer = PlcComInp_Omron()
   'シーケンサへの出力(オムロン)
   Xer = PlcComOut_Omron()
  Case 2
   'シーケンサからの入力(シャープ)
 
   '071201
   PLC_SndRcvOK = 0
   
   Xer = PlcComInp_Sharp()
   
   If (PlcInp.DoTest = True) And (RtEndClear_F = False) Then
    RtEnd = 0
    RtEndClear_F = True
   End If
   
   If PlcInp.DoTest = False Then
    RtEndClear_F = False
   End If
   
   'シーケンサへの出力(シャープ)
   Xer = PlcComOut_Sharp()
  Case Else
   '特に何もしない
 End Select
 '
 DoSndRcv = False
EXXD:
 'エラー処理の解除
 On Error GoTo 0
 '戻り値の設定
 Plc_MainCom = Xer
 '終了
 Exit Function

'エラー処理ルーチン
Ers_Plc_MainCom:
 Xer = False
 Resume Next

End Function
Private Function PlcComInp_Omron() As Boolean
'*************************************************
'機能説明：シーケンサ入力処理（オムロン）
'種類　　：関数
'引数　　：無
'戻り値　：True→正常　False→異常
'*************************************************

'*************************************************
'function illustration：PLC input process(OMRON)
'type　　             ：function
'parameter            ：nothing
'return　             ：true:normality,false:abnormality
'*************************************************

Dim RcvTmp As Plc_RcvFormat
Dim i As Integer
Dim AdTmp As Long
Dim Xer As Boolean
Dim FuncKey As Boolean
Dim FuncChansel As Boolean
Dim Tmp1 As String
Dim Tmp2 As String
'Dim TmpInp(4) As Integer

'071201
Dim TmpInp(5) As Integer
Dim PLC_RcvD(1) As Integer
 
 '戻り値の初期設定
 Xer = True
 'エラー処理の設定
 On Error GoTo Ers_PlcComInp_Omron
 'シーケンサからの入力処理
 Erase Plc_Snd.SndD
 Plc_Snd.Command = "RD"
 Plc_Snd.StartAddress = OmronDmReadStartAdr
 Plc_Snd.EndAddress = OmronDmReadEndAdr
 '受信ﾀｲﾑｱｳﾄ時間の設定要求（単発）
 PLC_Com.PLC_TimerResetReq = True
 Do
  DoEvents
  Plc_Ack = PLC_Com.Plc_Pc_ComMain_Omron(Plc_Snd)
 Loop Until ((Plc_Ack.ErrCode = 0) Or (PLC_Com.PLC_RcvWaitTimer = 0))
 'PIO入力の読込
 If (Plc_UsefulFlg = 1) And (Plc_Ack.ErrCode = 0) Then
  TmpInp(0) = CLng(Val("&H" + Right$(Plc_Ack.Ana_RcvData.RcvD(0), 2)))
  TmpInp(1) = CLng(Val("&H" + Left$(Plc_Ack.Ana_RcvData.RcvD(0), 2)))
  TmpInp(2) = CLng(Val("&H" + Right$(Plc_Ack.Ana_RcvData.RcvD(1), 2)))
  TmpInp(3) = CLng(Val("&H" + Left$(Plc_Ack.Ana_RcvData.RcvD(1), 2)))
  TmpInp(4) = CLng(Val("&H" + Right$(Plc_Ack.Ana_RcvData.RcvD(2), 2)))
  TmpInp(5) = CLng(Val("&H" + Left$(Plc_Ack.Ana_RcvData.RcvD(2), 2)))
  'PLC入力情報の解析
  PlcInp.ReadySW = IIf((TmpInp(0) And &H1) > 0, True, False) '運転準備
  PlcInp.DoTest = IIf((TmpInp(0) And &H2) > 0, True, False) '運転中
  PlcInp.StepSW = IIf((TmpInp(0) And &H10) > 0, True, False)  'ｽﾃｯﾌﾟSW
  PlcInp.HzSW = IIf((TmpInp(0) And &H20) > 0, 50, 60)          '周波数SW
  PlcInp.RtJudgeNG = IIf((TmpInp(1) And &H20) > 0, True, False) '異常信号
  'オプションメニューへの切り替え
  'FuncChansel = IIf((TmpInp(1) And &H40) > 0, True, False)
  'FuncKey = IIf((TmpInp(1) And &H80) > 0, True, False)  'ﾌｧﾝｸｼｮﾝｷｰ
  
  '2007.09.18
  PlcInp.StationNo = CInt(Val("&H" + Plc_Ack.Ana_RcvData.RcvD(1)) + 1)
  '2007.09.18
  
  '2007.09.15
  If PlcInp.HzSW = 50 Then
   Hz_KeyInp_F = 0
   PlcInp.Hz50 = 1
   PlcInp.Hz60 = 0
  ElseIf PlcInp.HzSW = 60 Then
   Hz_KeyInp_F = 0
   PlcInp.Hz50 = 0
   PlcInp.Hz60 = 1
  Else
   Hz_KeyInp_F = 1
  End If
 '2007.09.15
  
 End If
 '63ﾁｪｯｶｰ使用時の確認
 If (Sky63ComReq = True) Then
  '受信ﾃﾞｰﾀ
  Sky63_Ack.Data_Rcv = Plc_Ack.Ana_RcvData.RcvD(6)
  '送信完了データ
  Sky63_SndFin.OPCode = Left$(Plc_Ack.Ana_RcvData.RcvD(5), 2)
  Sky63_SndFin.OPRand = Right$(Plc_Ack.Ana_RcvData.RcvD(5), 2)
 Else
  '受信ﾃﾞｰﾀ
  Sky63_Ack.Data_Rcv = Space(4)
  '送信完了データ
  Sky63_SndFin.OPCode = Space(2)
  Sky63_SndFin.OPRand = Space(2)
 End If
 
 'parallel program(input)
 '071201 Test(D102) from
 If Sqdata(Step_Number).SND_MD = "RP" And Trim(Sqdata(Step_Number).CmpRcv_D) <> "" Then
  PLC_RcvD(0) = CInt(Right$("00" + Trim(Sqdata(Step_Number).CmpRcv_D), 2))
  PLC_RcvD(1) = CInt(Left$(Trim(Sqdata(Step_Number).CmpRcv_D), 2))
  If (PLC_RcvD(0) = TmpInp(4)) And (PLC_RcvD(1) = TmpInp(5)) Then
   
   Ex4_Layout(0) = PLC_RcvD(0)
   Ex4_Layout(1) = PLC_RcvD(1)
   
   PLC_SndRcvOK = 1
  Else
   PLC_SndRcvOK = 0
  End If
 End If
 '071201 Test(D102) to
 
 '終了処理へ
 GoTo EXXD
 
 '2007.09.18
 '４ケタの内、下２ケタのみ使用する
 'PlcInp.StationNo = CInt(Val("&H" + Plc_Ack.Ana_RcvData.RcvD(1)))
 '2007.09.18
 
EXXD:
 '戻り値の設定
 PlcComInp_Omron = Xer
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers_PlcComInp_Omron:
 Xer = False
 Resume Next

End Function
Private Function PlcComOut_Omron() As Boolean
'*************************************************
'機能説明：シーケンサ出力処理（オムロン）
'種類　　：関数
'引数　　：無
'戻り値　：True→正常　False→異常
'*************************************************

'*************************************************
'function illustration：PLC output process(OMRON)
'type　　             ：function
'parameter            ：nothing
'return　             ：true:normality,false:abnormality
'*************************************************

Dim Xer As Boolean
Dim i As Integer
Dim BpGs As Integer
Dim BpLq As Integer
Dim StepJp As Integer
Dim TmpOut(4) As Integer
'Dim PwFlg As Integer
Dim Snd_D_Para As Integer

'071201
Dim Parallel_Send(1) As String
 
 '戻り値の初期設定
 Xer = False
 'エラー処理の設定
 On Error GoTo Ers_PlcComOut_Omron
 'シーケンサへの出力処理
 Erase Plc_Snd.SndD
 '変数の初期化
 For i = 0 To 3
  TmpOut(i) = 0
 Next i
 
 For i = 0 To 1
  Parallel_Send(i) = "0000"
 Next i
 
 '情報の設定
 'PIO出力
 'BpGs = CInt(Val(SqData(Step_Number).BP_GS))
 'BpLq = CInt(Val(SqData(Step_Number).BP_LQ))
 'StepJp = CInt(Val(SqData(Step_Number).StepSW_JP))
 'PwFlg = CInt(Val(SqData(Step_Number).Vlt_FL))
 'TmpOut(0) = CInt(Val(ModelBaseDB.PT)) '検査ﾊﾟﾀｰﾝ
 'TmpOut(3) = TmpOut(3) Or (&H2 * CByte(BpGs))
 'TmpOut(3) = TmpOut(3) Or (&H4 * CByte(BpLq))
 'TmpOut(3) = TmpOut(3) Or (&H20 * 1)
 'TmpOut(3) = TmpOut(3) Or (&H2 * CByte(BpGs))
 Plc_Snd.Command = "WD"
 Plc_Snd.StartAddress = OmronDmWriteStartAdr
 Plc_Snd.SndD(1) = Right$("00" & Trim(Hex$(TmpOut(1))), 2) + Right$("00" & Trim(Hex$(TmpOut(0))), 2)
 Plc_Snd.SndD(2) = Right$("00" & Trim(Hex$(TmpOut(3))), 2) + Right$("00" & Trim(Hex$(TmpOut(2))), 2)
 
 '070908 PLC output(0120,0121,0122,0123) for pararel
 'Plc_Snd.SndD(3) = "0000"
 'Snd_D_Para = 0
 
 'For i = 0 To 15
 ' If CInt(PLCOutForSequence(i)) > 0 Then
 '  PLCOutForSequence(i) = "01"
 ' Else
 '  PLCOutForSequence(i) = "00"
 ' End If
  
 ' Snd_D_Para = Snd_D_Para + (CInt(PLCOutForSequence(i)) * 2 ^ i)
 'Next i
 
 'Plc_Snd.SndD(3) = IIf(PlcInp.DoTest, Right$("0000" + Hex(Snd_D_Para), 4), "0000")
 
 'parallel program(output)
 '071201 Test(D82) from
 If ModelBaseDB.ChekerFlg = 2 Then
  If Step_Number <> 0 Then
   If Sqdata(Step_Number).SND_MD = "TP" And Trim(Sqdata(Step_Number).Snd_D) <> "" Then
    Parallel_Send(0) = IIf(PlcInp.DoTest, Right$("00" + Trim(Sqdata(Step_Number).Snd_D), 2), "00")
    Parallel_Send(1) = IIf(PlcInp.DoTest, Left$(Trim(Sqdata(Step_Number).Snd_D), 2), "00")
  
    If Sqdata(Step_Number).CmpRcv_MD = "" Then
     PLC_SndRcvOK = 1
    End If
   Else
    'For i = Step_Number - 1 To 1 Step -1
    ' If Sqdata(Step_Number).SND_MD = "TP" And Trim(Sqdata(Step_Number).Snd_D) <> "" Then
    '  Parallel_Send(0) = IIf(PlcInp.DoTest, Right$("00" + (Sqdata(i).Snd_D), 2), "00")
    '  Parallel_Send(1) = IIf(PlcInp.DoTest, Left$("00" + (Sqdata(i).Snd_D), 2), "00")
    '  Exit For
    ' End If
    'Next i
    '2007.12.10
    Parallel_Send(0) = Para_SendOLD(0)
    Parallel_Send(1) = Para_SendOLD(1)
    '2007.12.10
    If i = 1 Then
     Parallel_Send(0) = "00"
     Parallel_Send(1) = "00"
    End If
   End If
  Else
   Parallel_Send(0) = "00"
   Parallel_Send(1) = "00"
  End If
 Else
  Parallel_Send(0) = "00"
  Parallel_Send(1) = "00"
 End If
 
 Plc_Snd.SndD(3) = IIf(PlcInp.DoTest, Parallel_Send(1) + Parallel_Send(0), "0000")
 
 '2007.12.10
 Para_SendOLD(0) = Parallel_Send(0)
 Para_SendOLD(1) = Parallel_Send(1)
 '2007.12.10
 '071201 Test(D82) to
 
 '2007.09.20
 Plc_Snd.SndD(4) = IIf(PlcInp.DoTest, Right$("0000" + Hex$(PlcOut.BuzzReq), 4), "0000")
 'Plc_Snd.SndD(4) = "0000"
 '2007.09.20
 
 Plc_Snd.SndD(5) = "0000"
 Plc_Snd.SndD(6) = IIf(((ModelBaseDB.ChekerFlg = 2) And (PlcInp.DoTest = True)), RelayToPLC, "0000")
 Plc_Snd.SndD(7) = IIf(Sky63ComReq, Format$(Sky63_Ack.Data_Snd, ">"), "0000")
 Plc_Snd.SndD(8) = IIf(PlcInp.DoTest, Format$(PlcOut.PwOnOff, "0000"), "0000")
 Plc_Snd.SndD(9) = IIf(PlcInp.ReadySW, Format$(ModelBaseDB.ByPassSel, "0000"), "0000")
 Plc_Snd.SndD(10) = IIf(PlcInp.ReadySW, Format$(ModelBaseDB.ChekerFlg, "0000"), "0000")
 
 '2007.09.16
 'Plc_Snd.SndD(11) = IIf(PlcInp.DoTest, Format$(BpLq, "0000"), "0000")
 'Plc_Snd.SndD(12) = IIf(PlcInp.DoTest, Format$(BpGs, "0000"), "0000")
 Plc_Snd.SndD(11) = IIf(PlcInp.DoTest And PlcOut.BpLeq, "0001", "0000")
 Plc_Snd.SndD(12) = IIf(PlcInp.DoTest And PlcOut.BpGas, "0001", "0000")
 '2007.09.16
 
 Plc_Snd.SndD(13) = IIf(PlcInp.ReadySW, Format$(ModelBaseDB.UsefulAVR, "0000"), "0000")
 Plc_Snd.SndD(14) = IIf(PlcInp.ReadySW, Format$(ModelBaseDB.VoltFlg, "0000"), "0000")
 Plc_Snd.SndD(15) = IIf(PlcInp.ReadySW, Format$(ModelBaseDB.PowerLine, "0000"), "0000")
 Plc_Snd.SndD(16) = IIf(PlcInp.ReadySW, Format$(ModelBaseDB.Freq, "0000"), "0000")
 Plc_Snd.SndD(17) = IIf(PlcInp.ReadySW, Format$(ModelBaseDB.Phase, "0000"), "0000")
 
 
 'Plc_Snd.SndD(18) = IIf(PlcInp.ReadySW, Format$(ModelBaseDB.PT, "0000"), "0000")
 If ModelBaseDB.PT = "" Then
  Plc_Snd.SndD(18) = IIf(PlcInp.ReadySW, "0000", "0000")
 Else
  Plc_Snd.SndD(18) = IIf(PlcInp.ReadySW, "0001", "0000")
 End If
 
 Plc_Snd.SndD(19) = IIf(PlcInp.DoTest, Format$(RtEnd, "0000"), "0000")
 
 '2007.09.18
 'Plc_Snd.SndD(20) = IIf(PlcInp.DoTest, Format$(StepJp, "0000"), "0000")
 Plc_Snd.SndD(20) = IIf(PlcInp.DoTest, Format$(PlcOut.StepReq, "0000"), "0000")
 PLC_STEP_InitF = 1
 '2007.09.18
 
 'パソコン動作フラグ
 'Plc_Snd.SndD(3) = "0001"
 '書込ﾃﾞｰﾀの設定終了は、空白４文字とする
 Plc_Snd.SndD(21) = Space(4)
 '受信ﾀｲﾑｱｳﾄ時間の設定要求（単発）
 PLC_Com.PLC_TimerResetReq = True
 Do
  DoEvents
  Plc_Ack = PLC_Com.Plc_Pc_ComMain_Omron(Plc_Snd)
 Loop Until ((Plc_Ack.ErrCode = 0) Or (PLC_Com.PLC_RcvWaitTimer = 0))
 '送信要求ﾌﾗｸﾞのﾘｾｯﾄ
 RelaySndReq = False

EXXD:
 '戻り値の設定
 PlcComOut_Omron = Xer
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers_PlcComOut_Omron:
 Xer = False
 Resume Next

End Function
Public Function Plc_Pc_Initilize() As Boolean
'*************************************************
'機能説明：パソコン～ＰＬＣ間の送信モードの初期化
'種類　　：関数
'引数　　：無
'戻り値　：初期化処理の結果　True→完了　False→異常
'*************************************************

'*************************************************
'function illustration：PLC communication initialize
'type　　             ：function
'parameter            ：nothing
'return　             ：true:normality,false:abnormality
'*************************************************
Dim Xer As Boolean

 '戻り値の初期設定
 Xer = True
 'エラー処理の設定
 On Error GoTo Ers_Plc_Pc_Initilize
 '
 Select Case Plc_UsefulFlg
  Case 1
   DoSndRcv = True
   '送信処理
   Do
    DoEvents
    PLC_Com.PLC_TimerResetReq = True
    
    '2007.09.14
    Plc_Snd.Command = "SC"
    Plc_Snd.SndD(0) = "02"
    Plc_Snd.SndD(1) = "    "
    
    'Plc_Snd.Command = "SC"
    'Plc_Snd.SndD(0) = "02  "
    'Plc_Snd.SndD(1) = "    "
    '2007.09.14
    
    Plc_Ack = PLC_Com.Plc_Pc_ComMain_Omron(Plc_Snd)
   Loop Until (Plc_Ack.ErrCode = 0)
   DoSndRcv = False
  Case 2
   DoSndRcv = True
   Do
    DoEvents
    PLC_Com.PLC_TimerResetReq = True
    Plc_Snd.Command = "EWR"
    Plc_Ack = PLC_Com.Plc_Pc_ComMain_Sharp(Plc_Snd)
   Loop Until (Plc_Ack.ErrCode = 0)
   DoSndRcv = False
  Case Else
   '特に何もしない
 End Select
 '戻り値の設定
 Plc_Pc_Initilize = Xer
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers_Plc_Pc_Initilize:
 Xer = False
 Resume Next

End Function
Private Function PlcComInp_Sharp() As Boolean
'*************************************************
'機能説明：シーケンサ入力処理(シャープ）
'種類　　：関数
'引数　　：無
'戻り値　：True→正常　False→異常
'*************************************************

'*************************************************
'function illustration：PLC input process(SHARP)
'type　　             ：function
'parameter            ：nothing
'return　             ：true:normality,false:abnormality
'*************************************************
Dim RcvTmp As Plc_RcvFormat
Dim i As Integer
Dim AdTmp As Long
Dim Xer As Boolean
Dim FuncKey As Boolean
Dim FuncChansel As Boolean
Dim Tmp1 As String
Dim Tmp2 As String
'Dim TmpInp(4) As Integer
'Dim TmpInp(6) As Integer
'Dim TmpInp(7) As Integer
'Dim TmpInp(9) As Integer
'Dim TmpInp(10) As Integer

'071201
Dim TmpInp(12) As Integer
Dim PLC_RcvD(1) As Integer

 '戻り値の初期設定
 Xer = True
 'エラー処理の設定
 On Error GoTo Ers_PlcComInp_Sharp
 'シーケンサからの入力処理
 Erase Plc_Snd.SndD
 Plc_Snd.Command = "MRG"
 Plc_Snd.StartAddress = SharpDmReadStartAdr
 Plc_Snd.EndAddress = SharpDmReadEndAdr
 Do
  DoEvents
  '受信ﾀｲﾑｱｳﾄ時間の設定要求（単発）
  PLC_Com.PLC_TimerResetReq = True
  Plc_Ack = PLC_Com.Plc_Pc_ComMain_Sharp(Plc_Snd)
 Loop Until ((Plc_Ack.ErrCode = 0)) 'Or (PLC_Com.PLC_RcvWaitTimer = 0))
 'PIO入力の読込
 If (Plc_UsefulFlg = 2) And (Plc_Ack.ErrCode = 0) Then
  TmpInp(0) = CLng(Val("&H" + Plc_Ack.Ana_RcvData.RcvD(0)))
  TmpInp(1) = CLng(Val("&H" + Plc_Ack.Ana_RcvData.RcvD(1)))
  TmpInp(2) = CLng(Val("&H" + Plc_Ack.Ana_RcvData.RcvD(2)))
  TmpInp(3) = CLng(Val("&H" + Plc_Ack.Ana_RcvData.RcvD(3)))
  TmpInp(4) = CLng(Val("&H" + Plc_Ack.Ana_RcvData.RcvD(4)))
  TmpInp(5) = CLng(Val("&H" + Plc_Ack.Ana_RcvData.RcvD(5)))
  TmpInp(6) = CLng(Val("&H" + Plc_Ack.Ana_RcvData.RcvD(6)))
  TmpInp(7) = CLng(Val("&H" + Plc_Ack.Ana_RcvData.RcvD(7)))
  TmpInp(8) = CLng(Val("&H" + Plc_Ack.Ana_RcvData.RcvD(8)))
  TmpInp(9) = CLng(Val("&H" + Plc_Ack.Ana_RcvData.RcvD(9)))
  TmpInp(10) = CLng(Val("&H" + Plc_Ack.Ana_RcvData.RcvD(10)))
  '071201
  TmpInp(11) = CLng(Val("&H" + Plc_Ack.Ana_RcvData.RcvD(11)))
  TmpInp(12) = CLng(Val("&H" + Plc_Ack.Ana_RcvData.RcvD(12)))
  'PLC入力情報の解析
  'PlcInp.ReadySW = IIf((TmpInp(ReadySwAdr) And ReadySwMask) > 0, True, False) '運転準備
  'PlcInp.DoTest = IIf((TmpInp(DoTestAdr) And DoTestMask) > 0, True, False) '運転中
  PlcInp.ReadySW = IIf((TmpInp(ReadySwAdr)) > 0, True, False)  '運転準備
  PlcInp.DoTest = IIf((TmpInp(DoTestAdr)) > 0, True, False) '運転中
  'TmpSW = IIf((TmpInp(StepSwAdr) And StepSwMask) > 0, True, False)  'ｽﾃｯﾌﾟSW
  
  'PlcInp.StepSW = IIf((TmpInp(StepSwAdr) And StepSwMask) > 0, True, False)  'ｽﾃｯﾌﾟSW
  'PlcInp.HzSW = IIf((TmpInp(HzSwAdr) And HzSwMask) > 0, 50, 60)          '周波数SW
  'PlcInp.RtJudgeNG = IIf((TmpInp(RtJudgeNGAdr) And RtJudgeNGMask) > 0, True, False) '異常信号
  'PlcInp.FanOK = IIf((TmpInp(FanOKAdr) And FanOKMask) > 0, 2, 0)  'ファン風量センサー
  
  PlcInp.StepSW = IIf((TmpInp(StepSwAdr)) > 0, True, False)  'ｽﾃｯﾌﾟSW
  PlcInp.HzSW = IIf((TmpInp(HzSwAdr) And HzSwMask) > 0, 50, 60)          '周波数SW
  PlcInp.RtJudgeNG = IIf((TmpInp(RtJudgeNGAdr)) > 0, True, False) '異常信号
  PlcInp.FanOK = IIf((TmpInp(FanOKAdr) And FanOKMask) > 0, 2, 0)  'ファン風量センサー
  PlcInp.TRANSOK = IIf((TmpInp(TRANSAdr) And TRANSMask) > 0, 1, 0)   '伝送確立ＯＫ
  
  '050531 磁気センサー追加
  PlcInp.MGSOn = IIf((TmpInp(MagnetAdr) And MagnetMask) > 0, 1, 0)
  
  '050716 ストッパーインターロック追加
  PlcInp.StpLock = IIf((TmpInp(StpLockAdr) And StpLockMask) > 0, 1, 0)
  
  '070627 追加
  Dim Hz50Buf As Integer
  Dim Hz60Buf As Integer
  
  Hz50Buf = IIf((TmpInp(Hz50Adr) And Hz50Mask) > 0, 1, 0)
  Hz60Buf = IIf((TmpInp(Hz60Adr) And Hz60Mask) > 0, 1, 0)
  
  If Hz50Buf <> 0 Or Hz60Buf <> 0 Then
   Hz_KeyInp_F = 0
   PlcInp.Hz50 = Hz50Buf
   PlcInp.Hz60 = Hz60Buf
  Else
   Hz_KeyInp_F = 1
  End If
  
  '050729 ５０Hz／６０Hz選択追加
  'PlcInp.Hz50 = IIf((TmpInp(Hz50Adr) And Hz50Mask) > 0, 1, 0)
  'PlcInp.Hz60 = IIf((TmpInp(Hz60Adr) And Hz60Mask) > 0, 1, 0)
  
  'PlcInp.StepSW = IIf((TmpInp(StepSwAdr)) > 0, True, False)  'ｽﾃｯﾌﾟSW
  'PlcInp.HzSW = IIf((TmpInp(HzSwAdr) And HzSwMask) > 0, 50, 60)          '周波数SW
  'PlcInp.RtJudgeNG = IIf((TmpInp(RtJudgeNGAdr)) > 0, True, False) '異常信号
  'オプションメニューへの切り替え
  'FuncChansel = IIf((TmpInp(1) And &H40) > 0, True, False)
  'FuncKey = IIf((TmpInp(1) And &H80) > 0, True, False)  'ﾌｧﾝｸｼｮﾝｷｰ
 
  '20070822 配管治具チェック結果の追加
  PlcInp.ChkJig = IIf((TmpInp(ChkJigAdr) And ChkJigMask) > 0, (TmpInp(ChkJigAdr) And ChkJigMask), 0)

 End If
 '63ﾁｪｯｶｰ使用時の確認
 If (Sky63ComReq = True) Then
  '受信ﾃﾞｰﾀ
  Sky63_Ack.Data_Rcv = Plc_Ack.Ana_RcvData.RcvD(6)
  '送信完了データ
  Sky63_SndFin.OPCode = Plc_Ack.Ana_RcvData.RcvD(5)
  Sky63_SndFin.OPRand = Plc_Ack.Ana_RcvData.RcvD(6)
 Else
  '受信ﾃﾞｰﾀ
  Sky63_Ack.Data_Rcv = Space(4)
  '送信完了データ
  Sky63_SndFin.OPCode = Space(2)
  Sky63_SndFin.OPRand = Space(2)
 End If
 'ｽﾃｰｼｮﾝ番号
 PlcInp.StationNo = CInt(Val("&H" + Plc_Ack.Ana_RcvData.RcvD(7)))

'070524 50/60Hzを旗入力後変更禁止にする
 If ReadyFlg = True Then
  If PlcInp.Hz50 = 0 And Hz_Back = 50 Then
   Hz_NG = 1
  ElseIf PlcInp.Hz60 = 0 And Hz_Back = 60 Then
   Hz_NG = 1
  End If
 Else
  If PlcInp.Hz50 = 1 And PlcInp.Hz60 = 0 Then
   Hz_Back = 50
  ElseIf PlcInp.Hz60 = 1 And PlcInp.Hz50 = 0 Then
   Hz_Back = 60
  Else
   Hz_Back = 0
  End If
 End If

 'parallel program(input)
 '071201 Test(19013,19014) from
 If Sqdata(Step_Number).SND_MD = "RP" And Trim(Sqdata(Step_Number).CmpRcv_D) <> "" Then
  PLC_RcvD(0) = CInt(Right$("00" + Trim(Sqdata(Step_Number).CmpRcv_D), 2))
  PLC_RcvD(1) = CInt(Left$(Trim(Sqdata(Step_Number).CmpRcv_D), 2))
  If (PLC_RcvD(0) = TmpInp(11)) And (PLC_RcvD(1) = TmpInp(12)) Then
 
   Ex4_Layout(0) = PLC_RcvD(0)
   Ex4_Layout(1) = PLC_RcvD(1)
   
   PLC_SndRcvOK = 1
  Else
   PLC_SndRcvOK = 0
  End If
 End If
 '071201 Test(19013,19014) to

EXXD:
 '戻り値の設定
 PlcComInp_Sharp = Xer
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers_PlcComInp_Sharp:
 Xer = False
 Resume Next

End Function
Private Function PlcComOut_Sharp() As Boolean
'*************************************************
'機能説明：シーケンサ出力処理（シャープ）
'種類　　：関数
'引数　　：無
'戻り値　：True→正常　False→異常
'*************************************************

'*************************************************
'function illustration：PLC output process(SHARP)
'type　　             ：function
'parameter            ：nothing
'return　             ：true:normality,false:abnormality
'*************************************************
Dim Xer As Boolean
Dim i As Integer
'Dim PT As Integer
Dim PT As String
Dim BpGs As Integer
Dim BpLq As Integer
Dim StepJp As Integer
'Dim PwFlg As Integer
Dim TmpOut(4) As Integer

'071201
Dim Parallel_Send(1) As String
 
 '戻り値の初期設定
 Xer = False
 'エラー処理の設定
 On Error GoTo Ers_PlcComOut_Sharp
 'シーケンサへの出力処理
 Erase Plc_Snd.SndD
 '
 Xer = PLC_Com.DividerForPLC(Plc_Snd.SndD, String(256, "0"), 2)
 '変数の初期化
 For i = 0 To 3
  TmpOut(i) = 0
 Next i
 
 '情報の設定
 'PIO出力
 PT = ModelBaseDB.PT '検査ﾊﾟﾀｰﾝ
 'BpGs = CInt(Val(SqData(Step_Number).BP_GS))
 'BpLq = CInt(Val(SqData(Step_Number).BP_LQ))
 'StepJp = CInt(Val(SqData(Step_Number).StepSW_JP))
 'PwFlg = CInt(Val(SqData(Step_Number).Vlt_FL))
 'TmpOut(3) = TmpOut(3) Or (&H2 * CByte(BpGs))
 'TmpOut(3) = TmpOut(3) Or (&H4 * CByte(BpLq))
 'TmpOut(3) = TmpOut(3) Or (&H20 * 1)
 'TmpOut(3) = TmpOut(3) Or (&H2 * CByte(BpGs))
 Plc_Snd.Command = "WRG"
 Plc_Snd.StartAddress = SharpDmWriteStartAdr
 Plc_Snd.EndAddress = SharpDmWriteEndAdr
 Plc_Snd.SndD(1) = Right$("00" & Trim(Hex$(TmpOut(0))), 2)
 Plc_Snd.SndD(2) = Right$("00" & Trim(Hex$(TmpOut(1))), 2)
 Plc_Snd.SndD(3) = Right$("00" & Trim(Hex$(TmpOut(2))), 2)
 Plc_Snd.SndD(4) = Right$("00" & Trim(Hex$(TmpOut(3))), 2)
 Plc_Snd.SndD(5) = "00"
 Plc_Snd.SndD(6) = IIf(((PlcOut.CheckerSel = 2) And (PlcInp.DoTest = True)), Left$(RelayToPLC, 2), "00")
 Plc_Snd.SndD(7) = IIf(((PlcOut.CheckerSel = 2) And (PlcInp.DoTest = True)), Right$(RelayToPLC, 2), "00")
 Plc_Snd.SndD(8) = IIf(Sky63ComReq, Format$(Sky63_Ack.Ana_SndData.OPCode, ">"), "00")
 Plc_Snd.SndD(9) = IIf(Sky63ComReq, Format$(Sky63_Ack.Ana_SndData.OPRand, ">"), "00")
 Plc_Snd.SndD(10) = IIf(PlcInp.DoTest, Right$("00" + Hex$(PlcOut.PwOnOff), 2), "00")
 Plc_Snd.SndD(11) = IIf(PlcInp.ReadySW, Right$("00" + Hex$(PlcOut.BpSel), 2), "00")
 Plc_Snd.SndD(12) = IIf(PlcInp.ReadySW, Right$("00" + Hex$(PlcOut.CheckerSel), 2), "00")
 Plc_Snd.SndD(13) = IIf(PlcInp.DoTest And PlcOut.BpGas, "01", "00")
 Plc_Snd.SndD(14) = IIf(PlcInp.DoTest And PlcOut.BpLeq, "01", "00")
 'Plc_Snd.SndD(13) = IIf(PlcInp.DoTest And PlcOut.BpLeq, "01", "00")
 'Plc_Snd.SndD(14) = IIf(PlcInp.DoTest And PlcOut.BpGas, "01", "00")
 Plc_Snd.SndD(15) = IIf(PlcInp.ReadySW And PlcOut.UseAVR, "01", "00")
 Plc_Snd.SndD(16) = IIf(PlcInp.ReadySW, Right$("00" + Hex$(PlcOut.VoltSel), 2), "00")
 Plc_Snd.SndD(17) = IIf(PlcInp.ReadySW, Right$("00" + Hex$(PlcOut.PwJigSel), 2), "00")
 Plc_Snd.SndD(18) = IIf(PlcInp.ReadySW, Right$("00" + Hex$(PlcOut.HzSel), 2), "00")
 Plc_Snd.SndD(19) = IIf(PlcInp.ReadySW, Right$("00" + Hex$(PlcOut.Phase), 2), "00")
 'Plc_Snd.SndD(20) = IIf((PlcInp.ReadySW) And (PT > 0), "01", "00")
 Plc_Snd.SndD(20) = IIf((PlcInp.ReadySW) And (Trim(PT) <> ""), "01", "00")
 Plc_Snd.SndD(21) = IIf(PlcInp.DoTest, Right$("00" + Hex$(RtEnd), 2), "00")
 Plc_Snd.SndD(22) = IIf(PlcInp.DoTest, Right$("00" + Hex$(PlcOut.StepReq), 2), "00")
 
 PLC_STEP_InitF = 1

 'パソコン動作フラグ
 Plc_Snd.SndD(23) = "01"
 'ブザー要求
 Plc_Snd.SndD(24) = IIf(PlcInp.DoTest, Right$("00" + Hex$(PlcOut.BuzzReq), 2), "00")
 '旗読込完了フラグ(19130)
 Plc_Snd.SndD(25) = IIf(PlcInp.ReadySW, Right$("00" + Hex$(PlcOut.HataReadOK), 2), "00")
 
 If Hata_ResetF = 1 Then
  Plc_Snd.SndD(25) = "00"
  Hata_ResetF = 0
 End If
 
 '配管チェック治具(19131,19132)
 Plc_Snd.SndD(26) = IIf(PlcInp.ReadySW, Right$("00" + Hex(PlcOut.ChkJig1), 2), "00")
 Plc_Snd.SndD(27) = IIf(PlcInp.ReadySW, Right$("00" + Hex(PlcOut.ChkJig2), 2), "00")
 'ファン数(19133)
 Plc_Snd.SndD(28) = IIf(PlcInp.ReadySW, Right$("00" + Hex(PlcOut.FanNum), 2), "00")
 '室内／室外フラグ(19134)
 Plc_Snd.SndD(29) = IIf(PlcInp.ReadySW, Right$("00" + Hex(PlcOut.InOut), 2), "00")
 
 '伝送確立(19135)
 Plc_Snd.SndD(30) = IIf(PlcInp.ReadySW, Right$("00" + Hex(PlcOut.TRANS), 2), "00")
 
 '伝送確立使用チェッカー(19136)
 Plc_Snd.SndD(31) = IIf(PlcInp.ReadySW, Right$("00" + Hex(PlcOut.TransChecker), 2), "00")
 
 'ＥＸ４チェッカー６線用強制停止(19137)
 Plc_Snd.SndD(32) = IIf(PlcInp.ReadySW, Right$("00" + Hex(PlcOut.FST), 2), "00")
 
 'ストッパー上昇、下降(19140)
 Plc_Snd.SndD(33) = IIf(PlcInp.ReadySW, Right$("00" + Hex(PlcOut.RefCharge), 2), "00")
 
 'ストッパー強制下降(19141)
 Plc_Snd.SndD(34) = IIf(PlcInp.ReadySW, Right$("00" + Hex(PlcOut.StopperDown), 2), "00")
 
 '070517 シーケンサー入出力変数追加
 'PLC出力(19142,19143,19144,19145)
 Plc_Snd.SndD(35) = IIf(PlcInp.DoTest, Right$("00" + (PLCOutForSequence(0)), 2), "00")
 Plc_Snd.SndD(36) = IIf(PlcInp.DoTest, Right$("00" + (PLCOutForSequence(1)), 2), "00")
 Plc_Snd.SndD(37) = IIf(PlcInp.DoTest, Right$("00" + (PLCOutForSequence(2)), 2), "00")
 Plc_Snd.SndD(38) = IIf(PlcInp.DoTest, Right$("00" + (PLCOutForSequence(3)), 2), "00")
 
 'parallel program(output)
 '071201 Test(19146,19147) from
 If ModelBaseDB.ChekerFlg = 2 Then
  If Step_Number <> 0 Then
   If Sqdata(Step_Number).SND_MD = "TP" And Trim(Sqdata(Step_Number).Snd_D) <> "" Then
    Parallel_Send(0) = IIf(PlcInp.DoTest, Right$("00" + Trim(Sqdata(Step_Number).Snd_D), 2), "00")
    Parallel_Send(1) = IIf(PlcInp.DoTest, Left$(Trim(Sqdata(Step_Number).Snd_D), 2), "00")
  
    If Sqdata(Step_Number).CmpRcv_MD = "" Then
     PLC_SndRcvOK = 1
    End If
   Else
    'For i = Step_Number - 1 To 1 Step -1
    ' If Sqdata(Step_Number).SND_MD = "TP" And Trim(Sqdata(Step_Number).Snd_D) <> "" Then
    '  Parallel_Send(0) = IIf(PlcInp.DoTest, Right$("00" + (Sqdata(i).Snd_D), 2), "00")
    '  Parallel_Send(1) = IIf(PlcInp.DoTest, Left$("00" + (Sqdata(i).Snd_D), 2), "00")
    '  Exit For
    ' End If
    'Next i
    '2007.12.10
    Parallel_Send(0) = Para_SendOLD(0)
    Parallel_Send(1) = Para_SendOLD(1)
    '2007.12.10
    If i = 1 Then
     Parallel_Send(0) = "00"
     Parallel_Send(1) = "00"
    End If
   End If
  Else
   Parallel_Send(0) = "00"
   Parallel_Send(1) = "00"
  End If
 Else
  Parallel_Send(0) = "00"
  Parallel_Send(1) = "00"
 End If
 
 Plc_Snd.SndD(39) = IIf(PlcInp.DoTest, Parallel_Send(0), "00")
 Plc_Snd.SndD(40) = IIf(PlcInp.DoTest, Left$("00" + Parallel_Send(1), 2), "00")
 
 '2007.12.10
 Para_SendOLD(0) = Parallel_Send(0)
 Para_SendOLD(1) = Parallel_Send(1)
 '2007.12.10
 '071201 Test(19146,19147) to
 
 '書込ﾃﾞｰﾀの設定終了は、空白４文字とする
 Plc_Snd.SndD(65) = Space(2)
 Do
  '受信ﾀｲﾑｱｳﾄ時間の設定要求（単発）
  PLC_Com.PLC_TimerResetReq = True
  DoEvents
  Plc_Ack = PLC_Com.Plc_Pc_ComMain_Sharp(Plc_Snd)
 Loop Until ((Plc_Ack.ErrCode = 0)) 'Or (PLC_Com.PLC_RcvWaitTimer = 0))
 '送信要求ﾌﾗｸﾞのﾘｾｯﾄ
 RelaySndReq = False

EXXD:
 '戻り値の設定
 PlcComOut_Sharp = Xer
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers_PlcComOut_Sharp:
 Xer = False
 Resume Next

End Function

