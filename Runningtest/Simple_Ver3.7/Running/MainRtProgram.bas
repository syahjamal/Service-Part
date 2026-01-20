Attribute VB_Name = "MainRtProgram"
Option Explicit

Option Base 0

'製品情報
'answer from product
Public Type OpcAckInf
  ErrCode As Integer      'ｴﾗｰｺｰﾄﾞ
  KeyWordOfErr As String  'ｴﾗｰｺｰﾄﾞ種別
  Ta As Single            '外気温度
  Tb(1 To 2) As Single    '熱交温度
  Tdi As Single           '吐出管温度(INV)
  Tds(1 To 2) As Single   '吐出管温度(STD)
  Tg(1 To 3) As Single    'ｶﾞｽ管温度
  Tl(1 To 3) As Single    '液管温度
  Tsh As Single           '過冷却熱交
  Ts As Single            '吸入管温度
  To As Single            '均油管温度
  Tc(1 To 2) As Single    '高圧側飽和温度
  Te As Single            '低圧側飽和温度
  Tm As Single            '液管高圧側飽和温度
  CT(1 To 2) As Single
  InvCT As Single
  
  '2007.09.18
  InvCT2 As Single
  '2007.09.18
  
  InvHz As Single
  FanRpm(1 To 2) As Integer
  FanDrvChk As Integer
  Hp(1 To 2) As Single
  Lp As Single
  MiconVer As String * 4
  DipSW As String * 4
  SwBoxID As String * 2
  CmpEEP1 As String * 2
  CmpEEP2 As String * 2
  CmpEEP3 As String * 2
  CmpEEP4 As String * 2
  CmpEEP5 As String * 2
  WPS As Boolean
  FlowVol(1 To 2) As Single '開口部の開度(1:流量 2:長さ)
  EIS As Single '熱交入口温度(室内機側)
  EOS As Single '熱交出口温度(室内機側)
  SS As Single  '吹き出し温度(室内機側)
  RS As Single  '吸い込み温度(室内機側)
  DSS As Single '吹き出し温度(室内機側：ﾚｺｰﾀﾞ用)
  DRS As Single '吸い込み温度(室内機側：ﾚｺｰﾀﾞ用)
  Voltage(1 To 2) As Single
  NorPhase As Boolean
  EF(1 To 2) As Single
  CF As Single
  SoftVer As String
  HpConstMode As Boolean
  M52C(1 To 3) As Boolean
  M20S As Boolean
  CH(1 To 3) As Boolean
  SV(1 To 12) As Boolean
  EV(1 To 3) As Single
  SMV As Single
  SV_ISV As Boolean
  SV_HSV As Boolean
  SV_LSV As Boolean
  SV_CF As Boolean
  SV_EFH As Boolean
  SV_EFL As Boolean
  S_PTI_StepNo As Byte
  S_PTI_End As Boolean
  Rec_Rs_Ss As Integer
  SetKey As Boolean
  SelectKey As Boolean
  UpKey As Boolean
  DownKey As Boolean
  EnterKey As Boolean
  CfKey As Boolean
  ChartKey As Boolean
  GSetkey As Boolean
  ManualDefrostKey As Boolean
  UnitOnOffKey As Boolean
  S_PTI_P061HPT As Single  'HPSﾁｪｯｸ(作動圧力)
  S_PTI_P062HPT As Single  'HPSﾁｪｯｸ(復帰圧力)
  S_PTI_P161CT1 As Single
  S_PTI_P162CT1 As Single
  S_PTI_P18CT1 As Single
  S_PTI_P20CT1 As Single
  S_PTI_P20RS As Single
  S_PTI_P20SS As Single
  S_PTI_P22RS As Single
  S_PTI_P22SS As Single
  S_PTI_P24CT1 As Single
  S_PTI_P26RS As Single
  S_PTI_P26SS As Single
  S_PTI_P28RS As Single
  S_PTI_P28SS As Single
  S_PTI_P301HPT As Single
  S_PTI_P302HPT As Single
  S_PTI_P321HPT As Single
  S_PTI_P322HPT As Single
  SetYear As String * 2
  SetMonth As String * 2
  SetDay As String * 2
  SetHour As String * 2
  SetMinute As String * 2
  SetSecond As String * 2
End Type
'
Public Type SqDataTbl_Layout
 PowerCh As Integer
 CurrentCh As Integer
 BypassCh As Integer
 InjCh(1 To 2) As Integer
 ClampMeterCh As Integer
 ThCh(1 To 6) As Integer
 PSCh(1 To 3) As Integer
 FanFlow As Integer
End Type
'

'Mode_Max           :検査ﾓｰﾄﾞ(最大値)
'Data_TBL_Max       :
'PLC_PC_Data_Max    :ＰＬＣとＰＣとの通信データ数
Public Const PLC_PC_Data_Max = 255
Public Const Mode_Max = 255
'
Private Const Data_TBL_Max = 255

'SysTm100           :システムタイマ
Global SysTm100(0 To 15) As Long
'DoTest             :検査状態　1:検査中
'Test_Err           :異常コード
'CheckMode          :検査項目名
'RunningNo          :シリアル番号
Public RtJudgeOK As Boolean
Public RtJudgeNG As Boolean
Public RtEnd As Integer
Public InsideSenInit As Boolean
Public Test_ErrCode As Integer
Public ErrCodeSystem As Integer
Public ReadyFlg As Boolean
Public CheckTimes As Long
Public Step_Number As Integer
Public OldModeNo As Integer
Public CheckMode As Integer
Public OpcInf As OpcAckInf
Public StartTimeSec As Long
Public Rs232cPort(1 To 8) As Object
Public OutsideSensor(0 To 100) As Single
Public SqDataTbl_Value As SqDataTbl_Layout
Public KishuRunNo As String
Public DoTestOld As Boolean
Public CheckStepGoNextFlg As Boolean
Public S_PTI_VisualChkErr As Boolean
Public DTB_TMP(200) As Single
Public Data_TBL(100) As Single

Public JudgeWC As Integer

Dim Sampling_Start As Boolean
Dim TestVoltFlgOld As String
Dim SndRcvOK As Boolean
Dim Next_Step As Integer
Dim Checker_Rcv_Data As String
Dim Checker_Snd_Data As String
Dim Old_Step_Number As Integer
Dim CompareOK As Integer
Dim SmpInterLock As Boolean
Dim StepSWEnable As Boolean
Dim RefrigerantNumber As Integer
Dim JudgeOkNg As JudgeFlg
Dim JudgeStepReq As Boolean
Dim SaveEndFlg As Boolean
Dim OpcInfRamData As ReadRamCmpDataFormat
'Dim StartTime As Date
Dim StartDate As String
Dim StartTime As String

Public HugouStr(1 To 3) As String

'2007.09.18
Public TH_Max(1 To 10) As Single
Public TH_Min(1 To 10) As Single
Public TH_Buf(1 To 10) As Single
Dim TmpStr1 As String
'2007.09.18

Public Function Main_RunningTest(ByVal CheckerSel As Integer, ByVal FanRpmReqFlg As Integer) As Boolean
'*************************************************
'機能説明：メインプログラム(シーケンス方式)
'種類　　：関数
'引数　　：無
'戻り値　：True 正常  False 異常
'*************************************************

'*************************************************
'function illustration：running test program(main)
'type　　             ：function
'parameter            ：CheckerSel,FanRpmReqFlg
'return　             ：true:normality,false:abnormality
'*************************************************

Dim Func As String, FuncTmp As String
Dim SubFunc As String
Dim Ja As Single, Jb As Single, Jc As Single
Dim JaOrignal As Single, JbOrignal As Single, JaJb As Single
Dim i As Integer, j As Integer, k As Integer
Dim TblTmp As Integer
Dim Xer As Boolean
Dim CmpTmp1(100) As String, CmpTmp2(100) As String
Dim V_AndOr As Single
Dim TmpJa As Single
Dim TmpJb As Single
Dim TmpJc As Single
Dim StepSW As Boolean
Dim EM_SndData As SqData_DBFormat
Dim SqSysStartFlg As Boolean
Dim CalcF As Boolean
Dim int1 As Integer

Dim WaitCount As Long

Dim EEPString As String
Dim HataNo As Integer

 'エラー処理の設定
 On Error GoTo Ers_Main_RunningTest

 '検査開始ボタンを押してないか、バーコードの読取(基準
 'データのセット)が完了していなければ、強制終了とする
 'When the testing beginning button is not pushed or the readout of the bar code is an incomplete end, it is assumed that it cancels.
 If (PlcInp.DoTest = False) Or (ReadyFlg = False) Then
  'various flag clear
  '検査ｽﾃｯﾌﾟのﾘｾｯﾄ
  Step_Number = 0
  Next_Step = 0
  '停止中は、各出力をﾘｾｯﾄする
  PlcOut.BpGas = 0
  PlcOut.BpLeq = 0
  PlcOut.StepReq = 0
  PlcOut.PwOnOff = 0
  PlcOut.BuzzReq = 0
  'ｽﾃｯﾌﾟ移行ﾌﾗｸﾞのﾘｾｯﾄ
  CheckStepGoNextFlg = False
  'ｻﾝﾌﾟﾘﾝｸﾞ開始ﾌﾗｸﾞのﾘｾｯﾄ
  Sampling_Start = False
  'ﾘﾚｰ制御ﾃﾞｰﾀの初期化
  RelayToPLC = "0000"
  'ｽｶｲｴｱ送信ﾃﾞｰﾀの初期化
  Sky63_Ack.Data_Snd = "8201"
  Sky63_Ack.Ana_SndData.OPCode = "82"
  Sky63_Ack.Ana_SndData.OPRand = "01"
  '63ﾁｪｯｶｰ通信処理要求
  Sky63ComReq = False
  'デバック画面の保持
  Xer = SqDebugStatusDisp(OpcInf, "", "", "", 5)
  '製品情報の初期化ﾌﾗｸﾞを未完了にする。
  InsideSenInit = False
  '合否判定要求
  JudgeStepReq = False
  
  For i = 0 To 100
   OutsideSensor(i) = 0
  Next i
  
  For i = 0 To 100
   Data_TBL(i) = 0
  Next i
  
  For i = 0 To 200
   DTB_TMP(i) = 0
  Next i
  
  'For i = 1 To 3
  ' DispJa(i) = 0
  ' DispJb(i) = 0
  ' DispJc(i) = 0
  ' HugouStr(i) = "="
  'Next i
  
  Sky63_SndCounter = 0
  
  Sky63_ThSndMode = 1
  
  Form_TM.TmSky63Rcv.Enabled = False
  
  If RtJudgeOK = True And RtJudgeNG = False And RtEnd = 1 Then
   RunningTestForm.Lbl_Mode.Caption = ""
  'RunningTestForm.Lbl_Err.Caption = ""
   For i = 1 To 3
    DispJa(i) = 0
    DispJb(i) = 0
    DispJc(i) = 0
    HugouStr(i) = "="
   Next i
  End If
  
  If RtJudgeNG = True Then
   KensaNG = 1
  End If
  
  'SMPLOG_COUNTER = 1

  'For i = 1 To 300
  ' SMPLOG_STEP(i) = ""
  ' SMPLOG_MODE(i) = ""
   
  ' For j = 1 To 32
  '  SMPLOG_AD(j, i) = ""
  ' Next j
   
  ' SMPLOG_RCV(i) = ""
   
  ' For j = 1 To 200
  '  SMPLOG_VAR(j, i) = ""
  ' Next j
  'Next i
  
  PLC_STEP_InitF = 0
  
  VRV_InOutOK = 0
  
  '20070822 室内機スイングフラップチェック対応
  SwingFlapOK = 0
  SwingLimitON = False
  SwingLimitOFF = False
  
  '070517 シーケンサー入出力変数追加
  For i = 0 To 3
   PLCOutForSequence(i) = "00"
  Next i
  
  '終了処理へ
  GoTo EXXD
 End If
 
RT_Step0:
 '初期設定　その１
 'initial setting
 If (Step_Number = 0) Then
  '検査開始日時・時間
  'StartTime = Now
  '20070710 日付時刻処理改善
  StartDateTime = Now
  
  StartDate = Date
  StartTime = Time
  '再描画要求
  DispRefreshReq = True
  '開始時間(秒単位)
  StartTimeSec = CLng(Val(Mid$(Time$, 4, 2))) * 60& + CLng(Val(Mid$(Time$, 7, 2)))
  '変数の初期化
  GoSub Data_Clear
  '製品情報の初期化
  Xer = OpcInfClear(OpcInf)
  '検査ｽﾃｯﾌﾟの初期化
  Step_Number = 1
  Next_Step = 1
  
  SMPLOG_COUNTER = 1
  
  For i = 1 To 300
   SMPLOG_STEP(i) = ""
   SMPLOG_MODE(i) = ""
   
   For j = 1 To 32
    SMPLOG_AD(j, i) = ""
   Next j
   
   SMPLOG_RCV(i) = ""
   
   For j = 1 To 200
    SMPLOG_VAR(j, i) = ""
   Next j
  Next i
  
  '2007.09.18
  CmdTHOK_F = 0
  '2007.09.18
  
  'ｴﾗｰｺｰﾄﾞの初期化
  Test_ErrCode = 0
  ErrCodeSystem = 0
  '検査OKﾌﾗｸﾞのﾘｾｯﾄ
  RtJudgeOK = False
  '検査NGﾌﾗｸﾞのﾘｾｯﾄ
  RtJudgeNG = False
  SaveEndFlg = False
  RtEnd = 0
  CheckMode = 0
  '製品情報の初期化ﾌﾗｸﾞを未完了にする(念のため)。
  InsideSenInit = False
  '検査記録ﾃﾞｰﾀの初期化
  Xer = ModelSaveDBClear()
  'S-PTIの目視確認結果の初期化（エラー有に設定）
  '必ず目視確認をしなければ、エラーとなるようにするため
  S_PTI_VisualChkErr = True
  '冷媒種類の選定 及び 圧力ﾃﾞｰﾀﾃｰﾌﾞﾙの割付
  Select Case PlcOut.BpSel
   Case 2
    'R407C
    RefrigerantNumber = 1
    'ﾊﾞｲﾊﾞｽ
    SqDataTbl_Value.BypassCh = AdSensor.BpR407C
    '圧力治具1
    SqDataTbl_Value.InjCh(1) = AdSensor.InjR407C(0)
    '圧力治具2
    SqDataTbl_Value.InjCh(2) = AdSensor.InjR407C(1)
   Case 3
    'R410A（其の壱）
    RefrigerantNumber = 2
    SqDataTbl_Value.BypassCh = AdSensor.BpR410A(0)
    SqDataTbl_Value.InjCh(1) = AdSensor.InjR410A(0)
    SqDataTbl_Value.InjCh(2) = AdSensor.InjR410A(1)
   Case 4
    'R410A（其の弐)
    RefrigerantNumber = 2
    SqDataTbl_Value.BypassCh = AdSensor.BpR410A(1)
    SqDataTbl_Value.InjCh(1) = AdSensor.InjR410A(0)
    SqDataTbl_Value.InjCh(2) = AdSensor.InjR410A(1)
   Case Else
    'R22
    RefrigerantNumber = 0
    SqDataTbl_Value.BypassCh = AdSensor.BpR22
    SqDataTbl_Value.InjCh(1) = AdSensor.InjR22(0)
    SqDataTbl_Value.InjCh(2) = AdSensor.InjR22(1)
  End Select
  '総合電力
  SqDataTbl_Value.PowerCh = AdSensor.Power
  '20070705 Powermeter選択追加
  If PmNumber = 0 Then SqDataTbl_Value.PowerCh = AdSensor.Power
  If PmNumber = 1 Then SqDataTbl_Value.PowerCh = AdSensor.Power1
  If PmNumber = 2 Then SqDataTbl_Value.PowerCh = AdSensor.Power2
  
  'ｸﾗﾝﾌﾟﾒｰﾀ
  SqDataTbl_Value.ClampMeterCh = AdSensor.CrampMeter(0)
  'LKﾗｲﾝではCT1ｾﾝｻを使用する
  'SqDataTbl_Value.ClampMeterCh = CT1InfChNo
  '総合電流
  SqDataTbl_Value.CurrentCh = AdSensor.CurrentR
  '20070705 Powermeter選択追加
  If PmNumber = 0 Then SqDataTbl_Value.CurrentCh = AdSensor.CurrentR
  If PmNumber = 1 Then SqDataTbl_Value.CurrentCh = AdSensor.Current1R
  If PmNumber = 2 Then SqDataTbl_Value.CurrentCh = AdSensor.Current2R
  
  '温度1～6
  SqDataTbl_Value.ThCh(1) = AdSensor.Th(0)
  SqDataTbl_Value.ThCh(2) = AdSensor.Th(1)
  SqDataTbl_Value.ThCh(3) = AdSensor.Th(2)
  SqDataTbl_Value.ThCh(4) = AdSensor.Th(3)
  SqDataTbl_Value.ThCh(5) = AdSensor.Th(4)
  SqDataTbl_Value.ThCh(6) = AdSensor.Th(5)
  '
  SqDataTbl_Value.PSCh(1) = AdSensor.PS(0)
  SqDataTbl_Value.PSCh(2) = AdSensor.PS(1)
  SqDataTbl_Value.PSCh(3) = AdSensor.PS(2)
  '
  SqSysStartFlg = True
 Else
  SqSysStartFlg = False
 End If
 '検査ｽﾃｯﾌﾟNoが進んだ場合の処理
 '検査開始時(Step_Number=1:Next_Step=1)は実行しない様に、RT_Step0にて
 'Step_Number=1:Next_Step=1と記述している
 If (Sqdata(Step_Number).Mode_No <> Sqdata(Next_Step).Mode_No) Then
  '移行前の検査ｽﾃｯﾌﾟNoを保存
  OldModeNo = Sqdata(Step_Number).Mode_No
  'ｽﾃｯﾌﾟ進捗ﾌﾗｸﾞの更新
  CheckStepGoNextFlg = True
  'JudgeOkNg = Check_Main()にて、必ず実施するように変更したので、下記部分は削除
  'ﾌｧﾝﾁｪｯｸOKﾌﾗｸﾞのﾘｾｯﾄ
  'JudgeFlg.FanCurOK = 0
  '圧力確認OKﾌﾗｸﾞのﾘｾｯﾄ
  'BpPrsOK = 0
  'ｸﾗﾝｸｹｰｽﾋｰﾀ確認OKﾌﾗｸﾞのﾘｾｯﾄ
  'HtCurOK = 0
 Else
  'ｽﾃｯﾌﾟ進捗ﾌﾗｸﾞのﾘｾｯﾄ
  CheckStepGoNextFlg = False
 End If
 'ｼｰｹﾝｽﾃﾞｰﾀの行番号が進んだ場合の処理
 '検査開始時(Step_Number=1:Next_Step=1)は実行しない様に、RT_Step0にて
 'Step_Number=1:Next_Step=1と記述している
 If (Step_Number <> Next_Step) Then
  'ｼｰｹﾝｽﾃﾞｰﾀの前の行番号を保存
  Old_Step_Number = Step_Number
  'ｼｰｹﾝｽﾃﾞｰﾀの行番号を更新する
  Step_Number = Next_Step
  'デバック画面の初期化 →　画面がちらつくので削除する
  'Xer = SqDebugStatusDisp(OpcInf,"", "", "", 0)
  'ｽﾃｯﾌﾟｽｲｯﾁのﾎﾟｶﾖｹのため、ｽﾃｯﾌﾟ移行時はFalseにして、ｽｲｯﾁを離す様にする。
  StepSWEnable = False
  
  PlcOut.StepReq = 0
  PLC_STEP_InitF = 0
  
  '060729
  If Plc_UsefulFlg = 0 Then
   PlcInp.StepSW = False
  End If
 
 End If
 '検査ｽﾃｯﾌﾟNoが移行した場合に適用：最終値を保存するため
 If (CheckStepGoNextFlg = True) Then
  'ｻﾝﾌﾟﾘﾝｸﾞ開始要求の設定
  'Sampling_Start = True
  'ｻﾝﾌﾟﾘﾝｸﾞが完了するまで待つ
  'Do
  ' DoEvents
  'Loop Until (Sampling_Flg(OldModeNo) = 1)
 End If
 'PLCへの出力設定
 '最初にするのは、PLC通信処理とMain_RunningTest関数が非同期のため
 PlcOut.BpGas = CInt(Val(Sqdata(Step_Number).BP_GS))
 PlcOut.BpLeq = CInt(Val(Sqdata(Step_Number).BP_LQ))
 
 If PlcOut.StepReq = 0 And PLC_STEP_InitF = 1 Then
  PlcOut.StepReq = CInt(Val(Sqdata(Step_Number).StepSW_JP))
 End If
 
 PlcOut.PwOnOff = CInt(Val(Sqdata(Step_Number).Vlt_FL))
 PlcOut.BuzzReq = CInt(Val(Sqdata(Step_Number).BuzzReq))
 'PLCからの入力
 StepSW = PlcInp.StepSW
 'ｽﾃｯﾌﾟｽｲｯﾁのﾎﾟｶﾖｹ
 If (StepSW = True) And (StepSWEnable = False) Then
  'ｽﾃｯﾌﾟSW情報を変更
  StepSW = False
 ElseIf (StepSW = False) Then
  'ｽﾃｯﾌﾟSW情報を有効にする。
  StepSWEnable = True
  StepSW = False
 ElseIf (StepSW = True) Then
  StepSW = True
 End If
 
 If OutsideSensor(48) <> 0 Then
  PlcOut.TRANS = &H1
 End If
 
 If OutsideSensor(49) <> 0 Then
  PlcOut.FST = &H1
 ElseIf OutsideSensor(49) = 0 Then
  PlcOut.FST = &H0
 End If
 
 '照合ﾌﾗｸﾞのﾘｾｯﾄ
 CompareOK = 0
 '設備側よりの異常信号があった場合の処理
 If (RtJudgeNG = True) Then
  Data_TBL(89) = 2
  GoTo RT_Step6
 End If
 '上下限値の表示枠関連の初期化
 Call DispValueUpLowReset(CheckStepGoNextFlg)

RT_Step1:
 'sending and receiving processing with checkers
 'RT_Step1はﾁｪｯｶｰとの送受信処理
 '検査ｽﾃｯﾌﾟNoの更新
 CheckMode = CInt(Val(Sqdata(Step_Number).Mode_No))
 '送受信完了ﾌﾗｸﾞをﾘｾｯﾄする
 SndRcvOK = False
 '送信処理の要否判定
 If (Val(Sqdata(Step_Number).ReqSndFlg) <> 1) Then
  '送受信ﾃﾞｰﾀがない場合は、送受信完了ﾌﾗｸﾞを完了設定にする
  'SndRcvOK = True
  If (CheckerSel = 1) Then
   '63ﾁｪｯｶｰを使用する場合のみ受信処理を実施
   i = Sky63_MainCom(Sqdata(Step_Number), OpcInf)
  End If
  'Step2へ移行
  GoTo RT_Step2
 End If
 'ﾁｪｯｶｰへの送受信処理
 Select Case CheckerSel
  Case 1
   '63 checker
   i = Sky63_MainCom(Sqdata(Step_Number), OpcInf)
   '63ﾁｪｯｶｰ電源切り換え時の送信ｺﾏﾝﾄﾞの初期化
   If (Sky63ComReq = True) And (Sqdata(Step_Number).Vlt_FL <> TestVoltFlgOld) Then
    '電源再投入時に設備側で自動的に"8201"が設定されるが、ﾊﾟｿｺﾝ側から指示ｺﾏﾝﾄﾞ用のﾊﾞｯﾌｧも
    '"8201"を設定することで、電源切り替え直前のOpcにて突然動き出すのを防止する。
    Sky63_Ack.Data_Snd = "8201"
    Sky63_Ack.Ana_SndData.OPCode = "82"
    Sky63_Ack.Ana_SndData.OPRand = "01"
    '電源再投入時にPLC側で自動的に"8201"が設定されるが、その最中はﾊﾟｿｺﾝ側からの指示をキャンセルさせる
    Sky63ComReq = False
   End If
  Case 2
   'now no use
   'ﾘﾚｰ制御
   i = RelayControl_MainCom(Sqdata(Step_Number))
  Case 3
   'EX4ﾁｪｯｶｰ
   'EX4 checker
   '受信待ちﾀｲﾏの初期化を許可する
   
   '061018 変更
   'Do
   ' WaitCount = GetTickCount - GetTickCount_OLD
   'Loop Until (WaitCount >= 900)
  
   EX4_Com.TimerResetReq = True
   
   If (ModelBaseDB.ChekerFlg = 3) And (PlcOut.TransChecker = 6) And (Sqdata(Step_Number).SND_MD = "IM") Then
    'InDoor model only
    i = QA_MainCom(Sqdata(Step_Number), OpcInf, RefrigerantNumber)
   Else
    i = EX4_MainCom(Sqdata(Step_Number), OpcInf, RefrigerantNumber)
   End If
   
   '061018 変更
   'GetTickCount_OLD = GetTickCount
   
   'DIL 室外機ﾗｲﾝのみ適用
   '従来、送信処理は送受信処理と送信ｺｰﾄﾞに対する応答(受信)ﾃﾞｰﾀの確認処理が別々だったが
   '今回は、上記の2つの処理を送信処理中に組み込んだ。そこで、ｼｰｹﾝｽﾃﾞｰﾀの上位互換を取るため
   '堺製作所のみ下記部分を適用する。
   Select Case Sqdata(Step_Number).SND_MD
    Case "R1", "R2", "R3", "E "
     '特に何もせず、次の処理へ
    Case Else
     '照合ﾌﾗｸﾞの設定
     CompareOK = IIf(i = 1, 1, 0)
     '照合処理を実行しない。
     GoTo RT_Step3
   End Select
  Case 4
   'SPｺﾝﾊﾞｰﾀ
   'SP converter
   i = SP_MainCom(Sqdata(Step_Number), OpcInf)
  Case 5
   'now no use
   '受信待ちﾀｲﾏの初期化を許可する
   NSKY_Com.TimerResetReq = True
   '新内外伝送ﾁｪｯｶｰ
   i = NSKY_MainCom(Sqdata(Step_Number), OpcInf, RefrigerantNumber)
   'DIL 室外機ﾗｲﾝのみ適用
   '従来、送信処理は送受信処理と送信ｺｰﾄﾞに対する応答(受信)ﾃﾞｰﾀの確認処理が別々だったが
   '今回は、上記の2つの処理を送信処理中に組み込んだ。そこで、ｼｰｹﾝｽﾃﾞｰﾀの上位互換を取るため
   '堺製作所のみ下記部分を適用する。
   Select Case Sqdata(Step_Number).SND_MD
    Case "05"
     '特に何もせず、次の処理へ
    Case Else
     '照合ﾌﾗｸﾞの設定
     CompareOK = IIf(i = 1, 1, 0)
     '照合処理を実行しない。
     GoTo RT_Step3
   End Select
  Case 6
   'QA checker
   '受信待ちﾀｲﾏの初期化を許可する
   QA_Com.TimerResetReq = True
   'QA伝送ﾁｪｯｶｰ
   i = QA_MainCom(Sqdata(Step_Number), OpcInf, RefrigerantNumber)
   'DIL 室外機ﾗｲﾝのみ適用
   '従来、送信処理は送受信処理と送信ｺｰﾄﾞに対する応答(受信)ﾃﾞｰﾀの確認処理が別々だったが
   '今回は、上記の2つの処理を送信処理中に組み込んだ。そこで、ｼｰｹﾝｽﾃﾞｰﾀの上位互換を取るため
   '堺製作所のみ下記部分を適用する。
   Select Case Sqdata(Step_Number).SND_MD
    Case "RQ"
     '特に何もせず、次の処理へ
    Case Else
     '照合ﾌﾗｸﾞの設定
     CompareOK = IIf(i = 1, 1, 0)
     '照合処理を実行しない。
     GoTo RT_Step3
   End Select
  Case 7
   'now no use
   '受信待ちﾀｲﾏの初期化を許可する
   LK_Com.TimerResetReq = True
   'LK通信
   i = LK_MainCom(Sqdata(Step_Number), OpcInf, OpcInfRamData)
   '検査モード表示の変更
   'If (CheckMode = S_PTI_CheckStepNo) And (OpcInf.S_PTI_StepNo >= 47) And (OpcInf.S_PTI_StepNo <= 66) Then
   ' CheckMode = OpcInf.S_PTI_StepNo
   'End If
  Case 8
   '63 checker(now no use)
   'Do
   ' WaitCount = GetTickCount - GetTickCount_OLD
   'Loop Until (WaitCount >= 900)
   
   i = SKY63_Main_RS232C(Sqdata(Step_Number), OpcInf)
  
   'GetTickCount_OLD = GetTickCount
  Case Else
   'その他の場合は、送信異常と判断する
   i = -1
 End Select
 '送信結果の確認
 If (i = 1) Then
  '正常時：送受信完了ﾌﾗｸﾞを完了に設定する
  SndRcvOK = True
  GoSub SensorInp
 Else
  '異常時：送受信完了ﾌﾗｸﾞをﾘｾｯﾄする
  SndRcvOK = False
  '照合異常に設定する
  CompareOK = 0
  'チェッカーが正常に伝送しなかった場合は、以降の処理は実行せず、終了処理(RT_Step3)にジャンプする。
  'Step3へ移行
  GoTo RT_Step3
 End If

'RT_Step2はﾁｪｯｶｰ受信ﾃﾞｰﾀとの照合処理
'compare receiving data
RT_Step2:
 '照合処理の要否判定
 If (Val(Sqdata(Step_Number).ReqCmpRcvFlg) = 1) Then
  '照合ﾃﾞｰﾀがある場合は、照合OKﾌﾗｸﾞをﾘｾｯﾄする
  i = -1
 Else
  '照合ﾃﾞｰﾀがない場合は、照合OKﾌﾗｸﾞを送信処理結果ﾌﾗｸﾞとして流用する。'NG設定にする
  CompareOK = IIf(SndRcvOK = True, 1, 0)
  '各情報の更新処理へ
  GoTo RT_Step3
 End If
 'ﾁｪｯｶｰ受信ﾃﾞｰﾀとの照合処理
 Select Case CheckerSel
  Case 1
   'now no use
   '63ﾁｪｯｶｰ
   i = Sky63_RcvDataCmp(Sqdata(Step_Number))
  Case 2
   'now no use
   '現状、ﾘﾚｰ制御ﾀｲﾌﾟは照合不要のため削除する。
   'i = Relay_RcvDataCmp(SqData(Step_Number))
  Case 3
   'EX4 checker
   'EX4ﾁｪｯｶｰ
   i = EX4_RcvDataCmp(Sqdata(Step_Number))
  Case 4
   'SP converter
   'SPｺﾝﾊﾞｰﾀ
   i = SP_RcvDataCmp(Sqdata(Step_Number))
  Case 5
   'now no use
   '新内外伝送ﾁｪｯｶｰ
   i = NSKY_RcvDataCmp(Sqdata(Step_Number))
  Case 6
   '新内外伝送ﾁｪｯｶｰ
   'QA checker
    i = QA_RcvDataCmp(Sqdata(Step_Number))
  Case 7
   'now no use
   'LK通信
   i = LK_RcvDataCmp(Sqdata(Step_Number))
  Case 8
   '63 chekcer(now no use)
   '63ﾁｪｯｶｰ(RS232C)
   i = SKY63_RcvDataCmp_RS232C(Sqdata(Step_Number), OpcInf)
   
   'i = 1
  Case Else
   '照合異常にする
   i = -1
 End Select
 '照合結果の確認 i=1:照合OK  i=0:照合NG
 CompareOK = i

RT_Step3:
 'display reflesh
 'RT_Step3は各情報の更新処理
 'デバック画面の送受信ﾃﾞｰﾀを表示させる
 Xer = SqDebugStatusDisp(OpcInf, "", "", "", 4)
 'AD値の代入
 'A/D value input
 Data_TBL(0) = IIf(SqDataTbl_Value.PowerCh >= 0, AdSmpData(SqDataTbl_Value.PowerCh), 0)
 Data_TBL(1) = IIf(SqDataTbl_Value.CurrentCh >= 0, AdSmpData(SqDataTbl_Value.CurrentCh), 0)
 Data_TBL(2) = IIf(SqDataTbl_Value.ClampMeterCh >= 0, AdSmpData(SqDataTbl_Value.ClampMeterCh), 0)
 Data_TBL(3) = IIf(SqDataTbl_Value.BypassCh >= 0, AdSmpData(SqDataTbl_Value.BypassCh), 0)
 Data_TBL(4) = IIf(SqDataTbl_Value.InjCh(1) >= 0, AdSmpData(SqDataTbl_Value.InjCh(1)), 0)
 Data_TBL(5) = IIf(SqDataTbl_Value.InjCh(2) >= 0, AdSmpData(SqDataTbl_Value.InjCh(2)), 0)
 Data_TBL(6) = IIf(SqDataTbl_Value.PSCh(1) >= 0, AdSmpData(SqDataTbl_Value.PSCh(1)), 0)
 Data_TBL(7) = IIf(SqDataTbl_Value.PSCh(2) >= 0, AdSmpData(SqDataTbl_Value.PSCh(2)), 0)
 Data_TBL(8) = IIf(SqDataTbl_Value.PSCh(3) >= 0, AdSmpData(SqDataTbl_Value.PSCh(3)), 0)
 Data_TBL(9) = 0
 Data_TBL(10) = IIf(SqDataTbl_Value.ThCh(1) >= 0, AdSmpData(SqDataTbl_Value.ThCh(1)), 0)
 Data_TBL(11) = IIf(SqDataTbl_Value.ThCh(2) >= 0, AdSmpData(SqDataTbl_Value.ThCh(2)), 0)
 Data_TBL(12) = IIf(SqDataTbl_Value.ThCh(3) >= 0, AdSmpData(SqDataTbl_Value.ThCh(3)), 0)
 Data_TBL(13) = IIf(SqDataTbl_Value.ThCh(4) >= 0, AdSmpData(SqDataTbl_Value.ThCh(4)), 0)
 Data_TBL(14) = IIf(SqDataTbl_Value.ThCh(5) >= 0, AdSmpData(SqDataTbl_Value.ThCh(5)), 0)
 Data_TBL(15) = IIf(SqDataTbl_Value.ThCh(6) >= 0, AdSmpData(SqDataTbl_Value.ThCh(6)), 0)
 
 OutsideSensor(90) = IIf(AdSensor.CrampMeter(0) >= 0, AdSmpData(AdSensor.CrampMeter(0)), 0)
 OutsideSensor(91) = IIf(AdSensor.CrampMeter(1) >= 0, AdSmpData(AdSensor.CrampMeter(1)), 0)
 
 '製品内部センサ情報
 'various sensor infomation
 Select Case CheckerSel
  Case 3
   Data_TBL(17) = OpcInf.ErrCode
   For k = 18 To 24
    'Data_TBL(k) = DTB_TMP(k + 101)
    Data_TBL(k) = DTB_TMP(k + 100)
   Next k
   
   
  Case 8
   'int1 = DTB_TMP(140)
   'Select Case int1
   'Case 1
   ' DTB_TMP(141) = SKY_TH
   ' Data_TBL(41) = SKY_TH
   'Case 2
   ' DTB_TMP(142) = SKY_TH
   ' Data_TBL(42) = SKY_TH
   'Case 3
   ' DTB_TMP(143) = SKY_TH
   ' Data_TBL(43) = SKY_TH
   'Case 4
   ' DTB_TMP(144) = SKY_TH
   ' Data_TBL(44) = SKY_TH
   'Case 5
   ' DTB_TMP(145) = SKY_TH
   ' Data_TBL(45) = SKY_TH
   'Case Else
   ' DTB_TMP(141) = SKY_TH
   ' Data_TBL(41) = SKY_TH
   'End Select
   Data_TBL(17) = OpcInf.ErrCode
   OutsideSensor(55) = OpcInf.ErrCode
   OutsideSensor(75) = DTB_TMP(75)
   OutsideSensor(76) = DTB_TMP(76)
   OutsideSensor(77) = DTB_TMP(77)
   OutsideSensor(78) = DTB_TMP(78)
   OutsideSensor(79) = DTB_TMP(79)
  Case Else
   OutsideSensor(55) = OpcInf.ErrCode
   
   '2007.09.18
   Data_TBL(16) = OpcInf.InvCT2
   '2007.09.18
   
   Data_TBL(17) = OpcInf.ErrCode
   Data_TBL(18) = OpcInf.CT(1)
   Data_TBL(20) = OpcInf.Ta
   Data_TBL(21) = OpcInf.CT(1)
   Data_TBL(22) = OpcInf.Tb(1)
   Data_TBL(23) = OpcInf.Ts
   Data_TBL(24) = OpcInf.Tdi
  
   '071219
   OutsideSensor(75) = DTB_TMP(75)
   OutsideSensor(76) = DTB_TMP(76)
   OutsideSensor(77) = DTB_TMP(77)
   OutsideSensor(78) = DTB_TMP(78)
   OutsideSensor(79) = DTB_TMP(79)
   
  End Select
 '自動判定開始(ｻﾝﾌﾟﾘﾝｸﾞ)ﾀｲﾏの処理：0秒～99秒まで設定可能
 'sampling timer setting
 Data_TBL(50) = CSng(SysTm100(10)) / 10
 '基準ﾃﾞｰﾀによる判定要求ﾌﾗｸﾞをﾘｾｯﾄする
 If (CheckStepGoNextFlg = True) Then
  JudgeStepReq = False
 End If
 'ｻﾝﾌﾟﾘﾝｸﾞ処理
 If (Data_TBL(50) <= CSng(0)) And (Sampling_Start = True) Then
  'ｻﾝﾌﾟﾘﾝｸﾞ開始ﾌﾗｸﾞをﾘｾｯﾄする
  Sampling_Start = False
  '基準ﾃﾞｰﾀによる判定要求ﾌﾗｸﾞをｾｯﾄする
  JudgeStepReq = True
  'ﾏｰｸの表示
  For i = 0 To GraphChMax - 1
   Xer = GRAPH_Draw_Mark(1, CheckMode, i)
  Next i
 ElseIf (Data_TBL(50) > CSng(0)) Then
  'ｻﾝﾌﾟﾘﾝｸﾞ開始ﾌﾗｸﾞをｾｯﾄする
  Sampling_Start = True
 End If
 '判定処理(通常検査項目)
 '送受信処理結果
 'Data_TBL(50) = IIf(SndRcvOK = True, 1, 0)
 '照合結果
 Data_TBL(51) = CompareOK
 
 '071201
 If ModelBaseDB.ChekerFlg = 2 Then
  Data_TBL(51) = PLC_SndRcvOK
  '071220
  PLC_SndRcvOK = 0
 End If
 
 '基準ﾃﾞｰﾀによる合否判定処理
 i = IIf(JudgeStepReq, 1, 2)
 'judement program
 JudgeOkNg = Check_Main(CheckMode, i, FanRpmReqFlg, StepSW)
 '圧力の合否判定結果
 Data_TBL(52) = CSng(JudgeOkNg.BpPrsOK)
 'クランクケースヒータの合否判定結果(*53はステップスイッチに戻す)
 Data_TBL(58) = CSng(JudgeOkNg.HtCurOK)
 'ファンの合否判定結果
 Data_TBL(55) = CSng(JudgeOkNg.FanCurOK)
 
 'ステップスイッチ情報
 'Data_TBL(53) = IIf(StepSW, 9, 0)
 Data_TBL(53) = IIf(StepSW, 1, 0)
 
 If Trim(OpcInf.MiconVer) <> "" Then
  For i = 0 To 9
   If MiconID_dat(i).MiconID = OpcInf.MiconVer Then
    Data_TBL(54) = 1
    Exit For
   Else
    Data_TBL(54) = 0
   End If
  Next i
 End If
 
 OutsideSensor(52) = PlcInp.FanOK
 
 'SVG合格条件式
 'Data_TBL(46) = (0.06 * Data_TBL(60) + 2)
 Data_TBL(46) = (0.06 * Data_TBL(60))
 
 '
 'Data_TBL(56) = CSng(JudgeOkNg.EepromSettingOk)
 '安定運転状態の合否判定結果
 'Data_TBL(57) = CSng(JudgeOkNg.ConstRunOK)
 '記録ﾃﾞｰﾀの保存状態
 'Data_TBL(58) = CSng(JudgeOkNg.SaveDataOK)
 '開口部の開度状態の合否判定結果
 'Data_TBL(59) = CSng(JudgeOkNg.FaSenOpenCloseOK)
 '汎用ﾀｲﾏ処理:90～99は 0秒～99.9秒まで設定可能
 'Kｺﾊﾞｰｼﾞｮﾝでは旧ｼｽﾃﾑの関係上 0秒～99秒 とする
 'normal timer setting(T1~T10)
 For i = 0 To 9
  Data_TBL(i + 90) = CSng(SysTm100(i)) / 10!
 Next i
 
 DTB_TMP(44) = DTB_TMP(1) - DTB_TMP(0)
 OutsideSensor(44) = DTB_TMP(44)
 
 OutsideSensor(99) = JudgeWC / 10

 OutsideSensor(47) = PlcInp.TRANSOK

 '050531 磁気センサー追加
 OutsideSensor(92) = PlcInp.MGSOn

 If ModelBaseDB.ChekerFlg = 3 And ModelBaseDB.InOut = 2 And VRV_InOutOK = 1 Then
  OutsideSensor(47) = 1
  VRV_InOutOK = 0
 End If

 OutsideSensor(56) = OPCCODE
 
 '20070822 室内機スイングフラップチェック対応
 OutsideSensor(53) = SwingFlapOK

 'エラーが出ていてそのエラーが重大エラーの場合はすぐに検査停止する。
 'If OpcInf.ErrCode <> 0 Then
  If Error_List(OpcInf.ErrCode) = 1 Then
   Data_TBL(89) = 3
   GoTo RT_Step6
  End If
 'End If

RT_Step4:
 'Ja and Jb,Jc setting
 'Ja - Jb > Jc : Jd(at the jump destination)
 'Ja - Jb = Jc : Je(at the jump destination)
 'Ja - Jb < Jc : Jf(at the jump destination)
 'ｼﾞｬﾝﾌﾟ先の指示をリセットする。
 Next_Step = 0
 '送信処理結果によるｽﾃｯﾌﾟ進捗指示（優先順位は最下位である）
 '送信処理のみ実行する場合は、条件式の第1項を空白にする。
 'それ以外の場合は、条件式のｼﾞｬﾝﾌﾟ先の指示が優先される。
 If (SndRcvOK = True) Then
  '次のｽﾃｯﾌﾟへ
  Next_Step = Step_Number + 1
 Else
  '再度、同じｽﾃｯﾌﾟを実行する
  Next_Step = Step_Number
 End If
 '条件式によるｽﾃｯﾌﾟ進捗指示
 For i = 1 To 3
  TmpJa = 0!
  TmpJb = 0!
  TmpJc = 0!
  
  Func = Left$(Sqdata(Step_Number).CMP_JP(1, i), 3)

  If Func <> "" Or Func <> Space(3) Then
   Func = Trim(Func)
  End If

  For j = 0 To 199
   If Func = Var_dat(j).Var_Name Then
    Exit For
   Else
    If j >= 199 Then
     GoTo STEP_CHECK_1
    End If
   End If
  Next j

  If (j <= 99) Then
   Ja = OutsideSensor(j)
  Else
   Ja = Data_TBL(j - 100)
  End If

  TmpJa = Ja

  FuncTmp = Left$(Sqdata(Step_Number).CMP_JP(2, i), 3)

  If FuncTmp <> "" Or FuncTmp <> Space(3) Then
   FuncTmp = Trim(FuncTmp)
  End If
  
  For j = 0 To 199
   If FuncTmp = Var_dat(j).Var_Name Then
    Exit For
   Else
    If j >= 199 Then
    GoTo STEP_CHECK_2
    End If
   End If
  Next j

  If (j <= 99) Then
   Jb = OutsideSensor(j)
  Else
   Jb = Data_TBL(j - 100)
  End If

  TmpJb = Jb

  GoTo STEP_CHECK_3

STEP_CHECK_2:
  FuncTmp = Left$(Sqdata(Step_Number).CMP_JP(2, i), 1)

  If (FuncTmp = "*") Or (FuncTmp = "A") Or (FuncTmp = "S") Then
   j = CInt(Val(Trim(Mid$(Sqdata(Step_Number).CMP_JP(2, i), 2))))

   If (FuncTmp = "S") Then
    Jb = OutsideSensor(j)
   Else
    Jb = Data_TBL(j)
   End If

   TmpJb = Jb

   If (FuncTmp = "A") Then
    JbOrignal = Jb
    Jb = Abs(Jb)
   End If

  ElseIf (FuncTmp = "H") Then
   Jb = CSng(Val("&H" + Trim(Right$("00" + Mid$(Sqdata(Step_Number).CMP_JP(2, i), 2), 2))))
   TmpJb = Jb

  ElseIf (FuncTmp = "D") Then
   j = CInt(Val(Trim(Mid$(Sqdata(Step_Number).CMP_JP(2, i), 2))))
   Jb = Ex4_Layout(j)
   TmpJb = Jb

  ElseIf (FuncTmp = "!") Then
   j = CInt(Val(Trim(Mid$(Sqdata(Step_Number).CMP_JP(2, i), 2))))
   Jb = CSng(Snd_VarDat(j))
   TmpJb = Jb

  Else
   Jb = CSng(Val(Sqdata(Step_Number).CMP_JP(2, i))) / 10
   TmpJb = Jb
  End If

STEP_CHECK_3:
  SubFunc = Left$(Sqdata(Step_Number).CMP_JP(3, i), 3)

  If SubFunc <> "" Or SubFunc <> Space(3) Then
   SubFunc = Trim(SubFunc)
  End If
  
  For j = 0 To 199
   If SubFunc = Var_dat(j).Var_Name Then
    Exit For
   Else
    If j >= 199 Then
     GoTo STEP_CHECK_4
    End If
   End If
  Next j

  If (j <= 99) Then
   Jc = OutsideSensor(j)
  Else
   Jc = Data_TBL(j - 100)
  End If

  TmpJc = Jc

  GoTo STEP_CHECK_5

STEP_CHECK_4:
  SubFunc = Left$(Sqdata(Step_Number).CMP_JP(3, i), 1)

  If (SubFunc = "*") Or (SubFunc = "A") Or (SubFunc = "S") Then
   j = CInt(Val(Trim(Mid$(Sqdata(Step_Number).CMP_JP(3, i), 2))))

   If (SubFunc = "S") Then
    Jc = OutsideSensor(j)
   Else
    Jc = Data_TBL(j)
   End If

   TmpJc = Jc

   If (SubFunc = "A") Then
    Jc = Abs(Jc)
   End If

  ElseIf (SubFunc = "H") Then
   Jc = CSng(Val("&H" + Right$("00" + Trim(Mid$(Sqdata(Step_Number).CMP_JP(3, i), 2)), 2)))
   TmpJc = Jc

  ElseIf (SubFunc = "D") Then
   j = CInt(Val(Trim(Mid$(Sqdata(Step_Number).CMP_JP(3, i), 2))))
   Jc = Ex4_Layout(j)
   TmpJc = Jc

  ElseIf (SubFunc = "!") Then
   j = CInt(Val(Trim(Mid$(Sqdata(Step_Number).CMP_JP(3, i), 2))))
   Jc = CSng(Snd_VarDat(j))
   TmpJc = Jc

  Else
   Jc = CSng(Val(Sqdata(Step_Number).CMP_JP(3, i))) / 10
   TmpJc = Jc

  End If

STEP_CHECK_5:
  Next_Step = 0

  If (Func = "A") And (FuncTmp = "A") Then
   JaJb = Abs(Ja - Jb)
  ElseIf Sqdata(Step_Number).AbsCalc = 1 Then
   JaJb = Abs(Ja - Jb)
  Else
   JaJb = Ja - Jb
  End If

  If (JaJb > Jc) Then Next_Step = CInt(Val(Sqdata(Step_Number).CMP_JP(4, i)))
  If (JaJb = Jc) Then Next_Step = CInt(Val(Sqdata(Step_Number).CMP_JP(5, i)))
  If (JaJb < Jc) Then Next_Step = CInt(Val(Sqdata(Step_Number).CMP_JP(6, i)))

  Xer = SqDebugStatusDisp(OpcInf, Format(TmpJa, "0.00"), Format(TmpJb, "0.00"), Format(TmpJc, "0.00"), i)

  GoTo STEP_CHECK_6
  
STEP_CHECK_1:
  
  'コマンドの抽出
  Func = Left$(Sqdata(Step_Number).CMP_JP(1, i), 1)
  Select Case Func
   Case "C"
    'コピーコマンド指示の場合の処理
    '条件JCの識別フラグの抽出
    FuncTmp = Left$(Sqdata(Step_Number).CMP_JP(3, i), 1)
    'コピー先が変数（識別フラグ="*"）で無い場合は処理をしない
    If (FuncTmp = "*") Then
     Jc = CSng(Trim(Mid$(Sqdata(Step_Number).CMP_JP(3, i), 2)))
     
     FuncTmp = Left$(Sqdata(Step_Number).CMP_JP(2, i), 3)
     
     If FuncTmp <> "" Or FuncTmp <> Space(3) Then
      FuncTmp = Trim(FuncTmp)
     End If

     For j = 0 To 199
      If FuncTmp = Var_dat(j).Var_Name Then
       Exit For
      Else
       If j >= 199 Then
        GoTo STEP_CHECK_10
       End If
      End If
     Next j

     If (j <= 99) Then
      TmpJb = OutsideSensor(j)
     Else
      TmpJb = Data_TBL(j - 100)
     End If
       
     Data_TBL(CInt(Jc)) = TmpJb
     'デバック画面用変数の設定
     TmpJc = Data_TBL(CInt(Jc))
     DTB_TMP(CInt(Jc) + 100) = TmpJc
     
     GoTo STEP_CHECK_11
     
STEP_CHECK_10:
     '条件JBの識別フラグの抽出
     FuncTmp = Left$(Sqdata(Step_Number).CMP_JP(2, i), 1)
     Select Case FuncTmp
      Case "*", "S"
       Jb = CSng(Val(Trim(Mid$(Sqdata(Step_Number).CMP_JP(2, i), 2))))
       If (FuncTmp = "S") Then
        '外部センサ値をコピー
        TmpJb = OutsideSensor(CInt(Jb))
       Else
        'デバック画面用変数の設定
        TmpJb = Data_TBL(CInt(Jb))
       End If
       '値を代入
       Data_TBL(CInt(Jc)) = TmpJb
       'デバック画面用変数の設定
       TmpJc = Data_TBL(CInt(Jc))
       DTB_TMP(CInt(Jc) + 100) = TmpJc
      Case "0" To "9"
       ' /10は、センサ値等を小数第1位まで指定できるようにするため
       ' 小数点を追加すたため、/10は削除
       ' R1ﾗｲﾝでは、互換性を持たせるため /10を復活させる
       TmpJb = CSng(Val(Sqdata(Step_Number).CMP_JP(2, i))) / 10
       Data_TBL(CInt(Jc)) = TmpJb
       TmpJc = Data_TBL(CInt(Jc))
       'タイマー設定時は1/10にしない
       If (Jc >= CSng(90)) And (Jc <= CSng(99)) Or (Jc = CSng(50)) Then
        'LKﾗｲﾝ ｺﾊﾞｰｼﾞｮﾝでは 0秒～999秒 とする
        '小数点を追加すたため、*10は削除
        '\ 1! は、小数点以下を削除するため
        'Kｺﾊﾞｰｼﾞｮﾝでは旧ｼｽﾃﾑの関係上 0秒～99.9秒 とするため *10を復活させる
        Data_TBL(CInt(Jc)) = Data_TBL(CInt(Jc)) \ 1! * 10
       Else
        DTB_TMP(CInt(Jc) + 100) = TmpJc
       End If
      Case "H"
       TmpJb = CSng(Val("&H" + Right$("00" + Trim(Mid$(Sqdata(Step_Number).CMP_JP(2, i), 2)), 2)))
       Data_TBL(CInt(Jc)) = TmpJb
       TmpJc = Data_TBL(CInt(Jc))
       'DTB_TMP(CInt(Jc) + 101) = TmpJc
      Case "D"
       Jb = CSng(Val(Trim(Mid$(Sqdata(Step_Number).CMP_JP(2, i), 2))))
       TmpJb = Ex4_Layout(CInt(Jb))
       Data_TBL(CInt(Jc)) = TmpJb
       'デバック画面用変数の設定
       TmpJc = Data_TBL(CInt(Jc))
       DTB_TMP(CInt(Jc) + 100) = TmpJc
      Case "!"
       Jb = CSng(Val(Trim(Mid$(Sqdata(Step_Number).CMP_JP(2, i), 2))))
       TmpJb = CSng(Snd_VarDat(CInt(Jb)))
       Data_TBL(CInt(Jc)) = TmpJb
       'デバック画面用変数の設定
       TmpJc = Data_TBL(CInt(Jc))
       DTB_TMP(CInt(Jc) + 100) = TmpJc
     End Select
     
STEP_CHECK_11:
     'タイマーの設定
     Select Case CInt(Jc)
      Case 90 To 99
       '汎用タイマー(0秒～999秒):*10は、100ms単位へ換算するため
       SysTm100((CInt(Jc) Mod 90)) = CLng(Data_TBL(CInt(Jc))) * 10
      Case 50
       'サンプリングタイマー(0秒～999秒):*10は、100ms単位へ換算するため
       SysTm100(10) = CLng(Data_TBL(CInt(Jc))) * 10
      Case Else
       '特に何もしない
     End Select
     '次ステップの設定
     Next_Step = CInt(Val(Sqdata(Step_Number).CMP_JP(4, i)))
     'デバック画面の更新
     Xer = SqDebugStatusDisp(OpcInf, "Copy", Format(TmpJb, "0.00"), Format(TmpJc, "0.00"), i)
    ElseIf (FuncTmp = "!") Then
     Jc = CSng(Trim(Mid$(Sqdata(Step_Number).CMP_JP(3, i), 2, 1)))
     
     FuncTmp = Left$(Sqdata(Step_Number).CMP_JP(2, i), 3)
     
     If FuncTmp <> "" Or FuncTmp <> Space(3) Then
      FuncTmp = Trim(FuncTmp)
     End If

     For j = 0 To 199
      If FuncTmp = Var_dat(j).Var_Name Then
       Exit For
      Else
       If j >= 199 Then
        GoTo STEP_CHECK_16
       End If
      End If
     Next j

     If (j <= 99) Then
      TmpJb = OutsideSensor(j)
     Else
      TmpJb = Data_TBL(j - 100)
     End If
       
     'Snd_VarDat(CInt(Jc)) = Format(Hex(CInt(TmpJb)), "00")
     Snd_VarDat(CInt(Jc)) = Right("00" + Hex(CInt(TmpJb)), 2)
     'デバック画面用変数の設定
     TmpJc = Snd_VarDat(CInt(Jc))
     'DTB_TMP(CInt(Jc) + 100) = TmpJc
     
     GoTo STEP_CHECK_17
     
STEP_CHECK_16:
     '条件JBの識別フラグの抽出
     FuncTmp = Left$(Sqdata(Step_Number).CMP_JP(2, i), 1)
     Select Case FuncTmp
      Case "*", "S"
       Jb = CSng(Val(Trim(Mid$(Sqdata(Step_Number).CMP_JP(2, i), 2))))
       If (FuncTmp = "S") Then
        '外部センサ値をコピー
        TmpJb = OutsideSensor(CInt(Jb))
       Else
        'デバック画面用変数の設定
        TmpJb = Data_TBL(CInt(Jb))
       End If
       '値を代入
       'Snd_VarDat(CInt(Jc)) = Format(Hex(CInt(TmpJb)), "00")
       Snd_VarDat(CInt(Jc)) = Right("00" + Hex(CInt(TmpJb)), 2)
       'デバック画面用変数の設定
       TmpJc = Snd_VarDat(CInt(Jc))
       'DTB_TMP(CInt(Jc) + 100) = TmpJc
      Case "0" To "9"
       TmpJb = CSng(Val(Sqdata(Step_Number).CMP_JP(2, i)))
       'Snd_VarDat(CInt(Jc)) = Format(Hex(CInt(TmpJb)), "00")
       Snd_VarDat(CInt(Jc)) = Right("00" + Hex(CInt(TmpJb)), 2)
       TmpJc = Snd_VarDat(CInt(Jc))
       'DTB_TMP(CInt(Jc) + 100) = TmpJc
      Case "H"
       TmpJb = CSng(Val("&H" + Right$("00" + Trim(Mid$(Sqdata(Step_Number).CMP_JP(2, i), 2)), 2)))
       'Snd_VarDat(CInt(Jc)) = Format(Hex(CInt(TmpJb)), "00")
       Snd_VarDat(CInt(Jc)) = Right("00" + Hex(CInt(TmpJb)), 2)
       TmpJc = Snd_VarDat(CInt(Jc))
       'DTB_TMP(CInt(Jc) + 101) = TmpJc
      Case "D"
       Jb = CSng(Val(Trim(Mid$(Sqdata(Step_Number).CMP_JP(2, i), 2))))
       TmpJb = Ex4_Layout(CInt(Jb))
       'Snd_VarDat(CInt(Jc)) = Format(Hex(CInt(TmpJb)), "00")
       Snd_VarDat(CInt(Jc)) = Right("00" + Hex(CInt(TmpJb)), 2)
       TmpJc = Snd_VarDat(CInt(Jc))
       'DTB_TMP(CInt(Jc) + 100) = TmpJc
      Case "!"
       Jb = CSng(Val(Trim(Mid$(Sqdata(Step_Number).CMP_JP(2, i), 2))))
       TmpJb = CSng(Snd_VarDat(CInt(Jb)))
       'Snd_VarDat(CInt(Jc)) = Format(Hex(CInt(TmpJb)), "00")
       Snd_VarDat(CInt(Jc)) = Right("00" + Hex(CInt(TmpJb)), 2)
       'デバック画面用変数の設定
       TmpJc = Snd_VarDat(CInt(Jc))
       'DTB_TMP(CInt(Jc) + 100) = TmpJc
     End Select
     
STEP_CHECK_17:
     'タイマーの設定
     Select Case CInt(Jc)
      Case 90 To 99
       '汎用タイマー(0秒～999秒):*10は、100ms単位へ換算するため
       SysTm100((CInt(Jc) Mod 90)) = CLng(Data_TBL(CInt(Jc))) * 10
      Case 50
       'サンプリングタイマー(0秒～999秒):*10は、100ms単位へ換算するため
       SysTm100(10) = CLng(Data_TBL(CInt(Jc))) * 10
      Case Else
       '特に何もしない
     End Select
     '次ステップの設定
     Next_Step = CInt(Val(Sqdata(Step_Number).CMP_JP(4, i)))
     'デバック画面の更新
     Xer = SqDebugStatusDisp(OpcInf, "Copy", Format(TmpJb, "0.00"), Format(TmpJc, "0.00"), i)
    
    '070517 シーケンサー入出力変数追加
    ElseIf (FuncTmp = "Y") Then
     Jc = CSng(Trim(Mid$(Sqdata(Step_Number).CMP_JP(3, i), 2, 2)))
     '条件JBの識別フラグの抽出
     FuncTmp = Left$(Sqdata(Step_Number).CMP_JP(2, i), 1)
     Select Case FuncTmp
      Case "*", "S"
       Jb = CSng(Val(Trim(Mid$(Sqdata(Step_Number).CMP_JP(2, i), 2))))
       If (FuncTmp = "S") Then
        '外部センサ値をコピー
        TmpJb = OutsideSensor(CInt(Jb))
       Else
        'デバック画面用変数の設定
        TmpJb = Data_TBL(CInt(Jb))
       End If
       '値を代入
       Snd_VarDat(CInt(Jc)) = Right("00" + Hex(CInt(TmpJb)), 2)
       'デバック画面用変数の設定
       TmpJc = Snd_VarDat(CInt(Jc))
      Case "0" To "9"
       TmpJb = CSng(Val(Sqdata(Step_Number).CMP_JP(2, i)))
       Snd_VarDat(CInt(Jc)) = Right("00" + Hex(CInt(TmpJb)), 2)
       TmpJc = Snd_VarDat(CInt(Jc))
      Case "H"
       TmpJb = CSng(Val("&H" + Right$("00" + Trim(Mid$(Sqdata(Step_Number).CMP_JP(2, i), 2)), 2)))
       PLCOutForSequence(CInt(Jc)) = Right("00" + Hex(CInt(TmpJb)), 2)
       TmpJc = PLCOutForSequence(CInt(Jc))
      Case "D"
       Jb = CSng(Val(Trim(Mid$(Sqdata(Step_Number).CMP_JP(2, i), 2))))
       TmpJb = Ex4_Layout(CInt(Jb))
       Snd_VarDat(CInt(Jc)) = Right("00" + Hex(CInt(TmpJb)), 2)
       TmpJc = Snd_VarDat(CInt(Jc))
      Case "!"
       Jb = CSng(Val(Trim(Mid$(Sqdata(Step_Number).CMP_JP(2, i), 2))))
       TmpJb = CSng(Snd_VarDat(CInt(Jb)))
       Snd_VarDat(CInt(Jc)) = Right("00" + Hex(CInt(TmpJb)), 2)
       'デバック画面用変数の設定
       TmpJc = Snd_VarDat(CInt(Jc))
     End Select
     
     '次ステップの設定
     Next_Step = CInt(Val(Sqdata(Step_Number).CMP_JP(4, i)))
     'デバック画面の更新
     Xer = SqDebugStatusDisp(OpcInf, "Copy", Format(TmpJb, "0.00"), Format(TmpJc, "0.00"), i)
    
    Else
     '次ステップの指示なし

     FuncTmp = Left$(Sqdata(Step_Number).CMP_JP(3, i), 3)

     If FuncTmp <> "" Or FuncTmp <> Space(3) Then
      FuncTmp = Trim(FuncTmp)
     End If

     For j = 0 To 199
      If FuncTmp = Var_dat(j).Var_Name Then
       Exit For
      Else
       If j >= 199 Then
        GoTo STEP_CHECK_12
       End If
      End If
     Next j

     'If (j <= 99) Then
      Jc = j
     'Else
     ' Jc = j - 100
     'End If

     FuncTmp = Left$(Sqdata(Step_Number).CMP_JP(2, i), 3)
     
     If FuncTmp <> "" Or FuncTmp <> Space(3) Then
      FuncTmp = Trim(FuncTmp)
     End If

     For j = 0 To 199
      If FuncTmp = Var_dat(j).Var_Name Then
       Exit For
      Else
       If j >= 199 Then
        GoTo STEP_CHECK_13
       End If
      End If
     Next j

     If (j <= 99) Then
      TmpJb = OutsideSensor(j)
     Else
      TmpJb = Data_TBL(j - 100)
     End If

     If Jc <= 99 Then
      OutsideSensor(CInt(Jc)) = TmpJb
      DTB_TMP(Jc) = TmpJb
      'デバック画面用変数の設定
      TmpJc = OutsideSensor(CInt(Jc))
     Else
      Data_TBL(CInt(Jc - 100)) = TmpJb
      DTB_TMP(Jc) = TmpJb
      'デバック画面用変数の設定
      TmpJc = Data_TBL(CInt(Jc - 100))
     End If
     'Data_TBL(CInt(Jc)) = TmpJb
     'デバック画面用変数の設定
     'TmpJc = Data_TBL(CInt(Jc))
     
     GoTo STEP_CHECK_14
     
STEP_CHECK_13:
     '条件JBの識別フラグの抽出
     FuncTmp = Left$(Sqdata(Step_Number).CMP_JP(2, i), 1)
     Select Case FuncTmp
      Case "*", "S"
       Jb = CSng(Val(Trim(Mid$(Sqdata(Step_Number).CMP_JP(2, i), 2))))
       If (FuncTmp = "S") Then
        '外部センサ値をコピー
        TmpJb = OutsideSensor(CInt(Jb))
       Else
        'デバック画面用変数の設定
        TmpJb = Data_TBL(CInt(Jb))
       End If
     
       If Jc <= 99 Then
        OutsideSensor(CInt(Jc)) = TmpJb
        DTB_TMP(Jc) = TmpJb
        'デバック画面用変数の設定
        TmpJc = OutsideSensor(CInt(Jc))
       Else
        Data_TBL(CInt(Jc - 100)) = TmpJb
        DTB_TMP(Jc) = TmpJb
        'デバック画面用変数の設定
        TmpJc = Data_TBL(CInt(Jc - 100))
       End If
       'Data_TBL(CInt(Jc)) = TmpJb
       'デバック画面用変数の設定
       'TmpJc = Data_TBL(CInt(Jc))
      
      Case "0" To "9"
       ' /10は、センサ値等を小数第1位まで指定できるようにするため
       ' 小数点を追加すたため、/10は削除
       ' R1ﾗｲﾝでは、互換性を持たせるため /10を復活させる
       TmpJb = CSng(Val(Sqdata(Step_Number).CMP_JP(2, i))) / 10
     
       If Jc <= 99 Then
        OutsideSensor(CInt(Jc)) = TmpJb
        DTB_TMP(Jc) = TmpJb
        'デバック画面用変数の設定
        TmpJc = OutsideSensor(CInt(Jc))
       Else
        Data_TBL(CInt(Jc - 100)) = TmpJb
        DTB_TMP(Jc) = TmpJb
        'デバック画面用変数の設定
        TmpJc = Data_TBL(CInt(Jc - 100))
       End If
       'Data_TBL(CInt(Jc)) = TmpJb
       'デバック画面用変数の設定
       'TmpJc = Data_TBL(CInt(Jc))
      
       'タイマー設定時は1/10にしない
       'If (Jc >= CSng(90)) And (Jc <= CSng(99)) Or (Jc = CSng(50)) Then
       If (Jc >= CSng(190)) And (Jc <= CSng(199)) Or (Jc = CSng(150)) Then
        'LKﾗｲﾝ ｺﾊﾞｰｼﾞｮﾝでは 0秒～999秒 とする
        '小数点を追加すたため、*10は削除
        '\ 1! は、小数点以下を削除するため
        'Kｺﾊﾞｰｼﾞｮﾝでは旧ｼｽﾃﾑの関係上 0秒～99.9秒 とするため *10を復活させる
        
        Dim SNG1 As Single
        Dim SNG2 As Single
        
        SNG1 = Data_TBL(CInt(Jc - 100))
        'SNG2 = SNG1 \ 1!
        Data_TBL(CInt(Jc - 100)) = SNG1 * 10
        
        'Data_TBL(CInt(Jc)) = Data_TBL(CInt(Jc)) \ 1! * 10
       End If
      Case "H"
       TmpJb = CSng(Val("&H" + Right$("00" + Trim(Mid$(Sqdata(Step_Number).CMP_JP(2, i), 2)), 2)))
       
       If Jc <= 99 Then
        OutsideSensor(CInt(Jc)) = TmpJb
        DTB_TMP(Jc) = TmpJb
        'デバック画面用変数の設定
        TmpJc = OutsideSensor(CInt(Jc))
       Else
        Data_TBL(CInt(Jc - 100)) = TmpJb
        DTB_TMP(Jc) = TmpJb
        'デバック画面用変数の設定
        TmpJc = Data_TBL(CInt(Jc - 100))
       End If
       'Data_TBL(CInt(Jc)) = TmpJb
       'デバック画面用変数の設定
       'TmpJc = Data_TBL(CInt(Jc))
     
      Case "D"
       Jb = CSng(Val(Trim(Mid$(Sqdata(Step_Number).CMP_JP(2, i), 2))))
       TmpJb = CSng(Ex4_Layout(CInt(Jb)))
     
       If Jc <= 99 Then
        OutsideSensor(CInt(Jc)) = TmpJb
        DTB_TMP(Jc) = TmpJb
        'デバック画面用変数の設定
        TmpJc = OutsideSensor(CInt(Jc))
       Else
        Data_TBL(CInt(Jc - 100)) = TmpJb
        DTB_TMP(Jc) = TmpJb
        'デバック画面用変数の設定
        TmpJc = Data_TBL(CInt(Jc - 100))
       End If
       'Data_TBL(CInt(Jc)) = TmpJb
       'デバック画面用変数の設定
       'TmpJc = Data_TBL(CInt(Jc))
      
      Case "!"
       Jb = CSng(Val(Trim(Mid$(Sqdata(Step_Number).CMP_JP(2, i), 2))))
       TmpJb = Snd_VarDat(CInt(Jb))
     
       If Jc <= 99 Then
        OutsideSensor(CInt(Jc)) = TmpJb
        DTB_TMP(Jc) = TmpJb
        'デバック画面用変数の設定
        TmpJc = OutsideSensor(CInt(Jc))
       Else
        Data_TBL(CInt(Jc - 100)) = TmpJb
        DTB_TMP(Jc) = TmpJb
        'デバック画面用変数の設定
        TmpJc = Data_TBL(CInt(Jc - 100))
       End If
       'Data_TBL(CInt(Jc)) = TmpJb
       'デバック画面用変数の設定
       'TmpJc = Data_TBL(CInt(Jc))
      
     End Select
     
STEP_CHECK_14:
     'タイマーの設定
     Select Case CInt(Jc - 100)
      Case 90 To 99
       '汎用タイマー(0秒～999秒):*10は、100ms単位へ換算するため
       SysTm100((CInt(Jc - 100) Mod 90)) = CLng(Data_TBL(CInt(Jc - 100))) * 10
       'SysTm100((CInt(Jc) Mod 90)) = CLng(Data_TBL(CInt(Jc)))
      Case 50
       'サンプリングタイマー(0秒～999秒):*10は、100ms単位へ換算するため
       SysTm100(10) = CLng(Data_TBL(CInt(Jc - 100))) * 10
       'SysTm100(10) = CLng(Data_TBL(CInt(Jc)))
      Case Else
       '特に何もしない
     End Select
     '次ステップの設定
     Next_Step = CInt(Val(Sqdata(Step_Number).CMP_JP(4, i)))
     'デバック画面の更新
     Xer = SqDebugStatusDisp(OpcInf, "Copy", Format(TmpJb, "0.00"), Format(TmpJc, "0.00"), i)

    GoTo STEP_CHECK_15

STEP_CHECK_12:
     Next_Step = 0

STEP_CHECK_15:
    End If
   Case "0" To "9", "*", "H", "A", "S", "D", "!"
    'JA の設定
    If (Func = "*") Or (Func = "A") Or (Func = "S") Then
     j = CInt(Val(Trim(Mid$(Sqdata(Step_Number).CMP_JP(1, i), 2))))
     
     If (Func = "S") Then
      Ja = OutsideSensor(j)
     Else
      Ja = Data_TBL(j)
     End If
     TmpJa = Ja
     
     If (Func = "A") Then
      JaOrignal = Ja
      Ja = Abs(Ja)
     End If
    
    ElseIf (Func = "H") Then
     Ja = CSng(Val("&H" + Right$("00" + Trim(Mid$(Sqdata(Step_Number).CMP_JP(1, i), 2)), 2)))
     TmpJa = Ja
    
    ElseIf (Func = "D") Then
     j = CInt(Val(Trim(Mid$(Sqdata(Step_Number).CMP_JP(1, i), 2))))
     Ja = Ex4_Layout(j)
     TmpJa = Ja
    
    ElseIf (Func = "!") Then
     j = CInt(Val(Trim(Mid$(Sqdata(Step_Number).CMP_JP(1, i), 2))))
     Ja = Snd_VarDat(j)
     TmpJa = Ja
    
    Else
     ' R1ﾗｲﾝでは、互換性を持たせるため /10を復活させる
     Ja = CSng(Val(Sqdata(Step_Number).CMP_JP(1, i))) / 10
     TmpJa = Ja
    End If

    FuncTmp = Left$(Sqdata(Step_Number).CMP_JP(2, i), 3)

    If FuncTmp <> "" Or FuncTmp <> Space(3) Then
     FuncTmp = Trim(FuncTmp)
    End If
  
    For j = 0 To 199
     If FuncTmp = Var_dat(j).Var_Name Then
      Exit For
     Else
      If j >= 199 Then
       GoTo STEP_CHECK_22
      End If
     End If
    Next j

    If (j <= 99) Then
     Jb = OutsideSensor(j)
    Else
     Jb = Data_TBL(j - 100)
    End If

    TmpJb = Jb

    GoTo STEP_CHECK_23

STEP_CHECK_22:
    'JB の設定
    FuncTmp = Left$(Sqdata(Step_Number).CMP_JP(2, i), 1)
    
    If (FuncTmp = "*") Or (FuncTmp = "A") Or (FuncTmp = "S") Then
     j = CInt(Val(Trim(Mid$(Sqdata(Step_Number).CMP_JP(2, i), 2))))
     
     If (FuncTmp = "S") Then
      Jb = OutsideSensor(j)
     Else
      Jb = Data_TBL(j)
     End If
     
     TmpJb = Jb
     
     If (FuncTmp = "A") Then
      JbOrignal = Jb
      Jb = Abs(Jb)
     End If
    
    ElseIf (FuncTmp = "H") Then
     Jb = CSng(Val("&H" + Trim(Right$("00" + Mid$(Sqdata(Step_Number).CMP_JP(2, i), 2), 2))))
     TmpJb = Jb
    
    ElseIf (FuncTmp = "D") Then
     j = CInt(Val(Trim(Mid$(Sqdata(Step_Number).CMP_JP(2, i), 2))))
     Jb = Ex4_Layout(j)
     TmpJb = Jb
    
    ElseIf (FuncTmp = "!") Then
     j = CInt(Val(Trim(Mid$(Sqdata(Step_Number).CMP_JP(2, i), 2))))
     Jb = Snd_VarDat(j)
     TmpJb = Jb
    
    Else
     ' R1ﾗｲﾝでは、互換性を持たせるため /10を復活させる
     Jb = CSng(Val(Sqdata(Step_Number).CMP_JP(2, i))) / 10
     TmpJb = Jb
    End If
   
    SubFunc = Left$(Sqdata(Step_Number).CMP_JP(3, i), 3)

    If SubFunc <> "" Or SubFunc <> Space(3) Then
     SubFunc = Trim(SubFunc)
    End If
  
    For j = 0 To 199
     If SubFunc = Var_dat(j).Var_Name Then
      Exit For
     Else
      If j >= 199 Then
       GoTo STEP_CHECK_23
      End If
     End If
    Next j

    If (j <= 99) Then
     Jc = OutsideSensor(j)
    Else
     Jc = Data_TBL(j - 100)
    End If

    TmpJc = Jc

    GoTo STEP_CHECK_24

STEP_CHECK_23:
   'JC の設定
    SubFunc = Left$(Sqdata(Step_Number).CMP_JP(3, i), 1)
    
    If (SubFunc = "*") Or (SubFunc = "A") Or (SubFunc = "S") Then
     j = CInt(Val(Trim(Mid$(Sqdata(Step_Number).CMP_JP(3, i), 2))))
     
     If (SubFunc = "S") Then
      Jc = OutsideSensor(j)
     Else
      Jc = Data_TBL(j)
     End If
     
     TmpJc = Jc
     
     If (SubFunc = "A") Then
      Jc = Abs(Jc)
     End If
    
    ElseIf (SubFunc = "H") Then
     Jc = CSng(Val("&H" + Right$("00" + Trim(Mid$(Sqdata(Step_Number).CMP_JP(3, i), 2)), 2)))
     TmpJc = Jc
    
    ElseIf (SubFunc = "D") Then
     j = CInt(Val(Trim(Mid$(Sqdata(Step_Number).CMP_JP(3, i), 2))))
     Jc = Ex4_Layout(j)
     TmpJc = Jc
    
    ElseIf (SubFunc = "!") Then
     j = CInt(Val(Trim(Mid$(Sqdata(Step_Number).CMP_JP(3, i), 2))))
     Jc = Snd_VarDat(j)
     TmpJc = Jc
    
    Else
     ' R1ﾗｲﾝでは、互換性を持たせるため /10を復活させる
     Jc = CSng(Val(Sqdata(Step_Number).CMP_JP(3, i))) / 10
     TmpJc = Jc
    End If
    
STEP_CHECK_24:
    
    Next_Step = 0
    
    If (Func = "A") And (FuncTmp = "A") Then
     JaJb = Abs(JaOrignal - JbOrignal)
    ElseIf Sqdata(Step_Number).AbsCalc = 1 Then
     JaJb = Abs(Ja - Jb)
    Else
     JaJb = Ja - Jb
    End If
    
    If (JaJb > Jc) Then Next_Step = CInt(Val(Sqdata(Step_Number).CMP_JP(4, i)))
    If (JaJb = Jc) Then Next_Step = CInt(Val(Sqdata(Step_Number).CMP_JP(5, i)))
    If (JaJb < Jc) Then Next_Step = CInt(Val(Sqdata(Step_Number).CMP_JP(6, i)))
    
    Xer = SqDebugStatusDisp(OpcInf, Format(TmpJa, "0.00"), Format(TmpJb, "0.00"), Format(TmpJc, "0.00"), i)
   
   Case "&" 'AND計算
    'JA の設定
    Ja = CInt(Val(Trim(Mid$(Sqdata(Step_Number).CMP_JP(1, i), 2))))
     
    'JB の設定
    FuncTmp = Left$(Sqdata(Step_Number).CMP_JP(2, i), 3)

    If FuncTmp <> "" Or FuncTmp <> Space(3) Then
     FuncTmp = Trim(FuncTmp)
    End If
  
    For j = 0 To 199
     If FuncTmp = Var_dat(j).Var_Name Then
      Exit For
     Else
      If j >= 199 Then
       GoTo STEP_CHECK_31
      End If
     End If
    Next j

    If (j <= 99) Then
     Jb = OutsideSensor(j)
    Else
     Jb = Data_TBL(j - 100)
    End If

    TmpJb = Jb

    GoTo STEP_CHECK_32

STEP_CHECK_31:
    FuncTmp = Left$(Sqdata(Step_Number).CMP_JP(2, i), 1)
    
    If (FuncTmp = "*") Or (FuncTmp = "A") Or (FuncTmp = "S") Then
     j = CInt(Val(Trim(Mid$(Sqdata(Step_Number).CMP_JP(2, i), 2))))
     
     If (FuncTmp = "S") Then
      Jb = OutsideSensor(j)
     Else
      Jb = Data_TBL(j)
     End If
     
     TmpJb = Jb
     
     If (FuncTmp = "A") Then
      JbOrignal = Jb
      Jb = Abs(Jb)
     End If
    
    ElseIf (FuncTmp = "H") Then
     Jb = CSng(Val("&H" + Trim(Right$("00" + Mid$(Sqdata(Step_Number).CMP_JP(2, i), 2), 2))))
     TmpJb = Jb
    
    ElseIf (FuncTmp = "D") Then
     j = CInt(Val(Trim(Mid$(Sqdata(Step_Number).CMP_JP(2, i), 2))))
     Jb = Ex4_Layout(j)
     TmpJb = Jb
    
    ElseIf (FuncTmp = "!") Then
     j = CInt(Val(Trim(Mid$(Sqdata(Step_Number).CMP_JP(2, i), 2))))
     Jb = Snd_VarDat(j)
     TmpJb = Jb
    
    Else
     ' R1ﾗｲﾝでは、互換性を持たせるため /10を復活させる
     Jb = CSng(Val(Sqdata(Step_Number).CMP_JP(2, i))) / 10
     TmpJb = Jb
    End If
   
STEP_CHECK_32:
   'JC の設定
    SubFunc = Left$(Sqdata(Step_Number).CMP_JP(3, i), 3)

    If SubFunc <> "" Or SubFunc <> Space(3) Then
     SubFunc = Trim(SubFunc)
    End If
  
    For j = 0 To 199
     If SubFunc = Var_dat(j).Var_Name Then
      Exit For
     Else
      If j >= 199 Then
       GoTo STEP_CHECK_33
      End If
     End If
    Next j

    If (j <= 99) Then
     Jc = OutsideSensor(j)
    Else
     Jc = Data_TBL(j - 100)
    End If

    TmpJc = Jc
    GoTo STEP_CHECK_34

STEP_CHECK_33:
    SubFunc = Left$(Sqdata(Step_Number).CMP_JP(3, i), 1)
    
    If (SubFunc = "*") Or (SubFunc = "A") Or (SubFunc = "S") Then
     j = CInt(Val(Trim(Mid$(Sqdata(Step_Number).CMP_JP(3, i), 2))))
     
     If (SubFunc = "S") Then
      Jc = OutsideSensor(j)
     Else
      Jc = Data_TBL(j)
     End If
     
     TmpJc = Jc
     
     If (SubFunc = "A") Then
      Jc = Abs(Jc)
     End If
    
    ElseIf (SubFunc = "H") Then
     Jc = CSng(Val("&H" + Right$("00" + Trim(Mid$(Sqdata(Step_Number).CMP_JP(3, i), 2)), 2)))
     TmpJc = Jc
    
    ElseIf (SubFunc = "D") Then
     j = CInt(Val(Trim(Mid$(Sqdata(Step_Number).CMP_JP(3, i), 2))))
     Jc = Ex4_Layout(j)
     TmpJc = Jc
    
    ElseIf (SubFunc = "!") Then
     j = CInt(Val(Trim(Mid$(Sqdata(Step_Number).CMP_JP(3, i), 2))))
     Jc = Snd_VarDat(j)
     TmpJc = Jc
    
    Else
     ' R1ﾗｲﾝでは、互換性を持たせるため /10を復活させる
     Jc = CSng(Val(Sqdata(Step_Number).CMP_JP(3, i))) / 10
     TmpJc = Jc
    End If
    
STEP_CHECK_34:
    Next_Step = 0
    
    TmpJa = TmpJb And TmpJc
    Data_TBL(CInt(Ja)) = TmpJa
    DTB_TMP(CInt(Ja) + 100) = TmpJa
    
    Next_Step = CInt(Val(Sqdata(Step_Number).CMP_JP(4, i)))
    
    Xer = SqDebugStatusDisp(OpcInf, Format(TmpJa, "0.00"), Format(TmpJb, "0.00"), Format(TmpJc, "0.00"), i)
   
   Case "V" 'OR計算
    'JA の設定
    Ja = CInt(Val(Trim(Mid$(Sqdata(Step_Number).CMP_JP(1, i), 2))))
     
    'JB の設定
    FuncTmp = Left$(Sqdata(Step_Number).CMP_JP(2, i), 3)

    If FuncTmp <> "" Or FuncTmp <> Space(3) Then
     FuncTmp = Trim(FuncTmp)
    End If
  
    For j = 0 To 199
     If FuncTmp = Var_dat(j).Var_Name Then
      Exit For
     Else
      If j >= 199 Then
       GoTo STEP_CHECK_41
      End If
     End If
    Next j

    If (j <= 99) Then
     Jb = OutsideSensor(j)
    Else
     Jb = Data_TBL(j - 100)
    End If

    TmpJb = Jb

    GoTo STEP_CHECK_42

STEP_CHECK_41:
    FuncTmp = Left$(Sqdata(Step_Number).CMP_JP(2, i), 1)
    
    If (FuncTmp = "*") Or (FuncTmp = "A") Or (FuncTmp = "S") Then
     j = CInt(Val(Trim(Mid$(Sqdata(Step_Number).CMP_JP(2, i), 2))))
     
     If (FuncTmp = "S") Then
      Jb = OutsideSensor(j)
     Else
      Jb = Data_TBL(j)
     End If
     
     TmpJb = Jb
     
     If (FuncTmp = "A") Then
      JbOrignal = Jb
      Jb = Abs(Jb)
     End If
    
    ElseIf (FuncTmp = "H") Then
     Jb = CSng(Val("&H" + Trim(Right$("00" + Mid$(Sqdata(Step_Number).CMP_JP(2, i), 2), 2))))
     TmpJb = Jb
    
    ElseIf (FuncTmp = "D") Then
     j = CInt(Val(Trim(Mid$(Sqdata(Step_Number).CMP_JP(2, i), 2))))
     Jb = Ex4_Layout(j)
     TmpJb = Jb
    
    ElseIf (FuncTmp = "!") Then
     j = CInt(Val(Trim(Mid$(Sqdata(Step_Number).CMP_JP(2, i), 2))))
     Jb = Snd_VarDat(j)
     TmpJb = Jb
    
    Else
     ' R1ﾗｲﾝでは、互換性を持たせるため /10を復活させる
     Jb = CSng(Val(Sqdata(Step_Number).CMP_JP(2, i))) / 10
     TmpJb = Jb
    End If
   
STEP_CHECK_42:
   'JC の設定
    SubFunc = Left$(Sqdata(Step_Number).CMP_JP(3, i), 3)

    If SubFunc <> "" Or SubFunc <> Space(3) Then
     SubFunc = Trim(SubFunc)
    End If
  
    For j = 0 To 199
     If SubFunc = Var_dat(j).Var_Name Then
      Exit For
     Else
      If j >= 199 Then
       GoTo STEP_CHECK_43
      End If
     End If
    Next j

    If (j <= 99) Then
     Jc = OutsideSensor(j)
    Else
     Jc = Data_TBL(j - 100)
    End If

    TmpJc = Jc
    GoTo STEP_CHECK_44

STEP_CHECK_43:
    SubFunc = Left$(Sqdata(Step_Number).CMP_JP(3, i), 1)
    
    If (SubFunc = "*") Or (SubFunc = "A") Or (SubFunc = "S") Then
     j = CInt(Val(Trim(Mid$(Sqdata(Step_Number).CMP_JP(3, i), 2))))
     
     If (SubFunc = "S") Then
      Jc = OutsideSensor(j)
     Else
      Jc = Data_TBL(j)
     End If
     
     TmpJc = Jc
     
     If (SubFunc = "A") Then
      Jc = Abs(Jc)
     End If
    
    ElseIf (SubFunc = "H") Then
     Jc = CSng(Val("&H" + Right$("00" + Trim(Mid$(Sqdata(Step_Number).CMP_JP(3, i), 2)), 2)))
     TmpJc = Jc
    
    ElseIf (SubFunc = "D") Then
     j = CInt(Val(Trim(Mid$(Sqdata(Step_Number).CMP_JP(3, i), 2))))
     Jc = Ex4_Layout(j)
     TmpJc = Jc
    
    ElseIf (SubFunc = "!") Then
     j = CInt(Val(Trim(Mid$(Sqdata(Step_Number).CMP_JP(3, i), 2))))
     Jc = Snd_VarDat(j)
     TmpJc = Jc
    
    Else
     ' R1ﾗｲﾝでは、互換性を持たせるため /10を復活させる
     Jc = CSng(Val(Sqdata(Step_Number).CMP_JP(3, i))) / 10
     TmpJc = Jc
    End If
    
STEP_CHECK_44:
    Next_Step = 0
    
    TmpJa = TmpJb Or TmpJc
    Data_TBL(CInt(Ja)) = TmpJa
    DTB_TMP(CInt(Ja) + 100) = TmpJa
    
    Next_Step = CInt(Val(Sqdata(Step_Number).CMP_JP(4, i)))
    
    Xer = SqDebugStatusDisp(OpcInf, Format(TmpJa, "0.00"), Format(TmpJb, "0.00"), Format(TmpJc, "0.00"), i)
   
   Case "+" '足し算
    'JA の設定
    Ja = CInt(Val(Trim(Mid$(Sqdata(Step_Number).CMP_JP(1, i), 2))))
     
    'JB の設定
    FuncTmp = Left$(Sqdata(Step_Number).CMP_JP(2, i), 3)

    If FuncTmp <> "" Or FuncTmp <> Space(3) Then
     FuncTmp = Trim(FuncTmp)
    End If
  
    For j = 0 To 199
     If FuncTmp = Var_dat(j).Var_Name Then
      Exit For
     Else
      If j >= 199 Then
       GoTo STEP_CHECK_51
      End If
     End If
    Next j

    If (j <= 99) Then
     Jb = OutsideSensor(j)
    Else
     Jb = Data_TBL(j - 100)
    End If

    TmpJb = Jb

    GoTo STEP_CHECK_52

STEP_CHECK_51:
    FuncTmp = Left$(Sqdata(Step_Number).CMP_JP(2, i), 1)
    
    If (FuncTmp = "*") Or (FuncTmp = "A") Or (FuncTmp = "S") Then
     j = CInt(Val(Trim(Mid$(Sqdata(Step_Number).CMP_JP(2, i), 2))))
     
     If (FuncTmp = "S") Then
      Jb = OutsideSensor(j)
     Else
      Jb = Data_TBL(j)
     End If
     
     TmpJb = Jb
     
     If (FuncTmp = "A") Then
      JbOrignal = Jb
      Jb = Abs(Jb)
     End If
    
    ElseIf (FuncTmp = "H") Then
     Jb = CSng(Val("&H" + Trim(Right$("00" + Mid$(Sqdata(Step_Number).CMP_JP(2, i), 2), 2))))
     TmpJb = Jb
    
    ElseIf (FuncTmp = "D") Then
     j = CInt(Val(Trim(Mid$(Sqdata(Step_Number).CMP_JP(2, i), 2))))
     Jb = Ex4_Layout(j)
     TmpJb = Jb
    
    ElseIf (FuncTmp = "!") Then
     j = CInt(Val(Trim(Mid$(Sqdata(Step_Number).CMP_JP(2, i), 2))))
     Jb = Snd_VarDat(j)
     TmpJb = Jb
    
    Else
     ' R1ﾗｲﾝでは、互換性を持たせるため /10を復活させる
     Jb = CSng(Val(Sqdata(Step_Number).CMP_JP(2, i))) / 10
     TmpJb = Jb
    End If
   
STEP_CHECK_52:
   'JC の設定
    SubFunc = Left$(Sqdata(Step_Number).CMP_JP(3, i), 3)

    If SubFunc <> "" Or SubFunc <> Space(3) Then
     SubFunc = Trim(SubFunc)
    End If
  
    For j = 0 To 199
     If SubFunc = Var_dat(j).Var_Name Then
      Exit For
     Else
      If j >= 199 Then
       GoTo STEP_CHECK_53
      End If
     End If
    Next j

    If (j <= 99) Then
     Jc = OutsideSensor(j)
    Else
     Jc = Data_TBL(j - 100)
    End If

    TmpJc = Jc
    GoTo STEP_CHECK_54

STEP_CHECK_53:
    SubFunc = Left$(Sqdata(Step_Number).CMP_JP(3, i), 1)
    
    If (SubFunc = "*") Or (SubFunc = "A") Or (SubFunc = "S") Then
     j = CInt(Val(Trim(Mid$(Sqdata(Step_Number).CMP_JP(3, i), 2))))
     
     If (SubFunc = "S") Then
      Jc = OutsideSensor(j)
     Else
      Jc = Data_TBL(j)
     End If
     
     TmpJc = Jc
     
     If (SubFunc = "A") Then
      Jc = Abs(Jc)
     End If
    
    ElseIf (SubFunc = "H") Then
     Jc = CSng(Val("&H" + Right$("00" + Trim(Mid$(Sqdata(Step_Number).CMP_JP(3, i), 2)), 2)))
     TmpJc = Jc
    
    ElseIf (SubFunc = "D") Then
     j = CInt(Val(Trim(Mid$(Sqdata(Step_Number).CMP_JP(3, i), 2))))
     Jc = Ex4_Layout(j)
     TmpJc = Jc
    
    ElseIf (SubFunc = "!") Then
     j = CInt(Val(Trim(Mid$(Sqdata(Step_Number).CMP_JP(3, i), 2))))
     Jc = Snd_VarDat(j)
     TmpJc = Jc
    
    Else
     ' R1ﾗｲﾝでは、互換性を持たせるため /10を復活させる
     Jc = CSng(Val(Sqdata(Step_Number).CMP_JP(3, i))) / 10
     TmpJc = Jc
    End If
    
STEP_CHECK_54:
    Next_Step = 0
    
    TmpJa = TmpJb + TmpJc
    Data_TBL(CInt(Ja)) = TmpJa
    DTB_TMP(CInt(Ja) + 100) = TmpJa
    
    Next_Step = CInt(Val(Sqdata(Step_Number).CMP_JP(4, i)))
    
    Xer = SqDebugStatusDisp(OpcInf, Format(TmpJa, "0.00"), Format(TmpJb, "0.00"), Format(TmpJc, "0.00"), i)
   
   Case "-" '引き算
    'JA の設定
    Ja = CInt(Val(Trim(Mid$(Sqdata(Step_Number).CMP_JP(1, i), 2))))
     
    'JB の設定
    FuncTmp = Left$(Sqdata(Step_Number).CMP_JP(2, i), 3)

    If FuncTmp <> "" Or FuncTmp <> Space(3) Then
     FuncTmp = Trim(FuncTmp)
    End If
  
    For j = 0 To 199
     If FuncTmp = Var_dat(j).Var_Name Then
      Exit For
     Else
      If j >= 199 Then
       GoTo STEP_CHECK_61
      End If
     End If
    Next j

    If (j <= 99) Then
     Jb = OutsideSensor(j)
    Else
     Jb = Data_TBL(j - 100)
    End If

    TmpJb = Jb

    GoTo STEP_CHECK_62

STEP_CHECK_61:
    FuncTmp = Left$(Sqdata(Step_Number).CMP_JP(2, i), 1)
    
    If (FuncTmp = "*") Or (FuncTmp = "A") Or (FuncTmp = "S") Then
     j = CInt(Val(Trim(Mid$(Sqdata(Step_Number).CMP_JP(2, i), 2))))
     
     If (FuncTmp = "S") Then
      Jb = OutsideSensor(j)
     Else
      Jb = Data_TBL(j)
     End If
     
     TmpJb = Jb
     
     If (FuncTmp = "A") Then
      JbOrignal = Jb
      Jb = Abs(Jb)
     End If
    
    ElseIf (FuncTmp = "H") Then
     Jb = CSng(Val("&H" + Trim(Right$("00" + Mid$(Sqdata(Step_Number).CMP_JP(2, i), 2), 2))))
     TmpJb = Jb
    
    ElseIf (FuncTmp = "D") Then
     j = CInt(Val(Trim(Mid$(Sqdata(Step_Number).CMP_JP(2, i), 2))))
     Jb = Ex4_Layout(j)
     TmpJb = Jb
    
    ElseIf (FuncTmp = "!") Then
     j = CInt(Val(Trim(Mid$(Sqdata(Step_Number).CMP_JP(2, i), 2))))
     Jb = Snd_VarDat(j)
     TmpJb = Jb
    
    Else
     ' R1ﾗｲﾝでは、互換性を持たせるため /10を復活させる
     Jb = CSng(Val(Sqdata(Step_Number).CMP_JP(2, i))) / 10
     TmpJb = Jb
    End If
   
STEP_CHECK_62:
   'JC の設定
    SubFunc = Left$(Sqdata(Step_Number).CMP_JP(3, i), 3)

    If SubFunc <> "" Or SubFunc <> Space(3) Then
     SubFunc = Trim(SubFunc)
    End If
  
    For j = 0 To 199
     If SubFunc = Var_dat(j).Var_Name Then
      Exit For
     Else
      If j >= 199 Then
       GoTo STEP_CHECK_63
      End If
     End If
    Next j

    If (j <= 99) Then
     Jc = OutsideSensor(j)
    Else
     Jc = Data_TBL(j - 100)
    End If

    TmpJc = Jc
    GoTo STEP_CHECK_64

STEP_CHECK_63:
    SubFunc = Left$(Sqdata(Step_Number).CMP_JP(3, i), 1)
    
    If (SubFunc = "*") Or (SubFunc = "A") Or (SubFunc = "S") Then
     j = CInt(Val(Trim(Mid$(Sqdata(Step_Number).CMP_JP(3, i), 2))))
     
     If (SubFunc = "S") Then
      Jc = OutsideSensor(j)
     Else
      Jc = Data_TBL(j)
     End If
     
     TmpJc = Jc
     
     If (SubFunc = "A") Then
      Jc = Abs(Jc)
     End If
    
    ElseIf (SubFunc = "H") Then
     Jc = CSng(Val("&H" + Right$("00" + Trim(Mid$(Sqdata(Step_Number).CMP_JP(3, i), 2)), 2)))
     TmpJc = Jc
    
    ElseIf (SubFunc = "D") Then
     j = CInt(Val(Trim(Mid$(Sqdata(Step_Number).CMP_JP(3, i), 2))))
     Jc = Ex4_Layout(j)
     TmpJc = Jc
    
    ElseIf (SubFunc = "!") Then
     j = CInt(Val(Trim(Mid$(Sqdata(Step_Number).CMP_JP(3, i), 2))))
     Jc = Snd_VarDat(j)
     TmpJc = Jc
    
    Else
     ' R1ﾗｲﾝでは、互換性を持たせるため /10を復活させる
     Jc = CSng(Val(Sqdata(Step_Number).CMP_JP(3, i))) / 10
     TmpJc = Jc
    End If
    
STEP_CHECK_64:
    Next_Step = 0
    
    TmpJa = TmpJb - TmpJc
    Data_TBL(CInt(Ja)) = TmpJa
    DTB_TMP(CInt(Ja) + 100) = TmpJa
    
    Next_Step = CInt(Val(Sqdata(Step_Number).CMP_JP(4, i)))
    
    Xer = SqDebugStatusDisp(OpcInf, Format(TmpJa, "0.00"), Format(TmpJb, "0.00"), Format(TmpJc, "0.00"), i)
   
   Case "X" '掛け算
    'JA の設定
    Ja = CInt(Val(Trim(Mid$(Sqdata(Step_Number).CMP_JP(1, i), 2))))
     
    'JB の設定
    FuncTmp = Left$(Sqdata(Step_Number).CMP_JP(2, i), 3)

    If FuncTmp <> "" Or FuncTmp <> Space(3) Then
     FuncTmp = Trim(FuncTmp)
    End If
  
    For j = 0 To 199
     If FuncTmp = Var_dat(j).Var_Name Then
      Exit For
     Else
      If j >= 199 Then
       GoTo STEP_CHECK_71
      End If
     End If
    Next j

    If (j <= 99) Then
     Jb = OutsideSensor(j)
    Else
     Jb = Data_TBL(j - 100)
    End If

    TmpJb = Jb

    GoTo STEP_CHECK_72

STEP_CHECK_71:
    FuncTmp = Left$(Sqdata(Step_Number).CMP_JP(2, i), 1)
    
    If (FuncTmp = "*") Or (FuncTmp = "A") Or (FuncTmp = "S") Then
     j = CInt(Val(Trim(Mid$(Sqdata(Step_Number).CMP_JP(2, i), 2))))
     
     If (FuncTmp = "S") Then
      Jb = OutsideSensor(j)
     Else
      Jb = Data_TBL(j)
     End If
     
     TmpJb = Jb
     
     If (FuncTmp = "A") Then
      JbOrignal = Jb
      Jb = Abs(Jb)
     End If
    
    ElseIf (FuncTmp = "H") Then
     Jb = CSng(Val("&H" + Trim(Right$("00" + Mid$(Sqdata(Step_Number).CMP_JP(2, i), 2), 2))))
     TmpJb = Jb
    
    ElseIf (FuncTmp = "D") Then
     j = CInt(Val(Trim(Mid$(Sqdata(Step_Number).CMP_JP(2, i), 2))))
     Jb = Ex4_Layout(j)
     TmpJb = Jb
    
    ElseIf (FuncTmp = "!") Then
     j = CInt(Val(Trim(Mid$(Sqdata(Step_Number).CMP_JP(2, i), 2))))
     Jb = Snd_VarDat(j)
     TmpJb = Jb
    
    Else
     ' R1ﾗｲﾝでは、互換性を持たせるため /10を復活させる
     Jb = CSng(Val(Sqdata(Step_Number).CMP_JP(2, i))) / 10
     TmpJb = Jb
    End If
   
STEP_CHECK_72:
   'JC の設定
    SubFunc = Left$(Sqdata(Step_Number).CMP_JP(3, i), 3)

    If SubFunc <> "" Or SubFunc <> Space(3) Then
     SubFunc = Trim(SubFunc)
    End If
  
    For j = 0 To 199
     If SubFunc = Var_dat(j).Var_Name Then
      Exit For
     Else
      If j >= 199 Then
       GoTo STEP_CHECK_73
      End If
     End If
    Next j

    If (j <= 99) Then
     Jc = OutsideSensor(j)
    Else
     Jc = Data_TBL(j - 100)
    End If

    TmpJc = Jc
    GoTo STEP_CHECK_74

STEP_CHECK_73:
    SubFunc = Left$(Sqdata(Step_Number).CMP_JP(3, i), 1)
    
    If (SubFunc = "*") Or (SubFunc = "A") Or (SubFunc = "S") Then
     j = CInt(Val(Trim(Mid$(Sqdata(Step_Number).CMP_JP(3, i), 2))))
     
     If (SubFunc = "S") Then
      Jc = OutsideSensor(j)
     Else
      Jc = Data_TBL(j)
     End If
     
     TmpJc = Jc
     
     If (SubFunc = "A") Then
      Jc = Abs(Jc)
     End If
    
    ElseIf (SubFunc = "H") Then
     Jc = CSng(Val("&H" + Right$("00" + Trim(Mid$(Sqdata(Step_Number).CMP_JP(3, i), 2)), 2)))
     TmpJc = Jc
    
    ElseIf (SubFunc = "D") Then
     j = CInt(Val(Trim(Mid$(Sqdata(Step_Number).CMP_JP(3, i), 2))))
     Jc = Ex4_Layout(j)
     TmpJc = Jc
    
    ElseIf (SubFunc = "!") Then
     j = CInt(Val(Trim(Mid$(Sqdata(Step_Number).CMP_JP(3, i), 2))))
     Jc = Snd_VarDat(j)
     TmpJc = Jc
    
    Else
     ' R1ﾗｲﾝでは、互換性を持たせるため /10を復活させる
     Jc = CSng(Val(Sqdata(Step_Number).CMP_JP(3, i))) / 10
     TmpJc = Jc
    End If
    
STEP_CHECK_74:
    Next_Step = 0
    
    TmpJa = TmpJb * TmpJc
    Data_TBL(CInt(Ja)) = TmpJa
    DTB_TMP(CInt(Ja) + 100) = TmpJa
    
    Next_Step = CInt(Val(Sqdata(Step_Number).CMP_JP(4, i)))
    
    Xer = SqDebugStatusDisp(OpcInf, Format(TmpJa, "0.00"), Format(TmpJb, "0.00"), Format(TmpJc, "0.00"), i)
   
   Case "/" '割り算
    'JA の設定
    Ja = CInt(Val(Trim(Mid$(Sqdata(Step_Number).CMP_JP(1, i), 2))))
     
    'JB の設定
    FuncTmp = Left$(Sqdata(Step_Number).CMP_JP(2, i), 3)

    If FuncTmp <> "" Or FuncTmp <> Space(3) Then
     FuncTmp = Trim(FuncTmp)
    End If
  
    For j = 0 To 199
     If FuncTmp = Var_dat(j).Var_Name Then
      Exit For
     Else
      If j >= 199 Then
       GoTo STEP_CHECK_81
      End If
     End If
    Next j

    If (j <= 99) Then
     Jb = OutsideSensor(j)
    Else
     Jb = Data_TBL(j - 100)
    End If

    TmpJb = Jb

    GoTo STEP_CHECK_82

STEP_CHECK_81:
    FuncTmp = Left$(Sqdata(Step_Number).CMP_JP(2, i), 1)
    
    If (FuncTmp = "*") Or (FuncTmp = "A") Or (FuncTmp = "S") Then
     j = CInt(Val(Trim(Mid$(Sqdata(Step_Number).CMP_JP(2, i), 2))))
     
     If (FuncTmp = "S") Then
      Jb = OutsideSensor(j)
     Else
      Jb = Data_TBL(j)
     End If
     
     TmpJb = Jb
     
     If (FuncTmp = "A") Then
      JbOrignal = Jb
      Jb = Abs(Jb)
     End If
    
    ElseIf (FuncTmp = "H") Then
     Jb = CSng(Val("&H" + Trim(Right$("00" + Mid$(Sqdata(Step_Number).CMP_JP(2, i), 2), 2))))
     TmpJb = Jb
    
    ElseIf (FuncTmp = "D") Then
     j = CInt(Val(Trim(Mid$(Sqdata(Step_Number).CMP_JP(2, i), 2))))
     Jb = Ex4_Layout(j)
     TmpJb = Jb
    
    ElseIf (FuncTmp = "!") Then
     j = CInt(Val(Trim(Mid$(Sqdata(Step_Number).CMP_JP(2, i), 2))))
     Jb = Snd_VarDat(j)
     TmpJb = Jb
    
    Else
     ' R1ﾗｲﾝでは、互換性を持たせるため /10を復活させる
     Jb = CSng(Val(Sqdata(Step_Number).CMP_JP(2, i))) / 10
     TmpJb = Jb
    End If
   
STEP_CHECK_82:
   'JC の設定
    SubFunc = Left$(Sqdata(Step_Number).CMP_JP(3, i), 3)

    If SubFunc <> "" Or SubFunc <> Space(3) Then
     SubFunc = Trim(SubFunc)
    End If
  
    For j = 0 To 199
     If SubFunc = Var_dat(j).Var_Name Then
      Exit For
     Else
      If j >= 199 Then
       GoTo STEP_CHECK_83
      End If
     End If
    Next j

    If (j <= 99) Then
     Jc = OutsideSensor(j)
    Else
     Jc = Data_TBL(j - 100)
    End If

    TmpJc = Jc
    GoTo STEP_CHECK_84

STEP_CHECK_83:
    SubFunc = Left$(Sqdata(Step_Number).CMP_JP(3, i), 1)
    
    If (SubFunc = "*") Or (SubFunc = "A") Or (SubFunc = "S") Then
     j = CInt(Val(Trim(Mid$(Sqdata(Step_Number).CMP_JP(3, i), 2))))
     
     If (SubFunc = "S") Then
      Jc = OutsideSensor(j)
     Else
      Jc = Data_TBL(j)
     End If
     
     TmpJc = Jc
     
     If (SubFunc = "A") Then
      Jc = Abs(Jc)
     End If
    
    ElseIf (SubFunc = "H") Then
     Jc = CSng(Val("&H" + Right$("00" + Trim(Mid$(Sqdata(Step_Number).CMP_JP(3, i), 2)), 2)))
     TmpJc = Jc
    
    ElseIf (SubFunc = "D") Then
     j = CInt(Val(Trim(Mid$(Sqdata(Step_Number).CMP_JP(3, i), 2))))
     Jc = Ex4_Layout(j)
     TmpJc = Jc
    
    ElseIf (SubFunc = "!") Then
     j = CInt(Val(Trim(Mid$(Sqdata(Step_Number).CMP_JP(3, i), 2))))
     Jc = Snd_VarDat(j)
     TmpJc = Jc
    
    Else
     ' R1ﾗｲﾝでは、互換性を持たせるため /10を復活させる
     Jc = CSng(Val(Sqdata(Step_Number).CMP_JP(3, i))) / 10
     TmpJc = Jc
    End If
    
STEP_CHECK_84:
    Next_Step = 0
    
    TmpJa = TmpJb / TmpJc
    Data_TBL(CInt(Ja)) = TmpJa
    DTB_TMP(CInt(Ja) + 100) = TmpJa
    
    Next_Step = CInt(Val(Sqdata(Step_Number).CMP_JP(4, i)))
    
    Xer = SqDebugStatusDisp(OpcInf, Format(TmpJa, "0.00"), Format(TmpJb, "0.00"), Format(TmpJc, "0.00"), i)
   
   Case " "
    '空白の場合は、条件式の指示が終了したと判断する。
    Xer = SqDebugStatusDisp(OpcInf, "", "", "", i)
    Exit For
   Case Else
    '不明な識別子の場合は、もう一度、同じステップを実施する。
    Next_Step = Step_Number
    'デバック画面の更新(値の表示は空白にする)
    Xer = SqDebugStatusDisp(OpcInf, "", "", "", i)
  End Select
  
STEP_CHECK_6:
 
  DispJa(i) = TmpJa
  DispJb(i) = TmpJb
  DispJc(i) = TmpJc
 
  DispJd(i) = Trim(Sqdata(Step_Number).CMP_JP(4, i))
  DispJe(i) = Trim(Sqdata(Step_Number).CMP_JP(5, i))
  DispJf(i) = Trim(Sqdata(Step_Number).CMP_JP(6, i))
 
  HugouCalc i
  
  '次ステップ指示がある場合
  If (Next_Step > 0) Then
   '条件判定処理の終了
   Exit For
  End If
  
 Next i
 'デバック画面の不要部分の消去
 If (i < 3) Then
  For j = i + 1 To 3
   Xer = SqDebugStatusDisp(OpcInf, "", "", "", j)
  Next j
 End If
RT_Step5:
 
 'sampling log data setting
 OPCCODE = 0
 
 'ｽﾃｯﾌﾟﾎﾞﾀﾝを押した場合
 'j = CInt(Val("0" + Trim(Sqdata(Step_Number).StepSW_JP)))
 'If (StepSW = True) And (j > 0) Then
 ' Next_Step = j
 'End If
 '強制ｼﾞｬﾝﾌﾟの場合
 'j = CInt(Val("0" + Trim(Sqdata(Step_Number).GoNext)))
 'If (j > 0) Then
 ' Next_Step = j
 'End If
 'ジャンプ先の指定無しの場合、再度同じステップを実行する。
 If (Next_Step <= 0) Then
  Next_Step = Step_Number
 End If

 If Step_Number < Next_Step Then
  Dim strbuf As String
 
  SMPLOG_STEP(SMPLOG_COUNTER) = CStr(Step_Number)
  SMPLOG_MODE(SMPLOG_COUNTER) = Format(CStr(Sqdata(Step_Number).Mode_No), "000")

  For i = 1 To 32
   SMPLOG_AD(i, SMPLOG_COUNTER) = CStr(AdSmpData(i - 1))
  Next i

  'SMPLOG_RCV(i)はすでに入力済み
 
  For i = 0 To 199
   If (i <= 99) Then
    strbuf = CStr(OutsideSensor(i))
   Else
    strbuf = CStr(Data_TBL(i - 100))
   End If
   SMPLOG_VAR(i + 1, SMPLOG_COUNTER) = strbuf
  Next i

  SMPLOG_COUNTER = SMPLOG_COUNTER + 1
 End If

RT_Step6:
 '正常/異常の情報取得
 'normal/abnormal setting
 Select Case Data_TBL(89)
  Case 1
   '検査OK
   RtJudgeOK = True
   RtJudgeNG = False
   RtEnd = 1
   KensaNG = 0
   PlcOut.RefCharge = 0
  
   '060729
   If Plc_UsefulFlg = 0 Then
    PlcInp.DoTest = False
   End If
  
  Case 2
   '検査NG
   RtJudgeOK = False
   RtJudgeNG = True
   RtEnd = 2
   KensaNG = 1
   
   '060729
   If Plc_UsefulFlg = 0 Then
    PlcInp.DoTest = False
   End If
  
  Case 3
   '検査一時中断→重大検査異常に変更
   RtJudgeOK = False
   RtJudgeNG = True
   RtEnd = 2
   KensaNG = 1
   
   '060729
   If Plc_UsefulFlg = 0 Then
    PlcInp.DoTest = False
   End If
   
   Dim strTime As String
   
   '重大異常ファイルのオープン
   Open_Blist
   
   '異常データをファイルに書き込む
   For i = 0 To 99
    '20070710 修正
    'If Blist_Hata(i) = 0 Or Blist_Hata(i) = "" Then
    If Blist_Hata(i) = 0 Then
    
     'バッファに書き込みエリアが存在している場合
     Blist_Hata(i) = CInt(Format(ModelBaseDB.Number, "0000"))
     Blist_Kiban(i) = KishuRunNo
     Blist_Error(i) = OpcInf.ErrCode

'20070710 日付時刻形式処理改善
'     If Left$(Date, 2) = "20" Then
'      Blist_Date(i) = Date
'     Else
'      Blist_Date(i) = "20" + CStr(Date)
'     End If
'
'     strTime = Format(Time, "HH:mm:ss")
'
'     Blist_Time(i) = Left$(strTime, 2) + ":" + Mid$(strTime, 4, 2)
     Blist_Date(i) = Format(Date, "yyyy/MM/dd")
     Blist_Time(i) = Format(Time, "HH:mm")
     Save_Blist
     
     Exit For
    Else
     If i = 99 Then
      'エリアに書き込みエリアがない場合
       Shift_Blist
       
       Blist_Hata(i) = CInt(Format(ModelBaseDB.Number, "0000"))
       Blist_Kiban(i) = KishuRunNo
       Blist_Error(i) = OpcInf.ErrCode

'20070710 日付時刻形式処理改善
'       If Left$(Date, 2) = "20" Then
'        Blist_Date(i) = Date
'       Else
'        Blist_Date(i) = "20" + CStr(Date)
'       End If
'
'       strTime = Format(Time, "HH:mm:ss")
'
'       Blist_Time(i) = Left$(strTime, 2) + ":" + Mid$(strTime, 4, 2)
       Blist_Date(i) = Format(Date, "yyyy/MM/dd")
       Blist_Time(i) = Format(Time, "HH:mm")

       Save_Blist
     End If
    End If
   
   Next i
  
  Case Else
   '特になし
 End Select
 
 If PlcInp.RtJudgeNG = True Then
  KensaNG = 1
 End If
 
 '異常コードの設定
 If (RtJudgeNG = True) And (OpcInf.ErrCode = 0) Then
' If (RtJudgeNG = True) And (Data_TBL(17) = 0) Then
  '任意に設定したエラー情報
  Test_ErrCode = CInt(Val(Sqdata(Step_Number).Err_Code))
  '任意又は設備異常時は、キーワードを無に設定する
  OpcInf.KeyWordOfErr = ""
 ElseIf (OpcInf.ErrCode > 0) Then
' ElseIf (Data_TBL(17) > 0) Then
  '製品情報中のエラー情報(最優先)
  Test_ErrCode = OpcInf.ErrCode
  'Test_ErrCode = Data_TBL(17)
 Else
  'ﾌﾟﾛｸﾞﾗﾑ上で設定したｴﾗｰｺｰﾄﾞ
  Test_ErrCode = ErrCodeSystem
  '任意又は設備異常時は、キーワードを無に設定する
  OpcInf.KeyWordOfErr = ""
 End If
 'エラーコード発生時、保護装置エラー以外は、全て異常終了させる(DIT EX4のみ)
 'If (CheckerSel = 3) And (Test_ErrCode > 0) And (Test_ErrCode <> 48) Then
 ' RtEnd = 2
 'End If
 '検査結果の判定が確定した段階で保存処理を実施する
 '電源制御ﾌﾗｸﾞの保存(63ﾁｪｯｶｰの制御用変数)
 TestVoltFlgOld = Sqdata(Step_Number).Vlt_FL
EXXD:
 'program end
 '検査停止直後に実施すべき処理（検査記録の保存等）
 If ((DoTestOld = True) And (PlcInp.DoTest = False)) And (SaveEndFlg = False) Then
  '機種名・機番
  ModelSaveDB.ST = Format$(PlcInp.StationNo, "0")
  ModelSaveDB.HataNo = Format(ModelBaseDB.Number, "0000")
  ModelSaveDB.Name = ModelBaseDB.Name
  ModelSaveDB.RunNo = KishuRunNo
  '検査開始時間
  'ModelSaveDB.StartDate = Format(StartTime, "yyyy/mm/dd")
  'ModelSaveDB.StartTime = Format(StartTime, "hh:mm:ss")
  'ModelSaveDB.EndDate = Format(Date, "yyyy/mm/dd")
  'ModelSaveDB.EndTime = Format(Time, "hh:mm:ss")
  
  Dim strdate As String
  
  '20070710 日付時刻処理改善
  'Select Case Language
  'Case 0
  ' If Left(StartDate, 2) <> "20" Then
  '  'ModelSaveDB.StartDate = "20" + StartDate
  '  ModelSaveDB.StartDate = Right(StartDate, 2) + "/" + Mid(StartDate, 4, 2) + "/" + "20" + Left(StartDate, 2)
  ' Else
  '  'ModelSaveDB.StartDate = StartDate
  '  ModelSaveDB.StartDate = Right(StartDate, 2) + "/" + Mid(StartDate, 6, 2) + "/" + Left(StartDate, 4)
  ' End If
  '
  ' ModelSaveDB.StartTime = StartTime
  '
  ' strdate = Date
  ' If Left(strdate, 2) <> "20" Then
  '  'ModelSaveDB.EndDate = "20" + strdate
  '  ModelSaveDB.EndDate = Right(strdate, 2) + "/" + Mid(strdate, 4, 2) + "/" + "20" + Left(strdate, 2)
  ' Else
  '  'ModelSaveDB.EndDate = strdate
  '  ModelSaveDB.EndDate = Right(strdate, 2) + "/" + Mid(strdate, 6, 2) + "/" + Left(strdate, 4)
  ' End If
  'Case Else
  ' If Mid(StartDate, 7, 2) <> "20" Then
  '  ModelSaveDB.StartDate = Left(StartDate, 6) + "20" + Right(StartDate, 2)
  ' Else
  '  ModelSaveDB.StartDate = StartDate
  ' End If
  '
  ' ModelSaveDB.StartTime = StartTime
  '
  '
  ' strdate = Date
  ' If Left(strdate, 2) <> "20" Then
  '  ModelSaveDB.EndDate = "20" + Left(strdate, 6) + "20" + Right(strdate, 2)
  ' Else
  '  ModelSaveDB.EndDate = strdate
  ' End If
  'End Select
  
  EndDateTime = Now
  
  Select Case Language
  Case 0
   ModelSaveDB.StartDate = Format(StartDateTime, "yyyy/MM/dd")
   ModelSaveDB.StartTime = Format(StartDateTime, "HH:mm:ss")
   ModelSaveDB.EndDate = Format(EndDateTime, "yyyy/MM/dd")
   ModelSaveDB.EndTime = Format(EndDateTime, "HH:mm:ss")
  Case Else
   ModelSaveDB.StartDate = Format(StartDateTime, "dd/MM/yyyy")
   ModelSaveDB.StartTime = Format(StartDateTime, "HH:mm:ss")
   ModelSaveDB.EndDate = Format(EndDateTime, "dd/MM/yyyy")
   ModelSaveDB.EndTime = Format(EndDateTime, "HH:mm:ss")
  End Select
  
  '20070710 検査時間の算出誤差をなくす
  'ModelSaveDB.CT = Format(CheckTimes, "000")
  ModelSaveDB.CT = Format(DateDiff("s", StartDateTime, EndDateTime), "0000")
  
  'ModelSaveDB.Freq = ModelBaseDB.Freq
  
  '050729 電源盤から５０Ｈｚ／６０Ｈｚ情報をセーブするように変更
  
  If (PlcInp.Hz50 = 1) And (PlcInp.Hz60 = 0) Then
   ModelSaveDB.Freq = "50Hz"
  ElseIf (PlcInp.Hz50 = 0) And (PlcInp.Hz60 = 1) Then
   ModelSaveDB.Freq = "60Hz"
  Else
   ModelSaveDB.Freq = "0"
  End If
  
  
  '運転停止ボタン等を押した場合の検査結果の更新処理
  If (RtJudgeOK = False) Then
   '異常ﾌﾗｸﾞを設定する
   RtJudgeNG = True
  End If
  'ｴﾗｰｺｰﾄﾞの保存
  If (RtJudgeOK = True) Then
   '正常終了時はｴﾗｰｺｰﾄﾞをｸﾘｱする
   Test_ErrCode = 0
   OpcInf.KeyWordOfErr = ""
   ModelSaveDB.ErrCode = "OK  "
  ElseIf (Test_ErrCode = 0) And (RtJudgeNG = True) Then
   '異常終了にもかかわらず、ｴﾗｰｺｰﾄﾞがない場合は999に設定する
   Test_ErrCode = 999
   OpcInf.KeyWordOfErr = ""
   ModelSaveDB.ErrCode = "Stop"
  Else
   ModelSaveDB.ErrCode = Trim(OpcInf.KeyWordOfErr) + Format$(Test_ErrCode, "000")
  End If
  'EEPROMﾃﾞｰﾀの保存
  'ModelSaveDB.ReadEEP1 = OpcInf.CmpEEP1
  'ModelSaveDB.ReadEEP2 = OpcInf.CmpEEP2
  ModelSaveDB.MiconVer = OpcInf.MiconVer
  'S-PTIは､前工程にて実施→作業者による結果確認のみとする。
  'ModelSaveDB.S_PTI_OKorNG = IIf((OpcInf.S_PTI_End = True) And (OpcInf.KeyWordOfErr = "") And (S_PTI_VisualChkErr = False), "OK", "NG")
  'ModelSaveDB.S_PTI_Err = IIf((OpcInf.KeyWordOfErr = ""), Space(4), Trim(OpcInf.KeyWordOfErr) + Format$(OpcInf.ErrCode, "000"))
  ModelSaveDB.S_PTI_OKorNG = IIf((S_PTI_VisualChkErr = False), "OK", "NG")
  ModelSaveDB.S_PTI_P061HPT = OpcInf.S_PTI_P061HPT
  ModelSaveDB.S_PTI_P062HPT = OpcInf.S_PTI_P062HPT
  ModelSaveDB.S_PTI_P161CT1 = OpcInf.S_PTI_P161CT1
  ModelSaveDB.S_PTI_P162CT1 = OpcInf.S_PTI_P162CT1
  ModelSaveDB.S_PTI_P18CT1 = OpcInf.S_PTI_P18CT1
  ModelSaveDB.S_PTI_P20CT1 = OpcInf.S_PTI_P20CT1
  ModelSaveDB.S_PTI_P20RS = OpcInf.S_PTI_P20RS
  ModelSaveDB.S_PTI_P20SS = OpcInf.S_PTI_P20SS
  ModelSaveDB.S_PTI_P22RS = OpcInf.S_PTI_P22RS
  ModelSaveDB.S_PTI_P22SS = OpcInf.S_PTI_P22SS
  ModelSaveDB.S_PTI_P24CT1 = OpcInf.S_PTI_P24CT1
  ModelSaveDB.S_PTI_P26RS = OpcInf.S_PTI_P26RS
  ModelSaveDB.S_PTI_P26SS = OpcInf.S_PTI_P26SS
  ModelSaveDB.S_PTI_P28RS = OpcInf.S_PTI_P28RS
  ModelSaveDB.S_PTI_P28SS = OpcInf.S_PTI_P28SS
  ModelSaveDB.S_PTI_P301HPT = OpcInf.S_PTI_P301HPT
  ModelSaveDB.S_PTI_P302HPT = OpcInf.S_PTI_P302HPT
  ModelSaveDB.S_PTI_P321HPT = OpcInf.S_PTI_P321HPT
  ModelSaveDB.S_PTI_P322HPT = OpcInf.S_PTI_P322HPT
  ModelSaveDB.EEP_Date = OpcInf.SetYear + "/" + OpcInf.SetMonth + "/" + OpcInf.SetDay + " " + OpcInf.SetHour + ":" + OpcInf.SetMinute
  
  '2007.9.28 保存データ追加
  ModelSaveDB.WriteDownLoad = ModelBaseDB.WrtEEPFile
  ModelSaveDB.CompareDownLoad = ModelBaseDB.CmpEEPFile
  
  HataNo = CInt(ModelBaseDB.Number)
  
  EEPString = ""
  For i = 0 To 15
    If EEPData(HataNo).WriteLen(i) > 0 Then EEPString = EEPString + EEPData(HataNo).WriteData(i) + "_"
  Next i
  ModelSaveDB.WriteEEP = EEPString
  
  EEPString = ""
  For i = 0 To 15
    If EEPData(HataNo).CmpLen(i) > 0 Then EEPString = EEPString + EEPData(HataNo).CmpData(i) + "_"
  Next i
  ModelSaveDB.CompareEEP = EEPString
  '2007.9.28

 
  '20070710 SmpLog 保存する・しない の動作変更可にする
  'If SMPLOG_COUNTER > 1 Then
  ' ModelSaveDB.Name = ModelBaseDB.Name
  ' SMPLOG_Save
  ' SMPLOG_COUNTER = 1
  'End If
  
  'Form_TM.SmpLogSaveTimer.Enabled = False
  If SMPLOG_COUNTER > 1 Then
   ModelSaveDB.Name = ModelBaseDB.Name
   If SmpLogSaveF = 0 Then
  '  SMPLOG_Kekka = ModelSaveDB.ErrCode
    SMPLOG_Save
   End If
   SMPLOG_COUNTER = 1
  End If

  '検査記録保存処理
  SaveEndFlg = SaveTestResultDB()
  'SaveEndFlg = True
 
 '検査パターンの解除
 'ModelBaseDB.PT = ""
 
 End If
 '緊急時の製品への送信処理
 Select Case CheckerSel
  Case 7
   If (AdSensor.CurrentR >= 0) Then
    TmpJa = AdSmpData(AdSensor.CurrentR)
   Else
    TmpJa = 0!
   End If
   If (AdSensor.CurrentT >= 0) Then
    TmpJb = AdSmpData(AdSensor.CurrentT)
   Else
    TmpJb = 0!
   End If
   If ((PlcInp.DoTest = False) And ((TmpJa > 1!) Or (TmpJb > 1))) Then
    'InsideSenInit = Falseにすると、製品強制停止ｺﾏﾝﾄﾞの送信時に伝送情報が初期化されてしまうため
    '異常コードの情報が消えてしまう。→下記部分を追加
    InsideSenInit = True
    EM_SndData.ReqSndFlg = "1"
    EM_SndData.SND_HD = "1616    "
    EM_SndData.SND_D_Len = "036"
    EM_SndData.Snd_D = "1810FF0000000000FFFFFFFFFF000000000000000000000000000007D000000000000000" + Space(258)
    '受信待ちﾀｲﾏの初期化を許可する
    LK_Com.TimerResetReq = True
    'QA伝送ﾁｪｯｶｰ
    i = LK_MainCom(EM_SndData, OpcInf, OpcInfRamData)
   End If
  Case Else
   '
 End Select
 '運転中ﾌﾗｸﾞの保存
 DoTestOld = PlcInp.DoTest
 
 RunningTestForm.LblSetData.Caption = CStr(DispJa(1)) + "-" + CStr(DispJb(1)) + HugouStr(1) + CStr(DispJc(1)) + vbCr _
                     + CStr(DispJa(2)) + "-" + CStr(DispJb(2)) + HugouStr(2) + CStr(DispJc(2)) + vbCr _
                     + CStr(DispJa(3)) + "-" + CStr(DispJb(3)) + HugouStr(3) + CStr(DispJc(3))
 
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'ﾃﾞｰﾀの初期化
Data_Clear:
 '製品ｾﾝｻ等の変数を初期化
 Erase OutsideSensor
 'ﾃﾞｰﾀﾃｰﾌﾞﾙのｸﾘｱ
 For i = 0 To Data_TBL_Max - 1
  Data_TBL(i) = 0
 Next i
Return

'製品ｾﾝｻ情報の振り分け
'sensor input data
SensorInp:
 Select Case CheckerSel
  Case 3
   For k = 0 To 99
    OutsideSensor(k) = DTB_TMP(k)
   Next k
   For k = 0 To 99
    Data_TBL(k) = DTB_TMP(k + 100)
   Next k
  Case Else
   '圧力センサ関連
   OutsideSensor(0) = OpcInf.Lp
   OutsideSensor(1) = OpcInf.Hp(1)
   OutsideSensor(2) = OpcInf.Hp(2)
 
   '圧縮機関連
   OutsideSensor(5) = OpcInf.InvHz
   OutsideSensor(6) = OpcInf.InvCT
   OutsideSensor(7) = OpcInf.CT(1)
   OutsideSensor(8) = OpcInf.CT(2)
   'サーミスタ関連
   OutsideSensor(10) = OpcInf.Ta
   OutsideSensor(15) = OpcInf.Tb(1)
   OutsideSensor(16) = OpcInf.Tb(2)
   OutsideSensor(20) = OpcInf.Tdi
   OutsideSensor(21) = OpcInf.Tds(1)
   OutsideSensor(22) = OpcInf.Tds(2)
   OutsideSensor(25) = OpcInf.Tg(1)
   OutsideSensor(26) = OpcInf.Tg(2)
   OutsideSensor(27) = OpcInf.Tg(3)
   OutsideSensor(30) = OpcInf.Tl(1)
   OutsideSensor(31) = OpcInf.Tl(2)
   OutsideSensor(32) = OpcInf.Tl(3)
   OutsideSensor(35) = OpcInf.Tsh
   OutsideSensor(36) = OpcInf.Ts
   OutsideSensor(37) = OpcInf.To
   OutsideSensor(40) = OpcInf.Tm
   OutsideSensor(41) = OpcInf.Tc(1)
   OutsideSensor(42) = OpcInf.Tc(2)
   'ファン関連
   OutsideSensor(50) = OpcInf.FanRpm(1)
   OutsideSensor(51) = OpcInf.FanRpm(2)
   OutsideSensor(54) = OpcInf.FanDrvChk
   
   OutsideSensor(52) = PlcInp.FanOK
   
   '運転情報関連
   OutsideSensor(55) = OpcInf.ErrCode
   OutsideSensor(56) = IIf(OpcInf.NorPhase, 1, 0)
   OutsideSensor(57) = IIf(OpcInf.S_PTI_End, 1, 0)
   OutsideSensor(58) = CSng(OpcInf.S_PTI_StepNo)
   OutsideSensor(59) = CSng(OpcInf.Rec_Rs_Ss)
   'サーミスタ関連（その２）
   OutsideSensor(60) = OpcInf.EIS
   OutsideSensor(61) = OpcInf.EOS
   OutsideSensor(62) = OpcInf.SS
   OutsideSensor(63) = OpcInf.DSS
   OutsideSensor(64) = OpcInf.RS
   OutsideSensor(65) = OpcInf.DRS
   '下記部は、70～へ変更
   OutsideSensor(66) = OpcInf.SMV
   OutsideSensor(67) = OpcInf.EV(1)
   OutsideSensor(68) = OpcInf.Voltage(1)
   'その他
   OutsideSensor(70) = OpcInf.SMV
   OutsideSensor(71) = OpcInf.EV(1)
   OutsideSensor(72) = OpcInf.Voltage(1)
   OutsideSensor(73) = OpcInf.FlowVol(1)
   OutsideSensor(74) = IIf(OpcInf.WPS, 1, 0)
   'キー情報
   OutsideSensor(80) = IIf(OpcInf.UnitOnOffKey, 1, 0)
   OutsideSensor(81) = IIf(OpcInf.CfKey, 1, 0)
   OutsideSensor(82) = IIf(OpcInf.ChartKey, 1, 0)
   OutsideSensor(83) = IIf(OpcInf.GSetkey, 1, 0)
   OutsideSensor(84) = IIf(OpcInf.ManualDefrostKey, 1, 0)
   OutsideSensor(85) = IIf(OpcInf.SetKey, 1, 0)
   OutsideSensor(86) = IIf(OpcInf.SelectKey, 1, 0)
   OutsideSensor(87) = IIf(OpcInf.UpKey, 1, 0)
   OutsideSensor(88) = IIf(OpcInf.DownKey, 1, 0)
   OutsideSensor(89) = IIf(OpcInf.EnterKey, 1, 0)
 End Select
Return

'エラー処理ルーチン
Ers_Main_RunningTest:
 Resume Next

End Function
Public Function OpcInfClear(Tmp As OpcAckInf) As Boolean
'*************************************************
'機能説明：センサー情報の初期化処理
'種類　　：関数
'引数　　：ｾﾝｻ情報
'戻り値　：処理結果 True→正常　False→異常
'*************************************************

'*************************************************
'function illustration：clear for sensor infomation
'type　　             ：function
'parameter            ：Tmp(OpcAckInf)
'return　             ：true:normality,false:abnormality
'*************************************************

Dim i As Integer
Dim Xer As Boolean

 'エラー処理の設定
 On Error GoTo Ers_OpcInfClear
 '戻り値の初期化
 Xer = True
 '各ﾃﾞｰﾀの初期化
 For i = 1 To 3
  If (i <= 2) Then
   Tmp.Tb(i) = 0!
   Tmp.Tds(i) = 0!
   Tmp.CT(i) = 0!
   Tmp.Hp(i) = 0!
   Tmp.EF(i) = 0
   Tmp.Voltage(i) = 0!
  End If
  Tmp.Tg(i) = 0!
  Tmp.Tl(i) = 0!
  Tmp.EV(i) = 0!
 Next i
 Tmp.Ta = 0!
 Tmp.InvHz = 0!
 Tmp.Lp = 0!
 Tmp.InvCT = 0!
 Tmp.Tc(1) = 0!
 Tmp.Tc(2) = 0!
 Tmp.Te = 0!
 Tmp.Tm = 0!
 Tmp.FanDrvChk = 0
 Tmp.MiconVer = Space(4)
 Tmp.DipSW = Space(4)
 Tmp.ErrCode = 0
 Tmp.KeyWordOfErr = ""
 Tmp.SetKey = False
 Tmp.SelectKey = False
 Tmp.UpKey = False
 Tmp.DownKey = False
 Tmp.EnterKey = False
 Tmp.CfKey = False
 Tmp.ChartKey = False
 Tmp.GSetkey = False
 Tmp.ManualDefrostKey = False
 Tmp.UnitOnOffKey = False
 Tmp.EIS = 0!
 Tmp.EOS = 0!
 Tmp.SS = 0!
 Tmp.RS = 0!
 Tmp.DSS = 0!
 Tmp.DRS = 0!
 Tmp.CF = 0!
 Tmp.SoftVer = ""
 Tmp.SV_ISV = False
 Tmp.SV_HSV = False
 Tmp.SV_LSV = False
 Tmp.SV_HSV = False
 Tmp.SV_CF = False
 Tmp.SV_EFH = False
 Tmp.SV_EFL = False
 Tmp.SMV = 0&
 Tmp.NorPhase = False
 Tmp.S_PTI_End = False
 Tmp.S_PTI_StepNo = 0
 Tmp.S_PTI_P061HPT = -99!
 Tmp.S_PTI_P062HPT = -99!
 Tmp.S_PTI_P161CT1 = -99!
 Tmp.S_PTI_P162CT1 = -99!
 Tmp.S_PTI_P18CT1 = -99!
 Tmp.S_PTI_P20CT1 = -99!
 Tmp.S_PTI_P20RS = -99!
 Tmp.S_PTI_P20SS = -99!
 Tmp.S_PTI_P22RS = -99!
 Tmp.S_PTI_P22SS = -99!
 Tmp.S_PTI_P24CT1 = -99!
 Tmp.S_PTI_P26RS = -99!
 Tmp.S_PTI_P26SS = -99!
 Tmp.S_PTI_P28RS = -99!
 Tmp.S_PTI_P28SS = -99!
 Tmp.S_PTI_P301HPT = -99!
 Tmp.S_PTI_P302HPT = -99!
 Tmp.S_PTI_P321HPT = -99!
 Tmp.S_PTI_P322HPT = -99!
 Tmp.SetYear = Space(2)
 Tmp.SetMonth = Space(2)
 Tmp.SetDay = Space(2)
 Tmp.SetHour = Space(2)
 Tmp.SetMinute = Space(2)
 Tmp.SetSecond = Space(2)
 Tmp.WPS = False
EXXD:
 '戻り値の設定
 OpcInfClear = Xer
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers_OpcInfClear:
 Xer = False
 Resume Next

End Function

Private Sub HugouCalc(CalcCount As Integer)

'*************************************************
'function illustration：display of conditional expression
'type　　             ：subroutine(conditional expression:1,2,3)
'parameter            ：CalcCount
'return　             ：nothing
'*************************************************

Dim i As Integer
Dim CalcJd As Integer
Dim CalcJe As Integer
Dim CalcJf As Integer
Dim j As Integer
Dim k As Integer
Dim l As Integer

    i = CalcCount
    
    HugouStr(i) = ""
    
    CalcJd = CInt(Val(DispJd(i)))
    CalcJe = CInt(Val(DispJe(i)))
    CalcJf = CInt(Val(DispJf(i)))

    If Step_Number < CalcJd Then
        j = 1
    Else
        j = 0
    End If
    
    If Step_Number < CalcJe Then
        k = 1
    Else
        k = 0
    End If
    
    If Step_Number < CalcJf Then
        l = 1
    Else
        l = 0
    End If
    
    If j <> 0 Or k <> 0 Or l <> 0 Then
        GoTo HugouCalc_1
    End If

    If CalcJd = 0 Then
        j = 1
    End If
    
    If CalcJe = 0 Then
        k = 1
    End If
    
    If CalcJf = 0 Then
        l = 1
    End If

HugouCalc_1:
    If j = 1 Then
        HugouStr(i) = HugouStr(i) + ">"
    End If
    
    If k = 1 Then
        HugouStr(i) = HugouStr(i) + "="
    End If
    
    If l = 1 Then
        HugouStr(i) = HugouStr(i) + "<"
    End If

End Sub
