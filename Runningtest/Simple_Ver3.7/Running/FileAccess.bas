Attribute VB_Name = "FileAccess"
Option Explicit
Option Base 0

'ダイレクトダウンロードのためステップ数変更
Public Const RT_Step_Max = 999
'Public Const RT_Step_Max = 300
Public Const StepMax = 300

Const SettingDataPath = "C:"

Public Const SafetyChannelMax = 32
Public Const KindOfAdSensorMax = 24
Public Const SaftyInputItemMax = 5

'050126 Ｔ１，Ｔ２ヘッダーコマンド追加
'sequence data format
Public Type SqData_DBFormat
  StepIndex As Integer
  Vlt_FL As String
  BP_GS As String
  BP_LQ As String
  Mode_No As String
  Err_Code As String
  ReqSndFlg As String
  SND_T1HD As String
  SND_T2HD As String
  SND_MD As String
  SND_HD As String
  SND_DFL As String
  SND_D_Len As String
  Snd_D As String
  ReqCmpRcvFlg As String
  CmpRcv_MD As String
  CmpRcv_HD As String
  CmpRcv_DFL As String
  CmpRcv_Len As String
  CmpRcv_D As String
  CMP_JP(1 To 6, 1 To 3) As String
  StepSW_JP As String
  BuzzReq As String
  AbsCalc As Integer
  ModeComment As String
  ErrComment As String
End Type

'050716 ２次冷充フラグ追加
'050407 ファン数追加
'Sebango data format
Public Type ModelBasicDBFormat
  Number As String         '背番号
  Name As String           '機種名
  VoltFlg As Integer
  Freq As Integer          '電源周波数
  Phase As Integer
  PowerLine As Integer
  ChekerFlg As Integer
  UsefulAVR As Integer
  ByPassSel As Integer
  PT As String             'パタ－ン
  CH1Up As Single          'ヒ－タ－電流 No.1
  CH1Low As Single         'ヒ－タ－電流 No.1
  CH2Up As Single          'ヒ－タ－電流 No.2
  CH2Low As Single         'ヒ－タ－電流 No.2
  CH3Up As Single          'ヒ－タ－電流 No.3
  CH3Low As Single         'ヒ－タ－電流 No.3
  FanRpm As Integer
  FanUpHH As Single        'ファン電流
  FanLowHH As Single       'ファン電流
  FanUpH As Single         'ファン電流
  FanLowH As Single        'ファン電流
  FanUpL As Single         'ファン電流
  FanLowL As Single        'ファン電流
  FanUpLL As Single        'ファン電流
  FanLowLL As Single       'ファン電流
  CoolPowerUp As Single    '冷房運転時の電力
  CoolPowerLow As Single   '冷房運転時の電力
  CoolPrsUp As Single      '冷房運転時の圧力
  CoolPrsLow As Single     '冷房運転時の圧力
  CoolCurUp As Single      '暖房運転時の電流
  CoolCurLow As Single     '暖房運転時の電流
  HotPowerUp As Single     '暖房運転時の電力
  HotPowerLow As Single    '暖房運転時の電力
  HotPrsUp As Single       '暖房運転時の圧力
  HotPrsLow As Single      '暖房運転時の圧力
  HotCurUp As Single       '暖房運転時の電流
  HotCurLow As Single      '暖房運転時の電流
  WrtEEPFile As String     '
  CmpEEPFile As String     '
  IDFile As String
  CmdFile As String
  ChkJig1 As Integer
  ChkJig2 As Integer
  FanNum As Integer
  InOut As Integer         '室内／室外フラグ
  CCmdFile As String
  RefCharge As Integer
  MenteDate As String      'メンテ日
End Type

'050407 ファン判定プログラム追加
'log data format
Public Type SaveDBFormat
  HataNo As Integer
  StartDate As String   '日付
  StartTime As String    '検査開始時間
  EndDate As String      '日付
  EndTime As String      '検査開始時間
  CT As Integer       '検査時間(ｻｲｸﾙﾀｲﾑ)
  Name As String      '機種名
  RunNo As String     '機番
  ErrCode As String * 4 'エラーコード
  RoomTemp As Single  '検査室の温度
  ST As String        'ステーション番号
  Freq As String      '電源周波数
  NorVolt As Single   '定格電圧値
  LowVolt As Single   '低電圧値
  CH1 As Single       'ヒ－タ－電流
  CH2 As Single       'ヒ－タ－電流
  InitPress As Single '初期圧力
  FanHH As Single     'ファン電流
  FanH As Single      'ファン電流
  FanL As Single      'ファン電流
  FanLL As Single      'ファン電流
  CoolPower As Single '冷房運転時の電力
  CoolPrs As Single   '冷房運転時の圧力
  CoolCur As Single   '冷房運転時の電流
  HotPower As Single  '暖房運転時の電力
  HotPrs As Single    '暖房運転時の圧力
  HotCur As Single    '暖房運転時の電流
  ConstRunPw As Single        '安定運転時の電力値
  ConstRunCur As Single       '安定運転時の電流値(CT1との比較値)
  ConstRunCur2 As Single      '安定運転時の電流値(CT2との比較値)
  ConstRunPrs As Single       '安定運転時のﾊﾞｲﾊﾟｽ治具圧力
  ConstRunHPT As Single       '安定運転時の高圧センサ
  ConstRunLPT As Single       '安定運転時の低圧センサ
  ConstRunCT1 As Single       '安定運転時の電流センサ
  ConstRunCT2 As Single       '安定運転時の電流センサ
  ConstRunPT As Single        '安定運転時の電圧センサ
  ConstRunRecOutPrs As Single '安定運転時のﾚｼｰﾊﾞ出口圧力
  ConstRunLSVOutPrs As Single '安定運転時の電磁弁LSV出口圧力
  ConstRunSucOutPrs As Single '安定運転時の吸入管圧力
  ConstRunDisOutPrs As Single '安定運転時の吐出管圧力
  ConstRunDisAdjPrs As Single '安定運転時の吐出調整弁出口圧力
  ConstRunAmb As Single       '安定運転時のAMB
  ConstRunEIS As Single       '安定運転時のEIS
  ConstRunEOS As Single       '安定運転時のEOS
  ConstRunDCHS As Single      '安定運転時のDCHS
  ConstRunSGS As Single       '安定運転時のSGS
  ConstRunSS As Single        '安定運転時のSS
  ConstRunRS As Single        '安定運転時のRS
  ConstRunDSS As Single       '安定運転時のDSS
  ConstRunDRS As Single       '安定運転時のDRS
  ConstRunEV As Single
  ConstRunSMV As Single
  RamClrAdrStart As String * 6
  RamClrAdrEnd As String * 6
  MiconVer As String * 4
  SwBoxID As String * 2
  ReadEEP1 As String * 2
  ReadEEP2 As String * 2
  ReadEEP3 As String * 2
  ReadEEP4 As String * 2
  ReadEEP5 As String * 2
  S_PTI_OKorNG As String * 2
  S_PTI_Err As String * 4
  S_PTI_P061HPT As Single
  S_PTI_P062HPT As Single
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
  EEP_FileName As String * 15
  SoftVer As String * 15
  EEP_Opt1(2) As String * 60
  EEP_Dip(2) As String * 60
  EEP_Opt As String * 60
  EEP_Date As String * 20
  EEP_DatePC As String * 20
  CheckMan As String * 6
  CompressureKiban As String * 7
  ModemId As String * 8
  InsulationVoltage As String * 2
  CmpNoiseChk As String * 2
  FanNoiseChk As String * 2
  LiquidEyeChk As String * 2
  TerminalChk As String * 2
  FanSettingChk As String * 2
  FanRotateChk As String * 2
  CF_FlowChk As String * 2
  EFH_FlowChk As String * 2
  EFL_FlowChk As String * 2
  HE_TubeChk As String * 2
  MonitorLampChk As String * 2
  RecorderRSChk As String * 2
  RecorderSSChk As String * 2
  RSVChk As String * 2
  DSVChk As String * 2
  HSVChk As String * 2
  CSVChk As String * 2
  ModemDoChk As String * 2
  CmpType As String * 20
  ModemTapeChk As String * 2
  RecorderSS As Single        'ﾚｺｰﾀﾞ確認時のSS(ｾﾝｻｰ値)
  RecorderRS As Single        'ﾚｺｰﾀﾞ確認時のRS(ｾﾝｻｰ値)
  RecorderOutSS As Single     'ﾚｺｰﾀﾞ確認時のSS(ﾚｺｰﾀﾞ出力値)
  RecorderOutRS As Single     'ﾚｺｰﾀﾞ確認時のRS(ﾚｺｰﾀﾞ出力値)
  DryerChange As String * 2   'ﾄﾞﾗｲﾔｰの交換結果
  FaCalChk As String * 2      '開口部の校正結果
  FaSenOpen As Single         '合成語の開口部 全開時の流量
  FaSenClose As Single        '合成語の開口部 全閉時の流量
  WPSChk As String * 2        'WPS検査結果
  InsulationWater As String * 2 '水圧検査結果
  '2007.9.28 保存フォーマット追加
  WriteDownLoad As String
  CompareDownLoad As String
  VoltAD As Single
  WriteEEP As String
  CompareEEP As String
End Type

'now no use
Public Type ReadRamCmpDataFormat
  SoftVer(0 To 4) As String * 2
  USDA_Sensor(0 To 1)  As Integer
  DHU_Control(0 To 1) As Integer
  DECOS_Ver(0 To 1) As Integer
  Log_Interval(0 To 1) As Integer
  ChartLessSensor(0 To 1) As Integer
  Power(0 To 1) As Integer
  Hp(0 To 1) As Integer
  DISP_OffMode(0 To 1) As Integer
  Comp_Load(0 To 1) As Integer
  Reheat_Piping(0 To 1) As Integer
  FA_Setting(0 To 1) As Integer
  ChartLessAlerm As Integer
  USDA_Setting As Integer
  H001 As Integer
  H002 As Integer
  H003 As Integer
  H004 As Integer
  H005 As Integer
  H006 As Integer
  D1xx As Integer
  D2xx As Integer
  D3xx As Integer
  D_1x As Integer
  D_2x As Integer
  CorF As Integer
  GMT As Single
  RamFileName As String
  RamFileTitle As String
End Type

'various file path
Public SqDataPath As String
Public ModelBaseDB As ModelBasicDBFormat
Public ModelSaveDB As SaveDBFormat
Public Language As Long
Public RtDeviceName As String
Public Path_Download As String
Public DbFileName_Kekka As String
Public DbFileName_Sqdata As String
Public PathDb_SetData As String
Public PathDb_ErrMsg As String
Public PathDb_SagyoMsg As String
Public PathDb_KensaMsg As String
Public PathDb_SystemMsg As String
Public PathDb_EEprom As String
Public PathDb_SqData As String

Public PathDb_SMPLog As String

'various useful flag
Public BCR_UsefulFlg As Integer
Public ID_UsefulFlg As Integer
Public SP_UsefulFlg As Integer
Public EX4_UsefulFlg As Integer
Public QA_UsefulFlg As Integer
Public LK_UsefulFlg As Integer
Public NSKY_UsefulFlg As Integer
Public DIO_UsefulFlg As Integer
Public AD_UsefulFlg As Integer
Public SKY63_UsefulFlg As Integer       '６３チェッカー／未使用フラグ
Public Plc_UsefulFlg As Integer
Public PIO_UsefulFlg As Integer
Public Rs232Ch_ID As Long        'RS232Cﾁｬﾝﾈﾙ
Public Rs232Ch_SP As Long
Public Rs232Ch_QA As Long
Public Rs232Ch_LK As Long
Public Rs232Ch_NSky As Long
Public Rs232Ch_EX4 As Long
Public Rs232Ch_BCR As Long
Public Rs232Ch_PLC As Long
Public Rs232Ch_SKY63 As Long            'RS232Cﾁｬﾝﾈﾙ（６３チェッカー）
Public Rs232C_Pa(0 To 10, 5) As Long
Public EepromDataRows(5) As Integer

Dim PcSetDumy(1 To 3, 1 To 10) As String
Dim ReadEndPos As Integer

Public Function ReadSettingFileSystem() As Boolean

'*************************************************
'function illustration：various file path read
'type　　             ：function
'parameter            ：nothing
'return　             ：true:normality,false:abnormality
'*************************************************

Dim j As Integer
Dim Tmp1 As String
Dim PathTmp As String
Dim Xer As Boolean

    On Error GoTo Ers_ReadSettingFileSystem
    
    Xer = True
 
    If (Dir(Trim(Command()) + "\PCSET1.CSV", vbNormal) <> "") Then
        PathTmp = Command()
    Else
        PathTmp = App.Path
    End If
 
    If (Dir(PathTmp + "\PCSET.CSV", vbNormal) <> "") Then
        Open PathTmp + "\PCSET.CSV" For Input As #1
        
        Line Input #1, Tmp1
        Language = Val(Tmp1)
  
        Line Input #1, Tmp1
        RtDeviceName = Trim(Tmp1)

        Line Input #1, Tmp1
        Path_Download = Tmp1

        Line Input #1, Tmp1
        DbFileName_Kekka = Tmp1

        Line Input #1, Tmp1
        PathDb_SqData = Tmp1
        
        If (Trim(Tmp1) = "") Then
            PathDb_SqData = SettingDataPath
        End If
        
        Line Input #1, Tmp1
        PathDb_SetData = Tmp1
        
        If (Trim(Tmp1) = "") Then
            PathDb_SetData = SettingDataPath
        End If

        Line Input #1, Tmp1
        PathDb_ErrMsg = Tmp1

        If (Trim(Tmp1) = "") Then
            PathDb_ErrMsg = SettingDataPath
        End If
  
        Line Input #1, Tmp1
        PathDb_SagyoMsg = Tmp1

        If (Trim(Tmp1) = "") Then
            PathDb_SagyoMsg = SettingDataPath
        End If

        Line Input #1, Tmp1
        PathDb_KensaMsg = Tmp1

        If (Trim(Tmp1) = "") Then
            PathDb_KensaMsg = SettingDataPath
        End If

        Line Input #1, Tmp1
        PathDb_SystemMsg = Tmp1

        If (Trim(Tmp1) = "") Then
            PathDb_SystemMsg = SettingDataPath
        End If

        Line Input #1, Tmp1
        PathDb_EEprom = Tmp1

        If (Trim(Tmp1) = "") Then
            PathDb_EEprom = SettingDataPath
        End If

        Line Input #1, Tmp1
        PathDb_SMPLog = Tmp1

        If (Trim(Tmp1) = "") Then
            PathDb_SMPLog = SettingDataPath
        End If

        Close #1
    Else
        Xer = False
    End If

EXXD:
    On Error GoTo 0

    ReadSettingFileSystem = Xer

    Exit Function

Ers_ReadSettingFileSystem:

    Xer = False
    Resume Next

End Function

Public Function ReadSequenceDB(SQFileName As String, HataNo As Integer) As Boolean

'*************************************************
'function illustration：sequence data read
'type　　             ：function
'parameter            ：SQFileName(sequence file name),HataNo(Sebango)
'return　             ：true:normality,false:abnormality
'*************************************************

Dim i As Integer
Dim Ret As Boolean
Dim FilePath As String
    
    Ret = True
    
    On Error GoTo Ers_ReadSequenceDB

    FilePath = PathDb_SqData + "\" + SQFileName

    Open FilePath For Input As #1

    For i = 1 To StepMax
        With Sq_data(i)
            Input #1, .StepNo
            Input #1, .Power_F
            Input #1, .Gas_F
            Input #1, .Liquid_F
            Input #1, .ModeNo
            Input #1, .ErrorNo
            Input #1, .SendData
            Input #1, .RcvData
            Input #1, .CmpData
            Input #1, .ModeComment
            Input #1, .ErrorComment
            Input #1, .HeaderT1
            Input #1, .HeaderT2
            Input #1, .Bairitu
            Input #1, .AbsCalc
            Input #1, .Date
        End With
    Next i
    
    Ret = SqParameterSet(HataNo)
    
    GoTo Jmp

Ers_ReadSequenceDB:
    Ret = False

Jmp:
    Close #1
    ReadSequenceDB = Ret

End Function

Public Function ReadSettingFileGraph() As Boolean

'*************************************************
'function illustration：graph data(channel,use/no use flag) read
'type　　             ：function
'parameter            ：nothing
'return　             ：true:normality,false:abnormality
'*************************************************

Dim i As Integer
Dim j As Integer
Dim Tmp As String
Dim Xer As Boolean
Dim tmpint As Integer

    Xer = True
 
    On Error GoTo Ers_ReadSettingFileGraph
 
    If (Dir(PathDb_SetData + "\Graphic.csv") <> "") Then
        Open PathDb_SetData + "\Graphic.csv" For Input As #1
    Else
        Xer = False
        GoTo EXXD
    End If
 
    For i = 0 To GraphChMax - 1

        Input #1, tmpint

        Input #1, Graph_X(i)

        Input #1, Graph_Y(i)

        Input #1, Graph_Width(i)

        Input #1, Graph_Height(i)

        Input #1, Graph_Color(i)

        Input #1, Graph_Max(i)

        Input #1, Graph_Min(i)

        Input #1, Graph_Haba(i)

        Input #1, Graph_Visual(i)

        Input #1, Graph_ChKeyWord(i)

    Next i

Jmp:
    Close #1
    
EXXD:
 On Error GoTo 0
 
 ReadSettingFileGraph = Xer
 
 Exit Function

Ers_ReadSettingFileGraph:
    j = MsgBox("Don't Read Data of Graphic Setting!!" + Chr$(13) + Chr$(13) + PathDb_SetData + "\Graphic.csv", vbCritical, "Message Box - ReadSettingFileGraph")
    Xer = False
    Resume Next

End Function

Public Function ModelSaveDBClear() As Boolean
'*************************************************
'機能説明：保存データの初期化処理
'種類　　：関数
'引数　　：無
'戻り値　：無
'*************************************************

'*************************************************
'function illustration：clear for log save data
'type　　             ：function
'parameter            ：nothing
'return　             ：true:normality,false:abnormality
'*************************************************
 
 'エラー処理の設定
 On Error GoTo Ers_ModelSaveDBClear
 '変数の初期化
 ModelSaveDB.StartDate = Date$
 ModelSaveDB.StartTime = Time$
 ModelSaveDB.EndDate = Date$
 ModelSaveDB.EndTime = Time$
 ModelSaveDB.CT = "0000"
 ModelSaveDB.Name = Space$(15)
 ModelSaveDB.RunNo = "0000000"
 ModelSaveDB.ErrCode = Space(4)
 ModelSaveDB.Freq = "0"
 ModelSaveDB.InitPress = "00.00"
 ModelSaveDB.CH1 = "00.00"
 ModelSaveDB.CH2 = "00.00"
 ModelSaveDB.FanHH = "00.00"
 ModelSaveDB.FanH = "00.00"
 ModelSaveDB.FanL = "00.00"
 ModelSaveDB.FanLL = "00.00"
 ModelSaveDB.CoolCur = "00.00"
 ModelSaveDB.CoolPower = "00.00"
 ModelSaveDB.CoolPrs = "00.00"
 ModelSaveDB.HotCur = "00.00"
 ModelSaveDB.HotPower = "00.00"
 ModelSaveDB.HotPrs = "00.00"
 ModelSaveDB.NorVolt = "000.0"
 ModelSaveDB.LowVolt = "000.0"
 ModelSaveDB.RoomTemp = "00.00"
 ModelSaveDB.ST = "0"
 ModelSaveDB.ReadEEP1 = "--"
 ModelSaveDB.ReadEEP2 = "--"
 ModelSaveDB.ReadEEP3 = "--"
 ModelSaveDB.MiconVer = "----"
 ModelSaveDB.S_PTI_OKorNG = Space(2)
 ModelSaveDB.S_PTI_Err = Space(4)
 ModelSaveDB.S_PTI_P061HPT = 0!
 ModelSaveDB.S_PTI_P062HPT = 0!
 ModelSaveDB.S_PTI_P161CT1 = 0!
 ModelSaveDB.S_PTI_P162CT1 = 0!
 ModelSaveDB.S_PTI_P18CT1 = 0!
 ModelSaveDB.S_PTI_P20CT1 = 0!
 ModelSaveDB.S_PTI_P20RS = 0!
 ModelSaveDB.S_PTI_P20SS = 0!
 ModelSaveDB.S_PTI_P22RS = 0!
 ModelSaveDB.S_PTI_P22SS = 0!
 ModelSaveDB.S_PTI_P24CT1 = 0!
 ModelSaveDB.S_PTI_P26RS = 0!
 ModelSaveDB.S_PTI_P26SS = 0!
 ModelSaveDB.S_PTI_P28RS = 0!
 ModelSaveDB.S_PTI_P28SS = 0!
 ModelSaveDB.S_PTI_P301HPT = 0!
 ModelSaveDB.S_PTI_P302HPT = 0!
 ModelSaveDB.S_PTI_P321HPT = 0!
 ModelSaveDB.S_PTI_P322HPT = 0!
 ModelSaveDB.ConstRunAmb = 0!
 ModelSaveDB.ConstRunCT1 = 0!
 ModelSaveDB.ConstRunCur = -99!
 ModelSaveDB.ConstRunCur2 = -99!
 ModelSaveDB.ConstRunDCHS = 0!
 ModelSaveDB.ConstRunDRS = 0!
 ModelSaveDB.ConstRunDSS = 0!
 ModelSaveDB.ConstRunEIS = 0!
 ModelSaveDB.ConstRunEOS = 0!
 ModelSaveDB.ConstRunEV = 0!
 ModelSaveDB.ConstRunHPT = 0!
 ModelSaveDB.ConstRunLPT = 0!
 ModelSaveDB.ConstRunPT = 0!
 ModelSaveDB.ConstRunRS = 0!
 ModelSaveDB.ConstRunSGS = 0!
 ModelSaveDB.ConstRunSMV = 0!
 ModelSaveDB.ConstRunSS = 0!
 ModelSaveDB.ConstRunRecOutPrs = -1! 'ﾚｼｰﾊﾞ出口
 ModelSaveDB.ConstRunLSVOutPrs = -1! '電磁弁LSV出口
 ModelSaveDB.ConstRunDisOutPrs = -1! '吐出
 ModelSaveDB.ConstRunSucOutPrs = -1! '吸入
 ModelSaveDB.ConstRunDisAdjPrs = -1! '吐出調整弁
 ModelSaveDB.SoftVer = Space(14)
 ModelSaveDB.EEP_Opt1(0) = Space(60)
 ModelSaveDB.EEP_Dip(0) = Space(60)
 ModelSaveDB.EEP_Opt1(1) = Space(60)
 ModelSaveDB.EEP_Dip(1) = Space(60)
 ModelSaveDB.EEP_Opt = Space(60)
 ModelSaveDB.CompressureKiban = String(7, "-")
 ModelSaveDB.CheckMan = String(6, "-")
 ModelSaveDB.ModemId = String(8, "-")
 ModelSaveDB.InsulationVoltage = "--"
 ModelSaveDB.CmpNoiseChk = "--"
 ModelSaveDB.FanNoiseChk = "--"
 ModelSaveDB.LiquidEyeChk = "--"
 ModelSaveDB.TerminalChk = "--"
 ModelSaveDB.FanSettingChk = "--"
 ModelSaveDB.EEP_Date = String(20, "-")
 ModelSaveDB.EEP_DatePC = String(20, "-")
 ModelSaveDB.RamClrAdrStart = String(6, "-")
 ModelSaveDB.RamClrAdrEnd = String(6, "-")
 ModelSaveDB.CF_FlowChk = "--"
 ModelSaveDB.EFH_FlowChk = "--"
 ModelSaveDB.EFL_FlowChk = "--"
 ModelSaveDB.ModemTapeChk = "--"
 ModelSaveDB.CmpType = String(20, "-")
 ModelSaveDB.RecorderRS = -99!
 ModelSaveDB.RecorderSS = -99!
 ModelSaveDB.HE_TubeChk = "--"
 ModelSaveDB.MonitorLampChk = "--"
 ModelSaveDB.RecorderRSChk = "--"
 ModelSaveDB.RecorderSSChk = "--"
 ModelSaveDB.DSVChk = "--"
 ModelSaveDB.RSVChk = "--"
 ModelSaveDB.HSVChk = "--"
 ModelSaveDB.CSVChk = "--"
 ModelSaveDB.ModemDoChk = "--"
 ModelSaveDB.DryerChange = "--"
 ModelSaveDB.RecorderOutSS = -99!
 ModelSaveDB.RecorderOutRS = -99!
 ModelSaveDB.EEP_FileName = Space(15)
 ModelSaveDB.FaCalChk = "--"
 ModelSaveDB.InsulationWater = "--"
 ModelSaveDB.FaSenOpen = -99!
 ModelSaveDB.FaSenClose = -99!
 ModelSaveDB.WPSChk = "--"
 
 '2007.9.28 追加
 ModelSaveDB.WriteDownLoad = "--"
 ModelSaveDB.CompareDownLoad = "--"
 ModelSaveDB.WriteEEP = ""
 ModelSaveDB.CompareEEP = ""

 
 '戻り値の設定
 ModelSaveDBClear = True
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers_ModelSaveDBClear:
 Resume Next

End Function

Public Function SaveTestResultDB() As Boolean
'*************************************************
'機能説明：検査記録データの保存処理
'種類　　：関数
'引数　　：無
'戻り値　：無
'*************************************************

'*************************************************
'function illustration：log save
'type　　             ：function
'parameter            ：nothing
'return　             ：true:normality,false:abnormality
'*************************************************

Dim i As Integer
'Dim TmpDB As Recordset
Dim Xer As Boolean
Dim XerTmp As Boolean
Dim OpenFlg As Boolean

'070910 StationNo Append
Dim str1 As String
Dim int1 As Integer

 On Error GoTo Ers_SaveTestResultDB
 
 Xer = True
 
 OpenFlg = False
 
 'Open DbFileName_Kekka + "\" + "DilR1_Log.csv" For Append As #1
 
 int1 = Len(DbFileName_Kekka) - InStr(DbFileName_Kekka, ".")
 
 str1 = Mid$(DbFileName_Kekka, 1, int1) + "_STNo" + CStr(PlcInp.StationNo) + ".CSV"
 
 Open DbFileName_Kekka For Append As #1
 
 OpenFlg = True
 
 '値の代入
 
 With ModelSaveDB
 
'050407 ファン判定プログラム追加
  Write #1, .StartDate, .StartTime, .EndDate, .EndTime, .CT, .HataNo, .Name, .RunNo,
  'Write #1, .CH1, .CH2, .InitPress, .FanHH, .FanH, .FanL, .CoolCur, .CoolPower, .CoolPrs,
  Write #1, .CH1, .CH2, .InitPress, .FanHH, .FanH, .FanL, .FanLL, .CoolCur, .CoolPower, .CoolPrs,
'2007.9.28 EEPデータ追加
  Write #1, .HotCur, .HotPower, .HotPrs, .Freq, .ST, .ErrCode, .MiconVer, .WriteEEP, .CompareEEP
  'Write #1, .HotCur, .HotPower, .HotPrs, .Freq, .ST, .ErrCode, .MiconVer
  'Write #1, .HotCur, .HotPower, .HotPrs, .NorVolt, .LowVolt, .Freq, .ST, .ErrCode, .MiconVer
 
 End With
Jmp1:
 
 Close #1
 
 OpenFlg = False
 
 If (Xer = True) Then
  XerTmp = ModelSaveDBClear()
 End If

EXXD:
 
 On Error GoTo 0
 
 SaveTestResultDB = Xer
 
 Exit Function

Ers_SaveTestResultDB:
  
 Call MsgBox("Don't Save Result data of Running test!!", vbCritical, "Message Box - SaveTestResultDB")
 
 Xer = False
 If (OpenFlg = True) Then
  GoTo Jmp1
 Else
  GoTo EXXD
 End If

End Function

'now no use
Function ReadEEpromDataForQA(fnm As String) As Integer
'*************************************************
'機能説明：EEPROM書込みデータ設定(QAﾁｪｯｶｰ使用時のみ)
'種類　　：関数
'引数　　：fnm:書き込みデータファイル名
'戻り値　：1→正常　-1→送信異常　0→送信未処理
'*************************************************
Dim ii As Integer
Dim rdt As String
Dim sdt As String
Dim Tmp1 As String
Dim rtf As Integer
Dim rtn As Integer
Dim trxi As String
Dim Xer As Boolean
Dim stp As Integer
Dim dtp As Integer
Dim dtx As String
Dim fnms As String
Dim fnmn As String
Dim FCC As String
Dim fno As Integer
Dim fnox As Integer
Dim No As Integer

 'エラー処理の設定
 On Error GoTo Ers_ReadEEpromDataForQA
 '戻り値の設定
 Xer = True
 '
 Do
  fnox = -1
  If (Len(fnm) = 4) Then
   'ファイルの検索
   fnms = PathDb_EEprom + "\" + fnm + "-??.TXT"
   Tmp1 = Dir(fnms)
   If (Tmp1 = "") Then
    fnms = App.Path + "\" + fnm + "-??.TXT"
    PathDb_EEprom = App.Path
   End If
   Tmp1 = Dir(fnms)
   'ファイルが無い場合は終了する
   If (Trim(Tmp1) = "") Then
    ReadEEpromDataForQA = 1
    Exit Do
   End If
   '最新の部番ファイル名を検索する
   Do
    fno = Val("&H" + Mid$(Tmp1, Len(Tmp1) - 5, 2))
    If (fno > fnox) Then
     fnox = fno
    End If
    '次の部番ファイル名を選択する
    Tmp1 = Dir
    If (Trim(Tmp1) = "") Then
     Exit Do
    End If
   Loop
   If (fnox = -1) Then
    Xer = -2
    Exit Do
   End If
   'ファイル名を設定する
   fnmn = PathDb_EEprom + "\" + fnm + "-" + Right$("00" + Hex$(fnox), 2) + ".TXT"
  Else
   If (Mid$(fnm, 5, 1) = "-") And (Len(fnm) = 7) Then
    fnms = PathDb_EEprom + "\" + fnm + ".TXT"
    Tmp1 = Dir(fnms)
    If (Tmp1 <> "") Then
     fnmn = fnms
    Else
     Xer = -2
     Exit Do
    End If
    fnox = Val("&H" + Mid$(fnm, 6, 2))
   Else
    Xer = -2
    Exit Do
   End If
  End If
  'ファイルをオープンする
  Open fnmn For Input As #3
  If (Xer <> 0) Then
   ReadEEpromDataForQA = 1
   Exit Do
  End If
 Loop
EXXD:
 '戻り値の設定
 ReadEEpromDataForQA = No
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers_ReadEEpromDataForQA:
 No = -1
 GoTo EXXD
 
End Function
Public Function DividerArray(ByRef STmp As Variant, ByVal Tmp As String, ByVal CutLen As Integer) As Boolean
'*************************************************
'機能説明：ﾃﾞｰﾀの配列分配
'種類　　：関数
'引数　　：
'戻り値　：無
'*************************************************

'*************************************************
'function illustration：division for sequence data
'type　　             ：function
'parameter            ：STmp(sequence data after it divides),Tmp(sequence data beforeit divides),Cuten
'return　             ：true:normality,false:abnormality
'*************************************************

Dim i As Integer
Dim j As Long
Dim Xer As Boolean

 '格納されるデータの内容にかかわらず、バリアント型変数のサイズは常に 16 バイトです。
 'オブジェクト、文字列、および配列のデータは、バリアント型変数の領域自体には格納されません。
 'それらのデータはほかの場所に格納され、バリアント変数には、オブジェクトの参照あるいは文字列
 'または配列のポインタを表す 4 バイトの値が格納されます。

 '戻り値の初期設定
 Xer = True
 'エラー処理の設定
 On Error GoTo Ers_DividerArray
 '変数の初期化
 '文字列配列 (可変長) 要素はすべて長さ 0 の文字列 ("") に設定されます。
 Erase STmp
 '分配処理
 If ((Len(Tmp) \ CutLen) > 0) Then
  '-1:分割後のﾃﾞｰﾀ数は Len(Tmp) \ CutLen となり、配列に格納する場合
  '   0～となるので、計算値より １だけ少なくなる。
  If (((Len(Tmp) \ CutLen) - 1) > UBound(STmp)) Then
   '配列の指定された次元で使用できる添字の最大値を調べる。
   j = UBound(STmp)
  Else
   j = (Len(Tmp) \ CutLen) - 1
  End If
  For i = 0 To j
   'ASCII文字の内、各要素の先頭文字のASCIIｺｰﾄﾞ：0は無効ﾃﾞｰﾀと判断した
   If (Asc(Mid$(Tmp, CutLen * i + 1, 1)) > 0) And (CutLen * (i + 1) <= Len(Tmp)) Then
    '分配後のﾃﾞｰﾀ内部割付は、[OP部]→Stmp(0),[D0]～[D41]→Stmp(1)～Stmp(42)
    STmp(i) = CStr(IIf(IsNull(Mid$(Tmp, CutLen * i + 1, CutLen)), "  ", Mid$(Tmp, CutLen * i + 1, CutLen)))
   Else
    '無効ﾃﾞｰﾀの場合は、空白にする
    STmp(i) = Space(CutLen)
   End If
  Next i
 End If
 '戻り値の設定
 DividerArray = Xer
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers_DividerArray:
 #If (MenteMenu = True) Then
  Call MsgBox("Can't do function of DividerArray()!!", vbCritical, "Message Box - DividerArray")
 #End If
 Xer = False
 Resume Next

End Function

Public Function JointArray(ByVal STmp As Variant, ByRef Tmp As String) As Boolean
'*************************************************
'機能説明：ﾃﾞｰﾀの配列分配
'種類　　：関数
'引数　　：
'戻り値　：無
'*************************************************

'*************************************************
'function illustration：jointing for sequence data
'type　　             ：function
'parameter            ：STmp(sequence data after it unites),Tmp(sequence data before it unites)
'return　             ：true:normality,false:abnormality
'*************************************************

Dim i As Integer
Dim j As Long
Dim JTmp As String
Dim Xer As Boolean

 '格納されるデータの内容にかかわらず、バリアント型変数のサイズは常に 16 バイトです。
 'オブジェクト、文字列、および配列のデータは、バリアント型変数の領域自体には格納されません。
 'それらのデータはほかの場所に格納され、バリアント変数には、オブジェクトの参照あるいは文字列
 'または配列のポインタを表す 4 バイトの値が格納されます。

 '戻り値の初期設定
 Xer = True
 'エラー処理の設定
 On Error GoTo Ers_JointArray
 '結合処理
 JTmp = ""
 '配列の指定された次元で使用できる添字の最大値を調べる。
 j = UBound(STmp)
 For i = 0 To j
  '分配後のﾃﾞｰﾀ内部割付は、[OP部]→Stmp(0),[D0]～[D41]→Stmp(2)～Stmp(42)
  If (STmp(i) = "") Then
   Exit For
  End If
  JTmp = JTmp + STmp(i)
 Next i
 'ﾃﾞｰﾀの代入
 Tmp = Format(JTmp, ">") + Space$(100)
 '戻り値の設定
 JointArray = Xer
 'エラー処理の解除
 On Error GoTo 0
 '終了
 Exit Function

'エラー処理ルーチン
Ers_JointArray:
 #If (MenteMenu = True) Then
  Call MsgBox("Can't do function of JointArray()!!", vbCritical, "Message Box - JointArray")
 #End If
 Xer = False
 Resume Next

End Function

'070518 ５０Ｈｚ／６０Ｈｚ対応追加
Public Function Load_HataData() As Boolean

'*************************************************
'function illustration：all Sebango data read
'type　　             ：function
'parameter            ：nothing
'return　             ：true:normality,false:abnormality
'*************************************************
Dim i As Integer
Dim j As Integer
Dim PathTmp As String
Dim Ret As Boolean

    Ret = True
    
    On Error GoTo Ers_Load_HataData
    
    If (Dir(PathDb_SetData + "\HataData.csv", vbNormal) <> "") Then
        Open PathDb_SetData + "\HataData.csv" For Input As #1
        
        For i = 1 To 9999
            With HataData(i)
                Input #1, .Number
                Input #1, .Name
                Input #1, .VoltFlg
                Input #1, .Freq
                Input #1, .Phase
                Input #1, .PowerLine
                Input #1, .ChekerFlg
                Input #1, .UsefulAVR
                Input #1, .ByPassSel
                Input #1, .InOut
                Input #1, .PTFile

                For j = 0 To 5
                    Input #1, .CTHeater(j)
                Next j

                Input #1, .FanRpm
                
                '070518
                Input #1, .FanFreq
        
                '070518
                'For j = 0 To 7
                For j = 0 To 15
                    Input #1, .Fan(j)
                Next j
            
                For j = 0 To 1
                    Input #1, .CoolPower(j)
                Next j

                For j = 0 To 1
                    Input #1, .CoolPrs(j)
                Next j

                For j = 0 To 1
                    Input #1, .CoolCur(j)
                Next j

                For j = 0 To 1
                    Input #1, .HotPower(j)
                Next j

                For j = 0 To 1
                    Input #1, .HotPrs(j)
                Next j

                For j = 0 To 1
                    Input #1, .HotCur(j)
                Next j

                Input #1, .WrtEEPFile
                Input #1, .CmpEEPFile
                Input #1, .IDFile
                Input #1, .CmdFile
                Input #1, .CCmdFile
                Input #1, .ChkJig1
                Input #1, .ChkJig2
                Input #1, .FanNum
                Input #1, .RefCharge
                
                '070518
                For j = 0 To 9
                    Input #1, .Reserve(j)
                Next j
                
                Input #1, .MenteDate
            End With
        Next i
        
        Close #1
    Else
        Ret = False
    End If
    
EXXD:
    Load_HataData = Ret
 
    On Error GoTo 0
 
    Exit Function

Ers_Load_HataData:
    Ret = False
    Resume Next
    
End Function

Public Function ReadSettingAdBoard(ByRef Visual As Variant, ByRef RangeMax As Variant, ByRef RangeMin As Variant, ByRef SInpMax As Variant, ByRef SInpMin As Variant, ByRef SOutMax As Variant, ByRef SOutMin As Variant, ByRef SensorLayout As SensorChLayout) As Boolean

'*************************************************
'function illustration：drawing data and range data read for A/D board
'type　　             ：function
'parameter            ：Visual(visible flag),RangeMax,RangeMin,SInpMax(sensor input data(max)),SInpMin(sensor input data(minimum)),SOutMax(sensor output data(max)),SOutMin(sensor output data(minimum)),SensorLayout
'return　             ：true:normality,false:abnormality
'*************************************************

Dim i As Integer
Dim j As Integer
Dim Tmp As String
Dim Xer As Boolean
Dim tmpint As Integer

    Xer = True
 
    On Error GoTo Ers_ReadSettingAdBoard
 
    GoSub ClearAdChanel
 
    If (Dir(PathDb_SetData + "\ADBoard.csv") <> "") Then
        Open PathDb_SetData + "\ADBoard.csv" For Input As #1
    Else
        Xer = False
        GoTo EXXD
    End If
 
    For i = 0 To AdBoardChMax - 1
        Input #1, tmpint

        Input #1, Tmp

        Input #1, Visual(i)
        
        Input #1, RangeMax(i)

        Input #1, RangeMin(i)

        Input #1, SInpMax(i)

        Input #1, SInpMin(i)

        Input #1, SOutMax(i)

        Input #1, SOutMin(i)

        Select Case Tmp
            Case BypassJigR22
                SensorLayout.BpR22 = i
            Case BypassJigR407C
                SensorLayout.BpR407C = i
            Case BypassJigR410A_1
                SensorLayout.BpR410A(0) = i
            Case BypassJigR410A_2
                SensorLayout.BpR410A(1) = i
            Case ClampJig_1
                SensorLayout.CrampMeter(0) = i
            Case ClampJig_2
                SensorLayout.CrampMeter(1) = i
            Case InjJigR22_1
                SensorLayout.InjR22(0) = i
            Case InjJigR22_2
                SensorLayout.InjR22(1) = i
            Case InjJigR407C_1
                SensorLayout.InjR407C(0) = i
            Case InjJigR407C_2
                SensorLayout.InjR407C(1) = i
            Case InjJigR410A_1
                SensorLayout.InjR410A(0) = i
            Case InjJigR410A_2
                SensorLayout.InjR410A(1) = i
            Case CurrentRJig
                SensorLayout.CurrentR = i
            Case CurrentTJig
                SensorLayout.CurrentT = i
            Case PowerJig
                SensorLayout.Power = i
 
 '20070705 電力、電流の定義追加
            Case Current1RJig
                SensorLayout.Current1R = i
            Case Current1TJig
                SensorLayout.Current1T = i
            Case Power1Jig
                SensorLayout.Power1 = i
            Case Current2RJig
                SensorLayout.Current2R = i
            Case Current2TJig
                SensorLayout.Current2T = i
            Case Power2Jig
                SensorLayout.Power2 = i
 
            Case Th1Jig
                SensorLayout.Th(0) = i
            Case Th2Jig
                SensorLayout.Th(1) = i
            Case Th3Jig
                SensorLayout.Th(2) = i
            Case Th4Jig
                SensorLayout.Th(3) = i
            Case Th5Jig
                SensorLayout.Th(4) = i
            Case Th6Jig
                SensorLayout.Th(5) = i
            Case PrsSensor1
                SensorLayout.PS(0) = i
            Case PrsSensor2
                SensorLayout.PS(1) = i
            Case PrsSensor3
                SensorLayout.PS(2) = i
            Case Else
        End Select
    Next i

Jmp:
    Close #1
    
EXXD:
 ReadSettingAdBoard = Xer
 
 On Error GoTo 0
 
 Exit Function


ClearAdChanel:
    SensorLayout.BpR22 = -1
    SensorLayout.BpR407C = -1
    SensorLayout.CurrentR = -1
    SensorLayout.CurrentT = -1
    SensorLayout.Power = -1
 
    For i = 0 To 1
        SensorLayout.InjR22(i) = -1
        SensorLayout.InjR407C(i) = -1
        SensorLayout.CrampMeter(i) = -1
        SensorLayout.BpR410A(i) = -1
        SensorLayout.InjR410A(i) = -1
    Next i
 
    For i = 0 To 5
        SensorLayout.Th(i) = -1
    Next i
 
    For i = 0 To 2
        SensorLayout.PS(i) = -1
    Next i
    
    Return

Ers_ReadSettingAdBoard:
    j = MsgBox("Don't Read Data of A/D Board Setting!!" + Chr$(13) + Chr$(13) + PathDb_SetData + "\ADBoard.csv", vbCritical, "Message Box - ReadSettingAdBoard")
    Xer = False
    Resume Next

End Function

Public Function ReadSettingCommunication() As Boolean

'*************************************************
'function illustration：communication port setting
'type　　             ：function
'parameter            ：nothing
'return　             ：true:normality,false:abnormality
'*************************************************

Dim Tmp1 As String
Dim i As Integer
Dim j As Integer
Dim Xer As Boolean
 
    On Error GoTo Ers_ReadSettingCommunication
    
    Xer = True
 
    If (Dir(PathDb_SetData + "\PCSET2.csv", vbNormal) <> "") Then
        Open PathDb_SetData + "\PCSET2.csv" For Input As #1
  
        Line Input #1, Tmp1
        DIO_UsefulFlg = Val(Tmp1)
  
        Line Input #1, Tmp1
        AD_UsefulFlg = Val(Tmp1)
  
        Line Input #1, Tmp1
        BCR_UsefulFlg = Val(Tmp1)
  
        Line Input #1, Tmp1
        ID_UsefulFlg = Val(Tmp1)
  
        Line Input #1, Tmp1
        Plc_UsefulFlg = Val(Tmp1)
  
        Line Input #1, Tmp1
        SP_UsefulFlg = Val(Tmp1)
  
        Line Input #1, Tmp1
        EX4_UsefulFlg = Val(Tmp1)
  
        Line Input #1, Tmp1
        QA_UsefulFlg = Val(Tmp1)
  
        Line Input #1, Tmp1
        NSKY_UsefulFlg = Val(Tmp1)
  
        Line Input #1, Tmp1
        LK_UsefulFlg = Val(Tmp1)
  
        Line Input #1, Tmp1
        SKY63_UsefulFlg = Val(Tmp1)
  
        Line Input #1, Tmp1
        Rs232Ch_BCR = Val(Tmp1)
  
        Line Input #1, Tmp1
        Rs232Ch_ID = Val(Tmp1)
  
        Line Input #1, Tmp1
        Rs232Ch_PLC = Val(Tmp1)
  
        Line Input #1, Tmp1
        Rs232Ch_SP = Val(Tmp1)
  
        Line Input #1, Tmp1
        Rs232Ch_EX4 = Val(Tmp1)
  
        Line Input #1, Tmp1
        Rs232Ch_QA = Val(Tmp1)
  
        Line Input #1, Tmp1
        Rs232Ch_NSky = Val(Tmp1)
  
        Line Input #1, Tmp1
        Rs232Ch_LK = Val(Tmp1)
  
        Line Input #1, Tmp1
        Rs232Ch_SKY63 = Val(Tmp1)
        
        Erase Rs232C_Pa
        For i = 0 To 8
            Line Input #1, Tmp1
            Rs232C_Pa(i, 0) = CLng(Val(Mid$(Tmp1, 1, 5)))
            Rs232C_Pa(i, 1) = CLng(Val(Mid$(Tmp1, 6, 1)))
            Rs232C_Pa(i, 2) = CLng(Val(Mid$(Tmp1, 7, 1)))
            Rs232C_Pa(i, 3) = CLng(Val(Mid$(Tmp1, 8, 1)))
            Rs232C_Pa(i, 4) = CLng(Val(Mid$(Tmp1, 9, 1)))
        Next i
  
        Line Input #1, Tmp1
        DioDriverNo = Tmp1
  
        Line Input #1, Tmp1
        DioGroupNo = Tmp1
  
        Close #1
    Else
        Xer = False
 
    End If

EXXD:
    On Error GoTo 0
 
    ReadSettingCommunication = Xer
 
    Exit Function

Ers_ReadSettingCommunication:
    j = MsgBox("Don't Read Data of RS232C Setting!!" + Chr$(13) + Chr$(13) + PathDb_SetData + "\PCSET2.CSV", vbCritical, "Message Box - ReadSettingCommunication")
    Xer = False
    Resume Next
 
End Function

Public Function ReadSafetySetting(ByRef DeviceSafety As Variant, ByRef SensorKeyWord As SensorChLayout) As Boolean

'*************************************************
'function illustration：sefety setting data read
'type　　             ：function
'parameter            ：DeviceSafety,SensorKeyWord
'return　             ：true:normality,false:abnormality
'*************************************************

Dim i As Integer
Dim j As Integer
Dim Tmp As String
Dim Xer As Boolean
Dim tmpint As Integer

    Xer = True
 
    On Error GoTo Ers_ReadSafetySetting
 
    If (Dir(PathDb_SetData + "\Safety.csv") <> "") Then
        Open PathDb_SetData + "\Safety.csv" For Input As #1
    Else
        Xer = False
        GoTo EXXD
    End If
    
    For i = 0 To AdBoardChMax - 1
        DeviceSafety(1, j) = -1
        DeviceSafety(2, j) = -1
    Next i
 
    For i = 0 To AdBoardChMax - 1
    
        If EOF(1) = True Then
            Exit For
        End If
    
        Input #1, tmpint
        
        Input #1, Tmp
  
        Select Case Tmp
            Case BypassJigR22
                j = SensorKeyWord.BpR22
            Case BypassJigR407C
                j = SensorKeyWord.BpR407C
            Case BypassJigR410A_1
                j = SensorKeyWord.BpR410A(0)
            Case BypassJigR410A_2
                j = SensorKeyWord.BpR410A(1)
            Case ClampJig_1
                j = SensorKeyWord.CrampMeter(0)
            Case ClampJig_2
                j = SensorKeyWord.CrampMeter(1)
            Case InjJigR22_1
                j = SensorKeyWord.InjR22(0)
            Case InjJigR407C_1
                j = SensorKeyWord.InjR407C(0)
            Case InjJigR407C_2
                j = SensorKeyWord.InjR407C(1)
            Case InjJigR410A_1
                j = SensorKeyWord.InjR410A(0)
            Case InjJigR410A_2
                j = SensorKeyWord.InjR410A(1)
            Case CurrentRJig
                j = SensorKeyWord.CurrentR
            Case CurrentTJig
                j = SensorKeyWord.CurrentT
            Case PowerJig
                j = SensorKeyWord.Power
            
            '20070705 電力、電流の定義追加
            Case Current1RJig
                j = SensorKeyWord.Current1R
            Case Current1TJig
                j = SensorKeyWord.Current1T
            Case Power1Jig
                j = SensorKeyWord.Power1
            Case Current2RJig
                j = SensorKeyWord.Current2R
            Case Current2TJig
                j = SensorKeyWord.Current2T
            Case Power2Jig
                j = SensorKeyWord.Power2

            Case Th1Jig
                j = SensorKeyWord.Th(0)
            Case Th2Jig
                j = SensorKeyWord.Th(1)
            Case Th3Jig
                j = SensorKeyWord.Th(2)
            Case Th4Jig
                j = SensorKeyWord.Th(3)
            Case Th5Jig
                j = SensorKeyWord.Th(4)
            Case Th6Jig
                j = SensorKeyWord.Th(5)
            Case PrsSensor1
                j = SensorKeyWord.PS(0)
            Case PrsSensor2
                j = SensorKeyWord.PS(1)
            Case PrsSensor3
                j = SensorKeyWord.PS(2)
            Case Else
                j = -1
        End Select
  
        If (j >= 0) Then
            Input #1, Tmp
            DeviceSafety(1, j) = Tmp
            Input #1, Tmp
            DeviceSafety(2, j) = Tmp
        End If
  
    Next i

Jmp:
    Close #1

EXXD:
    ReadSafetySetting = Xer
 
    On Error GoTo 0
 
    Exit Function

Ers_ReadSafetySetting:
    j = MsgBox("Don't Read Data of SafetySetting!!", vbCritical, "Message Box - ReadSafetySetting")
    Xer = False
    Resume Next

End Function

'now no use
Public Function ReadRamSettingForLK(ByVal FileName As String, ByRef RamDTmp As ReadRamCmpDataFormat) As Boolean
'*************************************************
'機能説明：RAMﾃﾞｰﾀの基準ﾌｧｲﾙ読込処理
'種類　　：関数
'引数　　：FileName→ﾌｧｲﾙ名(累進記号は除く)
'         RamDTmp→基準ﾃﾞｰﾀ(初期化済み)
'戻り値　：無
'*************************************************
Dim i As Integer
Dim j As Integer
Dim k As Integer
Dim Tmp1 As String
Dim Tmp2 As String
Dim PathTmp As String
Dim Xer As Boolean
Dim count As Integer

 'エラー処理の設定
 On Error GoTo Ers_ReadRamSettingForLK
 '戻り値の初期設定
 Xer = True
 'ﾃﾞｰﾀ数の初期化
 For i = 0 To 4
  EepromDataRows(i) = 0
 Next i
 'EEPROMﾃﾞｰﾀの初期化
 GoSub Clear
 'ﾌｧｲﾙの検索
 If (Dir(PathDb_EEprom + "\" + FileName, vbNormal) <> "") Then
  Tmp1 = Dir(PathDb_EEprom + "\" + FileName, vbNormal)
  Do
   '次のファイルを検索
   Tmp2 = Dir
   If (Trim(Tmp2) = "") Then
    'ファイルがなければ終了
    Exit Do
   End If
   'ファイル名の更新
   Tmp1 = Tmp2
  Loop
 Else
  'ファイルが1つも見つからない場合
  Xer = False
  Call MsgBox("There isn't Files of Ram Data for LK!!", vbCritical, "Message Box - ReadRamSettingForLK")
  GoTo EXXD
 End If
 'ファイル名の設定
 FileName = PathDb_EEprom + "\" + Tmp1
 '分岐処理
 If (Dir(FileName, vbNormal) <> "") Then
  Open FileName For Input As #1
  '読込み後、破棄する
  Line Input #1, Tmp1
  'ファイルタイトル名
  Line Input #1, Tmp1
  RamDTmp.RamFileTitle = Tmp1
  '読込み後、破棄する
  Line Input #1, Tmp1
  '読込み後、破棄する
  Line Input #1, Tmp1
  'ソフトバージョン
  Line Input #1, Tmp1
  i = InStr(1, Tmp1, ";")
  Tmp1 = Trim(Mid$(Tmp1, i + 1))
  For j = 0 To 4
   i = InStr(1, Tmp1, ",")
   If (i > 1) Then
    RamDTmp.SoftVer(j) = Right$("00" + Trim(Left$(Tmp1, i - 1)), 2)
    Tmp1 = Mid$(Tmp1, i + 1)
   Else
    RamDTmp.SoftVer(j) = Right$("00" + Trim(Tmp1), 2)
    Exit For
   End If
  Next j
  'ﾃﾞｰﾀ数の保存
  EepromDataRows(0) = 5
  '読込み後、破棄する
  Line Input #1, Tmp1
  'カウンタの初期化
  count = 0
  j = 0
  Do
   '読み込みデータがない場合は、終了とする
   If (EOF(1) = True) Then
    Exit Do
   End If
   'ソフトバージョン
   Line Input #1, Tmp1
   '行番号の読込
   i = InStr(1, Tmp1, ".")
   '行番号の指示がない場合は、以降の処理を実行しない
   If (i = 0) Then
    '読込み後、破棄する
    i = -1
    GoTo Jmp
   End If
   '行番号の特定
   k = CInt(Left$(Tmp1, i - 1))
   '行番号によるﾃﾞｰﾀ識別
   If (j > k) Then
    count = count + 1
   End If
   '行番号の保存
   j = k
   '各ﾃﾞｰﾀ種類ごとの行数を保存：+1：EepromDataRows(0)は、SoftVerﾃﾞｰﾀに割り当てるため。
   EepromDataRows(count + 1) = j
   'ﾃﾞｰﾀの抽出
   i = InStr(1, Tmp1, ";")
   Tmp1 = Mid$(Tmp1, i + 1)
   'ﾃﾞｰﾀの読込
   Select Case count
    Case 0
     'ｾﾝｻ ｵﾌﾟｼｮﾝ
     Select Case j
      Case 1
       RamDTmp.USDA_Sensor(0) = CInt(Trim(Tmp1))
       RamDTmp.USDA_Sensor(1) = CInt(Trim(Tmp1))
      Case 2
       RamDTmp.DHU_Control(0) = CInt(Trim(Tmp1))
       RamDTmp.DHU_Control(1) = CInt(Trim(Tmp1))
      Case Else
       '特に何もしない
     End Select
    Case 1
     'ｺﾝﾄﾛｰﾗ 基本設定
     Select Case j
      Case 1
       RamDTmp.DECOS_Ver(0) = CInt(Trim(Tmp1))
       RamDTmp.DECOS_Ver(1) = CInt(Trim(Tmp1))
      Case 2
       RamDTmp.Log_Interval(0) = CInt(Trim(Tmp1))
       RamDTmp.Log_Interval(1) = CInt(Trim(Tmp1))
      Case 3
       RamDTmp.ChartLessSensor(0) = CInt(Trim(Tmp1))
       RamDTmp.ChartLessSensor(1) = CInt(Trim(Tmp1))
      Case 4
       RamDTmp.Power(0) = CInt(Trim(Tmp1))
       RamDTmp.Power(1) = CInt(Trim(Tmp1))
      Case 5
       RamDTmp.Hp(0) = CInt(Trim(Tmp1))
       RamDTmp.Hp(1) = CInt(Trim(Tmp1))
      Case 6
       RamDTmp.DISP_OffMode(0) = CInt(Trim(Tmp1))
       RamDTmp.DISP_OffMode(1) = CInt(Trim(Tmp1))
      Case 7
       RamDTmp.Comp_Load(0) = CInt(Trim(Tmp1))
       RamDTmp.Comp_Load(1) = CInt(Trim(Tmp1))
      Case 8
       RamDTmp.Reheat_Piping(0) = CInt(Trim(Tmp1))
       RamDTmp.Reheat_Piping(1) = CInt(Trim(Tmp1))
      Case 9
       RamDTmp.FA_Setting(0) = CInt(Trim(Tmp1))
       RamDTmp.FA_Setting(1) = CInt(Trim(Tmp1))
      Case Else
       '
     End Select
    Case 2
     'ｵﾌﾟｼｮﾝ設定
     Select Case j
      Case 1
       RamDTmp.ChartLessAlerm = CInt(Trim(Tmp1))
      Case 2
       RamDTmp.USDA_Setting = CInt(Trim(Tmp1))
      Case 3
       RamDTmp.H001 = CInt(Trim(Tmp1))
      Case 4
       RamDTmp.H002 = CInt(Trim(Tmp1))
      Case 5
       RamDTmp.H003 = CInt(Trim(Tmp1))
      Case 6
       RamDTmp.H004 = CInt(Trim(Tmp1))
      Case 7
       RamDTmp.H005 = CInt(Trim(Tmp1))
      Case 8
       RamDTmp.H006 = CInt(Trim(Tmp1))
      Case 9
       RamDTmp.D1xx = CInt(Trim(Tmp1))
      Case 10
       RamDTmp.D2xx = CInt(Trim(Tmp1))
      Case 11
       RamDTmp.D3xx = CInt(Trim(Tmp1))
      Case 12
       RamDTmp.D_1x = CInt(Trim(Tmp1))
      Case 13
       RamDTmp.D_2x = CInt(Trim(Tmp1))
      Case 14
       RamDTmp.CorF = CInt(Trim(Tmp1))
      Case Else
       '
     End Select
    Case 3
     Select Case j
      Case 1
       '特に何もしない
      Case 2
       RamDTmp.GMT = CSng(CInt(Trim(Tmp1)))
      Case Else
       '特に何もしない
     End Select
    Case Else
     '特に何もしない
   End Select
Jmp:
  Loop Until (((count >= 3) And (i = -1)) Or (EOF(1) = True))
  'ファイルのクローズ
  Close #1
  '異常表示
  If (Xer = False) Then
   Call MsgBox("Don't Read DataBase of Files of Ram Data for LK!!", vbCritical, "Message Box - ReadRamSettingForLK")
  End If
 Else
  'ﾌｧｲﾙがない場合
  Call MsgBox("There isn't Files of Ram Data for LK!!", vbCritical, "Message Box - ReadRamSettingForLK")
  Xer = False
 End If
EXXD:
 'エラー処理の解除
 On Error GoTo 0
 '戻り値の設定
 ReadRamSettingForLK = Xer
 '終了
 Exit Function

'ﾃﾞｰﾀの初期化
Clear:
 For i = 0 To 4
  RamDTmp.SoftVer(i) = Space(2)
 Next i
 For i = 0 To 1
  RamDTmp.USDA_Sensor(i) = -11
  RamDTmp.DHU_Control(i) = -11
  RamDTmp.DECOS_Ver(i) = -11
  RamDTmp.Log_Interval(i) = -11
  RamDTmp.ChartLessSensor(i) = -11
  RamDTmp.Power(i) = -11
  RamDTmp.Hp(i) = -11
  RamDTmp.DISP_OffMode(i) = -11
  RamDTmp.Comp_Load(i) = -11
  RamDTmp.Reheat_Piping(i) = -11
 Next i
 RamDTmp.ChartLessAlerm = -11
 RamDTmp.USDA_Setting = -11
 RamDTmp.H001 = -11
 RamDTmp.H002 = -11
 RamDTmp.H003 = -11
 RamDTmp.H004 = -11
 RamDTmp.H005 = -11
 RamDTmp.H006 = -11
 RamDTmp.D1xx = -11
 RamDTmp.D2xx = -11
 RamDTmp.D3xx = -11
 RamDTmp.D_1x = -11
 RamDTmp.D_2x = -11
 RamDTmp.CorF = -11
 RamDTmp.GMT = -999
 RamDTmp.RamFileName = Space(128)
 RamDTmp.RamFileTitle = Space(128)
 Return

'エラー処理ルーチン
Ers_ReadRamSettingForLK:
 Xer = False
 Resume Next

End Function

Public Function SqParameterSet(HataNo As Integer) As Boolean

'*************************************************
'function illustration：translation of sequence data(file data -> execution data)
'type　　             ：function
'parameter            ：HataNo(Sebango)
'return　             ：true:normality,false:abnormality
'*************************************************

Dim i As Integer
Dim ii As Integer
Dim Xer As Boolean
Dim TmpS(42) As String
Dim EEPPos As Integer
Dim k As Integer
Dim str1 As String
Dim BuzzOn_F As Integer

Dim Add_F As Integer
Dim EEPLenChg_F As Integer

Dim DW_F As Integer
Dim ll As Integer
Dim kk As Integer

'070517 シーケンサー入出力変数追加による判定追加
Dim intI As Integer
Dim strY As String
Dim intB As Integer
    
    On Error GoTo Ers_SqParameterSet
    
    SQData_Clear
    
    ii = 1
    BuzzOn_F = 0
    
    Add_F = 0
    EEPLenChg_F = 0
    
    DW_F = 0

    Do
        Sqdata(ii).Vlt_FL = IIf(IsNull(Sq_data(ii).Power_F), "0", Sq_data(ii).Power_F)
        Sqdata(ii).BP_GS = IIf(IsNull(Sq_data(ii).Gas_F), "0", Sq_data(ii).Gas_F)
        Sqdata(ii).BP_LQ = IIf(IsNull(Sq_data(ii).Liquid_F), "0", Sq_data(ii).Liquid_F)
        Sqdata(ii).Mode_No = IIf(IsNull(Sq_data(ii).ModeNo), "000", Sq_data(ii).ModeNo)
        Sqdata(ii).Err_Code = IIf(IsNull(Sq_data(ii).ErrorNo), "000", Sq_data(ii).ErrorNo)
        
        Sqdata(ii).AbsCalc = IIf(IsNull(Sq_data(ii).AbsCalc), 0, Sq_data(ii).AbsCalc)
        
        Sqdata(ii).ReqSndFlg = "1"
        
        Sqdata(ii).SND_MD = IIf(IsNull(Left(Sq_data(ii).SendData, 2)), "00", Left(Sq_data(ii).SendData, 2))
        Sqdata(ii).SND_D_Len = IIf(IsNull(Mid(Sq_data(ii).SendData, 3, 2)), "00", Mid(Sq_data(ii).SendData, 3, 2))
        
        Sqdata(ii).SND_T1HD = Trim(Sq_data(ii).HeaderT1)
        Sqdata(ii).SND_T2HD = Trim(Sq_data(ii).HeaderT2)
        
        If (ModelBaseDB.ChekerFlg = 3 Or ModelBaseDB.ChekerFlg = 5) Then
            If Sqdata(ii).SND_MD = "IM" Then
                DW_F = 0
                Sqdata(ii).SND_DFL = ""
                Sqdata(ii).SND_HD = ""
                Sqdata(ii).SND_D_Len = "09"
                Sqdata(ii).Snd_D = "  000000010000"
            ElseIf Sqdata(ii).SND_MD = "DW" Then    'ダイレクトダウンロード(STEP1)
                If ModelBaseDB.ChekerFlg = 3 Then
                    DW_F = 1
                
                    Xer = LoadWriteDownLoadFile(ModelBaseDB.WrtEEPFile)
                    
                    ll = 0
                    
                    For kk = 900 To RT_Step_Max - 1 Step 2
                        If Trim(WrtDownLoad(ll)) <> "" Then
                            Sqdata(kk).SND_T1HD = Left$(Trim(WrtDownLoad(ll)), 8)

                            Sqdata(kk).SND_MD = "T1"
                            
                            Sqdata(kk).SND_HD = ""
                            Sqdata(kk).SND_DFL = ""
                            'Sqdata(kk).Snd_D = "T1" + Mid$(Trim(WrtDownLoad(ll)), 9)
                            Sqdata(kk).Snd_D = Mid$(Trim(WrtDownLoad(ll)), 11)
        
                            Sqdata(kk).SND_D_Len = IIf(IsNull(Mid(WrtDownLoad(ll), 9, 2)), "00", Mid(WrtDownLoad(ll), 9, 2))
                    
                            Sqdata(kk).SND_D_Len = Format(CInt("&H" + Sqdata(kk).SND_D_Len), "00")
                            ll = ll + 1
                        Else
                            Exit For
                        End If
                    Next kk
                
                    ll = 0
                    
                    For kk = 901 To RT_Step_Max Step 2
                        If Trim(WrtDownLoad(ll)) <> "" Then
                            Sqdata(kk).SND_T1HD = Left$(Trim(WrtDownLoad(ll)), 8)

                            Sqdata(kk).SND_MD = "R1"
                            
                            Sqdata(kk).SND_HD = ""
                            Sqdata(kk).SND_DFL = ""
                            Sqdata(kk).Snd_D = ""
        
                            Sqdata(kk).SND_D_Len = "00"
                    
                            Sqdata(kk).SND_D_Len = Format(CInt("&H" + Sqdata(kk).SND_D_Len), "00")
                            ll = ll + 1
                        Else
                            Exit For
                        End If
                    Next kk
                End If
            Else
                DW_F = 0
                Sqdata(ii).SND_HD = ""
                Sqdata(ii).SND_DFL = ""
                Sqdata(ii).Snd_D = IIf(IsNull(Mid(Sq_data(ii).SendData, 5, Len(Sq_data(ii).SendData))), Space$(258), _
                                       Mid(Sq_data(ii).SendData, 5, Len(Sq_data(ii).SendData)))
        
                If Trim(Sqdata(ii).SND_D_Len) <> "" Then
                    Sqdata(ii).SND_D_Len = Format(CInt("&H" + Sqdata(ii).SND_D_Len), "00")
                End If
            End If
        ElseIf ModelBaseDB.ChekerFlg = 6 Then
            
            If Sqdata(ii).SND_MD = "RQ" Then
                Sqdata(ii).SND_HD = ""
                Sqdata(ii).SND_DFL = Mid(Sq_data(ii).SendData, 7, 2)
                Sqdata(ii).Snd_D = IIf(IsNull(Mid(Sq_data(ii).SendData, 5, 2)), Space$(258), _
                                       Mid(Sq_data(ii).SendData, 5, 2))
            Else
                Sqdata(ii).SND_HD = Mid(Sq_data(ii).SendData, 7, 4)
                Sqdata(ii).SND_DFL = Mid(Sq_data(ii).SendData, 5, 2)
                Sqdata(ii).Snd_D = IIf(IsNull(Mid(Sq_data(ii).SendData, 11, Len(Sq_data(ii).SendData))), Space$(258), _
                                       Mid(Sq_data(ii).SendData, 11, Len(Sq_data(ii).SendData)))
                Sqdata(ii).Snd_D = Sqdata(ii).SND_DFL + Sqdata(ii).Snd_D
                
                If Sqdata(ii).SND_MD = "SQ" Or Sqdata(ii).SND_MD = "MQ" Or Sqdata(ii).SND_MD = "IS" Then
                    Sqdata(ii).SND_DFL = "3C"
                ElseIf Sqdata(ii).SND_MD = "IM" Then
                    Sqdata(ii).SND_DFL = ""
                    Sqdata(ii).SND_HD = ""
                    Sqdata(ii).SND_D_Len = "09"
                    Sqdata(ii).Snd_D = "  010100000100"
                End If

            End If
            
        ElseIf ModelBaseDB.ChekerFlg = 8 Then
            Sqdata(ii).SND_HD = ""
            Sqdata(ii).SND_DFL = ""
            Sqdata(ii).Snd_D = IIf(IsNull(Mid(Sq_data(ii).SendData, 5, Len(Sq_data(ii).SendData))), Space$(258), _
                                   Mid(Sq_data(ii).SendData, 5, Len(Sq_data(ii).SendData)))
        
            If Trim(Sqdata(ii).SND_D_Len) <> "" Then
                Sqdata(ii).SND_D_Len = Format(CInt("&H" + Sqdata(ii).SND_D_Len), "00")
            End If
        '071201 SP
        ElseIf ModelBaseDB.ChekerFlg = 4 Then
            Sqdata(ii).SND_HD = ""
            Sqdata(ii).SND_DFL = ""
            Sqdata(ii).SND_D_Len = ""
            Sqdata(ii).Snd_D = IIf(IsNull(Mid(Sq_data(ii).SendData, 3, Len(Sq_data(ii).SendData))), Space$(258), _
                                   Mid(Sq_data(ii).SendData, 3, Len(Sq_data(ii).SendData)))
        '071201 Parallel
        ElseIf ModelBaseDB.ChekerFlg = 2 Then
            Sqdata(ii).SND_HD = ""
            Sqdata(ii).SND_DFL = ""
            Sqdata(ii).SND_D_Len = ""
            Sqdata(ii).Snd_D = IIf(IsNull(Mid(Sq_data(ii).SendData, 3, Len(Sq_data(ii).SendData))), Space$(258), _
                                   Mid(Sq_data(ii).SendData, 3, Len(Sq_data(ii).SendData)))
        Else
            Sqdata(ii).SND_HD = Mid(Sq_data(ii).SendData, 7, 4)
            Sqdata(ii).SND_DFL = Mid(Sq_data(ii).SendData, 5, 2)
            Sqdata(ii).Snd_D = IIf(IsNull(Mid(Sq_data(ii).SendData, 11, Len(Sq_data(ii).SendData))), Space$(258), _
                                   Mid(Sq_data(ii).SendData, 11, Len(Sq_data(ii).SendData)))
            Sqdata(ii).Snd_D = Sqdata(ii).SND_DFL + Sqdata(ii).Snd_D
        End If
        
        Sqdata(ii).ReqCmpRcvFlg = "1"
        
        Sqdata(ii).CmpRcv_MD = IIf(IsNull(Left(Sq_data(ii).RcvData, 2)), "00", Left(Sq_data(ii).RcvData, 2))
        Sqdata(ii).CmpRcv_Len = IIf(IsNull(Mid(Sq_data(ii).RcvData, 3, 2)), "00", Mid(Sq_data(ii).RcvData, 3, 2))
  
        If (ModelBaseDB.ChekerFlg = 3) Or (ModelBaseDB.ChekerFlg = 5) Then
            If DW_F = 1 Then  'ダイレクトダウンロード(STEP1)
                If ModelBaseDB.ChekerFlg = 3 Then
                    Xer = LoadCompareDownLoadFile(ModelBaseDB.CmpEEPFile)
                    
                    ll = 0
                    For kk = 900 To RT_Step_Max - 1 Step 2
                        If Trim(CmpDownLoad(ll)) <> "" Then
                            Sqdata(kk).CmpRcv_HD = ""
                            Sqdata(kk).CmpRcv_DFL = ""
                            Sqdata(kk).CmpRcv_D = "*"
                        
                            Sqdata(kk).CmpRcv_Len = ""
                            ll = ll + 1
                        Else
                            Exit For
                        End If
                    Next kk
                    
                    ll = 0
                    For kk = 901 To RT_Step_Max Step 2
                        If Trim(CmpDownLoad(ll)) <> "" Then
                            
                            Sqdata(kk).CmpRcv_MD = "R1"
                            
                            Sqdata(kk).CmpRcv_HD = ""
                            Sqdata(kk).CmpRcv_DFL = ""
                            'Sqdata(kk).CmpRcv_D = "R1" + Mid$(Trim(CmpDownLoad(ll)), 9)
                            Sqdata(kk).CmpRcv_D = Mid$(Trim(CmpDownLoad(ll)), 11)
        
                            Sqdata(kk).CmpRcv_Len = IIf(IsNull(Mid(CmpDownLoad(ll), 9, 2)), "00", Mid(CmpDownLoad(ll), 9, 2))
                    
                            Sqdata(kk).CmpRcv_Len = Format(CInt("&H" + Sqdata(kk).CmpRcv_Len), "00")
                            
                            Sqdata(kk).ReqCmpRcvFlg = "1"
                            ll = ll + 1
                        Else
                            Exit For
                        End If
                    Next kk
                End If
                
            Else
                Sqdata(ii).CmpRcv_HD = ""
                Sqdata(ii).CmpRcv_DFL = ""
                Sqdata(ii).CmpRcv_D = IIf(IsNull(Mid(Sq_data(ii).RcvData, 5, Len(Sq_data(ii).RcvData))), Space$(258), _
                                              Mid(Sq_data(ii).RcvData, 5, Len(Sq_data(ii).RcvData)))
            End If
        ElseIf ModelBaseDB.ChekerFlg = 6 Then
            
            Sqdata(ii).CmpRcv_DFL = ""
            
            If Sqdata(ii).CmpRcv_MD = "RQ" Then
                Sqdata(ii).CmpRcv_HD = Mid(Sq_data(ii).RcvData, 7, 4)
                Sqdata(ii).CmpRcv_D = IIf(IsNull(Mid(Sq_data(ii).RcvData, 5, Len(Sq_data(ii).RcvData))), Space$(258), _
                                          Mid(Sq_data(ii).RcvData, 5, 2))
                str1 = IIf(IsNull(Mid(Sq_data(ii).RcvData, 11, Len(Sq_data(ii).RcvData))), Space$(258), _
                                          Mid(Sq_data(ii).RcvData, 11, Len(Sq_data(ii).RcvData)))
                Sqdata(ii).CmpRcv_D = Sqdata(ii).CmpRcv_D + str1
            Else
                Sqdata(ii).CmpRcv_HD = Mid(Sq_data(ii).RcvData, 7, 4)
                Sqdata(ii).CmpRcv_D = IIf(IsNull(Mid(Sq_data(ii).RcvData, 11, Len(Sq_data(ii).RcvData))), Space$(258), _
                                          Mid(Sq_data(ii).RcvData, 11, Len(Sq_data(ii).RcvData)))
                Sqdata(ii).CmpRcv_D = Sqdata(ii).CmpRcv_DFL + Sqdata(ii).CmpRcv_D
            End If
            
        ElseIf ModelBaseDB.ChekerFlg = 8 Then
            Sqdata(ii).CmpRcv_HD = ""
            Sqdata(ii).CmpRcv_DFL = ""
            Sqdata(ii).CmpRcv_D = IIf(IsNull(Mid(Sq_data(ii).RcvData, 5, Len(Sq_data(ii).RcvData))), Space$(258), _
                                      Mid(Sq_data(ii).RcvData, 5, Len(Sq_data(ii).RcvData)))
        '071201 SP
        ElseIf ModelBaseDB.ChekerFlg = 4 Then
            Sqdata(ii).CmpRcv_HD = ""
            Sqdata(ii).CmpRcv_DFL = ""
            Sqdata(ii).CmpRcv_Len = ""
            Sqdata(ii).CmpRcv_D = IIf(IsNull(Mid(Sq_data(ii).RcvData, 3, Len(Sq_data(ii).RcvData))), Space$(258), _
                                      Mid(Sq_data(ii).RcvData, 3, Len(Sq_data(ii).RcvData)))
        '071201 Parallel
        ElseIf ModelBaseDB.ChekerFlg = 2 Then
            Sqdata(ii).CmpRcv_HD = ""
            Sqdata(ii).CmpRcv_DFL = ""
            Sqdata(ii).CmpRcv_Len = ""
            Sqdata(ii).CmpRcv_D = IIf(IsNull(Mid(Sq_data(ii).RcvData, 3, Len(Sq_data(ii).RcvData))), Space$(258), _
                                      Mid(Sq_data(ii).RcvData, 3, Len(Sq_data(ii).RcvData)))
        Else
            Sqdata(ii).CmpRcv_HD = Mid(Sq_data(ii).RcvData, 7, 4)
            Sqdata(ii).CmpRcv_DFL = Mid(Sq_data(ii).RcvData, 5, 2)
            Sqdata(ii).CmpRcv_D = IIf(IsNull(Mid(Sq_data(ii).RcvData, 11, Len(Sq_data(ii).RcvData))), Space$(258), _
                                      Mid(Sq_data(ii).RcvData, 11, Len(Sq_data(ii).RcvData)))
            Sqdata(ii).CmpRcv_D = Sqdata(ii).CmpRcv_DFL + Sqdata(ii).CmpRcv_D
        End If
        
        If DW_F = 1 Then
            
            'ＤＷのステップは強制的に９００ステップへ移行させる
            Sqdata(ii).SND_MD = ""
            Sqdata(ii).SND_HD = ""
            Sqdata(ii).SND_DFL = ""
            Sqdata(ii).Snd_D = ""
            Sqdata(ii).SND_D_Len = ""
            
            Sqdata(ii).CmpRcv_MD = ""
            Sqdata(ii).CmpRcv_HD = ""
            Sqdata(ii).CmpRcv_DFL = ""
            Sqdata(ii).CmpRcv_D = ""
            Sqdata(ii).CmpRcv_Len = ""
            
            Sqdata(ii).CMP_JP(1, 1) = "000"
            Sqdata(ii).CMP_JP(2, 1) = "000"
            Sqdata(ii).CMP_JP(3, 1) = "000"
            Sqdata(ii).CMP_JP(4, 1) = "900"
            Sqdata(ii).CMP_JP(5, 1) = "900"
            Sqdata(ii).CMP_JP(6, 1) = "900"
            
            'If ii >= 2 Then
            '    Sqdata(ii - 1).CMP_JP(5, 1) = 900 '１つ手前のステップ番号変更
            'End If

            ll = 0
            For kk = 900 To RT_Step_Max
                If Trim(Sqdata(kk).SND_MD) <> "" Then
                    Sqdata(kk).CMP_JP(1, 1) = "CMP"
                    Sqdata(kk).CMP_JP(2, 1) = "000"
                    Sqdata(kk).CMP_JP(3, 1) = "010"
                    Sqdata(kk).CMP_JP(4, 1) = CStr(kk)
                    Sqdata(kk).CMP_JP(5, 1) = CStr(kk + 1)
                    Sqdata(kk).CMP_JP(6, 1) = CStr(kk)
                    ll = ll + 1
                
                    Sqdata(kk).Vlt_FL = IIf(IsNull(Sq_data(ii).Power_F), "0", Sq_data(ii).Power_F)
                    Sqdata(kk).BP_GS = IIf(IsNull(Sq_data(ii).Gas_F), "0", Sq_data(ii).Gas_F)
                    Sqdata(kk).BP_LQ = IIf(IsNull(Sq_data(ii).Liquid_F), "0", Sq_data(ii).Liquid_F)
                    Sqdata(kk).Mode_No = IIf(IsNull(Sq_data(ii).ModeNo), "000", Sq_data(ii).ModeNo)
                    Sqdata(kk).Err_Code = IIf(IsNull(Sq_data(ii).ErrorNo), "000", Sq_data(ii).ErrorNo)
        
                    Sqdata(kk).AbsCalc = IIf(IsNull(Sq_data(ii).AbsCalc), 0, Sq_data(ii).AbsCalc)
        
                    Sqdata(kk).ReqSndFlg = "1"
        
                
                Else
                    '元のステップ番号に戻す
                    Sqdata(kk - 1).CMP_JP(5, 1) = Mid(Sq_data(ii).CmpData, 10, 3)
                    Exit For
                End If
            Next kk
            
            DW_F = 0
            
            'ダイレクトダウンロードのファイルセーブ
            Xer = DirectDownload_Save
        
        Else
            Sqdata(ii).CMP_JP(1, 1) = Mid(Sq_data(ii).CmpData, 1, 3)
            Sqdata(ii).CMP_JP(2, 1) = Mid(Sq_data(ii).CmpData, 4, 3)
            Sqdata(ii).CMP_JP(3, 1) = Mid(Sq_data(ii).CmpData, 7, 3)
            Sqdata(ii).CMP_JP(4, 1) = Mid(Sq_data(ii).CmpData, 10, 3)
            Sqdata(ii).CMP_JP(5, 1) = Mid(Sq_data(ii).CmpData, 13, 3)
            Sqdata(ii).CMP_JP(6, 1) = Mid(Sq_data(ii).CmpData, 16, 3)
        End If
        
        Sqdata(ii).CMP_JP(1, 2) = Mid(Sq_data(ii).CmpData, 19, 3)
        Sqdata(ii).CMP_JP(2, 2) = Mid(Sq_data(ii).CmpData, 22, 3)
        Sqdata(ii).CMP_JP(3, 2) = Mid(Sq_data(ii).CmpData, 25, 3)
        Sqdata(ii).CMP_JP(4, 2) = Mid(Sq_data(ii).CmpData, 28, 3)
        Sqdata(ii).CMP_JP(5, 2) = Mid(Sq_data(ii).CmpData, 31, 3)
        Sqdata(ii).CMP_JP(6, 2) = Mid(Sq_data(ii).CmpData, 34, 3)
        Sqdata(ii).CMP_JP(1, 3) = Mid(Sq_data(ii).CmpData, 37, 3)
        Sqdata(ii).CMP_JP(2, 3) = Mid(Sq_data(ii).CmpData, 40, 3)
        Sqdata(ii).CMP_JP(3, 3) = Mid(Sq_data(ii).CmpData, 43, 3)
        Sqdata(ii).CMP_JP(4, 3) = Mid(Sq_data(ii).CmpData, 46, 3)
        Sqdata(ii).CMP_JP(5, 3) = Mid(Sq_data(ii).CmpData, 49, 3)
        Sqdata(ii).CMP_JP(6, 3) = Mid(Sq_data(ii).CmpData, 52, 3)
        
        '070517 シーケンサー入出力変数追加による判定追加
        For intI = 1 To 3
            strY = Left$(Sqdata(ii).CMP_JP(3, intI), 1)
            If strY = "Y" Then
                intB = CInt(Mid$(Sqdata(ii).CMP_JP(3, intI), 2, 2))
                
                '070908 change
                'If intB > 3 Then
                If intB > 15 Then
                    GoTo Ers_SqParameterSet
                End If
            
            End If
        Next intI
        
        If (Sqdata(ii).CMP_JP(1, 1) = "*53") Or (Sqdata(ii).CMP_JP(1, 1) = "STP") Or _
           (Sqdata(ii).CMP_JP(1, 2) = "*53") Or (Sqdata(ii).CMP_JP(1, 2) = "STP") Or _
           (Sqdata(ii).CMP_JP(1, 3) = "*53") Or (Sqdata(ii).CMP_JP(1, 3) = "STP") Then
           
            'Sqdata(ii).StepSW_JP = IIf(IsNull(TmpDB.Fields![StepSW]), "000", TmpDB.Fields![StepSW])
            Sqdata(ii).StepSW_JP = "001"
        Else
            Sqdata(ii).StepSW_JP = "000"
        End If
        
        If (Sqdata(ii).CMP_JP(3, 1) = "*59") Or (Sqdata(ii).CMP_JP(3, 1) = "BZ ") Or _
           (Sqdata(ii).CMP_JP(3, 2) = "*59") Or (Sqdata(ii).CMP_JP(3, 2) = "BZ ") Or _
           (Sqdata(ii).CMP_JP(3, 3) = "*59") Or (Sqdata(ii).CMP_JP(3, 3) = "BZ ") Then
           
            If (Sqdata(ii).CMP_JP(2, 1) = "010") Or (Sqdata(ii).CMP_JP(2, 2) = "010") Or _
               (Sqdata(ii).CMP_JP(2, 3) = "010") Then
            
                BuzzOn_F = 1
            
            ElseIf (Sqdata(ii).CMP_JP(2, 1) = "000") Or (Sqdata(ii).CMP_JP(2, 2) = "000") Or _
               (Sqdata(ii).CMP_JP(2, 3) = "000") Then
            
                BuzzOn_F = 0
            
            End If
            'Sqdata(ii).BuzzReq = "1"
        Else
            'Sqdata(ii).BuzzReq = "0"
        End If
        
        If BuzzOn_F = 1 Then
            Sqdata(ii).BuzzReq = "1"
        ElseIf BuzzOn_F = 0 Then
            Sqdata(ii).BuzzReq = "0"
        End If
        
        Sqdata(ii).ModeComment = IIf(IsNull(Trim(Sq_data(ii).ModeComment)), "", Trim(Sq_data(ii).ModeComment))
        Sqdata(ii).ErrComment = IIf(IsNull(Trim(Sq_data(ii).ErrorComment)), "", Trim(Sq_data(ii).ErrorComment))
  
        '071205 変更
        If ModelBaseDB.ChekerFlg = 4 Then
            Xer = DividerArray(TmpS, Sqdata(ii).Snd_D, 1)
        Else
            Xer = DividerArray(TmpS, Sqdata(ii).Snd_D, 2)
        End If
        
        For i = 1 To 41
            If (Left(TmpS(i), 1) = "$") Then
            
                If Trim(TmpS(i + 1)) = "" Or Trim(Mid$(TmpS(i + 1), 2, 1)) <> "" Then
                    EEPPos = CInt(Mid(TmpS(i), 2, 1))
                Else
                    EEPPos = CInt(Mid(TmpS(i), 2, 1) + Mid(TmpS(i + 1), 1, 1))
                    Add_F = 1
                End If
                
                TmpS(i) = ""

                '071215
                If ModelBaseDB.ChekerFlg <> 4 Then
                    For k = 1 To EEPData(HataNo).WriteLen(EEPPos)
                        TmpS(i) = TmpS(i) + Mid(EEPData(HataNo).WriteData(EEPPos), ((k - 1) * 2) + 1, 2)
                        'i = i + 1
                    Next k
                ElseIf ModelBaseDB.ChekerFlg = 4 Then
                    For k = 1 To EEPData(HataNo).WriteLen(EEPPos) * 2
                        TmpS(i) = TmpS(i) + Mid(EEPData(HataNo).WriteData(EEPPos), k, 1)
                        i = i + 1
                        If k < EEPData(HataNo).WriteLen(EEPPos) * 2 Then
                            TmpS(i) = ""
                        End If
                    Next k
                End If
                
                EEPLenChg_F = 1
            
            End If
        
            '050811 ダイレクトダウンロードプログラム対応のため、"@"、"="の方式はやめる。
            'If (Left(TmpS(i), 1) = "@") Then
            
            '    If Trim(TmpS(i + 1)) = "" Or Trim(Mid$(TmpS(i + 1), 2, 1)) <> "" Then
            '        EEPPos = CInt(Mid(TmpS(i), 2, 1))
            '    Else
            '        EEPPos = CInt(Mid(TmpS(i), 2, 1) + Mid(TmpS(i + 1), 1, 1))
            '        TmpS(i + 1) = ""
            '        Add_F = 1
            '    End If
                
            '    TmpS(i) = WrtDownLoad(EEPPos)
                
            '    EEPLenChg_F = 1
            
            'End If
            
            If Add_F = 1 Then
                Add_F = 0
                i = i + 1
            End If
        
        Next i
        
        Xer = JointArray(TmpS, Sqdata(ii).Snd_D)

        If EEPLenChg_F = 1 Then
            EEPLenChg_F = 0
            'Sqdata(ii).SND_D_Len = Format(Hex(Len(Trim(Sqdata(ii).Snd_D)) / 2), "00")
            Sqdata(ii).SND_D_Len = Format(Len(Trim(Sqdata(ii).Snd_D)) / 2, "00")
        End If
        
        If ModelBaseDB.ChekerFlg = 4 Then
            Xer = DividerArray(TmpS, Sqdata(ii).CmpRcv_D, 1)
        Else
            Xer = DividerArray(TmpS, Sqdata(ii).CmpRcv_D, 2)
        End If
        'Xer = DividerArray(TmpS, Sqdata(ii).CmpRcv_D, 2)
   
        For i = 1 To 41
            If (Left(TmpS(i), 1) = "&") Then
                
                If Trim(TmpS(i + 1)) = "" Or Trim(Mid$(TmpS(i + 1), 2, 1)) <> "" Then
                    EEPPos = CInt(Mid(TmpS(i), 2, 1))
                Else
                    EEPPos = CInt(Mid(TmpS(i), 2, 1) + Mid(TmpS(i + 1), 1, 1))
                    
                    Add_F = 1
                End If
                
                TmpS(i) = ""
                
                '071215
                If ModelBaseDB.ChekerFlg <> 4 Then
                    For k = 1 To EEPData(HataNo).CmpLen(EEPPos)
                        TmpS(i) = TmpS(i) + Mid(EEPData(HataNo).CmpData(EEPPos), ((k - 1) * 2) + 1, 2)
                        'i = i + 1
                    Next k
                ElseIf ModelBaseDB.ChekerFlg = 4 Then
                    For k = 1 To EEPData(HataNo).CmpLen(EEPPos) * 2
                        TmpS(i) = TmpS(i) + Mid(EEPData(HataNo).CmpData(EEPPos), k, 1)
                        i = i + 1
                        If k < EEPData(HataNo).CmpLen(EEPPos) * 2 Then
                            TmpS(i) = ""
                        End If
                    Next k
                End If
                
                EEPLenChg_F = 1
            
            End If
        
            '050811 ダイレクトダウンロードプログラム対応のため、"@"、"="の方式はやめる。
            'If (Left(TmpS(i), 1) = "=") Then
            
            '    If Trim(TmpS(i + 1)) = "" Or Trim(Mid$(TmpS(i + 1), 2, 1)) <> "" Then
            '        EEPPos = CInt(Mid(TmpS(i), 2, 1))
            '    Else
            '        EEPPos = CInt(Mid(TmpS(i), 2, 1) + Mid(TmpS(i + 1), 1, 1))
            '        TmpS(i + 1) = ""
            '        Add_F = 1
            '    End If
                
            '    TmpS(i) = CmpDownLoad(EEPPos)
                
            '    EEPLenChg_F = 1
            
            'End If
            
            If Add_F = 1 Then
                Add_F = 0
                i = i + 1
            End If
        
        Next i
        
        Xer = JointArray(TmpS, Sqdata(ii).CmpRcv_D)
  
        If EEPLenChg_F = 1 Then
            EEPLenChg_F = 0
            'Sqdata(ii).CmpRcv_Len = Format(Hex(Len(Trim(Sqdata(ii).CmpRcv_D)) / 2), "00")
            Sqdata(ii).CmpRcv_Len = Format(Len(Trim(Sqdata(ii).CmpRcv_D)) / 2, "00")
        End If
        
        ii = ii + 1
  
        If (ii >= RT_Step_Max - 699) Then   'シーケンシャルで定義できる最大ステップ数は３００まで
            Exit Do
        End If
    Loop While (Xer = True)

EXXD:
    SqParameterSet = Xer
    
    '060731
    If Plc_UsefulFlg = 0 Then
        If SqParameterSet = True Then
           PlcOut.PatternNo = IIf(ModelBaseDB.PT <> "", 1, 0)
        End If
    End If
    
    Exit Function

Ers_SqParameterSet:
    
    For ii = 1 To RT_Step_Max
        Sqdata(ii).Vlt_FL = ""
        Sqdata(ii).BP_GS = ""
        Sqdata(ii).BP_LQ = ""
        Sqdata(ii).Mode_No = ""
        Sqdata(ii).Err_Code = ""
        Sqdata(ii).ReqSndFlg = ""
        Sqdata(ii).SND_T1HD = ""
        Sqdata(ii).SND_T2HD = ""
        Sqdata(ii).SND_MD = ""
        Sqdata(ii).SND_HD = ""
        Sqdata(ii).SND_DFL = ""
        Sqdata(ii).SND_D_Len = ""
        Sqdata(ii).Snd_D = ""
        Sqdata(ii).ReqCmpRcvFlg = ""
        Sqdata(ii).CmpRcv_MD = ""
        Sqdata(ii).CmpRcv_HD = ""
        Sqdata(ii).CmpRcv_DFL = ""
        Sqdata(ii).CmpRcv_Len = ""
        Sqdata(ii).CmpRcv_D = ""
        
        For i = 1 To 6
            For k = 1 To 3
                Sqdata(ii).CMP_JP(i, k) = ""
            Next k
        Next i
  
        Sqdata(ii).StepSW_JP = ""
        Sqdata(ii).BuzzReq = ""
        Sqdata(ii).AbsCalc = 0
        Sqdata(ii).ModeComment = ""
        Sqdata(ii).ErrComment = ""
    Next ii
    
    Xer = False
    
    MsgBox "File contents or EEPData is illegal. "

    GoTo EXXD

End Function

Public Sub SQData_Clear()

'*************************************************
'function illustration：clear for sequence data
'type　　             ：subroutine
'parameter            ：nothing
'return　             ：nothing
'*************************************************

Dim ii As Integer
Dim i As Integer
Dim k As Integer
    
    For ii = 1 To RT_Step_Max
        Sqdata(ii).Vlt_FL = ""
        Sqdata(ii).BP_GS = ""
        Sqdata(ii).BP_LQ = ""
        Sqdata(ii).Mode_No = ""
        Sqdata(ii).Err_Code = ""
        Sqdata(ii).ReqSndFlg = ""
        Sqdata(ii).SND_MD = ""
        Sqdata(ii).SND_HD = ""
        Sqdata(ii).SND_DFL = ""
        Sqdata(ii).SND_D_Len = ""
        Sqdata(ii).Snd_D = ""
        Sqdata(ii).ReqCmpRcvFlg = ""
        Sqdata(ii).CmpRcv_MD = ""
        Sqdata(ii).CmpRcv_HD = ""
        Sqdata(ii).CmpRcv_DFL = ""
        Sqdata(ii).CmpRcv_Len = ""
        Sqdata(ii).CmpRcv_D = ""
        
        For i = 1 To 6
            For k = 1 To 3
                Sqdata(ii).CMP_JP(i, k) = ""
            Next k
        Next i
  
        Sqdata(ii).StepSW_JP = ""
        Sqdata(ii).BuzzReq = ""
        Sqdata(ii).AbsCalc = 0
        Sqdata(ii).ModeComment = ""
        Sqdata(ii).ErrComment = ""
    Next ii
    
End Sub

'20070705 Powermeter 設定読み出し関数追加
Public Function ReadSettingPowermeter() As Boolean

'*************************************************
'function illustration：spowermeter setting file read
'type　　             ：function
'parameter            ：nothing
'return　             ：true:normality,false:abnormality
'*************************************************

Dim i As Integer
Dim j As Integer
Dim Tmp As String
Dim Xer As Boolean
Dim count As Integer

    Xer = True

    On Error GoTo Ers_ReadSettingPowermeter

    If (Dir(PathDb_SetData + "\PmSel.csv") <> "") Then
        Open PathDb_SetData + "\PmSel.csv" For Input As #1
    Else
        Xer = False
        GoTo EXXD
    End If

    Input #1, PmSel.PmSelMetod
    Input #1, PmSel.PmSel_Vol(1), PmSel.PmSel_Vol(2), PmSel.PmSel_Vol(3), PmSel.PmSel_Vol(4), PmSel.PmSel_Vol(5)
    Input #1, PmSel.PmSel_Vol(6), PmSel.PmSel_Vol(7), PmSel.PmSel_Vol(8), PmSel.PmSel_Vol(9), PmSel.PmSel_Vol(10)
    Input #1, PmSel.PmSel_Jig(0), PmSel.PmSel_Jig(1), PmSel.PmSel_Jig(2), PmSel.PmSel_Jig(3)
    Close #1


EXXD:
    ReadSettingPowermeter = Xer

    On Error GoTo 0

    Exit Function

Ers_ReadSettingPowermeter:
    j = MsgBox("Don't Read Data of PowermeterSetting!!", vbCritical, "Message Box - ReadSettingPowermeter")
    Xer = False
    Resume Next

End Function

